// Boomi components: loading processes, connections and templates,
// finding what uses what, and copying a process with its connection.
// No screen code. Moved out of index.ts unchanged.

import {
  OAUTH_ACCESS_TOKEN_PATH,
  OAUTH_CLIENT_SECRET_PATH,
  buildCopyConnectionXml,
  collectElementsByLocalName,
  extractComponentId,
  extractConnectionId,
  parseXmlDocument,
  serializeXmlNode
} from "./boomi-xml";
import { executeBoomiRequest, executeBoomiRequestLogged } from "./boomi-api";
import {
  BOOMI_BULK_MAX_ITEMS,
  buildBoomiJsonRequest,
  buildComponentBulkGetRequest,
  buildComponentCreateRequest,
  buildComponentGetRequest,
  buildFolderCreateRequest,
  buildFolderQueryRequest,
  buildProcessMetadataByIdsRequest,
  buildProcessQueryByIdsRequest,
  buildTemplateProcessMetadataQueryRequest,
  getBoomiComponentMetadataQueryUrl,
  getBoomiComponentMetadataUrl,
  getBoomiDefaultHeaders,
  getBoomiFolderQueryUrl,
  getBoomiTemplateRootFolderName
} from "./boomi-requests";
import { chunkArray, deepParse, logError, logInfo, runSequentially } from "./util";
import {
  collectBulkComponentDetails,
  collectBulkComponentItems,
  collectNewestProcessMetadataIds,
  collectQueryResultValues,
  collectXeroProcessItems,
  extractFolderId,
  extractFolderIds,
  isTemplateProcess,
  readProcessOrigin,
  templateNumber
} from "./boomi-replies";
import type {
  ApiRoute,
  BoomiSendRequest,
  ConnectionUser,
  CopiedConnection,
  MicrosoftTemplateSettings,
  Provider,
  XeroProcessItem
} from "./types";
import { state } from "./state";
import { TEMPLATE_PROCESS_IDS, describeMissingTemplateSetup } from "./templates";

// The <bns:encryptedValue path="..."> entry that describes each of them.
export const ENCRYPTED_CREDENTIAL_PATHS: Record<string, string> = {
  accessToken: OAUTH_ACCESS_TOKEN_PATH,
  clientSecret: OAUTH_CLIENT_SECRET_PATH
};

// Checks the Create Template form's Microsoft fields (IDs only; the client
// secret is never typed here). Returns the settings or a problem to show.
export function readMicrosoftTemplateSettings(
  providerTag: string,
  tenantId: string,
  clientId: string,
  orgUrl: string
): MicrosoftTemplateSettings | string {
  const guid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  const tenant = tenantId.trim();
  const client = clientId.trim();
  const org = orgUrl.trim().replace(/\/+$/, "");
  if (!guid.test(tenant) && !/^[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(tenant)) {
    return "Enter the Microsoft tenant ID (a GUID, or a domain like contoso.onmicrosoft.com).";
  }
  if (!guid.test(client)) {
    return "Enter the app's client ID (a GUID from the Entra app registration).";
  }
  if (providerTag === "dynamics365dataverse" && !/^https:\/\/[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(org)) {
    return "Enter the Dynamics org URL, e.g. https://<org>.crm5.dynamics.com.";
  }
  return { tenantId: tenant, clientId: client, orgUrl: org };
}

// Query-then-create a folder: returns the existing folder's id when present
// (ignoring soft-deleted tombstones, which cannot hold new components), else
// creates it and returns the new id. Same pattern as the create-template
// folder logic, factored so both the root and the API Services folder reuse it.
export async function ensureFolder(
  name: string,
  parentId: string,
  stepPrefix: string,
  pendingMessage: string
): Promise<string> {
  const queryResult: unknown = await executeBoomiRequestLogged(
    `${stepPrefix}.folder-query`,
    buildFolderQueryRequest(name, parentId || undefined),
    pendingMessage
  );
  const existingFolderId = extractFolderId(queryResult, false);
  if (existingFolderId) {
    return existingFolderId;
  }

  const created: unknown = await executeBoomiRequestLogged(
    `${stepPrefix}.folder-create`,
    buildFolderCreateRequest(name, parentId),
    pendingMessage
  );
  const createdFolderId = extractFolderId(created);
  if (!createdFolderId) {
    throw new Error(`Folder "${name}" was created but returned no id.`);
  }
  return createdFolderId;
}

// Created/updated dates for the listed processes, set on the items in
// place. A failure only costs the dates, never the list.
export async function attachProcessDates(items: XeroProcessItem[], pendingMessage: string): Promise<void> {
  const batches = chunkArray(items.map((item) => item.id), 20);
  try {
    for (let index = 0; index < batches.length; index += 1) {
      const result: unknown = await executeBoomiRequestLogged(
        `load-processes.dates.batch-${index + 1}-of-${batches.length}`,
        buildProcessMetadataByIdsRequest(batches[index]),
        pendingMessage
      );
      const byId = new Map(collectNewestProcessMetadataIds(deepParse(result)).map((entry) => [entry.componentId, entry]));
      items.forEach((item) => {
        const entry = byId.get(item.id);
        if (entry) {
          item.createdDate = entry.createdDate;
          item.modifiedDate = entry.modifiedDate;
        }
      });
    }
  } catch (error: unknown) {
    logError("load-processes.dates_failed", { message: error instanceof Error ? error.message : String(error) });
  }
}

export async function bulkGetComponentDetails(
  componentIds: string[],
  stepPrefix: string,
  pendingMessage: string
): Promise<Map<string, { description: string; operationIds: Set<string> }>> {
  const all = new Map<string, { description: string; operationIds: Set<string> }>();
  const batches = chunkArray(componentIds, BOOMI_BULK_MAX_ITEMS);
  for (let index = 0; index < batches.length; index += 1) {
    const xml: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.batch-${index + 1}-of-${batches.length}`,
      buildComponentBulkGetRequest(batches[index]),
      pendingMessage
    );
    if (typeof xml === "string") {
      collectBulkComponentDetails(xml).forEach((value, key) => all.set(key, value));
    }
  }
  return all;
}

export function loadTemplateOperations(pendingMessage: string): Promise<Array<{ name: string; operationIds: Set<string> }>> {
  if (!state.templateOperationsCache) {
    state.templateOperationsCache = (async () => {
      const templatesResult: unknown = await executeBoomiRequestLogged(
        "load-processes.origin-templates",
        buildTemplateProcessMetadataQueryRequest(""),
        pendingMessage
      );
      const templates = collectNewestProcessMetadataIds(deepParse(templatesResult)).filter((entry) =>
        isTemplateProcess(entry.name)
      );
      const details = await bulkGetComponentDetails(
        templates.map((entry) => entry.componentId),
        "load-processes.origin-template-get",
        pendingMessage
      );
      return templates.map((entry) => ({
        name: entry.name,
        operationIds: (details.get(entry.componentId) || { operationIds: new Set<string>() }).operationIds
      }));
    })();
    // A failed lookup is not remembered, so the next click tries again.
    state.templateOperationsCache.catch(() => {
      state.templateOperationsCache = null;
    });
  }
  return state.templateOperationsCache;
}

// Which template one connection came from, asked for by its row's button.
// First what the copy wrote in its description (one request); for
// connections made before that, the template whose operations the copy
// still uses (Create Connection copies the process but keeps the
// template's own operation components).
export async function findConnectionOrigin(item: XeroProcessItem): Promise<string> {
  const pendingMessage = `Finding the template of "${item.name}"...`;
  const details = (await bulkGetComponentDetails([item.id], "load-processes.origin-get", pendingMessage)).get(item.id);
  const origin = readProcessOrigin(details ? details.description : "");
  if (origin) {
    return origin.template ? `Template: ${origin.name}` : `Copied from: ${origin.name}`;
  }
  const operations = details ? details.operationIds : new Set<string>();
  let bestName = "";
  let bestShared = 0;
  (await loadTemplateOperations(pendingMessage)).forEach((template) => {
    let shared = 0;
    template.operationIds.forEach((id) => {
      if (operations.has(id)) {
        shared += 1;
      }
    });
    if (shared > bestShared) {
      bestShared = shared;
      bestName = template.name;
    }
  });
  return bestName ? `Template: ${bestName}` : "Template: unknown";
}

// The copy gets a connector of its own so editing its credentials can never
// reach the source process's connection. A process without an OAuth2
// connector simply copies on its own.
export async function copyProcessConnection(processXml: string, newName: string): Promise<CopiedConnection> {
  let sourceConnectionId: string;

  try {
    sourceConnectionId = extractConnectionId(processXml);
  } catch (error: unknown) {
    logInfo("process.copy.no_connector", {
      message: error instanceof Error ? error.message : String(error)
    });
    return { sourceConnectionId: null, newConnectionId: null, sourceConnectionXml: null };
  }

  const connectionXml: unknown = await executeBoomiRequestLogged(
    "copy-process.connection-get",
    buildComponentGetRequest(sourceConnectionId),
    "Copying the connector..."
  );

  if (typeof connectionXml !== "string") {
    throw new Error("Unexpected connection response format.");
  }

  const createResult: unknown = await executeBoomiRequestLogged(
    "copy-process.connection-create",
    buildComponentCreateRequest(buildCopyConnectionXml(connectionXml, `${newName} Connection`)),
    "Copying the connector..."
  );

  if (typeof createResult !== "string") {
    throw new Error("Unexpected create-connection response format.");
  }

  const newConnectionId = extractComponentId(createResult);
  logInfo("process.copy.connection_created", { sourceConnectionId, newConnectionId });

  return { sourceConnectionId, newConnectionId, sourceConnectionXml: connectionXml };
}

// Fetches the {id, name} of each routed process, which is what the results
// list and the copy panels are built from.
export async function loadProcessesByIds(processIds: string[], stepPrefix: string, pendingMessage: string): Promise<XeroProcessItem[]> {
  if (!processIds.length) {
    return [];
  }

  const queryResult: unknown = await executeBoomiRequestLogged(
    `${stepPrefix}.process-query`,
    buildProcessQueryByIdsRequest(processIds),
    pendingMessage
  );

  // Only the requested processes belong in the result, whatever else the
  // query happens to carry.
  const wanted = new Set(processIds);
  return collectXeroProcessItems(deepParse(queryResult)).filter((item) => wanted.has(item.id));
}

// A ComponentMetadata hit identifies a process by its componentId, which is
// NOT the id Process/query filters on ("id" is the Process record's own
// id, a different value, and "componentId" is not a queryable field there —
// Boomi answers 400 "Unknown filter field: componentId"). Resolve the hits
// with Component/bulk GETs instead, which is also the liveness proof: a
// componentId deleted in the UI no longer resolves, so it never reaches the
// result. The componentId stays the item id — it is the id every later step
// (Component GET/PUT, packaging, deploy) actually works with.
export async function loadProcessesByComponentIds(componentIds: string[], stepPrefix: string, pendingMessage: string): Promise<XeroProcessItem[]> {
  if (!componentIds.length) {
    return [];
  }

  const batches = chunkArray(componentIds, BOOMI_BULK_MAX_ITEMS);

  let collected: XeroProcessItem[] = [];

  for (let batchIndex = 0; batchIndex < batches.length; batchIndex += 1) {
    const bulkResultXml: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.component-bulk-get.batch-${batchIndex + 1}-of-${batches.length}`,
      buildComponentBulkGetRequest(batches[batchIndex]),
      pendingMessage
    );

    if (typeof bulkResultXml !== "string") {
      throw new Error("Unexpected bulk-get response format.");
    }

    collected = collected.concat(collectBulkComponentItems(bulkResultXml));
  }

  return collected;
}

// When a component was last saved: its current version's modifiedDate.
// After Generate the connection is saved, so this is when the token was.
export async function fetchComponentSavedAt(componentId: string): Promise<string> {
  const result: unknown = await executeBoomiRequest(
    {
      url: getBoomiComponentMetadataQueryUrl(),
      method: "POST",
      contentType: "application/json",
      headers: getBoomiDefaultHeaders("application/json"),
      body: JSON.stringify({
        QueryFilter: {
          expression: {
            operator: "and",
            nestedExpression: [
              { argument: [componentId], operator: "EQUALS", property: "componentId" },
              { argument: ["true"], operator: "EQUALS", property: "currentVersion" }
            ]
          }
        }
      }),
      skipHttpError: true,
      outputBody: true
    },
    ""
  );
  const values = collectQueryResultValues(deepParse(result), "modifiedDate");
  return values[0] || "";
}

// Finds the provider's template process by its Create Template name when the
// gateway has no route for it. Returns null when it doesn't exist (so the
// caller can report "no template" exactly as before).
export async function findTemplateProcessByName(provider: Provider, pendingMessage: string): Promise<XeroProcessItem | null> {
  const templateName = `${provider.label} Template Process`;

  const queryResult: unknown = await executeBoomiRequestLogged(
    "create-connection.template-metadata-query",
    buildTemplateProcessMetadataQueryRequest(templateName),
    pendingMessage
  );
  const matches = collectNewestProcessMetadataIds(deepParse(queryResult)).filter(
    (item) => item.name.trim().toLowerCase() === templateName.toLowerCase()
  );

  if (!matches.length) {
    logInfo("create-connection.template_by_name_missing", { provider: provider.tag, templateName });
    return null;
  }

  logInfo("create-connection.template_by_name_found", {
    provider: provider.tag,
    templateName,
    processIds: matches.map((item) => item.componentId)
  });

  const items: XeroProcessItem[] = await loadProcessesByComponentIds(
    matches.map((item) => item.componentId),
    "create-connection",
    pendingMessage
  );
  return items.find((item) => isTemplateProcess(item.name)) || items[0] || null;
}

// The templates a new connection can be built from, newest first: the
// provider's configured one, else every routed process named as a template.
// An ordinary connection is never offered, since the copy would share its
// connector. When nothing is routed yet (a fresh API
// Service starts empty), it falls back to the template Create Template
// authored, looked up by name, instead of failing.
export async function loadTemplateCandidates(
  provider: Provider,
  routes: ApiRoute[],
  pendingMessage: string
): Promise<XeroProcessItem[]> {
  const configured = TEMPLATE_PROCESS_IDS[provider.tag] || TEMPLATE_PROCESS_IDS[provider.tag.toLowerCase()];
  const processIds = configured ? [configured] : Array.from(new Set(routes.map((route) => route.processId)));

  if (!processIds.length) {
    // No configured id and no published route: recover the template the
    // "Create Template" flow already built for this provider (looked up by
    // its exact name) rather than erroring. Only when that template truly
    // does not exist do we report there is nothing to copy.
    const byName: XeroProcessItem | null = await findTemplateProcessByName(provider, pendingMessage);

    if (byName) {
      return [byName];
    }

    throw new Error(
      `No template process available for ${provider.label}. Set one in TEMPLATE_PROCESS_IDS, or publish a route for it.`
    );
  }

  const items: XeroProcessItem[] = await loadProcessesByIds(processIds, "create-connection", pendingMessage);
  const templates = configured ? items : items.filter((item) => isTemplateProcess(item.name));

  if (!templates.length) {
    throw new Error(
      configured
        ? `Template process ${configured} was not found.`
        : `No template process available for ${provider.label}. Create one on the Create Template tab first.`
    );
  }

  // Create Template numbers each new one, so the highest number is the newest.
  return templates.sort((left, right) => templateNumber(right.name) - templateNumber(left.name));
}

// Splits templates into those whose login is saved and those still waiting
// for it, reading both the processes and their connections in bulk.
export async function checkTemplatesReady(
  templates: XeroProcessItem[],
  pendingMessage: string
): Promise<{ ready: XeroProcessItem[]; notReady: Array<{ item: XeroProcessItem; reason: string }> }> {
  const bulkGetXml = async (ids: string[], step: string): Promise<Map<string, string>> => {
    const found = new Map<string, string>();
    await runSequentially(chunkArray(ids, BOOMI_BULK_MAX_ITEMS), async (batch: string[]) => {
      const xml: unknown = await executeBoomiRequestLogged(step, buildComponentBulkGetRequest(batch), pendingMessage);
      if (typeof xml !== "string") {
        throw new Error("Unexpected bulk-get response format.");
      }
      collectElementsByLocalName(parseXmlDocument(xml), "Result").forEach((element) => {
        const id = element.getAttribute("componentId") || "";
        if (id && (element.getAttribute("deleted") || "").toLowerCase() !== "true") {
          found.set(id, serializeXmlNode(element));
        }
      });
    });
    return found;
  };

  const processes = await bulkGetXml(templates.map((item) => item.id), "create-connection.templates-get");
  const connectionIds = new Map<string, string>();
  processes.forEach((xml, id) => {
    try {
      connectionIds.set(id, extractConnectionId(xml));
    } catch {
      // No connector in this template: nothing to check.
    }
  });
  const connections = await bulkGetXml(Array.from(new Set(connectionIds.values())), "create-connection.template-connections-get");

  const ready: XeroProcessItem[] = [];
  const notReady: Array<{ item: XeroProcessItem; reason: string }> = [];
  templates.forEach((item) => {
    const connectionId = connectionIds.get(item.id);
    const connectionXml = connectionId ? connections.get(connectionId) : undefined;
    const reason = !processes.has(item.id)
      ? "could not be read"
      : !connectionId
        ? ""
        : connectionXml
          ? describeMissingTemplateSetup(connectionXml)
          : "its connector could not be read";
    if (reason) {
      notReady.push({ item, reason });
    } else {
      ready.push(item);
    }
  });
  logInfo("create-connection.templates_checked", {
    ready: ready.map((item) => item.name),
    notReady: notReady.map((entry) => `${entry.item.name}: ${entry.reason}`)
  });
  return { ready, notReady };
}

// Load Templates is scoped to the account-id root folder (resolved at
// runtime from the logged-in user via getBoomiTemplateRootFolderName() —
// never a hardcoded name): resolve that folder and every direct
// subfolder, so only templates filed under the account's own tree are
// listed — same-named templates elsewhere in the account are ignored. An
// empty set means the root folder does not exist, so nothing is shown.
export async function loadTemplateFolderIds(pendingMessage: string): Promise<Set<string>> {
  const rootFolderName = getBoomiTemplateRootFolderName();
  const rootFolderResult: unknown = await executeBoomiRequestLogged(
    "load-templates.root-folder-query",
    buildFolderQueryRequest(rootFolderName),
    pendingMessage
  );
  const rootFolderId = extractFolderId(rootFolderResult, false);
  if (!rootFolderId) {
    logInfo("load-templates.root_folder_missing", { rootFolderName });
    return new Set<string>();
  }
  const childFoldersQuery: BoomiSendRequest = {
    url: getBoomiFolderQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: { expression: { argument: [rootFolderId], operator: "EQUALS", property: "parentId" } }
    }),
    skipHttpError: true,
    outputBody: true
  };
  const childResult: unknown = await executeBoomiRequestLogged(
    "load-templates.child-folders-query",
    childFoldersQuery,
    pendingMessage
  );
  return new Set<string>([rootFolderId, ...extractFolderIds(childResult)]);
}

// Components that use a component, as "Name (type)". Boomi's
// ComponentReference covers every kind of use — an API Service route to a
// process shows up here as a reference from the webservice. References are
// kept per parent version, so only those from a parent's current, live
// version count; older versions that used to reference it do not.
// ignoreParentIds drops references the caller's own action removes anyway.
// parentCache shares parent lookups across a list of checks.
export async function queryComponentParentVersions(componentId: string, ignoreParentIds: string[] = []): Promise<Map<string, number>> {
  const queryResult: unknown = await executeBoomiRequestLogged(
    "component-usage.reference-query",
    buildBoomiJsonRequest("ComponentReference/query", {
      QueryFilter: { expression: { operator: "EQUALS", property: "componentId", argument: [componentId] } }
    }),
    ""
  );
  const parsed = deepParse(queryResult);
  const results = parsed && typeof parsed === "object" ? (parsed as { result?: unknown }).result : null;
  const parentVersions = new Map<string, number>();

  (Array.isArray(results) ? results : []).forEach((result) => {
    const references = result && typeof result === "object" ? (result as { references?: unknown }).references : null;
    (Array.isArray(references) ? references : []).forEach((reference) => {
      const entry = reference as { parentComponentId?: unknown; parentVersion?: unknown };
      if (
        typeof entry.parentComponentId === "string" &&
        entry.parentComponentId !== componentId &&
        ignoreParentIds.indexOf(entry.parentComponentId) < 0
      ) {
        const version = typeof entry.parentVersion === "number" ? entry.parentVersion : Number(entry.parentVersion);
        parentVersions.set(entry.parentComponentId, Math.max(version || 0, parentVersions.get(entry.parentComponentId) || 0));
      }
    });
  });
  return parentVersions;
}

export async function findComponentUsage(
  componentId: string,
  ignoreParentIds: string[] = [],
  parentCache: Map<string, Promise<unknown>> = new Map()
): Promise<string[]> {
  const parentVersions: Map<string, number> = await queryComponentParentVersions(componentId, ignoreParentIds);
  const usedBy: string[] = [];
  const getParent = (parentId: string): Promise<unknown> => {
    let pending = parentCache.get(parentId);
    if (!pending) {
      pending = executeBoomiRequestLogged(
        "component-usage.parent-get",
        {
          url: `${getBoomiComponentMetadataUrl()}/${encodeURIComponent(parentId)}`,
          method: "GET",
          headers: getBoomiDefaultHeaders("application/json"),
          skipHttpError: true,
          outputBody: true
        },
        ""
      );
      parentCache.set(parentId, pending);
    }
    return pending;
  };

  await runSequentially(Array.from(parentVersions.entries()), async ([parentId, parentVersion]) => {
    const metadata: unknown = await getParent(parentId);
    const parent = deepParse(metadata) as Record<string, unknown> | null;
    if (!parent || parent.deleted === true || parent.deleted === "true") {
      return;
    }
    if (Number(parent.version) !== parentVersion) {
      return;
    }
    const name = typeof parent.name === "string" && parent.name ? parent.name : parentId;
    const type = typeof parent.type === "string" ? parent.type : "";
    usedBy.push(type ? `"${name}" (${type})` : `"${name}"`);
  });
  logInfo("component-usage.checked", { componentId, parents: Array.from(parentVersions.keys()), ignoreParentIds, usedBy });
  return usedBy;
}

// Live processes whose current version uses a connection, the template included.
export async function findConnectionUsers(connectionId: string): Promise<ConnectionUser[]> {
  const parentVersions: Map<string, number> = await queryComponentParentVersions(connectionId);
  const users: ConnectionUser[] = [];
  await runSequentially(chunkArray(Array.from(parentVersions.keys()), 20), async (ids: string[]) => {
    const result: unknown = await executeBoomiRequestLogged(
      "connection-users.metadata-query",
      buildProcessMetadataByIdsRequest(ids),
      ""
    );
    const parsed = deepParse(result) as { result?: unknown; numberOfResults?: unknown } | null;
    // Boomi leaves "result" out when nothing matches; anything else without
    // it is an error, and must not read as "nobody uses this".
    if (!parsed || typeof parsed !== "object" || (!Array.isArray(parsed.result) && Number(parsed.numberOfResults) !== 0)) {
      throw new Error("Boomi did not say which processes use this connection.");
    }
    (Array.isArray(parsed.result) ? parsed.result : []).forEach((row: unknown) => {
      const entry = (row || {}) as Record<string, unknown>;
      const id = typeof entry.componentId === "string" ? entry.componentId : "";
      const deleted = entry.deleted === true || entry.deleted === "true";
      if (id && !deleted && entry.type === "process" && Number(entry.version) === parentVersions.get(id)) {
        users.push({ id, name: typeof entry.name === "string" && entry.name ? entry.name : id });
      }
    });
  });
  logInfo("connection-users.found", { connectionId, users });
  return users;
}

export async function getComponentXml(stepLabel: string, componentId: string): Promise<string> {
  const xml: unknown = await executeBoomiRequestLogged(stepLabel, buildComponentGetRequest(componentId), "");
  if (typeof xml !== "string" || !xml.includes("Component")) {
    throw new Error(`Component ${componentId} could not be read.`);
  }
  return xml;
}
