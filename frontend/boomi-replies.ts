// Reading what the Boomi platform API sends back: ids, lists, routes, errors, dates.
// No screen code and no shared state: every function works only on its arguments.
// Moved out of index.ts unchanged.

import { deepParse, formatSavedAt, logError, logInfo, parseBoomiTime } from "./util";
import type {
  ApiOperation,
  ApiRoute,
  ApiServiceCandidate,
  BoomiEnvironment,
  DeployOutcome,
  DeployedWebservice,
  DownstreamFailure,
  ProcessMetadataItem,
  Provider,
  ProviderContext,
  XeroProcessItem
} from "./types";
import { collectElementsByLocalName, findElementByLocalNames, parseXmlDocument } from "./boomi-xml";

export function getPayloadRequestSection(payload: unknown): Record<string, unknown> | null {
  if (!payload || typeof payload !== "object") {
    return null;
  }

  const body = (payload as { body?: unknown }).body;
  if (!body || typeof body !== "object") {
    return null;
  }

  const typedBody = body as {
    request?: Record<string, unknown>;
    parameters?: { send?: Record<string, unknown> };
  };

  if (typedBody.request) {
    return typedBody.request;
  }

  if (typedBody.parameters && typedBody.parameters.send) {
    return typedBody.parameters.send;
  }

  return null;
}

// Each OpenAPI tag is one provider, e.g. tags [salesforce, xero].
export function collectProviderTags(spec: unknown): Provider[] {
  if (!spec || typeof spec !== "object") {
    return [];
  }

  const tags = (spec as { tags?: unknown }).tags;
  if (!Array.isArray(tags)) {
    return [];
  }

  const providers: Provider[] = [];
  const seen = new Set<string>();

  tags.forEach((entry) => {
    const name = entry && typeof entry === "object" ? (entry as { name?: unknown }).name : null;
    if (typeof name !== "string") {
      return;
    }

    const tag = name.trim();
    if (!tag || seen.has(tag.toLowerCase())) {
      return;
    }

    seen.add(tag.toLowerCase());
    providers.push({ tag, label: toProviderLabel(tag) });
  });

  return providers;
}

// Tags are lowercase in the spec; the dropdown and the process-name filter
// both want them capitalised ("salesforce" -> "Salesforce").
export function toProviderLabel(tag: string): string {
  return tag.charAt(0).toUpperCase() + tag.slice(1);
}

// A gateway that is down answers with an error body, not an OpenAPI document.
export function isServedOpenApiSpec(spec: unknown): boolean {
  return !!spec && typeof spec === "object" && typeof (spec as { openapi?: unknown }).openapi === "string";
}

export function collectEnvironments(source: unknown): BoomiEnvironment[] {
  const results =
    source && typeof source === "object" ? (source as { result?: unknown }).result : null;

  if (!Array.isArray(results)) {
    return [];
  }

  return results
    .filter((entry): entry is Record<string, unknown> => !!entry && typeof entry === "object")
    .map((entry) => ({
      id: typeof entry.id === "string" ? entry.id : "",
      name: typeof entry.name === "string" ? entry.name : "",
      classification: typeof entry.classification === "string" ? entry.classification : ""
    }))
    .filter((environment) => !!environment.id);
}

// Reads the live components out of a Component/bulk GET response: every
// <bns:Result> that still resolves to a non-deleted component. Metadata
// componentIds that were deleted (or never existed) come back as failed
// responses and are simply absent here — which is exactly what proves a
// component is live. (Process/query can't be used for this: it filters on
// its own record "id" only — "componentId" is rejected with 400.)
export function collectBulkComponentItems(bulkResultXml: string): XeroProcessItem[] {
  const doc = parseXmlDocument(bulkResultXml);
  const elements = doc.getElementsByTagName("*");
  const items: XeroProcessItem[] = [];
  const seen = new Set<string>();

  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (localName !== "result") {
      continue;
    }

    const componentId = element.getAttribute("componentId") || "";
    if (!componentId || seen.has(componentId)) {
      continue;
    }
    if ((element.getAttribute("deleted") || "").toLowerCase() === "true") {
      continue;
    }

    seen.add(componentId);
    items.push({
      id: componentId,
      name: element.getAttribute("name") || "",
      type: element.getAttribute("type") || "process"
    });
  }

  return items;
}

// The componentId attribute of a component's XML, if any.
export function componentIdOf(xml: string | null): string | undefined {
  if (!xml) {
    return undefined;
  }
  const root = parseXmlDocument(xml).documentElement;
  return (root && root.getAttribute("componentId")) || undefined;
}

// The DeployedPackage POST is sent with skipHttpError, so a rejected deploy
// (license limit, atom offline, ...) does not throw — it resolves to Boomi's
// error body, a `message` with no `id`. A deploy that actually took returns a
// deployment object whose `id` is the deploymentId. Only the `id` shape
// counts as deployed; anything else is a soft failure the caller must
// surface, or the UI reports success for an endpoint that never went live.
export function describeDeployOutcome(deployResult: unknown): DeployOutcome {
  const record =
    deployResult && typeof deployResult === "object"
      ? (deployResult as { id?: unknown; deploymentId?: unknown; message?: unknown })
      : null;

  // DeployedPackage names the deployment "deploymentId"; the older
  // Deployment object called it "id".
  if (record && ((typeof record.id === "string" && record.id) || (typeof record.deploymentId === "string" && record.deploymentId))) {
    return { deployed: true };
  }

  return {
    deployed: false,
    message: record && typeof record.message === "string" ? record.message : undefined
  };
}

// Pulls one string property off every entry of a QueryResult.
export function collectQueryResultValues(source: unknown, property: string): string[] {
  const results = source && typeof source === "object" ? (source as { result?: unknown }).result : null;

  if (!Array.isArray(results)) {
    return [];
  }

  const values = new Set<string>();

  results.forEach((entry) => {
    if (!entry || typeof entry !== "object") {
      return;
    }

    const value = (entry as Record<string, unknown>)[property];
    if (typeof value === "string" && value) {
      values.add(value);
    }
  });

  return Array.from(values);
}

// Pulls the componentId out of every ComponentMetadata query hit, so the
// bulk urlPath scan (findWebserviceComponentIdViaBulk) can identify the API
// Service among webservices that may never have been deployed. Boomi returns
// one row per VERSION, each stamped with that version's deleted flag — so a
// fully deleted component still passes the query's deleted=false filter on
// its old versions. Keep only each component's newest (highest version) row
// and drop it when that row is deleted, which both dedupes the bulk request
// and keeps tombstones out of discovery.
export function collectWebserviceMetadataIds(source: unknown): string[] {
  const results = source && typeof source === "object" ? (source as { result?: unknown }).result : null;

  if (!Array.isArray(results)) {
    return [];
  }

  const newestByComponentId = new Map<string, { version: number; deleted: boolean }>();

  results.forEach((entry) => {
    if (!entry || typeof entry !== "object") {
      return;
    }

    const typed = entry as { componentId?: unknown; version?: unknown; deleted?: unknown };
    const componentId = typeof typed.componentId === "string" ? typed.componentId : "";
    if (!componentId) {
      return;
    }

    const version = typeof typed.version === "number" ? typed.version : Number(typed.version) || 0;
    const deleted = typed.deleted === true || typed.deleted === "true";
    const current = newestByComponentId.get(componentId);

    if (!current || version >= current.version) {
      newestByComponentId.set(componentId, { version, deleted });
    }
  });

  const ids: string[] = [];
  newestByComponentId.forEach((entry, componentId) => {
    if (!entry.deleted) {
      ids.push(componentId);
    }
  });

  return ids;
}

// Each Deployment entry also names the environment it is deployed to, which
// is the environment anything related has to be deployed into as well.
export function collectDeployedWebservices(source: unknown): DeployedWebservice[] {
  const results = source && typeof source === "object" ? (source as { result?: unknown }).result : null;

  if (!Array.isArray(results)) {
    return [];
  }

  const byComponentId = new Map<string, DeployedWebservice>();

  results.forEach((entry) => {
    if (!entry || typeof entry !== "object") {
      return;
    }

    const typed = entry as { componentId?: unknown; environmentId?: unknown };
    const componentId = typeof typed.componentId === "string" ? typed.componentId : "";
    const environmentId = typeof typed.environmentId === "string" ? typed.environmentId : "";

    if (componentId && !byComponentId.has(componentId)) {
      byComponentId.set(componentId, { componentId, environmentId });
    }
  });

  return Array.from(byComponentId.values());
}

// Thrown only when Boomi answered and no API Service exists, which is the
// one case where creating a new one is right. Any other failure (a timeout,
// a refused request) must not lead to a duplicate.
export class ApiGatewayNotFoundError extends Error {}

// The real API Service is the one carrying the routes. A second one with the
// same urlPath (e.g. an empty duplicate) must never win just by being listed
// first; with equal routes the older one is kept.
export function pickApiServiceCandidate(candidates: ApiServiceCandidate[]): string | null {
  const sorted = candidates
    .slice()
    .sort((left, right) => right.routeCount - left.routeCount || left.createdDate.localeCompare(right.createdDate));
  if (candidates.length > 1) {
    logError("api-gateway.duplicates", { candidates, chosen: sorted[0].componentId });
  }
  return sorted.length ? sorted[0].componentId : null;
}

// Scans a BulkResult for every <bns:Result> whose <webservice urlPath="...">
// equals the account id — the API gateway this account's processes are
// exposed through (normally exactly one).
export function collectApiServiceCandidates(bulkResultXml: string, accountId: string): ApiServiceCandidate[] {
  const doc = parseXmlDocument(bulkResultXml);
  const elements = doc.getElementsByTagName("*");
  const wantedUrlPath = accountId.trim().toLowerCase();
  const candidates: ApiServiceCandidate[] = [];

  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (localName !== "result") {
      continue;
    }

    const componentId = element.getAttribute("componentId");
    if (!componentId) {
      continue;
    }

    // A soft-deleted component still shows up in the bulk result (marked
    // deleted="true"), and its <webservice> keeps the old urlPath — matching
    // it would adopt a tombstone whose routes died with the deletion.
    if ((element.getAttribute("deleted") || "").toLowerCase() === "true") {
      continue;
    }

    const webserviceEl = findElementByLocalNames(element, ["webservice"]);
    const urlPath = webserviceEl ? webserviceEl.getAttribute("urlPath") || "" : "";

    if (urlPath.trim().toLowerCase() === wantedUrlPath) {
      candidates.push({
        componentId,
        routeCount: collectElementsByLocalName(element, "route").length,
        createdDate: element.getAttribute("createdDate") || ""
      });
    }
  }

  return candidates;
}

// Every <route> under <restApi>, read straight from the API Service
// component — the authoritative list of what the gateway exposes.
export function collectApiRoutes(webserviceComponentXml: string): ApiRoute[] {
  const doc = parseXmlDocument(webserviceComponentXml);
  const restApiEl = findElementByLocalNames(doc, ["restApi"]);

  if (!restApiEl) {
    return [];
  }

  const routes: ApiRoute[] = [];

  collectElementsByLocalName(restApiEl, "route").forEach((routeEl) => {
    const processId = routeEl.getAttribute("processId") || "";
    if (!processId) {
      return;
    }

    const overridesEl = findElementByLocalNames(routeEl, ["overrides"]);
    routes.push({
      processId,
      urlPath: overridesEl ? overridesEl.getAttribute("urlPath") || "" : "",
      objectName: overridesEl ? overridesEl.getAttribute("objectName") || "" : ""
    });
  });

  return routes;
}

export function getBoomiApiServicesFolderName(): string {
  return "API Services";
}

export function collectXeroProcessItems(source: unknown, found?: Map<string, XeroProcessItem>): XeroProcessItem[] {
  const items = found || new Map<string, XeroProcessItem>();

  if (Array.isArray(source)) {
    source.forEach((entry) => {
      collectXeroProcessItems(entry, items);
    });
    return Array.from(items.values());
  }

  if (!source || typeof source !== "object") {
    return Array.from(items.values());
  }

  const record = source as Record<string, unknown>;
  const id = typeof record.id === "string" ? record.id : "";
  const componentId = typeof record.componentId === "string" ? record.componentId : "";
  const name = typeof record.name === "string" ? record.name : "";
  const type = typeof record["@type"] === "string" ? record["@type"] : "";

  if (componentId && name && !items.has(componentId)) {
    // A Process record: its componentId is the stable component identity the
    // rest of the flow works with, and it wins over any nested {id, name}
    // shapes (folders, accounts) the query result may also carry.
    items.set(componentId, {
      id: componentId,
      name,
      type: type || "process"
    });
  } else if (id && name && !items.has(id)) {
    items.set(id, {
      id,
      name,
      type
    });
  }

  Object.keys(record).forEach((key) => {
    collectXeroProcessItems(record[key], items);
  });

  return Array.from(items.values());
}

export function getApiServerUrl(spec: unknown): string {
  const servers = spec && typeof spec === "object" ? (spec as { servers?: unknown }).servers : null;

  if (!Array.isArray(servers) || !servers.length) {
    return "";
  }

  const first = servers[0];
  const url = first && typeof first === "object" ? (first as { url?: unknown }).url : null;
  return typeof url === "string" ? url : "";
}

// Each gateway operation's summary is the Boomi process name, which is what
// ties a process in the list to the URL that invokes it.
export function findApiUrlForProcess(spec: unknown, processName: string): string {
  const paths = spec && typeof spec === "object" ? (spec as { paths?: unknown }).paths : null;

  if (!paths || typeof paths !== "object" || !processName.trim()) {
    return "";
  }

  const wanted = processName.trim().toLowerCase();
  const pathMap = paths as Record<string, unknown>;

  const match = Object.keys(pathMap).find((path) => {
    const operations = pathMap[path];
    if (!operations || typeof operations !== "object") {
      return false;
    }

    const operationMap = operations as Record<string, unknown>;
    return Object.keys(operationMap).some((method) => {
      const operation = operationMap[method];
      const summary =
        operation && typeof operation === "object" ? (operation as { summary?: unknown }).summary : null;
      return typeof summary === "string" && summary.trim().toLowerCase() === wanted;
    });
  });

  return match ? `${getApiServerUrl(spec)}${match}` : "";
}

// Gateway paths tagged with this provider, e.g. salesforce -> /salesforce/uploadFile.
export function collectProviderOperations(spec: unknown, tag: string): ApiOperation[] {
  const paths = spec && typeof spec === "object" ? (spec as { paths?: unknown }).paths : null;

  if (!paths || typeof paths !== "object" || !tag) {
    return [];
  }

  const wanted = tag.toLowerCase();
  const pathMap = paths as Record<string, unknown>;
  const operations: ApiOperation[] = [];

  Object.keys(pathMap).forEach((path) => {
    const methods = pathMap[path];
    if (!methods || typeof methods !== "object") {
      return;
    }

    const methodMap = methods as Record<string, unknown>;

    Object.keys(methodMap).forEach((method) => {
      const operation = methodMap[method];
      if (!operation || typeof operation !== "object") {
        return;
      }

      const typedOperation = operation as { tags?: unknown; summary?: unknown };
      const tags = typedOperation.tags;
      const matchesTag =
        Array.isArray(tags) &&
        tags.some((entry) => typeof entry === "string" && entry.toLowerCase() === wanted);

      if (!matchesTag) {
        return;
      }

      const segments = path.split("/").filter(Boolean);
      operations.push({
        label: segments[segments.length - 1] || path,
        path,
        summary: typeof typedOperation.summary === "string" ? typedOperation.summary.trim() : ""
      });
    });
  });

  return operations;
}

// Which existing route the new one is cloned from. Normally the source
// process's own route; a template process that is not itself routed falls
// back to any route this provider already publishes, since the clone only
// needs the provider's overrides shape.
export function getRouteTemplateProcessId(item: XeroProcessItem, context: ProviderContext): string {
  if (findRouteForProcess(item.id, context.routes)) {
    return item.id;
  }

  return context.routes.length ? context.routes[0].processId : item.id;
}

// A process whose name carries "template" in any casing is a source for new
// connections rather than one of them.
// "Salesforce Template Process 7" -> 7; the unnumbered original counts as 0.
export function templateNumber(processName: string): number {
  const match = /(\d+)\s*$/.exec(processName.trim());
  return match ? Number(match[1]) : 0;
}

export function isTemplateProcess(processName: string): boolean {
  return processName.toLowerCase().indexOf("template") >= 0;
}

export function findRouteForProcess(processId: string, routes: ApiRoute[]): ApiRoute | null {
  return routes.find((route) => route.processId === processId) || null;
}

// What Boomi actually said, so a failure can be reported in the UI instead
// of only in the console.
export function describeBoomiError(error: unknown): string {
  const typedError = error as {
    message?: string;
    downstreamFailure?: { statusCode?: number; message?: string };
  } | null;

  const downstream = typedError && typedError.downstreamFailure ? typedError.downstreamFailure : null;

  if (downstream && downstream.message) {
    return downstream.statusCode ? `${downstream.statusCode}: ${downstream.message}` : downstream.message;
  }

  return typedError && typedError.message ? typedError.message : String(error);
}

export const PROCESS_ORIGIN_PATTERN = /^(Created from template|Copied from): (.+) \(([^()\s]+)\)$/m;

// What the copy wrote in its description, if it was made by this app after
// origins started being recorded.
export function readProcessOrigin(description: string): { template: boolean; name: string; id: string } | null {
  const match = PROCESS_ORIGIN_PATTERN.exec(description || "");
  return match ? { template: match[1] === "Created from template", name: match[2], id: match[3] } : null;
}

export function processLatestTime(item: { createdDate?: string; modifiedDate?: string }): number {
  return Math.max(parseBoomiTime(item.createdDate || ""), parseBoomiTime(item.modifiedDate || ""));
}

export function describeProcessDates(item: { createdDate?: string; modifiedDate?: string }): string {
  return describeTemplateDates({
    componentId: "",
    name: "",
    folderId: "",
    createdDate: item.createdDate || "",
    modifiedDate: item.modifiedDate || ""
  });
}

// The parts of a bulk-got component Load Connection needs: its description
// and the operations its shapes use.
export function collectBulkComponentDetails(bulkResultXml: string): Map<string, { description: string; operationIds: Set<string> }> {
  const doc = parseXmlDocument(bulkResultXml);
  const details = new Map<string, { description: string; operationIds: Set<string> }>();
  const elements = doc.getElementsByTagName("*");
  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    if ((element.localName || "").toLowerCase() !== "result") {
      continue;
    }
    const componentId = element.getAttribute("componentId") || "";
    if (!componentId || details.has(componentId)) {
      continue;
    }
    const descriptionEl = Array.from(element.children).find((child) => (child.localName || "").toLowerCase() === "description");
    const operationIds = new Set<string>();
    collectElementsByLocalName(element, "connectoraction").forEach((action) => {
      const operationId = action.getAttribute("operationId");
      if (operationId) {
        operationIds.add(operationId);
      }
    });
    details.set(componentId, { description: (descriptionEl && descriptionEl.textContent) || "", operationIds });
  }
  return details;
}

export function describeLicenses(licenses: { free: number; purchased: number; used: number } | null): string {
  return licenses ? `Standard connector licenses: ${licenses.used} of ${licenses.purchased} in use.` : "";
}

export function getDownstreamFailure(jobResult: unknown): DownstreamFailure | null {
  if (!jobResult || typeof jobResult !== "object") {
    return null;
  }

  const body = (jobResult as { body?: unknown }).body;
  if (!body || typeof body !== "object") {
    return null;
  }

  const statusCode = (body as { statusCode?: unknown }).statusCode;
  if (typeof statusCode !== "number" || statusCode < 400) {
    return null;
  }

  const messageCandidate = (body as { body?: unknown }).body;
  return {
    statusCode,
    message:
      typeof messageCandidate === "string" && messageCandidate
        ? messageCandidate
        : "Downstream request failed.",
    raw: body as Record<string, unknown>
  };
}

export function collectNewestProcessMetadataIds(source: unknown): ProcessMetadataItem[] {
  const results = source && typeof source === "object" ? (source as { result?: unknown }).result : null;

  if (!Array.isArray(results)) {
    return [];
  }

  const byComponentId = new Map<
    string,
    { version: number; name: string; liveName: string; folderId: string; liveFolderId: string; createdDate: string; modifiedDate: string }
  >();

  results.forEach((entry) => {
    if (!entry || typeof entry !== "object") {
      return;
    }

    const typed = entry as {
      componentId?: unknown;
      version?: unknown;
      deleted?: unknown;
      currentVersion?: unknown;
      name?: unknown;
      folderId?: unknown;
      createdDate?: unknown;
      modifiedDate?: unknown;
    };
    const componentId = typeof typed.componentId === "string" ? typed.componentId : "";
    if (!componentId) {
      return;
    }

    const version = typeof typed.version === "number" ? typed.version : Number(typed.version) || 0;
    const deleted = typed.deleted === true || typed.deleted === "true";
    const currentVersion = typed.currentVersion === true || typed.currentVersion === "true";
    const name = typeof typed.name === "string" ? typed.name : "";
    const folderId = typeof typed.folderId === "string" ? typed.folderId : "";
    const createdDate = typeof typed.createdDate === "string" ? typed.createdDate : "";
    const modifiedDate = typeof typed.modifiedDate === "string" ? typed.modifiedDate : "";
    const isLive = !deleted && currentVersion;
    const current = byComponentId.get(componentId);

    if (!current) {
      byComponentId.set(componentId, {
        version,
        name,
        liveName: !deleted && currentVersion ? name : "",
        folderId,
        liveFolderId: !deleted && currentVersion ? folderId : "",
        createdDate: isLive ? createdDate : "",
        modifiedDate: isLive ? modifiedDate : ""
      });
      return;
    }

    const next = { ...current };
    if (version >= current.version) {
      next.version = version;
      next.name = name;
      next.folderId = folderId;
    }
    if (!deleted && currentVersion) {
      next.liveName = name;
      next.liveFolderId = folderId;
      next.createdDate = createdDate;
      next.modifiedDate = modifiedDate;
    }
    byComponentId.set(componentId, next);
  });

  const items: ProcessMetadataItem[] = [];
  byComponentId.forEach((entry, componentId) => {
    if (entry.liveName) {
      items.push({
        componentId,
        name: entry.liveName || entry.name,
        folderId: entry.liveFolderId || entry.folderId,
        createdDate: entry.createdDate,
        modifiedDate: entry.modifiedDate
      });
    }
  });

  return items;
}

// The later of a template's created and updated times (0 when unknown).
export function templateLatestTime(item: ProcessMetadataItem): number {
  return Math.max(parseBoomiTime(item.createdDate), parseBoomiTime(item.modifiedDate));
}

// "Created 17 Dec 2026, 10:05 · Updated 17 Dec 2026, 11:20"; the updated
// part is left out when it is the same minute as created.
export function describeTemplateDates(item: ProcessMetadataItem): string {
  const created = formatSavedAt(item.createdDate);
  const updated = formatSavedAt(item.modifiedDate);
  const parts: string[] = [];
  if (created) {
    parts.push(`Created ${created}`);
  }
  if (updated && updated !== created) {
    parts.push(`Updated ${updated}`);
  }
  return parts.join(" · ");
}

// setResultMessage colours: green success, orange warning, red failure.
export function readResultState(el: HTMLElement): boolean | "warning" | null {
  const color = el.style.color.replace(/\s+/g, "").toLowerCase();
  if (!el.textContent) {
    return null;
  }
  if (color === "#1e7e34" || color === "rgb(30,126,52)") {
    return true;
  }
  if (color === "#a04400" || color === "rgb(160,68,0)") {
    return "warning";
  }
  if (color === "#c0392b" || color === "rgb(192,57,43)") {
    return false;
  }
  return null;
}

export function referencedComponentIds(processXml: string): string[] {
  const ids: string[] = [];
  const pattern = /\b(?:connectionId|operationId)="([^"]+)"/g;
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(processXml))) {
    if (!ids.includes(match[1])) {
      ids.push(match[1]);
    }
  }
  return ids;
}

// Runtime cloud to attach a new account's cloud runtime to, per environment
// classification — e.g. { TEST: "<cloud id>" }. When unset, the setup picks
// the first cloud whose name matches the classification ("Test" for TEST,
// anything else for PROD), falling back to the first cloud listed.
export const BOOMI_CLOUD_IDS: Record<string, string> = {};

// Folder/query wraps matches in { result: [...] }; Folder create returns the
// created folder directly. Either way the id we want is the first "id" found.
// includeDeleted=false ignores query hits Boomi soft-deleted but still
// returns (deleted:true) — a deleted folder cannot hold new components, so
// the caller recreates it instead of reusing the tombstoned id.
export function extractFolderId(folderResult: unknown, includeDeleted = true): string | null {
  const parsed = deepParse(folderResult);

  if (parsed && typeof parsed === "object") {
    const direct = (parsed as { id?: unknown }).id;
    const directDeleted = (parsed as { deleted?: unknown }).deleted;
    if (typeof direct === "string" && direct && (includeDeleted || directDeleted !== true)) {
      return direct;
    }

    const results = (parsed as { result?: unknown }).result;
    if (Array.isArray(results) && results.length) {
      for (const entry of results) {
        if (!entry || typeof entry !== "object") {
          continue;
        }
        if (!includeDeleted && (entry as { deleted?: unknown }).deleted === true) {
          continue;
        }
        const id = (entry as { id?: unknown }).id;
        if (typeof id === "string" && id) {
          return id;
        }
      }
    }
  }

  return null;
}

export function extractJobBody(jobResult: unknown): unknown {
  if (!jobResult) {
    return jobResult;
  }

  const rawBody = deepParse((jobResult as {body ?: unknown}).body);

  if(rawBody && typeof rawBody === "object" &&
    typeof (rawBody as {statusCode?: unknown}).statusCode === "number" && "body" in (rawBody as Record<string, unknown>)
  ) {
   return deepParse((rawBody as {body?:unknown}).body);
  }

  return rawBody;
}

export function collectLiveFolders(source: unknown): Array<{ id: string; name: string }> {
  const parsed = deepParse(source);
  const results = parsed && typeof parsed === "object" ? (parsed as { result?: unknown }).result : null;
  if (!Array.isArray(results)) {
    return [];
  }
  return results
    .filter((entry): entry is Record<string, unknown> => !!entry && typeof entry === "object")
    .filter((entry) => entry.deleted !== true)
    .map((entry) => ({
      id: typeof entry.id === "string" ? entry.id : "",
      name: typeof entry.name === "string" ? entry.name : ""
    }))
    .filter((folder) => !!folder.id && !!folder.name);
}

// The lookups below send with skipHttpError, so a refused or failed request
// (wrong token, no permission, Boomi down) comes back as an error body. Read
// as a list, that is empty, and the account would wrongly look like it has
// no environment. Only a real QueryResult counts as an answer.
export function requireQueryResult(source: unknown, what: string): unknown {
  const parsed = deepParse(source);
  const record = parsed && typeof parsed === "object" ? (parsed as { result?: unknown; numberOfResults?: unknown; message?: unknown }) : null;
  if (record && (Array.isArray(record.result) || typeof record.numberOfResults === "number")) {
    return parsed;
  }
  const detail =
    record && typeof record.message === "string" && record.message
      ? record.message
      : typeof source === "string" && source.replace(/<[^>]*>/g, " ").trim()
        ? source.replace(/<[^>]*>/g, " ").replace(/\s+/g, " ").trim().slice(0, 200)
        : "no answer";
  throw new Error(`Could not look up ${what}: ${detail}`);
}

export function pickCloudId(source: unknown, classification: string): string {
  if (BOOMI_CLOUD_IDS[classification]) {
    return BOOMI_CLOUD_IDS[classification];
  }

  const parsed = deepParse(source);
  const results = parsed && typeof parsed === "object" ? (parsed as { result?: unknown }).result : null;
  const clouds = (Array.isArray(results) ? results : [])
    .filter((entry): entry is Record<string, unknown> => !!entry && typeof entry === "object")
    .map((entry) => ({
      id: typeof entry.id === "string" ? entry.id : "",
      name: typeof entry.name === "string" ? entry.name : ""
    }))
    .filter((cloud) => !!cloud.id);

  // Hub clouds host API Management gateways, not integration runtimes — the
  // Singapore account lists "Singapore Hub Cloud" first, ahead of the
  // "Singapore Integration Cloud" a PROD runtime belongs on.
  const runtimeClouds = clouds.filter((cloud) => !/hub/i.test(cloud.name));
  const isTestCloud = (name: string) => /test/i.test(name);
  const match = runtimeClouds.find((cloud) =>
    classification === "TEST" ? isTestCloud(cloud.name) : !isTestCloud(cloud.name)
  );
  const chosen = match || runtimeClouds[0] || clouds[0];
  if (!chosen) {
    throw new Error("No runtime cloud is available to this account.");
  }

  logInfo("account-setup.cloud_selected", { classification, cloud: chosen, available: clouds });
  return chosen.id;
}

// Boomi assigns the package id when the component is packaged; deploying is
// a separate step that puts that package into an environment.
export function extractPackageId(packageResult: unknown): string {
  const parsed = deepParse(packageResult);
  const packageId =
    parsed && typeof parsed === "object" ? (parsed as { packageId?: unknown }).packageId : null;

  if (typeof packageId !== "string" || !packageId) {
    throw new Error("Package ID not found in PackagedComponent response.");
  }

  return packageId;
}

// Every non-deleted id in a Folder/query result, not just the first.
export function extractFolderIds(folderResult: unknown): string[] {
  const parsed = deepParse(folderResult);
  const ids: string[] = [];
  if (parsed && typeof parsed === "object") {
    const results = (parsed as { result?: unknown }).result;
    if (Array.isArray(results)) {
      results.forEach((entry) => {
        if (!entry || typeof entry !== "object") {
          return;
        }
        if ((entry as { deleted?: unknown }).deleted === true) {
          return;
        }
        const id = (entry as { id?: unknown }).id;
        if (typeof id === "string" && id) {
          ids.push(id);
        }
      });
    }
  }
  return ids;
}
