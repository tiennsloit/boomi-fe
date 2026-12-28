// The account's API gateway (API Service component): finding or creating it,
// and adding, renaming and removing the routes it publishes.
// No screen code. Moved out of index.ts unchanged.

import { chunkArray, logError, logInfo } from "./util";
import {
  BOOMI_BULK_MAX_ITEMS,
  buildComponentBulkGetRequest,
  buildComponentGetRequest,
  buildComponentPostRequest,
  getBoomiApiServiceName,
  getBoomiTemplateRootFolderName
} from "./boomi-requests";
import type {
  ApiOperation,
  ApiRoute,
  ApiServiceCandidate,
  ProviderContext,
  XeroProcessItem
} from "./types";
import { executeBoomiRequestLogged } from "./boomi-api";
import {
  ApiGatewayNotFoundError,
  collectApiRoutes,
  collectApiServiceCandidates,
  collectProviderOperations,
  findRouteForProcess,
  getApiServerUrl,
  getBoomiApiServicesFolderName,
  pickApiServiceCandidate
} from "./boomi-replies";
import { ensureFolder, loadProcessesByIds } from "./components";
import {
  collectElementsByLocalName,
  findElementByLocalNames,
  getComponentVersion,
  parseXmlDocument,
  serializeXmlNode
} from "./boomi-xml";
import { state } from "./state";

// HTTP method the API Service route exposes. The process's listen operation
// stays GET; the route overrides it so the gateway accepts an upload.
export const ROUTE_HTTP_METHOD = "POST";

// Bulk GET is capped at BOOMI_BULK_MAX_ITEMS ids per call, so the
// webservice ids are read a batch at a time. Every batch is read, so a
// duplicate API Service in an earlier batch cannot hide the real one.
export async function findWebserviceComponentIdViaBulk(
  componentIds: string[],
  accountId: string,
  stepPrefix: string,
  pendingMessage: string
): Promise<string> {
  const batches = chunkArray(componentIds, BOOMI_BULK_MAX_ITEMS);
  const candidates: ApiServiceCandidate[] = [];

  for (let batchIndex = 0; batchIndex < batches.length; batchIndex += 1) {
    const bulkResultXml: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.component-bulk-get.batch-${batchIndex + 1}-of-${batches.length}`,
      buildComponentBulkGetRequest(batches[batchIndex]),
      pendingMessage
    );
    if (typeof bulkResultXml !== "string") {
      throw new Error("Unexpected bulk-get response format.");
    }
    candidates.push(...collectApiServiceCandidates(bulkResultXml, accountId));
  }

  const chosen = pickApiServiceCandidate(candidates);
  if (!chosen) {
    throw new ApiGatewayNotFoundError(`No deployed API gateway found for account "${accountId}".`);
  }
  return chosen;
}

// The one "API Services" folder under the account-id root, created on first
// use. Every provider's processes/connections and the single API Service all
// live under it, so the account stays tidy instead of one folder per provider.
export async function ensureApiServicesFolder(
  stepPrefix: string,
  pendingMessage: string
): Promise<{ folderId: string; folderName: string; folderFullPath: string }> {
  const rootFolderName = getBoomiTemplateRootFolderName();
  const apiServicesFolderName = getBoomiApiServicesFolderName();

  const rootFolderId = await ensureFolder(rootFolderName, "", `${stepPrefix}.root-folder`, pendingMessage);
  const apiServicesFolderId = await ensureFolder(
    apiServicesFolderName,
    rootFolderId,
    `${stepPrefix}.api-services-folder`,
    pendingMessage
  );
  return {
    folderId: apiServicesFolderId,
    folderName: apiServicesFolderName,
    folderFullPath: `${rootFolderName}/${apiServicesFolderName}`
  };
}

// Clones the existing <route> for sourceProcessId (same overrides/name/
// description as the template) and adds it back with the new urlPath and
// pointing at the newly copied+packaged process — the mechanism behind
// "Add API Endpoint".
//
// A provider that has never published a route has nothing to clone (this is
// the first-ever template for Xero/Dynamics — only Salesforce was seeded by
// the bootstrap). Instead of failing with "No existing API route found…",
// seed a route from scratch with the bootstrap's shape; the provider tag
// supplies the objectName, exactly as buildNewWebserviceXml does.
export function buildAddApiRouteXml(
  webserviceComponentXml: string,
  sourceProcessId: string,
  newProcessId: string,
  newUrlPath: string,
  providerTag?: string
): string {
  const doc = parseXmlDocument(webserviceComponentXml);
  const restApiEl = findElementByLocalNames(doc, ["restApi"]);

  if (!restApiEl) {
    throw new Error("restApi element not found in webservice component XML.");
  }

  const candidates = restApiEl.getElementsByTagName("*");
  let templateRoute: Element | null = null;

  for (let index = 0; index < candidates.length; index += 1) {
    const element = candidates[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (localName === "route" && element.getAttribute("processId") === sourceProcessId) {
      templateRoute = element;
      break;
    }
  }

  if (!templateRoute) {
    // No route to clone: seed one. Use any existing route as the insertion
    // anchor when there is one, else append straight into <restApi>.
    const anyRoute = collectElementsByLocalName(restApiEl, "route")[0] || null;
    const anchorParent = anyRoute ? anyRoute.parentNode : restApiEl;
    const anchorNext = anyRoute ? anyRoute.nextSibling : null;

    if (!anchorParent) {
      throw new Error("restApi element has no parent to attach the new route to.");
    }

    const seeded = doc.createElement("route");
    seeded.setAttribute("processId", newProcessId);
    const seededOverrides = doc.createElement("overrides");
    seededOverrides.setAttribute("exactMatch", "true");
    seededOverrides.setAttribute("httpMethod", ROUTE_HTTP_METHOD);
    seededOverrides.setAttribute("inputProfileKey", "");
    seededOverrides.setAttribute("inputType", "");
    seededOverrides.setAttribute("objectName", providerTag || "");
    seededOverrides.setAttribute("outputProfileKey", "");
    seededOverrides.setAttribute("outputType", "");
    seededOverrides.setAttribute("urlPath", newUrlPath);
    seeded.appendChild(seededOverrides);
    const seededName = doc.createElement("name");
    seededName.appendChild(doc.createTextNode("_"));
    seeded.appendChild(seededName);
    seeded.appendChild(doc.createElement("description"));

    anchorParent.insertBefore(seeded, anchorNext);

    ensureApiServiceMetaInfo(doc);
    const seededXml = serializeXmlNode(doc);
    if (!collectApiRoutes(seededXml).some((route) => route.processId === newProcessId && route.urlPath === newUrlPath)) {
      throw new Error(`The seeded route "${newUrlPath}" did not survive serialization.`);
    }
    return seededXml;
  }

  const clone = templateRoute.cloneNode(true) as Element;
  const overridesEl = findElementByLocalNames(clone, ["overrides"]);

  if (!overridesEl) {
    throw new Error("overrides element not found on the template route.");
  }

  const parent = templateRoute.parentNode;

  if (!parent) {
    throw new Error("The template API route has no parent element.");
  }

  // The new route invokes the copy, not the source process the template
  // route was cloned from.
  clone.setAttribute("processId", newProcessId);
  overridesEl.setAttribute("urlPath", newUrlPath);
  // The gateway takes the file as a POST while the process's own operation
  // stays GET, so the route overrides the HTTP method.
  overridesEl.setAttribute("httpMethod", ROUTE_HTTP_METHOD);

  // Next to the route it was cloned from, rather than appended to <restApi>.
  // Routes are found by searching every descendant, so they are not
  // necessarily direct children of <restApi> — appending there drops the new
  // one outside whatever container holds the others, and Boomi discards it
  // when the component is saved. Nothing fails: the gateway redeploys
  // carrying only the routes it already had, so the endpoint that answers is
  // still the template's rather than the urlPath just typed in.
  parent.insertBefore(clone, templateRoute.nextSibling);

  ensureApiServiceMetaInfo(doc);

  const xml = serializeXmlNode(doc);

  // Same guarantee the removal path gives: prove locally that the payload
  // really carries the new route, so a failure afterwards can only mean
  // Boomi did not store what was sent.
  if (!collectApiRoutes(xml).some((route) => route.processId === newProcessId && route.urlPath === newUrlPath)) {
    throw new Error(`The new route "${newUrlPath}" did not survive serialization.`);
  }

  return xml;
}

// Published API Title / Version Number live on <metaInfo title version>.
// Both are required: without them Boomi still saves and deploys the API
// Service, but the gateway serves none of it (404 on every route and on
// openapi.json). Fill in whichever is missing on every save, so a service
// created before this was set repairs itself the next time a route changes.
export function ensureApiServiceMetaInfo(doc: Document): void {
  const webserviceEl = findElementByLocalNames(doc, ["webservice"]);

  if (!webserviceEl) {
    return;
  }

  let metaInfoEl = findElementByLocalNames(webserviceEl, ["metaInfo"]);

  if (!metaInfoEl) {
    metaInfoEl = doc.createElementNS(null, "metaInfo");
    metaInfoEl.appendChild(doc.createElementNS(null, "description"));
    metaInfoEl.appendChild(doc.createElementNS(null, "termsOfService"));

    // Schema order: restApi, soapApi, odataApi, then metaInfo.
    const before =
      findElementByLocalNames(webserviceEl, ["odataApi"]) ||
      findElementByLocalNames(webserviceEl, ["soapApi"]) ||
      findElementByLocalNames(webserviceEl, ["restApi"]);

    if (before && before.parentNode === webserviceEl) {
      webserviceEl.insertBefore(metaInfoEl, before.nextSibling);
    } else {
      webserviceEl.appendChild(metaInfoEl);
    }
  }

  if (!(metaInfoEl.getAttribute("title") || "").trim()) {
    const componentName = doc.documentElement ? doc.documentElement.getAttribute("name") || "" : "";
    metaInfoEl.setAttribute("title", componentName || getBoomiApiServiceName());
  }

  if (!(metaInfoEl.getAttribute("version") || "").trim()) {
    metaInfoEl.setAttribute("version", "1.0");
  }
}

// Renames one route's urlPath in place: same process, same overrides, same
// position in the list — only the path segment changes.
export function buildRenameApiRouteXml(
  webserviceComponentXml: string,
  processId: string,
  currentUrlPath: string,
  newUrlPath: string
): string {
  const doc = parseXmlDocument(webserviceComponentXml);
  const restApiEl = findElementByLocalNames(doc, ["restApi"]);

  if (!restApiEl) {
    throw new Error("restApi element not found in webservice component XML.");
  }

  let renamed = false;

  collectElementsByLocalName(restApiEl, "route").forEach((routeEl) => {
    if (renamed || routeEl.getAttribute("processId") !== processId) {
      return;
    }

    const overridesEl = findElementByLocalNames(routeEl, ["overrides"]);

    // Two routes can share a process, so the current path identifies which.
    if (!overridesEl || (overridesEl.getAttribute("urlPath") || "") !== currentUrlPath) {
      return;
    }

    overridesEl.setAttribute("urlPath", newUrlPath);
    renamed = true;
  });

  if (!renamed) {
    throw new Error(`No route "${currentUrlPath}" found for process ${processId}.`);
  }

  ensureApiServiceMetaInfo(doc);

  return serializeXmlNode(doc);
}

// Boomi refuses to save the API Service component while any route points at
// a process that no longer exists, so one stale route blocks every later
// edit — including removing a different route entirely.
export async function findStaleRoutes(routes: ApiRoute[], stepPrefix: string, pendingMessage: string): Promise<ApiRoute[]> {
  const processIds = Array.from(new Set(routes.map((route) => route.processId)));

  if (!processIds.length) {
    return [];
  }

  const items: XeroProcessItem[] = await loadProcessesByIds(processIds, stepPrefix, pendingMessage);
  const alive = new Set(items.map((item) => item.id));
  return routes.filter((route) => !alive.has(route.processId));
}

// The process's current urlPath segment (e.g. "uploadFile"), taken from the
// route that invokes it — used as the "Add API Endpoint" placeholder.
export function getOriginalUrlPathSegment(item: XeroProcessItem, context: ProviderContext): string {
  const route = findRouteForProcess(item.id, context.routes);

  if (route && route.urlPath) {
    return route.urlPath;
  }

  const operation = collectProviderOperations(state.openApiSpec, context.tag).find(
    (candidate) => candidate.summary.trim().toLowerCase() === item.name.trim().toLowerCase()
  );

  return operation ? operation.label : item.name;
}

// openapi.json publishes the path shape for a provider, so the URL for a
// route the spec has not caught up with is that same shape with this route's
// own urlPath swapped in.
export function buildApiPathForRoute(route: ApiRoute, tag: string): string {
  if (!route.urlPath) {
    return "";
  }

  const operations = collectProviderOperations(state.openApiSpec, tag);
  const sample = operations.find((operation) => operation.label === route.urlPath) || operations[0];

  // The spec's own shape when it has one. A route the spec has not caught up
  // with still knows the segment before its urlPath: that is its objectName.
  const prefix = sample
    ? sample.path.slice(0, sample.path.length - sample.label.length)
    : route.objectName
      ? `/${route.objectName}/`
      : "";

  return prefix ? `${prefix}${route.urlPath}` : "";
}

export function buildApiUrlForRoute(route: ApiRoute, context: ProviderContext): string {
  const serverUrl = getApiServerUrl(state.openApiSpec);
  const path = buildApiPathForRoute(route, context.tag);

  return serverUrl && path ? `${serverUrl}${path}` : "";
}

// One API URL row per route, built from the routes themselves rather than
// from openapi.json. The gateway is the authority on what a connection
// answers on; the spec is a published snapshot that lags behind it, so a
// route added by "Add API Endpoint" is missing from the spec until it is
// regenerated.
export function buildRouteOperations(routes: ApiRoute[], tag: string): ApiOperation[] {
  return routes
    .filter((route) => route.urlPath)
    .map((route) => ({
      label: route.urlPath,
      path: buildApiPathForRoute(route, tag),
      summary: ""
    }));
}

// Writes the route-stripped gateway back and proves the route is gone: from
// the update's own echo of what Boomi stored, then from a fresh read.
export async function updateGatewayRoutes(
  gatewayComponentId: string,
  xml: string,
  sourceVersion: string,
  item: XeroProcessItem,
  removedUrlPaths: string[]
): Promise<void> {
  const pendingMessage = `Removing the API route for "${item.name}"...`;

  const updateResult: unknown = await executeBoomiRequestLogged(
    "delete-connection.webservice-update",
    buildComponentPostRequest(gatewayComponentId, xml),
    pendingMessage
  );

  // The update echoes back the component Boomi stored, which is the most
  // direct evidence of what was saved — a later GET could also be
  // answered from a stale read.
  if (typeof updateResult === "string") {
    logInfo("delete-connection.update_response", {
      sourceVersion,
      savedVersion: getComponentVersion(updateResult),
      routesSaved: collectApiRoutes(updateResult).length,
      routeStillPresent: collectApiRoutes(updateResult).some((route) => route.processId === item.id)
    });
  } else {
    logError("delete-connection.update_response_unreadable", { updateResult });
  }

  const verifyXml: unknown = await executeBoomiRequestLogged(
    "delete-connection.webservice-verify",
    buildComponentGetRequest(gatewayComponentId),
    `Verifying the API route for "${item.name}" is gone...`
  );
  if (typeof verifyXml !== "string") {
    throw new Error("Unexpected webservice component response format.");
  }

  const survivors = collectApiRoutes(verifyXml).filter((route) => route.processId === item.id);

  if (survivors.length) {
    logError("delete-connection.route_still_present", {
      processId: item.id,
      gatewayComponentId,
      sourceVersion,
      readBackVersion: getComponentVersion(verifyXml),
      routesReadBack: collectApiRoutes(verifyXml).length,
      urlPaths: survivors.map((route) => route.urlPath)
    });
    throw new Error(
      `The API route for "${item.name}" is still on the gateway after the update ` +
        `(${survivors.map((route) => route.urlPath).join(", ")}). Nothing was deleted.`
    );
  }

  logInfo("delete-connection.route_verified", { processId: item.id, gatewayComponentId, removedUrlPaths });
}
