// Boomi platform API: the URLs for the current account and the requests sent to them.
// Builds requests only; boomi-api.ts sends them.
// Moved out of index.ts unchanged.

import { state } from "./state";
import type { BoomiSendRequest } from "./types";

export const BOOMI_LIVE_API_ROOT = "https://api.boomi.com/api/rest/v1";

// Boomi's Component/bulk endpoint rejects more than 5 items per request
// ("You have exceeded the limit of 5 requests allowed for the Bulk
// Operation") — component ids for /bulk must be sent in batches this size.
export const BOOMI_BULK_MAX_ITEMS = 5;

// The account id is everything after the "@" of the logged-in user's mail:
// "ab@customer1.com" -> "customer1.com". Same in npm run dev and the build.
// A user id with no "@" is the Boomi platform's own form, "<accountId>.<atom>"
// ("acme-ABC123.XYZ789"): its account id stops at the first dot, since
// the trailing atom segment is rejected as part of the account path.
// A mail whose domain ends in such an atom segment, exactly six uppercase
// letters or digits ("user@acme-ABC123.ABC123"), has it dropped too:
// "acme-ABC123". Ordinary domains ("customer1.com") are kept whole.
export function getBoomiAccountId(): string {
  // Typed on the setup form by a user whose mail domain is not the account's.
  if (state.accountIdOverride) {
    return state.accountIdOverride;
  }
  const mail = state.currentUser && state.currentUser.mail ? state.currentUser.mail : "";
  if (!mail.includes("@")) {
    return mail.split(".")[0] || "";
  }
  return (mail.split("@")[1] || "").replace(/\.[A-Z0-9]{6}$/, "");
}

// Built per call: the account id is only known once the user has loaded.
export function getBoomiBaseUrl(): string {
  return `${BOOMI_LIVE_API_ROOT}/${getBoomiAccountId()}`;
}

export function getBoomiComponentUrl(): string {
  return `${getBoomiBaseUrl()}/Component`;
}

export function getBoomiPackagedComponentUrl(): string {
  return `${getBoomiBaseUrl()}/PackagedComponent`;
}

export function getBoomiComponentBulkUrl(): string {
  return `${getBoomiComponentUrl()}/bulk`;
}

export function getBoomiComponentMetadataUrl(): string {
  return `${getBoomiBaseUrl()}/ComponentMetadata`;
}

export function getBoomiPackagedComponentQueryUrl(): string {
  return `${getBoomiPackagedComponentUrl()}/query`;
}

export function getBoomiComponentMetadataQueryUrl(): string {
  return `${getBoomiComponentMetadataUrl()}/query`;
}

export function getBoomiDeployedPackageUrl(): string {
  return `${getBoomiBaseUrl()}/DeployedPackage`;
}

export function getBoomiDeploymentQueryUrl(): string {
  return `${getBoomiBaseUrl()}/Deployment/query`;
}

export function getBoomiProcessQueryUrl(): string {
  return `${getBoomiBaseUrl()}/Process/query`;
}

export function getBoomiEnvironmentQueryUrl(): string {
  return `${getBoomiBaseUrl()}/Environment/query`;
}

// The Shared Web Server lives on a specific Atom, which is not portable
// across accounts — a hardcoded id 400s on any account but the one it was
// copied from. atomId is resolved per account by findSharedWebServerAtomId.
export function getBoomiSharedWebServerUrl(atomId: string): string {
  return `${getBoomiBaseUrl()}/SharedWebServer/${atomId}`;
}

export function getBoomiAtomQueryUrl(): string {
  return `${getBoomiBaseUrl()}/Atom/query`;
}

 export function buildOnlineAtomQueryRequest(): BoomiSendRequest {
  return {
    url: getBoomiAtomQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    // Match any ONLINE atom, not a hardcoded name — the account's atom is
    // named "runtime-dev-cloud", not "Test", and this account has exactly one.
    body: JSON.stringify({
      QueryFilter: {
        expression: { operator: "EQUALS", property: "status", argument: ["ONLINE"] }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

export function getBoomiFolderUrl(): string {
  return `${getBoomiBaseUrl()}/Folder`;
}

export function getBoomiFolderQueryUrl(): string {
  return `${getBoomiFolderUrl()}/query`;
}

// "Create Template" files new components under a root folder named after
// the Boomi account id (derived from the logged-in user's mail domain,
// never hardcoded), not a Training-<user> folder. The root folder is created on demand when it does
// not exist yet; only the provider subfolder underneath it is looked up or
// created as before.
export function getBoomiTemplateRootFolderName(): string {
  return getBoomiAccountId();
}

export function buildFolderQueryRequest(name: string, parentId?: string): BoomiSendRequest {
  const nameFilter = { argument: [name], operator: "EQUALS", property: "name" };
  const filter = parentId
    ? {
        operator: "and",
        nestedExpression: [nameFilter, { argument: [parentId], operator: "EQUALS", property: "parentId" }]
      }
    : nameFilter;

  return {
    url: getBoomiFolderQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({ QueryFilter: { expression: filter } }),
    skipHttpError: true,
    outputBody: true
  };
}

// No id in the body: Boomi assigns one and returns it as the created
// Folder's own "id", same create-by-omission convention as Component.
export function buildFolderCreateRequest(name: string, parentId: string): BoomiSendRequest {
  return {
    url: getBoomiFolderUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({ name, parentId }),
    skipHttpError: true,
    outputBody: true
  };
}

// "<baseUrl>/ws/rest/<accountId>": the API Service's root, every route
// lives under it.
export function getApiGatewayAccountUrl(): string {
  if (!state.currentApiGatewayBaseUrl) {
    throw new Error("The API gateway base URL is unknown: the Shared Web Server settings have no baseUrl.");
  }
  return `${state.currentApiGatewayBaseUrl.replace(/\/+$/, "")}/ws/rest/${getBoomiAccountId()}`;
}

export function getOpenApiSpecUrl(): string {
  return `${getApiGatewayAccountUrl()}/openapi.json`;
}

// After a template is created its OAuth2 connection has no token yet. Boomi
// keeps the token under the connection's accessTokenKey and copies share that
// key, so one person generates it once here and every connection made from the
// template reuses it. Generate only exists in the Boomi UI, so point the
// admin there. The link opens the connection directly; the folder path and the
// Component Explorer's "id:<componentId>" search (with a copy button) are the
// fallback if Boomi does not honour it.
// Opens one component in the Boomi Build page. Format copied from a
// component opened there; without an id it is just the Build page.
export function getBoomiBuildComponentUrl(componentId: string): string {
  const buildUrl = `https://platform.boomi.com/AtomSphere.html#build;accountId=${encodeURIComponent(getBoomiAccountId())}`;
  return componentId
    ? `${buildUrl};components=${encodeURIComponent(componentId)};componentIdOnFocus=${encodeURIComponent(componentId)}`
    : buildUrl;
}

export function getBoomiOAuthCallbackUrl(): string {
  return `https://platform.boomi.com/account/${getBoomiAccountId()}/oauth2/callback`;
}

export function getBoomiDefaultHeaders(accept: string): Record<string, string> {
  if (!state.currentBoomiAuthHeader) {
    throw new Error(
      `No Boomi API token for account "${getBoomiAccountId()}" yet — it comes from the master account record or the setup form.`
    );
  }
  return {
    Authorization: state.currentBoomiAuthHeader,
    Accept: accept
  };
}

// The customer's API gateway spec. Its Basic credentials are the Shared Web
// Server username and token loaded on the User tab.
export function buildOpenApiSpecRequest(authorization: string): BoomiSendRequest {
  return {
    url: getOpenApiSpecUrl(),
    method: "GET",
    headers: {
      Authorization: authorization,
      Accept: "application/json"
    },
    skipHttpError: true,
    outputBody: true
  };
}

export function buildApiGatewayAuthHeader(): string | null {
  if (!state.currentBoomiUsername || !state.currentBoomiToken) {
    return null;
  }

  return `Basic ${btoa(`${state.currentBoomiUsername}:${state.currentBoomiToken}`)}`;
}

export function buildEnvironmentQueryRequest(): BoomiSendRequest {
  return {
    url: getBoomiEnvironmentQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          argument: [state.currentEnvironmentClassification],
          operator: "EQUALS",
          property: "classification"
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// Platform API token usernames are "BOOMI_TOKEN.<email>"; accept the email
// with or without that prefix.
export function buildAccountAuthHeader(adminEmail: string, apiToken: string): string {
  const email = adminEmail.replace(/^BOOMI_TOKEN\./, "");
  return `Basic ${btoa(`BOOMI_TOKEN.${email}:${apiToken}`)}`;
}

export function buildBoomiJsonRequest(path: string, body: unknown): BoomiSendRequest {
  return {
    url: `${getBoomiBaseUrl()}/${path}`,
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify(body),
    skipHttpError: true,
    outputBody: true
  };
}

// The gateway's routes already name the exact processes to show, so they are
// fetched by id. A single id still needs a grouping operator, and "and" over
// one term is equivalent to "or".
export function buildProcessQueryByIdsRequest(processIds: string[]): BoomiSendRequest {
  return {
    url: getBoomiProcessQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          operator: processIds.length > 1 ? "or" : "and",
          nestedExpression: processIds.map((processId) => ({
            operator: "EQUALS",
            property: "id",
            argument: [processId]
          }))
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

export function buildComponentGetRequest(componentId: string): BoomiSendRequest {
  return {
    url: `${getBoomiComponentUrl()}/${encodeURIComponent(componentId)}`,
    method: "GET",
    headers: getBoomiDefaultHeaders("application/xml"),
    skipHttpError: true,
    outputBody: true
  };
}

export function buildComponentPostRequest(componentId: string, body: string): BoomiSendRequest {
  return {
    url: `${getBoomiComponentUrl()}/${encodeURIComponent(componentId)}`,
    method: "POST",
    contentType: "application/xml",
    headers: { ...getBoomiDefaultHeaders("application/xml"), "Content-Type": "application/xml" },
    body,
    skipHttpError: true,
    outputBody: true
  };
}

// No id in the URL: Boomi treats this as a create, not an update — this is
// how Copy Process turns the fetched XML into a brand new component.
export function buildComponentCreateRequest(body: string): BoomiSendRequest {
  return {
    url: getBoomiComponentUrl(),
    method: "POST",
    contentType: "application/xml",
    headers: { ...getBoomiDefaultHeaders("application/xml"), "Content-Type": "application/xml" },
    body,
    skipHttpError: true,
    outputBody: true
  };
}

// Packages a component so it has a deployable version. Omitting
// packageVersion makes Boomi generate one from the component's revision —
// the only safe option for a component that already has packages, since a
// packageVersion that already exists is rejected.
export function buildPackagedComponentRequest(componentId: string, packageVersion?: string): BoomiSendRequest {
  const body: Record<string, string> = { componentId };

  if (packageVersion) {
    body.packageVersion = packageVersion;
    body.notes = packageVersion === "1.0.0" ? "Initial release package via API" : `Package ${packageVersion} via API`;
  } else {
    body.notes = "Package via API";
  }

  return {
    url: getBoomiPackagedComponentUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify(body),
    skipHttpError: true,
    outputBody: true
  };
}

// DeployedPackage is the current deployment object — the older Deployment
// object it replaced is deprecated for creates.
export function buildDeployedPackageRequest(environmentId: string, packageId: string, notes: string): BoomiSendRequest {
  return {
    url: getBoomiDeployedPackageUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({ environmentId, packageId, notes }),
    skipHttpError: true,
    outputBody: true
  };
}

// Every package built from one component. DELETE is keyed by packageId, so
// removing a process's packages starts here.
export function buildPackagedComponentQueryRequest(componentId: string): BoomiSendRequest {
  return {
    url: getBoomiPackagedComponentQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: { argument: [componentId], operator: "EQUALS", property: "componentId" }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// The path id is the packageId, not the componentId — this removes one
// package version and leaves the component itself in place.
export function buildPackagedComponentDeleteRequest(packageId: string): BoomiSendRequest {
  return {
    url: `${getBoomiPackagedComponentUrl()}/${encodeURIComponent(packageId)}`,
    method: "DELETE",
    headers: getBoomiDefaultHeaders("application/json"),
    skipHttpError: true,
    outputBody: true
  };
}

// Which deployments a component currently has, so they can be undeployed —
// Boomi refuses to delete a package that is still in use.
export function buildDeploymentQueryByComponentRequest(componentId: string): BoomiSendRequest {
  return {
    url: getBoomiDeploymentQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          operator: "and",
          nestedExpression: [
            { argument: [componentId], operator: "EQUALS", property: "componentId" },
            { argument: ["true"], operator: "EQUALS", property: "current" }
          ]
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// Undeploys one deployment; the path id is the deploymentId.
export function buildDeployedPackageDeleteRequest(deploymentId: string): BoomiSendRequest {
  return {
    url: `${getBoomiDeployedPackageUrl()}/${encodeURIComponent(deploymentId)}`,
    method: "DELETE",
    headers: getBoomiDefaultHeaders("application/json"),
    skipHttpError: true,
    outputBody: true
  };
}

// Finds every currently-deployed webservice (API Service) component — the
// candidates for "which webservice owns the account's API routes".
export function buildDeploymentQueryRequest(): BoomiSendRequest {
  return {
    url: getBoomiDeploymentQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          operator: "and",
          nestedExpression: [
            { argument: ["webservice"], operator: "EQUALS", property: "componentType" },
            { argument: ["true"], operator: "EQUALS", property: "current" }
          ]
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// ComponentMetadata/query for every webservice component in the account,
// deployed or not. Deployment/query (buildDeploymentQueryRequest) only ever
// sees DEPLOYED webservices, so an API Service that exists but is undeployed
// is invisible to it; this is the fallback that finds those. deleted=false
// skips tombstoned components Boomi still returns.
export function buildWebserviceMetadataQueryRequest(): BoomiSendRequest {
  return {
    url: getBoomiComponentMetadataQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          operator: "and",
          nestedExpression: [
            { argument: ["webservice"], operator: "EQUALS", property: "type" },
            { argument: ["false"], operator: "EQUALS", property: "deleted" }
          ]
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// Bulk GET returns an XML BulkResult with one <bns:response> per requested
// id — used to scan many webservice components at once for the one whose
// urlPath matches this account, without fetching each individually. The
// request body is JSON, but the endpoint only supports XML responses —
// Accept: application/json gets a 406 "Invalid media type" back.
export function buildComponentBulkGetRequest(componentIds: string[]): BoomiSendRequest {
  return {
    url: getBoomiComponentBulkUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/xml"),
    body: JSON.stringify({
      type: "GET",
      request: componentIds.map((id) => ({ id }))
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// The single API Service every provider shares. Its urlPath is the
// account id, so the base URL is /ws/rest/<accountId> and each provider's
// routes hang under it; named after the account so there is exactly one.
export function getBoomiApiServiceName(): string {
  return `API Service ${getBoomiAccountId()}`;
}

export function buildProcessMetadataByIdsRequest(componentIds: string[]): BoomiSendRequest {
  return {
    url: getBoomiComponentMetadataQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          operator: "and",
          nestedExpression: [
            { argument: ["true"], operator: "EQUALS", property: "currentVersion" },
            {
              operator: "or",
              nestedExpression: componentIds.map((id) => ({ argument: [id], operator: "EQUALS", property: "componentId" }))
            }
          ]
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

// ComponentMetadata/query for this provider's "<Label> Template Process",
// matched by exact name among process components. Create Template authors it
// under that exact name, so this finds the template directly even when the
// gateway publishes no route for the provider yet — which is exactly the
// case right after the tombstone fix dropped the dead API Services and a
// fresh empty one was created. The query is restricted to currentVersion=
// true rows: Boomi returns one metadata row per version and keeps a deleted
// component's old versions at deleted=false, so without that filter — and
// the same currentVersion check in collectNewestProcessMetadataIds — a
// template deleted in the UI would still be listed as live.
export function buildTemplateProcessMetadataQueryRequest(templateName: string): BoomiSendRequest {
  return {
    url: getBoomiComponentMetadataQueryUrl(),
    method: "POST",
    contentType: "application/json",
    headers: getBoomiDefaultHeaders("application/json"),
    body: JSON.stringify({
      QueryFilter: {
        expression: {
          operator: "and",
          nestedExpression: [
            { argument: ["process"], operator: "EQUALS", property: "type" },
            { argument: ["false"], operator: "EQUALS", property: "deleted" },
            // Only the current version: a component deleted in the UI keeps
            // non-current rows at deleted=false, so without this they would
            // be listed as live processes.
            { argument: ["true"], operator: "EQUALS", property: "currentVersion" }
          ]
        }
      }
    }),
    skipHttpError: true,
    outputBody: true
  };
}

export function buildSharedWebServerGetRequest(atomId: string): BoomiSendRequest {
  return {
    url: getBoomiSharedWebServerUrl(atomId),
    method: "GET",
    headers: getBoomiDefaultHeaders("application/xml"),
    skipHttpError: true,
    outputBody: true
  };
}

export function buildSharedWebServerPostRequest(atomId: string, body: string): BoomiSendRequest {
  return {
    url: getBoomiSharedWebServerUrl(atomId),
    method: "POST",
    contentType: "application/xml",
    headers: { ...getBoomiDefaultHeaders("application/xml"), "Content-Type": "application/xml" },
    body,
    skipHttpError: true,
    outputBody: true
  };
}
