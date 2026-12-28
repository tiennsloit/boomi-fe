import {
  BOOMI_MASTER_ACCOUNT_ID,
  BOOMI_MASTER_API_TOKEN,
  BOOMI_MASTER_USER_EMAIL,
  PRODUCTION_SETUP_USER_EMAIL,
  TEST_ONLY_SETUP_USER_EMAIL,
  CORPORATE_PROXY_URL,
  MISSING_ENV,
  RECORD_ENCRYPTION_KEY
} from "./constants";
import { decryptToken, encryptToken, isEncryptedToken } from "./record-crypto";
import {
  SHARED_WEB_SERVER_USER_NAME,
  addSharedWebServerUserToDoc,
  getSharedWebServerUserElements,
  listSharedWebServerUsers,
  setSharedWebServerUserToken,
  sharedWebServerUserHasToken,
  sharedWebServerUserName,
  sharedWebServerUserSuffix
} from "./shared-web-server-users";

(function () {
  interface MessagingClient {
    getLoggedinUser: () => Promise<unknown>;
    executeFlow: (request: { name: string; body: unknown }) => Promise<unknown>;
    getJobResult: (request: { jobId: string }) => Promise<unknown>;
  }

  interface MessagingLibrary {
    init: (options: { service: string }) => Promise<MessagingClient>;
  }

  interface DownstreamFailure {
    statusCode: number;
    message: string;
    raw: Record<string, unknown>;
  }

  interface LoggedInUser {
    firstName?: string;
    id?: string;
    mail?: string;
  }

  interface BoomiSendRequest {
    url: string;
    method: string;
    contentType?: string;
    headers?: Record<string, string>;
    body?: string;
    // "base64" marks body as an encoded binary payload, decoded back to raw
    // bytes before the request leaves the runtime.
    bodyEncoding?: "base64";
    skipHttpError?: boolean;
    outputBody?: boolean;
    enableProxy?: boolean;
    proxy?: Record<string, unknown> | null;
    // How long to wait for the job, in seconds (default 30). Stays in the UI:
    // buildBoomiFlowPayload does not send it.
    waitSeconds?: number;
  }

  interface XeroProcessItem {
    id: string;
    name: string;
    type: string;
    // Load Connection fills these from ComponentMetadata (Boomi ISO dates).
    createdDate?: string;
    modifiedDate?: string;
  }

  // One editable value discovered in the connection XML. Nothing about the
  // shape of a connector is hardcoded; labels are the XML's own names.
  interface OAuthField {
    // Element the value lives on. Matches the XML local name, except
    // "httpSettings" which is the connection root.
    source: "httpSettings" | "credentials" | "authorizationTokenEndpoint" | "accessTokenEndpoint" | "scope";
    // Attribute holding the value, or "" when it is the element's text.
    attribute: string;
    label: string;
    value: string;
  }

  // One operation exposed by the customer's API gateway for a provider. The
  // summary is the Boomi process name, so it drives both the process query and
  // the URL shown against each process.
  interface ApiOperation {
    label: string;
    path: string;
    summary: string;
  }

  interface Provider {
    // Tag as written in the OpenAPI spec, e.g. "salesforce".
    tag: string;
    // Display name shown in the dropdown, e.g. "Salesforce".
    label: string;
  }

  interface BoomiEnvironment {
    id: string;
    name: string;
    classification: string;
  }

  interface OAuthEncryptedStatus {
    accessTokenIsSet: boolean;
    clientSecretIsSet: boolean;
    isConfigured: boolean;
  }

  const BOOMI_LIVE_API_ROOT = "https://api.boomi.com/api/rest/v1";

  // Classification of the environment to deploy to. Defaults to TEST and is
  // replaced by whatever the account setup check finds (or the user picks on
  // the setup form), so a Production-only account deploys to PROD.
  let currentEnvironmentClassification = "TEST";

  // Runtime cloud to attach a new account's cloud runtime to, per environment
  // classification — e.g. { TEST: "<cloud id>" }. When unset, the setup picks
  // the first cloud whose name matches the classification ("Test" for TEST,
  // anything else for PROD), falling back to the first cloud listed.
  const BOOMI_CLOUD_IDS: Record<string, string> = {};

  // Master account records: "Customer Accounts/<accountId>/<accountId>-<apiToken>"
  // holds one child folder named after the admin email, since the platform API
  // needs both the email and the token to authenticate.
  const BOOMI_MASTER_LIVE_AUTH_HEADER = `Basic ${btoa(`${BOOMI_MASTER_USER_EMAIL}:${BOOMI_MASTER_API_TOKEN}`)}`;

  // The paths reported in <bns:encryptedValues>. Both must be isSet="true"
  // before the OAuth 2.0 credential fields are worth showing.


  const OAUTH_ACCESS_TOKEN_PATH = "//HttpSettings/OAuth2Settings/credentials/@accessToken";
  const OAUTH_CLIENT_SECRET_PATH = "//HttpSettings/OAuth2Settings/credentials/@clientSecret";

  // Boomi never returns real plaintext for these two — the GET value is
  // already the encrypted-at-rest blob. Resubmitting it unchanged on POST
  // still gets treated as "here is a new plaintext secret" and re-encrypted
  // into a different value every time, corrupting the credential. Only send
  // a value for these when the user actually typed a new one.
  const ENCRYPTED_CREDENTIAL_ATTRIBUTES = new Set(["accessToken", "clientSecret"]);

  // The <bns:encryptedValue path="..."> entry that describes each of them.
  const ENCRYPTED_CREDENTIAL_PATHS: Record<string, string> = {
    accessToken: OAUTH_ACCESS_TOKEN_PATH,
    clientSecret: OAUTH_CLIENT_SECRET_PATH
  };

  // "Create Connection" builds a new process by copying a template process,
  // the same way Copy Process copies a selected one. Set a provider tag to the
  // component id of a dedicated template process to use that instead of the
  // default, which is the first process the gateway already routes to for that
  // provider — e.g. { salesforce: "3f2a…" }.
  const TEMPLATE_PROCESS_IDS: Record<string, string> = {};

  // "Create Connection" picks its own provider rather than following the
  // dropdown above it. Each tag has to match the objectName the gateway's
  // routes use for that provider, which is also its OpenAPI tag.
  const CREATE_CONNECTION_PROVIDERS: Provider[] = [
    { tag: "salesforce", label: "Salesforce" },
    { tag: "xero", label: "Xero" },
    // Microsoft: one template per API. Graph puts the file in a SharePoint
    // document library; Dataverse stores it as a Note on a Dynamics record.
    { tag: "dynamics365graph", label: "Dynamics 365 Graph" },
    { tag: "dynamics365dataverse", label: "Dynamics 365 Dataverse" }
  ];

  const NO_OAUTH_CONNECTOR_LABEL = "No Oauth2 Connector";

  // Boomi's Component/bulk endpoint rejects more than 5 items per request
  // ("You have exceeded the limit of 5 requests allowed for the Bulk
  // Operation") — component ids for /bulk must be sent in batches this size.
  const BOOMI_BULK_MAX_ITEMS = 5;

  // "Test Upload File" posts the picked file straight at an API URL. Which
  // X-WSS-* headers it needs (fileName, id, or anything else) is discovered
  // per-connection from the process's own Groovy script — see
  // extractDynamicHeaderNames — so nothing is hardcoded here.
  const TEST_UPLOAD_CONTENT_TYPE = "application/pdf";

  // HTTP method the API Service route exposes. The process's listen operation
  // stays GET; the route overrides it so the gateway accepts an upload.
  const ROUTE_HTTP_METHOD = "POST";

  // How a new template authenticates to the provider.
  //  true  = Boomi's own OAuth2 connector holds and refreshes the token: the
  //          connection is OAUTH2 and the HTTP operation sends no Authorization
  //          header of its own. Callers of the gateway need only Boomi credentials.
  //  false = the earlier workaround: connection auth NONE, and the caller passes
  //          the provider token in X-WSS-accessToken, which the process turns
  //          into an Authorization header.
  const BOOMI_NATIVE_OAUTH2 = true;


  let client: MessagingClient | null = null;
  let providerSelect: HTMLSelectElement | null = null;
  let providerMessage: HTMLElement | null = null;
  let loadBtn: HTMLElement | null = null;
  let createBtn: HTMLElement | null = null;
  let createPanelEl: HTMLElement | null = null;
  let createTemplateBtn: HTMLElement | null = null;
  let createTemplatePanelEl: HTMLElement | null = null;
  let loadTemplatesBtn: HTMLElement | null = null;
  let loadTemplatesPanelEl: HTMLElement | null = null;
  let statusOutput: HTMLElement | null = null;
  let statusLine: HTMLElement | null = null;
  let loggedInUserEl: HTMLElement | null = null;
  let messagingLib: MessagingLibrary | null = null;
  let xeroResultsEl: HTMLElement | null = null;
  let xeroResultsLabelEl: HTMLElement | null = null;
  let xeroResultsListEl: HTMLElement | null = null;
  let oauthConnectionFormEl: HTMLElement | null = null;
  let oauthFormActionsEl: HTMLElement | null = null;
  let apiUrlListEl: HTMLElement | null = null;
  let testUploadSectionEl: HTMLElement | null = null;
  // Every API URL currently listed, kept for the "Test Boomi Connection"
  // section under Test Connection (which is built on demand, not with the list).
  let gatewayTestEntries: Array<{ label: string; url: string }> = [];
  let oauthFieldListEl: HTMLElement | null = null;
  let connectorMessageEl: HTMLElement | null = null;
  let connectorSectionEl: HTMLElement | null = null;
  let connectorToggleActionsEl: HTMLElement | null = null;
  let showConnectorBtn: HTMLButtonElement | null = null;
  // Fields currently rendered, paired positionally with their inputs.
  let oauthFields: OAuthField[] = [];
  let oauthFieldInputs: HTMLInputElement[] = [];
  let oauthUpdateBtn: HTMLElement | null = null;
  let oauthLoginBtn: HTMLElement | null = null;
  let oauthLoginResultEl: HTMLElement | null = null;
  let currentUser: LoggedInUser | null = null;
  let sharedWebServerXmlCache: string | null = null;
  // Last OpenAPI spec fetched from the customer's gateway; source of both the
  // provider list and the API URL rows.
  let openApiSpec: unknown = null;
  // The account's API Service component and the routes it publishes. The
  // process list is built from these routes rather than from openapi.json, so
  // a route appears as soon as it exists instead of waiting for the gateway's
  // spec to be regenerated.
  let currentApiGateway: ApiGateway | null = null;
  let currentApiRoutes: ApiRoute[] = [];
  let currentEnvironment: BoomiEnvironment | null = null;
  // The Atom hosting this account's Shared Web Server, discovered once (see
  // findSharedWebServerAtomId) rather than assumed.
  let currentSharedWebServerAtomId: string | null = null;
  // Shared Web Server credentials, reused as Basic auth for the API gateway.
  let currentBoomiUsername: string | null = null;
  let currentBoomiToken: string | null = null;
  let currentConnectionId: string | null = null;
  // Who may edit the connector on screen: "unknown" until checked, "own" when
  // no template uses it, "shared" when it belongs to a template.
  let currentConnectorOwnership: "unknown" | "own" | "shared" = "unknown";
  let currentConnectionXml: string | null = null;
  // The process the loaded connection belongs to — needed so a connector
  // update can also repackage that process, not the connection itself.
  let currentProcessId: string | null = null;
  // The Groovy script of the loaded connection's process (for its defaults).
  let currentProcessScriptText = "";
  // X-WSS-* header names (e.g. ["fileName", "id"]) the loaded process's
  // Groovy script actually reads. Empty until a process is loaded.
  let currentUploadHeaderNames: string[] = [];
  let userTokenDisplayEl: HTMLElement | null = null;
  let resetTokenBtn: HTMLButtonElement | null = null;
  let userPasswordStatusEl: HTMLElement | null = null;

  function nowIso(): string {
    return new Date().toISOString();
  }

  function logInfo(stage: string, details: unknown): void {
    console.log("[custom-ui-dev]", {
      time: nowIso(),
      stage,
      details: details || null
    });
  }

  function logError(stage: string, details: unknown): void {
    console.error("[custom-ui-dev]", {
      time: nowIso(),
      stage,
      details: details || null
    });
  }

  function getRuntimeHost(): string {
    const host = window.location && window.location.hostname ? window.location.hostname : "";
    if (host) {
      return host;
    }

    try {
      if (window.parent && window.parent !== window && window.parent.location) {
        return window.parent.location.hostname || "";
      }
    } catch (_err) {
      return "";
    }

    return "";
  }

  const runtimeHost = getRuntimeHost();
  const isLocalDevHost = runtimeHost === "localhost" || runtimeHost === "127.0.0.1";

  // Credentials for the logged-in user's account. There is no default: they
  // are set once the master account record is found or the setup form is
  // submitted, and any account call made before that fails loudly (see
  // getBoomiDefaultHeaders).
  let currentBoomiAuthHeader: string | null = null;
  let accountIdOverride = "";

  // The account a setup user chose to manage, kept for the browser session
  // (gone when the browser closes) so a reload keeps managing it.
  const MANAGED_ACCOUNT_STORAGE_KEY = "sdca.managedAccountId";
  const ACTING_USER_STORAGE_KEY = "sdca.actingUser";

  const OAUTH_TOKEN_STORAGE_KEY = "sdca.oauthLoginTokens";

  // Boomi returns a token saved on a connection only as an encrypted blob, so it
  // cannot be reused from there. The token from the last Login is remembered here
  // per connection and per user, for this browser session only, so a user does not
  // log in to the provider again for every test. A token the provider has expired
  // is rejected on use and replaced by the next Login.
  function readStoredOAuthToken(connectionId: string | null): string {
    if (!connectionId) {
      return "";
    }
    try {
      const all = JSON.parse(window.sessionStorage.getItem(OAUTH_TOKEN_STORAGE_KEY) || "{}") as Record<
        string,
        { mail?: string; token?: string }
      >;
      const entry = all[connectionId];
      return entry && entry.mail === getLoggedInMail() && entry.token ? entry.token : "";
    } catch (_error) {
      return "";
    }
  }

  function writeStoredOAuthToken(connectionId: string | null, token: string): void {
    if (!connectionId || !token) {
      return;
    }
    try {
      const all = JSON.parse(window.sessionStorage.getItem(OAUTH_TOKEN_STORAGE_KEY) || "{}") as Record<
        string,
        { mail?: string; token?: string }
      >;
      all[connectionId] = { mail: getLoggedInMail(), token };
      window.sessionStorage.setItem(OAUTH_TOKEN_STORAGE_KEY, JSON.stringify(all));
    } catch (_error) {
      // Storage unavailable: the token is only kept in memory.
    }
  }

  // Stored with the email of the user who chose it, and only returned to that
  // same user: another user logging in during the session starts clean.
  function readManagedAccountId(): string {
    try {
      const stored = JSON.parse(window.sessionStorage.getItem(MANAGED_ACCOUNT_STORAGE_KEY) || "null") as {
        mail?: string;
        accountId?: string;
      } | null;
      return stored && stored.mail === getLoggedInMail() && stored.accountId ? stored.accountId : "";
    } catch (_error) {
      return "";
    }
  }

  function writeManagedAccountId(accountId: string): void {
    try {
      if (accountId) {
        window.sessionStorage.setItem(
          MANAGED_ACCOUNT_STORAGE_KEY,
          JSON.stringify({ mail: getLoggedInMail(), accountId })
        );
      } else {
        window.sessionStorage.removeItem(MANAGED_ACCOUNT_STORAGE_KEY);
      }
    } catch (_error) {
      // Storage unavailable: the account is simply not remembered on reload.
    }
  }

  // Switch user: the Shared Web Server user a setup user works as in the
  // account they manage (its connections and token), instead of as
  // administrator with no user. Kept with the setup user's own email and the
  // account, so it never follows another login or account. The setup user's
  // own email still decides what they may do.
  function readActingUser(): string {
    try {
      const stored = JSON.parse(window.sessionStorage.getItem(ACTING_USER_STORAGE_KEY) || "null") as {
        mail?: string;
        accountId?: string;
        user?: string;
      } | null;
      return stored && stored.mail === getLoggedInMail() && stored.accountId === readManagedAccountId() && stored.user
        ? stored.user
        : "";
    } catch (_error) {
      return "";
    }
  }

  function writeActingUser(user: string, accountId: string = readManagedAccountId()): void {
    try {
      if (user && accountId) {
        window.sessionStorage.setItem(ACTING_USER_STORAGE_KEY, JSON.stringify({ mail: getLoggedInMail(), accountId, user }));
      } else {
        window.sessionStorage.removeItem(ACTING_USER_STORAGE_KEY);
      }
    } catch (_error) {
      // Storage unavailable: the user is simply not remembered on reload.
    }
  }

  // "Administrator (no user)" plus the given users, the chosen one selected.
  function buildActingUserSelect(users: string[], chosen: string): HTMLSelectElement {
    const selectEl = document.createElement("select");
    const add = (value: string, text: string) => {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = text;
      option.selected = value === chosen;
      selectEl.appendChild(option);
    };
    add("", "Administrator (no user)");
    users.forEach((user) => add(user, user));
    return selectEl;
  }

  // Shows which account is being managed, with a way back to the setup form.
  function renderManagedAccountBadge(): void {
    const helloArea = loggedInUserEl ? loggedInUserEl.parentElement : null;
    if (!helloArea) {
      return;
    }
    let badgeEl = document.getElementById("managed-account-badge");
    if (!badgeEl) {
      badgeEl = document.createElement("span");
      badgeEl.id = "managed-account-badge";
      badgeEl.style.marginLeft = "12px";
      helloArea.appendChild(badgeEl);
    }
    badgeEl.innerHTML = "";
    const actingUser = currentBoomiUsername && readActingUser() ? currentBoomiUsername : "";
    // "Hello, <user>" names who the app works as; the setup user's own login
    // (which still decides what they may do) moves into the badge.
    if (loggedInUserEl && currentUser) {
      const ownName = (currentUser.firstName || currentUser.id || currentUser.mail || "") as string;
      loggedInUserEl.textContent = actingUser || ownName;
    }
    badgeEl.appendChild(
      document.createTextNode(
        actingUser
          ? `(switched by ${getLoggedInMail()}) · Managing account ${getBoomiAccountId()} — `
          : `Managing account ${getBoomiAccountId()} as administrator — `
      )
    );

    const link = (text: string, onClick: () => void) => {
      const linkEl = document.createElement("a");
      linkEl.href = "#";
      linkEl.textContent = text;
      linkEl.addEventListener("click", (event) => {
        event.preventDefault();
        onClick();
      });
      return linkEl;
    };

    const switchUserEl = link("Switch user", () => {
      if (badgeEl?.querySelector("select")) {
        return;
      }
      paintMessage(switchUserEl, "Loading users...", false, "");
      void (async () => {
        // Saved in the master account, plus the runtime's own users, so an
        // account set up before users were saved still lists them.
        let saved: string[] = [];
        try {
          saved = await listMasterAccountUsers(getBoomiAccountId());
        } catch (error: unknown) {
          logError("switch-user.master_users_failed", { message: describeBoomiError(error) });
        }
        const live = sharedWebServerXmlCache
          ? getSharedWebServerUserElements(parseXmlDocument(sharedWebServerXmlCache)).map((el) => el.getAttribute("username") || "")
          : [];
        const users = [...saved, ...live].filter((user, index, all) => !!user && all.indexOf(user) === index);
        const selectEl = buildActingUserSelect(users, actingUser);
        selectEl.addEventListener("change", () => {
          writeActingUser(selectEl.value);
          window.location.reload();
        });
        switchUserEl.replaceWith(selectEl);
        selectEl.focus();
      })();
    });
    badgeEl.appendChild(switchUserEl);
    badgeEl.appendChild(document.createTextNode(" · "));
    badgeEl.appendChild(
      link("Switch account", () => {
        writeActingUser("");
        writeManagedAccountId("");
        window.location.reload();
      })
    );
  }

  // The account id is everything after the "@" of the logged-in user's mail:
  // "ab@customer1.com" -> "customer1.com". Same in npm run dev and the build.
  // A user id with no "@" is the Boomi platform's own form, "<accountId>.<atom>"
  // ("acme-ABC123.XYZ789"): its account id stops at the first dot, since
  // the trailing atom segment is rejected as part of the account path.
  // A mail whose domain ends in such an atom segment, exactly six uppercase
  // letters or digits ("user@acme-ABC123.ABC123"), has it dropped too:
  // "acme-ABC123". Ordinary domains ("customer1.com") are kept whole.
  function getBoomiAccountId(): string {
    // Typed on the setup form by a user whose mail domain is not the account's.
    if (accountIdOverride) {
      return accountIdOverride;
    }
    const mail = currentUser && currentUser.mail ? currentUser.mail : "";
    if (!mail.includes("@")) {
      return mail.split(".")[0] || "";
    }
    return (mail.split("@")[1] || "").replace(/\.[A-Z0-9]{6}$/, "");
  }

  // Built per call: the account id is only known once the user has loaded.
  function getBoomiBaseUrl(): string {
    return `${BOOMI_LIVE_API_ROOT}/${getBoomiAccountId()}`;
  }

  function getBoomiComponentUrl(): string {
    return `${getBoomiBaseUrl()}/Component`;
  }

  function getBoomiPackagedComponentUrl(): string {
    return `${getBoomiBaseUrl()}/PackagedComponent`;
  }

  function getBoomiComponentBulkUrl(): string {
    return `${getBoomiComponentUrl()}/bulk`;
  }

  function getBoomiComponentMetadataUrl(): string {
    return `${getBoomiBaseUrl()}/ComponentMetadata`;
  }

  function getBoomiPackagedComponentQueryUrl(): string {
    return `${getBoomiPackagedComponentUrl()}/query`;
  }

  function getBoomiComponentMetadataQueryUrl(): string {
    return `${getBoomiComponentMetadataUrl()}/query`;
  }

  function getBoomiDeployedPackageUrl(): string {
    return `${getBoomiBaseUrl()}/DeployedPackage`;
  }

  function getBoomiDeploymentQueryUrl(): string {
    return `${getBoomiBaseUrl()}/Deployment/query`;
  }

  function getBoomiProcessQueryUrl(): string {
    return `${getBoomiBaseUrl()}/Process/query`;
  }

  function getBoomiEnvironmentQueryUrl(): string {
    return `${getBoomiBaseUrl()}/Environment/query`;
  }

  // The Shared Web Server lives on a specific Atom, which is not portable
  // across accounts — a hardcoded id 400s on any account but the one it was
  // copied from. atomId is resolved per account by findSharedWebServerAtomId.
  function getBoomiSharedWebServerUrl(atomId: string): string {
    return `${getBoomiBaseUrl()}/SharedWebServer/${atomId}`;
  }

  function getBoomiAtomQueryUrl(): string {
    return `${getBoomiBaseUrl()}/Atom/query`;
  }

 function buildOnlineAtomQueryRequest(): BoomiSendRequest {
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


  // Cached per page load, same pattern as findApiGateway() below. The Shared
  // Web Server is the one on the runtime attached to the account's environment
  // (Test by default, see ensureAccountSetup); only when no environment is
  // known is the first online Atom assumed to host it.
  async function findSharedWebServerAtomId(stepPrefix: string, pendingMessage: string): Promise<string> {
    if (currentSharedWebServerAtomId) {
      return currentSharedWebServerAtomId;
    }

    if (currentEnvironment) {
      const environment = currentEnvironment;
      const atomIds = await queryAttachedAtomIds(environment.id);
      if (!atomIds.length) {
        throw new Error(`No runtime is attached to environment "${environment.name}".`);
      }
      logInfo(`${stepPrefix}.environment-atom`, { environment, atomId: atomIds[0] });
      currentSharedWebServerAtomId = atomIds[0];
      return atomIds[0];
    }

    const queryResult: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.atom-query`,
      buildOnlineAtomQueryRequest(),
      pendingMessage
    );
    const parsed = deepParse(queryResult);
    const results = parsed && typeof parsed === "object" ? (parsed as { result?: unknown }).result : null;
    const first = Array.isArray(results) && results.length ? results[0] : null;
    const atomId = first && typeof first === "object" ? (first as { id?: unknown }).id : null;

    if (typeof atomId !== "string" || !atomId) {
      throw new Error("No online Atom found for this account.");
    }

    currentSharedWebServerAtomId = atomId;
    return atomId;
  }

  function getBoomiFolderUrl(): string {
    return `${getBoomiBaseUrl()}/Folder`;
  }

  function getBoomiFolderQueryUrl(): string {
    return `${getBoomiFolderUrl()}/query`;
  }

  // "Create Template" files new components under a root folder named after
  // the Boomi account id (derived from the logged-in user's mail domain,
  // never hardcoded), not a Training-<user> folder. The root folder is created on demand when it does
  // not exist yet; only the provider subfolder underneath it is looked up or
  // created as before.
  function getBoomiTemplateRootFolderName(): string {
    return getBoomiAccountId();
  }

  function buildFolderQueryRequest(name: string, parentId?: string): BoomiSendRequest {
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
  function buildFolderCreateRequest(name: string, parentId: string): BoomiSendRequest {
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

  // Folder/query wraps matches in { result: [...] }; Folder create returns the
  // created folder directly. Either way the id we want is the first "id" found.
  // includeDeleted=false ignores query hits Boomi soft-deleted but still
  // returns (deleted:true) — a deleted folder cannot hold new components, so
  // the caller recreates it instead of reusing the tombstoned id.
  function extractFolderId(folderResult: unknown, includeDeleted = true): string | null {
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

  // Providers come from the tags in the customer's API gateway OpenAPI spec,
  // published under the same account id as the platform API. The gateway's
  // base URL is the runtime's own Shared Web Server baseUrl (e.g.
  // "https://c01-sg.integrate-test.boomi.com"), read in loadUserPassword —
  // it differs per runtime cloud, so it is never hardcoded.
  let currentApiGatewayBaseUrl: string | null = null;

  // "<baseUrl>/ws/rest/<accountId>": the API Service's root, every route
  // lives under it.
  function getApiGatewayAccountUrl(): string {
    if (!currentApiGatewayBaseUrl) {
      throw new Error("The API gateway base URL is unknown: the Shared Web Server settings have no baseUrl.");
    }
    return `${currentApiGatewayBaseUrl.replace(/\/+$/, "")}/ws/rest/${getBoomiAccountId()}`;
  }

  function getOpenApiSpecUrl(): string {
    return `${getApiGatewayAccountUrl()}/openapi.json`;
  }

  // api.boomi.com is reachable directly on some networks, but not on a
  // corporate network that resets direct HTTPS. There, set
  // VITE_CORPORATE_PROXY_URL in .env; unset means no proxy. Local dev only.
  function parseProxyUrl(value: string): {
    protocol: string;
    host: string;
    port: number;
    username: string;
    password: string;
  } | null {
    if (!value) {
      return null;
    }
    try {
      const url = new URL(value);
      return {
        protocol: url.protocol.replace(/:$/, ""),
        host: url.hostname,
        port: Number(url.port) || (url.protocol === "https:" ? 443 : 80),
        username: decodeURIComponent(url.username),
        password: decodeURIComponent(url.password)
      };
    } catch (_error) {
      logError("proxy.invalid_url", { variable: "VITE_CORPORATE_PROXY_URL" });
      return null;
    }
  }

  const proxyConfig = parseProxyUrl(CORPORATE_PROXY_URL);
  const enableProxy = isLocalDevHost && !!proxyConfig;

  function buildRequestProxy(
    config: typeof proxyConfig,
    proxyEnabled: boolean
  ): typeof proxyConfig {
    if (!config || !config.host) {
      return null;
    }

    if (proxyEnabled === false) {
      return null;
    }

    return {
      protocol: config.protocol,
      host: config.host,
      port: config.port,
      username: config.username,
      password: config.password
    };
  }

  function isDevelopmentExecutionMode(): boolean {
    return isLocalDevHost;
  }

  function buildRequestTarget(): { url: string; method: string } {
    return {
      url: getBoomiComponentUrl(),
      method: "POST"
    };
  }

  function getPayloadRequestSection(payload: unknown): Record<string, unknown> | null {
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

  function setStatus(value: unknown): void {
    if (typeof value === "string") {
      if (statusLine) {
        paintMessage(statusLine, value, false, "");
      }
      if (statusOutput) {
        statusOutput.textContent = "";
      }
      return;
    }

    let textValue: string;
    try {
      textValue = JSON.stringify(value, null, 2);
    } catch (_err) {
      textValue = String(value);
    }

    if (statusOutput) {
      statusOutput.textContent = textValue;
    }

    if (statusLine) {
      const message =
        value && typeof value === "object" && "message" in (value as Record<string, unknown>)
          ? (value as { message?: unknown }).message
          : null;
      statusLine.textContent = typeof message === "string" && message ? message : "See status output.";
    }
  }

  function renderLoggedInUser(user: unknown): void {
    currentUser = user as LoggedInUser | null;
    // The gateway and Shared Web Server atom are cached per account, and the
    // account id is derived from this user.
    currentApiGateway = null;
    currentSharedWebServerAtomId = null;

    if (!loggedInUserEl) {
      return;
    }

    const typedUser = user as LoggedInUser | null;
    loggedInUserEl.textContent =
      typedUser && (typedUser.id || typedUser.mail || typedUser.firstName)
        ? (typedUser.firstName || typedUser.id || typedUser.mail) as string
        : "Unknown user";
  }

  function clearXeroResults(): void {
    if (xeroResultsListEl) {
      xeroResultsListEl.innerHTML = "";
    }

    if (xeroResultsEl) {
      xeroResultsEl.style.display = "none";
    }

    currentConnectionId = null;
    currentConnectionXml = null;
    currentProcessId = null;
    currentApiRoutes = [];
    hideTokenStatus();
    currentUploadHeaderNames = [];
    clearOAuthForm();
    hideConnectorMessage();
  }

  // Drops the rendered connector rows so nothing from a previous connection or
  // provider is left behind in the DOM.
  function clearOAuthForm(): void {
    hideOAuthConnectionForm();
    hideConnectorMessage();
    oauthFields = [];
    oauthFieldInputs = [];

    if (oauthFieldListEl) {
      oauthFieldListEl.innerHTML = "";
    }

    if (apiUrlListEl) {
      apiUrlListEl.innerHTML = "";
    }

    if (testUploadSectionEl) {
      testUploadSectionEl.innerHTML = "";
      testUploadSectionEl.style.display = "";
    }

    gatewayTestEntries = [];
  }

  function hideOAuthConnectionForm(): void {
    if (oauthConnectionFormEl) {
      oauthConnectionFormEl.style.display = "none";
    }
    hideConnectorSection();
    hideConnectorToggle();
  }

  // Shows the API URLs. The connector fields stay behind "Show Connector".
  function showOAuthConnectionForm(): void {
    if (oauthConnectionFormEl) {
      oauthConnectionFormEl.style.display = "block";
    }
  }

  // The login notices sit next to the actions bar rather than inside it — that
  // is what puts them on their own full-width line under the button — so
  // hiding the bar has to take them with it, or they are left behind on a tab
  // that has no Login button at all.
  function hideOAuthFormActions(): void {
    if (oauthFormActionsEl) {
      oauthFormActionsEl.style.display = "none";
    }

    if (oauthLoginResultEl) {
      clearDeviceLoginPrompt(oauthLoginResultEl);
      clearManualLoginFallback(oauthLoginResultEl);
      clearBrowserLoginFallback(oauthLoginResultEl);
    }
  }

  function hideConnectorSection(): void {
    if (connectorSectionEl) {
      connectorSectionEl.style.display = "none";
    }

    hideOAuthFormActions();
  }

  // "Show Connector": reveal the credential fields and their actions.
  function showConnectorSection(): void {
    hideConnectorToggle();
    if (connectorSectionEl) {
      connectorSectionEl.style.display = "block";
    }
    if (oauthFormActionsEl) {
      oauthFormActionsEl.style.display = "flex";
    }
  }

  function hideConnectorToggle(): void {
    if (connectorToggleActionsEl) {
      connectorToggleActionsEl.style.display = "none";
    }
  }

  function showConnectorToggle(): void {
    if (connectorToggleActionsEl) {
      connectorToggleActionsEl.style.display = "flex";
    }
  }

  // Ordinary guidance reads as plain text; only real failures are coloured.
  function setProviderMessage(message: string, isError?: boolean): void {
    if (!providerMessage) {
      return;
    }

    paintMessage(providerMessage, message, isError, "#4a5b6b");
  }

  function hideConnectorMessage(): void {
    if (connectorMessageEl) {
      connectorMessageEl.style.display = "none";
    }
  }

  function showConnectorMessage(message: string): void {
    if (connectorMessageEl) {
      paintMessage(connectorMessageEl, message, false, "");
      connectorMessageEl.style.display = "block";
    }
  }

  // Boomi never returns a saved secret or token, so those inputs load empty,
  // which reads as "missing". Say in the placeholder what is really there.
  // The value stays empty on purpose: empty means "keep the stored one" on
  // Update, and anything typed replaces it.
  function applyStoredCredentialPlaceholders(fields: OAuthField[], inputs: HTMLInputElement[], connectionXml: string | null): void {
    if (!connectionXml) {
      return;
    }
    const status = extractOAuthEncryptedStatus(connectionXml);
    const credentialsEl = findElementByLocalNames(parseXmlDocument(connectionXml), ["credentials"]);
    const sharesTemplateToken = !status.accessTokenIsSet && !!(credentialsEl && (credentialsEl.getAttribute("accessTokenKey") || "").trim());
    const stored = "••••••••  Saved in Boomi (hidden). Leave empty to keep it.";

    fields.forEach((field, index) => {
      const input = inputs[index];
      if (!input || field.source !== "credentials" || input.value) {
        return;
      }
      // accessToken is not shown as a setting; its token status line says
      // where the token is.
      let text = "";
      if (field.attribute === "clientSecret") {
        // Client credentials (Microsoft): Boomi fetches its own token with
        // this secret, so it is always needed and never "shared".
        const clientCredentials = /grantType="client_credentials"/.test(connectionXml);
        text = status.clientSecretIsSet
          ? stored
          : clientCredentials
            ? "Required: paste the app's client secret Value (see the Microsoft setup guide above), then Update."
            : sharesTemplateToken
              ? "Not needed here: this connection uses its template's token."
              : "";
      }
      if (text) {
        input.placeholder = text;
        input.title = text;
      }
    });
  }

  // Builds one labelled text input per value found in the connection XML.
  function renderOAuthFields(fields: OAuthField[]): void {
    oauthFields = fields;
    oauthFieldInputs = [];

    if (!oauthFieldListEl) {
      return;
    }

    const list = oauthFieldListEl;
    list.innerHTML = "";
    // The test sections go last, after the folded Advanced fields.
    const testRows: Array<{ row: HTMLElement; tokenInput: HTMLInputElement }> = [];

    fields.forEach((field) => {
      const row = document.createElement("div");
      row.className = "form-row";

      const label = buildConnectorFieldLabel(field);

      const input = document.createElement("input");
      // Mask accessToken/clientSecret — same set treated as encrypted
      // credentials in buildUpdatedConnectionXml. Their loaded value is
      // Boomi's ciphertext, useless to show or test with, so they start empty
      // like on the other forms; the placeholder says what is saved.
      const isEncrypted = field.source === "credentials" && ENCRYPTED_CREDENTIAL_ATTRIBUTES.has(field.attribute);
      input.type = isEncrypted ? "password" : "text";
      input.value = isEncrypted ? "" : field.value;
      input.setAttribute("data-loaded-value", input.value);
      input.setAttribute("data-connector-attribute", field.attribute);

      oauthFieldInputs.push(input);

      // Not a setting any more: the connection's token comes from Generate in
      // Boomi and is never written from here. The input only carries a token
      // pasted for the direct test, inside that test's section.
      if (field.source === "credentials" && field.attribute === "accessToken") {
        testRows.push({ row, tokenInput: input });
        return;
      }

      row.appendChild(label);
      if (isAccessTokenKeyField(field)) {
        row.appendChild(buildAccessTokenKeyRandomRow(input));
      } else {
        row.appendChild(input);
      }
      (isAdvancedConnectorField(field) ? getAdvancedFieldsGroup(list) : list).appendChild(row);
    });

    testRows.forEach(({ row, tokenInput }) => {
      list.appendChild(row);
      // The gateway test is the real path; the direct one is for diagnosis.
      ensureBoomiGatewayTestSection(row);
      ensureOAuthTestConnectionSection(row, findConnectorValue(readOAuthFieldValues(), "httpSettings", "url"), tokenInput);
    });

    // Client credentials (Microsoft): no access token field, so no row above
    // carries the tests. The gateway upload test still applies; give it a row.
    if (!testRows.length && currentConnectionXml && /grantType="client_credentials"/.test(currentConnectionXml)) {
      const row = document.createElement("div");
      row.className = "form-row";
      list.appendChild(row);
      ensureBoomiGatewayTestSection(row);
    }

    applyStoredCredentialPlaceholders(fields, oauthFieldInputs, currentConnectionXml);

    // Nothing to log in with unless the connector's fields are on screen.
    if (oauthLoginBtn) {
      (oauthLoginBtn as HTMLButtonElement).disabled = !fields.length;
    }

    if (oauthLoginResultEl) {
      setResultMessage(oauthLoginResultEl, null);
    }
  }

  function readOAuthFieldValues(): OAuthField[] {
    return oauthFields.map((field, index) => {
      const input = oauthFieldInputs[index];
      return { ...field, value: input ? input.value.trim() : field.value };
    });
  }

  // API URL rows for the selected provider, read from the gateway spec.
  function renderApiUrlRows(prefix: string, entries: ApiOperation[], context: ProviderContext): void {
    if (!apiUrlListEl) {
      return;
    }

    const list = apiUrlListEl;
    list.innerHTML = "";

    const prefixRow = document.createElement("div");
    prefixRow.className = "form-row";
    const prefixLabel = document.createElement("label");
    prefixLabel.textContent = "Common prefix";
    const prefixInput = document.createElement("input");
    prefixInput.type = "text";
    prefixInput.value = prefix;
    prefixInput.readOnly = true;
    prefixRow.appendChild(prefixLabel);
    prefixRow.appendChild(prefixInput);
    list.appendChild(prefixRow);

    if (!entries.length) {
      const empty = document.createElement("div");
      empty.className = "form-row";
      empty.textContent = "No API endpoint published for this connection.";
      list.appendChild(empty);
      return;
    }

    entries.forEach((entry) => {
      const row = document.createElement("div");
      row.className = "form-row";

      const label = document.createElement("label");
      label.textContent = entry.label;

      const line = document.createElement("div");
      line.style.cssText = "display: flex; align-items: center; gap: 4px;";

      // The route this row is published by. Without one there is nothing to
      // rename — openapi.json can be ahead of or behind the gateway component
      // — so the field stays read-only as it always was.
      const route = context.routes.find((candidate) => candidate.urlPath === entry.label);

      // Only the last segment is a route's urlPath; the segments before it come
      // from the route's objectName and are not editable here. Splitting them
      // means what you can type is exactly what can be saved.
      const lastSlash = entry.path.lastIndexOf("/");
      const pathPrefix = lastSlash >= 0 ? entry.path.slice(0, lastSlash + 1) : "";
      const urlPathSegment = lastSlash >= 0 ? entry.path.slice(lastSlash + 1) : entry.path;

      const echo = document.createElement("span");
      echo.className = "api-url-prefix-echo";
      echo.textContent = `${prefix}${pathPrefix}`;

      const input = document.createElement("input");
      input.type = "text";
      input.value = route ? route.urlPath : urlPathSegment;
      input.readOnly = !route;
      input.style.cssText = "flex: 1; min-width: 120px;";

      line.appendChild(echo);
      line.appendChild(input);
      row.appendChild(label);
      row.appendChild(line);

      // The test controls for this endpoint live in the accordion at the end
      // of the form; this row only keeps a handle so a rename can rebuild it.
      const testEntry = addTestUploadEntry(entry.label, `${prefix}${entry.path}`);

      if (route) {
        const updateBtn = document.createElement("button");
        updateBtn.type = "button";
        updateBtn.className = "action-btn action-btn--small";
        updateBtn.textContent = "Update";

        const resultEl = document.createElement("span");
        resultEl.className = "api-url-test__result";

        updateBtn.addEventListener("click", () => {
          handleUpdateApiUrlConfirm(route, context, input, updateBtn, resultEl, (newUrlPath: string) => {
            // Rebuild the test block so it posts to the renamed endpoint
            // rather than the URL it was built with.
            testEntry.rename(newUrlPath, `${prefix}${pathPrefix}${newUrlPath}`);
          });
        });

        line.appendChild(updateBtn);
        line.appendChild(resultEl);
      }

      list.appendChild(row);
    });
  }

  // Browse + Test Upload File, sitting under one API URL. The file stays in
  // this closure so the row keeps its own selection.
  // Collapsible section at the end of the form holding one test-upload block
  // per endpoint. Built on first use so a connection with no API URLs shows
  // nothing at all.
  function getTestUploadBody(): HTMLElement | null {
    if (!testUploadSectionEl) {
      return null;
    }

    const section = testUploadSectionEl;
    const existing = section.querySelector<HTMLElement>("[data-accordion-body]");

    if (existing) {
      return existing;
    }

    // Styled here rather than in styles.css, the way the other built-in-code
    // rows in this file are.
    const accordion = document.createElement("div");
    accordion.style.cssText = "margin-top: 16px; border: 1px solid #e2e7ec; border-radius: 3px;";

    const header = document.createElement("button");
    header.type = "button";
    header.style.cssText =
      "display: flex; align-items: center; gap: 8px; width: 100%; padding: 10px 12px;" +
      "font-size: 13px; font-weight: 600; color: #2c3e50; text-align: left;" +
      "background: #f7f9fb; border: 0; border-radius: 3px; cursor: pointer;";

    const marker = document.createElement("span");
    marker.style.cssText = "font-size: 11px; color: #6b7885;";
    marker.textContent = "▸";

    const title = document.createElement("span");
    title.textContent = "Test Upload file to this api endpoint";

    header.appendChild(marker);
    header.appendChild(title);

    const body = document.createElement("div");
    body.setAttribute("data-accordion-body", "");
    body.style.cssText = "padding: 12px; display: none;";

    header.addEventListener("click", () => {
      const open = body.style.display !== "none";
      body.style.display = open ? "none" : "block";
      marker.textContent = open ? "▸" : "▾";
      // Only the open header divides itself from the body below it.
      header.style.borderBottom = open ? "0" : "1px solid #e2e7ec";
    });

    accordion.appendChild(header);
    accordion.appendChild(body);
    section.appendChild(accordion);

    return body;
  }

  // One labelled test-upload block, plus the handle a rename needs to point it
  // at the new URL.
  function addTestUploadEntry(label: string, url: string): { rename: (label: string, url: string) => void } {
    const registered = { label, url };
    gatewayTestEntries.push(registered);
    const body = getTestUploadBody();

    if (!body) {
      return {
        rename: (newLabel: string, newUrl: string) => {
          registered.label = newLabel;
          registered.url = newUrl;
        }
      };
    }

    const block = document.createElement("div");

    // Every block after the first is separated from the one above it.
    if (body.childNodes.length) {
      block.style.cssText = "margin-top: 14px; padding-top: 14px; border-top: 1px dashed #e2e7ec;";
    }

    const heading = document.createElement("div");
    heading.style.cssText =
      "margin-bottom: 6px; font-size: 12px; font-weight: 600; color: #4a5b6b; word-break: break-all;";
    heading.textContent = label;

    let controls = buildTestUploadControls(url);

    block.appendChild(heading);
    block.appendChild(controls);
    body.appendChild(block);

    return {
      rename: (newLabel: string, newUrl: string) => {
        registered.label = newLabel;
        registered.url = newUrl;
        heading.textContent = newLabel;
        const fresh = buildTestUploadControls(newUrl);
        block.replaceChild(fresh, controls);
        controls = fresh;
      }
    };
  }

  function buildTestUploadControls(url: string): HTMLElement {
    let selectedFile: File | null = null;
    const headerInputs = new Map<string, HTMLInputElement>();

    const wrapper = document.createElement("div");
    wrapper.className = "api-url-test-wrapper";

    // One text input per X-WSS-* header this connection's process script
    // actually reads (discovered in loadXeroCredentials). No hardcoded
    // fallback value/placeholder — an arbitrary script can require any
    // header name, so there is no generically "correct" default.
    const fieldsRow = document.createElement("div");
    fieldsRow.className = "api-url-test-fields";

    // With Boomi's own OAuth2 on the connection the connector adds the token,
    // so the caller has no token to supply and the field is left out.
    const boomiHandlesToken = !!currentConnectionXml && /authenticationType="OAUTH2"/.test(currentConnectionXml);
    const uploadHeaderNames = currentUploadHeaderNames.filter(
      (name) => !(boomiHandlesToken && /^accessToken$/i.test(name))
    );

    if (uploadHeaderNames.length) {
      uploadHeaderNames.forEach((name) => {
        const input = document.createElement("input");
        input.type = /^accessToken$/i.test(name) ? "password" : "text";
        if (/^accessToken$/i.test(name)) {
          input.placeholder = "Leave empty to use the token from Login";
        } else if (UPLOAD_HEADER_HINTS[name]) {
          input.placeholder = UPLOAD_HEADER_HINTS[name];
          input.title = UPLOAD_HEADER_HINTS[name];
        }
        input.className = "api-url-test__dynamic-input";

        const field = document.createElement("div");
        field.className = "api-url-test-field";
        const fieldLabel = document.createElement("label");
        fieldLabel.textContent = name;
        field.appendChild(fieldLabel);
        field.appendChild(input);
        fieldsRow.appendChild(field);

        headerInputs.set(name, input);
      });
    } else {
      const note = document.createElement("div");
      note.className = "api-url-test-fields__empty";
      note.textContent = "No X-WSS-* headers found in this process's script.";
      fieldsRow.appendChild(note);
    }
    const recordIdHelp = headerInputs.has("recordId")
      ? buildRecordIdHelp(readMicrosoftConnectionInfo(currentConnectionXml)?.orgUrl || "", headerInputs.get("entity"))
      : null;

    const actions = document.createElement("div");
    actions.className = "api-url-test";

    const fileInput = document.createElement("input");
    fileInput.type = "file";
    fileInput.className = "api-url-test__file-input";

    const browseBtn = document.createElement("button");
    browseBtn.type = "button";
    browseBtn.className = "action-btn action-btn--small";
    browseBtn.textContent = "Browse";

    const uploadBtn = document.createElement("button");
    uploadBtn.type = "button";
    uploadBtn.className = "action-btn action-btn--primary action-btn--small";
    uploadBtn.textContent = "Test Upload File";
    uploadBtn.disabled = true;

    const fileNameEl = document.createElement("span");
    fileNameEl.className = "api-url-test__file-name";
    fileNameEl.textContent = "No file chosen";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    browseBtn.addEventListener("click", () => {
      fileInput.click();
    });

    fileInput.addEventListener("change", () => {
      selectedFile = fileInput.files && fileInput.files[0] ? fileInput.files[0] : null;
      fileNameEl.textContent = selectedFile ? selectedFile.name : "No file chosen";
      uploadBtn.disabled = !selectedFile;
      setResultMessage(resultEl, null);
    });

    uploadBtn.addEventListener("click", () => {
      if (!selectedFile) {
        return;
      }
      const headerValues: Record<string, string> = {};
      headerInputs.forEach((input, name) => {
        // The process sends this as its own Authorization header, so when the
        // field is empty fall back to the token from the Login in this panel.
        // A blank fileName means the picked file's name, as its hint says;
        // sent empty, the process would save the file as "upload.pdf".
        headerValues[name] =
          input.value.trim() ||
          (/^accessToken$/i.test(name) ? getOAuthTestConnectionFormToken(uploadBtn) : /^fileName$/i.test(name) && selectedFile ? selectedFile.name : "");
      });
      const tokenName = Object.keys(headerValues).find((n) => /^accessToken$/i.test(n));
      if (tokenName && !headerValues[tokenName]) {
        setResultMessage(resultEl, false, "No usable access token. The token saved on the connection is encrypted and cannot be reused here. Click Login (or paste a token), then try again.");
        return;
      }
      handleTestUpload(url, selectedFile, uploadBtn, resultEl, headerValues);
    });

    actions.appendChild(browseBtn);
    actions.appendChild(uploadBtn);
    actions.appendChild(fileNameEl);
    actions.appendChild(resultEl);
    actions.appendChild(fileInput);

    wrapper.appendChild(fieldsRow);
    if (recordIdHelp) {
      wrapper.appendChild(recordIdHelp);
    }
    wrapper.appendChild(actions);
    const scriptUpdate = buildConnectionScriptUpdate();
    if (scriptUpdate) {
      wrapper.appendChild(scriptUpdate);
    }
    const defaultsBox = buildConnectionDefaultsBox(uploadHeaderNames);
    if (defaultsBox) {
      wrapper.appendChild(defaultsBox);
    }
    if (url) {
      wrapper.appendChild(buildUseElsewhereBox(url, uploadHeaderNames.filter((name) => !/^accessToken$/i.test(name))));
    }

    return wrapper;
  }

  // Everything a user needs to upload through this connection from Postman,
  // curl or any other app: the same request Test Upload File sends. Only Boomi
  // credentials are given out; the provider's own secret stays in Boomi.
  function buildUseElsewhereBox(url: string, headerNames: string[]): HTMLElement {
    const box = document.createElement("details");
    box.style.cssText = "margin-top: 12px; border: 1px solid #e2e7ec; border-radius: 3px; background: #fbfcfd;";
    const summary = document.createElement("summary");
    summary.textContent = "Use in another app (Postman, curl)";
    summary.style.cssText = "padding: 8px 10px; font-size: 12px; font-weight: 600; color: #2c3e50; cursor: pointer;";
    box.appendChild(summary);

    const body = document.createElement("div");
    body.style.cssText = "padding: 4px 12px 12px; font-size: 12px; color: #2c3e50;";
    box.appendChild(body);

    const copyButton = (getText: () => string, label = "Copy"): HTMLButtonElement => {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "action-btn action-btn--small";
      button.textContent = label;
      button.addEventListener("click", () => {
        void navigator.clipboard.writeText(getText()).then(
          () => {
            button.textContent = "Copied";
            setTimeout(() => (button.textContent = label), 1500);
          },
          () => {
            button.textContent = "Copy failed";
          }
        );
      });
      return button;
    };

    const row = (name: string, value: HTMLElement | string, ...buttons: HTMLElement[]): void => {
      const line = document.createElement("div");
      line.style.cssText = "display: flex; align-items: center; gap: 8px; margin-top: 8px; flex-wrap: wrap;";
      const label = document.createElement("span");
      label.textContent = name;
      label.style.cssText = "min-width: 110px; font-weight: 600; color: #4a5b6b;";
      const valueEl = typeof value === "string" ? document.createElement("code") : value;
      if (typeof value === "string") {
        valueEl.textContent = value;
      }
      valueEl.style.cssText += "word-break: break-all; flex: 1;";
      line.append(label, valueEl, ...buttons);
      body.appendChild(line);
    };

    // Read when used: the token is loaded after this box is built.
    const username = (): string => currentBoomiUsername || "";
    const token = (): string => currentBoomiToken || "";
    const fileNameHeader = headerNames.find((name) => /^fileName$/i.test(name));
    const exampleFile = "report.pdf";

    row("Method and URL", `POST ${url}`, copyButton(() => url, "Copy URL"));
    row("Authorization", "Basic Auth (Postman: Authorization → Basic Auth)");
    row("Username", username() || "(open the User tab first)", copyButton(username));
    const tokenEl = document.createElement("code");
    tokenEl.textContent = "••••••••";
    const showBtn = document.createElement("button");
    showBtn.type = "button";
    showBtn.className = "action-btn action-btn--small";
    showBtn.textContent = "Show";
    showBtn.addEventListener("click", () => {
      const hidden = tokenEl.textContent === "••••••••";
      tokenEl.textContent = hidden ? token() || "(no token: open the User tab)" : "••••••••";
      showBtn.textContent = hidden ? "Hide" : "Show";
    });
    row("Password", tokenEl, showBtn, copyButton(token));
    row("Content-Type", TEST_UPLOAD_CONTENT_TYPE);
    headerNames.forEach((name) => {
      const hint = /^fileName$/i.test(name)
        ? `the file's name, e.g. ${exampleFile}. Send it: without it the file is saved as "upload.pdf".`
        : UPLOAD_HEADER_HINTS[name] || "";
      row(`X-WSS-${name}`, hint ? `(header) ${hint}` : "(header)");
    });
    row("Body", "the file itself, as raw bytes (Postman: Body → binary → Select File)");

    const curl = (withToken: boolean): string =>
      [
        `curl -X POST "${url}"`,
        `  -u "${username() || "<username>"}:${withToken ? token() || "<token>" : "<token>"}"`,
        `  -H "Content-Type: ${TEST_UPLOAD_CONTENT_TYPE}"`,
        ...(fileNameHeader ? [`  -H "X-WSS-${fileNameHeader}: ${exampleFile}"`] : []),
        `  --data-binary "@${exampleFile}"`,
        "  --max-time 120"
      ].join(" \\\n");
    const curlEl = document.createElement("pre");
    curlEl.style.cssText = "margin: 0; padding: 8px; background: #f1f4f7; border-radius: 3px; white-space: pre-wrap; font-size: 11px;";
    curlEl.textContent = curl(false);
    summary.addEventListener("click", () => {
      curlEl.textContent = curl(false);
    });
    row("curl", curlEl, copyButton(() => curl(true), "Copy curl"));

    const note = document.createElement("div");
    note.style.cssText = "margin-top: 10px; color: #6b7885; line-height: 1.5;";
    note.textContent =
      "Postman: Import → Raw text → paste the copied curl, then pick the file under Body → binary. " +
      "Copy curl includes your token: keep it private. The first upload after a quiet spell can take up to a minute; " +
      "wait 2 minutes before trying again, or the file may be saved twice.";
    body.appendChild(note);

    return box;
  }

  // Generic green/red pass-fail line (upload row, copy-process panel, ...).
  // `ok: null` clears it (e.g. when a new file is picked).
  function setResultMessage(el: HTMLElement, ok: boolean | "warning" | null, message?: string): void {
    if (ok === null) {
      paintMessage(el, "", false, "");
      return;
    }

    paintMessage(
      el,
      message || (ok === true ? "Upload succeeded." : ok === "warning" ? "Completed with warnings." : "Upload failed."),
      ok === false,
      ok === true ? "#1e7e34" : ok === "warning" ? "#a04400" : "#c0392b"
    );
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
  function getBoomiBuildComponentUrl(componentId: string): string {
    const buildUrl = `https://platform.boomi.com/AtomSphere.html#build;accountId=${encodeURIComponent(getBoomiAccountId())}`;
    return componentId
      ? `${buildUrl};components=${encodeURIComponent(componentId)};componentIdOnFocus=${encodeURIComponent(componentId)}`
      : buildUrl;
  }

  // The connection that holds the token a copied connection uses: the one
  // with the same Access Token Key whose accessToken is set (the template's,
  // where Generate was clicked). Cached per key for the page's lifetime.
  const tokenHolderByKey = new Map<string, { id: string; name: string; savedAt: string } | null>();

  async function findTokenHolderConnection(
    accessTokenKey: string,
    excludeId: string,
    folderId: string
  ): Promise<{ id: string; name: string; savedAt: string } | null> {
    if (tokenHolderByKey.has(accessTokenKey)) {
      return tokenHolderByKey.get(accessTokenKey) || null;
    }
    const metadata: unknown = await executeBoomiRequest(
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
                { argument: ["connector-settings"], operator: "EQUALS", property: "type" },
                { argument: ["false"], operator: "EQUALS", property: "deleted" },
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
    // Bulk GET takes only a few ids per request, so look in the connection's
    // own folder first; a template and the connections made from it share one.
    const parsedMetadata = deepParse(metadata);
    const rows = parsedMetadata && typeof parsedMetadata === "object" ? (parsedMetadata as { result?: unknown }).result : null;
    const sameFolder = new Set<string>();
    // The query only returns current versions, so modifiedDate is the last save.
    const savedAtById = new Map<string, string>();
    if (Array.isArray(rows)) {
      rows.forEach((row) => {
        const typed = (row || {}) as { componentId?: unknown; folderId?: unknown; modifiedDate?: unknown };
        if (typeof typed.componentId !== "string") {
          return;
        }
        if (typed.folderId === folderId) {
          sameFolder.add(typed.componentId);
        }
        if (typeof typed.modifiedDate === "string") {
          savedAtById.set(typed.componentId, typed.modifiedDate);
        }
      });
    }
    const ids = collectWebserviceMetadataIds(parsedMetadata)
      .filter((id) => id !== excludeId)
      .sort((left, right) => Number(sameFolder.has(right)) - Number(sameFolder.has(left)));

    let holder: { id: string; name: string; savedAt: string } | null = null;
    for (const batch of chunkArray(ids, BOOMI_BULK_MAX_ITEMS)) {
      const bulkXml: unknown = await executeBoomiRequest(buildComponentBulkGetRequest(batch), "");
      if (typeof bulkXml !== "string") {
        continue;
      }
      // Bulk GET returns each component as <bns:Result componentId=...>, not
      // <bns:Component>; a soft-deleted one is marked deleted="true".
      const components = collectElementsByLocalName(parseXmlDocument(bulkXml), "Result").filter(
        (element) => !!element.getAttribute("componentId") && (element.getAttribute("deleted") || "").toLowerCase() !== "true"
      );
      for (const component of components) {
        const credentials = findElementByLocalNames(component, ["credentials"]);
        if (!credentials || (credentials.getAttribute("accessTokenKey") || "").trim() !== accessTokenKey) {
          continue;
        }
        const tokenSet = collectElementsByLocalName(component, "encryptedValue").some(
          (entry) =>
            (entry.getAttribute("path") || "").trim() === OAUTH_ACCESS_TOKEN_PATH &&
            (entry.getAttribute("isSet") || "").trim().toLowerCase() === "true"
        );
        if (tokenSet) {
          const holderId = component.getAttribute("componentId") || "";
          holder = { id: holderId, name: component.getAttribute("name") || "", savedAt: savedAtById.get(holderId) || "" };
          break;
        }
      }
      if (holder) {
        break;
      }
    }
    logInfo("connection.token_holder", { accessTokenKey, holder, scanned: ids.length });
    tokenHolderByKey.set(accessTokenKey, holder);
    return holder;
  }

  // Under a just-created template: the token state of its connection, a button
  // that opens it in Boomi to Generate, and Check again for when that is done.
  function showNewTemplateTokenStatus(resultEl: HTMLElement, connectionId: string): void {
    const previous = resultEl.parentElement ? resultEl.parentElement.querySelector("[data-new-template-token]") : null;
    if (previous) {
      previous.remove();
    }
    const statusEl = document.createElement("div");
    statusEl.className = "form-row";
    statusEl.setAttribute("data-new-template-token", "true");
    statusEl.style.display = "none";
    resultEl.insertAdjacentElement("afterend", statusEl);
    void (async () => {
      try {
        const xml: unknown = await executeBoomiRequest(buildComponentGetRequest(connectionId), "");
        if (typeof xml === "string") {
          loadTokenStatus(statusEl, xml, connectionId, false, true);
        }
      } catch (error: unknown) {
        logError("create-template.token_status_failed", { message: describeBoomiError(error) });
      }
    })();
  }

  function appendGenerateTokenInstructions(
    resultEl: HTMLElement,
    connectionId: string,
    connectionName: string,
    folderFullPath: string
  ): void {
    const connectionUrl = getBoomiBuildComponentUrl(connectionId);
    const searchText = connectionId ? `id:${connectionId}` : "";
    const callbackUrl = getBoomiOAuthCallbackUrl();

    const panel = document.createElement("div");
    panel.setAttribute("data-generate-token-instructions", "");
    panel.style.cssText =
      "margin-top: 10px; padding: 10px 12px; background: #fff8e1; border: 1px solid #f0c36d; border-left: 4px solid #f0ad00; border-radius: 3px; color: #5f4b00; font-size: 12px; line-height: 1.5; text-align: left;";

    const title = document.createElement("strong");
    title.textContent = "One more step: generate the token in Boomi (once per template)";
    panel.appendChild(title);

    const list = document.createElement("ol");
    list.style.cssText = "margin: 6px 0 0 18px; padding: 0;";

    const addStep = (build: (item: HTMLElement) => void): void => {
      const item = document.createElement("li");
      build(item);
      list.appendChild(item);
    };

    addStep((item) => {
      item.textContent =
        "Click Load Templates above, choose this template, click Show Connector, fill in the connection URL, token URL, client ID and client secret, click Random for the Access Token Key, then Update.";
    });
    addStep((item) => {
      item.append("Open ");
      const link = document.createElement("a");
      link.href = connectionUrl;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.textContent = connectionName;
      item.appendChild(link);
      item.append(` in Boomi and log in to the Boomi platform if asked. If it does not open, find it in folder ${folderFullPath}`);
      if (searchText) {
        item.append(" or paste this into the Component Explorer search box: ");
        const searchCode = document.createElement("code");
        searchCode.textContent = searchText;
        item.appendChild(searchCode);
        item.append(" ");
        const copyBtn = document.createElement("button");
        copyBtn.type = "button";
        copyBtn.className = "action-btn action-btn--small";
        copyBtn.textContent = "Copy";
        copyBtn.addEventListener("click", () => {
          void navigator.clipboard.writeText(searchText).then(
            () => {
              copyBtn.textContent = "Copied";
            },
            () => {
              copyBtn.textContent = "Copy failed";
            }
          );
        });
        item.appendChild(copyBtn);
      }
      item.append(".");
    });
    addStep((item) => {
      item.textContent =
        "In its OAuth 2.0 section click Generate, log in to Salesforce and click Allow, then Save the connection in Boomi.";
    });
    addStep((item) => {
      item.textContent = "Come back here. Connections created from this template use this same connection, so nobody else needs to log in. If you Generate again later, click Update on the template so live connections are redeployed with the new token.";
    });
    panel.appendChild(list);

    const note = document.createElement("div");
    note.style.cssText = "margin-top: 6px;";
    note.append("The Salesforce app needs this exact callback URL in its Callback URL list (Boomi's Generate already sends PKCE, so it can stay required): ");
    const code = document.createElement("code");
    code.textContent = callbackUrl;
    note.appendChild(code);
    panel.appendChild(note);

    resultEl.appendChild(panel);
    // The tab content is a short scroll box; bring the steps into view.
    panel.scrollIntoView({ block: "nearest", behavior: "smooth" });
  }

  // Salesforce's ContentVersion insert returns {id, success, errors} on
  // success, or an error array/object on failure — read the response instead
  // of dumping raw JSON at the user.
  function describeUploadResult(result: unknown): { ok: boolean; message: string; id?: string } {
    // The messaging library wraps every reply as {ok, status, body}, and the
    // body can itself be a JSON string holding {statusCode, body}. Peel the
    // layers off to reach Salesforce's (or the gateway's) own reply.
    let value: unknown = result;
    let status: number | null = null;
    let wireOk: boolean | null = null;
    for (let depth = 0; depth < 6; depth += 1) {
      if (typeof value === "string") {
        try {
          value = JSON.parse(value);
          continue;
        } catch {
          break;
        }
      }
      if (Array.isArray(value)) {
        value = value[0];
        continue;
      }
      if (value && typeof value === "object" && "body" in (value as object)) {
        const layer = value as { ok?: unknown; status?: unknown; statusCode?: unknown; body?: unknown };
        if (typeof layer.ok === "boolean" && wireOk === null) {
          wireOk = layer.ok;
        }
        const code = typeof layer.status === "number" ? layer.status : typeof layer.statusCode === "number" ? layer.statusCode : null;
        if (code !== null && status === null) {
          status = code;
        }
        value = layer.body;
        continue;
      }
      break;
    }

    const snippet = (() => {
      const text = typeof value === "string" ? value : JSON.stringify(value ?? "");
      const title = /<title>([^<]*)<\/title>/i.exec(text);
      return (title ? title[1] : text.replace(/<[^>]*>/g, " ")).replace(/\s+/g, " ").trim().slice(0, 300);
    })();
    const statusText = status !== null ? ` (HTTP ${status})` : "";

    // The gateway's answer for a route whose process is not deployed (or an
    // API Service not redeployed since the route was added): the endpoint is
    // listed, but nothing runs behind it.
    if (/Unknown operation for the given URL path/i.test(snippet)) {
      return {
        ok: false,
        message:
          "Upload failed: this endpoint is not live (gateway 404, unknown operation). Its process is not deployed. " +
          "Deploy it in Boomi (it needs a free Standard connector license), or redeploy the API Service if the route is new, then try again."
      };
    }

    // The gateway's own error page (e.g. "502 Bad Gateway"): it stopped
    // waiting for the process, or the process failed without an answer. The
    // process may still have finished, so check before uploading again.
    const gatewayCode = /^(502|503|504)\b/.exec(snippet)?.[1] || (status !== null && [502, 503, 504].includes(status) ? String(status) : "");
    if (gatewayCode) {
      return {
        ok: false,
        message:
          `No answer from the Boomi process (gateway ${gatewayCode}): it ran past the gateway's time limit or failed. ` +
          "The file may still have arrived: check the record (Dynamics: its Timeline; Salesforce: Files) before uploading again. " +
          "Boomi → Manage → Process Reporting shows this run and its error."
      };
    }

    // Microsoft Graph JSON batch (Dynamics 365 Graph template): the outer
    // reply is 200 even when the upload inside it failed, so its own status
    // is what counts.
    const batch = value && typeof value === "object" ? (value as { responses?: unknown }).responses : null;
    if (Array.isArray(batch) && batch.length) {
      const inner = (batch[0] || {}) as { status?: unknown; body?: unknown };
      const innerStatus = typeof inner.status === "number" ? inner.status : 0;
      // Graph returns the inner body base64-encoded when the request it
      // answers had a base64 body (the upload does), so decode it first.
      let rawBody: unknown = inner.body;
      if (typeof rawBody === "string") {
        try {
          rawBody = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(rawBody), (c) => c.charCodeAt(0))));
        } catch {
          // not base64 JSON; keep the text
        }
      }
      const innerBody = (rawBody && typeof rawBody === "object" ? rawBody : {}) as {
        id?: unknown;
        name?: unknown;
        webUrl?: unknown;
        error?: { code?: unknown; message?: unknown };
      };
      if (innerStatus >= 200 && innerStatus < 300 && typeof innerBody.id === "string") {
        const where = typeof innerBody.webUrl === "string" ? innerBody.webUrl : typeof innerBody.name === "string" ? innerBody.name : innerBody.id;
        return { ok: true, message: `Upload succeeded: ${where}`, id: innerBody.id };
      }
      const graphError = innerBody.error && typeof innerBody.error.message === "string" ? innerBody.error.message : JSON.stringify(rawBody ?? "").slice(0, 300);
      return { ok: false, message: `Upload failed (Graph HTTP ${innerStatus || "?"}): ${graphError}` };
    }

    // Microsoft error body (Graph or Dataverse): {"error":{"code","message"}}.
    const msError = value && typeof value === "object" ? (value as { error?: unknown }).error : null;
    if (msError && typeof msError === "object" && typeof (msError as { message?: unknown }).message === "string") {
      const code = (msError as { code?: unknown }).code;
      return {
        ok: false,
        message: `Upload failed${statusText}: ${(msError as { message: string }).message}${typeof code === "string" && code ? ` (${code})` : ""}`
      };
    }

    // Dataverse Note created (Dynamics 365 Dataverse template).
    const annotationId = value && typeof value === "object" ? (value as { annotationid?: unknown }).annotationid : null;
    if (typeof annotationId === "string" && annotationId) {
      const fileName = (value as { filename?: unknown }).filename;
      return {
        ok: true,
        message: `Upload succeeded: Note ${annotationId}${typeof fileName === "string" ? ` (${fileName})` : ""}`,
        id: annotationId
      };
    }

    const typed = (value && typeof value === "object" ? value : {}) as {
      success?: unknown;
      id?: unknown;
      message?: unknown;
      errorCode?: unknown;
      errors?: unknown;
    };

    if (wireOk === false || (status !== null && status >= 400) || typed.success === false || (typeof typed.message === "string" && typeof typed.errorCode === "string")) {
      const errors = Array.isArray(typed.errors) ? typed.errors : [];
      const firstErrorMessage = errors
        .map((entry) => (entry && typeof entry === "object" ? (entry as { message?: unknown }).message : entry))
        .find((entry): entry is string => typeof entry === "string");
      const message = firstErrorMessage || (typeof typed.message === "string" ? typed.message : null) || snippet;
      if (/session expired or invalid/i.test(message) || typed.errorCode === "INVALID_SESSION_ID") {
        return {
          ok: false,
          message: "Token rejected (expired or invalid): Salesforce refused the access token. See the token status above for where to regenerate it."
        };
      }
      return { ok: false, message: `Upload failed${statusText}${message ? `: ${message}` : "."}` };
    }

    if (typed.success === true) {
      return {
        ok: true,
        message: typeof typed.id === "string" ? `Upload succeeded (Id: ${typed.id})` : "Upload succeeded.",
        id: typeof typed.id === "string" ? typed.id : undefined
      };
    }

    // No error and no Salesforce success record: only a 2xx status counts as
    // success, and the reply is shown so it can be checked.
    if (status !== null && status >= 200 && status < 300) {
      return { ok: true, message: `Upload accepted${statusText}${snippet ? `: ${snippet}` : "."}` };
    }
    return { ok: false, message: `Unrecognised reply${statusText}${snippet ? `: ${snippet}` : "."}` };
  }

  // Test upload against an OAuth2 connection's own URL (the httpSettings url
  // the fields were loaded from) with a Bearer token — the Test Connection
  // block shows this after a successful Login. Distinct from
  // buildTestUploadRequest, which posts to the Boomi gateway with Basic auth.
  function buildOAuthTestUploadRequest(
    url: string,
    base64Body: string,
    accessToken: string,
    fileName: string,
    accountId: string
  ): BoomiSendRequest {
    // Salesforce's ContentVersion endpoint does not take a raw file: it takes
    // a JSON record whose VersionData is the file, base64-encoded.
    let contentType = TEST_UPLOAD_CONTENT_TYPE;
    let body = base64Body;
    const endpoint = url.split("?")[0];
    if (/\/sobjects\/Attachment\/?$/i.test(endpoint)) {
      // Classic "Notes & Attachments": the file hangs off ParentId.
      const bytes = new TextEncoder().encode(
        JSON.stringify({ ParentId: accountId, Name: fileName, Body: base64Body, ContentType: TEST_UPLOAD_CONTENT_TYPE })
      );
      let binary = "";
      bytes.forEach((value) => {
        binary += String.fromCharCode(value);
      });
      body = btoa(binary);
      contentType = "application/json";
    } else if (/\/sobjects\/ContentVersion\/?$/i.test(endpoint)) {
      const record: Record<string, string> = {
        Title: fileName.replace(/\.[^.]*$/, "") || fileName,
        PathOnClient: fileName,
        VersionData: base64Body
      };
      if (accountId) {
        record.FirstPublishLocationId = accountId;
      }
      const bytes = new TextEncoder().encode(JSON.stringify(record));
      let binary = "";
      bytes.forEach((value) => {
        binary += String.fromCharCode(value);
      });
      body = btoa(binary);
      contentType = "application/json";
    }
    return {
      url,
      method: "POST",
      contentType,
      // No Content-Type here: the messaging layer already sets it from
      // contentType, and sending both made Salesforce see
      // "application/json, application/json" and refuse the request.
      headers: {
        Authorization: `Bearer ${accessToken}`,
        Accept: "*/*"
      },
      body,
      bodyEncoding: "base64",
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  // The connection's own URL (HttpSettings url), e.g. the Salesforce
  // ContentVersion endpoint the gateway's process posts to.
  function readConnectionUrl(connectionXml: string | null): string {
    if (!connectionXml) {
      return "";
    }
    const httpSettings = findElementByLocalNames(parseXmlDocument(connectionXml), ["HttpSettings"]);
    return httpSettings ? (httpSettings.getAttribute("url") || "").trim() : "";
  }

  // What Verify asks Salesforce for, by the kind of record the upload made:
  // ContentVersion ids start 068 (Files), Attachment ids 00P (Notes &
  // Attachments).
  const UPLOAD_VERIFY_QUERIES: Array<{ prefix: string; soql: (id: string) => string }> = [
    {
      prefix: "068",
      soql: (id) =>
        "SELECT Title, FileExtension, ContentSize, FirstPublishLocation.Name, CreatedBy.Name, CreatedDate " +
        `FROM ContentVersion WHERE Id = '${id}'`
    },
    {
      prefix: "00P",
      soql: (id) => `SELECT Name, BodyLength, Parent.Name, CreatedBy.Name, CreatedDate FROM Attachment WHERE Id = '${id}'`
    }
  ];

  // Finds the first "records" array in a reply, under however many
  // {body}/JSON-string layers the messaging library wrapped it in.
  function findQueryRecords(value: unknown, depth = 0): Array<Record<string, unknown>> | null {
    if (depth > 6 || value === null || value === undefined) {
      return null;
    }
    if (typeof value === "string") {
      try {
        return findQueryRecords(JSON.parse(value), depth + 1);
      } catch {
        return null;
      }
    }
    if (typeof value !== "object") {
      return null;
    }
    const record = value as { records?: unknown; body?: unknown };
    if (Array.isArray(record.records)) {
      return record.records as Array<Record<string, unknown>>;
    }
    return "body" in record ? findQueryRecords(record.body, depth + 1) : null;
  }

  function describeVerifiedUpload(row: Record<string, unknown>): string {
    const text = (value: unknown): string => (typeof value === "string" || typeof value === "number" ? String(value) : "");
    const nameOf = (value: unknown): string =>
      value && typeof value === "object" ? text((value as { Name?: unknown }).Name) : "";
    const title = text(row.Title) ? `${text(row.Title)}${text(row.FileExtension) ? `.${text(row.FileExtension)}` : ""}` : text(row.Name);
    const size = text(row.ContentSize) || text(row.BodyLength);
    const parent = nameOf(row.FirstPublishLocation) || nameOf(row.Parent);
    const createdBy = nameOf(row.CreatedBy);
    const createdDate = text(row.CreatedDate);
    return [
      `Found in Salesforce: ${title || "(untitled)"}`,
      size ? `${size} bytes` : "",
      parent ? `on ${parent}` : "",
      createdBy ? `uploaded by ${createdBy}` : "",
      createdDate ? new Date(createdDate).toLocaleString() : ""
    ]
      .filter(Boolean)
      .join(", ") + ".";
  }

  // After a successful upload: a link that opens the new record in
  // Salesforce, and Verify, which reads it back from Salesforce with the
  // page's token (a Login or a pasted one) and shows what is stored. The
  // token saved in Boomi cannot be used here, so without a page token Verify
  // says so and the link is the way to check.
  function appendUploadVerification(
    resultEl: HTMLElement,
    recordId: string,
    connectionUrl: string,
    getAccessToken: () => string
  ): void {
    let origin = "";
    try {
      origin = new URL(connectionUrl).origin;
    } catch {
      return;
    }
    const versionMatch = /\/services\/data\/(v\d+\.\d+)\//i.exec(connectionUrl);
    const apiVersion = versionMatch ? versionMatch[1] : "v59.0";

    const box = document.createElement("span");
    box.setAttribute("data-upload-verify", "");
    box.style.cssText = "display: inline-flex; flex-wrap: wrap; gap: 8px; align-items: baseline; margin-left: 8px;";

    // Salesforce redirects /<id> to the record's page in Lightning.
    const link = document.createElement("a");
    link.href = `${origin}/${encodeURIComponent(recordId)}`;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    link.textContent = "Open in Salesforce";
    box.appendChild(link);

    const query = UPLOAD_VERIFY_QUERIES.find((entry) => recordId.startsWith(entry.prefix));
    if (query && /^[a-zA-Z0-9]{15,18}$/.test(recordId)) {
      const verifyBtn = document.createElement("button");
      verifyBtn.type = "button";
      verifyBtn.className = "action-btn action-btn--small";
      verifyBtn.textContent = "Verify";

      const verifyResult = document.createElement("span");
      verifyResult.style.cssText = "font-size: 12px;";

      verifyBtn.addEventListener("click", () => {
        const accessToken = getAccessToken();
        if (!accessToken) {
          verifyResult.style.color = "#a04400";
          verifyResult.textContent =
            "Verify needs a Salesforce token: paste one in Test Connection's token box, or use Open in Salesforce.";
          return;
        }
        verifyBtn.disabled = true;
        verifyResult.style.color = "#4a5b6b";
        paintMessage(verifyResult, "Checking Salesforce...", false, "");
        void (async () => {
          try {
            const result = await executeBoomiRequest(
              {
                url: `${origin}/services/data/${apiVersion}/query?q=${encodeURIComponent(query.soql(recordId))}`,
                method: "GET",
                headers: { Authorization: `Bearer ${accessToken}`, Accept: "application/json" },
                skipHttpError: true,
                outputBody: true,
                enableProxy
              },
              ""
            );
            logInfo("upload-verify.response", { recordId, result });
            const records = findQueryRecords(result);
            if (records && records.length) {
              verifyResult.style.color = "#1e7e34";
              verifyResult.textContent = describeVerifiedUpload(records[0]);
            } else if (records) {
              verifyResult.style.color = "#c0392b";
              verifyResult.textContent = `Not found: Salesforce has no record ${recordId} (deleted, or a different org).`;
            } else {
              const outcome = describeUploadResult(result);
              verifyResult.style.color = "#c0392b";
              verifyResult.textContent = `Could not check: ${outcome.message.replace(/^Upload failed:?\s*/i, "")}`;
            }
          } catch (error: unknown) {
            verifyResult.style.color = "#c0392b";
            verifyResult.textContent = `Could not check: ${describeBoomiError(error)}`;
          }
          verifyBtn.disabled = false;
        })();
      });

      box.appendChild(verifyBtn);
      box.appendChild(verifyResult);
    }

    resultEl.appendChild(box);
  }

  function handleOAuthTestUpload(
    url: string,
    file: File,
    accessToken: string,
    accountId: string,
    button: HTMLButtonElement,
    resultEl: HTMLElement
  ): void {
    button.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(`Uploading ${file.name} to ${url}...`);

    void (async () => {
      try {
        const base64Body = await readFileAsBase64(file);
        logInfo("oauth-test-upload.request", {
          url,
          sourceFile: file.name,
          sourceBytes: file.size,
          contentType: TEST_UPLOAD_CONTENT_TYPE
        });
        const result = await executeBoomiRequest(
          buildOAuthTestUploadRequest(url, base64Body, accessToken, file.name, accountId),
          `Uploading ${file.name}...`
        );
        logInfo("oauth-test-upload.response", result);
        const outcome = describeUploadResult(result);
        setResultMessage(resultEl, outcome.ok, outcome.message);
        if (outcome.ok && outcome.id) {
          appendUploadVerification(resultEl, outcome.id, url, () => getOAuthTestConnectionFormToken(button));
        }
        setStatus(outcome.ok ? "Ready." : { stage: "error", message: outcome.message });
      } catch (error) {
        setResultMessage(resultEl, false, "Upload failed. Check browser console for details.");
        handleBoomiActionError("Test upload", error);
      }
      button.disabled = false;
    })();
  }

  // "Test Connection" accordion, created next to the accessToken Login button
  // but kept hidden until a login actually lands a token. Uploads a picked
  // file as base64 to the connection's URL with the Bearer token — the same
  // shape as the Settings panel's gateway test upload, minus the X-WSS-*
  // headers (those belong to the Boomi gateway route, not this URL).
  // tokenInput is the box for a token pasted just for this test; it is never
  // saved to the connection (buildUpdatedConnectionXml skips accessToken).
  function ensureOAuthTestConnectionSection(hostEl: HTMLElement, connectionUrl: string, tokenInput?: HTMLInputElement): void {
    if (hostEl.querySelector("[data-oauth-test-connection]")) {
      return;
    }

    const accordion = document.createElement("div");
    accordion.setAttribute("data-oauth-test-connection", "");
    accordion.style.cssText =
      "margin-top: 10px; border: 1px solid #e2e7ec; border-radius: 3px;";

    const header = document.createElement("button");
    header.type = "button";
    header.style.cssText =
      "display: flex; align-items: center; gap: 8px; width: 100%; padding: 8px 10px;" +
      "font-size: 12px; font-weight: 600; color: #2c3e50; text-align: left;" +
      "background: #f7f9fb; border: 0; border-radius: 3px; cursor: pointer;";

    const marker = document.createElement("span");
    marker.style.cssText = "font-size: 11px; color: #6b7885;";
    marker.textContent = "▸";

    const title = document.createElement("span");
    title.textContent = "Test Connection — upload straight to Salesforce with a token you paste (skips Boomi)";

    header.appendChild(marker);
    header.appendChild(title);

    const body = document.createElement("div");
    body.style.cssText = "padding: 10px 12px; display: none;";

    if (tokenInput) {
      const tokenField = document.createElement("div");
      tokenField.className = "api-url-test-field";
      const tokenLabel = document.createElement("label");
      tokenLabel.textContent = "Salesforce access token for this test (not saved)";
      tokenInput.placeholder = "Paste an access token. Boomi's saved token cannot be used here.";
      tokenInput.title = tokenInput.placeholder;
      tokenField.appendChild(tokenLabel);
      tokenField.appendChild(tokenInput);
      body.appendChild(tokenField);
    }

    header.addEventListener("click", () => {
      const open = body.style.display !== "none";
      body.style.display = open ? "none" : "block";
      marker.textContent = open ? "▸" : "▾";
      header.style.borderBottom = open ? "0" : "1px solid #e2e7ec";
    });

    if (connectionUrl) {
      const urlLabel = document.createElement("div");
      urlLabel.style.cssText =
        "margin-bottom: 6px; font-size: 12px; font-weight: 600; color: #4a5b6b; word-break: break-all;";
      urlLabel.textContent = connectionUrl;
      body.appendChild(urlLabel);

      let selectedFile: File | null = null;

      // Salesforce ContentVersion attaches the file to a record; this id
      // (an Account, for example) is where it lands. Optional.
      const accountField = document.createElement("div");
      accountField.className = "api-url-test-field";
      const accountLabel = document.createElement("label");
      accountLabel.textContent = "Account Id (optional)";
      const accountInput = document.createElement("input");
      accountInput.type = "text";
      accountInput.className = "api-url-test__account-id";
      accountField.appendChild(accountLabel);
      accountField.appendChild(accountInput);
      body.appendChild(accountField);

      const actions = document.createElement("div");
      actions.className = "api-url-test";

      const fileInput = document.createElement("input");
      fileInput.type = "file";
      fileInput.className = "api-url-test__file-input";

      const browseBtn = document.createElement("button");
      browseBtn.type = "button";
      browseBtn.className = "action-btn action-btn--small";
      browseBtn.textContent = "Browse";

      const uploadBtn = document.createElement("button");
      uploadBtn.type = "button";
      uploadBtn.className = "action-btn action-btn--primary action-btn--small";
      uploadBtn.textContent = "Test Upload File";
      uploadBtn.disabled = true;

      const fileNameEl = document.createElement("span");
      fileNameEl.className = "api-url-test__file-name";
      fileNameEl.textContent = "No file chosen";

      const uploadResultEl = document.createElement("span");
      uploadResultEl.className = "api-url-test__result";

      browseBtn.addEventListener("click", () => {
        fileInput.click();
      });

      fileInput.addEventListener("change", () => {
        selectedFile = fileInput.files && fileInput.files[0] ? fileInput.files[0] : null;
        fileNameEl.textContent = selectedFile ? selectedFile.name : "No file chosen";
        uploadBtn.disabled = !selectedFile;
        setResultMessage(uploadResultEl, null);
      });

      uploadBtn.addEventListener("click", () => {
        if (!selectedFile) {
          return;
        }
        // Read at click time so a later re-Login does not upload with the
        // token from the first, and a pasted/typed token needs no Login.
        const accessToken = getOAuthTestConnectionFormToken(uploadBtn);
        if (!accessToken) {
          setResultMessage(
            uploadResultEl,
            false,
            "No access token for this test: paste a Salesforce access token in the box above (Boomi's saved token is encrypted and cannot be used here), or use Test Boomi Connection instead."
          );
          return;
        }
        const uploadUrl = getOAuthTestConnectionUrl(uploadBtn) || connectionUrl;
        if (!uploadUrl) {
          setResultMessage(
            uploadResultEl,
            false,
            "Fill in the connection URL first — there is nothing to upload to."
          );
          return;
        }
        if (/salesforce\.com/i.test(uploadUrl) && !/\/services\/data\//i.test(uploadUrl)) {
          setResultMessage(
            uploadResultEl,
            false,
            "The connection url is only the Salesforce org address. Set it to the upload endpoint, e.g. https://<org>.my.salesforce.com/services/data/v55.0/sobjects/ContentVersion (or …/sobjects/Attachment), then try again."
          );
          return;
        }
        handleOAuthTestUpload(
          uploadUrl,
          selectedFile,
          accessToken,
          accountInput.value.trim(),
          uploadBtn,
          uploadResultEl
        );
      });

      actions.appendChild(browseBtn);
      actions.appendChild(uploadBtn);
      actions.appendChild(fileNameEl);
      actions.appendChild(uploadResultEl);
      actions.appendChild(fileInput);
      body.appendChild(actions);
    } else {
      const note = document.createElement("div");
      note.className = "api-url-test-fields__empty";
      note.textContent = "Fill in the connection URL above, then upload a file to test the token.";
      body.appendChild(note);
    }

    accordion.appendChild(header);
    accordion.appendChild(body);
    hostEl.appendChild(accordion);
  }

  // "Test Boomi Connection" accordion, directly under Test Connection. Where
  // Test Connection posts to the provider's own URL, this one posts through the
  // Boomi API gateway: the same parameter fields (accountId, fileName,
  // accessToken, …) and file picker as the API URL test block, built on every
  // open so it always uses the API URLs listed at that moment. Unlike Test
  // Connection it is not hidden until a login, because the gateway call can be
  // made with a pasted token or the one remembered from an earlier Login.
  function ensureBoomiGatewayTestSection(hostEl: HTMLElement): void {
    if (hostEl.querySelector("[data-boomi-gateway-test]")) {
      return;
    }

    const accordion = document.createElement("div");
    accordion.setAttribute("data-boomi-gateway-test", "");
    accordion.style.cssText = "margin-top: 10px; border: 1px solid #e2e7ec; border-radius: 3px;";

    const header = document.createElement("button");
    header.type = "button";
    header.style.cssText =
      "display: flex; align-items: center; gap: 8px; width: 100%; padding: 8px 10px;" +
      "font-size: 12px; font-weight: 600; color: #2c3e50; text-align: left;" +
      "background: #f7f9fb; border: 0; border-radius: 3px; cursor: pointer;";

    const marker = document.createElement("span");
    marker.style.cssText = "font-size: 11px; color: #6b7885;";
    marker.textContent = "▸";

    const title = document.createElement("span");
    title.textContent = "Test Boomi Connection — upload a file through the Boomi API gateway";

    header.appendChild(marker);
    header.appendChild(title);

    const body = document.createElement("div");
    body.style.cssText = "padding: 10px 12px; display: none;";

    const fillBody = (): void => {
      body.innerHTML = "";

      if (!gatewayTestEntries.length) {
        const note = document.createElement("div");
        note.className = "api-url-test-fields__empty";
        note.textContent = "No API endpoint published for this connection.";
        body.appendChild(note);
        return;
      }

      gatewayTestEntries.forEach((entry, index) => {
        const block = document.createElement("div");
        if (index > 0) {
          block.style.cssText = "margin-top: 14px; padding-top: 14px; border-top: 1px dashed #e2e7ec;";
        }

        const heading = document.createElement("div");
        heading.style.cssText =
          "margin-bottom: 6px; font-size: 12px; font-weight: 600; color: #4a5b6b; word-break: break-all;";
        heading.textContent = entry.label;

        block.appendChild(heading);
        block.appendChild(buildTestUploadControls(entry.url));
        body.appendChild(block);
      });
    };

    header.addEventListener("click", () => {
      const open = body.style.display !== "none";
      if (!open) {
        fillBody();
      }
      body.style.display = open ? "none" : "block";
      marker.textContent = open ? "▸" : "▾";
      header.style.borderBottom = open ? "0" : "1px solid #e2e7ec";
    });

    accordion.appendChild(header);
    accordion.appendChild(body);
    hostEl.appendChild(accordion);

    // This section does what the "Test Upload file to this api endpoint" block
    // at the end of the form does, so only one of them is shown. The block
    // comes back (clearXeroResults) when another connection is loaded.
    if (testUploadSectionEl) {
      testUploadSectionEl.style.display = "none";
    }
  }

  // Revealed by applyConnectorLoginToken once a token is in hand.
  function showOAuthTestConnectionSection(hostEl: HTMLElement): void {
    const accordion = hostEl.querySelector<HTMLElement>("[data-oauth-test-connection]");
    if (accordion) {
      accordion.style.display = "";
    }
  }


  // ── Validate Credentials (preflight) ──────────────────────────────────────
  //
  // Runs before Login/Test Upload: proves the four things Login needs are
  // actually correct — clientId, clientSecret, the access-token URL and the
  // authorization URL — plus any access token already in the form. Each check
  // is reported on its own line so one bad value is named, not buried in a
  // generic "login failed".

  interface PreflightCheckResult {
    ok: boolean | "skipped";
    label: string;
    detail: string;
  }

  // A token-endpoint probe that uses only what the form already has. Client
  // credentials is the one grant that takes just clientId + clientSecret;
  // Salesforce answers invalid_client for a wrong pair, which is precisely
  // what this check is for. unsupported_grant_type still proves the endpoint
  // and credentials are right — the app just disallows that grant.
  function buildClientCredentialsProbeRequest(tokenUrl: string, clientId: string, clientSecret: string): BoomiSendRequest {
    return {
      url: tokenUrl,
      method: "POST",
      contentType: "application/x-www-form-urlencoded",
      headers: { Accept: "application/json" },
      body: [
        "grant_type=client_credentials",
        `client_id=${encodeURIComponent(clientId)}`,
        `client_secret=${encodeURIComponent(clientSecret)}`
      ].join("&"),
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  // Reads the OAuth payload whether the runtime resolved it or threw it — a
  // 200 with an error body is rare but possible.
  function readTokenProbeOutcome(result: unknown): { ok: boolean; detail: string; instanceUrl: string } {
    const record = readOAuthPayload(result);

    if (record && typeof record.access_token === "string" && record.access_token) {
      const instanceUrl = typeof record.instance_url === "string" ? record.instance_url : "";
      return {
        ok: true,
        detail: instanceUrl ? `Token endpoint accepted the client (org: ${instanceUrl}).` : "Token endpoint accepted the client.",
        instanceUrl
      };
    }

    const code = record && typeof record.error === "string" ? record.error : "";
    const description = record && typeof record.error_description === "string" ? record.error_description : "";

    // Salesforce gives these same answers for a right and a wrong secret when
    // the app does not allow the client-credentials grant: they prove the
    // token URL and client ID, nothing about the secret. Generate in Boomi is
    // the first thing that uses it.
    if (code === "unsupported_grant_type" || (code === "invalid_grant" && /client credentials/i.test(description))) {
      return {
        ok: true,
        detail:
          "token URL and client ID are valid. The secret cannot be checked here because the app does not allow the " +
          "client-credentials grant; Generate in Boomi will reject a wrong one.",
        instanceUrl: ""
      };
    }

    const message = [code, description].filter(Boolean).join(" — ") || "the token endpoint rejected the request";
    return { ok: false, detail: message, instanceUrl: "" };
  }

  // Asks the authorize URL what Boomi's Generate asks: this client, Boomi's
  // callback and a PKCE challenge. Salesforce redirects to its login page when
  // all three are accepted, and otherwise answers 400 with a page naming the
  // reason (error=redirect_uri_mismatch, invalid_client_id, ...). The
  // challenge is a fixed sample; nobody ever completes this login.
  const AUTHORIZE_PROBE_CODE_CHALLENGE = "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuKW4h7_yYQ";

  function getBoomiOAuthCallbackUrl(): string {
    return `https://platform.boomi.com/account/${getBoomiAccountId()}/oauth2/callback`;
  }

  function buildAuthorizeProbeRequest(authorizeUrl: string, clientId: string): BoomiSendRequest {
    const url = `${authorizeUrl}${authorizeUrl.includes("?") ? "&" : "?"}` +
      `response_type=code&client_id=${encodeURIComponent(clientId)}` +
      `&redirect_uri=${encodeURIComponent(getBoomiOAuthCallbackUrl())}` +
      `&code_challenge=${AUTHORIZE_PROBE_CODE_CHALLENGE}&code_challenge_method=S256`;
    return {
      url,
      method: "GET",
      headers: { Accept: "text/html,application/json" },
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  // The rejection carries the reason as "error=<code>": the whole body is
  // "error=...&error_description=..." through the runtime, or a link in the
  // HTML page when called directly.
  function readAuthorizeProbeError(result: unknown): string {
    const text = typeof result === "string" ? result : (() => {
      try {
        return JSON.stringify(result) || "";
      } catch (_error) {
        return "";
      }
    })();
    const match = /(?:^|[^a-z_])error=([a-z_]+)/i.exec(text);
    return match ? match[1] : "";
  }

  function describeAuthorizeProbeError(code: string): string {
    if (code === "redirect_uri_mismatch") {
      return `redirect_uri_mismatch: add ${getBoomiOAuthCallbackUrl()} to the app's Callback URL list.`;
    }
    if (code === "invalid_client_id") {
      return "invalid_client_id: this org has no app with that client ID (check the client ID and the authorization URL's org).";
    }
    return `the authorize endpoint rejected the request (${code}).`;
  }

  // Validates one access token against the provider's lightweight
  // service-discovery endpoint rather than uploading a file.
  function buildAccessTokenProbeRequest(connectionUrl: string, accessToken: string): BoomiSendRequest {
    const base = connectionUrl.replace(/\/+$/, "");
    const url = `${base}/services/oauth2/userinfo`;
    return {
      url,
      method: "GET",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        Accept: "application/json"
      },
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  // One row per check line; created once and reused so re-running replaces
  // stale results instead of stacking them.
  function ensurePreflightResultList(resultEl: HTMLElement): HTMLElement {
    let list = resultEl.querySelector<HTMLElement>("[data-preflight-results]");
    if (list) {
      list.textContent = "";
      return list;
    }
    list = document.createElement("div");
    list.setAttribute("data-preflight-results", "");
    list.style.cssText = "display: flex; flex-direction: column; gap: 4px; margin-top: 8px; width: 100%;";
    resultEl.appendChild(list);
    return list;
  }

  function renderPreflightRow(list: HTMLElement, result: PreflightCheckResult): void {
    const row = document.createElement("div");
    row.style.cssText = "display: flex; gap: 8px; align-items: baseline; font-size: 12px; line-height: 1.4;";

    const mark = document.createElement("span");
    mark.style.cssText = "flex-shrink: 0; font-weight: 700;";
    if (result.ok === true) {
      mark.textContent = "\u2713";
      mark.style.color = "#1e7e34";
    } else if (result.ok === "skipped") {
      mark.textContent = "\u2013";
      mark.style.color = "#6b7885";
    } else {
      mark.textContent = "\u00d7";
      mark.style.color = "#c0392b";
    }

    const text = document.createElement("span");
    text.style.cssText = "color: #2c3e50;";
    text.textContent = result.detail ? `${result.label}: ${result.detail}` : result.label;

    row.appendChild(mark);
    row.appendChild(text);
    list.appendChild(row);
  }

  // The button handler: reads the live form values, then runs each probe in
  // sequence so the user sees results land progressively rather than after one
  // long wait. A failed probe is the answer, not an error to surface elsewhere.
  function handleValidateCredentials(
    fields: OAuthField[],
    inputs: HTMLInputElement[],
    accessTokenInput: HTMLInputElement,
    validateBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): void {
    const values = readConnectorValues(fields, inputs);
    const connectionUrl = findConnectorValue(values, "httpSettings", "url");
    const configuredAuthorizeUrl = findConnectorValue(values, "authorizationTokenEndpoint", "url");
    const configuredTokenUrl = findConnectorValue(values, "accessTokenEndpoint", "url");
    const authorizeUrl = resolveProviderOAuthUrl(configuredAuthorizeUrl, connectionUrl);
    const tokenUrl = resolveProviderOAuthUrl(configuredTokenUrl, connectionUrl);
    const clientId = findConnectorValue(values, "credentials", "clientId");
    // Blank after an Update: fall back to what was typed earlier on this page.
    const typedClientSecret = findConnectorValue(values, "credentials", "clientSecret");
    const clientSecret = typedClientSecret || (clientId ? typedClientSecrets.get(clientId) || "" : "");
    const accessToken = getOAuthTestConnectionFormToken(accessTokenInput);

    validateBtn.disabled = true;
    const list = ensurePreflightResultList(resultEl);
    setStatus("Validating credentials...");

    let tokenProbeInstanceUrl = "";

    const checks: Array<() => Promise<PreflightCheckResult>> = [];

    // Check 1: clientId + clientSecret + token URL — is the client accepted?
    checks.push(async () => {
      // A loaded connection always shows its secret blank: Boomi never returns
      // it. That is not a mistake, so it is not marked as one.
      if (clientId && tokenUrl && !clientSecret) {
        return {
          ok: "skipped" as const,
          label: "Token URL + client ID + secret",
          detail: "the clientSecret field is blank. Boomi never shows a saved secret, so type it again to check it."
        };
      }
      if (!clientId || !clientSecret || !tokenUrl) {
        const missing = [clientId ? "" : "clientId", clientSecret ? "" : "clientSecret", tokenUrl ? "" : "accessTokenEndpoint"].filter(Boolean);
        return {
          ok: false as const,
          label: "Token URL + client ID + secret",
          detail: `fill in ${missing.join(", ")} first`
        };
      }
      const probeRequest = buildClientCredentialsProbeRequest(tokenUrl, clientId, clientSecret);
      try {
        const result = await executeBoomiRequest(probeRequest, "");
        const outcome = readTokenProbeOutcome(result);
        tokenProbeInstanceUrl = outcome.instanceUrl;
        return { ok: outcome.ok, label: "Token URL + client ID + secret", detail: outcome.detail };
      } catch (error: unknown) {
        return {
          ok: false as const,
          label: "Token URL + client ID + secret",
          detail: describeBoomiError(error)
        };
      }
    });

    // Client credentials has no login step: no authorize endpoint is involved and
    // Boomi fetches the token itself, so checks 2 and 3 do not apply to it.
    const isClientCredentials = !!currentConnectionXml && /grantType="client_credentials"/.test(currentConnectionXml);

    // Check 2: clientId + authorize URL — does the endpoint know this client?
    checks.push(async () => {
      if (isClientCredentials) {
        return {
          ok: "skipped" as const,
          label: "Authorization URL + client ID",
          detail: "not used by the client-credentials grant."
        };
      }
      if (!clientId || !authorizeUrl) {
        const missing = [clientId ? "" : "clientId", authorizeUrl ? "" : "authorizationTokenEndpoint"].filter(Boolean);
        return {
          ok: false as const,
          label: "Authorization URL + client ID",
          detail: `fill in ${missing.join(", ")} first`
        };
      }
      const probeRequest = buildAuthorizeProbeRequest(authorizeUrl, clientId);
      try {
        const result = await executeBoomiRequest(probeRequest, "");
        const errorCode = readAuthorizeProbeError(result);
        if (errorCode) {
          return { ok: false as const, label: "Authorization URL + client ID", detail: describeAuthorizeProbeError(errorCode) };
        }
        return {
          ok: true as const,
          label: "Authorization URL + client ID",
          detail: "the app accepts this client with Boomi's callback URL, so Generate in Boomi can log in."
        };
      } catch (error: unknown) {
        const errorCode = readAuthorizeProbeError(error instanceof Error ? error.message : error);
        return {
          ok: false as const,
          label: "Authorization URL + client ID",
          detail: errorCode ? describeAuthorizeProbeError(errorCode) : describeBoomiError(error)
        };
      }
    });

    // Check 3: access token — is it live, and for which org?
    checks.push(async () => {
      if (isClientCredentials) {
        return {
          ok: "skipped" as const,
          label: "Access token",
          detail: "Boomi fetches the token itself for the client-credentials grant."
        };
      }
      if (!accessToken) {
        return {
          ok: "skipped" as const,
          label: "Access token",
          detail: "no token in the form — click Login, or paste one, to check it."
        };
      }
      if (!connectionUrl) {
        return {
          ok: false as const,
          label: "Access token",
          detail: "fill in the connection URL first — the token is checked against its host."
        };
      }
      const probeRequest = buildAccessTokenProbeRequest(connectionUrl, accessToken);
      try {
        const result = await executeBoomiRequest(probeRequest, "");
        const record = readOAuthPayload(result);
        const userId = record && typeof record.user_id === "string" ? record.user_id : "";
        const orgId = record && typeof record.organization_id === "string" ? record.organization_id : "";
        const suffix = orgId ? ` (org: ${orgId})` : userId ? ` (user: ${userId})` : "";
        return { ok: true as const, label: "Access token", detail: `token is live${suffix}.` };
      } catch (error: unknown) {
        return {
          ok: false as const,
          label: "Access token",
          detail: describeBoomiError(error)
        };
      }
    });

    // Check 4: host consistency — does the org the token probe reported match
    // the host the upload/test would go to?
    checks.push(() => {
      const instanceUrl = tokenProbeInstanceUrl;
      if (!instanceUrl || !connectionUrl) {
        return Promise.resolve({
          ok: "skipped" as const,
          label: "Host match",
          detail: "no org URL from a token probe to compare against."
        });
      }
      try {
        const instanceHost = new URL(instanceUrl).host;
        const connectionHost = new URL(connectionUrl).host;
        const ok = instanceHost === connectionHost;
        return Promise.resolve({
          ok,
          label: "Host match",
          detail: ok ? `token's ${instanceHost} matches the connection URL.` : `token is for ${instanceHost}, connection URL is ${connectionHost}.`
        });
      } catch (_err) {
        return Promise.resolve({ ok: "skipped" as const, label: "Host match", detail: "could not parse one of the URLs." });
      }
    });

    // Run sequentially so status and rows track one check at a time.
    void (async () => {
      try {
        for (const run of checks) {
          const result = await run();
          renderPreflightRow(list, result);
        }
      } catch (error: unknown) {
        logError("preflight.unexpected_error", { message: error instanceof Error ? error.message : String(error) });
      }
      validateBtn.disabled = false;
      setStatus("Ready.");
    })();
  }

  // The gateway takes the file as the raw request body. base64 is only how the
  // bytes survive the JSON messaging hop; the runtime decodes before sending.
  function readFileAsBase64(file: File): Promise<string> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();

      reader.onload = () => {
        const result = typeof reader.result === "string" ? reader.result : "";
        const commaIdx = result.indexOf(",");
        resolve(commaIdx >= 0 ? result.slice(commaIdx + 1) : result);
      };
      reader.onerror = () => {
        reject(reader.error || new Error(`Could not read ${file.name}.`));
      };

      reader.readAsDataURL(file);
    });
  }

  function buildTestUploadRequest(
    url: string,
    base64Body: string,
    headerValues: Record<string, string>
  ): BoomiSendRequest {
    // Basic auth from the logged-in user's Shared Web Server username and the
    // token on the User tab — the same pair the gateway spec is
    // fetched with.
    const authorization = buildApiGatewayAuthHeader();
    if (!authorization) {
      throw new Error(
        "No Boomi username or token loaded yet. Open the User tab first."
      );
    }

    // Content-Type comes from contentType below; listing it here too makes the
    // request carry "application/pdf, application/pdf".
    const headers: Record<string, string> = {
      Authorization: authorization,
      Accept: "*/*"
    };

    // An empty header still reaches the process as "set", which would hide
    // the connection's own default for it.
    Object.keys(headerValues).forEach((name) => {
      if (headerValues[name]) {
        headers[`X-WSS-${name}`] = headerValues[name];
      }
    });

    return {
      url,
      method: "POST",
      contentType: TEST_UPLOAD_CONTENT_TYPE,
      headers,
      body: base64Body,
      bodyEncoding: "base64",
      // An upload runs the whole process (for Microsoft, a token request
      // first), which can take well over 30 seconds on a cold cloud runtime.
      waitSeconds: 120,
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  // The gateway answers 502 after about 30 s, and a process that starts cold can
  // need longer than that. The process still runs to the end, so a gateway
  // timeout is not proof the upload failed.
  function describeGatewayUploadError(error: unknown): string {
    const typed = error as { message?: string; downstreamFailure?: { statusCode?: number } } | null;
    const status = typed && typed.downstreamFailure ? typed.downstreamFailure.statusCode : undefined;
    const text = typed && typed.message ? typed.message : String(error);

    if (status === 502 || status === 503 || status === 504 || /\b50[234]\b|bad gateway|time-?d? ?out/i.test(text)) {
      return "The gateway gave up waiting before the Boomi process answered. The process may still have finished: check the file in the provider (for Salesforce, Files on the record) before uploading again.";
    }

    return "Upload failed. Check browser console for details.";
  }

  function handleTestUpload(
    url: string,
    file: File,
    button: HTMLButtonElement,
    resultEl: HTMLElement,
    headerValues: Record<string, string>
  ): void {
    if (!buildApiGatewayAuthHeader()) {
      setResultMessage(resultEl, false, "Upload failed: no Boomi token. Open the User tab first.");
      setStatus({
        stage: "error",
        message: "Test upload needs your Boomi token. Open the User tab first."
      });
      return;
    }

    button.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(`Uploading ${file.name} to ${url}...`);

    void (async () => {
      try {
        const base64Body = await readFileAsBase64(file);
        logInfo("test-upload.request", {
          url,
          sourceFile: file.name,
          sourceBytes: file.size,
          headers: headerValues,
          contentType: TEST_UPLOAD_CONTENT_TYPE,
          // Token itself stays out of the log.
          basicAuthUser: currentBoomiUsername
        });

        const result = await executeBoomiRequest(
          buildTestUploadRequest(url, base64Body, headerValues),
          `Uploading ${file.name}...`
        );
        // Full response stays in the console for debugging; the UI only
        // needs pass/fail plus the new record id.
        logInfo("test-upload.response", result);
        const outcome = describeUploadResult(result);
        setResultMessage(resultEl, outcome.ok, outcome.message);
        // The gateway URL is Boomi's; the file went to the org in the
        // connection's own URL.
        const connectionUrl = readConnectionUrl(currentConnectionXml);
        if (outcome.ok && outcome.id && connectionUrl && /salesforce\.com/i.test(connectionUrl)) {
          appendUploadVerification(resultEl, outcome.id, connectionUrl, () => getOAuthTestConnectionFormToken(button));
        }
        // The token status line names where to Regenerate; the result line
        // only has room for what happened.
        // Only results that say something about the token are recorded: a
        // success, or Salesforce refusing it (not e.g. a 404 for an
        // undeployed endpoint).
        const tokenRefused = !outcome.ok && isTokenRefusedReply(`${outcome.message} ${String(JSON.stringify(result))}`);
        if (outcome.ok || tokenRefused) {
          recordTokenTest(outcome.ok);
        }
        const tokenView = getSettingsTokenView();
        if (tokenRefused) {
          setTokenStatus("refused");
        } else if (outcome.ok && tokenView) {
          setTokenStatus(tokenView.holder ? "ready" : tokenView.state === "refused" ? "missing" : tokenView.state);
        }
        setStatus(outcome.ok ? "Ready." : { stage: "error", message: outcome.message });
      } catch (error) {
        setResultMessage(resultEl, false, describeGatewayUploadError(error));
        handleBoomiActionError("Test upload", error);
        if (isTokenRefusedReply(`${describeGatewayUploadError(error)} ${describeBoomiError(error)}`)) {
          recordTokenTest(false);
          setTokenStatus("refused");
        }
      }
      button.disabled = false;
    })();
  }

  function setBusyState(isBusy: boolean): void {
    [loadBtn, createBtn, createTemplateBtn].forEach((button) => {
      // Skip disabled buttons: an inline opacity here would override the
      // disabled styling and make them look available.
      if (!button || (button as HTMLButtonElement).disabled) {
        return;
      }

      button.style.pointerEvents = isBusy ? "none" : "auto";
      button.style.opacity = isBusy ? "0.6" : "1";
    });
  }

  function getBoomiDefaultHeaders(accept: string): Record<string, string> {
    if (!currentBoomiAuthHeader) {
      throw new Error(
        `No Boomi API token for account "${getBoomiAccountId()}" yet — it comes from the master account record or the setup form.`
      );
    }
    return {
      Authorization: currentBoomiAuthHeader,
      Accept: accept
    };
  }

  function buildBoomiFlowPayload(send: BoomiSendRequest): { name: string; body: Record<string, unknown> } {
    // Every request funnels through here, so applying the corporate proxy
    // once here (rather than per build*Request function) is what makes
    // useCorporateProxy actually affect all requests, not just the few that
    // happened to set enableProxy themselves.
    const requestEnableProxy = send.enableProxy !== undefined ? send.enableProxy : enableProxy;
    return {
      name: "exec_flow",
      body: {
        parameters: {
          send: {
            url: send.url,
            method: send.method,
            contentType: send.contentType,
            headers: send.headers,
            body: send.body,
            bodyEncoding: send.bodyEncoding || null,
            skipHttpError: send.skipHttpError !== false,
            outputBody: send.outputBody !== false,
            enableProxy: requestEnableProxy,
            proxy: send.proxy || buildRequestProxy(proxyConfig, requestEnableProxy)
          }
        },
        sync: true,
        validityPeriodSeconds: 3600,
        secret: null
      }
    };
  }

  function extractJobBody(jobResult: unknown): unknown {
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

  async function executeBoomiRequest(send: BoomiSendRequest, pendingMessage: string): Promise<unknown> {
    if (!client) {
      const message = isLocalDevHost
        ? "Messaging library is not initialized. Start custom-messaging-api, then reload."
        : "Messaging library is not initialized.";
      setStatus(message);
      logError("job.create.blocked", {
        reason: "client_not_initialized",
        mode: isLocalDevHost ? "local-dev" : "runtime"
      });
      throw new Error(message);
    }

    const payload = buildBoomiFlowPayload(send);
    const requestSection = getPayloadRequestSection(payload);

    logInfo("job.schedule.request", {
      flowName: payload.name,
      url: requestSection ? requestSection.url : null,
      method: requestSection ? requestSection.method : null,
      mode: "exec-flow-unified",
      enableProxy,
      runtimeHost
    });

    const scheduleRes: unknown = await client.executeFlow({ name: payload.name, body: payload.body });
    logInfo("job.schedule.response", scheduleRes);
    console.log("[custom-ui-dev] executeFlow response", scheduleRes);

    let jobResult: unknown;
    if (
      scheduleRes &&
      typeof scheduleRes === "object" &&
      typeof (scheduleRes as { jobId?: unknown }).jobId === "string"
    ) {
      // Empty pendingMessage means "don't touch the status bar" (used by
      // background loads like providers/environment) — setting it would
      // blank out "Ready." and leave the status pill empty.
      if (pendingMessage) {
        setStatus(pendingMessage);
      }
      jobResult = await pollJob((scheduleRes as { jobId: string }).jobId, send.waitSeconds || 30);
    } else {
      jobResult = scheduleRes;
    }

    console.log("[custom-ui-dev] job result response", jobResult);

    if (!jobResult || typeof jobResult !== "object" || typeof (jobResult as { status?: unknown }).status !== "number") {
      return jobResult;
    }

    const failure = getDownstreamFailure(jobResult);
    if (failure) {
      throw Object.assign(new Error(failure.message), {
        downstreamFailure: failure,
        jobResult
      });
    }

    return extractJobBody(jobResult);
  }

  // Same as executeBoomiRequest, but logs the exact url/method/body being
  // sent, and re-logs them (tagged with stepLabel) if that specific request
  // fails — for a multi-request chain, the generic final error alone doesn't
  // say which step or payload caused it.
  async function executeBoomiRequestLogged(
    stepLabel: string,
    send: BoomiSendRequest,
    pendingMessage: string
  ): Promise<unknown> {
    logInfo(`request.${stepLabel}`, {
      url: send.url,
      method: send.method,
      contentType: send.contentType,
      body: send.body
    });

    try {
      return await executeBoomiRequest(send, pendingMessage);
    } catch (error: unknown) {
      logError(`request_failed.${stepLabel}`, {
        url: send.url,
        method: send.method,
        contentType: send.contentType,
        body: send.body,
        message: error instanceof Error ? error.message : String(error),
        downstreamFailure: (error as { downstreamFailure?: unknown } | null)?.downstreamFailure ?? null
      });
      throw error;
    }
  }

  // The customer's API gateway spec. Its Basic credentials are the Shared Web
  // Server username and token loaded on the User tab.
  function buildOpenApiSpecRequest(authorization: string): BoomiSendRequest {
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

  function buildApiGatewayAuthHeader(): string | null {
    if (!currentBoomiUsername || !currentBoomiToken) {
      return null;
    }

    return `Basic ${btoa(`${currentBoomiUsername}:${currentBoomiToken}`)}`;
  }

  // Each OpenAPI tag is one provider, e.g. tags [salesforce, xero].
  function collectProviderTags(spec: unknown): Provider[] {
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
  function toProviderLabel(tag: string): string {
    return tag.charAt(0).toUpperCase() + tag.slice(1);
  }

  function renderProviderOptions(providers: Provider[], preferred: string): void {
    if (!providerSelect) {
      return;
    }

    const select = providerSelect;
    select.innerHTML = "";

    providers.forEach((provider) => {
      const option = document.createElement("option");
      option.value = provider.label;
      option.textContent = provider.label;
      // The raw tag is the gateway path segment, e.g. /salesforce/uploadFile.
      option.setAttribute("data-provider-tag", provider.tag);
      select.appendChild(option);
    });

    const labels = providers.map((provider) => provider.label);
    select.value = labels.indexOf(preferred) >= 0 ? preferred : labels[0] || "";
    select.disabled = false;
    updateProviderUI();
  }

  // Placeholder shown while the provider list is loading, or when none could
  // be loaded. There is no built-in list to fall back to.
  function setProviderPlaceholder(optionText: string, message: string, isError?: boolean): void {
    if (!providerSelect) {
      return;
    }

    const select = providerSelect;
    select.innerHTML = "";

    const option = document.createElement("option");
    option.value = "";
    option.textContent = optionText;
    option.disabled = true;
    option.selected = true;
    select.appendChild(option);
    select.disabled = true;

    updateProviderUI();
    // updateProviderUI writes the generic "no provider" text; this is the
    // specific reason.
    setProviderMessage(message, isError);
  }

  async function loadProviders(): Promise<void> {
    if (!providerSelect || !client) {
      return;
    }

    const previous = providerSelect.value;
    const authorization = buildApiGatewayAuthHeader();

    if (!authorization) {
      // A registered Shared Web Server user may simply have no token generated
      // yet — a valid state, but the gateway's Basic auth needs that token.
      const message = currentBoomiUsername
        ? `Cannot load providers: user "${currentBoomiUsername}" has no token generated yet. Generate one on the User tab.`
        : "Cannot load providers without your user token.";
      logError("providers.load_skipped", {
        reason: currentBoomiUsername ? "user_token_not_generated" : "no_shared_web_server_user",
        username: currentBoomiUsername
      });
      setProviderPlaceholder("No providers", message, true);
      if (currentBoomiUsername && providerMessage) {
        // The token is made here too, not only on the User tab; a
        // successful reset reloads the providers, which replaces this message.
        const generateBtn = document.createElement("a");
        generateBtn.href = "#";
        generateBtn.className = "action-btn action-btn--primary";
        generateBtn.style.marginLeft = "8px";
        generateBtn.textContent = "Generate token";
        const username = currentBoomiUsername;
        generateBtn.addEventListener("click", (event) => {
          event.preventDefault();
          setProviderMessage(`Generating a token for "${username}"...`);
          void handleResetToken().then((problem) => {
            if (problem) {
              setProviderMessage(`Could not generate a token for "${username}": ${problem}`, true);
            }
          });
        });
        providerMessage.appendChild(generateBtn);
      }
      return;
    }

    if (!currentApiGatewayBaseUrl) {
      logError("providers.load_skipped", { reason: "no_api_gateway_base_url" });
      setProviderPlaceholder(
        "No providers",
        "Cannot load providers: the runtime's Shared Web Server settings have no base URL.",
        true
      );
      return;
    }

    setProviderPlaceholder("Loading providers...", "Loading providers...");

    const specRequest = buildOpenApiSpecRequest(authorization);
    // True once the gateway has answered with a real spec, i.e. the API
    // Service is deployed even if the spec lists nothing.
    let specServed = false;
    const fetchProviders = async (): Promise<Provider[]> => {
      const spec: unknown = await executeBoomiRequest(specRequest, "");
      openApiSpec = deepParse(spec);
      const found = collectProviderTags(openApiSpec);

      if (found.length) {
        return found;
      }

      // The spec only tags routes whose processes are deployed, so with every
      // process undeployed it is empty although the API Service is fine. Take
      // the providers from the routes instead, so a connection can still be
      // chosen and deployed again.
      if (isServedOpenApiSpec(openApiSpec)) {
        specServed = true;
        const fromRoutes = await collectProvidersFromApiRoutes();
        if (fromRoutes.length) {
          logInfo("providers.loaded_from_routes", { providers: fromRoutes.map((provider) => provider.tag) });
          return fromRoutes;
        }
      }
      throw new Error("OpenAPI spec contained no tags.");
    };

    try {
      const providers = await fetchProviders();
      logInfo("providers.loaded", {
        url: getOpenApiSpecUrl(),
        providers: providers.map((provider) => provider.tag)
      });
      renderProviderOptions(providers, previous);
    } catch (error: unknown) {
      logError("providers.load_failed", {
        url: getOpenApiSpecUrl(),
        message: error instanceof Error ? error.message : String(error)
      });

      // A recreated environment loses the API Service's deployment, so the
      // gateway serves nothing (401) and no provider can be listed. Deploy it
      // again and give the gateway a moment to come up. A served spec means it
      // is deployed already, so redeploying would change nothing.
      if (!specServed && (await deployApiServiceIfMissing())) {
        setProviderPlaceholder("Loading providers...", "The API Service was not deployed; deploying it...");
        for (let attempt = 0; attempt < 10; attempt += 1) {
          await new Promise((resolve) => setTimeout(resolve, 6000));
          try {
            const providers = await fetchProviders();
            logInfo("providers.loaded_after_redeploy", { providers: providers.map((provider) => provider.tag) });
            renderProviderOptions(providers, previous);
            return;
          } catch (_retryError) {
            // Not serving yet; try again.
          }
        }
      }
      setProviderPlaceholder("No providers", `Could not load providers from ${getOpenApiSpecUrl()}.`, true);
    }
  }

  // A gateway that is down answers with an error body, not an OpenAPI document.
  function isServedOpenApiSpec(spec: unknown): boolean {
    return !!spec && typeof spec === "object" && typeof (spec as { openapi?: unknown }).openapi === "string";
  }

  // One provider per distinct route objectName (the tag a route is created
  // with), read from the API Service component.
  async function collectProvidersFromApiRoutes(): Promise<Provider[]> {
    try {
      const gateway = await findApiGateway("providers.routes", "");
      const webserviceXml: unknown = await executeBoomiRequest(buildComponentGetRequest(gateway.componentId), "");
      if (typeof webserviceXml !== "string") {
        return [];
      }
      const seen = new Set<string>();
      const providers: Provider[] = [];
      collectApiRoutes(webserviceXml).forEach((route) => {
        const tag = route.objectName.trim();
        if (tag && !seen.has(tag.toLowerCase())) {
          seen.add(tag.toLowerCase());
          providers.push({ tag, label: toProviderLabel(tag) });
        }
      });
      return providers;
    } catch (error: unknown) {
      logError("providers.routes_failed", { message: describeBoomiError(error) });
      return [];
    }
  }

  // The API Service is deployed to an environment when a route is added to it;
  // an environment created later has no deployment. Returns true only when it
  // was missing and has just been deployed. Tried once per page load.
  let apiServiceRedeployTried = false;

  async function deployApiServiceIfMissing(): Promise<boolean> {
    if (apiServiceRedeployTried || !currentEnvironment) {
      return false;
    }
    apiServiceRedeployTried = true;

    try {
      // No deployment-record check: Boomi's deployment query can keep listing
      // an API Service that was undeployed, while its gateway already answers
      // 401. The gateway failing to list providers is the real signal.
      currentApiGateway = null;
      const gateway = await findApiGateway("api-service.find", "");
      const { deployResult } = await packageAndDeployComponent(
        "api-service.redeploy",
        gateway.componentId,
        currentEnvironment.id,
        "Deployed again: the environment had no API Service",
        ""
      );
      const outcome = describeDeployOutcome(deployResult);
      logInfo("api-service.redeployed", { componentId: gateway.componentId, ...outcome });
      return outcome.deployed;
    } catch (error: unknown) {
      logError("api-service.redeploy_failed", { message: describeBoomiError(error) });
      return false;
    }
  }

  function buildEnvironmentQueryRequest(): BoomiSendRequest {
    return {
      url: getBoomiEnvironmentQueryUrl(),
      method: "POST",
      contentType: "application/json",
      headers: getBoomiDefaultHeaders("application/json"),
      body: JSON.stringify({
        QueryFilter: {
          expression: {
            argument: [currentEnvironmentClassification],
            operator: "EQUALS",
            property: "classification"
          }
        }
      }),
      skipHttpError: true,
      outputBody: true
    };
  }

  function collectEnvironments(source: unknown): BoomiEnvironment[] {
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

  // Resolves the account's environment for the configured classification.
  async function loadEnvironment(): Promise<void> {
    if (!client) {
      return;
    }

    const environmentRequest = buildEnvironmentQueryRequest();
    try {
      const queryResult: unknown = await executeBoomiRequest(environmentRequest, "");
      const environments = collectEnvironments(deepParse(queryResult));
      currentEnvironment = environments[0] || null;

      logInfo("environment.loaded", {
        accountId: getBoomiAccountId(),
        classification: currentEnvironmentClassification,
        matched: environments.length,
        environment: currentEnvironment
      });
    } catch (error: unknown) {
      currentEnvironment = null;
      logError("environment.load_failed", {
        classification: currentEnvironmentClassification,
        message: error instanceof Error ? error.message : String(error)
      });
    }
  }

  // ---- Account setup (environment + cloud runtime on first login) ----

  interface MasterAccountRecord {
    folderId: string;
    apiToken: string;
    adminEmail: string;
  }

  interface AccountSetupStatus {
    environment: BoomiEnvironment | null;
    hasRuntime: boolean;
  }

  const ENVIRONMENT_TYPES: Array<{ classification: string; label: string }> = [
    { classification: "TEST", label: "Test" },
    { classification: "PROD", label: "Production" }
  ];

  // Platform API token usernames are "BOOMI_TOKEN.<email>"; accept the email
  // with or without that prefix.
  function buildAccountAuthHeader(adminEmail: string, apiToken: string): string {
    const email = adminEmail.replace(/^BOOMI_TOKEN\./, "");
    return `Basic ${btoa(`BOOMI_TOKEN.${email}:${apiToken}`)}`;
  }

  // Record folders are named "<classification>-<accountId>-<apiToken>", e.g.
  // "TEST-acme-ABC123-<token>", so each environment keeps its own token.
  // Without a classification this is the legacy "<accountId>-" prefix that
  // records saved before the environment was added still carry.
  function getMasterFolderPrefix(classification?: string, accountId: string = getBoomiAccountId()): string {
    return classification ? `${classification}-${accountId}-` : `${accountId}-`;
  }

  function buildMasterFolderRequest(path: "query" | "create", body: unknown): BoomiSendRequest {
    return {
      url: `${BOOMI_LIVE_API_ROOT}/${BOOMI_MASTER_ACCOUNT_ID}/Folder${path === "query" ? "/query" : ""}`,
      method: "POST",
      contentType: "application/json",
      headers: { Authorization: BOOMI_MASTER_LIVE_AUTH_HEADER, Accept: "application/json" },
      body: JSON.stringify(body),
      skipHttpError: true,
      outputBody: true
    };
  }

  // Folder update (POST Folder/<id>, the same form as the other updates here)
  // renames in place: the record keeps its id and its admin email folder.
  function buildMasterFolderUpdateRequest(folderId: string, body: Record<string, unknown>): BoomiSendRequest {
    return {
      url: `${BOOMI_LIVE_API_ROOT}/${BOOMI_MASTER_ACCOUNT_ID}/Folder/${encodeURIComponent(folderId)}`,
      method: "POST",
      contentType: "application/json",
      headers: { Authorization: BOOMI_MASTER_LIVE_AUTH_HEADER, Accept: "application/json" },
      body: JSON.stringify({ id: folderId, ...body }),
      skipHttpError: true,
      outputBody: true
    };
  }

  async function renameMasterFolder(folderId: string, name: string, parentId: string, stepLabel: string): Promise<void> {
    const result: unknown = await executeBoomiRequestLogged(
      `account-setup.${stepLabel}-rename`,
      buildMasterFolderUpdateRequest(folderId, { name, parentId }),
      ""
    );
    const parsed = deepParse(result) as Record<string, unknown> | null;
    if (!parsed || typeof parsed !== "object" || parsed.name !== name) {
      const text = typeof result === "string" ? result : JSON.stringify(result);
      throw new Error(`Boomi did not rename the master account folder: ${String(text).slice(0, 200)}`);
    }
  }

  function collectLiveFolders(source: unknown): Array<{ id: string; name: string }> {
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

  // Master account records live under "Customer Accounts/<accountId>/": the
  // folder "<classification>-<accountId>-<apiToken>" there holds the admin
  // email folder.
  const MASTER_CUSTOMER_ACCOUNTS_FOLDER = "Customer Accounts";

  async function queryMasterFolders(stepLabel: string, expression: unknown): Promise<Array<{ id: string; name: string }>> {
    const queryResult = await executeBoomiRequestLogged(
      `account-setup.${stepLabel}-query`,
      buildMasterFolderRequest("query", { QueryFilter: { expression } }),
      ""
    );
    return collectLiveFolders(requireQueryResult(queryResult, "the setup records in the master account"));
  }

  async function queryMasterChildFolder(name: string, parentId: string, stepLabel: string): Promise<string | null> {
    const folders = await queryMasterFolders(stepLabel, {
      operator: "and",
      nestedExpression: [
        { operator: "EQUALS", property: "name", argument: [name] },
        { operator: "EQUALS", property: "parentId", argument: [parentId] }
      ]
    });
    return folders[0] ? folders[0].id : null;
  }

  // For the Manage Accounts view: the account folders under "Customer
  // Accounts", and the environments saved in one of them. Only the
  // environment type (the folder-name prefix) and the admin email folder are
  // read; the API token in the folder name is never parsed or shown.
  async function listMasterAccounts(): Promise<Array<{ id: string; name: string }>> {
    const roots = await queryMasterFolders("master-root", {
      operator: "EQUALS",
      property: "name",
      argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER]
    });
    if (!roots[0]) {
      return [];
    }
    const accounts = await queryMasterFolders("master-accounts", {
      operator: "EQUALS",
      property: "parentId",
      argument: [roots[0].id]
    });
    return accounts.sort((a, b) => a.name.localeCompare(b.name));
  }

  async function listMasterAccountEnvironments(account: {
    id: string;
    name: string;
  }): Promise<Array<{ label: string; adminEmail: string }>> {
    const children = await queryMasterFolders("master-folder", {
      operator: "EQUALS",
      property: "parentId",
      argument: [account.id]
    });
    const environments: Array<{ label: string; adminEmail: string }> = [];
    for (const child of children) {
      const type = ENVIRONMENT_TYPES.find((entry) => child.name.startsWith(`${entry.classification}-${account.name}-`));
      if (!type && !child.name.startsWith(`${account.name}-`)) {
        continue;
      }
      const emailFolders = await queryMasterFolders("master-email", {
        operator: "EQUALS",
        property: "parentId",
        argument: [child.id]
      });
      environments.push({ label: type ? type.label : "Environment", adminEmail: emailFolders[0]?.name || "" });
    }
    return environments;
  }

  // The token is everything after the "<classification>-<accountId>-" prefix,
  // encrypted ("enc.…") for records saved with a key; older records hold it in
  // the clear. Both the account id and the token contain dashes, so the name is
  // never split on "-".
  //
  // With a classification, only that environment's record matches. Without
  // one (login, before any environment is known) the first record found is
  // used — Test, then Production, then a legacy "<accountId>-<apiToken>" one.
  // accountId: another account than the current one, for the setup user's
  // form to look a typed Account Id up before it is searched.
  async function findMasterAccountRecord(
    classification?: string,
    accountId: string = getBoomiAccountId()
  ): Promise<MasterAccountRecord | null> {
    const prefixes = classification
      ? [getMasterFolderPrefix(classification, accountId)]
      : [
          ...ENVIRONMENT_TYPES.map((type) => getMasterFolderPrefix(type.classification, accountId)),
          getMasterFolderPrefix(undefined, accountId)
        ];
    const roots = await queryMasterFolders("master-root", {
      operator: "EQUALS",
      property: "name",
      argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER]
    });
    const accountFolderId = roots[0] ? await queryMasterChildFolder(accountId, roots[0].id, "master-account") : null;
    if (!accountFolderId) {
      return null;
    }
    const children = await queryMasterFolders("master-folder", {
      operator: "EQUALS",
      property: "parentId",
      argument: [accountFolderId]
    });
    let prefix = "";
    let folder: { id: string; name: string } | undefined;
    for (const candidate of prefixes) {
      folder = children.find((entry) => entry.name.startsWith(candidate) && entry.name.length > candidate.length);
      if (folder) {
        prefix = candidate;
        break;
      }
    }
    if (!folder) {
      return null;
    }
    const emailFolders = await queryMasterFolders("master-email", {
      operator: "EQUALS",
      property: "parentId",
      argument: [folder.id]
    });
    const emailFolder = emailFolders[0];
    if (!emailFolder) {
      logError("account-setup.master_record_incomplete", { folderId: folder.id, reason: "no admin email folder" });
      return null;
    }
    const storedToken = folder.name.slice(prefix.length);
    let apiToken = storedToken;
    if (isEncryptedToken(storedToken)) {
      try {
        apiToken = await decryptToken(storedToken, RECORD_ENCRYPTION_KEY);
      } catch (_error) {
        // Saved with a different key: treat it as no record, so the setup form
        // asks for the token again instead of authenticating with ciphertext.
        logError("account-setup.master_record_undecryptable", { folderId: folder.id });
        return null;
      }
    }
    return {
      folderId: folder.id,
      apiToken,
      adminEmail: emailFolder.name
    };
  }

  async function ensureMasterFolder(name: string, parentId: string, stepLabel: string): Promise<string> {
    const nameFilter = { operator: "EQUALS", property: "name", argument: [name] };
    const filter = parentId
      ? {
          operator: "and",
          nestedExpression: [nameFilter, { operator: "EQUALS", property: "parentId", argument: [parentId] }]
        }
      : nameFilter;

    const queryResult: unknown = await executeBoomiRequestLogged(
      `account-setup.${stepLabel}-query`,
      buildMasterFolderRequest("query", { QueryFilter: { expression: filter } }),
      ""
    );
    const existing = collectLiveFolders(queryResult)[0];
    if (existing) {
      return existing.id;
    }
    const created: unknown = await executeBoomiRequestLogged(
      `account-setup.${stepLabel}-create`,
      buildMasterFolderRequest("create", { name, parentId }),
      ""
    );
    const folderId = extractFolderId(created);
    if (!folderId) {
      throw new Error(`Master account folder "${name}" was created but returned no id.`);
    }
    return folderId;
  }

  async function saveMasterAccountRecord(apiToken: string, adminEmail: string, classification: string): Promise<void> {
    const rootId = await ensureMasterFolder(MASTER_CUSTOMER_ACCOUNTS_FOLDER, "", "master-root");
    const accountFolderId = await ensureMasterFolder(getBoomiAccountId(), rootId, "master-account");
    const storedToken = await encryptToken(apiToken, RECORD_ENCRYPTION_KEY);
    const folderId = await ensureMasterFolder(`${getMasterFolderPrefix(classification)}${storedToken}`, accountFolderId, "master-folder");
    await ensureMasterFolder(adminEmail.replace(/^BOOMI_TOKEN\./, ""), folderId, "master-email-folder");
    logInfo("account-setup.master_record_saved", { masterAccountId: BOOMI_MASTER_ACCOUNT_ID, folderId });
  }

  // A new API token for an account whose old one was revoked: every saved
  // record of the account (Test, Production, legacy) is renamed to the new
  // token, and its admin email folder to the given email, so the login, a
  // reload and Switch user all use it. An environment in classifications
  // with no record yet gets one. Returns how many records were written.
  async function updateMasterAccountToken(apiToken: string, adminEmail: string, classifications: string[]): Promise<number> {
    const accountId = getBoomiAccountId();
    const email = adminEmail.replace(/^BOOMI_TOKEN\./, "").trim();
    const storedToken = await encryptToken(apiToken, RECORD_ENCRYPTION_KEY);
    const rootId = await ensureMasterFolder(MASTER_CUSTOMER_ACCOUNTS_FOLDER, "", "master-root");
    const accountFolderId = await ensureMasterFolder(accountId, rootId, "master-account");
    const children = await queryMasterFolders("master-folder", {
      operator: "EQUALS",
      property: "parentId",
      argument: [accountFolderId]
    });
    const recordTypes: Array<{ classification?: string; prefix: string }> = [
      ...ENVIRONMENT_TYPES.map((type) => ({ classification: type.classification, prefix: getMasterFolderPrefix(type.classification, accountId) })),
      { prefix: getMasterFolderPrefix(undefined, accountId) }
    ];
    // Longest prefix first: the legacy "<accountId>-" also starts the others.
    const sortedTypes = recordTypes.slice().sort((a, b) => b.prefix.length - a.prefix.length);
    const covered = new Set<string>();
    let written = 0;
    for (const folder of children) {
      const type = sortedTypes.find((entry) => folder.name.startsWith(entry.prefix) && folder.name.length > entry.prefix.length);
      if (!type) {
        continue; // the Users folder, or another account's
      }
      if (type.classification) {
        covered.add(type.classification);
      }
      const newName = `${type.prefix}${storedToken}`;
      if (folder.name !== newName) {
        await renameMasterFolder(folder.id, newName, accountFolderId, "master-folder");
      }
      const emailFolders = await queryMasterFolders("master-email", { operator: "EQUALS", property: "parentId", argument: [folder.id] });
      if (!emailFolders[0]) {
        await ensureMasterFolder(email, folder.id, "master-email-folder");
      } else if (emailFolders[0].name.toLowerCase() !== email.toLowerCase()) {
        await renameMasterFolder(emailFolders[0].id, email, folder.id, "master-email-folder");
      }
      written += 1;
    }
    for (const classification of classifications) {
      if (!covered.has(classification)) {
        await saveMasterAccountRecord(apiToken, email, classification);
        written += 1;
      }
    }
    logInfo("account-setup.master_token_updated", { accountId, adminEmail: email, records: written });
    return written;
  }

  // The Shared Web Server users of an account's runtimes, kept beside its
  // environment records so the setup users can list and switch to them from
  // the master account alone, without querying each customer account:
  //   Customer Accounts/<accountId>/Users/<user id>
  // Only user ids, never tokens. Existing folders are reused.
  const MASTER_USERS_FOLDER = "Users";

  async function saveMasterAccountUsers(users: string[]): Promise<void> {
    const ids = users.map((user) => user.trim()).filter((user, index, all) => !!user && all.indexOf(user) === index);
    if (!ids.length) {
      return;
    }
    try {
      const rootId = await ensureMasterFolder(MASTER_CUSTOMER_ACCOUNTS_FOLDER, "", "master-root");
      const accountFolderId = await ensureMasterFolder(getBoomiAccountId(), rootId, "master-account");
      const usersFolderId = await ensureMasterFolder(MASTER_USERS_FOLDER, accountFolderId, "master-users");
      for (const id of ids) {
        await ensureMasterFolder(id, usersFolderId, "master-user");
      }
      logInfo("account-setup.master_users_saved", { accountId: getBoomiAccountId(), users: ids });
    } catch (error: unknown) {
      // The account itself is set up; only the user list for Switch user is
      // missing, and the runtime's own users are still offered there.
      logError("account-setup.master_users_failed", { message: describeBoomiError(error) });
    }
  }

  // accountFolderId: the account's folder under "Customer Accounts", when the
  // caller has it already (Manage Accounts lists them).
  async function listMasterAccountUsers(accountId: string, accountFolderId?: string): Promise<string[]> {
    let folderId = accountFolderId || null;
    if (!folderId) {
      const roots = await queryMasterFolders("master-root", {
        operator: "EQUALS",
        property: "name",
        argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER]
      });
      folderId = roots[0] ? await queryMasterChildFolder(accountId, roots[0].id, "master-account") : null;
    }
    const usersFolderId = folderId ? await queryMasterChildFolder(MASTER_USERS_FOLDER, folderId, "master-users") : null;
    if (!usersFolderId) {
      return [];
    }
    const users = await queryMasterFolders("master-user", { operator: "EQUALS", property: "parentId", argument: [usersFolderId] });
    return users.map((user) => user.name).sort((a, b) => a.localeCompare(b));
  }

  function buildBoomiJsonRequest(path: string, body: unknown): BoomiSendRequest {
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

  // The lookups below send with skipHttpError, so a refused or failed request
  // (wrong token, no permission, Boomi down) comes back as an error body. Read
  // as a list, that is empty, and the account would wrongly look like it has
  // no environment. Only a real QueryResult counts as an answer.
  function requireQueryResult(source: unknown, what: string): unknown {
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

  async function queryEnvironments(classifications: string[]): Promise<BoomiEnvironment[]> {
    const expressions = classifications.map((classification) => ({
      operator: "EQUALS",
      property: "classification",
      argument: [classification]
    }));
    const expression = expressions.length === 1 ? expressions[0] : { operator: "or", nestedExpression: expressions };

    const queryResult: unknown = await executeBoomiRequestLogged(
      "account-setup.environment-query",
      buildBoomiJsonRequest("Environment/query", { QueryFilter: { expression } }),
      ""
    );
    return collectEnvironments(requireQueryResult(queryResult, "the account's environments"));
  }

  async function queryAttachedAtomIds(environmentId: string): Promise<string[]> {
    const queryResult: unknown = await executeBoomiRequestLogged(
      "account-setup.attachment-query",
      buildBoomiJsonRequest("EnvironmentAtomAttachment/query", {
        QueryFilter: { expression: { operator: "EQUALS", property: "environmentId", argument: [environmentId] } }
      }),
      ""
    );
    return collectQueryResultValues(requireQueryResult(queryResult, "the environment's runtimes"), "atomId");
  }

  // Ready means some TEST or PROD environment already has a runtime attached.
  async function checkAccountSetup(): Promise<AccountSetupStatus> {
    const found = await queryEnvironments(ENVIRONMENT_TYPES.map((type) => type.classification));
    // Test before Production: the Test environment's runtime is the default
    // home of the Shared Web Server users are validated against.
    const environments = found
      .slice()
      .sort((a, b) => Number(b.classification === "TEST") - Number(a.classification === "TEST"));
    if (!environments.length) {
      return { environment: null, hasRuntime: false };
    }

    for (let index = 0; index < environments.length; index += 1) {
      const atomIds = await queryAttachedAtomIds(environments[index].id);
      if (atomIds.length) {
        return { environment: environments[index], hasRuntime: true };
      }
    }

    return { environment: environments[0], hasRuntime: false };
  }

  function pickCloudId(source: unknown, classification: string): string {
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

  async function createCloudRuntime(classification: string, label: string): Promise<string> {
    const cloudResult: unknown = await executeBoomiRequestLogged(
      "account-setup.cloud-query",
      buildBoomiJsonRequest("Cloud/query", {
        QueryFilter: { expression: { operator: "LIKE", property: "name", argument: ["%"] } }
      }),
      "Finding a runtime cloud..."
    );
    const created: unknown = await executeBoomiRequestLogged(
      "account-setup.atom-create",
      buildBoomiJsonRequest("Atom", {
        name: `${getBoomiAccountId()} Cloud ${label}`,
        cloudId: pickCloudId(cloudResult, classification)
      }),
      "Creating cloud runtime..."
    );
    const parsed = deepParse(created);
    const atomId = parsed && typeof parsed === "object" ? (parsed as { id?: unknown }).id : null;
    if (typeof atomId !== "string" || !atomId) {
      throw new Error("Cloud runtime was created but returned no id.");
    }
    return atomId;
  }

  // Reuses an existing environment of the chosen classification and its
  // runtime when present, so pressing Continue again after a partial failure
  // does not create duplicates.
  interface ProvisionedAccount {
    environment: BoomiEnvironment;
    runtime: { id: string; name: string; status: string; type: string };
    sharedWebServer: SharedWebServerInfo;
  }

  async function getAtomInfo(atomId: string): Promise<ProvisionedAccount["runtime"]> {
    const result: unknown = await executeBoomiRequestLogged(
      "account-setup.atom-get",
      {
        url: `${getBoomiBaseUrl()}/Atom/${atomId}`,
        method: "GET",
        headers: getBoomiDefaultHeaders("application/json"),
        skipHttpError: true,
        outputBody: true
      },
      ""
    );
    const atom = deepParse(result) as Record<string, unknown> | null;
    const text = (key: string) => (atom && typeof atom[key] === "string" ? (atom[key] as string) : "");
    return { id: atomId, name: text("name"), status: text("status"), type: text("type") };
  }

  async function provisionAccount(classification: string): Promise<ProvisionedAccount> {
    const label = ENVIRONMENT_TYPES.find((type) => type.classification === classification)?.label || classification;

    const existingEnvironments = await queryEnvironments([classification]);
    let environment: BoomiEnvironment;
    if (existingEnvironments[0]) {
      environment = existingEnvironments[0];
    } else {
      const created: unknown = await executeBoomiRequestLogged(
        "account-setup.environment-create",
        buildBoomiJsonRequest("Environment", { name: `${getBoomiAccountId()} ${label}`, classification }),
        "Creating environment..."
      );
      const createdEnvironment = collectEnvironments({ result: [deepParse(created)] })[0];
      if (!createdEnvironment) {
        throw new Error("Environment was created but returned no id.");
      }
      environment = createdEnvironment;
    }

    const atomIds = await queryAttachedAtomIds(environment.id);
    let atomId: string;
    if (atomIds.length) {
      atomId = atomIds[0];
    } else {
      atomId = await createCloudRuntime(classification, label);
      await executeBoomiRequestLogged(
        "account-setup.attachment-create",
        buildBoomiJsonRequest("EnvironmentAtomAttachment", { atomId, environmentId: environment.id }),
        "Attaching runtime to environment..."
      );
    }
    const sharedWebServer = await ensureSharedWebServerApiType(atomId);
    const runtime = await getAtomInfo(atomId);
    return { environment, runtime, sharedWebServer };
  }

  // Boomi gives a new runtime's Shared Web Server API Type "Intermediate";
  // the gateway needs "Advanced".
  const SHARED_WEB_SERVER_API_TYPE = "ADVANCED";

  // A freshly attached cloud runtime's Shared Web Server can take a moment to
  // become readable, so the GET is retried a few times before giving up.
  async function getSharedWebServerXmlWithRetry(atomId: string, attemptsLeft: number): Promise<string> {
    const getRequest = buildSharedWebServerGetRequest(atomId);
    try {
      const response: unknown = await executeBoomiRequestLogged(
        "account-setup.shared-web-server-get",
        getRequest,
        "Reading Shared Web Server settings..."
      );
      if (typeof response !== "string" || !response.includes("SharedWebServer")) {
        throw new Error("Unexpected Shared Web Server response.");
      }
      return response;
    } catch (error: unknown) {
      if (attemptsLeft <= 1) {
        throw error;
      }
      await wait(3000);
      return getSharedWebServerXmlWithRetry(atomId, attemptsLeft - 1);
    }
  }

  interface SharedWebServerInfo {
    apiType: string;
    // Shared Web Server user ids (the "username" attribute), as read during
    // setup — usually none yet on a brand-new runtime.
    users: string[];
  }

  async function ensureSharedWebServerApiType(atomId: string): Promise<SharedWebServerInfo> {
    const xmlText = await getSharedWebServerXmlWithRetry(atomId, 5);
    const doc = parseXmlDocument(xmlText);
    const users = getSharedWebServerUserElements(doc).map((el) => el.getAttribute("username") || "");
    const apiTypeEls = collectElementsByLocalName(doc, "apiType");
    if (!apiTypeEls.length) {
      throw new Error("Shared Web Server settings have no API Type to set.");
    }

    const current = apiTypeEls.map((el) => (el.textContent || "").trim());
    if (current.every((value) => value === SHARED_WEB_SERVER_API_TYPE)) {
      logInfo("account-setup.shared-web-server-api-type", { atomId, apiType: SHARED_WEB_SERVER_API_TYPE, changed: false });
      return { apiType: SHARED_WEB_SERVER_API_TYPE, users };
    }

    apiTypeEls.forEach((el) => {
      el.textContent = SHARED_WEB_SERVER_API_TYPE;
    });

    await executeBoomiRequestLogged(
      "account-setup.shared-web-server-post",
      buildSharedWebServerPostRequest(atomId, serializeXmlNode(doc)),
      "Setting Shared Web Server API Type to Advanced..."
    );
    logInfo("account-setup.shared-web-server-api-type", {
      atomId,
      from: current,
      apiType: SHARED_WEB_SERVER_API_TYPE,
      changed: true
    });
    return { apiType: SHARED_WEB_SERVER_API_TYPE, users };
  }

  function removeAccountSetupForm(): void {
    const formEl = document.getElementById("account-setup");
    if (formEl) {
      formEl.remove();
    }
  }

  // Hides the settings UI and asks for the account's API token, admin email
  // and environment type. onReady runs once the account has been provisioned.
  function showAccountSetupForm(onReady: () => void): void {
    setBoomiUserUiVisibility(false, "");
    const noticeEl = document.getElementById("boomi-user-notice");
    if (noticeEl) {
      noticeEl.remove();
    }
    removeAccountSetupForm();

    const formEl = document.createElement("div");
    formEl.id = "account-setup";
    formEl.className = "account-setup";
    // A setup user types the Account Id and searches it;
    // the environment type and Create button only appear once the search finds
    // no environment. Everyone else gets their own account id, filled in and
    // locked, and goes straight to creating.
    const askAccountId = needsAccountIdInput();
    const accountIdFieldHtml = `      <div class="form-row">
        <label for="account-setup-account-id">Account Id</label>
        <input type="text" id="account-setup-account-id" class="js-account-id-input" autocomplete="off"${askAccountId ? "" : " readonly"} />
        <p class="account-setup__help">${
          askAccountId ? "The Boomi account to search, and to create the environment and runtime in." : "Taken from your email address."
        }</p>
      </div>
`;
    formEl.innerHTML = `
      <p class="account-setup__intro">
        ${
          askAccountId
            ? "Enter the Account Id, admin email and API token of the Boomi account, then search for its environment. Leaving the Account Id fills in its saved admin email; leave the API token empty to use the saved one."
            : 'No Test or Production environment was found for your Boomi account <strong class="js-account-id"></strong>. Enter an API token from <strong>this account</strong> to create them.'
        }
      </p>
${accountIdFieldHtml}${buildAccountCredentialFieldsHtml("      ")}
      <div id="account-setup-create"${askAccountId ? ' style="display:none"' : ""}>
        <div class="form-row">
          <label for="account-setup-type">Environment type</label>
          <select id="account-setup-type"></select>
        </div>
        <div class="form-actions">
          <a href="#" class="action-btn action-btn--primary" id="account-setup-continue">Create</a>
        </div>
      </div>
${
  askAccountId
    ? `      <div id="account-setup-manage" style="display:none">
        <div class="form-row">
          <label for="account-setup-env">Environment</label>
          <select id="account-setup-env"></select>
        </div>
        <div class="form-actions">
          <a href="#" class="action-btn action-btn--primary" id="account-setup-manage-btn">Manage Account</a>
        </div>
      </div>
      <div class="form-actions">
        <a href="#" class="action-btn action-btn--primary" id="account-setup-search">Search</a>
      </div>
`
    : ""
}      <p class="account-setup__message" id="account-setup-message"></p>`;

    // The labels name the account: the derived one, or whatever is typed.
    const showAccountId = (value: string) => {
      formEl.querySelectorAll(".js-account-id").forEach((el) => {
        el.textContent = value;
      });
    };
    const accountIdInput = formEl.querySelector<HTMLInputElement>(".js-account-id-input");
    if (accountIdInput && askAccountId) {
      showAccountId("entered above");
      accountIdInput.addEventListener("input", () => showAccountId(accountIdInput.value.trim() || "entered above"));
      accountIdInput.addEventListener("change", () => fillSavedSetup(formEl, accountIdInput.value.trim()));
      attachAccountPicker(formEl, accountIdInput);
    } else {
      if (accountIdInput) {
        accountIdInput.value = getBoomiAccountId();
      }
      showAccountId(getBoomiAccountId());
    }

    const typeSelect = formEl.querySelector<HTMLSelectElement>("#account-setup-type");
    getAllowedEnvironmentTypes().forEach((type) => {
      const option = document.createElement("option");
      option.value = type.classification;
      option.textContent = type.label;
      typeSelect?.appendChild(option);
    });

    const rootEl = document.querySelector<HTMLElement>(".r-view") || document.body;
    rootEl.appendChild(formEl);

    const continueBtn = formEl.querySelector<HTMLElement>("#account-setup-continue");
    continueBtn?.addEventListener("click", (event) => {
      event.preventDefault();
      handleAccountSetupContinue(formEl, onReady);
    });
    formEl.querySelector<HTMLElement>("#account-setup-search")?.addEventListener("click", (event) => {
      event.preventDefault();
      handleAccountSetupSearch(formEl, onReady);
    });
  }

  // The setup user's Account Id box also lists the accounts already set up
  // from this master account (its "Customer Accounts" folders), filtered as
  // they type: pick one, or keep typing a new Account Id. Choosing commits the
  // value like leaving the field does (change), so the saved setup is filled in.
  function attachAccountPicker(formEl: HTMLElement, input: HTMLInputElement): void {
    const helpEl = input.parentElement?.querySelector<HTMLElement>(".account-setup__help") || null;
    const defaultHelp = helpEl ? helpEl.textContent || "" : "";
    const listEl = document.createElement("ul");
    listEl.className = "account-picker__list";
    listEl.id = "account-picker-list";
    listEl.setAttribute("role", "listbox");
    listEl.hidden = true;
    input.insertAdjacentElement("afterend", listEl);
    input.setAttribute("role", "combobox");
    input.setAttribute("aria-autocomplete", "list");
    input.setAttribute("aria-controls", listEl.id);
    input.setAttribute("aria-expanded", "false");
    input.placeholder = "Loading saved accounts...";

    let accounts: string[] = [];
    let shown: string[] = [];
    let active = -1;

    const setHelp = (text: string) => {
      if (helpEl) {
        helpEl.textContent = text;
      }
    };
    const close = () => {
      listEl.hidden = true;
      input.setAttribute("aria-expanded", "false");
      input.removeAttribute("aria-activedescendant");
      active = -1;
    };
    // The input event (labels) would reopen the list, so close after it.
    const choose = (value: string) => {
      input.value = value;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
      close();
    };
    const highlight = (name: string, query: string): Node[] => {
      const at = query ? name.toLowerCase().indexOf(query.toLowerCase()) : -1;
      if (at < 0) {
        return [document.createTextNode(name)];
      }
      const mark = document.createElement("mark");
      mark.textContent = name.slice(at, at + query.length);
      return [document.createTextNode(name.slice(0, at)), mark, document.createTextNode(name.slice(at + query.length))];
    };
    const render = () => {
      const query = input.value.trim();
      const lower = query.toLowerCase();
      shown = accounts.filter((name) => name.toLowerCase().includes(lower));
      const exact = accounts.some((name) => name.toLowerCase() === lower);
      listEl.innerHTML = "";
      shown.forEach((name, index) => {
        const item = document.createElement("li");
        item.className = "account-picker__option";
        item.id = `account-picker-option-${index}`;
        item.setAttribute("role", "option");
        item.setAttribute("aria-selected", String(index === active));
        item.append(...highlight(name, query));
        // mousedown, not click: the input keeps focus, so blur does not close
        // the list before the choice lands.
        item.addEventListener("mousedown", (event) => {
          event.preventDefault();
          choose(name);
        });
        listEl.appendChild(item);
      });
      if (query && !exact && ACCOUNT_ID_PATTERN.test(query)) {
        const item = document.createElement("li");
        item.className = "account-picker__option account-picker__option--new";
        item.id = `account-picker-option-${shown.length}`;
        item.setAttribute("role", "option");
        item.setAttribute("aria-selected", String(active === shown.length));
        item.textContent = `New account: ${query}`;
        item.addEventListener("mousedown", (event) => {
          event.preventDefault();
          choose(query);
        });
        listEl.appendChild(item);
      } else if (!shown.length) {
        const empty = document.createElement("li");
        empty.className = "account-picker__empty";
        empty.textContent = accounts.length ? "No saved account matches." : "No accounts set up yet: type the Account Id.";
        listEl.appendChild(empty);
      }
      const activeEl = active >= 0 ? listEl.querySelector<HTMLElement>(`#account-picker-option-${active}`) : null;
      if (activeEl) {
        input.setAttribute("aria-activedescendant", activeEl.id);
        activeEl.scrollIntoView({ block: "nearest" });
      } else {
        input.removeAttribute("aria-activedescendant");
      }
    };
    const open = () => {
      if (!accounts.length && !input.value.trim()) {
        return;
      }
      listEl.hidden = false;
      input.setAttribute("aria-expanded", "true");
      render();
    };
    const optionCount = () => listEl.querySelectorAll(".account-picker__option").length;

    input.addEventListener("focus", open);
    input.addEventListener("click", open);
    input.addEventListener("input", () => {
      active = -1;
      open();
    });
    input.addEventListener("blur", close);
    input.addEventListener("keydown", (event) => {
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        if (listEl.hidden) {
          open();
        }
        const count = optionCount();
        if (count) {
          active = event.key === "ArrowDown" ? (active + 1) % count : (active - 1 + count) % count;
          render();
        }
      } else if (event.key === "Enter" && !listEl.hidden && active >= 0) {
        event.preventDefault();
        choose(active < shown.length ? shown[active] : input.value.trim());
      } else if (event.key === "Escape" && !listEl.hidden) {
        event.preventDefault();
        close();
      }
    });

    void (async () => {
      try {
        accounts = (await listMasterAccounts()).map((account) => account.name);
        input.placeholder = accounts.length ? "Pick a saved account or type a new Account Id" : "Type the Account Id";
        setHelp(
          accounts.length
            ? `${accounts.length} account${accounts.length === 1 ? "" : "s"} set up from this master account: pick one, or type a new Account Id.`
            : defaultHelp
        );
        if (document.activeElement === input) {
          open();
        }
      } catch (error: unknown) {
        logError("account-setup.account_list_failed", { message: describeBoomiError(error) });
        input.placeholder = "Type the Account Id";
        setHelp(`Could not list the saved accounts (${describeBoomiError(error)}); type the Account Id.`);
      }
    })();
  }

  // A message still in progress ends in "..." (e.g. "Looking for the saved
  // setup of X..."): it gets a green spinner in front (.is-busy), so it reads
  // as work under way rather than a result.
  function isBusyMessage(text: string): boolean {
    return /(\.\.\.|…)$/.test(text.trim());
  }

  // Text set later without paintMessage (el.textContent = result) must not
  // leave the spinner running: watch busy elements and drop it once their
  // text no longer ends in "...".
  let busyObserver: MutationObserver | null = null;
  function watchBusyMessages(): void {
    if (busyObserver || typeof MutationObserver === "undefined" || !document.body) {
      return;
    }
    busyObserver = new MutationObserver((records) => {
      for (const record of records) {
        const node = record.target;
        const el = node.nodeType === Node.ELEMENT_NODE ? (node as HTMLElement) : node.parentElement;
        if (el && el.classList.contains("is-busy") && !isBusyMessage(el.textContent || "")) {
          el.classList.remove("is-busy");
        }
      }
    });
    busyObserver.observe(document.body, { childList: true, characterData: true, subtree: true });
  }

  // color "" leaves the element's own colour alone (errors still turn red).
  function paintMessage(el: HTMLElement, text: string, isError?: boolean, color = "#2c3e50"): void {
    el.textContent = text;
    if (isError) {
      el.style.color = "#c0392b";
    } else if (color) {
      el.style.color = color;
    }
    const busy = !isError && isBusyMessage(text);
    if (busy) {
      watchBusyMessages();
    }
    el.classList.toggle("is-busy", busy);
  }

  // "abcd••••••wxyz": enough to recognise a token, not enough to use it.
  function maskSecret(secret: string): string {
    const visible = secret.length >= 12 ? 4 : secret.length >= 6 ? 2 : 0;
    return visible ? `${secret.slice(0, visible)}••••••${secret.slice(-visible)}` : "••••••";
  }

  // When the setup user leaves the Account Id field, the account's saved
  // setup (master account record) fills in the admin email and shows the
  // token masked, so re-creating a customer's environment or runtime needs
  // no hunting for them: Search with the token left empty uses the saved one,
  // and typing a token and email uses those instead.
  let savedSetupLookup = 0;
  function fillSavedSetup(formEl: HTMLElement, accountId: string): void {
    const tokenInput = formEl.querySelector<HTMLInputElement>(".js-token-input");
    const emailInput = formEl.querySelector<HTMLInputElement>(".js-email-input");
    const messageEl = formEl.querySelector<HTMLElement>("#account-setup-message");
    if (!tokenInput || !emailInput) {
      return;
    }
    const lookup = (savedSetupLookup += 1);
    const showMessage = (message: string, isError?: boolean) => {
      if (messageEl) {
        paintMessage(messageEl, message, isError);
      }
    };
    // An email this lookup filled for a previous Account Id is not the user's.
    if (emailInput.dataset.savedFill && emailInput.value === emailInput.dataset.savedFill) {
      emailInput.value = "";
    }
    delete emailInput.dataset.savedFill;
    tokenInput.placeholder = "";
    if (!ACCOUNT_ID_PATTERN.test(accountId)) {
      showMessage("");
      return;
    }

    showMessage(`Looking for the saved setup of ${accountId}...`);
    void (async () => {
      try {
        const record = await findMasterAccountRecord(undefined, accountId);
        if (lookup !== savedSetupLookup) {
          return;
        }
        if (!record) {
          showMessage(`No saved setup for ${accountId}. Enter the admin email and API token.`);
          return;
        }
        const email = record.adminEmail.replace(/^BOOMI_TOKEN\./, "");
        if (!emailInput.value.trim()) {
          emailInput.value = email;
          emailInput.dataset.savedFill = email;
        }
        tokenInput.placeholder = `Saved: ${maskSecret(record.apiToken)} (leave empty to use it)`;
        logInfo("account-setup.saved_setup_found", { accountId, adminEmail: email });
        showMessage(`Saved setup found for ${accountId} (admin ${email}). Press Search to use it, or enter another admin email and API token.`);
      } catch (error: unknown) {
        if (lookup !== savedSetupLookup) {
          return;
        }
        logError("account-setup.saved_setup_lookup_failed", { accountId, message: describeBoomiError(error) });
        showMessage(`Could not read the saved setup of ${accountId}: ${describeBoomiError(error)}`, true);
      }
    })();
  }

  // Environment, runtime and Shared Web Server details — shown after account
  // setup and when an environment is loaded on the Environments tab.
  // ---- User management (the runtime's Shared Web Server users) ----
  //
  // The XML edits are in shared-web-server-users.ts; these read the settings
  // fresh and write them back whole, so an older copy never undoes a change.
  async function readSharedWebServerDoc(atomId: string, stepPrefix: string): Promise<Document> {
    const xmlText: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.shared-web-server-get`,
      buildSharedWebServerGetRequest(atomId),
      ""
    );
    if (typeof xmlText !== "string") {
      throw new Error("Unexpected Shared Web Server response format.");
    }
    return parseXmlDocument(xmlText);
  }

  // Adds the user with no token yet (Generate token makes one). Returns all
  // user names after the change.
  async function addSharedWebServerUser(atomId: string, username: string): Promise<string[]> {
    const doc = await readSharedWebServerDoc(atomId, "user-management.create");
    addSharedWebServerUserToDoc(doc, username);
    await executeBoomiRequestLogged(
      "user-management.create.shared-web-server-post",
      buildSharedWebServerPostRequest(atomId, serializeXmlNode(doc)),
      // The box shows its own progress; the page status line is never
      // cleared after this call, so it would keep the text on screen.
      ""
    );
    logInfo("user-management.user_created", { atomId, username });
    return listSharedWebServerUsers(doc);
  }

  // replace: false refuses a user who already has a token, so a caller
  // using it is never cut off without asking. Returns the new token.
  async function generateSharedWebServerUserToken(
    atomId: string,
    username: string,
    replace: boolean
  ): Promise<{ token: string } | { hasToken: true }> {
    const doc = await readSharedWebServerDoc(atomId, "user-management.token");
    if (!replace && sharedWebServerUserHasToken(doc, username)) {
      return { hasToken: true };
    }
    const token = generateUuid();
    setSharedWebServerUserToken(doc, username, token);
    await executeBoomiRequestLogged(
      "user-management.token.shared-web-server-post",
      buildSharedWebServerPostRequest(atomId, serializeXmlNode(doc)),
      // The box shows its own progress; the page status line is never
      // cleared after this call, so it would keep the text on screen.
      ""
    );
    logInfo("user-management.token_generated", { atomId, username, replaced: replace });
    // The signed-in user's own token: keep the gateway auth and the User
    // Password tab in step, and load the providers it was missing.
    if (currentBoomiUsername && currentBoomiUsername.toLowerCase() === username.toLowerCase()) {
      currentBoomiToken = token;
      if (userTokenDisplayEl) {
        userTokenDisplayEl.textContent = token;
      }
      if (!openApiSpec) {
        loadProviders();
      }
    }
    return { token };
  }

  // The account admin: a setup user, or the admin email saved with the
  // account's setup when it is the logged-in user's own.
  const savedAdminChecks = new Map<string, boolean>();
  async function canManageSharedWebServerUsers(): Promise<boolean> {
    if (needsAccountIdInput()) {
      return true;
    }
    const key = `${getBoomiAccountId()}|${getLoggedInMail()}`;
    const known = savedAdminChecks.get(key);
    if (known !== undefined) {
      return known;
    }
    try {
      const record = await findMasterAccountRecord();
      const allowed = !!record && record.adminEmail.replace(/^BOOMI_TOKEN\./, "").trim().toLowerCase() === getLoggedInMail();
      savedAdminChecks.set(key, allowed);
      return allowed;
    } catch (error: unknown) {
      logError("user-management.admin_check_failed", { message: describeBoomiError(error) });
      return false;
    }
  }

  function buildUserManagementEl(atomId: string, initialUsers: string[]): HTMLElement {
    let users = initialUsers.slice();
    const boxEl = document.createElement("div");
    boxEl.className = "user-management";

    const headingEl = document.createElement("p");
    headingEl.className = "account-setup__heading";
    headingEl.textContent = "User management";
    boxEl.appendChild(headingEl);

    const rowEl = document.createElement("div");
    rowEl.className = "form-row";
    const labelEl = document.createElement("label");
    labelEl.textContent = "New user name";
    const lineEl = document.createElement("div");
    lineEl.style.cssText = "display: flex; align-items: center; gap: 6px; flex-wrap: wrap;";
    const nameInput = document.createElement("input");
    nameInput.type = "text";
    nameInput.className = "js-new-user-name";
    nameInput.placeholder = "user1";
    nameInput.autocomplete = "off";
    nameInput.style.maxWidth = "220px";
    const suffixEl = document.createElement("span");
    suffixEl.style.cssText = "font-family: ui-monospace, Menlo, Consolas, monospace; color: #4a5b6b;";
    const createBtn = document.createElement("a");
    createBtn.href = "#";
    createBtn.className = "action-btn action-btn--primary";
    createBtn.textContent = "Create";
    lineEl.append(nameInput, suffixEl, createBtn);
    const previewEl = document.createElement("p");
    previewEl.className = "account-setup__help";
    rowEl.append(labelEl, lineEl, previewEl);
    boxEl.appendChild(rowEl);

    const messageEl = document.createElement("p");
    messageEl.className = "account-setup__message";
    boxEl.appendChild(messageEl);
    const showMessage = (text: string, isError?: boolean) => {
      paintMessage(messageEl, text, isError);
    };

    const listEl = document.createElement("div");
    boxEl.appendChild(listEl);

    const suffix = () => sharedWebServerUserSuffix(users);
    const fullName = () => sharedWebServerUserName(nameInput.value.trim(), users);
    const showPreview = () => {
      suffixEl.textContent = suffix() ? `@${suffix()}` : "";
      const name = nameInput.value.trim();
      previewEl.textContent = !suffix()
        ? "This runtime has no user to take the suffix from; the name is used as typed."
        : name
          ? `Creates "${fullName()}".`
          : `New users end with "@${suffix()}", like the devices of this account.`;
    };
    nameInput.addEventListener("input", showPreview);

    let busy = false;
    const renderUsers = () => {
      listEl.innerHTML = "";
      if (!users.length) {
        listEl.textContent = "No users yet.";
        return;
      }
      const tableEl = document.createElement("dl");
      tableEl.className = "account-setup__fields";
      users.forEach((user) => {
        const dt = document.createElement("dt");
        dt.textContent = user;
        dt.style.cssText = "font-family: ui-monospace, Menlo, Consolas, monospace;";
        const dd = document.createElement("dd");
        const tokenBtn = document.createElement("a");
        tokenBtn.href = "#";
        tokenBtn.className = "action-btn";
        tokenBtn.textContent = "Generate token";
        // Under the buttons, in the normal font; only a token itself is code.
        const tokenEl = document.createElement("div");
        tokenEl.style.cssText = "margin-top: 6px; font-size: 13px; color: #4a5b6b; word-break: break-all;";
        let confirmReplace = false;
        tokenBtn.addEventListener("click", (event) => {
          event.preventDefault();
          if (busy) {
            return;
          }
          busy = true;
          tokenEl.textContent = confirmReplace ? "Replacing the token..." : "Generating a token...";
          void (async () => {
            try {
              const outcome = await generateSharedWebServerUserToken(atomId, user, confirmReplace);
              if ("hasToken" in outcome) {
                confirmReplace = true;
                tokenBtn.textContent = "Replace token";
                tokenEl.textContent = "This user already has a token; anything using it stops working. Click Replace token to make a new one.";
                return;
              }
              confirmReplace = false;
              tokenBtn.textContent = "Generate token";
              tokenEl.textContent = "";
              const codeEl = document.createElement("code");
              codeEl.textContent = outcome.token;
              codeEl.style.cssText = "font-family: ui-monospace, Menlo, Consolas, monospace; color: #2c3e50;";
              tokenEl.appendChild(codeEl);
              const copyBtn = document.createElement("a");
              copyBtn.href = "#";
              copyBtn.textContent = "Copy";
              copyBtn.style.marginLeft = "8px";
              copyBtn.addEventListener("click", (copyEvent) => {
                copyEvent.preventDefault();
                void copyText(outcome.token).then((copied) => {
                  copyBtn.textContent = copied ? "Copied" : "Copy failed";
                });
              });
              tokenEl.appendChild(copyBtn);
              showMessage(`Token generated for "${user}". It is the user's API password for the gateway.`);
            } catch (error: unknown) {
              tokenEl.textContent = "";
              showMessage(`Could not generate a token for "${user}": ${describeBoomiError(error)}`, true);
            } finally {
              busy = false;
            }
          })();
        });
        dd.appendChild(tokenBtn);
        // Same as the header's Switch user: work as this user (its token and
        // connections) in the account being managed. Only a setup user
        // managing a chosen account can switch.
        if (needsAccountIdInput() && readManagedAccountId()) {
          const isActing = readActingUser().toLowerCase() === user.toLowerCase();
          const switchEl = document.createElement("a");
          switchEl.href = "#";
          switchEl.style.marginLeft = "12px";
          switchEl.textContent = isActing ? "Current user" : "Switch to this user";
          if (isActing) {
            switchEl.removeAttribute("href");
            switchEl.style.color = "#6b7885";
          } else {
            switchEl.addEventListener("click", (event) => {
              event.preventDefault();
              if (busy) {
                return;
              }
              writeActingUser(user);
              window.location.reload();
            });
          }
          dd.appendChild(switchEl);
        }
        dd.appendChild(tokenEl);
        tableEl.append(dt, dd);
      });
      listEl.appendChild(tableEl);
    };

    createBtn.addEventListener("click", (event) => {
      event.preventDefault();
      if (busy) {
        return;
      }
      const name = nameInput.value.trim();
      if (!SHARED_WEB_SERVER_USER_NAME.test(name)) {
        showMessage("Enter a user name: letters, digits, '.', '-' and '_' only (the suffix is added for you).", true);
        return;
      }
      const username = fullName();
      if (users.some((user) => user.toLowerCase() === username.toLowerCase())) {
        showMessage(`User "${username}" already exists on this runtime.`, true);
        return;
      }
      busy = true;
      createBtn.style.pointerEvents = "none";
      createBtn.style.opacity = "0.6";
      showMessage(`Creating user "${username}"...`);
      void (async () => {
        try {
          users = await addSharedWebServerUser(atomId, username);
          await saveMasterAccountUsers([username]);
          nameInput.value = "";
          showPreview();
          renderUsers();
          showMessage(`Created "${username}". Generate a token for it to call the API gateway.`);
        } catch (error: unknown) {
          logError("user-management.create_failed", { atomId, username, message: describeBoomiError(error) });
          showMessage(`Could not create "${username}": ${describeBoomiError(error)}`, true);
        } finally {
          busy = false;
          createBtn.style.pointerEvents = "auto";
          createBtn.style.opacity = "1";
        }
      })();
    });
    nameInput.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        createBtn.click();
      }
    });

    showPreview();
    renderUsers();
    return boxEl;
  }

  // The Environments tab shows the box only to the account admin.
  function appendUserManagementIfAdmin(detailsEl: HTMLElement, result: ProvisionedAccount): void {
    void canManageSharedWebServerUsers().then((allowed) => {
      if (allowed && detailsEl.isConnected) {
        detailsEl.appendChild(buildUserManagementEl(result.runtime.id, result.sharedWebServer.users));
      }
    });
  }

  function buildEnvironmentDetailsEl(result: ProvisionedAccount, title: string): HTMLElement {
    const environmentLabel =
      ENVIRONMENT_TYPES.find((type) => type.classification === result.environment.classification)?.label ||
      result.environment.classification;

    const rows: Array<[string, Array<[string, string]>]> = [
      [
        "Environment",
        [
          ["Name", result.environment.name],
          ["Type", environmentLabel],
          ["ID", result.environment.id]
        ]
      ],
      [
        "Runtime",
        [
          ["Name", result.runtime.name],
          ["Type", result.runtime.type],
          ["Status", result.runtime.status],
          ["ID", result.runtime.id]
        ]
      ],
      [
        "Shared Web Server",
        [
          ["API Type", result.sharedWebServer.apiType],
          [
            "User IDs",
            result.sharedWebServer.users.length ? result.sharedWebServer.users.join(", ") : "No users yet"
          ]
        ]
      ]
    ];

    const summaryEl = document.createElement("div");
    summaryEl.className = "account-setup";

    const titleEl = document.createElement("p");
    titleEl.className = "account-setup__intro";
    titleEl.textContent = title;
    summaryEl.appendChild(titleEl);

    rows.forEach(([heading, fields]) => {
      const headingEl = document.createElement("p");
      headingEl.className = "account-setup__heading";
      headingEl.textContent = heading;
      summaryEl.appendChild(headingEl);

      const listEl = document.createElement("dl");
      listEl.className = "account-setup__fields";
      fields.forEach(([label, value]) => {
        const dt = document.createElement("dt");
        dt.textContent = label;
        const dd = document.createElement("dd");
        dd.textContent = value || "—";
        listEl.appendChild(dt);
        listEl.appendChild(dd);
      });
      summaryEl.appendChild(listEl);
    });

    return summaryEl;
  }

  // What follows a successful setup. The new runtime has no users yet, so the
  // account's own users must log in to manage connections — a hint, not the
  // "not registered" notice. The setup users also get Manage Accounts: the
  // saved accounts, and the environments recorded for the one picked.
  function appendAccountSetupNextSteps(summaryEl: HTMLElement): void {
    const hintEl = document.createElement("p");
    hintEl.className = "account-setup__help";
    hintEl.textContent = `Hint: log out and log in as a user of account ${getBoomiAccountId()} to manage its connections.`;
    summaryEl.appendChild(hintEl);

    if (!needsAccountIdInput()) {
      return;
    }

    const manageBtn = document.createElement("a");
    manageBtn.href = "#";
    manageBtn.className = "action-btn action-btn--primary";
    manageBtn.textContent = "Manage Accounts";
    const actionsEl = document.createElement("div");
    actionsEl.className = "form-actions";
    actionsEl.appendChild(manageBtn);
    summaryEl.appendChild(actionsEl);

    const resultsEl = document.createElement("div");
    resultsEl.className = "account-setup__message";
    summaryEl.appendChild(resultsEl);

    const showText = (text: string, isError?: boolean) => {
      resultsEl.innerHTML = "";
      resultsEl.textContent = text;
      resultsEl.style.color = isError ? "#c0392b" : "#2c3e50";
    };

    const showEnvironments = async (account: { id: string; name: string }) => {
      showText(`Loading environments of ${account.name}...`);
      try {
        const environments = await listMasterAccountEnvironments(account);
        resultsEl.innerHTML = "";
        const titleEl = document.createElement("p");
        titleEl.className = "account-setup__heading";
        titleEl.textContent = `Environments of ${account.name}`;
        resultsEl.appendChild(titleEl);
        if (!environments.length) {
          resultsEl.appendChild(document.createTextNode("No environments recorded for this account."));
          return;
        }
        const listEl = document.createElement("dl");
        listEl.className = "account-setup__fields";
        environments.forEach((environment) => {
          const dt = document.createElement("dt");
          dt.textContent = environment.label;
          const dd = document.createElement("dd");
          dd.textContent = environment.adminEmail ? `Admin: ${environment.adminEmail}` : "—";
          listEl.appendChild(dt);
          listEl.appendChild(dd);
        });
        const users = await listMasterAccountUsers(account.name, account.id);
        const usersDt = document.createElement("dt");
        usersDt.textContent = "Users";
        const usersDd = document.createElement("dd");
        usersDd.textContent = users.length ? users.join(", ") : "None saved yet";
        listEl.appendChild(usersDt);
        listEl.appendChild(usersDd);
        resultsEl.appendChild(listEl);

        const asSelect = buildActingUserSelect(users, "");
        const asRow = document.createElement("div");
        asRow.className = "form-row";
        const asLabel = document.createElement("label");
        asLabel.textContent = "Manage as";
        asRow.appendChild(asLabel);
        asRow.appendChild(asSelect);
        resultsEl.appendChild(asRow);

        const manageAccountBtn = document.createElement("a");
        manageAccountBtn.href = "#";
        manageAccountBtn.className = "action-btn action-btn--primary";
        manageAccountBtn.textContent = "Manage this account";
        manageAccountBtn.addEventListener("click", (event) => {
          event.preventDefault();
          writeManagedAccountId(account.name);
          writeActingUser(asSelect.value, account.name);
          window.location.reload();
        });
        resultsEl.appendChild(manageAccountBtn);
      } catch (error: unknown) {
        showText(`Failed to load environments: ${describeBoomiError(error)}`, true);
      }
    };

    manageBtn.addEventListener("click", (event) => {
      event.preventDefault();
      void (async () => {
        showText("Loading accounts...");
        try {
          const accounts = await listMasterAccounts();
          if (!accounts.length) {
            showText("No accounts have been set up yet.");
            return;
          }
          resultsEl.innerHTML = "";
          const titleEl = document.createElement("p");
          titleEl.className = "account-setup__heading";
          titleEl.textContent = "Accounts — select one to view its environments";
          resultsEl.appendChild(titleEl);
          accounts.forEach((account) => {
            const linkEl = document.createElement("a");
            linkEl.href = "#";
            linkEl.textContent = account.name;
            linkEl.style.cssText = "display:block;margin:4px 0;";
            linkEl.addEventListener("click", (linkEvent) => {
              linkEvent.preventDefault();
              void showEnvironments(account);
            });
            resultsEl.appendChild(linkEl);
          });
          // Selecting an account replaces the list; show it again on request.
        } catch (error: unknown) {
          showText(`Failed to load accounts: ${describeBoomiError(error)}`, true);
        }
      })();
    });
  }

  function renderAccountSetupSummary(result: ProvisionedAccount): void {
    const existing = document.getElementById("account-setup-summary");
    if (existing) {
      existing.remove();
    }

    const summaryEl = buildEnvironmentDetailsEl(result, `Account ${getBoomiAccountId()} is set up.`);
    summaryEl.id = "account-setup-summary";
    summaryEl.appendChild(buildUserManagementEl(result.runtime.id, result.sharedWebServer.users));
    appendAccountSetupNextSteps(summaryEl);
    const rootEl = document.querySelector<HTMLElement>(".r-view") || document.body;
    rootEl.appendChild(summaryEl);
  }

  // The account setup form and the Environments tab both ask for an admin
  // email + API token and use them as the platform API auth — one helper so
  // the two never drift. `for` ids are only unique within a form id prefix.
  function buildAccountCredentialFieldsHtml(indent: string): string {
    return `${indent}<div class="form-row">
${indent}  <label class="js-token-label">API token for account <strong class="js-account-id"></strong></label>
${indent}  <input type="password" class="js-token-input" autocomplete="off" />
${indent}  <p class="account-setup__help">
${indent}    A platform API token created in account <strong class="js-account-id"></strong>
${indent}    (Settings → Account Information and Setup → API Tokens).
${indent}    Leave it empty to use the token saved when the account was first set up.
${indent}  </p>
${indent}</div>
${indent}<div class="form-row">
${indent}  <label class="js-email-label">Admin email</label>
${indent}  <input type="text" class="js-email-input" autocomplete="off" />
${indent}  <p class="account-setup__help">
${indent}    The email of the Boomi user who owns the API token above.
${indent}  </p>
${indent}</div>`;
  }

  // ---- Environments tab ----

  // Read-only counterpart of ensureSharedWebServerApiType: loading an
  // environment must never change its Shared Web Server.
  async function readSharedWebServerInfo(atomId: string): Promise<SharedWebServerInfo> {
    const response: unknown = await executeBoomiRequestLogged(
      "environments.shared-web-server-get",
      buildSharedWebServerGetRequest(atomId),
      "Reading Shared Web Server settings..."
    );
    if (typeof response !== "string" || !response.includes("SharedWebServer")) {
      throw new Error("Unexpected Shared Web Server response.");
    }
    const doc = parseXmlDocument(response);
    const apiTypeEl = collectElementsByLocalName(doc, "apiType")[0];
    return {
      apiType: apiTypeEl ? (apiTypeEl.textContent || "").trim() : "",
      users: getSharedWebServerUserElements(doc).map((el) => el.getAttribute("username") || "")
    };
  }

  let environmentsTabList: BoomiEnvironment[] = [];
  let environmentsTabBusy = false;

  function getEnvironmentLabel(classification: string): string {
    return ENVIRONMENT_TYPES.find((type) => type.classification === classification)?.label || classification;
  }

  function setEnvironmentsStatus(message: string, isError?: boolean): void {
    const statusEl = document.getElementById("environments-status");
    if (statusEl) {
      paintMessage(statusEl, message, isError);
    }
  }

  function setEnvironmentsTabBusy(busy: boolean): void {
    environmentsTabBusy = busy;
    document
      .querySelectorAll<HTMLButtonElement>("#environment-actions button")
      .forEach((button) => (button.disabled = busy));
  }

  function setEnvironmentDetails(contentEl: HTMLElement | null): void {
    const detailsEl = document.getElementById("environment-details");
    if (!detailsEl) {
      return;
    }
    detailsEl.innerHTML = "";
    if (contentEl) {
      detailsEl.appendChild(contentEl);
    }
  }

  // Lists the account's Test / Production environments and offers a
  // "Create <type>" button for each classification the account lacks.
  async function refreshEnvironmentsTab(selectId?: string): Promise<void> {
    const selectEl = document.getElementById("environment-select") as HTMLSelectElement | null;
    const actionsEl = document.getElementById("environment-actions");
    if (!selectEl || !actionsEl) {
      return;
    }

    setEnvironmentsStatus("Loading environments...");
    try {
      const environments = await queryEnvironments(ENVIRONMENT_TYPES.map((type) => type.classification));
      // Test first, then Production — the same order as ENVIRONMENT_TYPES.
      const order = ENVIRONMENT_TYPES.map((type) => type.classification);
      environmentsTabList = environments
        .slice()
        .sort((a, b) => order.indexOf(a.classification) - order.indexOf(b.classification));

      selectEl.innerHTML = "";
      environmentsTabList.forEach((environment) => {
        const option = document.createElement("option");
        option.value = environment.id;
        option.textContent = `${getEnvironmentLabel(environment.classification)} — ${environment.name}`;
        selectEl.appendChild(option);
      });
      const preferredId = selectId || (currentEnvironment ? currentEnvironment.id : "");
      if (preferredId && environmentsTabList.some((environment) => environment.id === preferredId)) {
        selectEl.value = preferredId;
      }
      selectEl.disabled = !environmentsTabList.length;

      actionsEl.querySelectorAll(".js-create-environment").forEach((el) => el.remove());
      ENVIRONMENT_TYPES.filter(
        (type) => !environmentsTabList.some((environment) => environment.classification === type.classification)
      ).forEach((type) => {
        const button = document.createElement("button");
        button.type = "button";
        button.className = "action-btn action-btn--primary js-create-environment";
        button.textContent = `Create ${type.label}`;
        button.addEventListener("click", (event) => {
          event.preventDefault();
          createEnvironmentFromTab(type.classification);
        });
        actionsEl.appendChild(button);
      });

      const loadBtn = document.getElementById("load-environment-btn") as HTMLButtonElement | null;
      if (loadBtn) {
        loadBtn.disabled = !environmentsTabList.length;
      }
      setEnvironmentsStatus(environmentsTabList.length ? "" : "This account has no Test or Production environment.");
    } catch (error: unknown) {
      logError("environments.list_failed", { message: describeBoomiError(error) });
      setEnvironmentsStatus(`Failed to load environments: ${describeBoomiError(error)}`, true);
    }
  }

  function loadSelectedEnvironment(): void {
    const selectEl = document.getElementById("environment-select") as HTMLSelectElement | null;
    const environment = environmentsTabList.find((entry) => selectEl && entry.id === selectEl.value);
    if (!environment || environmentsTabBusy) {
      return;
    }

    setEnvironmentsTabBusy(true);
    setEnvironmentDetails(null);
    setEnvironmentsStatus(`Loading ${environment.name}...`);
    void (async () => {
      try {
        const atomIds = await queryAttachedAtomIds(environment.id);
        if (!atomIds.length) {
          setEnvironmentsStatus(
            `No runtime is attached to ${environment.name}. Create ${getEnvironmentLabel(environment.classification)} attaches a new cloud runtime.`,
            true
          );
          renderAttachRuntimeButton(environment.classification);
        } else {
          const [runtime, sharedWebServer] = await Promise.all([
            getAtomInfo(atomIds[0]),
            readSharedWebServerInfo(atomIds[0])
          ]);
          logInfo("environments.loaded", { environment, runtime });
          setEnvironmentsStatus("");
          const loaded = { environment, runtime, sharedWebServer };
          const detailsEl = buildEnvironmentDetailsEl(loaded, environment.name);
          setEnvironmentDetails(detailsEl);
          appendUserManagementIfAdmin(detailsEl, loaded);
        }
      } catch (error: unknown) {
        logError("environments.load_failed", { environment, message: describeBoomiError(error) });
        setEnvironmentsStatus(`Failed to load ${environment.name}: ${describeBoomiError(error)}`, true);
      }
      setEnvironmentsTabBusy(false);
    })();
  }

  // An environment without a runtime gets the same Create button: provisioning
  // reuses the existing environment and only creates and attaches a runtime.
  function renderAttachRuntimeButton(classification: string): void {
    const actionsEl = document.getElementById("environment-actions");
    if (!actionsEl || actionsEl.querySelector(`[data-classification="${classification}"]`)) {
      return;
    }
    const button = document.createElement("button");
    button.type = "button";
    button.className = "action-btn action-btn--primary js-create-environment";
    button.dataset.classification = classification;
    button.textContent = `Create ${getEnvironmentLabel(classification)}`;
    button.addEventListener("click", (event) => {
      event.preventDefault();
      createEnvironmentFromTab(classification);
    });
    actionsEl.appendChild(button);
  }

  // Same provisioning as the first-login setup form (environment + cloud
  // runtime + attachment + Shared Web Server API Type), using the account
  // credentials already loaded from the master account record.
  function createEnvironmentFromTab(classification: string): void {
    if (environmentsTabBusy) {
      return;
    }
    setEnvironmentDetails(null);
    showEnvironmentCredentialPrompt(classification);
  }

  // Inline form that collects the admin email + API token for this account,
  // then runs the same provisioning the account-setup form runs.
  function showEnvironmentCredentialPrompt(classification: string): void {
    const actionsEl = document.getElementById("environment-actions");
    if (!actionsEl) {
      return;
    }
    const label = getEnvironmentLabel(classification);

    const formEl = document.createElement("div");
    formEl.className = "account-setup environment-credentials";
    formEl.innerHTML = `
      <p class="account-setup__intro">
        Enter an admin email and API token for account <strong class="js-account-id"></strong>
        to create the ${label} environment and runtime, or leave the API token
        empty to use the one saved when the account was set up.
      </p>
${buildAccountCredentialFieldsHtml("      ")}
      <div class="form-actions">
        <a href="#" class="action-btn action-btn--primary js-confirm-create">Create ${label}</a>
        <a href="#" class="action-btn js-cancel-create">Cancel</a>
      </div>
      <p class="account-setup__message js-create-message"></p>`;

    formEl.querySelectorAll(".js-account-id").forEach((el) => {
      el.textContent = getBoomiAccountId();
    });

    actionsEl.appendChild(formEl);
    formEl.querySelector<HTMLInputElement>(".js-email-input")?.focus();

    const messageEl = formEl.querySelector<HTMLElement>(".js-create-message");
    const confirmBtn = formEl.querySelector<HTMLElement>(".js-confirm-create");
    const cancelBtn = formEl.querySelector<HTMLElement>(".js-cancel-create");

    const showMessage = (message: string, isError?: boolean) => {
      if (messageEl) {
        paintMessage(messageEl, message, isError);
      }
    };

    cancelBtn?.addEventListener("click", (event) => {
      event.preventDefault();
      formEl.remove();
      refreshEnvironmentsTab();
    });

    confirmBtn?.addEventListener("click", (event) => {
      event.preventDefault();
      if (environmentsTabBusy) {
        return;
      }
      const typedToken = formEl.querySelector<HTMLInputElement>(".js-token-input")?.value.trim() || "";
      const typedEmail = formEl.querySelector<HTMLInputElement>(".js-email-input")?.value.trim() || "";

      setEnvironmentsTabBusy(true);
      confirmBtn.style.pointerEvents = "none";
      confirmBtn.style.opacity = "0.6";
      cancelBtn?.setAttribute("style", "pointer-events:none;opacity:0.6");
      const enableButtons = () => {
        confirmBtn.style.pointerEvents = "auto";
        confirmBtn.style.opacity = "1";
        cancelBtn?.removeAttribute("style");
      };

      const previousAuthHeader = currentBoomiAuthHeader;

      void (async () => {
        try {
          if (!typedToken && !typedEmail) {
            showMessage("Reading the saved setup...");
          }
          const credentials = await resolveSetupCredentials(typedToken, typedEmail);
          if (typeof credentials === "string") {
            showMessage(credentials, true);
            enableButtons();
            setEnvironmentsTabBusy(false);
            return;
          }
          const { apiToken, adminEmail } = credentials;
          const denial = getAccountSetupDenial(classification, adminEmail);
          if (denial) {
            logError("environments.create_not_permitted", { accountId: getBoomiAccountId(), classification });
            showMessage(denial, true);
            enableButtons();
            setEnvironmentsTabBusy(false);
            return;
          }

          showMessage(`Creating ${label} environment and runtime...`);
          currentBoomiAuthHeader = buildAccountAuthHeader(adminEmail, apiToken);
          const result = await provisionAccount(classification);
          await saveMasterAccountUsers(result.sharedWebServer.users);
          await saveMasterAccountRecordIfMissing(apiToken, adminEmail, result.environment.classification || classification);
          logInfo("environments.created", { classification, environment: result.environment, runtime: result.runtime });
          formEl.remove();
          await refreshEnvironmentsTab(result.environment.id);
          setEnvironmentsStatus(`${label} environment is set up.`);
          const detailsEl = buildEnvironmentDetailsEl(result, result.environment.name);
          setEnvironmentDetails(detailsEl);
          appendUserManagementIfAdmin(detailsEl, result);
        } catch (error: unknown) {
          currentBoomiAuthHeader = previousAuthHeader;
          logError("environments.create_failed", { classification, message: describeBoomiError(error) });
          showMessage(`Failed to create ${label}: ${describeBoomiError(error)}`, true);
          enableButtons();
        }
        setEnvironmentsTabBusy(false);
      })();
    });
  }

  // An empty API token means "use the saved setup": the token and admin email
  // kept in the master account record since this account was first set up, so
  // re-creating a deleted runtime or adding Production needs no typing. The
  // admin email may be empty or the saved one (the Account Id lookup fills it).
  // Only a brand-new account has to be given a token (Boomi has no API that
  // makes one). Returns the credentials, or the message to show.
  async function resolveSetupCredentials(
    apiToken: string,
    adminEmail: string
  ): Promise<{ apiToken: string; adminEmail: string } | string> {
    if (apiToken) {
      return adminEmail.includes("@") ? { apiToken, adminEmail } : "Enter the admin email that goes with the API token.";
    }
    const record = await findMasterAccountRecord();
    if (!record) {
      return `No saved setup for account ${getBoomiAccountId()}. Enter the admin email and API token.`;
    }
    // The email the Account Id lookup filled in, or none, means the saved
    // setup; another email needs its own token.
    const bare = (mail: string) => mail.replace(/^BOOMI_TOKEN\./, "").trim().toLowerCase();
    if (adminEmail && bare(adminEmail) !== bare(record.adminEmail)) {
      return `The saved setup is for ${record.adminEmail}. Enter the API token of ${adminEmail}, or clear the admin email to use the saved one.`;
    }
    logInfo("account-setup.saved_credentials_used", { accountId: getBoomiAccountId(), adminEmail: record.adminEmail });
    return { apiToken: record.apiToken, adminEmail: record.adminEmail };
  }

  // The create-credentials form can run against an account that already has a
  // saved record for another environment (it just adds a missing one). Only
  // persist a record when this environment has none, so it is never duplicated.
  async function saveMasterAccountRecordIfMissing(apiToken: string, adminEmail: string, classification: string): Promise<void> {
    try {
      const record = await findMasterAccountRecord(classification);
      if (record) {
        return;
      }
      return await saveMasterAccountRecord(apiToken, adminEmail, classification);
    } catch (error: unknown) {
      logError("account-setup.master_record_failed", { message: describeBoomiError(error) });
    }
  }

  let accountSetupInProgress = false;

  function getLoggedInMail(): string {
    return (currentUser && currentUser.mail ? currentUser.mail : "").trim().toLowerCase();
  }

  // The two setup users name the account to set up themselves instead of it
  // being read from their mail domain.
  function needsAccountIdInput(): boolean {
    const mail = getLoggedInMail();
    return mail === PRODUCTION_SETUP_USER_EMAIL.toLowerCase() || mail === TEST_ONLY_SETUP_USER_EMAIL.toLowerCase();
  }

  // Setup is for the account admin only, so a user who is not one is told they
  // are not registered instead of being offered environment creation. The two
  // setup users (from .env): PRODUCTION_SETUP_USER_EMAIL may set up Test and
  // Production, TEST_ONLY_SETUP_USER_EMAIL only Test. Everyone else, Test: the admin
  // email entered must be the logged-in user's own, on the account's mail
  // domain (the account id is that domain); Production: only
  // PRODUCTION_SETUP_USER_EMAIL. Returns the refusal, or null.
  function getAccountSetupDenial(classification: string, adminEmail: string): string | null {
    const notRegistered = "Current user is not registered in Boomi. Please contact your administrator.";
    const mail = getLoggedInMail();
    if (!mail.includes("@")) {
      return notRegistered;
    }
    if (needsAccountIdInput()) {
      return classification === "PROD" && mail !== PRODUCTION_SETUP_USER_EMAIL.toLowerCase()
        ? "This user can only set up a Test environment."
        : null;
    }
    if (!getBoomiAccountId()) {
      return notRegistered;
    }
    if (classification === "PROD") {
      return mail === PRODUCTION_SETUP_USER_EMAIL.toLowerCase() ? null : notRegistered;
    }
    return adminEmail.trim().toLowerCase() === mail ? null : notRegistered;
  }

  const ACCOUNT_ID_PATTERN = /^[A-Za-z0-9._-]+$/;

  // Production may be set up only by PRODUCTION_SETUP_USER_EMAIL; everyone
  // else is offered Test alone.
  function getAllowedEnvironmentTypes(): typeof ENVIRONMENT_TYPES {
    return getLoggedInMail() === PRODUCTION_SETUP_USER_EMAIL.toLowerCase()
      ? ENVIRONMENT_TYPES
      : ENVIRONMENT_TYPES.filter((type) => type.classification === "TEST");
  }

  // The account's Test/Production environments that have a runtime attached,
  // Test first.
  async function findAccountEnvironments(): Promise<BoomiEnvironment[]> {
    const found = await queryEnvironments(ENVIRONMENT_TYPES.map((type) => type.classification));
    const withRuntime: BoomiEnvironment[] = [];
    for (const environment of found) {
      if ((await queryAttachedAtomIds(environment.id)).length) {
        withRuntime.push(environment);
      }
    }
    return withRuntime.sort((a, b) => Number(b.classification === "TEST") - Number(a.classification === "TEST"));
  }

  // Search button of the setup user's form: looks the typed account up with
  // the typed admin email + API token (or, with both left empty, the saved
  // "<env>-<accountId>-<token>" master record). An account that already has an
  // environment is loaded and its record saved for next time; otherwise the
  // environment type and Create button are revealed.
  function handleAccountSetupSearch(formEl: HTMLElement, onReady: () => void): void {
    if (accountSetupInProgress) {
      return;
    }

    const apiToken = formEl.querySelector<HTMLInputElement>(".js-token-input")?.value.trim() || "";
    const typedEmail = formEl.querySelector<HTMLInputElement>(".js-email-input")?.value.trim() || "";
    const enteredAccountId = formEl.querySelector<HTMLInputElement>(".js-account-id-input")?.value.trim() || "";
    const messageEl = formEl.querySelector<HTMLElement>("#account-setup-message");
    const searchBtn = formEl.querySelector<HTMLElement>("#account-setup-search");
    const createEl = formEl.querySelector<HTMLElement>("#account-setup-create");

    const showMessage = (message: string, isError?: boolean) => {
      if (messageEl) {
        paintMessage(messageEl, message, isError);
      }
    };

    if (!ACCOUNT_ID_PATTERN.test(enteredAccountId)) {
      showMessage("Enter the Account Id (letters, digits, '.', '-' and '_' only).", true);
      return;
    }
    accountSetupInProgress = true;
    if (searchBtn) {
      searchBtn.style.pointerEvents = "none";
      searchBtn.style.opacity = "0.6";
    }
    if (createEl) {
      createEl.style.display = "none";
    }
    const manageSectionEl = formEl.querySelector<HTMLElement>("#account-setup-manage");
    if (manageSectionEl) {
      manageSectionEl.style.display = "none";
    }

    const previousAccountId = accountIdOverride;
    const previousAuthHeader = currentBoomiAuthHeader;
    const restoreCredentials = () => {
      currentBoomiAuthHeader = previousAuthHeader;
      accountIdOverride = previousAccountId;
    };

    void (async () => {
      try {
        accountIdOverride = enteredAccountId;
        showMessage("Searching for the account's environment...");
        const credentials = await resolveSetupCredentials(apiToken, typedEmail);
        if (typeof credentials === "string") {
          restoreCredentials();
          showMessage(credentials, true);
          return;
        }
        const adminEmail = credentials.adminEmail;
        currentBoomiAuthHeader = buildAccountAuthHeader(adminEmail, credentials.apiToken);

        const environments = await findAccountEnvironments();
        if (environments.length) {
          // Keep the account id and credentials set: Manage Account continues
          // with them against whichever environment is chosen.
          const envSelect = formEl.querySelector<HTMLSelectElement>("#account-setup-env");
          const manageEl = formEl.querySelector<HTMLElement>("#account-setup-manage");
          const manageBtn = formEl.querySelector<HTMLElement>("#account-setup-manage-btn");
          if (envSelect) {
            envSelect.innerHTML = "";
            environments.forEach((environment) => {
              const option = document.createElement("option");
              option.value = environment.id;
              const label = ENVIRONMENT_TYPES.find((type) => type.classification === environment.classification)?.label;
              option.textContent = label ? `${label} — ${environment.name}` : environment.name;
              envSelect.appendChild(option);
            });
          }
          if (manageBtn) {
            manageBtn.onclick = (event) => {
              event.preventDefault();
              const chosen = environments.find((environment) => environment.id === envSelect?.value) || environments[0];
              void (async () => {
                if (apiToken) {
                  await saveMasterAccountRecordIfMissing(apiToken, adminEmail, chosen.classification || "TEST");
                }
                currentEnvironment = chosen;
                currentEnvironmentClassification = chosen.classification || currentEnvironmentClassification;
                currentSharedWebServerAtomId = null;
                writeManagedAccountId(enteredAccountId);
                logInfo("account-setup.existing_account_loaded", {
                  accountId: getBoomiAccountId(),
                  environment: chosen
                });
                removeAccountSetupForm();
                onReady();
              })();
            };
          }
          showMessage(`Found ${environments.length === 1 ? "an environment" : "environments"} for account ${enteredAccountId}. Choose one and manage the account.`);
          if (apiToken) {
            offerTokenSave(
              formEl,
              apiToken,
              adminEmail,
              environments.map((environment) => environment.classification || "TEST")
            );
          }
          if (manageEl) {
            manageEl.style.display = "";
            manageEl.scrollIntoView({ block: "nearest" });
          }
          return;
        }

        // Nothing there: Create asks for these credentials again and applies
        // the permission check, so none are kept from the search.
        restoreCredentials();
        showMessage(
          apiToken
            ? `No Test or Production environment was found for account ${enteredAccountId}. Choose a type and create it.`
            : `The saved setup for account ${enteredAccountId} has no environment with a runtime. Choose a type and press Create: it uses the saved setup (or the token typed above), and re-uses an environment whose runtime was deleted.`
        );
        if (createEl) {
          createEl.style.display = "";
          createEl.scrollIntoView({ block: "nearest" });
        }
      } catch (error: unknown) {
        restoreCredentials();
        logError("account-setup.search_failed", { message: describeBoomiError(error) });
        showMessage(`Search failed: ${describeBoomiError(error)}`, true);
      } finally {
        accountSetupInProgress = false;
        if (searchBtn) {
          searchBtn.style.pointerEvents = "auto";
          searchBtn.style.opacity = "1";
        }
      }
    })();
  }

  // After a search worked with a typed API token: a Save button beside the
  // token puts it in the master account, replacing the saved one (revoked
  // tokens otherwise break every reload and Switch user). Always offered;
  // the admin knows whether it is new, and saving the same one changes
  // nothing. Typing in the field again takes it away, since that token has
  // not been checked.
  function offerTokenSave(formEl: HTMLElement, apiToken: string, adminEmail: string, classifications: string[]): void {
    const tokenInput = formEl.querySelector<HTMLInputElement>(".js-token-input");
    if (!tokenInput || !tokenInput.parentElement) {
      return;
    }
    formEl.querySelector(".js-token-save")?.remove();

    const rowEl = document.createElement("div");
    rowEl.className = "js-token-save";
    rowEl.style.cssText = "display: flex; align-items: center; gap: 10px; margin-top: 6px; flex-wrap: wrap;";
    const saveBtn = document.createElement("a");
    saveBtn.href = "#";
    saveBtn.className = "action-btn action-btn--primary";
    saveBtn.textContent = "Save";
    const noteEl = document.createElement("span");
    noteEl.style.cssText = "font-size: 13px;";
    const note = (text: string, isError?: boolean) => paintMessage(noteEl, text, isError, "#4a5b6b");
    rowEl.append(saveBtn, noteEl);
    tokenInput.insertAdjacentElement("afterend", rowEl);
    note("This token works. Save it to the master account so reloads and Switch user use it.");

    tokenInput.addEventListener("input", () => rowEl.remove(), { once: true });
    let saving = false;
    saveBtn.addEventListener("click", (event) => {
      event.preventDefault();
      if (saving) {
        return;
      }
      saving = true;
      saveBtn.style.pointerEvents = "none";
      saveBtn.style.opacity = "0.6";
      note("Saving the token to the master account...");
      void (async () => {
        try {
          await updateMasterAccountToken(apiToken, adminEmail, classifications);
          saveBtn.style.display = "none";
          note(`Saved: ${maskSecret(apiToken)} is now the token of ${getBoomiAccountId()} (admin ${adminEmail.replace(/^BOOMI_TOKEN\./, "")}).`);
          paintMessage(noteEl, noteEl.textContent || "", false, "#1e7e34");
        } catch (error: unknown) {
          logError("account-setup.master_token_update_failed", { message: describeBoomiError(error) });
          note(`Could not save the token: ${describeBoomiError(error)}`, true);
          saveBtn.style.pointerEvents = "auto";
          saveBtn.style.opacity = "1";
        } finally {
          saving = false;
        }
      })();
    });
  }

  function handleAccountSetupContinue(formEl: HTMLElement, _onReady: () => void): void {
    if (accountSetupInProgress) {
      return;
    }

    const tokenInput = formEl.querySelector<HTMLInputElement>(".js-token-input");
    const emailInput = formEl.querySelector<HTMLInputElement>(".js-email-input");
    const typeSelect = formEl.querySelector<HTMLSelectElement>("#account-setup-type");
    const messageEl = formEl.querySelector<HTMLElement>("#account-setup-message");
    const continueBtn = formEl.querySelector<HTMLElement>("#account-setup-continue");

    const typedToken = tokenInput ? tokenInput.value.trim() : "";
    const typedEmail = emailInput ? emailInput.value.trim() : "";
    const classification = typeSelect ? typeSelect.value : "TEST";

    const showMessage = (message: string, isError?: boolean) => {
      if (messageEl) {
        paintMessage(messageEl, message, isError);
      }
    };

    const askAccountId = needsAccountIdInput();
    const accountIdInput = formEl.querySelector<HTMLInputElement>(".js-account-id-input");
    const enteredAccountId = accountIdInput ? accountIdInput.value.trim() : "";
    if (askAccountId && !ACCOUNT_ID_PATTERN.test(enteredAccountId)) {
      showMessage("Enter the Account Id (letters, digits, '.', '-' and '_' only).", true);
      return;
    }

    accountSetupInProgress = true;
    if (continueBtn) {
      continueBtn.style.pointerEvents = "none";
      continueBtn.style.opacity = "0.6";
    }

    const previousAccountId = accountIdOverride;
    const previousAuthHeader = currentBoomiAuthHeader;
    const restoreCredentials = () => {
      currentBoomiAuthHeader = previousAuthHeader;
      accountIdOverride = previousAccountId;
    };

    let provisioned: ProvisionedAccount | null = null;

    void (async () => {
      try {
        // Only a setup user types the account id; others keep the derived one.
        // Set first: the saved setup is looked up under this account.
        if (accountIdInput && askAccountId) {
          accountIdOverride = enteredAccountId;
        }
        const credentials = await resolveSetupCredentials(typedToken, typedEmail);
        if (typeof credentials === "string") {
          restoreCredentials();
          showMessage(credentials, true);
          return;
        }
        const { apiToken, adminEmail } = credentials;

        const denial = getAccountSetupDenial(classification, adminEmail);
        if (denial) {
          restoreCredentials();
          logError("account-setup.not_permitted", { accountId: getBoomiAccountId(), classification });
          showMessage(denial, true);
          return;
        }

        showMessage("Setting up environment and runtime...");
        currentBoomiAuthHeader = buildAccountAuthHeader(adminEmail, apiToken);
        const result = await provisionAccount(classification);
        provisioned = result;
        await saveMasterAccountUsers(result.sharedWebServer.users);
        const environment = result.environment;
        currentEnvironment = environment;
        currentEnvironmentClassification = environment.classification || classification;
        // The user check reads this runtime's Shared Web Server directly.
        currentSharedWebServerAtomId = result.runtime.id;
        showMessage("Saving account record...");
        try {
          await saveMasterAccountRecord(apiToken, adminEmail, environment.classification || classification);
        } catch (error: unknown) {
          // The account itself is set up; only the reuse-on-next-login record
          // failed, so carry on and say so.
          logError("account-setup.master_record_failed", { message: describeBoomiError(error) });
          setStatus(`Environment set up, but the master account record was not saved: ${describeBoomiError(error)}`);
        }
        logInfo("account-setup.complete", {
          accountId: getBoomiAccountId(),
          classification: currentEnvironmentClassification,
          environment: currentEnvironment
        });
        removeAccountSetupForm();
        // The app is not entered from here: the new runtime's Shared Web
        // Server has no users yet, so the registration check would only say
        // "not registered". The summary tells the user to log in as one of
        // the account's own users instead.
        if (provisioned) {
          renderAccountSetupSummary(provisioned);
        }
      } catch (error: unknown) {
        restoreCredentials();
        logError("account-setup.failed", { message: describeBoomiError(error) });
        showMessage(`Setup failed: ${describeBoomiError(error)}`, true);
      } finally {
        accountSetupInProgress = false;
        if (continueBtn) {
          continueBtn.style.pointerEvents = "auto";
          continueBtn.style.opacity = "1";
        }
      }
    })();
  }

  // Runs on login, before the Shared Web Server user check (which needs a
  // runtime). Resolves true when the account is ready; otherwise shows the
  // setup form, which calls onReady after provisioning, and resolves false.
  async function ensureAccountSetup(onReady: () => void): Promise<boolean> {
    let record: Awaited<ReturnType<typeof findMasterAccountRecord>>;
    try {
      record = await findMasterAccountRecord();
    } catch (error: unknown) {
      // Not the same as "never set up": showing the setup form here would
      // invite creating a second setup for an account that has one.
      logError("account-setup.master_lookup_failed", { message: describeBoomiError(error) });
      throw new Error(`Could not read the account's saved setup (${describeBoomiError(error)}). Nothing was changed; reload to try again.`);
    }

    // No "Customer Accounts/<accountId>/<env>-<accountId>-<apiToken>" folder in the
    // master account means the account was never set up here, and there
    // is no token to check it with — ask for one. An account that already
    // has an environment just has it reused when the form is submitted.
    if (!record) {
      logInfo("account-setup.checked", { accountId: getBoomiAccountId(), masterRecord: false });
      showAccountSetupForm(onReady);
      return false;
    }

    currentBoomiAuthHeader = buildAccountAuthHeader(record.adminEmail, record.apiToken);

    let status: AccountSetupStatus;
    try {
      status = await checkAccountSetup();
    } catch (error: unknown) {
      logError("account-setup.check_failed", { message: describeBoomiError(error) });
      throw new Error(`Could not check the account's environments (${describeBoomiError(error)}). Nothing was changed; reload to try again.`);
    }

    logInfo("account-setup.checked", {
      accountId: getBoomiAccountId(),
      masterRecord: !!record,
      environment: status.environment,
      hasRuntime: status.hasRuntime
    });

    // Any Test or Production environment means the account is set up;
    // a missing one is created from the Environments tab instead.
    if (status.environment) {
      currentEnvironment = status.environment;
      currentEnvironmentClassification = status.environment.classification || currentEnvironmentClassification;
      return true;
    }

    showAccountSetupForm(onReady);
    return false;
  }

  // The gateway's routes already name the exact processes to show, so they are
  // fetched by id. A single id still needs a grouping operator, and "and" over
  // one term is equivalent to "or".
  function buildProcessQueryByIdsRequest(processIds: string[]): BoomiSendRequest {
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

  // Reads the live components out of a Component/bulk GET response: every
  // <bns:Result> that still resolves to a non-deleted component. Metadata
  // componentIds that were deleted (or never existed) come back as failed
  // responses and are simply absent here — which is exactly what proves a
  // component is live. (Process/query can't be used for this: it filters on
  // its own record "id" only — "componentId" is rejected with 400.)
  function collectBulkComponentItems(bulkResultXml: string): XeroProcessItem[] {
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

  function buildComponentGetRequest(componentId: string): BoomiSendRequest {
    return {
      url: `${getBoomiComponentUrl()}/${encodeURIComponent(componentId)}`,
      method: "GET",
      headers: getBoomiDefaultHeaders("application/xml"),
      skipHttpError: true,
      outputBody: true
    };
  }

  function buildComponentPostRequest(componentId: string, body: string): BoomiSendRequest {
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
  function buildComponentCreateRequest(body: string): BoomiSendRequest {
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

  // Strips componentId (a create request must not carry one) and applies the
  // new name, leaving every other attribute/shape as fetched. Both the process
  // copy and the connector copy start from this.
  function prepareComponentCopyDocument(xmlText: string, newName: string): Document {
    const doc = parseXmlDocument(xmlText);
    const root = doc.documentElement;

    if (!root) {
      throw new Error("Component XML has no root element.");
    }

    root.removeAttribute("componentId");
    root.setAttribute("name", newName);

    return doc;
  }

  // Every connectorAction that pointed at the source connection is repointed
  // at the copy's own connection, so editing the copy's credentials can never
  // reach the process it was copied from.
  function buildCopyProcessXml(
    xmlText: string,
    newName: string,
    sourceConnectionId: string | null,
    newConnectionId: string | null,
    origin?: { mode: "create" | "copy"; name: string; id: string }
  ): string {
    const doc = prepareComponentCopyDocument(xmlText, newName);

    // Boomi keeps no "copied from" link, so the copy says it in its own
    // description; Load Connection reads it back (readProcessOrigin).
    if (origin && doc.documentElement) {
      const root = doc.documentElement;
      let description = Array.from(root.children).find((child) => (child.localName || "").toLowerCase() === "description");
      if (!description) {
        description = doc.createElementNS(root.namespaceURI, root.prefix ? `${root.prefix}:description` : "description");
        root.insertBefore(description, root.firstElementChild);
      }
      description.textContent = formatProcessOrigin(origin.mode, origin.name, origin.id);
    }

    if (sourceConnectionId && newConnectionId) {
      collectElementsByLocalName(doc, "connectoraction").forEach((element) => {
        if (element.getAttribute("connectionId") === sourceConnectionId) {
          element.setAttribute("connectionId", newConnectionId);
        }
      });
    }

    return serializeXmlNode(doc);
  }

  // Boomi treats a submitted accessToken/clientSecret as fresh plaintext, so
  // carrying the source's encrypted-at-rest blobs into the copy would store an
  // unusable credential. They are dropped here — along with the
  // <bns:encryptedValues> flags describing them — and typed back in by hand in
  // the copy panel's connector stage.
  function buildCopyConnectionXml(xmlText: string, newName: string): string {
    const doc = prepareComponentCopyDocument(xmlText, newName);

    collectElementsByLocalName(doc, "encryptedvalues").forEach((element) => {
      if (element.parentNode) {
        element.parentNode.removeChild(element);
      }
    });

    const credentials = findElementByLocalNames(doc, ["credentials"]);
    if (credentials) {
      ENCRYPTED_CREDENTIAL_ATTRIBUTES.forEach((attribute) => {
        credentials.removeAttribute(attribute);
      });
    }

    return serializeXmlNode(doc);
  }

  // ── Create Template: building brand-new components from scratch ──────────
  //
  // Unlike Create Connection (which copies an already-working template),
  // Create Template authors the template itself: a connector-settings
  // connection, a connector-action operation, and a process — none of which
  // exist yet for a provider that has never been set up before.

  // Every process needs a Listen shape pointing at a real "Web Services
  // Server" connector-action component — there is no account-wide shared one
  // (verified against a second, brand-new account: the id every existing
  // template on the original account points at turned out to belong to that
  // account only, not to Boomi generally — BOOMI_SHARED_WEB_SERVER_ATOM_ID
  // above has the same account-specific shape). Create Template authors a
  // fresh one per template rather than trying to discover/reuse an existing
  // one, since discovery would need a gateway route to search from, which a
  // brand-new provider/account may not have yet. The only real prerequisite
  // is that the atom's Shared Web Server is already configured — true for
  // every account with a working API gateway already.
  function buildNewWssListenOperationXml(
    name: string,
    folderId: string,
    folderName: string,
    folderFullPath: string,
    objectName: string
  ): string {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-action" subType="wss">
    <bns:description></bns:description>
    <bns:object>
        <Operation xmlns="">
            <Archiving directory="" enabled="false"/>
            <Configuration>
                <WebServicesServerListenAction inputType="singledata" mediaType="application/binary" objectName="${objectName}" operationType="GET" outputType="singledata"/>
            </Configuration>
            <Tracking>
                <TrackedFields/>
            </Tracking>
            <Caching/>
        </Operation>
    </bns:object>
</bns:Component>`;
  }

  // Template connections are created credential-less on purpose: real OAuth2
  // values are filled in per customer, later, through the same connector
  // editor Create Connection already uses (buildUpdatedConnectionXml) —
  // exactly why buildCopyConnectionXml (above) strips credentials from copies
  // too. url is left blank here for the same reason; the person authoring the
  // template fills in the provider's real endpoint by hand afterwards.
  // What every account's copy of a provider's connection shares, so the
  // template is ready to test without retyping it: the generic login host
  // endpoints and scope. The org-specific part (the connection url, client id
  // and secret) stays empty for each account to fill; the generic Salesforce
  // hosts are swapped for the org's own at run time (resolveProviderOAuthUrl).
  const NEW_CONNECTION_OAUTH2_DEFAULTS: Record<string, { authorizeUrl: string; tokenUrl: string; scope: string }> = {
    salesforce: {
      authorizeUrl: "https://login.salesforce.com/services/oauth2/authorize",
      tokenUrl: "https://login.salesforce.com/services/oauth2/token",
      scope: "api refresh_token"
    }
  };

  // Authentication is NONE on purpose: with OAUTH2 the HTTP connector hung for
  // ~2 minutes without sending the request. The OAuth2 fields below still hold
  // the credentials the Settings tab edits; the process script adds the
  // Authorization header from the X-WSS-accessToken request header instead.
  function buildNewOAuth2ConnectionXml(
    name: string,
    folderId: string,
    folderName: string,
    folderFullPath: string,
    settings: TemplateBlueprint["connection"]
  ): string {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-settings" subType="http">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <HttpSettings xmlns="" authenticationType="${BOOMI_NATIVE_OAUTH2 ? "OAUTH2" : "NONE"}" url="${escapeXmlAttr(settings.url)}">
            <AuthSettings user=""/>
            <OAuthSettings accessToken="" accessTokenURL="" authorizationURL="" consumerKey="" realm="" requestTokenURL="" signatureMethod="SHA256" suppressBlankAccessToken="false"/>
            <OAuth2Settings grantType="${escapeXmlAttr(settings.grantType)}" refreshAuthScheme="req_body_params_auth">
                <credentials accessToken="" accessTokenKey="" clientId="${escapeXmlAttr(settings.clientId)}" clientSecret=""/>
                <authorizationTokenEndpoint url="${escapeXmlAttr(settings.authorizeUrl)}">
                    <sslOptions/>
                </authorizationTokenEndpoint>
                <authorizationParameters>
                    <parameter name="" value=""/>
                </authorizationParameters>
                <accessTokenEndpoint url="${escapeXmlAttr(settings.tokenUrl)}">
                    <sslOptions/>
                </accessTokenEndpoint>
                <accessTokenParameters/>
                <scope>${escapeXmlText(settings.scope)}</scope>
            </OAuth2Settings>
            <AwsSettings>
                <credentials>
                    <accessKeyId/>
                    <awsService>s3</awsService>
                    <customService/>
                    <awsRegion>ap-northeast-1</awsRegion>
                    <customRegion/>
                </credentials>
            </AwsSettings>
            <SSLOptions clientauth="false" trustServerCert="false"/>
        </HttpSettings>
    </bns:object>
    <bns:GlobalVariableReferences/>
</bns:Component>`;
  }

  // NONE/NONE profiles because the process's own Groovy step builds the
  // multipart body itself; nothing here reshapes it. The Content-Type is fixed
  // to that body's boundary (boomiboundary123), since a variable Content-Type
  // header never took effect and the operation default (application/json) was
  // sent instead. Authorization is a variable header filled from the DDPs the
  // script sets (verified against a request catcher: it arrives as
  // "Authorization: Bearer <X-WSS-accessToken>"). The connection uses auth
  // NONE because the connector's own OAuth2 step hung for ~2 minutes and sent
  // nothing.
  function buildNewHttpOperationXml(
    name: string,
    folderId: string,
    folderName: string,
    folderFullPath: string,
    settings: TemplateBlueprint["operation"]
  ): string {
    const fixedHeaders = settings.staticHeaders
      .map(([headerName, value], index) => `<header headerName="${escapeXmlAttr(headerName)}" headerValue="${escapeXmlAttr(value)}" isVariable="false" key="${2000001 + index}"/>`)
      .join("");
    const variableHeaders = BOOMI_NATIVE_OAUTH2 ? "" : `<header headerName="Authorization" headerValue="" isVariable="true" key="1000001"/>`;
    const requestHeaders = fixedHeaders || variableHeaders ? `<requestHeaders>${variableHeaders}${fixedHeaders}</requestHeaders>` : "<requestHeaders/>";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-action" subType="http">
    <bns:description></bns:description>
    <bns:object>
        <Operation xmlns="">
            <Archiving directory="" enabled="false"/>
            <Configuration>
                <HttpSendAction dataContentType="${escapeXmlAttr(settings.dataContentType)}" followRedirects="false" methodType="POST" requestProfileType="NONE" responseProfileType="NONE" requestProfile="" responseProfile="" returnErrors="true" returnMimeResponse="false" returnResponses="true">
                    ${requestHeaders}
                    <pathElements/>
                    <responseHeaderMapping/>
                    <reflectHeaders/>
                </HttpSendAction>
            </Configuration>
            <Tracking>
                <TrackedFields/>
            </Tracking>
            <Caching/>
        </Operation>
    </bns:object>
</bns:Component>`;
  }

  // Verbatim from the Salesforce ContentVersion-upload template: builds the
  // multipart/form-data body by hand (title/filename/accountId/boundary),
  // then sets the "sf_content_type" DDP the operation's Content-Type header
  // is meant to pick up. Not templated per provider/customer — kept exactly
  // as supplied, CRLF entities included, since Boomi stores it as literal
  // script text either way.
  const SALESFORCE_TEMPLATE_UPLOAD_SCRIPT =
    "import java.nio.charset.StandardCharsets&#xD;\nimport java.io.ByteArrayOutputStream&#xD;\nimport java.io.ByteArrayInputStream&#xD;\n&#xD;\nString esc(String s) {&#xD;\n    if (s == null) return \"\"&#xD;\n    return s.replace(\"\\\\\", \"\\\\\\\\\").replace(\"\\\"\", \"\\\\\\\"\")&#xD;\n}&#xD;\n&#xD;\nbyte[] readAllBytes(InputStream input) {&#xD;\n    ByteArrayOutputStream buffer = new ByteArrayOutputStream()&#xD;\n    byte[] chunk = new byte[8192]&#xD;\n    int read&#xD;\n    while ((read = input.read(chunk)) != -1) {&#xD;\n        buffer.write(chunk, 0, read)&#xD;\n    }&#xD;\n    return buffer.toByteArray()&#xD;\n}&#xD;\n&#xD;\nString safeFileName(String rawName) {&#xD;\n    if (rawName == null || rawName.trim().isEmpty()) return \"upload.pdf\"&#xD;\n    String v = rawName.trim()&#xD;\n    v = v.replace(\"\\\\\", \"/\")&#xD;\n    if (v.contains(\"/\")) v = v.substring(v.lastIndexOf(\"/\") + 1)&#xD;\n    return v&#xD;\n}&#xD;\n&#xD;\nString titleFromFileName(String fileName) {&#xD;\n    int dot = fileName.lastIndexOf(\".\")&#xD;\n    return (dot &gt; 0) ? fileName.substring(0, dot) : fileName&#xD;\n}&#xD;\n&#xD;\nfor (int i = 0; i &lt; dataContext.getDataCount(); i++) {&#xD;\n    InputStream input = dataContext.getStream(i)&#xD;\n    Properties props = dataContext.getProperties(i)&#xD;\n&#xD;\n    String boundary  = \"boomiboundary123\"&#xD;\n    String accountId = props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-accountId\", props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-accountid\", props.getProperty(\"document.dynamic.userdefined.X-WSS-accountId\", \"\"))).trim()&#xD;\n    String crlf      = \"\\r\\n\"&#xD;\n&#xD;\n    // Read inbound header (with fallbacks)&#xD;\n    String rawHeaderFileName =&#xD;\n        props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-fileName\",&#xD;\n        props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-filename\",&#xD;\n        props.getProperty(\"document.dynamic.userdefined.X-WSS-fileName\", \"upload.pdf\")))&#xD;\n&#xD;\n    String fileName = safeFileName(rawHeaderFileName)&#xD;\n    String title    = titleFromFileName(fileName)&#xD;\n&#xD;\n    byte[] fileBytes = readAllBytes(input)&#xD;\n&#xD;\n    String entityJson =&#xD;\n        \"{\\\"Title\\\":\\\"\" + esc(title) +&#xD;\n        \"\\\",\\\"PathOnClient\\\":\\\"\" + esc(fileName) +&#xD;\n        (accountId ? \"\\\",\\\"FirstPublishLocationId\\\":\\\"\" + esc(accountId) : \"\") +&#xD;\n        \"\\\",\\\"ContentLocation\\\":\\\"S\\\"}\"&#xD;\n&#xD;\n    ByteArrayOutputStream out = new ByteArrayOutputStream()&#xD;\n    def w = { String s -&gt; out.write(s.getBytes(StandardCharsets.UTF_8)) }&#xD;\n&#xD;\n    w(\"--${boundary}${crlf}\")&#xD;\n    w(\"Content-Disposition: form-data; name=\\\"entity_content\\\"${crlf}\")&#xD;\n    w(\"Content-Type: application/json${crlf}${crlf}\")&#xD;\n    w(entityJson + crlf)&#xD;\n&#xD;\n    w(\"--${boundary}${crlf}\")&#xD;\n    w(\"Content-Disposition: form-data; name=\\\"VersionData\\\"; filename=\\\"${fileName}\\\"${crlf}\")&#xD;\n    w(\"Content-Type: application/pdf${crlf}${crlf}\")&#xD;\n    out.write(fileBytes)&#xD;\n    w(crlf)&#xD;\n&#xD;\n    w(\"--${boundary}--${crlf}\")&#xD;\n&#xD;\n    String accessToken = props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-accessToken\", props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-accesstoken\", props.getProperty(\"document.dynamic.userdefined.X-WSS-accessToken\", \"\"))).trim()&#xD;\n    String authValue = accessToken ? (\"Bearer \" + accessToken) : \"\"&#xD;\n    for (String n : [\"Authorization\", \"sf_authorization\"]) { props.setProperty(\"document.dynamic.userdefined.\" + n, authValue) }&#xD;\n    props.setProperty(\"document.dynamic.userdefined.sf_content_type\", \"multipart/form-data; boundary=${boundary}\")&#xD;\n    dataContext.storeStream(new ByteArrayInputStream(out.toByteArray()), props)&#xD;\n}";


  // ── Microsoft (Dynamics 365) templates ───────────────────────────────────
  //
  // Both use Microsoft Entra's client-credentials grant: Boomi's OAuth2
  // connector fetches and renews the token itself from the tenant's token URL,
  // so there is no sign-in or Generate step. Each connection only needs its
  // client secret typed in once (Show Connector > Update).
  //
  // Graph: the HTTP connector cannot put the file name into the URL, so the
  // script wraps the upload in a Graph JSON batch (POST /$batch), where the
  // inner PUT .../root:/<folder>/<file>:/content carries the bytes base64'd.
  // Dataverse: the file is stored as a Note (annotation) on a record.
  interface MicrosoftTemplateSettings {
    tenantId: string;
    clientId: string;
    // Dataverse only, e.g. https://<org>.crm5.dynamics.com
    orgUrl: string;
  }

  interface TemplateBlueprint {
    connection: { grantType: string; url: string; authorizeUrl: string; tokenUrl: string; scope: string; clientId: string };
    operation: { dataContentType: string; staticHeaders: Array<[string, string]> };
    // Groovy, already escaped for the process XML.
    script: string;
    // true when the token comes from a person signing in (Generate in Boomi).
    usesGenerate: boolean;
  }

  function isMicrosoftProvider(tag: string): boolean {
    return tag === "dynamics365graph" || tag === "dynamics365dataverse";
  }

  function escapeXmlText(value: string): string {
    return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function escapeXmlAttr(value: string): string {
    return escapeXmlText(value).replace(/"/g, "&quot;");
  }

  // Helpers both Microsoft scripts share. hdr() takes the literal
  // "X-WSS-<Name>" so the upload test can still discover the header names
  // from the script text (extractDynamicHeaderNames).
  // Boomi's "groovy" script language is Groovy 1.5: no groovy.json, so the
  // JSON is written by hand (toJson below).
  const MICROSOFT_SCRIPT_HELPERS = String.raw`import java.io.ByteArrayInputStream
import java.io.ByteArrayOutputStream
import java.net.URLEncoder

String hdr(Properties p, String name, String fallback) {
    String v = p.getProperty("document.dynamic.userdefined.inheader_" + name,
        p.getProperty("document.dynamic.userdefined.inheader_" + name.toLowerCase(),
        p.getProperty("document.dynamic.userdefined." + name, "")))
    v = (v == null) ? "" : v.trim()
    return v ? v : fallback
}

byte[] readAllBytes(InputStream input) {
    ByteArrayOutputStream buffer = new ByteArrayOutputStream()
    byte[] chunk = new byte[8192]
    int read
    while ((read = input.read(chunk)) != -1) {
        buffer.write(chunk, 0, read)
    }
    return buffer.toByteArray()
}

String safeFileName(String raw) {
    String v = (raw == null) ? "" : raw.trim().replace("\\", "/")
    if (v.contains("/")) v = v.substring(v.lastIndexOf("/") + 1)
    return v ? v : "upload.pdf"
}

String jsonString(String v) {
    StringBuilder out = new StringBuilder("\"")
    for (int i = 0; i < v.length(); i++) {
        char c = v.charAt(i)
        if (c == (char) '"') out.append("\\\"")
        else if (c == (char) '\\') out.append("\\\\")
        else if (c == (char) '\n') out.append("\\n")
        else if (c == (char) '\r') out.append("\\r")
        else if (c == (char) '\t') out.append("\\t")
        else if (c < (char) 0x20) out.append(String.format("\\u%04x", [(int) c] as Object[]))
        else out.append(c)
    }
    return out.append("\"").toString()
}

String toJson(Object v) {
    if (v == null) return "null"
    if (v instanceof Map) {
        List parts = []
        v.each { k, x -> parts.add(jsonString(String.valueOf(k)) + ":" + toJson(x)) }
        return "{" + parts.join(",") + "}"
    }
    if (v instanceof List) {
        List parts = []
        v.each { x -> parts.add(toJson(x)) }
        return "[" + parts.join(",") + "]"
    }
    return jsonString(String.valueOf(v))
}

String mimeType(String fileName) {
    String ext = fileName.contains(".") ? fileName.substring(fileName.lastIndexOf(".") + 1).toLowerCase() : ""
    Map types = [pdf: "application/pdf", txt: "text/plain", csv: "text/csv", png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg",
        gif: "image/gif", doc: "application/msword", xls: "application/vnd.ms-excel",
        docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"]
    return types[ext] ?: "application/octet-stream"
}
`;

  // X-WSS-site: the SharePoint site: contoso.sharepoint.com (the root site),
  // contoso.sharepoint.com/sites/Sales, or https://contoso.sharepoint.com/sites/Sales
  // (its default document library is used). A bare host is addressed as
  // /sites/root: Graph misreads /sites/{host}/drive/root:/...:/content.
  // X-WSS-folderPath: folder inside that library, e.g. "Dynamics Test".
  const MICROSOFT_GRAPH_UPLOAD_SCRIPT = String.raw`
String siteRef(String raw) {
    String s = raw.trim().replaceFirst('^https?://', '').replaceAll('/+$', '')
    if (!s) return 'root'
    if (s.contains(':')) return s
    List parts = s.split('/').findAll { it }
    if (parts.size() < 3) return 'root'
    return parts[0] + ':/' + parts[1] + '/' + URLEncoder.encode(parts[2], 'UTF-8').replace('+', '%20') + ':'
}

String encodePath(String path) {
    return path.split("/").findAll { it }.collect { URLEncoder.encode(it, "UTF-8").replace("+", "%20") }.join("/")
}

for (int i = 0; i < dataContext.getDataCount(); i++) {
    InputStream input = dataContext.getStream(i)
    Properties props = dataContext.getProperties(i)

    String fileName = safeFileName(hdr(props, "X-WSS-fileName", "upload.pdf"))
    String site = hdr(props, "X-WSS-site", "")
    String folder = hdr(props, "X-WSS-folderPath", "")
    String itemPath = encodePath((folder ? folder + "/" : "") + fileName)
    String url = "/sites/" + siteRef(site) + "/drive/root:/" + itemPath + ":/content?@microsoft.graph.conflictBehavior=replace"

    byte[] fileBytes = readAllBytes(input)
    Map request = [id: "1", method: "PUT", url: url, headers: ["Content-Type": mimeType(fileName)], body: fileBytes.encodeBase64().toString()]
    String body = toJson([requests: [request]])

    dataContext.storeStream(new ByteArrayInputStream(body.getBytes("UTF-8")), props)
}
`;

  // X-WSS-recordId: the record the Note is attached to (its GUID).
  // X-WSS-entity: that record's table, e.g. account (default), contact, lead.
  // The note's text names the Boomi user who sent the file: every caller logs
  // in to the gateway with their own Boomi user and token, so this is proven
  // by the login, not claimed by a header. Only the user name is read, never
  // the token.
  const MICROSOFT_DATAVERSE_UPLOAD_SCRIPT = String.raw`
String uploaderOf(Properties p) {
    for (String key : p.stringPropertyNames()) {
        if (key.toLowerCase().endsWith("authenticated_user")) {
            String v = p.getProperty(key)
            if (v != null && v.trim()) return v.trim()
        }
    }
    String auth = hdr(p, "Authorization", "")
    if (auth.toLowerCase().startsWith("basic ")) {
        try {
            String pair = new String(auth.substring(6).trim().decodeBase64(), "UTF-8")
            int colon = pair.indexOf(":")
            if (colon > 0) return pair.substring(0, colon)
        } catch (Exception ignored) {
        }
    }
    return ""
}

String uploadNote(Properties p) {
    String who = uploaderOf(p)
    if (who) return "Uploaded by " + who + " through Boomi"
    List names = []
    for (String key : p.stringPropertyNames()) {
        if (key.toLowerCase().contains("user") || key.toLowerCase().contains("auth")) names.add(key)
    }
    return "Uploaded through Boomi (the caller's user name was not passed" + (names ? "; properties: " + names.join(", ") : "") + ")"
}

String entitySetOf(String entity) {
    if (entity.endsWith("y") && !entity.endsWith("ey")) return entity.substring(0, entity.length() - 1) + "ies"
    if (entity.endsWith("s")) return entity + "es"
    return entity + "s"
}

for (int i = 0; i < dataContext.getDataCount(); i++) {
    InputStream input = dataContext.getStream(i)
    Properties props = dataContext.getProperties(i)

    String fileName = safeFileName(hdr(props, "X-WSS-fileName", "upload.pdf"))
    String recordId = hdr(props, "X-WSS-recordId", "").replaceAll("[{}]", "")
    String entity = hdr(props, "X-WSS-entity", "account").toLowerCase()
    String title = fileName.contains(".") ? fileName.substring(0, fileName.lastIndexOf(".")) : fileName

    byte[] fileBytes = readAllBytes(input)
    Map note = [subject: title, notetext: uploadNote(props), filename: fileName, mimetype: mimeType(fileName), documentbody: fileBytes.encodeBase64().toString()]
    if (recordId) {
        note.put("objectid_" + entity + "@odata.bind", "/" + entitySetOf(entity) + "(" + recordId + ")")
    }
    String body = toJson(note)

    dataContext.storeStream(new ByteArrayInputStream(body.getBytes("UTF-8")), props)
}
`;

  // What a new template is made of, per provider. Salesforce and Xero keep the
  // original shape (authorization-code grant, multipart upload).
  function buildTemplateBlueprint(providerTag: string, microsoft?: MicrosoftTemplateSettings): TemplateBlueprint {
    if (isMicrosoftProvider(providerTag)) {
      if (!microsoft) {
        throw new Error("Enter the Microsoft tenant ID and client ID.");
      }
      const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(microsoft.tenantId)}/oauth2/v2.0/token`;
      if (providerTag === "dynamics365graph") {
        return {
          connection: {
            grantType: "client_credentials",
            url: "https://graph.microsoft.com/v1.0/$batch",
            authorizeUrl: "",
            tokenUrl,
            scope: "https://graph.microsoft.com/.default",
            clientId: microsoft.clientId
          },
          operation: { dataContentType: "application/json", staticHeaders: [["Accept", "application/json"]] },
          script: escapeXmlText(MICROSOFT_SCRIPT_HELPERS + MICROSOFT_GRAPH_UPLOAD_SCRIPT),
          usesGenerate: false
        };
      }
      return {
        connection: {
          grantType: "client_credentials",
          // return=representation (below) makes Dataverse answer with the new
          // Note's id instead of an empty 204; $select keeps the file out of it.
          url: `${microsoft.orgUrl}/api/data/v9.2/annotations?$select=annotationid,filename,subject`,
          authorizeUrl: "",
          tokenUrl,
          scope: `${microsoft.orgUrl}/.default`,
          clientId: microsoft.clientId
        },
        operation: {
          dataContentType: "application/json",
          staticHeaders: [
            ["Accept", "application/json"],
            ["OData-Version", "4.0"],
            ["Prefer", "return=representation"]
          ]
        },
        script: escapeXmlText(MICROSOFT_SCRIPT_HELPERS + MICROSOFT_DATAVERSE_UPLOAD_SCRIPT),
        usesGenerate: false
      };
    }
    const defaults = NEW_CONNECTION_OAUTH2_DEFAULTS[providerTag] || { authorizeUrl: "", tokenUrl: "", scope: "" };
    return {
      connection: { grantType: "code", url: "", authorizeUrl: defaults.authorizeUrl, tokenUrl: defaults.tokenUrl, scope: defaults.scope, clientId: "" },
      operation: { dataContentType: "multipart/form-data; boundary=boomiboundary123", staticHeaders: [] },
      script: SALESFORCE_TEMPLATE_UPLOAD_SCRIPT,
      usesGenerate: true
    };
  }

  // Checks the Create Template form's Microsoft fields (IDs only; the client
  // secret is never typed here). Returns the settings or a problem to show.
  function readMicrosoftTemplateSettings(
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


  // ── Microsoft setup guide ────────────────────────────────────────────────
  // Where each value comes from, as direct links, so setting up a Dynamics
  // 365 template or connection is a matter of following them. Shown wherever
  // a Microsoft connection's fields are edited.

  const ENTRA_APP_LIST_URL = "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade";
  const entraAppUrl = (clientId: string, page: "Overview" | "Credentials" | "CallAnAPI"): string =>
    `https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/${page}/appId/${encodeURIComponent(clientId)}`;
  const POWER_PLATFORM_ENVIRONMENTS_URL = "https://admin.powerplatform.microsoft.com/environments";

  interface MicrosoftConnectionInfo {
    kind: "graph" | "dataverse";
    tenantId: string;
    clientId: string;
    orgUrl: string;
    secretSet: boolean;
  }

  // Reads what a Microsoft (client credentials) connection already holds;
  // null for any other connection.
  function readMicrosoftConnectionInfo(connectionXml: string | null): MicrosoftConnectionInfo | null {
    if (!connectionXml || !/grantType="client_credentials"/.test(connectionXml) || !/login\.microsoftonline\.com/i.test(connectionXml)) {
      return null;
    }
    const doc = parseXmlDocument(connectionXml);
    const credentials = findElementByLocalNames(doc, ["credentials"]);
    const tokenEndpoint = findElementByLocalNames(doc, ["accessTokenEndpoint"]);
    const scopeEl = findElementByLocalNames(doc, ["scope"]);
    const tokenUrl = tokenEndpoint ? tokenEndpoint.getAttribute("url") || "" : "";
    const scope = scopeEl ? (scopeEl.textContent || "").trim() : "";
    const tenantMatch = /login\.microsoftonline\.com\/([^/]+)\//i.exec(tokenUrl);
    const orgMatch = /^(https:\/\/[^/]+\.dynamics\.com)/i.exec(scope);
    return {
      kind: /graph\.microsoft\.com/i.test(scope) ? "graph" : "dataverse",
      tenantId: tenantMatch ? decodeURIComponent(tenantMatch[1]) : "",
      clientId: credentials ? (credentials.getAttribute("clientId") || "").trim() : "",
      orgUrl: orgMatch ? orgMatch[1] : "",
      secretSet: extractOAuthEncryptedStatus(connectionXml).clientSecretIsSet
    };
  }

  function guideLink(href: string, text: string): HTMLAnchorElement {
    const link = document.createElement("a");
    link.href = href;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    link.textContent = text;
    link.className = "guide-link";
    return link;
  }

  // Copies text where the page runs: execCommand first, because the async
  // clipboard API is usually denied inside the host's sandboxed frame.
  async function copyText(text: string): Promise<boolean> {
    const area = document.createElement("textarea");
    area.value = text;
    area.setAttribute("readonly", "");
    area.style.cssText = "position: fixed; top: 0; left: -9999px; opacity: 0;";
    document.body.appendChild(area);
    area.select();
    let copied = false;
    try {
      copied = document.execCommand("copy");
    } catch {
      copied = false;
    }
    area.remove();
    if (!copied && navigator.clipboard) {
      copied = await navigator.clipboard.writeText(text).then(() => true, () => false);
    }
    return copied;
  }

  // "Copy link" beside a guide link, for when the frame cannot open a new tab:
  // the address can be pasted into any browser tab. It reads the link's href at
  // click time, so links that follow a field copy their current address. If
  // copying is refused too, the address is shown selected for Ctrl+C / Cmd+C.
  function buildCopyLinkButton(link: HTMLAnchorElement, item: HTMLElement): HTMLButtonElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "action-btn action-btn--small";
    button.style.cssText = "margin: 0 4px; padding: 1px 6px; font-size: 11px;";
    button.textContent = "Copy link";
    button.title = "Copy this address to paste it into another browser tab";
    let shown: HTMLInputElement | null = null;
    button.addEventListener("click", () => {
      const href = link.href;
      void copyText(href).then((copied) => {
        if (copied) {
          button.textContent = "Copied";
          setTimeout(() => (button.textContent = "Copy link"), 1500);
          return;
        }
        if (!shown) {
          shown = document.createElement("input");
          shown.type = "text";
          shown.readOnly = true;
          shown.style.cssText = "display: block; width: 100%; margin-top: 4px; padding: 4px 6px; font-size: 11px; box-sizing: border-box;";
          shown.addEventListener("focus", () => shown?.select());
          item.appendChild(shown);
        }
        shown.value = href;
        shown.focus();
        shown.select();
        button.textContent = /Mac|iPhone|iPad/.test(navigator.userAgent) ? "Press Cmd+C" : "Press Ctrl+C";
      });
    });
    return button;
  }

  // One numbered step: text parts and links. Every guide link gets a Copy link
  // button after it.
  function guideStep(list: HTMLElement, ...parts: Array<string | HTMLElement>): void {
    const item = document.createElement("li");
    item.style.margin = "4px 0";
    parts.forEach((part) => {
      item.append(part);
      if (part instanceof HTMLAnchorElement && part.classList.contains("guide-link")) {
        item.append(buildCopyLinkButton(part, item));
      }
    });
    list.appendChild(item);
  }

  function buildGuideBox(title: string, open: boolean): { box: HTMLDetailsElement; list: HTMLOListElement } {
    const box = document.createElement("details");
    box.className = "microsoft-setup-guide";
    box.open = open;
    box.style.cssText =
      "margin: 8px 0 10px; padding: 8px 12px; border: 1px solid #c9d8ea; border-radius: 6px; background: #f5f9fe; font-size: 12px; line-height: 1.45;";
    const summary = document.createElement("summary");
    summary.style.cssText = "cursor: pointer; font-weight: 600; color: #1f4e79;";
    summary.textContent = title;
    const list = document.createElement("ol");
    list.style.cssText = "margin: 6px 0 2px; padding-left: 18px;";
    box.append(summary, list);
    return { box, list };
  }

  // Dataverse table name -> its Web API entity set (same rule as the upload
  // script's entitySetOf) and the column holding a record's display name.
  function dataverseEntitySet(entity: string): string {
    if (entity.endsWith("y") && !entity.endsWith("ey")) return `${entity.slice(0, -1)}ies`;
    if (entity.endsWith("s")) return `${entity}es`;
    return `${entity}s`;
  }
  const DATAVERSE_NAME_COLUMNS: Record<string, string> = { account: "name", contact: "fullname", lead: "fullname", opportunity: "name" };

  // Under a Dataverse upload test: how to find the GUID for the recordId
  // field. With the connection's org URL the links open that environment's
  // record list and a Web API list of IDs in the user's own browser (the page
  // itself calls nothing in Microsoft). They follow the entity field.
  function buildRecordIdHelp(orgUrl: string, entityInput?: HTMLInputElement): HTMLElement {
    const { box, list } = buildGuideBox("How to find the Record ID", false);
    const org = orgUrl.trim().replace(/\/+$/, "");
    const entityOf = (): string => (entityInput?.value.trim().toLowerCase() || "account").replace(/[^a-z0-9_]/g, "") || "account";
    const listLink = guideLink("#", "");
    const apiLink = guideLink("#", "");
    const idColumn = document.createElement("b");
    const refresh = (): void => {
      const entity = entityOf();
      const columns = [DATAVERSE_NAME_COLUMNS[entity], `${entity}id`].filter(Boolean).join(",");
      listLink.href = `${org}/main.aspx?pagetype=entitylist&etn=${encodeURIComponent(entity)}`;
      listLink.textContent = `open the ${entity} list in Dynamics`;
      apiLink.href = `${org}/api/data/v9.2/${dataverseEntitySet(entity)}?$select=${columns}&$top=10`;
      apiLink.textContent = `list ${entity} IDs (Web API)`;
      idColumn.textContent = `${entity}id`;
    };
    if (org) {
      refresh();
      entityInput?.addEventListener("input", refresh);
      guideStep(
        list,
        listLink,
        " → open one record → copy the value after id= in the address bar (e.g. 5f3c2a1e-8b4d-4e6f-9a10-1b2c3d4e5f60). " +
          "If the address bar hides it, use Share → Copy link on the record."
      );
      guideStep(
        list,
        "Or ",
        apiLink,
        " while signed in to Dynamics in this browser: each ",
        idColumn,
        " value in the reply is a Record ID."
      );
    } else {
      guideStep(
        list,
        "Open Dynamics 365 → open one record (e.g. Sales → Accounts → a customer) → copy the value after id= in the address bar " +
          "(e.g. 5f3c2a1e-8b4d-4e6f-9a10-1b2c3d4e5f60). If the address bar hides it, use Share → Copy link on the record."
      );
      guideStep(
        list,
        "Or, signed in to Dynamics in this browser, open https://<org>.crm5.dynamics.com/api/data/v9.2/accounts?$select=name,accountid&$top=10: each accountid is a Record ID."
      );
    }
    guideStep(
      list,
      "entity is that record's table: the etn= value in the same address (account, contact, lead…). " +
        "It must match the Record ID, or Dynamics answers that the record does not exist."
    );
    guideStep(list, "After the upload, open the record → Timeline: the file is there as a note named after it.");
    return box;
  }

  // For the connector fields of a Microsoft template or connection: get the
  // client secret, check permissions, and (Dataverse) the Application User.
  function buildMicrosoftConnectionGuide(info: MicrosoftConnectionInfo, boomiConnectionId?: string): HTMLElement {
    const { box, list } = buildGuideBox(
      info.secretSet ? "Microsoft setup (done once): where these values come from" : "Microsoft setup: what to do before Update",
      !info.secretSet
    );
    const app = info.clientId;
    guideStep(
      list,
      "Client secret: open ",
      guideLink(app ? entraAppUrl(app, "Credentials") : ENTRA_APP_LIST_URL, "the app's Certificates & secrets"),
      " → New client secret → copy its Value (not the Secret ID), paste it in Client Secret above and click Update. " +
        "It is shown only once in Microsoft; Boomi stores it encrypted."
    );
    if (boomiConnectionId) {
      guideStep(list, "Or type it in Boomi: ", guideLink(getBoomiBuildComponentUrl(boomiConnectionId), "open this connection in Boomi"), " → Client Secret → Save.");
    }
    if (info.kind === "graph") {
      guideStep(
        list,
        "Permission: ",
        guideLink(app ? entraAppUrl(app, "CallAnAPI") : ENTRA_APP_LIST_URL, "API permissions"),
        " → Add a permission → Microsoft Graph → Application permissions → Sites.ReadWrite.All → Grant admin consent."
      );
    } else {
      guideStep(
        list,
        "Access to Dynamics: ",
        guideLink(POWER_PLATFORM_ENVIRONMENTS_URL, "Power Platform admin center"),
        ` → your environment${info.orgUrl ? ` (${info.orgUrl})` : ""} → Settings → Users + permissions → Application users → New app user → ` +
          `pick this app${app ? ` (${app})` : ""} → give it a security role that can create Notes (e.g. Basic User plus Note create).`
      );
    }
    guideStep(
      list,
      "Client ID and tenant ID: ",
      guideLink(app ? entraAppUrl(app, "Overview") : ENTRA_APP_LIST_URL, "the app's Overview"),
      ` shows Application (client) ID${app ? ` ${app}` : ""} and Directory (tenant) ID${info.tenantId ? ` ${info.tenantId}` : ""}. ` +
        "The Token URL above uses that tenant ID; Boomi fetches the token itself (client credentials), so there is no Generate or sign-in."
    );
    return box;
  }

  // The componentId attribute of a component's XML, if any.
  function componentIdOf(xml: string | null): string | undefined {
    if (!xml) {
      return undefined;
    }
    const root = parseXmlDocument(xml).documentElement;
    return (root && root.getAttribute("componentId")) || undefined;
  }

  // Adds the guide to a connector form when the connection is a Microsoft one.
  function appendMicrosoftConnectionGuide(container: HTMLElement | null, connectionXml: string | null, boomiConnectionId?: string): void {
    if (!container) {
      return;
    }
    container.querySelectorAll(":scope > .microsoft-setup-guide").forEach((el) => el.remove());
    const info = readMicrosoftConnectionInfo(connectionXml);
    if (info) {
      container.insertBefore(buildMicrosoftConnectionGuide(info, boomiConnectionId), container.firstChild);
      // The direct "upload straight to Salesforce" test does not apply; the
      // gateway upload test does.
      container.querySelectorAll<HTMLElement>("[data-oauth-test-connection]").forEach((el) => {
        el.remove();
      });
    }
  }

  // For the Create Template form: where the tenant ID, client ID and org URL
  // are found. The links follow the client ID as it is typed.
  function buildCreateTemplateMicrosoftGuide(clientInput: HTMLInputElement): HTMLElement {
    const { box, list } = buildGuideBox("Where to find these values", true);
    const overview = guideLink(ENTRA_APP_LIST_URL, "Microsoft Entra → App registrations");
    guideStep(
      list,
      "Open ",
      overview,
      " and pick the app Boomi will use (or New registration). Its Overview shows the Directory (tenant) ID and Application (client) ID: copy both here."
    );
    guideStep(
      list,
      "Dataverse only — Dynamics org URL: ",
      guideLink(POWER_PLATFORM_ENVIRONMENTS_URL, "Power Platform admin center → Environments"),
      " → your environment → Environment URL, e.g. https://<org>.crm5.dynamics.com."
    );
    guideStep(
      list,
      "The client secret is not asked here: after Create Template, open the template under Load Templates → Show Connector; its guide links straight to the app's Certificates & secrets."
    );
    clientInput.addEventListener("input", () => {
      const id = clientInput.value.trim();
      overview.href = /^[0-9a-f-]{36}$/i.test(id) ? entraAppUrl(id, "Overview") : ENTRA_APP_LIST_URL;
      overview.textContent = /^[0-9a-f-]{36}$/i.test(id) ? "this app's Overview in Microsoft Entra" : "Microsoft Entra → App registrations";
    });
    return box;
  }

  // Placeholders for the upload test's X-WSS-* fields of the Microsoft scripts.
  const UPLOAD_HEADER_HINTS: Record<string, string> = {
    site: "SharePoint site: contoso.sharepoint.com (root site) or contoso.sharepoint.com/sites/Sales",
    folderPath: "Folder in its Documents library, e.g. Dynamics Test (empty = top level)",
    recordId: "Record GUID: open the record in Dynamics, copy id= from its address",
    entity: "Record's table: account (default), contact, lead, opportunity…",
    fileName: "Name to save the file as (default: the picked file's name)"
  };

  // The process shell itself: Listen -> Custom Scripting (multipart build) ->
  // HTTP Send -> Return Documents. Shape layout/ids/coordinates match the
  // Salesforce template process supplied by hand; only name, folder, and the
  // new connection/operation ids are parameterized.
  function buildNewTemplateProcessXml(
    name: string,
    folderId: string,
    folderName: string,
    folderFullPath: string,
    connectionId: string,
    operationId: string,
    listenOperationId: string,
    script: string = SALESFORCE_TEMPLATE_UPLOAD_SCRIPT
  ): string {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="process">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <process xmlns="" allowSimultaneous="true" enableUserLog="false" processLogOnErrorOnly="false" purgeDataImmediately="false" stopProcessingIfZeroDocuments="true" updateRunDates="false" workload="general">
            <shapes>
                <shape image="start" name="shape1" shapetype="start" userlabel="" x="96.0" y="94.0">
                    <configuration>
                        <connectoraction actionType="Listen" allowDynamicCredentials="NONE" connectorType="wss" hideSettings="true" operationId="${listenOperationId}">
                            <parameters/>
                            <dynamicProperties/>
                        </connectoraction>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape1.dragpoint1" toShape="shape5" x="208.0" y="24.0"/>
                    </dragpoints>
                </shape>
                <shape image="returndocuments_icon" name="shape3" shapetype="returndocuments" userlabel="" x="800.0" y="32.0">
                    <configuration>
                        <returndocuments label=""/>
                    </configuration>
                    <dragpoints/>
                </shape>
                <shape image="dataprocess_icon" name="shape5" shapetype="dataprocess" userlabel="" x="224.0" y="16.0">
                    <configuration>
                        <dataprocess>
                            <step index="1" key="1" name="Custom Scripting" processtype="12">
                                <dataprocessscript language="groovy" useCache="true">
                                    <script>${script}</script>
                                </dataprocessscript>
                            </step>
                        </dataprocess>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape5.dragpoint1" toShape="shape6" x="432.0" y="56.0"/>
                    </dragpoints>
                </shape>
                <shape image="connectoraction_icon" name="shape6" shapetype="connectoraction" userlabel="" x="448.0" y="48.0">
                    <configuration>
                        <connectoraction actionType="Send" allowDynamicCredentials="NONE" connectionId="${connectionId}" connectorType="http" hideSettings="false" operationId="${operationId}" parameter-profile="EMBEDDED|HttpParameterChooser|${operationId}">
                            <parameters/>
                            <dynamicProperties/>
                        </connectoraction>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape6.dragpoint1" toShape="shape3" x="784.0" y="40.0"/>
                    </dragpoints>
                </shape>
            </shapes>
        </process>
    </bns:object>
    <bns:processOverrides/>
</bns:Component>`;
  }

  // Boomi assigns the new id and returns the created Component's XML
  // representation as the create response body.
  function extractComponentId(xmlText: string): string {
    const doc = parseXmlDocument(xmlText);
    const componentId = doc.documentElement ? doc.documentElement.getAttribute("componentId") : null;

    if (!componentId) {
      throw new Error("Component ID not found in create-component response.");
    }

    return componentId;
  }

  // Packages a component so it has a deployable version. Omitting
  // packageVersion makes Boomi generate one from the component's revision —
  // the only safe option for a component that already has packages, since a
  // packageVersion that already exists is rejected.
  function buildPackagedComponentRequest(componentId: string, packageVersion?: string): BoomiSendRequest {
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

  // Boomi assigns the package id when the component is packaged; deploying is
  // a separate step that puts that package into an environment.
  function extractPackageId(packageResult: unknown): string {
    const parsed = deepParse(packageResult);
    const packageId =
      parsed && typeof parsed === "object" ? (parsed as { packageId?: unknown }).packageId : null;

    if (typeof packageId !== "string" || !packageId) {
      throw new Error("Package ID not found in PackagedComponent response.");
    }

    return packageId;
  }

  // DeployedPackage is the current deployment object — the older Deployment
  // object it replaced is deprecated for creates.
  function buildDeployedPackageRequest(environmentId: string, packageId: string, notes: string): BoomiSendRequest {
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

  // Packages a component and deploys that package into the environment in one
  // step, which is what "redeploy this component" actually takes.
  async function packageAndDeployComponent(
    stepLabel: string,
    componentId: string,
    environmentId: string,
    notes: string,
    pendingMessage: string,
    packageVersion?: string
  ): Promise<{ packageId: string; deployResult: unknown }> {
    const packageResult: unknown = await executeBoomiRequestLogged(
      `${stepLabel}.package`,
      buildPackagedComponentRequest(componentId, packageVersion),
      pendingMessage
    );
    const packageId = extractPackageId(packageResult);
    logInfo(`${stepLabel}.packaged`, { componentId, packageId, packageVersion: packageVersion || null });

    const deployResult: unknown = await executeBoomiRequestLogged(
      `${stepLabel}.deploy`,
      buildDeployedPackageRequest(environmentId, packageId, notes),
      pendingMessage
    );
    logInfo(`${stepLabel}.deployed`, { componentId, packageId, environmentId, deployResult });
    return { packageId, deployResult };
  }

  // Free Standard connector licenses in the current environment's class
  // (standardTest for a Test environment, standard for Production), from the
  // Account object's licensing block. Each new connection deployed takes one.
  // Null when it cannot be read, so callers carry on rather than block.
  async function getFreeStandardLicenses(): Promise<{ free: number; purchased: number; used: number } | null> {
    try {
      const result: unknown = await executeBoomiRequest(
        {
          url: `${getBoomiBaseUrl()}/Account/${encodeURIComponent(getBoomiAccountId())}`,
          method: "GET",
          headers: getBoomiDefaultHeaders("application/json"),
          skipHttpError: true,
          outputBody: true
        },
        ""
      );
      const account = deepParse(result) as { licensing?: Record<string, { purchased?: unknown; used?: unknown }> } | null;
      const key = /^test$/i.test(currentEnvironmentClassification || "") ? "standardTest" : "standard";
      const entry = account && account.licensing ? account.licensing[key] : null;
      const purchased = entry ? Number(entry.purchased) : NaN;
      const used = entry ? Number(entry.used) : NaN;
      if (!Number.isFinite(purchased) || !Number.isFinite(used)) {
        return null;
      }
      return { free: purchased - used, purchased, used };
    } catch (error: unknown) {
      logError("license.check_failed", { message: describeBoomiError(error) });
      return null;
    }
  }

  type DeployOutcome = { deployed: boolean; message?: string };

  // The DeployedPackage POST is sent with skipHttpError, so a rejected deploy
  // (license limit, atom offline, ...) does not throw — it resolves to Boomi's
  // error body, a `message` with no `id`. A deploy that actually took returns a
  // deployment object whose `id` is the deploymentId. Only the `id` shape
  // counts as deployed; anything else is a soft failure the caller must
  // surface, or the UI reports success for an endpoint that never went live.
  function describeDeployOutcome(deployResult: unknown): DeployOutcome {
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

  // Where the provider sends the browser back after a login. Must match the
  // Callback URL registered on the connected app byte for byte. It is marked
  // by a query parameter on the app's own root rather than a path of its own,
  // because a static host 404s a path it has no file for — and a 404 there
  // means the authorization code is delivered to nothing.
  const OAUTH_CALLBACK_PARAM = "oauth2";
  const OAUTH_CALLBACK_VALUE = "callback";
  const OAUTH_CALLBACK_MESSAGE = "oauth2-callback";
  // How long to wait for someone to finish logging in before giving up.
  const OAUTH_LOGIN_TIMEOUT_MS = 300000;

  // Device flow (RFC 8628). The provider hands out a short user code that is
  // approved on the provider's own site, so the login never redirects back
  // here — which is the whole point: this panel runs inside a frame that can
  // neither host a callback page nor count on a pop-up reaching it. Approval
  // can happen on another device entirely, so the deadline is looser than the
  // pop-up flow's.
  const OAUTH_DEVICE_TIMEOUT_MS = 900000;
  // Used when the provider does not send an interval of its own.
  const OAUTH_DEVICE_DEFAULT_INTERVAL_MS = 5000;
  // Bumped by this much each time the provider answers "slow_down".
  const OAUTH_DEVICE_BACKOFF_MS = 5000;
  // Salesforce names the grant "device"; RFC 8628 names it with the URN. Which
  // one a provider accepts is not discoverable, so the poll tries the first and
  // moves to the next on "unsupported_grant_type".
  const OAUTH_DEVICE_GRANT_TYPES = ["device", "urn:ietf:params:oauth:grant-type:device_code"];

  interface OAuthCallbackMessage {
    type: string;
    code?: string;
    state?: string;
    error?: string;
    errorDescription?: string;
  }

  interface AuthorizationCodeResult {
    code: string;
    codeVerifier: string;
    redirectUri: string;
  }

  // What the provider returns from the device-authorization request. The user
  // code and the verification URI are shown to the user; the device code is
  // what the poll below sends back, and is never displayed.
  interface DeviceAuthorization {
    deviceCode: string;
    userCode: string;
    verificationUri: string;
    // Same URI with the user code already in it. Optional — not every
    // provider sends one, and it is offered as a link rather than replacing
    // the code, because a link does not survive being read out to a phone.
    verificationUriComplete: string;
    intervalMs: number;
  }

  // Salesforce resolves a connected app against the org that owns it, so an
  // org with My Domain has to be reached at its own host — login.salesforce.com
  // answers "invalid_client_id" for a consumer key it cannot place, and
  // "unsupported_grant_type" for client credentials. The connection's own url
  // carries that host. Authorize and token are rewritten together: the code is
  // issued by whichever host granted it, so the exchange has to go back to the
  // same one. Providers whose endpoints are not generic Salesforce login hosts
  // are left alone.
  function resolveProviderOAuthUrl(configuredUrl: string, connectionUrl: string): string {
    if (!/^https?:\/\/(login|test)\.salesforce\.com/i.test(configuredUrl)) {
      return configuredUrl;
    }

    const myDomain = /^(https?:\/\/[^/]*\.my\.salesforce\.com)/i.exec(connectionUrl);

    if (!myDomain) {
      return configuredUrl;
    }

    return `${myDomain[1]}${configuredUrl.replace(/^https?:\/\/[^/]*/i, "")}`;
  }

  function getOAuthRedirectUri(): string {
    return `${window.location.origin}/?${OAUTH_CALLBACK_PARAM}=${OAUTH_CALLBACK_VALUE}`;
  }

  function base64UrlEncode(bytes: Uint8Array): string {
    let binary = "";
    bytes.forEach((byte) => {
      binary += String.fromCharCode(byte);
    });
    return window.btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }

  function randomUrlSafeString(byteLength: number): string {
    const buffer = new Uint8Array(byteLength);
    window.crypto.getRandomValues(buffer);
    return base64UrlEncode(buffer);
  }

  // PKCE. Connected apps can be set to require it, and sending it costs
  // nothing when they do not.
  async function createPkceChallenge(codeVerifier: string): Promise<string> {
    const data = new TextEncoder().encode(codeVerifier);
    const digest: ArrayBuffer = await window.crypto.subtle.digest("SHA-256", data);
    return base64UrlEncode(new Uint8Array(digest));
  }

  function isOAuthCallbackPage(): boolean {
    return new URLSearchParams(window.location.search).get(OAUTH_CALLBACK_PARAM) === OAUTH_CALLBACK_VALUE;
  }

  // The provider redirects the login popup back here. This runs in that popup:
  // hand the authorization code to the window that opened it, then close. No
  // app UI is initialized, so whatever markup the page loaded is replaced with
  // a one-line notice in case the window stays open.
  function handleOAuthCallbackPage(): void {
    const params = new URLSearchParams(window.location.search);
    const error = params.get("error");
    const errorDescription = params.get("error_description");

    document.title = "Signing in...";

    const code = params.get("code") || "";

    if (document.body) {
      document.body.innerHTML = "";
      document.body.style.cssText = "font: 14px system-ui, sans-serif; padding: 24px; color: #2c3e50;";

      const line = document.createElement("p");
      line.textContent = error
        ? `Login failed: ${errorDescription || error}. You can close this window.`
        : "Login complete. You can close this window.";
      document.body.appendChild(line);

      // Shown for the case where this page cannot hand the code back on its
      // own — no opener, and a broadcast the app never receives. Then it is
      // pasted into the panel by hand.
      if (code) {
        const note = document.createElement("p");
        note.style.cssText = "margin-top: 16px; font-size: 12px; color: #6b7885;";
        note.textContent = "If the panel did not continue by itself, copy this code into it:";

        const codeBox = document.createElement("input");
        codeBox.type = "text";
        codeBox.readOnly = true;
        codeBox.value = code;
        codeBox.style.cssText =
          "width: 100%; max-width: 640px; padding: 8px; font-family: ui-monospace, Menlo, monospace;" +
          "font-size: 12px; border: 1px solid #bbc4cd; border-radius: 3px;";
        codeBox.addEventListener("focus", () => codeBox.select());

        document.body.appendChild(note);
        document.body.appendChild(codeBox);
      }
    }

    const message: OAuthCallbackMessage = {
      type: OAUTH_CALLBACK_MESSAGE,
      code: params.get("code") || undefined,
      state: params.get("state") || undefined,
      error: error || undefined,
      errorDescription: errorDescription || undefined
    };

    // A tab opened from a link has no opener (browsers imply rel=noopener),
    // so the code travels by same-origin broadcast as well.
    try {
      const channel = new BroadcastChannel(OAUTH_CALLBACK_MESSAGE);
      channel.postMessage(message);
      channel.close();
    } catch (error: unknown) {
      // Older browsers only: postMessage below still covers the popup case.
    }

    if (window.opener) {
      // Same-origin only: the opener is this app, never the provider.
      window.opener.postMessage(message, window.location.origin);
    }

    window.close();
  }

  // Opens the provider's login page in a popup and resolves once the callback
  // page posts the authorization code back.
  const OAUTH_POPUP_FEATURES = "width=620,height=780";

  // The window must be opened while the click is still being handled, so the
  // caller opens a blank one up front and this navigates it once the PKCE
  // challenge is ready. Opening it here instead would be a call from a promise
  // callback, which pop-up blockers reject.
  async function requestAuthorizationCode(
    authorizeUrl: string,
    clientId: string,
    scope: string,
    presetPopup: Window | null,
    onPopupUnavailable: (authUrl: string, useCode: (code: string) => void) => void
  ): Promise<AuthorizationCodeResult> {
    const redirectUri = getOAuthRedirectUri();
    const state = randomUrlSafeString(16);
    const codeVerifier = randomUrlSafeString(32);

    const codeChallenge = await createPkceChallenge(codeVerifier);
    return new Promise<AuthorizationCodeResult>((resolve, reject) => {
      const params = [
        "response_type=code",
        `client_id=${encodeURIComponent(clientId)}`,
        `redirect_uri=${encodeURIComponent(redirectUri)}`,
        `state=${encodeURIComponent(state)}`,
        "code_challenge_method=S256",
        `code_challenge=${encodeURIComponent(codeChallenge)}`
      ];

      if (scope) {
        params.push(`scope=${encodeURIComponent(scope)}`);
      }

      const authUrl = `${authorizeUrl}?${params.join("&")}`;
      logInfo("connector-login.authorize", { authorizeUrl, redirectUri, scope, prefetchedPopup: !!presetPopup });

      const popup = presetPopup;
      let navigated = false;

      if (popup) {
        try {
          popup.location.href = authUrl;
          navigated = true;
        } catch (error: unknown) {
          logError("connector-login.popup_navigate_failed", {
            message: error instanceof Error ? error.message : String(error)
          });
        }
      }

      if (!navigated) {
        // No usable pop-up. A link the user clicks is not a pop-up at all,
        // so nothing blocks it; the code comes back over the broadcast
        // channel, which does not need an opener. Everything below keeps
        // waiting either way.
        logInfo("connector-login.popup_unavailable", { authorizeUrl });

        if (popup) {
          popup.close();
        }
      }

      let settled = false;
      let channel: BroadcastChannel | null = null;

      try {
        channel = new BroadcastChannel(OAUTH_CALLBACK_MESSAGE);
        channel.onmessage = (event: MessageEvent) => acceptCallback(event.data);
      } catch (error: unknown) {
        channel = null;
      }

      function cleanup(): void {
        settled = true;
        window.removeEventListener("message", onMessage);
        window.clearInterval(closedTimer);
        window.clearTimeout(timeoutTimer);

        if (channel) {
          channel.close();
        }
      }

      function onMessage(event: MessageEvent): void {
        // The callback page is same-origin; anything else is not ours.
        if (settled || event.origin !== window.location.origin) {
          return;
        }

        acceptCallback(event.data);
      }

      function acceptCallback(payload: unknown): void {
        if (settled) {
          return;
        }

        const data = payload as OAuthCallbackMessage | null;

        if (!data || data.type !== OAUTH_CALLBACK_MESSAGE) {
          return;
        }

        cleanup();

        if (data.state !== state) {
          reject(new Error("The login response did not match this request (state mismatch)."));
          return;
        }

        if (data.error) {
          reject(new Error(`Login rejected: ${data.errorDescription || data.error}`));
          return;
        }

        if (!data.code) {
          reject(new Error("No authorization code came back from the login."));
          return;
        }

        resolve({ code: data.code, codeVerifier, redirectUri });
      }

      // Closing the popup is how someone cancels. While it is still null
      // the user has not opened it from the fallback link yet.
      const closedTimer = window.setInterval(() => {
        if (!settled && navigated && popup && popup.closed) {
          cleanup();
          reject(new Error("The login window was closed before it finished."));
        }
      }, 500);

      const timeoutTimer = window.setTimeout(() => {
        if (!settled) {
          cleanup();

          if (navigated && popup) {
            popup.close();
          }

          reject(new Error("Timed out waiting for the login to finish."));
        }
      }, OAUTH_LOGIN_TIMEOUT_MS);

      window.addEventListener("message", onMessage);

      if (!navigated) {
        // Armed only once the timers above exist. Opening the URL by hand
        // takes longer than a popup would, so the deadline is dropped and
        // the panel simply waits.
        window.clearTimeout(timeoutTimer);

        onPopupUnavailable(authUrl, (manualCode: string) => {
          if (settled) {
            return;
          }

          cleanup();
          // No state to compare against: the code was read off this app's
          // own callback page rather than delivered by it.
          resolve({ code: manualCode, codeVerifier, redirectUri });
        });
      }
    });
  }

  // The provider's own token endpoint, not Boomi's — so this carries none of
  // the Boomi auth headers, and the body is form-encoded rather than JSON.
  function buildAuthorizationCodeTokenRequest(
    tokenUrl: string,
    clientId: string,
    clientSecret: string,
    authorization: AuthorizationCodeResult
  ): BoomiSendRequest {
    return {
      url: tokenUrl,
      method: "POST",
      contentType: "application/x-www-form-urlencoded",
      // Only contentType sets the media type. Passing Content-Type here as
      // well makes the runtime send the header twice, and the two values are
      // joined into "a, a" — not a valid media type, so the form body is not
      // parsed and the token request looks like it has no grant_type at all.
      headers: { Accept: "application/json" },
      body: [
        "grant_type=authorization_code",
        `code=${encodeURIComponent(authorization.code)}`,
        // Byte-identical to the authorize step, or the exchange is rejected.
        `redirect_uri=${encodeURIComponent(authorization.redirectUri)}`,
        `client_id=${encodeURIComponent(clientId)}`,
        `client_secret=${encodeURIComponent(clientSecret)}`,
        `code_verifier=${encodeURIComponent(authorization.codeVerifier)}`
      ].join("&"),
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  function extractAccessToken(
    tokenResult: unknown
  ): { accessToken: string; instanceUrl: string; refreshToken: string } {
    const parsed = deepParse(tokenResult);
    const record = parsed && typeof parsed === "object" ? (parsed as Record<string, unknown>) : null;
    const accessToken = record ? record.access_token : null;

    if (typeof accessToken !== "string" || !accessToken) {
      // Salesforce reports failures as {error, error_description} with a 400.
      const description = record && typeof record.error_description === "string" ? record.error_description : "";
      const code = record && typeof record.error === "string" ? record.error : "";
      throw new Error(
        description || code
          ? `Token request rejected: ${[code, description].filter(Boolean).join(" — ")}`
          : "No access_token in the token response."
      );
    }

    return {
      accessToken,
      instanceUrl: record && typeof record.instance_url === "string" ? record.instance_url : "",
      refreshToken: record && typeof record.refresh_token === "string" ? record.refresh_token : ""
    };
  }

  // OAuth failures reach this code two different ways. A provider that answers
  // 200 with {error, ...} comes back as a resolved body; one that answers 4xx
  // is turned into a thrown downstreamFailure by executeBoomiRequest. Device
  // polling reads "authorization_pending" out of a 400 on every single tick,
  // so both shapes have to end up as the same record.
  function readOAuthPayload(value: unknown): Record<string, unknown> | null {
    const parsed = deepParse(value);

    return parsed && typeof parsed === "object" && !Array.isArray(parsed)
      ? (parsed as Record<string, unknown>)
      : null;
  }

  function readOAuthErrorPayload(error: unknown): Record<string, unknown> | null {
    const failure = (
      error as { downstreamFailure?: { message?: string; raw?: Record<string, unknown> } } | null
    )?.downstreamFailure;

    if (!failure) {
      return null;
    }

    return readOAuthPayload(failure.message) || readOAuthPayload(failure.raw ? failure.raw.body : null);
  }

  function readOAuthErrorCode(payload: Record<string, unknown> | null): string {
    return payload && typeof payload.error === "string" ? payload.error : "";
  }

  function describeOAuthPayloadError(payload: Record<string, unknown> | null): string {
    const code = readOAuthErrorCode(payload);
    const description =
      payload && typeof payload.error_description === "string" ? payload.error_description : "";

    return [code, description].filter(Boolean).join(" — ") || "the provider rejected the login";
  }

  // Step 1 of the device flow: ask the provider for a user code. There is no
  // redirect_uri and no client secret here — the device code that comes back
  // is the only thing tying the poll to this request.
  function buildDeviceCodeRequest(tokenUrl: string, clientId: string, scope: string): BoomiSendRequest {
    const params = ["response_type=device_code", `client_id=${encodeURIComponent(clientId)}`];

    if (scope) {
      params.push(`scope=${encodeURIComponent(scope)}`);
    }

    return {
      url: tokenUrl,
      method: "POST",
      contentType: "application/x-www-form-urlencoded",
      // As in buildAuthorizationCodeTokenRequest: passing Content-Type here as
      // well makes the runtime send it twice, and the form body is then not
      // parsed at all.
      headers: { Accept: "application/json" },
      body: params.join("&"),
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  // Step 2, sent over and over until someone approves the code.
  function buildDeviceTokenRequest(
    tokenUrl: string,
    clientId: string,
    deviceCode: string,
    grantType: string
  ): BoomiSendRequest {
    return {
      url: tokenUrl,
      method: "POST",
      contentType: "application/x-www-form-urlencoded",
      headers: { Accept: "application/json" },
      body: [
        `grant_type=${encodeURIComponent(grantType)}`,
        `client_id=${encodeURIComponent(clientId)}`,
        `code=${encodeURIComponent(deviceCode)}`
      ].join("&"),
      skipHttpError: true,
      outputBody: true,
      enableProxy
    };
  }

  function extractDeviceAuthorization(result: unknown): DeviceAuthorization {
    const record = readOAuthPayload(result);
    const deviceCode = record && typeof record.device_code === "string" ? record.device_code : "";
    const userCode = record && typeof record.user_code === "string" ? record.user_code : "";

    if (!deviceCode || !userCode) {
      throw new Error(describeOAuthPayloadError(record));
    }

    const rawInterval = record ? Number(record.interval) : NaN;
    // RFC 8628 counts the interval in seconds. A provider that sends
    // milliseconds instead would otherwise be polled a thousand times too
    // fast, which is exactly what earns a "slow_down".
    const intervalMs =
      !Number.isFinite(rawInterval) || rawInterval <= 0
        ? OAUTH_DEVICE_DEFAULT_INTERVAL_MS
        : rawInterval > 1000
          ? rawInterval
          : rawInterval * 1000;

    return {
      deviceCode,
      userCode,
      verificationUri:
        record && typeof record.verification_uri === "string" ? record.verification_uri : "",
      verificationUriComplete:
        record && typeof record.verification_uri_complete === "string"
          ? record.verification_uri_complete
          : "",
      intervalMs
    };
  }

  async function requestDeviceAuthorization(
    tokenUrl: string,
    clientId: string,
    scope: string
  ): Promise<DeviceAuthorization> {
    let result: unknown;
    try {
      result = await executeBoomiRequestLogged(
        "connector-login.device_code",
        buildDeviceCodeRequest(tokenUrl, clientId, scope),
        "Requesting a login code..."
      );
    } catch (error: unknown) {
      // A provider with device flow switched off answers 4xx here rather
      // than with a code, and the reason is in the body — worth surfacing
      // verbatim, since "enable the device flow on the connected app" is
      // exactly what it usually says.
      const payload = readOAuthErrorPayload(error);

      throw payload ? new Error(describeOAuthPayloadError(payload)) : error;
    }

    return extractDeviceAuthorization(result);
  }

  // Polls the token endpoint until the user approves the code, the provider
  // gives up on it, or `isCancelled` goes true. Individual ticks are not
  // logged: at one every few seconds for up to fifteen minutes they would bury
  // everything else, so only the outcome is.
  function pollDeviceAccessToken(
    tokenUrl: string,
    clientId: string,
    device: DeviceAuthorization,
    isCancelled: () => boolean
  ): Promise<unknown> {
    const deadline = Date.now() + OAUTH_DEVICE_TIMEOUT_MS;
    let intervalMs = device.intervalMs;
    let grantIndex = 0;

    async function waitAndRetry(): Promise<unknown> {
      await new Promise<void>((resolve) => {
        window.setTimeout(resolve, intervalMs);
      });
      return attempt();
    }

    async function attempt(): Promise<unknown> {
      if (isCancelled()) {
        throw new SilentAbort();
      }

      if (Date.now() > deadline) {
        throw new Error("Timed out waiting for the login to be approved.");
      }

      const request = buildDeviceTokenRequest(tokenUrl, clientId, device.deviceCode, OAUTH_DEVICE_GRANT_TYPES[grantIndex]);
      let result: unknown;
      try {
        result = await executeBoomiRequest(request, "");
      } catch (error: unknown) {
        const payload = readOAuthErrorPayload(error);

        // Anything the provider did not phrase as an OAuth error is a real
        // transport failure, not a pending approval — it must not be
        // swallowed into another five-second wait.
        if (!payload) {
          throw error;
        }

        result = payload;
      }

      // Cancelling during the request in flight, rather than during the
      // wait between two of them.
      if (isCancelled()) {
        throw new SilentAbort();
      }

      const code = readOAuthErrorCode(readOAuthPayload(result));

      if (!code) {
        // A token, or a body extractAccessToken will reject on its own.
        return result;
      }

      if (code === "authorization_pending") {
        return waitAndRetry();
      }

      if (code === "slow_down") {
        intervalMs += OAUTH_DEVICE_BACKOFF_MS;
        return waitAndRetry();
      }

      if (code === "unsupported_grant_type" && grantIndex + 1 < OAUTH_DEVICE_GRANT_TYPES.length) {
        // The other spelling of the same grant. Retried at once rather
        // than after a wait: nothing was pending, the name was just wrong.
        grantIndex += 1;
        return attempt();
      }

      throw new Error(describeOAuthPayloadError(readOAuthPayload(result)));
    }

    return attempt();
  }

  // True when a Boomi request failed because the target component no longer
  // exists. The runtime wraps every non-2xx in a DownstreamFailure (statusCode
  // + message), so check both the status and the "not found" wording — Boomi
  // answers a GET for a deleted component with 400 "... is not found.", not 404.
  function isComponentNotFoundError(error: unknown): boolean {
    const failure = (error as { downstreamFailure?: DownstreamFailure } | null)?.downstreamFailure;
    if (failure && (failure.statusCode === 400 || failure.statusCode === 404)) {
      return true;
    }
    const message = (failure && failure.message) || (error instanceof Error ? error.message : String(error));
    return /not found/i.test(message);
  }

  // The Component object has no delete operation — ComponentMetadata is where
  // deletion lives, keyed by componentId. It removes only this component:
  // anything it depends on, or depends on it, is left alone.
  function buildComponentDeleteRequest(componentId: string): BoomiSendRequest {
    return {
      url: `${getBoomiComponentMetadataUrl()}/${encodeURIComponent(componentId)}`,
      method: "DELETE",
      headers: getBoomiDefaultHeaders("application/json"),
      skipHttpError: true,
      outputBody: true
    };
  }

  // Every package built from one component. DELETE is keyed by packageId, so
  // removing a process's packages starts here.
  function buildPackagedComponentQueryRequest(componentId: string): BoomiSendRequest {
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
  function buildPackagedComponentDeleteRequest(packageId: string): BoomiSendRequest {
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
  function buildDeploymentQueryByComponentRequest(componentId: string): BoomiSendRequest {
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
  function buildDeployedPackageDeleteRequest(deploymentId: string): BoomiSendRequest {
    return {
      url: `${getBoomiDeployedPackageUrl()}/${encodeURIComponent(deploymentId)}`,
      method: "DELETE",
      headers: getBoomiDefaultHeaders("application/json"),
      skipHttpError: true,
      outputBody: true
    };
  }

  // Pulls one string property off every entry of a QueryResult.
  function collectQueryResultValues(source: unknown, property: string): string[] {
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

  // Finds every currently-deployed webservice (API Service) component — the
  // candidates for "which webservice owns the account's API routes".
  function buildDeploymentQueryRequest(): BoomiSendRequest {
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
  function buildWebserviceMetadataQueryRequest(): BoomiSendRequest {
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

  // Pulls the componentId out of every ComponentMetadata query hit, so the
  // bulk urlPath scan (findWebserviceComponentIdViaBulk) can identify the API
  // Service among webservices that may never have been deployed. Boomi returns
  // one row per VERSION, each stamped with that version's deleted flag — so a
  // fully deleted component still passes the query's deleted=false filter on
  // its old versions. Keep only each component's newest (highest version) row
  // and drop it when that row is deleted, which both dedupes the bulk request
  // and keeps tombstones out of discovery.
  function collectWebserviceMetadataIds(source: unknown): string[] {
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
  function collectDeployedWebservices(source: unknown): DeployedWebservice[] {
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

  // Bulk GET returns an XML BulkResult with one <bns:response> per requested
  // id — used to scan many webservice components at once for the one whose
  // urlPath matches this account, without fetching each individually. The
  // request body is JSON, but the endpoint only supports XML responses —
  // Accept: application/json gets a 406 "Invalid media type" back.
  function buildComponentBulkGetRequest(componentIds: string[]): BoomiSendRequest {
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

  // An API Service whose urlPath is the account id, with what decides between
  // two of them: how many routes it has and when it was created.
  interface ApiServiceCandidate {
    componentId: string;
    routeCount: number;
    createdDate: string;
  }

  // Thrown only when Boomi answered and no API Service exists, which is the
  // one case where creating a new one is right. Any other failure (a timeout,
  // a refused request) must not lead to a duplicate.
  class ApiGatewayNotFoundError extends Error {}

  // The real API Service is the one carrying the routes. A second one with the
  // same urlPath (e.g. an empty duplicate) must never win just by being listed
  // first; with equal routes the older one is kept.
  function pickApiServiceCandidate(candidates: ApiServiceCandidate[]): string | null {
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
  function collectApiServiceCandidates(bulkResultXml: string, accountId: string): ApiServiceCandidate[] {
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
  function collectApiRoutes(webserviceComponentXml: string): ApiRoute[] {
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

  function chunkArray<T>(items: T[], size: number): T[][] {
    const chunks: T[][] = [];
    for (let index = 0; index < items.length; index += size) {
      chunks.push(items.slice(index, index + size));
    }
    return chunks;
  }

  // Bulk GET is capped at BOOMI_BULK_MAX_ITEMS ids per call, so the
  // webservice ids are read a batch at a time. Every batch is read, so a
  // duplicate API Service in an earlier batch cannot hide the real one.
  async function findWebserviceComponentIdViaBulk(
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

  // Confirms the cached API Service component still exists in Boomi. A cached
  // id can go stale when the API Service is deleted from the account while this
  // page keeps it in memory; using it would die later with "component not
  // found". A live component resolves the cached gateway; a deleted one clears
  // the cache and resolves null so the caller re-discovers/recreates it.
  // Non-"not found" failures (network, auth) are rethrown unchanged.
  async function validateCachedApiGateway(stepPrefix: string, pendingMessage: string): Promise<ApiGateway | null> {
    if (!currentApiGateway) {
      return null;
    }

    const cached = currentApiGateway;

    let body: unknown;
    try {
      body = await executeBoomiRequestLogged(
        `${stepPrefix}.gateway-validate`,
        buildComponentGetRequest(cached.componentId),
        pendingMessage
      );
    } catch (error: unknown) {
      if (isComponentNotFoundError(error)) {
        logInfo("api-gateway.cache-stale", {
          componentId: cached.componentId,
          reason: "component no longer exists"
        });
        currentApiGateway = null;
        return null;
      }
      throw error;
    }

    // A soft-deleted component still answers GET with 200 (marked
    // deleted="true" and an empty <restApi/>), so HTTP success alone does
    // not prove the cached gateway is alive — the tombstone must be
    // treated as stale too, or its empty route list breaks discovery.
    if (typeof body === "string" && /deleted="true"/i.test(body)) {
      logInfo("api-gateway.cache-stale", {
        componentId: cached.componentId,
        reason: "component is soft-deleted"
      });
      currentApiGateway = null;
      return null;
    }
    return cached;
  }

  // Which API Service component belongs to this account: the one whose
  // <webservice urlPath> is the account id. Cached, since it is account-level
  // and the discovery costs several calls — but the cache is validated before
  // use (a deleted API Service would otherwise fail downstream). Discovery
  // prefers deployed webservices (Deployment/query also names the environment);
  // when none are deployed it falls back to ComponentMetadata/query so an
  // existing-but-undeployed API Service is reused instead of duplicated.
  async function findApiGateway(stepPrefix: string, pendingMessage: string): Promise<ApiGateway> {
    if (currentApiGateway) {
      const valid = await validateCachedApiGateway(stepPrefix, pendingMessage);
      return valid ? valid : findApiGateway(stepPrefix, pendingMessage);
    }

    const accountId = getBoomiAccountId();

    const adoptGateway = (componentId: string, environmentId: string): ApiGateway => {
      const gateway: ApiGateway = { componentId, environmentId };

      logInfo("api-gateway.found", {
        accountId,
        componentId: gateway.componentId,
        environmentId: gateway.environmentId
      });
      currentApiGateway = gateway;

      return gateway;
    };

    // A failed query (throttled, timed out, refused) answers with an error
    // body, which reads exactly like "no results". Only a real QueryResult
    // may count as "none", or a hiccup ends in a duplicate API Service.
    const requireQueryResult = (value: unknown, what: string): unknown => {
      const parsed = deepParse(value);
      const record = parsed && typeof parsed === "object" ? (parsed as { result?: unknown; numberOfResults?: unknown }) : null;
      if (!record || (!Array.isArray(record.result) && typeof record.numberOfResults !== "number")) {
        throw new Error(`${what} did not return a query result.`);
      }
      return parsed;
    };

    const queryResult: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.deployment-query`,
      buildDeploymentQueryRequest(),
      pendingMessage
    );
    const deployed = collectDeployedWebservices(requireQueryResult(queryResult, "Deployment query"));

    if (deployed.length) {
      try {
        const componentId = await findWebserviceComponentIdViaBulk(
          deployed.map((entry) => entry.componentId),
          accountId,
          stepPrefix,
          pendingMessage
        );
        const match = deployed.find((entry) => entry.componentId === componentId);
        return adoptGateway(componentId, match ? match.environmentId : "");
      } catch (error: unknown) {
        // The deployed webservices are other APIs; ours may exist undeployed.
        if (!(error instanceof ApiGatewayNotFoundError)) {
          throw error;
        }
      }
    }

    // Nothing of ours deployed — look for an undeployed webservice instead of
    // concluding there is no API Service (which would create a duplicate).
    const metadataResult: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.metadata-query`,
      buildWebserviceMetadataQueryRequest(),
      pendingMessage
    );
    const ids = collectWebserviceMetadataIds(requireQueryResult(metadataResult, "Component metadata query"));

    if (!ids.length) {
      throw new ApiGatewayNotFoundError("No webservice components found.");
    }

    const componentId = await findWebserviceComponentIdViaBulk(ids, accountId, stepPrefix, pendingMessage);
    return adoptGateway(componentId, currentEnvironment ? currentEnvironment.id : "");
  }

  // The single API Service every provider shares. Its urlPath is the
  // account id, so the base URL is /ws/rest/<accountId> and each provider's
  // routes hang under it; named after the account so there is exactly one.
  function getBoomiApiServiceName(): string {
    return `API Service ${getBoomiAccountId()}`;
  }

  function getBoomiApiServicesFolderName(): string {
    return "API Services";
  }

  // A brand-new, route-less API Service (webservice) component. Routes are
  // added afterwards by buildAddApiRouteXml as providers publish endpoints, so
  // this starts as an empty <restApi> the providers all reuse. <metaInfo>
  // carries the Published API Title / Version Number: both are required, and
  // without them the gateway deploys the service but serves none of it (404).
  function buildApiServiceWebserviceXml(
    name: string,
    folderId: string,
    folderName: string,
    folderFullPath: string,
    urlPath: string
  ): string {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="webservice">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <webservice xmlns="" urlPath="${urlPath}">
            <restApi/>
            <metaInfo contactEmail="" contactName="" contactUrl="" licenseName="" licenseUrl="" title="${name}" version="1.0">
                <description/>
                <termsOfService/>
            </metaInfo>
        </webservice>
    </bns:object>
</bns:Component>`;
  }

  // Query-then-create a folder: returns the existing folder's id when present
  // (ignoring soft-deleted tombstones, which cannot hold new components), else
  // creates it and returns the new id. Same pattern as the create-template
  // folder logic, factored so both the root and the API Services folder reuse it.
  async function ensureFolder(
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

  // The one "API Services" folder under the account-id root, created on first
  // use. Every provider's processes/connections and the single API Service all
  // live under it, so the account stays tidy instead of one folder per provider.
  async function ensureApiServicesFolder(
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

  // findApiGateway only ever FINDS the account's API Service; on a brand-new
  // account there is none to find, so the first connection could never be
  // created. ensureApiGateway reuses the existing one when present and only
  // creates the single shared "API Service [accountId]" (inside the single
  // "API Services" folder) when discovery comes up empty — that is what keeps
  // every provider on one API Service, adding routes instead of new services.
  async function ensureApiGateway(stepPrefix: string, pendingMessage: string): Promise<ApiGateway> {
    if (currentApiGateway) {
      // The cache can point at a deleted API Service (this returns it directly,
      // bypassing findApiGateway's validation), so confirm it still exists. A
      // stale id is cleared and ensureApiGateway re-runs: discovery finds no
      // gateway and the shared service is recreated instead of failing later.
      const valid = await validateCachedApiGateway(stepPrefix, pendingMessage);
      return valid ? valid : ensureApiGateway(stepPrefix, pendingMessage);
    }

    const accountId = getBoomiAccountId();

    try {
      return await findApiGateway(stepPrefix, pendingMessage);
    } catch (discoveryError: unknown) {
      // Only a confirmed "there is none" may create one; any other failure is
      // passed on, since creating then would duplicate the existing service.
      if (!(discoveryError instanceof ApiGatewayNotFoundError)) {
        throw discoveryError;
      }
      logInfo("api-gateway.not_found_creating", {
        accountId,
        reason: discoveryError instanceof Error ? discoveryError.message : String(discoveryError)
      });

      const folder = await ensureApiServicesFolder(stepPrefix, pendingMessage);
      const webserviceXml = buildApiServiceWebserviceXml(
        getBoomiApiServiceName(),
        folder.folderId,
        folder.folderName,
        folder.folderFullPath,
        accountId
      );

      const createResult: unknown = await executeBoomiRequestLogged(
        `${stepPrefix}.api-service-create`,
        buildComponentCreateRequest(webserviceXml),
        pendingMessage
      );
      if (typeof createResult !== "string") {
        throw new Error("Unexpected API Service create response format.");
      }

      const componentId = extractComponentId(createResult);
      const environmentId = currentEnvironment ? currentEnvironment.id : "";

      logInfo("api-gateway.created", {
        accountId,
        componentId,
        environmentId,
        folderFullPath: folder.folderFullPath
      });

      const gateway: ApiGateway = { componentId, environmentId };
      currentApiGateway = gateway;

      // Deploy the new API Service so its base URL answers. Without a
      // deployment the runtime publishes nothing, exactly the
      // disappear-on-reload the license failure caused. A deploy failure
      // here is non-fatal: the route is added next and the copy-connector
      // stage redeploys and reports any failure in yellow.
      if (environmentId) {
        try {
          await packageAndDeployComponent(
            `${stepPrefix}.api-service`,
            componentId,
            environmentId,
            "Deploying API Service via API",
            pendingMessage
          );
          return gateway;
        } catch (deployError: unknown) {
          logError("api-gateway.initial_deploy_failed", {
            componentId,
            message: deployError instanceof Error ? deployError.message : String(deployError)
          });
          return gateway;
        }
      }

      return gateway;
    }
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
  function buildAddApiRouteXml(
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
  function ensureApiServiceMetaInfo(doc: Document): void {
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

  // Each saved edit increments the component's version, so comparing versions
  // says whether Boomi stored an update at all.
  function getComponentVersion(xmlText: string): string {
    const doc = parseXmlDocument(xmlText);
    return doc.documentElement ? doc.documentElement.getAttribute("version") || "" : "";
  }

  // Renames one route's urlPath in place: same process, same overrides, same
  // position in the list — only the path segment changes.
  function buildRenameApiRouteXml(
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

  // Drops every <route> pointing at this process, which is what actually
  // retires the endpoint — the gateway then has to be redeployed for it to
  // disappear from the live API.
  function buildRemoveApiRoutesXml(
    webserviceComponentXml: string,
    processIds: string[]
  ): { xml: string; removedUrlPaths: string[] } {
    const doc = parseXmlDocument(webserviceComponentXml);
    const restApiEl = findElementByLocalNames(doc, ["restApi"]);

    if (!restApiEl) {
      throw new Error("restApi element not found in webservice component XML.");
    }

    const wanted = new Set(processIds);
    const removedUrlPaths: string[] = [];

    collectElementsByLocalName(restApiEl, "route").forEach((routeEl) => {
      const routeProcessId = routeEl.getAttribute("processId") || "";

      if (!wanted.has(routeProcessId)) {
        return;
      }

      const overridesEl = findElementByLocalNames(routeEl, ["overrides"]);
      removedUrlPaths.push(overridesEl ? overridesEl.getAttribute("urlPath") || "" : "");

      if (routeEl.parentNode) {
        routeEl.parentNode.removeChild(routeEl);
      }
    });

    ensureApiServiceMetaInfo(doc);

    const xml = serializeXmlNode(doc);

    // Guarantee locally that the payload really lost the routes, so a failure
    // downstream can only mean Boomi did not store what was sent.
    if (collectApiRoutes(xml).some((route) => wanted.has(route.processId))) {
      throw new Error(`Removing routes for ${processIds.join(", ")} did not survive serialization.`);
    }

    return { xml, removedUrlPaths };
  }

  // Boomi refuses to save the API Service component while any route points at
  // a process that no longer exists, so one stale route blocks every later
  // edit — including removing a different route entirely.
  async function findStaleRoutes(routes: ApiRoute[], stepPrefix: string, pendingMessage: string): Promise<ApiRoute[]> {
    const processIds = Array.from(new Set(routes.map((route) => route.processId)));

    if (!processIds.length) {
      return [];
    }

    const items: XeroProcessItem[] = await loadProcessesByIds(processIds, stepPrefix, pendingMessage);
    const alive = new Set(items.map((item) => item.id));
    return routes.filter((route) => !alive.has(route.processId));
  }

  // Drops one <bns:encryptedValue> flag by the path it describes.
  function removeEncryptedValueEntry(doc: Document, path: string): void {
    if (!path) {
      return;
    }

    collectElementsByLocalName(doc, "encryptedvalue").forEach((element) => {
      if ((element.getAttribute("path") || "").trim() !== path) {
        return;
      }

      if (element.parentNode) {
        element.parentNode.removeChild(element);
      }
    });
  }

  // Boomi never returns a saved secret, so the form shows it blank after an
  // Update and Validate Credentials would have nothing to check. Secrets typed
  // on this page are kept in memory only (never stored), keyed by client ID.
  const typedClientSecrets = new Map<string, string>();

  function rememberTypedClientSecret(fields: OAuthField[]): void {
    const clientId = findConnectorValue(fields, "credentials", "clientId");
    const clientSecret = findConnectorValue(fields, "credentials", "clientSecret");
    if (clientId && clientSecret) {
      typedClientSecrets.set(clientId, clientSecret);
    }
  }

  // Writes each field back to the element and attribute it came from, so the
  // update covers exactly what the form showed.
  function buildUpdatedConnectionXml(xmlText: string, fields: OAuthField[]): string {
    rememberTypedClientSecret(fields);
    const doc = parseXmlDocument(xmlText);

    const httpSettings = findElementByLocalNames(doc, ["HttpSettings"]);
    if (!httpSettings) {
      throw new Error("HttpSettings not found in connection XML.");
    }

    const oauth2Settings = findElementByLocalNames(httpSettings, ["OAuth2Settings"]);

    fields.forEach((field) => {
      if (field.source === "httpSettings") {
        httpSettings.setAttribute(field.attribute, field.value);
        return;
      }

      // The token comes only from Generate in Boomi. The page's accessToken
      // box holds a token pasted for the direct test, which must never
      // overwrite the generated one; omitted, Boomi keeps what it has.
      if (field.source === "credentials" && field.attribute === "accessToken") {
        const credentialsEl = oauth2Settings ? findElementByLocalNames(oauth2Settings, ["credentials"]) : null;
        if (credentialsEl) {
          credentialsEl.removeAttribute("accessToken");
        }
        return;
      }

      if (!oauth2Settings) {
        return;
      }

      const element = getFirstChildByLocalName(oauth2Settings, field.source);
      if (!element) {
        return;
      }

      if (!field.attribute) {
        element.textContent = field.value;
        return;
      }

      if (field.source === "credentials" && ENCRYPTED_CREDENTIAL_ATTRIBUTES.has(field.attribute)) {
        const storedValue = element.getAttribute(field.attribute) || "";

        // Blank means "nothing was typed here", never "clear the secret". A
        // copied connection renders these fields empty (extractOAuthFieldsForCopy),
        // so without this an Update before Login would send accessToken=""
        // and wipe the stored credential.
        if (field.value === storedValue || !field.value) {
          // Untouched in the form — drop it so Boomi leaves the existing
          // encrypted credential alone instead of re-encrypting it.
          element.removeAttribute(field.attribute);
          return;
        }

        // Being replaced: the matching <bns:encryptedValue isSet="true"> still
        // claims the stored ciphertext stands, so it goes with the old value.
        // Left in place, the new plaintext is not taken as the new secret.
        removeEncryptedValueEntry(doc, ENCRYPTED_CREDENTIAL_PATHS[field.attribute]);
      }

      element.setAttribute(field.attribute, field.value);
    });

    return new XMLSerializer().serializeToString(doc);
  }

  function collectXeroProcessItems(source: unknown, found?: Map<string, XeroProcessItem>): XeroProcessItem[] {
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

  function serializeXmlNode(node: Node): string {
    return new XMLSerializer().serializeToString(node);
  }

  function parseXmlDocument(xmlText: string): Document {
    const doc = new DOMParser().parseFromString(xmlText, "application/xml");
    const parserError = doc.getElementsByTagName("parsererror")[0];

    if (parserError) {
      throw new Error("Failed to parse XML response.");
    }

    return doc;
  }

  function findElementByLocalNames(root: Document | Element, localNames: string[]): Element | null {
    const wanted = localNames.map((name) => name.toLowerCase());
    const elements = root.getElementsByTagName("*");

    for (let index = 0; index < elements.length; index += 1) {
      const element = elements[index];
      const localName = (element.localName || element.tagName || "").toLowerCase();
      if (wanted.indexOf(localName) >= 0) {
        return element;
      }
    }

    return null;
  }

  function collectElementsByLocalName(root: Document | Element, localName: string): Element[] {
    const wanted = localName.toLowerCase();
    const elements = root.getElementsByTagName("*");
    const matches: Element[] = [];

    for (let index = 0; index < elements.length; index += 1) {
      const element = elements[index];
      if ((element.localName || element.tagName || "").toLowerCase() === wanted) {
        matches.push(element);
      }
    }

    return matches;
  }

  function getElementAttributes(element: Element): Record<string, string> {
    const attributes: Record<string, string> = {};

    for (let index = 0; index < element.attributes.length; index += 1) {
      const attribute = element.attributes.item(index);
      if (attribute) {
        attributes[attribute.name] = attribute.value;
      }
    }

    return attributes;
  }

  function getFirstChildByLocalName(parent: Element, localName: string): Element | null {
    const wanted = localName.toLowerCase();
    const children = parent.getElementsByTagName("*");

    for (let index = 0; index < children.length; index += 1) {
      const child = children[index];
      const childName = (child.localName || child.tagName || "").toLowerCase();
      if (childName === wanted) {
        return child;
      }
    }

    return null;
  }

  function extractConnectionId(xmlText: string): string {
    const doc = parseXmlDocument(xmlText);
    const connectorActions = doc.getElementsByTagName("*");
    let connectionId: string | null = null;

    for (let index = 0; index < connectorActions.length; index += 1) {
      const element = connectorActions[index];
      const localName = (element.localName || element.tagName || "").toLowerCase();
      if (localName !== "connectoraction") {
        continue;
      }

      connectionId = element.getAttribute("connectionId");
      if (connectionId) {
        break;
      }
    }

    if (!connectionId) {
      throw new Error("Connection ID not found in component XML.");
    }

    return connectionId;
  }

  // The process's Custom Scripting step embeds its Groovy source as decoded
  // element text (XML entities like &gt; are unescaped by the parser), e.g.
  // <dataprocessscript><script>...</script></dataprocessscript>.
  function extractProcessScriptText(processXml: string): string {
    const doc = parseXmlDocument(processXml);
    const scriptEl = findElementByLocalNames(doc, ["script"]);
    return scriptEl ? scriptEl.textContent || "" : "";
  }

  // Scans a process's Groovy script for
  // props.getProperty("document.dynamic.userdefined.inheader_X-WSS-<Name>", ...)
  // reads (and its lowercase/unprefixed fallback variants) and returns the
  // distinct header names it depends on, e.g. ["fileName", "id"]. This is how
  // the Test Upload File fields are discovered instead of hardcoded.
  function extractDynamicHeaderNames(scriptText: string): string[] {
    const pattern = /X-WSS-([A-Za-z][A-Za-z0-9]*)/g;
    const byLowerKey = new Map<string, string>();
    let match: RegExpExecArray | null;

    while ((match = pattern.exec(scriptText)) !== null) {
      const name = match[1];
      const lowerKey = name.toLowerCase();
      const existing = byLowerKey.get(lowerKey);

      // Prefer a mixed-case spelling ("fileName") over an all-lowercase
      // fallback variant ("filename") so the field label reads naturally.
      if (!existing || (existing === existing.toLowerCase() && name !== name.toLowerCase())) {
        byLowerKey.set(lowerKey, name);
      }
    }

    return Array.from(byLowerKey.values());
  }

  function extractAuthSettings(xmlText: string): Record<string, unknown> {
    const doc = parseXmlDocument(xmlText);
    const authSettings = findElementByLocalNames(doc, ["Auth2Settings", "OAuth2Settings", "AuthSettings"]);

    if (!authSettings) {
      throw new Error("Auth settings not found in connection XML.");
    }

    const credentials = findElementByLocalNames(authSettings, ["credentials"]);

    return {
      settingsElement: authSettings.localName || authSettings.tagName,
      attributes: getElementAttributes(authSettings),
      credentials: credentials ? serializeXmlNode(credentials) : null,
      xml: serializeXmlNode(authSettings)
    };
  }

  // Reads <bns:encryptedValues> and reports whether the accessToken and
  // clientSecret credentials are actually populated on the connection.
  function extractOAuthEncryptedStatus(xmlText: string): OAuthEncryptedStatus {
    const doc = parseXmlDocument(xmlText);
    const elements = doc.getElementsByTagName("*");
    let accessTokenIsSet = false;
    let clientSecretIsSet = false;

    for (let index = 0; index < elements.length; index += 1) {
      const element = elements[index];
      const localName = (element.localName || element.tagName || "").toLowerCase();
      if (localName !== "encryptedvalue") {
        continue;
      }

      const path = (element.getAttribute("path") || "").trim();
      const isSet = (element.getAttribute("isSet") || "").trim().toLowerCase() === "true";

      if (path === OAUTH_ACCESS_TOKEN_PATH) {
        accessTokenIsSet = isSet;
      } else if (path === OAUTH_CLIENT_SECRET_PATH) {
        clientSecretIsSet = isSet;
      }
    }

    return {
      accessTokenIsSet,
      clientSecretIsSet,
      isConfigured: accessTokenIsSet && clientSecretIsSet
    };
  }


  // Discovers the editable values in a connection: the connection url, every
  // attribute on <credentials>, both endpoint urls, and <scope>. Labels are the
  // XML's own names, so a connector with different attributes still renders.
  function extractOAuthFields(xmlText: string): OAuthField[] {
    const doc = parseXmlDocument(xmlText);
    const httpSettings = findElementByLocalNames(doc, ["HttpSettings"]);

    if (!httpSettings) {
      throw new Error("HttpSettings not found in connection XML.");
    }

    const oauth2Settings = findElementByLocalNames(httpSettings, ["OAuth2Settings"]);
    if (!oauth2Settings) {
      throw new Error("OAuth2Settings not found in connection XML.");
    }

    const fields: OAuthField[] = [];
    const url = httpSettings.getAttribute("url");

    if (url !== null) {
      fields.push({ source: "httpSettings", attribute: "url", label: "url", value: url });
    }

    const credentials = getFirstChildByLocalName(oauth2Settings, "credentials");
    if (credentials) {
      const present = new Set<string>();

      for (let index = 0; index < credentials.attributes.length; index += 1) {
        const attribute = credentials.attributes.item(index);
        if (!attribute) {
          continue;
        }

        present.add(attribute.name);
        fields.push({
          source: "credentials",
          attribute: attribute.name,
          label: attribute.name,
          value: attribute.value
        });
      }

      // A connection that has never been authorised carries no accessToken
      // attribute at all, and a copied one carries no clientSecret either —
      // the attribute only appears once a value has been stored. They still
      // need an empty field each, or there is nowhere to type a secret and
      // nowhere for Login to put the token it fetches.
      ENCRYPTED_CREDENTIAL_ATTRIBUTES.forEach((attribute) => {
        if (!present.has(attribute)) {
          fields.push({ source: "credentials", attribute, label: attribute, value: "" });
        }
      });
    }

    (["authorizationTokenEndpoint", "accessTokenEndpoint"] as const).forEach((name) => {
      const element = getFirstChildByLocalName(oauth2Settings, name);
      if (element) {
        fields.push({
          source: name,
          attribute: "url",
          label: name,
          value: element.getAttribute("url") || ""
        });
      }
    });

    const scopeEl = getFirstChildByLocalName(oauth2Settings, "scope");
    if (scopeEl) {
      fields.push({
        source: "scope",
        attribute: "",
        label: "scope",
        value: (scopeEl.textContent || "").trim()
      });
    }

    return fields;
  }

  function getApiServerUrl(spec: unknown): string {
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
  function findApiUrlForProcess(spec: unknown, processName: string): string {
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
  function collectProviderOperations(spec: unknown, tag: string): ApiOperation[] {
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

  function getSelectedProviderTag(): string {
    const option = providerSelect ? providerSelect.selectedOptions[0] : null;
    return option ? option.getAttribute("data-provider-tag") || "" : "";
  }

  // Which existing route the new one is cloned from. Normally the source
  // process's own route; a template process that is not itself routed falls
  // back to any route this provider already publishes, since the clone only
  // needs the provider's overrides shape.
  function getRouteTemplateProcessId(item: XeroProcessItem, context: ProviderContext): string {
    if (findRouteForProcess(item.id, context.routes)) {
      return item.id;
    }

    return context.routes.length ? context.routes[0].processId : item.id;
  }

  // A process whose name carries "template" in any casing is a source for new
  // connections rather than one of them.
  // "Salesforce Template Process 7" -> 7; the unnumbered original counts as 0.
  function templateNumber(processName: string): number {
    const match = /(\d+)\s*$/.exec(processName.trim());
    return match ? Number(match[1]) : 0;
  }

  function isTemplateProcess(processName: string): boolean {
    return processName.toLowerCase().indexOf("template") >= 0;
  }

  function findRouteForProcess(processId: string, routes: ApiRoute[]): ApiRoute | null {
    return routes.find((route) => route.processId === processId) || null;
  }

  // The process's current urlPath segment (e.g. "uploadFile"), taken from the
  // route that invokes it — used as the "Add API Endpoint" placeholder.
  function getOriginalUrlPathSegment(item: XeroProcessItem, context: ProviderContext): string {
    const route = findRouteForProcess(item.id, context.routes);

    if (route && route.urlPath) {
      return route.urlPath;
    }

    const operation = collectProviderOperations(openApiSpec, context.tag).find(
      (candidate) => candidate.summary.trim().toLowerCase() === item.name.trim().toLowerCase()
    );

    return operation ? operation.label : item.name;
  }

  // openapi.json publishes the path shape for a provider, so the URL for a
  // route the spec has not caught up with is that same shape with this route's
  // own urlPath swapped in.
  function buildApiPathForRoute(route: ApiRoute, tag: string): string {
    if (!route.urlPath) {
      return "";
    }

    const operations = collectProviderOperations(openApiSpec, tag);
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

  function buildApiUrlForRoute(route: ApiRoute, context: ProviderContext): string {
    const serverUrl = getApiServerUrl(openApiSpec);
    const path = buildApiPathForRoute(route, context.tag);

    return serverUrl && path ? `${serverUrl}${path}` : "";
  }

  // One API URL row per route, built from the routes themselves rather than
  // from openapi.json. The gateway is the authority on what a connection
  // answers on; the spec is a published snapshot that lags behind it, so a
  // route added by "Add API Endpoint" is missing from the spec until it is
  // regenerated.
  function buildRouteOperations(routes: ApiRoute[], tag: string): ApiOperation[] {
    return routes
      .filter((route) => route.urlPath)
      .map((route) => ({
        label: route.urlPath,
        path: buildApiPathForRoute(route, tag),
        summary: ""
      }));
  }

  // What Boomi actually said, so a failure can be reported in the UI instead
  // of only in the console.
  function describeBoomiError(error: unknown): string {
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

  function handleBoomiActionError(action: string, error: unknown): void {
    const typedError = error as {
      message?: string;
      stack?: string;
      downstreamFailure?: { statusCode?: number; message?: string };
    };

    logError("job.completed.error", {
      action,
      message: typedError && typedError.message ? typedError.message : String(error),
      stack: typedError && typedError.stack ? typedError.stack : null,
      downstreamFailure: typedError && typedError.downstreamFailure ? typedError.downstreamFailure : null
    });
    console.error(`[custom-ui-dev] ${action} error`, error);

    setStatus({
      stage: "error",
      message: `${action} failed. Check browser console for details.`
    });
  }

  // Inline SVG rather than an icon font: nothing to load, and stroke follows
  // the button's own colour so the danger variant stays red.
  const ICON_PATHS: Record<string, string> = {
    copy:
      '<rect x="6" y="6" width="9" height="11" rx="1.5"/><path d="M11.5 3.5H4A1.5 1.5 0 0 0 2.5 5v9"/>',
    trash: '<path d="M3 5h14M8 5V3h4v2M5 5l1 12h8l1-12M8 8v6M12 8v6"/>'
  };

  function buildIconButton(icon: string, label: string, className: string): HTMLButtonElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = className;
    // The label is the only text, so it has to reach assistive tech and the
    // tooltip rather than the page.
    button.title = label;
    button.setAttribute("aria-label", label);
    button.style.cssText = "display: inline-flex; align-items: center; justify-content: center; padding: 6px 8px;";
    button.innerHTML =
      `<svg width="18" height="18" viewBox="0 0 20 20" fill="none" stroke="currentColor" ` +
      `stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" ` +
      `focusable="false">${ICON_PATHS[icon]}</svg>`;

    return button;
  }

  // ── Load Connection: dates and the template a connection came from ──────

  const PROCESS_ORIGIN_PATTERN = /^(Created from template|Copied from): (.+) \(([^()\s]+)\)$/m;

  function formatProcessOrigin(mode: "create" | "copy", name: string, id: string): string {
    return `${mode === "create" ? "Created from template" : "Copied from"}: ${name} (${id})`;
  }

  // What the copy wrote in its description, if it was made by this app after
  // origins started being recorded.
  function readProcessOrigin(description: string): { template: boolean; name: string; id: string } | null {
    const match = PROCESS_ORIGIN_PATTERN.exec(description || "");
    return match ? { template: match[1] === "Created from template", name: match[2], id: match[3] } : null;
  }

  function processLatestTime(item: { createdDate?: string; modifiedDate?: string }): number {
    return Math.max(parseBoomiTime(item.createdDate || ""), parseBoomiTime(item.modifiedDate || ""));
  }

  function describeProcessDates(item: { createdDate?: string; modifiedDate?: string }): string {
    return describeTemplateDates({
      componentId: "",
      name: "",
      folderId: "",
      createdDate: item.createdDate || "",
      modifiedDate: item.modifiedDate || ""
    });
  }

  function buildProcessMetadataByIdsRequest(componentIds: string[]): BoomiSendRequest {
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

  // Created/updated dates for the listed processes, set on the items in
  // place. A failure only costs the dates, never the list.
  async function attachProcessDates(items: XeroProcessItem[], pendingMessage: string): Promise<void> {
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

  // The parts of a bulk-got component Load Connection needs: its description
  // and the operations its shapes use.
  function collectBulkComponentDetails(bulkResultXml: string): Map<string, { description: string; operationIds: Set<string> }> {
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

  async function bulkGetComponentDetails(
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

  // Templates' operations, fetched once per Load Connection (the first time
  // a row's "find template" is clicked) and reused for every other row.
  let templateOperationsCache: Promise<Array<{ name: string; operationIds: Set<string> }>> | null = null;

  function loadTemplateOperations(pendingMessage: string): Promise<Array<{ name: string; operationIds: Set<string> }>> {
    if (!templateOperationsCache) {
      templateOperationsCache = (async () => {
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
      templateOperationsCache.catch(() => {
        templateOperationsCache = null;
      });
    }
    return templateOperationsCache;
  }

  // Which template one connection came from, asked for by its row's button.
  // First what the copy wrote in its description (one request); for
  // connections made before that, the template whose operations the copy
  // still uses (Create Connection copies the process but keeps the
  // template's own operation components).
  async function findConnectionOrigin(item: XeroProcessItem): Promise<string> {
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

  // The small "find template" link at the end of a row's details. It sits
  // inside the row's button, so it is a span and stops the click from
  // opening the connection.
  function buildFindTemplateLink(item: XeroProcessItem): HTMLElement {
    const link = document.createElement("span");
    link.className = "find-template-link";
    link.setAttribute("role", "button");
    link.tabIndex = 0;
    link.textContent = "find template";
    link.title = "Look up which template this connection was created from";
    let busy = false;
    const run = (event: Event): void => {
      event.preventDefault();
      event.stopPropagation();
      if (busy) {
        return;
      }
      busy = true;
      link.textContent = "finding…";
      void (async () => {
        try {
          const text = await findConnectionOrigin(item);
          const result = document.createElement("span");
          result.textContent = text;
          link.replaceWith(result);
          setStatus("Ready.");
        } catch (error: unknown) {
          logError("load-processes.origin_failed", { message: error instanceof Error ? error.message : String(error) });
          link.textContent = "find template (failed, try again)";
          busy = false;
          setStatus("Could not find the template. Check browser console for details.");
        }
      })();
    };
    link.addEventListener("click", run);
    link.addEventListener("keydown", (event: KeyboardEvent) => {
      if (event.key === "Enter" || event.key === " ") {
        run(event);
      }
    });
    return link;
  }

  function renderXeroProcessList(items: XeroProcessItem[]): void {
    if (!xeroResultsEl || !xeroResultsListEl) {
      return;
    }

    xeroResultsListEl.innerHTML = "";
    xeroResultsEl.style.display = "block";

    if (!items.length) {
      const emptyState = document.createElement("div");
      emptyState.textContent = "No matching processes found.";
      xeroResultsListEl.appendChild(emptyState);
      return;
    }

    const context: ProviderContext = {
      tag: getSelectedProviderTag(),
      label: getSelectedProvider(),
      routes: currentApiRoutes
    };

    const deleteButtons: Array<{ item: XeroProcessItem; button: HTMLButtonElement; spinner: HTMLElement }> = [];
    const deploymentBadges: Array<{ item: XeroProcessItem; badge: HTMLElement; setDeployed?: (deployed: boolean | null) => void }> = [];

    // A new list: template operations are fetched again if asked for.
    templateOperationsCache = null;

    items
      .slice()
      // Newest first: by the later of created/updated, then by name.
      .sort((left, right) => processLatestTime(right) - processLatestTime(left) || left.name.localeCompare(right.name))
      .forEach((item) => {
        const itemWrapper = document.createElement("div");
        itemWrapper.className = "xero-result-item";

        const row = document.createElement("div");
        row.className = "xero-result-row";

        const button = document.createElement("button");
        button.type = "button";
        button.className = "xero-result-btn";
        // Sized to its own content so the action icons sit beside the name
        // instead of being pushed to the far edge. Overrides the stylesheet's
        // flex: 1 and width: 100% for this row.
        button.style.flex = "0 1 auto";
        button.style.width = "auto";

        const nameEl = document.createElement("span");
        nameEl.className = "xero-result-btn__name";
        nameEl.textContent = item.name;

        const metaEl = document.createElement("span");
        metaEl.className = "xero-result-btn__meta";
        const route = findRouteForProcess(item.id, context.routes);
        const apiUrl =
          (route ? buildApiUrlForRoute(route, context) : "") || findApiUrlForProcess(openApiSpec, item.name);
        metaEl.textContent = apiUrl || "No API path published for this process.";

        // "Created … · Updated … · find template"; the template is looked
        // up only when that link is clicked.
        const detailsEl = document.createElement("span");
        detailsEl.className = "xero-result-btn__meta";
        const datesText = describeProcessDates(item);
        if (datesText) {
          const datesEl = document.createElement("span");
          datesEl.textContent = `${datesText} · `;
          detailsEl.appendChild(datesEl);
        }
        detailsEl.appendChild(buildFindTemplateLink(item));

        button.appendChild(nameEl);
        button.appendChild(metaEl);
        button.appendChild(detailsEl);
        button.addEventListener("click", () => {
          loadXeroCredentials(item);
        });

        const copyPanel = buildCopyProcessControls(item, "copy", context);

        const copyBtn = buildIconButton(
          "copy",
          "Copy Process",
          "action-btn action-btn--small xero-result-row__copy-btn"
        );
        // Breathing room between the process name and the actions, on top of
        // the row's own gap between the two icons.
        copyBtn.style.marginLeft = "10px";
        copyBtn.addEventListener("click", (event) => {
          event.stopPropagation();
          copyPanel.style.display = copyPanel.style.display === "none" ? "block" : "none";
        });

        const deletePanel = buildDeleteConnectionControls(item, context);

        const deleteBtn = buildIconButton(
          "trash",
          "Delete Connection",
          "action-btn action-btn--danger action-btn--small xero-result-row__copy-btn"
        );
        // Greyed out until the usage check confirms it can go (see below).
        setDeleteConnectionAvailability(deleteBtn, false, "Checking whether this process is used...");
        deleteBtn.addEventListener("click", (event) => {
          event.stopPropagation();
          if (deleteBtn.disabled) {
            return;
          }
          deletePanel.style.display = deletePanel.style.display === "none" ? "block" : "none";
        });
        // Spins beside the icon while the usage check for this row runs.
        const usageSpinner = document.createElement("span");
        usageSpinner.className = "usage-spinner";
        usageSpinner.setAttribute("role", "status");
        usageSpinner.setAttribute("aria-label", "Checking whether this process can be deleted");
        deleteButtons.push({ item, button: deleteBtn, spinner: usageSpinner });

        const deploymentBadge = document.createElement("span");
        deploymentBadge.setAttribute("data-deployment-status", "");
        setDeploymentBadge(deploymentBadge, "checking");
        const deploymentToggle = buildDeploymentToggle(item, deploymentBadge);
        deploymentBadges.push({ item, badge: deploymentBadge, setDeployed: deploymentToggle.setDeployed });

        row.appendChild(button);
        row.appendChild(deploymentBadge);
        row.appendChild(deploymentToggle.button);
        row.appendChild(copyBtn);
        row.appendChild(deleteBtn);
        row.appendChild(usageSpinner);
        itemWrapper.appendChild(row);
        itemWrapper.appendChild(copyPanel);
        itemWrapper.appendChild(deletePanel);
        itemWrapper.appendChild(deploymentToggle.panel);

        xeroResultsListEl?.appendChild(itemWrapper);
      });

    checkDeleteConnectionAvailability(deleteButtons);
    checkDeploymentStatus(deploymentBadges);
  }

  // Process ids actively deployed to the current environment, one
  // DeployedPackage query for the whole list (paged with queryMore).
  async function loadDeployedProcessIds(): Promise<Set<string>> {
    const nested: Array<Record<string, unknown>> = [
      { argument: ["true"], operator: "EQUALS", property: "active" },
      { argument: ["process"], operator: "EQUALS", property: "componentType" }
    ];
    if (currentEnvironment) {
      nested.push({ argument: [currentEnvironment.id], operator: "EQUALS", property: "environmentId" });
    }
    const ids = new Set<string>();
    let result: unknown = await executeBoomiRequest(
      {
        url: `${getBoomiDeployedPackageUrl()}/query`,
        method: "POST",
        contentType: "application/json",
        headers: getBoomiDefaultHeaders("application/json"),
        body: JSON.stringify({ QueryFilter: { expression: { operator: "and", nestedExpression: nested } } }),
        skipHttpError: true,
        outputBody: true
      },
      ""
    );
    for (let page = 0; page < 20; page += 1) {
      const parsed = deepParse(result) as { result?: unknown; queryToken?: unknown } | null;
      if (!parsed || !Array.isArray(parsed.result)) {
        if (page === 0) {
          throw new Error("Unexpected DeployedPackage query response.");
        }
        break;
      }
      collectQueryResultValues(parsed, "componentId").forEach((id) => ids.add(id));
      if (typeof parsed.queryToken !== "string" || !parsed.queryToken) {
        break;
      }
      result = await executeBoomiRequest(
        {
          url: `${getBoomiDeployedPackageUrl()}/queryMore`,
          method: "POST",
          contentType: "text/plain",
          headers: getBoomiDefaultHeaders("application/json"),
          body: parsed.queryToken,
          skipHttpError: true,
          outputBody: true
        },
        ""
      );
    }
    return ids;
  }

  // "Deployed" / "Not deployed" beside each process name, so an endpoint that
  // would answer 404 (unknown operation) is visible before anyone tests it.
  function setDeploymentBadge(badge: HTMLElement, state: "checking" | "deployed" | "undeployed" | "unknown"): void {
    const styles: Record<typeof state, { text: string; color: string; background: string; title: string }> = {
      checking: { text: "Checking...", color: "#6b7885", background: "#eef1f4", title: "Checking the deployment" },
      deployed: {
        text: "Deployed",
        color: "#1e7e34",
        background: "#e6f4ea",
        title: "Deployed to this environment: the endpoint is live."
      },
      undeployed: {
        text: "Not deployed",
        color: "#a04400",
        background: "#fdf0e3",
        title:
          "Not deployed to this environment: the endpoint answers 404 (unknown operation). Deploy it in Boomi; it needs a free Standard connector license."
      },
      unknown: { text: "Status unknown", color: "#6b7885", background: "#eef1f4", title: "Could not read the deployments." }
    };
    const style = styles[state];
    badge.textContent = style.text;
    badge.title = style.title;
    badge.style.cssText =
      `flex-shrink: 0; align-self: center; margin-left: 10px; padding: 2px 8px; border-radius: 10px; font-size: 11px; ` +
      `font-weight: 600; white-space: nowrap; color: ${style.color}; background: ${style.background};`;
  }

  function checkDeploymentStatus(
    badges: Array<{ item: XeroProcessItem; badge: HTMLElement; setDeployed?: (deployed: boolean | null) => void }>
  ): void {
    if (!badges.length) {
      return;
    }
    void (async () => {
      try {
        const deployed = await loadDeployedProcessIds();
        logInfo("processes.deployment_status", { deployed: badges.filter(({ item }) => deployed.has(item.id)).map(({ item }) => item.name) });
        badges.forEach(({ item, badge, setDeployed }) => {
          setDeploymentBadge(badge, deployed.has(item.id) ? "deployed" : "undeployed");
          if (setDeployed) {
            setDeployed(deployed.has(item.id));
          }
        });
      } catch (error: unknown) {
        logError("processes.deployment_status_failed", { message: describeBoomiError(error) });
        badges.forEach(({ badge }) => setDeploymentBadge(badge, "unknown"));
      }
    })();
  }

  // ---- Undeploy / Deploy without deleting anything ----
  // A deployed connection holds a Standard connector license. Undeploying takes
  // its endpoint offline and gives the license back (DELETE DeployedPackage);
  // the process, its connection, token and API route all stay, so Deploy
  // brings it back as it was.

  // Active deployments of one process in the current environment.
  async function findActiveDeploymentIds(processId: string, stepLabel: string): Promise<string[]> {
    const nested: Array<Record<string, unknown>> = [
      { argument: ["true"], operator: "EQUALS", property: "active" },
      { argument: [processId], operator: "EQUALS", property: "componentId" }
    ];
    if (currentEnvironment) {
      nested.push({ argument: [currentEnvironment.id], operator: "EQUALS", property: "environmentId" });
    }
    const result: unknown = await executeBoomiRequestLogged(
      stepLabel,
      {
        url: `${getBoomiDeployedPackageUrl()}/query`,
        method: "POST",
        contentType: "application/json",
        headers: getBoomiDefaultHeaders("application/json"),
        body: JSON.stringify({ QueryFilter: { expression: { operator: "and", nestedExpression: nested } } }),
        skipHttpError: true,
        outputBody: true
      },
      ""
    );
    const parsed = deepParse(result);
    if (!parsed || !Array.isArray((parsed as { result?: unknown }).result)) {
      throw new Error("Unexpected DeployedPackage query response.");
    }
    return collectQueryResultValues(parsed, "deploymentId");
  }

  // Returns how many deployments were removed.
  async function undeployProcess(item: { id: string; name: string }): Promise<number> {
    const deploymentIds = await findActiveDeploymentIds(item.id, "undeploy.query");
    logInfo("undeploy.found", { processId: item.id, deploymentIds });
    await runSequentially(deploymentIds, async (deploymentId, index) => {
      const result: unknown = await executeBoomiRequestLogged(
        `undeploy.delete.${index + 1}-of-${deploymentIds.length}`,
        buildDeployedPackageDeleteRequest(deploymentId),
        `Undeploying "${item.name}"...`
      );
      const record = deepParse(result) as { message?: unknown; "@type"?: unknown } | null;
      if (record && record["@type"] === "Error") {
        throw new Error(typeof record.message === "string" ? record.message : "Boomi refused the undeploy.");
      }
    });
    const left = await findActiveDeploymentIds(item.id, "undeploy.verify");
    if (left.length) {
      throw new Error(`Boomi still lists ${left.length} deployment(s) of "${item.name}".`);
    }
    return deploymentIds.length;
  }

  // Packages the process's current version and deploys it to the current
  // environment. Boomi refuses when no connector license is free.
  async function deployProcess(item: { id: string; name: string }): Promise<DeployOutcome> {
    if (!currentEnvironment) {
      throw new Error("No environment is selected.");
    }
    const { deployResult } = await packageAndDeployComponent(
      "deploy-process",
      item.id,
      currentEnvironment.id,
      "Deployed from the custom UI",
      `Deploying "${item.name}"...`
    );
    const outcome = describeDeployOutcome(deployResult);
    if (!outcome.deployed) {
      return outcome;
    }
    // A route added since the API Service was last deployed (a new template)
    // only answers once the gateway is deployed again.
    const gateway = await ensureApiGateway("deploy-process", `Redeploying the API gateway...`);
    const { deployResult: gatewayResult } = await packageAndDeployComponent(
      "deploy-process.gateway",
      gateway.componentId,
      gateway.environmentId || currentEnvironment.id,
      "Redeploying API Service via API",
      "Redeploying the API gateway..."
    );
    const gatewayOutcome = describeDeployOutcome(gatewayResult);
    if (!gatewayOutcome.deployed) {
      return { deployed: false, message: `the process is deployed, but the API gateway redeploy was rejected${gatewayOutcome.message ? `: ${gatewayOutcome.message}` : ""}` };
    }
    return outcome;
  }

  function describeLicenses(licenses: { free: number; purchased: number; used: number } | null): string {
    return licenses ? `Standard connector licenses: ${licenses.used} of ${licenses.purchased} in use.` : "";
  }

  // Settings row: "Undeploy" while deployed (behind a confirm), "Deploy" while not.
  function buildDeploymentToggle(
    item: XeroProcessItem,
    badge: HTMLElement
  ): { button: HTMLButtonElement; panel: HTMLElement; setDeployed: (deployed: boolean | null) => void } {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "action-btn action-btn--small";
    button.style.marginLeft = "8px";
    button.style.display = "none";

    const panel = document.createElement("div");
    panel.className = "xero-copy-panel";
    panel.style.display = "none";
    const warning = document.createElement("div");
    warning.className = "xero-copy-panel__warning";
    warning.textContent =
      `Takes "${item.name}" offline (its endpoint stops answering) and frees its Standard connector license, unless another deployed connection shares the same template login. ` +
      "Nothing is deleted: the process, connection, token and API route stay, and Deploy brings it back.";
    const actions = document.createElement("div");
    actions.className = "xero-copy-panel__actions";
    const confirmBtn = document.createElement("button");
    confirmBtn.type = "button";
    confirmBtn.className = "action-btn action-btn--danger action-btn--small";
    confirmBtn.textContent = "Confirm Undeploy";
    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";
    actions.appendChild(confirmBtn);
    actions.appendChild(resultEl);
    panel.appendChild(warning);
    panel.appendChild(actions);

    let deployed: boolean | null = null;
    const setDeployed = (state: boolean | null): void => {
      deployed = state;
      button.style.display = state === null ? "none" : "inline-flex";
      button.textContent = state ? "Undeploy" : "Deploy";
      button.title = state
        ? "Take this endpoint offline and free its connector license"
        : "Deploy this process again (needs a free Standard connector license)";
      if (state !== null) {
        setDeploymentBadge(badge, state ? "deployed" : "undeployed");
      }
    };

    const runDeploy = (): void => {
      button.disabled = true;
      panel.style.display = "block";
      warning.style.display = "none";
      confirmBtn.style.display = "none";
      showPendingMessage(resultEl, `Deploying "${item.name}"...`);
      void (async () => {
        try {
          const outcome = await deployProcess(item);
          if (outcome.deployed) {
            setResultMessage(resultEl, true, `Deployed. The endpoint is live. ${describeLicenses(await getFreeStandardLicenses())}`);
            setDeployed(true);
          } else {
            setResultMessage(resultEl, "warning", `Not deployed${outcome.message ? `: ${outcome.message}` : "."}`);
            showLicenseFreeingList(resultEl, runDeploy);
          }
        } catch (error: unknown) {
          setResultMessage(resultEl, false, `Deploy failed — ${describeBoomiError(error)}`);
          handleBoomiActionError("Deploy", error);
        }
        setStatus("Ready.");
        button.disabled = false;
      })();
    };

    button.addEventListener("click", (event) => {
      event.stopPropagation();
      if (deployed === false) {
        runDeploy();
        return;
      }
      warning.style.display = "";
      confirmBtn.style.display = "";
      setResultMessage(resultEl, null);
      panel.style.display = panel.style.display === "none" ? "block" : "none";
    });

    confirmBtn.addEventListener("click", () => {
      confirmBtn.disabled = true;
      showPendingMessage(resultEl, `Undeploying "${item.name}"...`);
      void (async () => {
        try {
          const removed = await undeployProcess(item);
          const licenses = await getFreeStandardLicenses();
          setResultMessage(
            resultEl,
            true,
            removed ? `Undeployed. ${describeLicenses(licenses)}` : `It was not deployed here. ${describeLicenses(licenses)}`
          );
          setDeployed(false);
          confirmBtn.style.display = "none";
        } catch (error: unknown) {
          setResultMessage(resultEl, false, `Undeploy failed — ${describeBoomiError(error)}`);
          handleBoomiActionError("Undeploy", error);
        }
        setStatus("Ready.");
        confirmBtn.disabled = false;
      })();
    });

    return { button, panel, setDeployed };
  }

  // Shown under a "No free Standard connector license" message: what is
  // deployed in this environment, each with Undeploy (click twice to confirm),
  // so a license can be freed here. onFreed runs after a successful undeploy
  // (for example to retry what needed the license).
  function showLicenseFreeingList(anchor: HTMLElement, onFreed?: () => void): void {
    const host = anchor.parentElement;
    if (!host || !host.parentElement) {
      return;
    }
    const existing = host.parentElement.querySelector(":scope > .license-free-list");
    if (existing) {
      existing.remove();
    }
    const box = document.createElement("div");
    box.className = "license-free-list";
    box.style.cssText = "margin-top: 8px; padding: 8px 10px; border: 1px solid #e3c9a8; border-radius: 6px; background: #fffaf3;";
    const title = document.createElement("div");
    title.style.cssText = "font-weight: 600; margin-bottom: 6px;";
    title.textContent = "Deployed in this environment — undeploy one you no longer need to free a license:";
    const list = document.createElement("div");
    paintMessage(list, "Loading...", false, "");
    box.appendChild(title);
    box.appendChild(list);
    host.insertAdjacentElement("afterend", box);

    void (async () => {
      try {
        const ids = Array.from(await loadDeployedProcessIds());
        const items: Array<{ id: string; name: string }> = [];
        await runSequentially(ids.slice(0, 30), async (id) => {
          const metadata = deepParse(
            await executeBoomiRequest(
              {
                url: `${getBoomiComponentMetadataUrl()}/${encodeURIComponent(id)}`,
                method: "GET",
                headers: getBoomiDefaultHeaders("application/json"),
                skipHttpError: true,
                outputBody: true
              },
              ""
            )
          ) as { name?: unknown } | null;
          items.push({ id, name: metadata && typeof metadata.name === "string" ? metadata.name : id });
        });
        list.textContent = "";
        if (!items.length) {
          list.textContent = "No deployed processes found here; the licenses are used in another environment of the same class.";
          return;
        }
        items.sort((a, b) => a.name.localeCompare(b.name));
        for (const item of items) {
          const row = document.createElement("div");
          row.style.cssText = "display: flex; align-items: center; gap: 8px; margin: 4px 0;";
          const name = document.createElement("span");
          name.textContent = item.name;
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "action-btn action-btn--danger action-btn--small";
          btn.textContent = "Undeploy";
          btn.title = "Takes this endpoint offline; nothing is deleted";
          const result = document.createElement("span");
          result.className = "api-url-test__result";
          let armed = false;
          btn.addEventListener("click", () => {
            if (!armed) {
              armed = true;
              btn.textContent = "Confirm undeploy";
              setResultMessage(result, "warning", `"${item.name}" will stop answering until it is deployed again.`);
              return;
            }
            btn.disabled = true;
            showPendingMessage(result, "Undeploying...");
            void (async () => {
              try {
                await undeployProcess(item);
                setResultMessage(result, true, `Undeployed. ${describeLicenses(await getFreeStandardLicenses())}`);
                btn.remove();
                setStatus("Ready.");
                if (onFreed) {
                  onFreed();
                }
              } catch (error: unknown) {
                setResultMessage(result, false, `Undeploy failed — ${describeBoomiError(error)}`);
                handleBoomiActionError("Undeploy", error);
                btn.disabled = false;
              }
            })();
          });
          row.appendChild(name);
          row.appendChild(btn);
          row.appendChild(result);
          list.appendChild(row);
        }
      } catch (error: unknown) {
        list.textContent = `Could not list the deployments — ${describeBoomiError(error)}`;
      }
    })();
  }

  function setDeleteConnectionAvailability(button: HTMLButtonElement, enabled: boolean, reason?: string): void {
    button.disabled = !enabled;
    button.title = enabled ? "Delete Connection" : `Delete Connection — ${reason || "unavailable"}`;
    button.setAttribute("aria-label", button.title);
  }

  // Delete Connection removes the process's route from the account's API
  // Service, so that gateway's own reference never blocks it — only another
  // component using the process does. Rows are checked one after another
  // (each check is a few Boomi jobs) and share the parent lookups.
  function checkDeleteConnectionAvailability(
    rows: Array<{ item: XeroProcessItem; button: HTMLButtonElement; spinner: HTMLElement }>
  ): void {
    if (!rows.length) {
      return;
    }

    const parentCache = new Map<string, Promise<unknown>>();

    void (async () => {
      let ignoreParentIds: string[];
      try {
        const gateway: ApiGateway = await findApiGateway("connection-usage", "");
        ignoreParentIds = [gateway.componentId];
      } catch {
        ignoreParentIds = [] as string[];
      }

      await runSequentially(rows, async ({ item, button, spinner }) => {
        try {
          const usedBy: string[] = await findComponentUsage(item.id, ignoreParentIds, parentCache);
          if (usedBy.length) {
            setDeleteConnectionAvailability(button, false, `in use by ${usedBy.join(", ")}`);
          } else {
            setDeleteConnectionAvailability(button, true);
          }
        } catch (error: unknown) {
          logError("connection-usage.check_failed", { processId: item.id, message: describeBoomiError(error) });
          setDeleteConnectionAvailability(button, false, `could not check usage: ${describeBoomiError(error)}`);
        }
        spinner.remove();
      });
    })();
  }

  // Which provider a panel is working on, and the routes that provider
  // publishes. The results list takes this from the dropdown; "Create
  // Connection" builds its own, so the two never read each other's state.
  interface ProviderContext {
    tag: string;
    label: string;
    routes: ApiRoute[];
  }

  // One <route> published by the API Service component: which process it
  // invokes, the urlPath that reaches it, and the provider it belongs to
  // (objectName is the same value the OpenAPI spec uses as its tag).
  interface ApiRoute {
    processId: string;
    urlPath: string;
    objectName: string;
  }

  // One currently-deployed API Service component and the environment it runs
  // in, straight off a Deployment/query result.
  interface DeployedWebservice {
    componentId: string;
    environmentId: string;
  }

  // The account's API gateway, once the bulk scan has identified it: the
  // component the new route was written into, and where to redeploy it.
  interface ApiGateway {
    componentId: string;
    environmentId: string;
  }

  // What a completed Copy Process leaves behind for the stages that follow it:
  // the new process component, the connection copied alongside it, and the
  // source connection XML the connector stage prefills its form from.
  interface CopyProcessOutcome {
    newComponentId: string;
    newConnectionId: string | null;
    sourceConnectionXml: string | null;
    sharedConnection: boolean;
  }

  // sharedConnection: the copy uses the source's connection component itself.
  interface CopiedConnection {
    sourceConnectionId: string | null;
    newConnectionId: string | null;
    sourceConnectionXml: string | null;
  }

  // The same three-confirm panel serves both entry points: "Copy Process"
  // copies the row it sits under, "Create Connection" copies the provider's
  // template process. Only the wording differs — the work is identical.
  type CopyPanelMode = "copy" | "create";

  // "Copy Process"/"Create Connection": confirms inside one panel — name the
  // new process, then add an API endpoint routing to it. A copy that shares a
  // template's connector is done there; one with its own connector gets a
  // third stage for the OAuth2 values.
  function buildCopyProcessControls(
    item: XeroProcessItem,
    mode: CopyPanelMode,
    context: ProviderContext
  ): HTMLElement {
    // Set once Stage 1 succeeds; Stages 2 and 3 work off the ids it produced.
    let outcome: CopyProcessOutcome | null = null;
    // Set by Stage 2 — Stage 3 redeploys this gateway so the new route goes
    // live, and deploys the copy into the same environment.
    let gateway: ApiGateway | null = null;
    // Stage 1 packages v1.0.0, so each later repackage needs its own version.
    let repackageCount = 0;
    let connectorFields: OAuthField[] = [];
    let connectorInputs: HTMLInputElement[] = [];

    const panel = document.createElement("div");
    panel.className = "xero-copy-panel";
    panel.style.display = "none";

    const field = document.createElement("div");
    field.className = "xero-copy-panel__field";

    const label = document.createElement("label");
    label.textContent = "New process name";

    const nameInput = document.createElement("input");
    nameInput.type = "text";
    nameInput.placeholder = mode === "create" ? `New ${context.label} Process` : `${item.name} Copy`;

    field.appendChild(label);
    field.appendChild(nameInput);

    const actions = document.createElement("div");
    actions.className = "xero-copy-panel__actions";

    const confirmBtn = document.createElement("button");
    confirmBtn.type = "button";
    confirmBtn.className = "action-btn action-btn--primary action-btn--small";
    confirmBtn.textContent = "Confirm";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    actions.appendChild(confirmBtn);
    actions.appendChild(resultEl);

    // Stage 2: only usable once the copy above has been created — revealed
    // by handleCopyProcessConfirm's onSuccess callback.
    const stage2 = document.createElement("div");
    stage2.className = "xero-copy-panel__stage2";
    stage2.style.display = "none";

    const apiField = document.createElement("div");
    apiField.className = "xero-copy-panel__field";

    const apiLabel = document.createElement("label");
    apiLabel.textContent = "New API endpoint urlPath";

    const apiUrlPathInput = document.createElement("input");
    apiUrlPathInput.type = "text";
    apiUrlPathInput.placeholder = `${getOriginalUrlPathSegment(item, context)}-copy`;

    apiField.appendChild(apiLabel);
    apiField.appendChild(apiUrlPathInput);

    const apiActions = document.createElement("div");
    apiActions.className = "xero-copy-panel__actions";

    const addApiBtn = document.createElement("button");
    addApiBtn.type = "button";
    addApiBtn.className = "action-btn action-btn--primary action-btn--small";
    addApiBtn.textContent = "Add API Endpoint";

    const apiResultEl = document.createElement("span");
    apiResultEl.className = "api-url-test__result";

    apiActions.appendChild(addApiBtn);
    apiActions.appendChild(apiResultEl);

    stage2.appendChild(apiField);
    stage2.appendChild(apiActions);

    // Stage 3: the copied connector's OAuth2 values. The copy is created
    // without the source's secrets (Boomi would re-encrypt them into
    // something unusable), so they are typed in here before the copied
    // process is packaged again.
    const stage3 = document.createElement("div");
    stage3.className = "xero-copy-panel__stage3";
    stage3.style.display = "none";

    const connectorHeading = document.createElement("div");
    connectorHeading.className = "xero-copy-panel__heading";
    connectorHeading.textContent = "Copied connector (OAuth2)";

    const connectorFieldsEl = document.createElement("div");
    connectorFieldsEl.className = "xero-copy-panel__fields";

    const connectorActionsEl = document.createElement("div");
    connectorActionsEl.className = "xero-copy-panel__actions";

    const connectorBtn = document.createElement("button");
    connectorBtn.type = "button";
    connectorBtn.className = "action-btn action-btn--primary action-btn--small";
    connectorBtn.textContent = "Confirm";

    const connectorResultEl = document.createElement("span");
    connectorResultEl.className = "api-url-test__result";

    connectorActionsEl.appendChild(connectorBtn);
    connectorActionsEl.appendChild(connectorResultEl);

    stage3.appendChild(connectorHeading);
    stage3.appendChild(connectorFieldsEl);
    stage3.appendChild(connectorActionsEl);

    // Prefilled from the source connection, minus its secrets — revealed once
    // the API endpoint stage has succeeded.
    function revealConnectorStage(): void {
      const current = outcome;

      if (!current || !current.newConnectionId || !current.sourceConnectionXml) {
        // The source process had no OAuth2 connector, so the copy has no
        // credentials to fill in.
        return;
      }

      try {
        connectorFields = extractOAuthFieldsForCopy(current.sourceConnectionXml);
      } catch (error: unknown) {
        logError("copy-connector.fields.unavailable", {
          message: error instanceof Error ? error.message : String(error)
        });
        return;
      }

      connectorInputs = renderCopyConnectorFields(connectorFieldsEl, connectorFields);
      appendMicrosoftConnectionGuide(connectorFieldsEl, current.sourceConnectionXml, current.newConnectionId);
      stage3.style.display = "block";
    }

    confirmBtn.addEventListener("click", () => {
      handleCopyProcessConfirm(item, nameInput, mode, confirmBtn, resultEl, (copyOutcome) => {
        outcome = copyOutcome;
        stage2.style.display = "block";
      });
    });

    addApiBtn.addEventListener("click", () => {
      const current = outcome;

      if (!current) {
        setResultMessage(apiResultEl, false, "Copy the process first.");
        return;
      }

      handleAddApiEndpointConfirm(
        item,
        current.newComponentId,
        context,
        apiUrlPathInput,
        addApiBtn,
        apiResultEl,
        (foundGateway) => {
          gateway = foundGateway;
          revealConnectorStage();
          void deployNewConnection(current.newComponentId, foundGateway, apiResultEl, current.sharedConnection);
        }
      );
    });

    connectorBtn.addEventListener("click", () => {
      const current = outcome;

      if (!current || !current.newConnectionId) {
        setResultMessage(connectorResultEl, false, "Copy the process first.");
        return;
      }

      repackageCount += 1;

      handleCopyConnectorConfirm(
        current.newConnectionId,
        current.newComponentId,
        gateway,
        readConnectorValues(connectorFields, connectorInputs),
        `1.0.${repackageCount}`,
        connectorBtn,
        connectorResultEl
      );
    });

    panel.appendChild(field);
    panel.appendChild(actions);
    panel.appendChild(stage2);
    panel.appendChild(stage3);

    return panel;
  }

  function handleUpdateApiUrlConfirm(
    route: ApiRoute,
    context: ProviderContext,
    input: HTMLInputElement,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onRenamed: (newUrlPath: string) => void
  ): void {
    const currentUrlPath = route.urlPath;
    const newUrlPath = input.value.trim();

    if (!newUrlPath) {
      setResultMessage(resultEl, false, "Enter a urlPath.");
      return;
    }

    if (newUrlPath === currentUrlPath) {
      setResultMessage(resultEl, false, "That is already the urlPath.");
      return;
    }

    // Two routes answering the same path is what produced the duplicate
    // "uploadFile-copy" endpoints; refuse rather than add another.
    if (context.routes.some((candidate) => candidate !== route && candidate.urlPath === newUrlPath)) {
      setResultMessage(resultEl, false, `"${newUrlPath}" is already used by another endpoint.`);
      return;
    }

    const pendingMessage = `Renaming "${currentUrlPath}" to "${newUrlPath}"...`;

    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(pendingMessage);

    let gatewayComponentId = "";
    let environmentId = "";

    void (async () => {
      try {
        const gateway: ApiGateway = await findApiGateway("update-api-url", pendingMessage);
        gatewayComponentId = gateway.componentId;
        environmentId = gateway.environmentId;

        const webserviceXml: unknown = await executeBoomiRequestLogged(
          "update-api-url.webservice-get",
          buildComponentGetRequest(gatewayComponentId),
          pendingMessage
        );
        if (typeof webserviceXml !== "string") {
          throw new Error("Unexpected webservice component response format.");
        }

        const updatedXml = buildRenameApiRouteXml(webserviceXml, route.processId, currentUrlPath, newUrlPath);

        // One route pointing at a deleted process stops Boomi saving the
        // component at all, so this edit would fail for a reason that has
        // nothing to do with it.
        const staleRoutes: ApiRoute[] = await findStaleRoutes(
          collectApiRoutes(updatedXml),
          "update-api-url.stale-route-check",
          pendingMessage
        );
        if (staleRoutes.length) {
          throw new Error(
            `The gateway has ${staleRoutes.length} route(s) pointing at a deleted process (${staleRoutes
              .map((stale) => stale.urlPath)
              .join(", ")}). Delete those first — Boomi will not save the API Service until they are gone.`
          );
        }

        await executeBoomiRequestLogged(
          "update-api-url.webservice-update",
          buildComponentPostRequest(gatewayComponentId, updatedXml),
          pendingMessage
        );

        const verifyXml: unknown = await executeBoomiRequestLogged(
          "update-api-url.webservice-verify",
          buildComponentGetRequest(gatewayComponentId),
          pendingMessage
        );
        if (typeof verifyXml !== "string") {
          throw new Error("Unexpected webservice component response format.");
        }

        const saved = collectApiRoutes(verifyXml).some(
          (candidate) => candidate.processId === route.processId && candidate.urlPath === newUrlPath
        );

        if (!saved) {
          throw new Error(`The gateway still does not list "${newUrlPath}" after the update.`);
        }

        if (!environmentId) {
          logError("update-api-url.redeploy_skipped", {
            reason: "Deployment/query returned no environmentId for the gateway."
          });
        } else {
          setStatus("Redeploying the API gateway...");

          // Until the gateway is redeployed the old path is still the live one.
          await packageAndDeployComponent(
            "update-api-url.gateway",
            gatewayComponentId,
            environmentId,
            `Renaming ${currentUrlPath} to ${newUrlPath} via API`,
            "Redeploying the API gateway..."
          );
        }

        // Keep the cached route and the test row in step without reloading the
        // whole connection, which would close this form.
        route.urlPath = newUrlPath;
        onRenamed(newUrlPath);

        setResultMessage(resultEl, true, `Renamed to "${newUrlPath}".`);
        setStatus("Ready.");
        logInfo("update-api-url.success", {
          processId: route.processId,
          provider: context.tag,
          from: currentUrlPath,
          to: newUrlPath
        });
      } catch (error: unknown) {
        setResultMessage(resultEl, false, `Update failed — ${describeBoomiError(error)}`);
        handleBoomiActionError("Update API URL", error);
      }
      confirmBtn.disabled = false;
    })();
  }

  // "Delete Connection": retires a process's endpoint. Deleting is not
  // undoable from here, so it sits behind its own confirm the way the copy
  // stages do.
  function buildDeleteConnectionControls(item: XeroProcessItem, context: ProviderContext): HTMLElement {
    const panel = document.createElement("div");
    panel.className = "xero-copy-panel";
    panel.style.display = "none";

    const warning = document.createElement("div");
    warning.className = "xero-copy-panel__warning";
    warning.textContent =
      `Removes the API route for "${item.name}", undeploys it and deletes its packages. ` +
      "Its connector and the process component itself stay in Boomi.";

    const actions = document.createElement("div");
    actions.className = "xero-copy-panel__actions";

    const confirmBtn = document.createElement("button");
    confirmBtn.type = "button";
    confirmBtn.className = "action-btn action-btn--danger action-btn--small";
    confirmBtn.textContent = "Confirm Delete";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    // Where the "these routes are stale too" prompt lands when the gateway
    // cannot be saved without also dropping them.
    const staleEl = document.createElement("div");

    confirmBtn.addEventListener("click", () => {
      staleEl.innerHTML = "";
      handleDeleteConnectionConfirm(item, context, confirmBtn, resultEl, staleEl, []);
    });

    actions.appendChild(confirmBtn);
    actions.appendChild(resultEl);

    panel.appendChild(warning);
    panel.appendChild(actions);
    panel.appendChild(staleEl);

    return panel;
  }

  // Writes the route-stripped gateway back and proves the route is gone: from
  // the update's own echo of what Boomi stored, then from a fresh read.
  async function updateGatewayRoutes(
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

  // Unwinds the delete chain when the outcome has already been shown — the
  // stale-route prompt is the result, not a failure to report a second time.
  class SilentAbort extends Error {
    constructor() {
      super("Delete paused for confirmation.");
      this.name = "SilentAbort";
    }
  }

  // Asks before widening the delete: these routes belong to other processes,
  // even if those processes are gone.
  function renderStaleRouteConfirm(
    container: HTMLElement,
    staleRoutes: ApiRoute[],
    onConfirm: () => void
  ): void {
    container.innerHTML = "";

    const block = document.createElement("div");
    block.className = "xero-copy-panel__stage2";

    const message = document.createElement("div");
    message.className = "xero-copy-panel__warning";
    message.textContent =
      `The gateway also has ${staleRoutes.length} route(s) pointing at a process that no longer exists: ` +
      `${staleRoutes.map((route) => `"${route.urlPath}" (${route.processId})`).join(", ")}. ` +
      "Boomi will not save the API Service while they are there, so this delete cannot finish until they go too.";

    const actions = document.createElement("div");
    actions.className = "xero-copy-panel__actions";

    const confirmBtn = document.createElement("button");
    confirmBtn.type = "button";
    confirmBtn.className = "action-btn action-btn--danger action-btn--small";
    confirmBtn.textContent = `Delete these ${staleRoutes.length} route(s) too`;

    confirmBtn.addEventListener("click", () => {
      confirmBtn.disabled = true;
      onConfirm();
    });

    actions.appendChild(confirmBtn);
    block.appendChild(message);
    block.appendChild(actions);
    container.appendChild(block);
  }

  function handleDeleteConnectionConfirm(
    item: XeroProcessItem,
    context: ProviderContext,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    staleEl: HTMLElement,
    alsoRemoveProcessIds: string[]
  ): void {
    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(`Removing the API route for "${item.name}"...`);

    let gateway: ApiGateway | null = null;
    let removedUrlPaths: string[] = [];
    let connectionId: string | null = null;

    // Re-checked here, not only when the list rendered: something may have
    // started using the process since. The gateway's own route is what this
    // delete removes, so its reference does not count.
    void (async () => {
      try {
        let ignoreParentIds: string[];

        try {
          const usageGateway: ApiGateway = await findApiGateway("delete-connection.usage", "");
          ignoreParentIds = [usageGateway.componentId];
        } catch {
          ignoreParentIds = [];
        }

        const usedBy: string[] = await findComponentUsage(item.id, ignoreParentIds);

        if (usedBy.length) {
          throw new Error(`"${item.name}" is in use by ${usedBy.join(", ")} — cannot delete.`);
        }

        // The connector is named inside the process, so it has to be read
        // before anything is torn down.
        const processXml: unknown = await executeBoomiRequestLogged(
          "delete-connection.process-get",
          buildComponentGetRequest(item.id),
          `Reading "${item.name}"...`
        );

        if (typeof processXml !== "string") {
          throw new Error("Unexpected component response format.");
        }

        try {
          connectionId = extractConnectionId(processXml);
          // Read but deliberately not deleted — logged so the connector left
          // behind can be found later.
          logInfo("delete-connection.connector_kept", { processId: item.id, connectionId });
        } catch (error: unknown) {
          connectionId = null;
          logInfo("delete-connection.no_connector", {
            processId: item.id,
            message: error instanceof Error ? error.message : String(error)
          });
        }

        setStatus(`Removing the API route for "${item.name}"...`);

        const foundGateway: ApiGateway = await findApiGateway(
          "delete-connection",
          `Removing the API route for "${item.name}"...`
        );
        gateway = foundGateway;

        const webserviceXml: unknown = await executeBoomiRequestLogged(
          "delete-connection.webservice-get",
          buildComponentGetRequest(foundGateway.componentId),
          `Removing the API route for "${item.name}"...`
        );

        if (typeof webserviceXml !== "string") {
          throw new Error("Unexpected webservice component response format.");
        }

        const removal = buildRemoveApiRoutesXml(webserviceXml, [item.id].concat(alsoRemoveProcessIds));
        removedUrlPaths = removal.removedUrlPaths;

        if (!removedUrlPaths.length) {
          // Nothing routes to this process, so there is no gateway change to
          // make — the packages below are still worth deleting.
          logInfo("delete-connection.no_route", { processId: item.id, processName: item.name });
        } else {
          logInfo("delete-connection.route_removed", { processId: item.id, removedUrlPaths });

          const gatewayComponentId = foundGateway.componentId;

          const sourceVersion = getComponentVersion(webserviceXml);
          logInfo("delete-connection.update_payload", {
            gatewayComponentId,
            sourceVersion,
            sentVersion: getComponentVersion(removal.xml),
            routesSent: collectApiRoutes(removal.xml).length
          });

          // Every route left in the payload has to resolve, or Boomi rejects
          // the whole component — a route left over from an earlier delete
          // blocks this one. They are found before writing, so the user is
          // asked rather than handed a failure they cannot act on.
          const staleRoutes: ApiRoute[] = await findStaleRoutes(
            collectApiRoutes(removal.xml),
            "delete-connection.stale-route-check",
            "Checking the gateway's routes..."
          );

          if (staleRoutes.length) {
            logError("delete-connection.stale_routes_found", {
              processId: item.id,
              stale: staleRoutes.map((route) => ({ urlPath: route.urlPath, processId: route.processId }))
            });

            setResultMessage(
              resultEl,
              false,
              `Blocked by ${staleRoutes.length} stale route(s): ${staleRoutes
                .map((route) => `"${route.urlPath}"`)
                .join(", ")}.`
            );
            setStatus("Ready.");

            renderStaleRouteConfirm(staleEl, staleRoutes, () => {
              handleDeleteConnectionConfirm(
                item,
                context,
                confirmBtn,
                resultEl,
                staleEl,
                alsoRemoveProcessIds.concat(staleRoutes.map((route) => route.processId))
              );
            });

            // The prompt above is the outcome; there is nothing left to report.
            throw new SilentAbort();
          }

          await updateGatewayRoutes(gatewayComponentId, removal.xml, sourceVersion, item, removedUrlPaths);
        }

        setStatus(`Undeploying "${item.name}"...`);

        // A packaged component that is still deployed counts as in use, and
        // Boomi refuses to delete it.
        const deploymentQueryResult: unknown = await executeBoomiRequestLogged(
          "delete-connection.deployment-query",
          buildDeploymentQueryByComponentRequest(item.id),
          `Undeploying "${item.name}"...`
        );
        const deploymentIds = collectQueryResultValues(deepParse(deploymentQueryResult), "id");
        logInfo("delete-connection.deployments_found", { processId: item.id, deploymentIds });

        await runSequentially(deploymentIds, async (deploymentId, index) => {
          await executeBoomiRequestLogged(
            `delete-connection.undeploy.${index + 1}-of-${deploymentIds.length}`,
            buildDeployedPackageDeleteRequest(deploymentId),
            `Undeploying "${item.name}"...`
          );
        });

        setStatus(`Deleting packages for "${item.name}"...`);

        const packageQueryResult: unknown = await executeBoomiRequestLogged(
          "delete-connection.package-query",
          buildPackagedComponentQueryRequest(item.id),
          `Deleting packages for "${item.name}"...`
        );
        const packageIds = collectQueryResultValues(deepParse(packageQueryResult), "packageId");
        logInfo("delete-connection.packages_found", { processId: item.id, packageIds });

        await runSequentially(packageIds, async (packageId, index) => {
          await executeBoomiRequestLogged(
            `delete-connection.package-delete.${index + 1}-of-${packageIds.length}`,
            buildPackagedComponentDeleteRequest(packageId),
            `Deleting packages for "${item.name}"...`
          );
        });

        const deletedPackages: number = packageIds.length;

        const resolvedGateway = gateway;

        if (!removedUrlPaths.length || !resolvedGateway || !resolvedGateway.environmentId) {
          if (removedUrlPaths.length) {
            logError("delete-connection.gateway_redeploy_skipped", {
              reason: "Deployment/query returned no environmentId for the gateway."
            });
          }
        } else {
          setStatus("Redeploying the API gateway...");

          // The route is only gone from the live API once the gateway is
          // packaged and deployed again.
          await packageAndDeployComponent(
            "delete-connection.gateway",
            resolvedGateway.componentId,
            resolvedGateway.environmentId,
            `Removing route for "${item.name}" via API`,
            "Redeploying the API gateway..."
          );
        }

        const routeSummary = removedUrlPaths.length
          ? `route ${removedUrlPaths.map((urlPath) => `"${urlPath}"`).join(", ")} removed`
          : "no route was published";

        const connectorSummary = connectionId ? ", connector kept" : "";

        setResultMessage(
          resultEl,
          true,
          `Deleted "${item.name}" — ${routeSummary}, ${deletedPackages} package(s) deleted${connectorSummary}.`
        );
        setStatus("Ready.");
        logInfo("delete-connection.success", {
          processId: item.id,
          processName: item.name,
          provider: context.tag,
          removedUrlPaths,
          deletedPackages,
          keptConnectionId: connectionId
        });

        // The row is gone now, so rebuilding the list is what should happen.
        loadXeroProcesses();
      } catch (error: unknown) {
        if (!(error instanceof SilentAbort)) {
          setResultMessage(resultEl, false, `Delete failed — ${describeBoomiError(error)}`);
          handleBoomiActionError("Delete connection", error);
        }
      }

      confirmBtn.disabled = false;
    })();
  }

  // Runs one request per item, in order — deletes are sequential so a failure
  // stops the rest instead of firing a burst of half-applied changes.
  async function runSequentially<T>(items: T[], run: (item: T, index: number) => Promise<void>): Promise<void> {
    for (let index = 0; index < items.length; index += 1) {
      await run(items[index], index);
    }
  }

  // The same fields "Show Connector" edits, but with the encrypted ones blank:
  // the copy was created without them, so there is nothing to prefill and a
  // stale value would only be re-encrypted into a broken credential.
  function extractOAuthFieldsForCopy(connectionXml: string): OAuthField[] {
    return extractOAuthFields(connectionXml).map((field) =>
      field.source === "credentials" && ENCRYPTED_CREDENTIAL_ATTRIBUTES.has(field.attribute)
        ? { ...field, value: "" }
        : field
    );
  }

  // Same rows as renderOAuthFields, but scoped to one copy panel instead of
  // the single shared connector form.
  function renderCopyConnectorFields(container: HTMLElement, fields: OAuthField[]): HTMLInputElement[] {
    const inputs: HTMLInputElement[] = [];
    container.innerHTML = "";
    // Checks and tests go last, after the folded Advanced fields.
    const checkRows: Array<{ row: HTMLElement; tokenInput: HTMLInputElement }> = [];

    fields.forEach((field) => {
      const row = document.createElement("div");
      row.className = "form-row";

      const input = document.createElement("input");
      const isSecret = field.source === "credentials" && ENCRYPTED_CREDENTIAL_ATTRIBUTES.has(field.attribute);
      input.type = isSecret ? "password" : "text";
      input.value = field.value;
      input.setAttribute("data-loaded-value", field.value);
      input.setAttribute("data-connector-attribute", field.attribute);

      if (isSecret) {
        input.placeholder = `Enter ${getConnectorFieldLabel(field)}`;
      }
      inputs.push(input);

      // Not a setting: the token comes from Generate in Boomi. Its input only
      // carries a token pasted for the direct test (see below).
      if (field.source === "credentials" && field.attribute === "accessToken") {
        checkRows.push({ row, tokenInput: input });
        return;
      }

      row.appendChild(buildConnectorFieldLabel(field));
      if (isAccessTokenKeyField(field)) {
        row.appendChild(buildAccessTokenKeyRandomRow(input));
      } else {
        row.appendChild(input);
      }
      (isAdvancedConnectorField(field) ? getAdvancedFieldsGroup(container) : container).appendChild(row);
    });

    // Validate Credentials checks what Generate in Boomi will need (client ID,
    // token and authorization URLs, Boomi's callback) without logging in.
    checkRows.forEach(({ row, tokenInput }) => {
      const validateBtn = document.createElement("button");
      validateBtn.type = "button";
      validateBtn.className = "action-btn action-btn--small";
      validateBtn.textContent = "Validate Credentials";

      const preflightResultEl = document.createElement("div");
      validateBtn.addEventListener("click", () => {
        handleValidateCredentials(fields, inputs, tokenInput, validateBtn, preflightResultEl);
      });

      row.appendChild(validateBtn);
      row.appendChild(preflightResultEl);
      ensureOAuthTestConnectionSection(row, findConnectorValue(readConnectorValues(fields, inputs), "httpSettings", "url"), tokenInput);
      container.appendChild(row);
    });

    return inputs;
  }

  // Reads one value out of the panel's current inputs by where it came from in
  // the connection XML.
  function findConnectorValue(values: OAuthField[], source: OAuthField["source"], attribute: string): string {
    const field = values.find((entry) => entry.source === source && entry.attribute === attribute);
    return field ? field.value.trim() : "";
  }

  // execCommand rather than the async clipboard API: the latter is usually
  // denied inside a sandboxed frame, and this one still works there.
  function copyInputValue(input: HTMLInputElement): boolean {
    input.select();

    try {
      return document.execCommand("copy");
    } catch (error: unknown) {
      return false;
    }
  }

  // A read-only value with a Copy button beside it. Both login flows hand the
  // user something to carry elsewhere — a URL, a user code — and neither can
  // assume the frame is allowed to open it.
  function buildCopyRow(value: string, monospace: boolean): HTMLElement {
    const row = document.createElement("div");
    row.style.cssText = "display: flex; gap: 6px; align-items: center;";

    const input = document.createElement("input");
    input.type = "text";
    input.readOnly = true;
    input.value = value;
    input.style.cssText =
      "flex: 1; min-width: 0; padding: 6px 8px; font-size: 12px;" +
      (monospace ? "font-family: ui-monospace, Menlo, monospace; letter-spacing: 1px;" : "");
    input.addEventListener("focus", () => input.select());

    const copyBtn = document.createElement("button");
    copyBtn.type = "button";
    copyBtn.className = "action-btn action-btn--small";
    copyBtn.textContent = "Copy";
    copyBtn.addEventListener("click", () => {
      copyBtn.textContent = copyInputValue(input) ? "Copied" : "Press \u2318/Ctrl+C";
      window.setTimeout(() => {
        copyBtn.textContent = "Copy";
      }, 2000);
    });

    row.appendChild(input);
    row.appendChild(copyBtn);

    return row;
  }

  // Where a login notice has to go to land on its own line immediately under
  // the Login button, with nothing to scroll to reach it.
  //
  // On the Settings tab that button sits in the footer bar, inside a flex row
  // that does not wrap — a box appended next to it would be crushed in beside
  // the buttons rather than starting a new line. So the notice climbs out of
  // any such row and is inserted straight after the one it came from, which
  // puts it directly below the button in a bar that is always on screen. In
  // the copy panel the button is already in a stacking .form-row, so the climb
  // stops at once and the notice lands under the row it belongs to.
  function isUnwrappedRow(el: HTMLElement): boolean {
    const style = window.getComputedStyle(el);

    return (style.display === "flex" || style.display === "inline-flex") && style.flexWrap !== "wrap";
  }

  function resolveLoginNoticeSlot(anchorEl: HTMLElement): { host: HTMLElement; after: HTMLElement } {
    let after: HTMLElement = anchorEl;
    let host = anchorEl.parentElement;

    while (host && host.parentElement && isUnwrappedRow(host)) {
      after = host;
      host = host.parentElement;
    }

    return { host: host || anchorEl, after };
  }

  function clearLoginNotice(anchorEl: HTMLElement, marker: string): void {
    const box = resolveLoginNoticeSlot(anchorEl).host.querySelector<HTMLElement>(`[${marker}]`);

    if (box) {
      box.remove();
    }
  }

  function attachLoginNotice(anchorEl: HTMLElement, marker: string, box: HTMLElement): void {
    clearLoginNotice(anchorEl, marker);

    const slot = resolveLoginNoticeSlot(anchorEl);

    box.setAttribute(marker, "");
    slot.host.insertBefore(box, slot.after.nextSibling);
  }

  function clearDeviceLoginPrompt(anchorEl: HTMLElement): void {
    clearLoginNotice(anchorEl, "data-device-login");
  }

  // The device flow's whole UI: a URL to visit and a code to type there. No
  // pop-up, no callback page, no redirect back into this frame — approval can
  // even happen on a different machine, and the poll running behind this box
  // picks the token up regardless.
  function renderDeviceLoginPrompt(
    anchorEl: HTMLElement,
    device: DeviceAuthorization,
    onCancel: () => void
  ): void {
    const box = document.createElement("div");
    // flex-basis covers the button rows that do wrap; resolveLoginNoticeSlot
    // handles the ones that do not.
    box.style.cssText =
      "flex-basis: 100%; width: 100%; margin-top: 10px; padding: 12px; font-size: 12px;" +
      "color: #37475a; background: #eef6ff; border: 1px solid #b9d6f2; border-radius: 3px;";

    const heading = document.createElement("div");
    heading.style.cssText = "margin-bottom: 8px; font-weight: 600; color: #1c5d99;";
    heading.textContent = "Approve this login at the provider";
    box.appendChild(heading);

    if (device.verificationUri) {
      const urlNote = document.createElement("div");
      urlNote.style.cssText = "margin-bottom: 4px;";
      urlNote.textContent = "1. Open this address (any browser, any device):";
      box.appendChild(urlNote);
      box.appendChild(buildCopyRow(device.verificationUri, false));
    }

    const codeNote = document.createElement("div");
    codeNote.style.cssText = "margin: 10px 0 4px;";
    codeNote.textContent = device.verificationUri
      ? "2. Sign in there and enter this code:"
      : "Sign in at the provider and enter this code:";
    box.appendChild(codeNote);
    box.appendChild(buildCopyRow(device.userCode, true));

    // Offered in addition to the two steps above, never instead of them: the
    // frame may refuse to open it, and a prefilled link is no use to someone
    // reading the code onto a phone.
    if (device.verificationUriComplete) {
      const shortcutRow = document.createElement("div");
      shortcutRow.style.cssText = "margin-top: 10px;";

      const shortcut = document.createElement("a");
      shortcut.href = device.verificationUriComplete;
      shortcut.target = "_blank";
      shortcut.rel = "noopener noreferrer";
      shortcut.textContent = "Or open the approval page with the code already filled in";
      shortcut.style.cssText = "color: #1c5d99;";

      shortcutRow.appendChild(shortcut);
      box.appendChild(shortcutRow);
    }

    const footer = document.createElement("div");
    footer.style.cssText =
      "display: flex; gap: 8px; align-items: center; justify-content: space-between; margin-top: 12px;";

    const waiting = document.createElement("span");
    waiting.style.cssText = "color: #6b7885;";
    waiting.textContent = "Waiting for approval — this panel continues on its own.";

    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "action-btn action-btn--small";
    cancelBtn.textContent = "Cancel";
    cancelBtn.addEventListener("click", () => {
      cancelBtn.disabled = true;
      paintMessage(waiting, "Cancelling...", false, "");
      onCancel();
    });

    footer.appendChild(waiting);
    footer.appendChild(cancelBtn);
    box.appendChild(footer);

    attachLoginNotice(anchorEl, "data-device-login", box);

    // The footer bar this normally lands in is always on screen, so this is a
    // no-op there; it earns its keep in the copy panel, where the button can
    // sit near the bottom of a scrolled pane.
    box.scrollIntoView({ block: "nearest" });
  }

  // Shown when the frame cannot open a window at all — a sandboxed iframe
  // without allow-popups blocks window.open and target="_blank" alike. The
  // URL is opened by hand instead; the callback page broadcasts the code back
  // same-origin, and pasting it covers the case where even that cannot reach
  // this frame.
  function clearManualLoginFallback(anchorEl: HTMLElement): void {
    clearLoginNotice(anchorEl, "data-manual-login");
  }

  function renderManualLoginFallback(
    anchorEl: HTMLElement,
    authUrl: string,
    useCode: (code: string) => void
  ): void {
    const box = document.createElement("div");
    box.style.cssText =
      "flex-basis: 100%; width: 100%; margin-top: 10px; padding: 10px 12px; font-size: 12px;" +
      "color: #4a5b6b; background: #fff6ec; border: 1px solid #f0cfae; border-radius: 3px;";

    const heading = document.createElement("div");
    heading.style.cssText = "margin-bottom: 6px; font-weight: 600; color: #a04400;";
    heading.textContent = "Pop-ups are blocked in this frame — open the login URL yourself:";

    const urlRow = buildCopyRow(authUrl, false);
    urlRow.style.marginBottom = "8px";

    const note = document.createElement("div");
    note.style.cssText = "margin-bottom: 8px;";
    note.textContent = "Sign in there and this panel continues on its own. If it does not, paste the code shown on the callback page:";

    const codeRow = document.createElement("div");
    codeRow.style.cssText = "display: flex; gap: 6px; align-items: center;";

    const codeInput = document.createElement("input");
    codeInput.type = "text";
    codeInput.placeholder = "Authorization code";
    codeInput.style.cssText = "flex: 1; min-width: 0; padding: 6px 8px; font-size: 12px;";

    const useBtn = document.createElement("button");
    useBtn.type = "button";
    useBtn.className = "action-btn action-btn--primary action-btn--small";
    useBtn.textContent = "Use code";
    useBtn.addEventListener("click", () => {
      const code = codeInput.value.trim();

      if (!code) {
        return;
      }

      box.remove();
      setStatus("Exchanging the authorization code...");
      useCode(code);
    });

    codeRow.appendChild(codeInput);
    codeRow.appendChild(useBtn);

    box.appendChild(heading);
    box.appendChild(urlRow);
    box.appendChild(note);
    box.appendChild(codeRow);

    attachLoginNotice(anchorEl, "data-manual-login", box);
    box.scrollIntoView({ block: "nearest" });
  }

  // Offered when the provider will not issue a device code. The browser flow
  // is a click of its own on purpose: window.open only survives inside a
  // gesture, and by the time the device attempt has failed the original click
  // is long over.
  function clearBrowserLoginFallback(anchorEl: HTMLElement): void {
    clearLoginNotice(anchorEl, "data-browser-login");
  }

  function renderBrowserLoginFallback(anchorEl: HTMLElement, onStart: () => void): void {
    const box = document.createElement("div");
    box.style.cssText =
      "flex-basis: 100%; width: 100%; display: flex; gap: 8px; align-items: center; margin-top: 10px;" +
      "padding: 10px 12px; font-size: 12px; color: #4a5b6b; background: #f6f8fa;" +
      "border: 1px solid #d6dde5; border-radius: 3px;";

    const note = document.createElement("span");
    note.style.cssText = "flex: 1;";
    note.textContent = "This provider needs a browser sign-in instead.";

    const startBtn = document.createElement("button");
    startBtn.type = "button";
    startBtn.className = "action-btn action-btn--primary action-btn--small";
    startBtn.textContent = "Sign in with a browser window";
    startBtn.addEventListener("click", () => {
      box.remove();
      onStart();
    });

    box.appendChild(note);
    box.appendChild(startBtn);

    attachLoginNotice(anchorEl, "data-browser-login", box);
    box.scrollIntoView({ block: "nearest" });
  }

  // Puts a freshly issued token on the form. The form's own save button is
  // still what writes it to the connection.
  let oauthTestConnectionAccessToken = "";

  // applyConnectorLoginToken runs for whichever panel the Login button is in,
  // so reveal that panel's (and every other rendered panel's) section.
  function getOAuthTestConnectionHosts(): HTMLElement[] {
    return Array.from(document.querySelectorAll<HTMLElement>(".form-row"));
  }

  function getOAuthTestConnectionAccessToken(): string {
    return oauthTestConnectionAccessToken;
  }

  // Walk up from the upload button to the form-row hosting the panel where it
  // was created, then read the URL input in that same form — the panel's own
  // live value, not a remembered one.
  function getOAuthTestConnectionUrl(fromEl: HTMLElement): string {
    const form = fromEl.closest(".xero-copy-panel") || fromEl.closest("#oauth-connection-form");
    const input = form ? form.querySelector<HTMLInputElement>("[data-connector-attribute='url']") : null;
    return input ? input.value.trim() : "";
  }

  // Read the live accessToken input in the same form as the upload button, so
  // a pasted/typed token needs no Login. Fall back to the last Login's token
  // when the field is empty (e.g. stored creds render blank).
  function getOAuthTestConnectionFormToken(fromEl: HTMLElement): string {
    const form = fromEl.closest(".xero-copy-panel") || fromEl.closest("#oauth-connection-form");
    const input = form ? form.querySelector<HTMLInputElement>("[data-connector-attribute='accessToken']") : null;
    const live = input ? input.value.trim() : "";
    // A value still equal to what was loaded from Boomi is the stored token,
    // which Boomi keeps encrypted — Salesforce would reject it. Use the token
    // from this session's Login instead; with none, the caller shows a hint.
    const loaded = input ? (input.getAttribute("data-loaded-value") || "").trim() : "";
    if (live && live === loaded) {
      return oauthTestConnectionAccessToken || readStoredOAuthToken(currentConnectionId);
    }
    return live || oauthTestConnectionAccessToken || readStoredOAuthToken(currentConnectionId);
  }

  function applyConnectorLoginToken(
    tokenResult: unknown,
    accessTokenInput: HTMLInputElement,
    resultEl: HTMLElement,
    tokenUrl: string
  ): void {
    const token = extractAccessToken(tokenResult);

    accessTokenInput.value = token.accessToken;
    oauthTestConnectionAccessToken = token.accessToken;
    writeStoredOAuthToken(currentConnectionId, token.accessToken);
    getOAuthTestConnectionHosts().forEach((host) => showOAuthTestConnectionSection(host));

    // The field renders as type="password" so a stored credential is not left
    // on screen. A token that just arrived is different: it is shown raw so it
    // can be read and checked before the form is saved.
    accessTokenInput.type = "text";

    // Never log the token itself — only that one arrived, and from where.
    logInfo("connector-login.success", {
      tokenUrl,
      instanceUrl: token.instanceUrl,
      accessTokenLength: token.accessToken.length,
      refreshTokenReceived: !!token.refreshToken
    });

    setResultMessage(resultEl, true, "Access token received — save it to keep it.");
    setStatus("Access token received.");
  }

  // "Login": gets an access token from the provider and fills the accessToken
  // field with it.
  //
  // The device flow is tried first because it is the only one this panel can
  // actually promise inside a frame: no redirect_uri, so no callback page to
  // host, and no pop-up to be blocked or to lose its opener. The user approves
  // a short code at the provider — on this machine or any other — and the poll
  // running underneath collects the token. Providers that do not offer it fall
  // back to the browser sign-in below.
  function handleConnectorLogin(
    fields: OAuthField[],
    inputs: HTMLInputElement[],
    accessTokenInput: HTMLInputElement,
    loginBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): void {
    const values = readConnectorValues(fields, inputs);
    const connectionUrl = findConnectorValue(values, "httpSettings", "url");
    const configuredAuthorizeUrl = findConnectorValue(values, "authorizationTokenEndpoint", "url");
    const configuredTokenUrl = findConnectorValue(values, "accessTokenEndpoint", "url");
    const authorizeUrl = resolveProviderOAuthUrl(configuredAuthorizeUrl, connectionUrl);
    const tokenUrl = resolveProviderOAuthUrl(configuredTokenUrl, connectionUrl);
    const clientId = findConnectorValue(values, "credentials", "clientId");
    const clientSecret = findConnectorValue(values, "credentials", "clientSecret");
    const scope = findConnectorValue(values, "scope", "");

    if (authorizeUrl !== configuredAuthorizeUrl || tokenUrl !== configuredTokenUrl) {
      logInfo("connector-login.host_rewritten", {
        configuredAuthorizeUrl,
        authorizeUrl,
        configuredTokenUrl,
        tokenUrl
      });
    }

    // The device flow needs neither the authorize endpoint nor the client
    // secret. Those are checked by the browser fallback, which is the only
    // thing that uses them.
    const missing = [tokenUrl ? "" : "accessTokenEndpoint", clientId ? "" : "clientId"].filter(Boolean);

    if (missing.length) {
      setResultMessage(resultEl, false, `Fill in ${missing.join(", ")} first.`);
      return;
    }

    let cancelled = false;
    // Separates "the provider would not start a device login" from "the login
    // started and then failed" — only the first is worth offering the browser
    // flow for.
    let deviceStarted = false;

    loginBtn.disabled = true;
    setResultMessage(resultEl, null);
    clearManualLoginFallback(resultEl);
    clearBrowserLoginFallback(resultEl);
    clearDeviceLoginPrompt(resultEl);
    setStatus("Requesting a login code...");

    void (async () => {
      try {
        const device: DeviceAuthorization = await requestDeviceAuthorization(tokenUrl, clientId, scope);
        deviceStarted = true;

        // The device code is a bearer credential for this login — the user
        // code and the URI are the only parts that are safe to log.
        logInfo("connector-login.device_code_received", {
          tokenUrl,
          verificationUri: device.verificationUri,
          intervalMs: device.intervalMs
        });

        setStatus("Waiting for the login to be approved...");
        renderDeviceLoginPrompt(resultEl, device, () => {
          cancelled = true;
        });

        const tokenResult: unknown = await pollDeviceAccessToken(tokenUrl, clientId, device, () => cancelled);

        clearDeviceLoginPrompt(resultEl);
        applyConnectorLoginToken(tokenResult, accessTokenInput, resultEl, tokenUrl);
      } catch (error: unknown) {
        clearDeviceLoginPrompt(resultEl);

        if (error instanceof SilentAbort) {
          setResultMessage(resultEl, null);
          setStatus("Login cancelled.");
          logInfo("connector-login.device_cancelled", { tokenUrl });
        } else {
          const detail = describeBoomiError(error);

          if (deviceStarted) {
            setResultMessage(resultEl, false, `Login failed — ${detail}.`);
            handleBoomiActionError("Connector login", error);
          } else {
            // No device code came back at all: either the provider has no device
            // flow or it is switched off for this app. Its own words are the
            // useful part — for a Salesforce connected app they name the setting.
            logInfo("connector-login.device_unavailable", { tokenUrl, detail });
            setResultMessage(resultEl, false, `Device login unavailable — ${detail}.`);
            setStatus("Device login unavailable.");
            renderBrowserLoginFallback(resultEl, () => {
              startBrowserLogin(authorizeUrl, tokenUrl, clientId, clientSecret, scope, accessTokenInput, loginBtn, resultEl);
            });
          }
        }
      }

      loginBtn.disabled = false;
    })();
  }

  // The original redirect-based flow, kept for providers with no device flow.
  // It opens the provider's login in a pop-up and waits for the callback page
  // to relay the authorization code back — which is exactly the part a
  // sandboxed frame can break, so the manual URL/code fallback stays with it.
  function startBrowserLogin(
    authorizeUrl: string,
    tokenUrl: string,
    clientId: string,
    clientSecret: string,
    scope: string,
    accessTokenInput: HTMLInputElement,
    loginBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): void {
    const missing = [
      authorizeUrl ? "" : "authorizationTokenEndpoint",
      clientSecret ? "" : "clientSecret"
    ].filter(Boolean);

    if (missing.length) {
      setResultMessage(resultEl, false, `Fill in ${missing.join(", ")} first.`);
      return;
    }

    // Inside a sandboxed frame the page has no origin ("null"), so there is no
    // address Salesforce could send the login back to; it would only answer
    // redirect_uri_mismatch.
    if (!/^https?:\/\//i.test(window.location.origin)) {
      logInfo("connector-login.browser_unavailable", { origin: window.location.origin });
      setResultMessage(
        resultEl,
        "warning",
        "Browser login cannot run inside this page. The token comes from Boomi instead: open the template's connection in Boomi, " +
          "click Generate, log in to Salesforce, then Save. Connections created from that template share it."
      );
      setStatus("Ready.");
      return;
    }

    loginBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus("Waiting for the login window...");

    // Attempted while the click is still being handled, so the browser counts
    // it as user-initiated. Firefox can refuse outright (NS_ERROR_DOM_NOT_
    // SUPPORTED_ERR) rather than returning null, so this must not throw.
    let popup: Window | null = null;

    try {
      popup = window.open("", "oauth-login", OAUTH_POPUP_FEATURES);
    } catch (error: unknown) {
      logError("connector-login.popup_open_failed", {
        message: error instanceof Error ? error.message : String(error)
      });
    }

    void (async () => {
      try {
        const authorization: AuthorizationCodeResult = await requestAuthorizationCode(
          authorizeUrl,
          clientId,
          scope,
          popup,
          (authUrl: string, useCode) => {
            setResultMessage(resultEl, null);
            setStatus("Open the login URL to continue.");
            renderManualLoginFallback(resultEl, authUrl, useCode);
          }
        );

        logInfo("connector-login.code_received", { tokenUrl, redirectUri: authorization.redirectUri });
        setStatus("Exchanging the authorization code...");

        const tokenResult: unknown = await executeBoomiRequestLogged(
          "connector-login.token",
          buildAuthorizationCodeTokenRequest(tokenUrl, clientId, clientSecret, authorization),
          "Exchanging the authorization code..."
        );

        clearManualLoginFallback(resultEl);
        applyConnectorLoginToken(tokenResult, accessTokenInput, resultEl, tokenUrl);
      } catch (error: unknown) {
        const detail = describeBoomiError(error);
        // The redirect_uri is the usual culprit, and the message Salesforce
        // sends back does not say which one it expected.
        const hint = /redirect_uri|invalid_grant/i.test(detail)
          ? ` Check that "${getOAuthRedirectUri()}" is registered as a Callback URL on the connected app.`
          : /invalid_client/i.test(detail)
            ? " Check the clientId, and that the connected app lives in the org this connection points at."
            : "";

        setResultMessage(resultEl, false, `Login failed — ${detail}.${hint}`);
        handleBoomiActionError("Connector login", error);
      }

      loginBtn.disabled = false;
    })();
  }

  function readConnectorValues(fields: OAuthField[], inputs: HTMLInputElement[]): OAuthField[] {
    return fields.map((field, index) => {
      const input = inputs[index];
      return { ...field, value: input ? input.value.trim() : field.value };
    });
  }

  // The copy gets a connector of its own so editing its credentials can never
  // reach the source process's connection. A process without an OAuth2
  // connector simply copies on its own.
  async function copyProcessConnection(processXml: string, newName: string): Promise<CopiedConnection> {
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

  function handleCopyProcessConfirm(
    item: XeroProcessItem,
    nameInput: HTMLInputElement,
    mode: CopyPanelMode,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onSuccess: (outcome: CopyProcessOutcome) => void
  ): void {
    const newName = nameInput.value.trim() || nameInput.placeholder || `${item.name} Copy`;
    const sourceLabel = mode === "create" ? `template "${item.name}"` : `"${item.name}"`;

    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    resultEl.parentElement?.parentElement?.querySelector(":scope > .license-free-list")?.remove();
    setStatus(`Copying ${sourceLabel}...`);

    void (async () => {
      try {
        const processXml: unknown = await executeBoomiRequestLogged(
          "copy-process.process-get",
          buildComponentGetRequest(item.id),
          `Copying ${sourceLabel}...`
        );

        if (typeof processXml !== "string") {
          throw new Error("Unexpected component response format.");
        }

        // Create Connection always shares the template's connector. Copy
        // Process does too when the copied row itself shares a template's;
        // a connection with its own connector still gets a separate copy.
        let sourceConnectionId = "";
        try {
          sourceConnectionId = extractConnectionId(processXml);
        } catch {
          // No connector in this process.
        }
        let connectionUsers: ConnectionUser[] | null = null;
        let sharedConnection = mode === "create" && !!sourceConnectionId;
        if (mode === "copy" && sourceConnectionId) {
          connectionUsers = await findConnectionUsers(sourceConnectionId);
          sharedConnection = connectionUsers.some((user) => user.id !== item.id && isTemplateProcess(user.name));
        }

        // A connection takes a Standard license when it is first deployed.
        // Without a free one the copy would be created and routed but never
        // live, so stop before creating anything — unless the copy shares a
        // connection that is already live, which needs no further license.
        const licenses = await getFreeStandardLicenses();
        logInfo("copy-process.license_check", licenses || { unknown: true });
        let needsLicense = !!licenses && licenses.free <= 0;
        if (needsLicense && sharedConnection) {
          const users: ConnectionUser[] = connectionUsers || (await findConnectionUsers(sourceConnectionId));
          const deployed: Set<string> = await loadDeployedProcessIds();
          needsLicense = !users.some((user) => deployed.has(user.id));
        }
        if (licenses && needsLicense) {
          setResultMessage(
            resultEl,
            "warning",
            `No free Standard connector license: ${licenses.used} of ${licenses.purchased} in use. ` +
              "Undeploy a connection you no longer need (below, or in Boomi), then try again. Nothing was created."
          );
          showLicenseFreeingList(resultEl, () => {
            setResultMessage(resultEl, true, "A license is free now. Click Confirm again.");
          });
          setStatus("Ready.");
          confirmBtn.disabled = false;
          return;
        }

        // An own connection is copied first so the process copy can be created
        // already pointing at it. A shared one is left alone: with no new id,
        // buildCopyProcessXml keeps the source's connectionId.
        const connection: CopiedConnection = sharedConnection
          ? { sourceConnectionId, newConnectionId: null, sourceConnectionXml: null }
          : await copyProcessConnection(processXml, newName);

        const copyXml = buildCopyProcessXml(
          processXml,
          newName,
          connection.sourceConnectionId,
          connection.newConnectionId,
          { mode: mode === "create" ? "create" : "copy", name: item.name, id: item.id }
        );

        const createResult: unknown = await executeBoomiRequestLogged(
          "copy-process.process-create",
          buildComponentCreateRequest(copyXml),
          `Creating "${newName}"...`
        );

        if (typeof createResult !== "string") {
          throw new Error("Unexpected create-component response format.");
        }

        const newComponentId = extractComponentId(createResult);
        logInfo("process.copy.created", {
          sourceId: item.id,
          newName,
          newComponentId,
          sourceConnectionId: connection.sourceConnectionId,
          newConnectionId: connection.newConnectionId
        });

        const packageResult: unknown = await executeBoomiRequestLogged(
          "copy-process.package",
          buildPackagedComponentRequest(newComponentId),
          `Packaging "${newName}"...`
        );

        logInfo("process.copy.packaged", { newComponentId, packageResult });
        setResultMessage(
          resultEl,
          true,
          sharedConnection
            ? `Created "${newName}" using the template's connector and packaged it (v1.0.0).`
            : connection.newConnectionId
            ? `Created "${newName}" with its own connector and packaged it (v1.0.0).`
            : `Created "${newName}" and packaged it (v1.0.0).`
        );
        setStatus("Ready.");
        logInfo("process.copy.success", {
          sourceId: item.id,
          sourceName: item.name,
          newName,
          newComponentId,
          newConnectionId: connection.newConnectionId
        });
        // Not refreshing the list here — that would re-render the whole row
        // and destroy the panel the later stages live in.
        onSuccess({
          newComponentId,
          newConnectionId: connection.newConnectionId,
          sourceConnectionXml: connection.sourceConnectionXml,
          sharedConnection
        });
      } catch (error: unknown) {
        setResultMessage(resultEl, false, "Copy failed. Check browser console for details.");
        handleBoomiActionError("Copy process", error);
      }

      confirmBtn.disabled = false;
    })();
  }

  // A copy whose process deploy was rejected (usually the license limit) is
  // already packaged and routed; once a license is freed, deploying that same
  // package is all that is missing. The gateway was redeployed already.
  function appendRetryProcessDeployButton(
    resultEl: HTMLElement,
    processComponentId: string,
    packageId: string,
    environmentId: string
  ): void {
    const message = resultEl.textContent || "";
    const retryBtn = document.createElement("button");
    retryBtn.type = "button";
    retryBtn.textContent = "Deploy again";
    retryBtn.style.marginLeft = "8px";
    retryBtn.addEventListener("click", () => {
      retryBtn.disabled = true;
      setStatus("Deploying the copied process...");
      void (async () => {
        try {
          const deployResult: unknown = await executeBoomiRequestLogged(
            "copy-connector.process-retry.deploy",
            buildDeployedPackageRequest(environmentId, packageId, "Deploying copied process via API (retry)"),
            "Deploying the copied process..."
          );
          const retry = describeDeployOutcome(deployResult);
          logInfo("copy-connector.process-retry", { processComponentId, packageId, ...retry });
          if (retry.deployed) {
            setResultMessage(resultEl, true, "Process deployed. The endpoint is live.");
          } else {
            setResultMessage(
              resultEl,
              "warning",
              `Still not deployed${retry.message ? `: ${retry.message}` : "."} Free a Standard connector license, then try again.`
            );
            appendRetryProcessDeployButton(resultEl, processComponentId, packageId, environmentId);
          }
        } catch (error: unknown) {
          setResultMessage(resultEl, false, message);
          handleBoomiActionError("Deploy copied process", error);
          appendRetryProcessDeployButton(resultEl, processComponentId, packageId, environmentId);
        }
        setStatus("Ready.");
      })();
    });
    resultEl.appendChild(retryBtn);
  }

  // Stage 3, the last confirm: write the typed-in OAuth2 values to the copied
  // connection, then package and deploy both the copied process and the API
  // gateway the new route was added to — until that redeployment the route and
  // the copy exist only as saved components, not as anything callable.
  function handleCopyConnectorConfirm(
    connectionId: string,
    processComponentId: string,
    gateway: ApiGateway | null,
    fields: OAuthField[],
    packageVersion: string,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): void {
    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus("Updating the copied connector...");

    void (async () => {
      try {
        const connectionXml: unknown = await executeBoomiRequestLogged(
          "copy-connector.connection-get",
          buildComponentGetRequest(connectionId),
          "Updating the copied connector..."
        );

        if (typeof connectionXml !== "string") {
          throw new Error("Unexpected connection response format.");
        }

        await executeBoomiRequestLogged(
          "copy-connector.connection-update",
          buildComponentPostRequest(connectionId, buildUpdatedConnectionXml(connectionXml, fields)),
          "Updating the copied connector..."
        );

        logInfo("copy-connector.update.success", { connectionId, processComponentId });

        let outcome: false | { processDeploy: DeployOutcome; gatewayDeploy: DeployOutcome; processPackageId: string; environmentId: string };

        if (!gateway || !gateway.environmentId) {
          // Nothing to deploy into: package the copy so it is at least
          // deployable by hand.
          logError("copy-connector.deploy.skipped", {
            processComponentId,
            reason: gateway ? "Deployment/query returned no environmentId." : "API endpoint stage has not run."
          });
          setStatus("Packaging the copied process...");

          await executeBoomiRequestLogged(
            "copy-connector.package-process",
            buildPackagedComponentRequest(processComponentId, packageVersion),
            "Packaging the copied process..."
          );

          outcome = false;
        } else {
          const environmentId = gateway.environmentId;
          setStatus("Deploying the copied process...");

          // The copy has to be deployed in its own right; deploying the gateway
          // does not carry the processes its routes point at.
          const { packageId: processPackageId, deployResult: processDeployResult } = await packageAndDeployComponent(
            "copy-connector.process",
            processComponentId,
            environmentId,
            "Deploying copied process via API",
            "Deploying the copied process...",
            packageVersion
          );
          const processDeploy = describeDeployOutcome(processDeployResult);

          if (!processDeploy.deployed) {
            logError("copy-connector.process_deploy_failed", {
              processComponentId,
              message: processDeploy.message || null
            });
          }

          setStatus("Redeploying the API gateway...");

          // No version here on purpose — the gateway already has packages,
          // and a packageVersion that exists is rejected.
          const { deployResult: gatewayDeployResult } = await packageAndDeployComponent(
            "copy-connector.gateway",
            gateway.componentId,
            environmentId,
            "Redeploying API Service via API",
            "Redeploying the API gateway..."
          );

          outcome = {
            processDeploy,
            gatewayDeploy: describeDeployOutcome(gatewayDeployResult),
            processPackageId,
            environmentId
          };
        }

        if (outcome === false) {
          setResultMessage(
            resultEl,
            true,
            `Connector updated and process packaged (v${packageVersion}). Deployment skipped — no environment found.`
          );
        } else if (!outcome.processDeploy.deployed) {
          // The gateway redeploy went through, but the process behind the new
          // route never deployed (license limit, atom offline, ...), so the
          // endpoint answers nothing. Yellow, not green: created ≠ live.
          setResultMessage(
            resultEl,
            "warning",
            `Connection created and API route added, but the process was NOT deployed` +
              (outcome.processDeploy.message ? `: ${outcome.processDeploy.message}` : ".") +
              " The endpoint is not live — free a Standard connector license (undeploy an unused process or connection), then click Deploy again."
          );
          appendRetryProcessDeployButton(resultEl, processComponentId, outcome.processPackageId, outcome.environmentId);
        } else if (!outcome.gatewayDeploy.deployed) {
          setResultMessage(
            resultEl,
            "warning",
            `Connection created and process deployed, but the API gateway redeploy was rejected` +
              (outcome.gatewayDeploy.message ? `: ${outcome.gatewayDeploy.message}` : ".") +
              " Redeploy the API Service in Boomi for the endpoint to go live."
          );
        } else {
          setResultMessage(
            resultEl,
            true,
            `Connector updated, process packaged (v${packageVersion}) and both it and the API gateway redeployed.`
          );
        }
        setStatus("Ready.");
      } catch (error: unknown) {
        setResultMessage(resultEl, false, "Connector update failed. Check browser console for details.");
        handleBoomiActionError("Update copied connector", error);
      }

      confirmBtn.disabled = false;
    })();
  }

  // Stage 2 of Create Connection, once the route is saved: deploy the new
  // process and redeploy the gateway so the connection is live straight away
  // instead of sitting at "Not deployed" until the credentials stage. The
  // credentials stage still repackages and redeploys, which is what makes the
  // typed-in values take effect. Never throws: a failure is reported in the
  // panel and the credentials stage can still be used.
  async function deployNewConnection(
    processComponentId: string,
    gateway: ApiGateway | null,
    resultEl: HTMLElement,
    sharedConnection: boolean
  ): Promise<void> {
    if (!gateway || !gateway.environmentId) {
      logError("create-connection.deploy.skipped", {
        processComponentId,
        reason: gateway ? "Deployment/query returned no environmentId." : "API endpoint stage has not run."
      });
      setResultMessage(resultEl, "warning", "Route added, but there is no environment to deploy into, so the connection is not live.");
      return;
    }

    try {
      setStatus("Deploying the new connection...");
      const { packageId, deployResult } = await packageAndDeployComponent(
        "create-connection.process",
        processComponentId,
        gateway.environmentId,
        "Deploying new connection via API",
        "Deploying the new connection..."
      );
      const processDeploy = describeDeployOutcome(deployResult);

      if (!processDeploy.deployed) {
        logError("create-connection.process_deploy_failed", { processComponentId, message: processDeploy.message || null });
        setResultMessage(
          resultEl,
          "warning",
          `Route added, but the process was NOT deployed${processDeploy.message ? `: ${processDeploy.message}` : "."}` +
            " Free a Standard connector license, then click Deploy again."
        );
        appendRetryProcessDeployButton(resultEl, processComponentId, packageId, gateway.environmentId);
        return;
      }

      setStatus("Redeploying the API gateway...");
      // No version: the gateway already has packages and an existing version is rejected.
      const { deployResult: gatewayDeployResult } = await packageAndDeployComponent(
        "create-connection.gateway",
        gateway.componentId,
        gateway.environmentId,
        "Redeploying API Service via API",
        "Redeploying the API gateway..."
      );
      const gatewayDeploy = describeDeployOutcome(gatewayDeployResult);

      if (!gatewayDeploy.deployed) {
        logError("create-connection.gateway_deploy_failed", { message: gatewayDeploy.message || null });
        setResultMessage(
          resultEl,
          "warning",
          `Process deployed, but the API gateway redeploy was rejected${gatewayDeploy.message ? `: ${gatewayDeploy.message}` : "."}` +
            " Redeploy the API Service in Boomi for the endpoint to go live."
        );
        return;
      }

      logInfo("create-connection.deployed", { processComponentId, environmentId: gateway.environmentId });
      setResultMessage(
        resultEl,
        true,
        sharedConnection
          ? "Route added and the connection is deployed. It uses the template's login, so there is nothing else to enter."
          : "Route added and the connection is deployed. Enter its credentials below to make it usable."
      );
    } catch (error: unknown) {
      setResultMessage(resultEl, "warning", `Route added, but deploying failed — ${describeBoomiError(error)}`);
      handleBoomiActionError("Deploy new connection", error);
    }

    setStatus("Ready.");
  }

  function handleAddApiEndpointConfirm(
    item: XeroProcessItem,
    copiedComponentId: string,
    context: ProviderContext,
    urlPathInput: HTMLInputElement,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onSuccess: (gateway: ApiGateway) => void
  ): void {
    const newUrlPath = urlPathInput.value.trim() || urlPathInput.placeholder;

    if (!newUrlPath) {
      setResultMessage(resultEl, false, "Enter a urlPath for the new endpoint.");
      return;
    }

    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus("Finding the account's API gateway...");

    // Load Connection has usually resolved the gateway already; ensureApiGateway
    // reuses that, and creates the one shared API Service the first time.
    void (async () => {
      try {
        const gateway: ApiGateway = await ensureApiGateway("add-api-endpoint", "Finding the account's API gateway...");
        const webserviceComponentId = gateway.componentId;
        setStatus("Adding the new route...");

        const webserviceXml: unknown = await executeBoomiRequestLogged(
          "add-api-endpoint.webservice-get",
          buildComponentGetRequest(webserviceComponentId),
          "Adding the new route..."
        );

        if (typeof webserviceXml !== "string") {
          throw new Error("Unexpected webservice component response format.");
        }

        // The gateway's base URL is /ws/rest/<accountId> (the webservice's
        // own urlPath), and every route lives under it. If this urlPath
        // already exists, saving another route with the same path makes the
        // endpoint ambiguous — the gateway can resolve it to the OLD
        // process instead of the new copy. Tell the user it already exists
        // and stop, rather than deploying a duplicate.
        const duplicateRoute = collectApiRoutes(webserviceXml).find((route) => route.urlPath === newUrlPath);

        if (duplicateRoute) {
          const existingEndpointUrl = `${getApiGatewayAccountUrl()}/${newUrlPath}`;
          logInfo("api-endpoint.create.duplicate_stopped", {
            gatewayComponentId: webserviceComponentId,
            newUrlPath,
            existingProcessId: duplicateRoute.processId,
            existingEndpointUrl
          });
          setResultMessage(
            resultEl,
            false,
            `The route "${newUrlPath}" already exists at ${existingEndpointUrl} ` +
              `(process ${duplicateRoute.processId}). Nothing was added.`
          );
          setStatus("Ready.");
          // Duplicate urlPath — the duplicate guard already told the user the
          // route exists; stop without touching the gateway or redeploying.
        } else {
          const mergedXml = buildAddApiRouteXml(
            webserviceXml,
            getRouteTemplateProcessId(item, context),
            copiedComponentId,
            newUrlPath,
            context.tag
          );

          // One route pointing at a deleted process makes Boomi reject the
          // whole Component update (400 "Component <id> is deleted"), which
          // surfaced as the misleading "gateway did not keep the route"
          // message. Prune those dead routes from the same payload so the
          // save succeeds — the endpoints are dead already, their processes
          // no longer exist.
          const staleRoutes: ApiRoute[] = await findStaleRoutes(
            collectApiRoutes(mergedXml),
            "add-api-endpoint.stale-route-check",
            "Adding the new route..."
          );

          let updatedXml = mergedXml;

          if (staleRoutes.length) {
            const pruned = buildRemoveApiRoutesXml(
              updatedXml,
              staleRoutes.map((stale) => stale.processId)
            );
            updatedXml = pruned.xml;
            logInfo("add-api-endpoint.stale_routes_pruned", {
              prunedUrlPaths: pruned.removedUrlPaths,
              prunedProcessIds: staleRoutes.map((stale) => stale.processId)
            });
            setStatus(
              `Removing ${staleRoutes.length} dead route(s) (${staleRoutes
                .map((stale) => stale.urlPath)
                .join(", ")}) that point at deleted processes...`
            );
          }

          await executeBoomiRequestLogged(
            "add-api-endpoint.webservice-update",
            buildComponentPostRequest(webserviceComponentId, updatedXml),
            "Adding the new route..."
          );

          const verifyXml: unknown = await executeBoomiRequestLogged(
            "add-api-endpoint.webservice-verify",
            buildComponentGetRequest(webserviceComponentId),
            `Verifying the API endpoint "${newUrlPath}"...`
          );

          if (typeof verifyXml !== "string") {
            throw new Error("Unexpected webservice component response format.");
          }

          // A route Boomi declined to store leaves no error behind — the
          // next stage would redeploy the gateway and the old endpoint
          // would answer as if nothing had been added. Reading it back is
          // the only way to tell the difference.
          const saved = collectApiRoutes(verifyXml).find(
            (route) => route.processId === copiedComponentId && route.urlPath === newUrlPath
          );

          if (!saved) {
            logError("api-endpoint.create.not_saved", {
              gatewayComponentId: webserviceComponentId,
              copiedComponentId,
              newUrlPath,
              savedVersion: getComponentVersion(verifyXml),
              routesReadBack: collectApiRoutes(verifyXml).map((route) => ({
                processId: route.processId,
                urlPath: route.urlPath
              }))
            });
            throw new Error(
              `The API gateway did not keep the route "${newUrlPath}". Nothing was added, ` +
                "so redeploying now would leave the old endpoint in place."
            );
          }

          setResultMessage(resultEl, true, `Added API endpoint "${newUrlPath}".`);
          setStatus("Ready.");
          logInfo("api-endpoint.create.success", { sourceProcessId: item.id, copiedComponentId, newUrlPath });
          // The route only goes live once the gateway is redeployed, which the
          // connector stage does after it has the credentials.
          onSuccess(gateway);
        }
      } catch (error: unknown) {
        setResultMessage(resultEl, false, `Add API endpoint failed — ${describeBoomiError(error)}`);
        handleBoomiActionError("Add API endpoint", error);
      }

      confirmBtn.disabled = false;
    })();
  }

  function loadXeroCredentials(item: XeroProcessItem): void {
    // Collapse whatever the previously selected connection showed.
    clearOAuthForm();
    hideConnectorMessage();
    currentUploadHeaderNames = [];
    setBusyState(true);
    setStatus("In progress");

    void (async () => {
      try {
        const componentXml: unknown = await executeBoomiRequest(buildComponentGetRequest(item.id), "In progress");

        if (typeof componentXml !== "string") {
          throw new Error("Unexpected component response format.");
        }

        const connectionId = extractConnectionId(componentXml);
        console.log("[custom-ui-dev] xero component XML", componentXml);

        try {
          currentProcessScriptText = extractProcessScriptText(componentXml);
          currentUploadHeaderNames = extractDynamicHeaderNames(currentProcessScriptText);
        } catch (error: unknown) {
          currentProcessScriptText = "";
          currentUploadHeaderNames = [];
          logError("upload.headers.discover_failed", {
            processName: item.name,
            message: error instanceof Error ? error.message : String(error)
          });
        }

        logInfo("upload.headers.discovered", {
          processName: item.name,
          headers: currentUploadHeaderNames
        });

        const connectionXml: unknown = await executeBoomiRequest(buildComponentGetRequest(connectionId), "In progress");

        if (typeof connectionXml !== "string") {
          throw new Error("Unexpected connection response format.");
        }

        console.log("[custom-ui-dev] xero connection XML", connectionXml);

        currentConnectionId = connectionId;
        currentConnectorOwnership = "unknown";
        currentConnectionXml = connectionXml;
        currentProcessId = item.id;

        // The API URLs show straight away; the credentials stay behind the
        // "Show Connector" button, and only when there are any.
        const encryptedStatus = extractOAuthEncryptedStatus(connectionXml);
        renderConnectionView(encryptedStatus.isConfigured);

        logInfo("connection.loaded", {
          processName: item.name,
          processId: item.id,
          connectionId,
          accessTokenIsSet: encryptedStatus.accessTokenIsSet,
          clientSecretIsSet: encryptedStatus.clientSecretIsSet
        });
      } catch (error: unknown) {
        handleBoomiActionError("Load credentials", error);
      }

      setBusyState(false);
    })();
  }

  function deepParse(value: any): any {
    if (typeof value === 'string') {
      try {
        return deepParse(JSON.parse(value))
      } catch {
        return value // plain string, not JSON — keep it as is
      }
    }
    if (Array.isArray(value)) return value.map(deepParse)
    if (value && typeof value === 'object') {
      return Object.fromEntries(
        Object.entries(value).map(([k, v]) => [k, deepParse(v)]),
      )
    }
    return value
}


  // The routes the gateway publishes for the selected provider, read from the
  // API Service component itself so a route counts as soon as it exists,
  // without waiting for openapi.json to be regenerated.
  async function loadApiRoutes(tag: string, stepPrefix: string, pendingMessage: string): Promise<ApiRoute[]> {
    if (!tag) {
      return [];
    }

    // ensureApiGateway (not bare findApiGateway) so Create Connection/Template
    // auto-create and deploy the shared "API Service [accountId]" when the
    // account has no live gateway, instead of failing with "No deployed API
    // gateway found". With an existing (or cached) gateway it behaves exactly
    // like findApiGateway: validate, re-discover if stale, reuse if present.
    const gateway: ApiGateway = await ensureApiGateway(stepPrefix, pendingMessage);
    const webserviceXml: unknown = await executeBoomiRequestLogged(
      `${stepPrefix}.webservice-get`,
      buildComponentGetRequest(gateway.componentId),
      pendingMessage
    );

    if (typeof webserviceXml !== "string") {
      throw new Error("Unexpected webservice component response format.");
    }

    const wantedTag = tag.trim().toLowerCase();
    const routes = collectApiRoutes(webserviceXml).filter(
      (route) => route.objectName.trim().toLowerCase() === wantedTag
    );

    logInfo("processes.routes_found", {
      provider: tag,
      routes: routes.map((route) => ({ urlPath: route.urlPath, processId: route.processId }))
    });

    return routes;
  }

  // Fetches the {id, name} of each routed process, which is what the results
  // list and the copy panels are built from.
  async function loadProcessesByIds(processIds: string[], stepPrefix: string, pendingMessage: string): Promise<XeroProcessItem[]> {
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
  async function loadProcessesByComponentIds(componentIds: string[], stepPrefix: string, pendingMessage: string): Promise<XeroProcessItem[]> {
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

  // Every process the gateway routes to for the selected provider.
  function loadXeroProcesses(): void {
    clearXeroResults();

    const tag = getSelectedProviderTag();

    if (!tag) {
      renderXeroProcessList([]);
      setStatus("Select a provider first.");
      return;
    }

    setBusyState(true);
    setStatus("In progress");

    void (async () => {
      try {
        const routes: ApiRoute[] = await loadApiRoutes(tag, "load-processes", "In progress");
        currentApiRoutes = routes;
        const processIds = Array.from(new Set(routes.map((route) => route.processId)));

        if (!processIds.length) {
          renderXeroProcessList([]);
          setStatus(`No API routes published for ${getSelectedProvider()}.`);
        } else {
          const items = await loadProcessesByIds(processIds, "load-processes", "In progress");

          // Templates back "Create Connection"; they are not connections the
          // user works with, so they stay out of the list. Their routes remain
          // in currentApiRoutes, which is what template resolution reads.
          const hidden = items.filter((item) => isTemplateProcess(item.name));
          const visible = items.filter((item) => !isTemplateProcess(item.name));

          if (hidden.length) {
            logInfo("processes.templates_hidden", { hidden: hidden.map((item) => item.name) });
          }

          await attachProcessDates(visible, "In progress");
          renderXeroProcessList(visible);

          if (visible.length) {
            setStatus("Select a process");
          } else if (hidden.length) {
            // A provider whose only processes are templates has nothing to
            // load yet — say that rather than implying the lookup failed.
            setStatus(
              `Only a template exists for ${getSelectedProvider()} — use Create Connection to add one.`
            );
          } else {
            setStatus("No matching processes found.");
          }
        }
      } catch (error: unknown) {
        handleBoomiActionError("Load processes", error);
      }

      setBusyState(false);
    })();
  }

  function handleOAuthUpdate(): void {
    if (!currentConnectionId || !currentConnectionXml) {
      setStatus("No connection loaded. Select a connection first.");
      return;
    }
    if (currentConnectorOwnership !== "own") {
      setStatus("This connector belongs to a template. Change it on the template.");
      return;
    }

    const connectionId = currentConnectionId;
    const processId = currentProcessId;
    const fields = readOAuthFieldValues();

    let updatedXml: string;
    try {
      updatedXml = buildUpdatedConnectionXml(currentConnectionXml, fields);
    } catch (error: unknown) {
      const typedError = error as { message?: string };
      setStatus(`Error building update: ${typedError && typedError.message ? typedError.message : String(error)}`);
      return;
    }

    setBusyState(true);
    setStatus("Updating connection...");

    void (async () => {
      try {
        await executeBoomiRequestLogged(
          "connection-update.post",
          buildComponentPostRequest(connectionId, updatedXml),
          "Updating connection..."
        );

        // Read back rather than caching what was sent: Boomi returns the
        // secrets re-encrypted, and the form should show what is stored.
        const connectionXml: unknown = await executeBoomiRequestLogged(
          "connection-update.reread",
          buildComponentGetRequest(connectionId),
          "Updating connection..."
        );

        if (typeof connectionXml === "string") {
          currentConnectionXml = connectionXml;

          const encryptedStatus = extractOAuthEncryptedStatus(connectionXml);
          logInfo("connection.update.stored", {
            connectionId,
            accessTokenIsSet: encryptedStatus.accessTokenIsSet,
            clientSecretIsSet: encryptedStatus.clientSecretIsSet
          });

          try {
            renderOAuthFields(extractOAuthFields(connectionXml));
            appendMicrosoftConnectionGuide(oauthFieldListEl, connectionXml, connectionId);
          } catch (error: unknown) {
            logError("connection.update.rerender_failed", {
              message: error instanceof Error ? error.message : String(error)
            });
          }
        }

        logInfo("connection.update.success", { connectionId });

        if (!processId) {
          setStatus("Connection updated successfully.");
        } else {
          // The connector lives inside this process — repackage it so the
          // updated connection is actually deployable, not just saved.
          // Packaging alone changes nothing at runtime: the environment keeps
          // running the version it was last deployed with (old url, old
          // token). Deploy the new package so the saved values take effect.
          if (currentEnvironment) {
            setStatus("Packaging and deploying process...");
            const { deployResult } = await packageAndDeployComponent(
              "connection.update",
              processId,
              currentEnvironment.id,
              "Redeployed after the connection was updated",
              "Packaging and deploying process..."
            );
            const outcome = describeDeployOutcome(deployResult);
            logInfo("connection.update.deployed", { connectionId, processId, ...outcome });
            setStatus(
              outcome.deployed
                ? "Connection updated, process packaged and redeployed successfully."
                : {
                    stage: "error",
                    message: `Connection updated and process packaged, but it was not deployed: ${outcome.message || "Boomi rejected the deployment."}`
                  }
            );
          } else {
            setStatus("Packaging process...");
            const packageResult: unknown = await executeBoomiRequest(
              buildPackagedComponentRequest(processId),
              "Packaging process..."
            );
            logInfo("connection.update.packaged", { connectionId, processId, packageResult });
            setStatus("Connection updated and process packaged successfully.");
          }
        }
      } catch (error: unknown) {
        handleBoomiActionError("Update connection", error);
      }

      setBusyState(false);
    })();
  }

  // Same client-credentials exchange the Create Connection panel uses, run
  // against the connection currently loaded on the Settings tab.
  function handleOAuthLogin(): void {
    if (!oauthLoginBtn || !oauthLoginResultEl) {
      return;
    }

    const accessTokenIndex = oauthFields.findIndex(
      (field) => field.source === "credentials" && field.attribute === "accessToken"
    );
    const accessTokenInput = accessTokenIndex >= 0 ? oauthFieldInputs[accessTokenIndex] : null;

    if (!accessTokenInput) {
      setResultMessage(oauthLoginResultEl, false, "This connector has no accessToken field.");
      return;
    }

    handleConnectorLogin(
      oauthFields,
      oauthFieldInputs,
      accessTokenInput,
      oauthLoginBtn as HTMLButtonElement,
      oauthLoginResultEl
    );
  }

  // Renders the API URLs for the selected provider, plus either the button that
  // reveals the connector fields or the "no connector" notice.
  function renderConnectionView(hasConnector: boolean): void {
    if (!currentConnectionXml) {
      setStatus("No connection loaded. Select a connection first.");
      return;
    }

    const tag = getSelectedProviderTag();
    // Only the routes that invoke the process on screen. Listing every route
    // the provider publishes put the template's endpoint on a brand new
    // connection — and, worse, wired its Update button to the template's
    // route, so renaming there would have moved the template's own URL.
    const processRoutes = currentApiRoutes.filter((route) => route.processId === currentProcessId);

    renderApiUrlRows(getApiServerUrl(openApiSpec), buildRouteOperations(processRoutes, tag), {
      tag,
      label: getSelectedProvider(),
      // The full list: renaming has to be able to see a clash with any other
      // endpoint on the gateway, not just this connection's.
      routes: currentApiRoutes
    });

    // hasConnector only says whether the credentials are *set*. A connection
    // with an OAuth 2.0 block but no token yet — every connection this app
    // creates starts that way — still needs its fields and the Login button,
    // or there is no way to give it one.
    let fields: OAuthField[];

    try {
      fields = extractOAuthFields(currentConnectionXml);
    } catch (error: unknown) {
      // No OAuth 2.0 settings at all: nothing to show or log in with.
      logInfo("connection.no_oauth_settings", {
        message: error instanceof Error ? error.message : String(error)
      });
      renderOAuthFields([]);
      showOAuthConnectionForm();
      hideTokenStatus();
      showConnectorMessage(NO_OAUTH_CONNECTOR_LABEL);
      setStatus(NO_OAUTH_CONNECTOR_LABEL);
      return;
    }

    renderOAuthFields(fields);
    appendMicrosoftConnectionGuide(oauthFieldListEl, currentConnectionXml, componentIdOf(currentConnectionXml));
    showOAuthConnectionForm();
    showConnectorToggle();

    hideConnectorMessage();
    renderTokenStatus(currentConnectionXml, currentConnectionId || "");
    setStatus(hasConnector ? "Connection loaded." : "Connection loaded — checking its token...");
  }

  // ── Token status ──────────────────────────────────────────────────────────
  //
  // One line under the connection saying whether its OAuth2 token is there:
  //   ready    – a token is saved (on this connection, or on the template's
  //              connection it shares an Access Token Key with)
  //   missing  – no connection with this key has one; Generate in Boomi
  //   refused  – a Test Upload just came back with Salesforce refusing it
  // Boomi never returns the token, only an "is set" flag, so "ready" means
  // saved, not proven; only a refused upload shows it has stopped working.

  type TokenState = "checking" | "ready" | "missing" | "refused";

  type TokenHolder = { id: string; name: string; savedAt: string };

  // What one status line shows. Kept per element, because the Settings form
  // and the template panel each have their own line.
  interface TokenStatusView {
    connectionId: string;
    connectionXml: string;
    accessTokenKey: string;
    holder: TokenHolder | null;
    state: TokenState;
    // Show a "Generate in Boomi" button when there is no usable token. Used by
    // the template panel, where Generate is the main next step.
    generateButton: boolean;
  }

  const tokenStatusViews = new WeakMap<HTMLElement, TokenStatusView>();

  // The Settings line's view, used by the gateway Test Upload to mark the
  // token refused and to record the test result.
  function getSettingsTokenView(): TokenStatusView | null {
    const el = document.getElementById("token-status");
    return el ? tokenStatusViews.get(el) || null : null;
  }

  // The last Test Upload through the gateway, per token holder, so the status
  // shows real evidence ("succeeded 5 min ago") rather than only "saved".
  // Kept in this browser only.
  function readLastTokenTest(holderId: string): { ok: boolean; at: string } | null {
    try {
      const raw = window.localStorage.getItem(`token-test:${holderId}`);
      return raw ? (JSON.parse(raw) as { ok: boolean; at: string }) : null;
    } catch {
      return null;
    }
  }

  function recordTokenTest(ok: boolean): void {
    const view = getSettingsTokenView();
    const holderId = view ? (view.holder ? view.holder.id : view.connectionId) : "";
    if (!holderId) {
      return;
    }
    try {
      window.localStorage.setItem(`token-test:${holderId}`, JSON.stringify({ ok, at: new Date().toISOString() }));
    } catch {
      // Storage can be blocked in a sandboxed frame; the line just shows less.
    }
  }

  function formatAgo(iso: string): string {
    const ms = Date.now() - new Date(iso).getTime();
    if (!Number.isFinite(ms) || ms < 0) {
      return "";
    }
    const minutes = Math.round(ms / 60000);
    if (minutes < 1) {
      return "just now";
    }
    if (minutes < 60) {
      return `${minutes} min ago`;
    }
    const hours = Math.round(minutes / 60);
    return hours < 48 ? `${hours} h ago` : formatSavedAt(iso);
  }

  function ensureTokenStatusEl(): HTMLElement | null {
    let el = document.getElementById("token-status");
    if (!el && connectorMessageEl && connectorMessageEl.parentElement) {
      el = document.createElement("div");
      el.id = "token-status";
      el.className = "form-row";
      connectorMessageEl.parentElement.insertBefore(el, connectorMessageEl.nextSibling);
    }
    return el;
  }

  function formatSavedAt(savedAt: string): string {
    const date = savedAt ? new Date(savedAt) : null;
    return date && !Number.isNaN(date.getTime())
      ? date.toLocaleString(undefined, { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" })
      : "";
  }

  // The Settings line, used from the gateway Test Upload.
  function setTokenStatus(state: TokenState): void {
    const el = ensureTokenStatusEl();
    const view = el ? tokenStatusViews.get(el) : null;
    if (el && view) {
      view.state = state;
      paintTokenStatus(el);
    }
  }

  // What the provider's app has to allow before Generate can succeed. A wrong
  // or missing callback URL is the usual failure: the provider answers
  // "redirect_uri_mismatch" / "redirect_uri must match configuration" on its
  // login page, and nothing can be fixed from this side.
  function buildProviderSetupHint(connectionXml: string): HTMLElement {
    const callbackUrl = getBoomiOAuthCallbackUrl();
    const isSalesforce = /salesforce\.com/i.test(connectionXml);
    const details = document.createElement("details");
    details.style.cssText = "margin-top: 8px; font-size: 12px; line-height: 1.5;";
    const summary = document.createElement("summary");
    summary.style.cursor = "pointer";
    summary.textContent = `Before you Generate: what the ${isSalesforce ? "Salesforce" : "provider"} app needs (fixes "redirect_uri_mismatch")`;
    details.appendChild(summary);

    const list = document.createElement("ol");
    list.style.cssText = "margin: 6px 0 0 18px; padding: 0;";
    const addItem = (build: (item: HTMLElement) => void): void => {
      const item = document.createElement("li");
      build(item);
      list.appendChild(item);
    };

    addItem((item) => {
      item.textContent = isSalesforce
        ? "In Salesforce Setup open the app that owns this Client ID (External Client App Manager, or App Manager for a Connected App) and go to its OAuth settings."
        : "Open the provider's app that owns this Client ID and go to its OAuth settings.";
    });
    addItem((item) => {
      item.append("Add this exact URL to its Callback URL list, on its own line, with no trailing slash or space: ");
      const code = document.createElement("code");
      code.textContent = callbackUrl;
      item.appendChild(code);
      item.append(" ");
      const copyBtn = document.createElement("button");
      copyBtn.type = "button";
      copyBtn.className = "action-btn action-btn--small";
      copyBtn.textContent = "Copy";
      copyBtn.addEventListener("click", () => {
        void navigator.clipboard.writeText(callbackUrl).then(
          () => {
            copyBtn.textContent = "Copied";
          },
          () => {
            copyBtn.textContent = "Copy failed";
          }
        );
      });
      item.appendChild(copyBtn);
    });
    if (isSalesforce) {
      addItem((item) => {
        item.textContent =
          'Turn OAuth on with the scopes "Manage user data via APIs (api)" and "Perform requests at any time (refresh_token, offline_access)", and allow the authorization code flow. Boomi sends PKCE, so "Require PKCE" can stay on.';
      });
      addItem((item) => {
        item.textContent =
          'Under the app\'s policies, let users authorize it (for example "All users may self-authorize"), or Allow will be refused.';
      });
    }
    if (isSalesforce) {
      addItem((item) => {
        item.textContent =
          'Still "redirect_uri_mismatch" with the callback saved? The app may only exist on your org\'s own address, not login.salesforce.com. ' +
          "Set Authorization URL and Token URL (Advanced, below) to https://<your-org>.my.salesforce.com/services/oauth2/authorize and .../token, click Update, reload the connection in Boomi, then Generate again.";
      });
    }
    addItem((item) => {
      item.textContent =
        "Save, wait a few minutes for the provider to apply it, then click Generate in Boomi again. Validate Credentials on the connector shows when the callback URL matches.";
    });
    details.appendChild(list);
    return details;
  }

  function paintTokenStatus(el: HTMLElement): void {
    const view = tokenStatusViews.get(el);
    if (!view) {
      return;
    }
    const state = view.state;
    const palette: Record<TokenState, { mark: string; color: string; background: string; border: string }> = {
      checking: { mark: "…", color: "#4a5b6b", background: "#f4f6f8", border: "#dde3e9" },
      ready: { mark: "✓", color: "#1e6b34", background: "#eaf6ee", border: "#b9dfc5" },
      missing: { mark: "!", color: "#a04400", background: "#fff6ec", border: "#f0cfae" },
      refused: { mark: "×", color: "#a3261b", background: "#fdecea", border: "#f2b8b2" }
    };
    const style = palette[state];
    el.setAttribute("data-token-state", state);
    el.style.cssText =
      `display: block; padding: 8px 12px; font-size: 13px; line-height: 1.5; color: ${style.color}; ` +
      `background: ${style.background}; border: 1px solid ${style.border}; border-radius: 3px;`;
    el.textContent = "";

    const title = document.createElement("strong");
    const holder = view.holder;
    const link = (text: string, componentId: string): HTMLAnchorElement => {
      const anchor = document.createElement("a");
      anchor.href = getBoomiBuildComponentUrl(componentId);
      anchor.target = "_blank";
      anchor.rel = "noopener noreferrer";
      anchor.textContent = text;
      return anchor;
    };
    // After generating in Boomi the user comes back here; this re-reads Boomi
    // instead of making them reload the page.
    const checkAgain = (): HTMLButtonElement => {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "action-btn action-btn--small";
      button.textContent = "Check again";
      button.style.marginLeft = "8px";
      button.addEventListener("click", () => {
        tokenHolderByKey.delete(view.accessTokenKey);
        loadTokenStatus(el, view.connectionXml, view.connectionId, true, view.generateButton);
      });
      return button;
    };
    // A button that opens the connection in Boomi, where Generate lives.
    const appendGenerateButton = (componentId: string, label: string): void => {
      if (!view.generateButton || !componentId) {
        return;
      }
      const row = document.createElement("div");
      row.style.marginTop = "8px";
      const anchor = link(label, componentId);
      anchor.className = "action-btn action-btn--primary action-btn--small";
      anchor.style.textDecoration = "none";
      row.appendChild(anchor);
      el.appendChild(row);
      el.appendChild(buildProviderSetupHint(view.connectionXml));
    };
    const lastTest = (holderId: string): void => {
      const test = readLastTokenTest(holderId);
      const ago = test ? formatAgo(test.at) : "";
      if (test && ago) {
        const line = document.createElement("div");
        line.style.cssText = "font-size: 12px; margin-top: 2px;";
        line.textContent = `Last Test Upload through Boomi: ${test.ok ? "succeeded" : "failed"} ${ago}.`;
        el.appendChild(line);
      }
    };

    if (state === "checking") {
      title.textContent = `${style.mark} Checking the token...`;
      el.appendChild(title);
      return;
    }

    if (state === "ready" && holder) {
      const own = holder.id === view.connectionId;
      title.textContent = `${style.mark} ${own ? "Authorized" : "Uses the template's sign-in"}`;
      el.appendChild(title);
      el.append(": token generated on ");
      el.appendChild(link(own ? "this connection" : holder.name, holder.id));
      const saved = formatSavedAt(holder.savedAt);
      el.append(`${saved ? ` (saved ${saved})` : ""}.`);
      el.appendChild(checkAgain());
      lastTest(holder.id);
      return;
    }

    const target = holder || { id: view.connectionId, name: "this connection" };
    const targetName = target.id === view.connectionId ? "this connection" : target.name;
    if (state === "refused") {
      title.textContent = `${style.mark} Token refused`;
      el.appendChild(title);
      el.append(": Salesforce did not accept the token (expired or revoked). Open ");
      el.appendChild(link(targetName, target.id));
      el.append(" in Boomi, click Regenerate, log in to Salesforce and Allow, then Save. Then test again.");
      el.appendChild(checkAgain());
      appendGenerateButton(target.id, "Regenerate in Boomi");
      return;
    }

    title.textContent = `${style.mark} Not authorized yet`;
    el.appendChild(title);
    el.append(": open ");
    el.appendChild(link(targetName, target.id));
    el.append(" in Boomi, click Generate, log in to Salesforce and Allow, then Save. Then come back and click ");
    el.appendChild(checkAgain());
    appendGenerateButton(target.id, "Generate in Boomi");
  }

  function hideTokenStatus(): void {
    const el = document.getElementById("token-status");
    if (el) {
      el.style.display = "none";
      const view = tokenStatusViews.get(el);
      if (view) {
        view.connectionId = "";
      }
    }
  }

  // The Settings line for the loaded connection.
  function renderTokenStatus(connectionXml: string, connectionId: string): void {
    const el = ensureTokenStatusEl();
    if (el) {
      loadTokenStatus(el, connectionXml, connectionId, false);
    }
  }

  // Works out where a connection's token is: its own (the template
  // connection, where Generate was clicked) or, for a connection created from
  // a template, the connection it shares the Access Token Key with. fresh
  // re-reads the connection itself, since Generate + Save changed it.
  function loadTokenStatus(
    el: HTMLElement,
    connectionXml: string,
    connectionId: string,
    fresh: boolean,
    generateButton = false
  ): void {
    // Client credentials (Microsoft templates): Boomi requests a token itself
    // each time the process runs, so there is no saved token or Generate step.
    if (/grantType="client_credentials"/.test(connectionXml)) {
      tokenStatusViews.delete(el);
      const secretSet = extractOAuthEncryptedStatus(connectionXml).clientSecretIsSet;
      el.style.display = "";
      el.textContent = secretSet
        ? "Token: Boomi requests it from Microsoft each run (client credentials). Client secret is saved."
        : "Token: Boomi requests it from Microsoft each run (client credentials), but the client secret is not saved yet.";
      el.style.color = secretSet ? "#1e7e34" : "#a04400";
      el.style.fontSize = "12px";
      return;
    }
    const doc = parseXmlDocument(connectionXml);
    const credentialsEl = findElementByLocalNames(doc, ["credentials"]);
    const accessTokenKey = credentialsEl ? (credentialsEl.getAttribute("accessTokenKey") || "").trim() : "";
    const view: TokenStatusView = { connectionId, connectionXml, accessTokenKey, holder: null, state: "checking", generateButton };
    tokenStatusViews.set(el, view);
    paintTokenStatus(el);

    void (async (): Promise<TokenHolder | null> => {
      let xml = connectionXml;
      if (fresh && connectionId) {
        const reread: unknown = await executeBoomiRequest(buildComponentGetRequest(connectionId), "");
        if (typeof reread === "string") {
          xml = reread;
          view.connectionXml = reread;
        }
      }
      const rootEl = parseXmlDocument(xml).documentElement;
      const ownName = rootEl ? rootEl.getAttribute("name") || "this connection" : "this connection";
      const folderId = rootEl ? rootEl.getAttribute("folderId") || "" : "";
      if (extractOAuthEncryptedStatus(xml).accessTokenIsSet) {
        return { id: connectionId, name: ownName, savedAt: await fetchComponentSavedAt(connectionId) };
      }
      return accessTokenKey ? findTokenHolderConnection(accessTokenKey, connectionId, folderId) : null;
    })()
      .then((holder) => {
        if (tokenStatusViews.get(el) !== view || view.connectionId !== connectionId) {
          return;
        }
        view.holder = holder;
        view.state = holder ? "ready" : "missing";
        paintTokenStatus(el);
        if (el.id === "token-status") {
          setStatus("Connection loaded.");
        }
      })
      .catch((error: unknown) => {
        logError("connection.token_status_failed", { message: describeBoomiError(error) });
        if (tokenStatusViews.get(el) !== view || view.connectionId !== connectionId) {
          return;
        }
        // The flag on this connection is still known even if the lookup failed.
        const ownTokenSet = extractOAuthEncryptedStatus(view.connectionXml).accessTokenIsSet;
        view.holder = ownTokenSet ? { id: connectionId, name: "this connection", savedAt: "" } : null;
        view.state = ownTokenSet ? "ready" : "missing";
        paintTokenStatus(el);
      });
  }

  // When a component was last saved: its current version's modifiedDate.
  // After Generate the connection is saved, so this is when the token was.
  async function fetchComponentSavedAt(componentId: string): Promise<string> {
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

  // Salesforce's own words for a token it will not take, as they come back
  // through the gateway (the process passes Salesforce's reply on) or from
  // Boomi failing to refresh it. A gateway 401 alone is not one of them: that
  // is Boomi refusing the caller's Boomi credentials.
  function isTokenRefusedReply(text: string): boolean {
    return /INVALID_SESSION_ID|Session expired or invalid|invalid_grant|expired access\/refresh token|Token rejected/i.test(text);
  }

  function handleShowConnector(): void {
    showConnectorSection();
    setStatus("Credentials loaded.");
    checkConnectorOwnership();
  }

  // A template's connector is edited on the template, since a change here
  // would reach every connection sharing it. Stays locked until Boomi has said
  // whose it is, and when that cannot be read.
  function checkConnectorOwnership(): void {
    const connectionId = currentConnectionId;
    const processId = currentProcessId;
    if (!connectionId || !oauthFieldListEl) {
      return;
    }
    const note = document.createElement("div");
    note.className = "form-row";
    note.setAttribute("data-connector-ownership", "");
    showPendingMessage(note, "Checking whether this connector belongs to a template...");
    oauthFieldListEl.querySelectorAll("[data-connector-ownership]").forEach((el) => el.remove());
    oauthFieldListEl.insertBefore(note, oauthFieldListEl.firstChild);
    setConnectorLocked(true);

    void (async () => {
      let templateName = "";
      let failure = "";
      try {
        const users: ConnectionUser[] = await findConnectionUsers(connectionId);
        const template = users.find((user) => user.id !== processId && isTemplateProcess(user.name));
        templateName = template ? template.name : "";
      } catch (error: unknown) {
        failure = describeBoomiError(error);
        logError("connector-ownership.check_failed", { connectionId, message: failure });
      }
      // Another connection was opened meanwhile.
      if (currentConnectionId !== connectionId || currentProcessId !== processId || !note.isConnected) {
        return;
      }
      if (failure) {
        setResultMessage(note, "warning", `Could not check whether this connector belongs to a template, so it is read-only: ${failure}`);
      } else if (templateName) {
        currentConnectorOwnership = "shared";
        setResultMessage(
          note,
          true,
          `Uses the login saved on template "${templateName}". To change it, open that template under Templates → Load Templates.`
        );
      } else {
        currentConnectorOwnership = "own";
        note.remove();
        setConnectorLocked(false);
      }
    })();
  }

  function setConnectorLocked(locked: boolean): void {
    oauthFieldInputs.forEach((input, index) => {
      const field = oauthFields[index];
      // The accessToken box only holds a token pasted for the direct test.
      if (!field || (field.source === "credentials" && field.attribute === "accessToken")) {
        return;
      }
      input.readOnly = locked;
      input.style.background = locked ? "#f1f3f5" : "";
      if (isAccessTokenKeyField(field)) {
        const randomBtn = input.parentElement ? input.parentElement.querySelector("button") : null;
        if (randomBtn) {
          randomBtn.disabled = locked;
        }
      }
    });
    [oauthUpdateBtn, oauthLoginBtn].forEach((button) => {
      if (button) {
        button.style.display = locked ? "none" : "";
      }
    });
  }

  function getSelectedProvider(): string {
    return providerSelect ? providerSelect.value : "";
  }

  // Only the provider-driven action hides with the dropdown; "Create
  // Connection" chooses its own provider, so it always stays available.
  function setProviderActionsVisible(visible: boolean): void {
    if (loadBtn) {
      loadBtn.style.display = visible ? "inline-block" : "none";
    }
  }

  // Switching provider abandons the loaded connection: the results list, the
  // connector form and its Update/Login actions all go, leaving the provider
  // back at its "Load Connection" starting state.
  function handleProviderChange(): void {
    clearXeroResults();
    setStatus("");
    updateProviderUI();
  }

  // Every provider behaves the same; the list itself comes from the gateway.
  function updateProviderUI(): void {
    const provider = getSelectedProvider();

    if (xeroResultsLabelEl) {
      xeroResultsLabelEl.textContent = provider
        ? `Your ${provider} connections in Boomi`
        : "Your connections in Boomi";
    }

    if (!provider) {
      clearXeroResults();
      setProviderMessage("No providers available.", true);
      setProviderActionsVisible(false);
      return;
    }

    setProviderMessage(`Load connections, then choose one to inspect or update your ${provider} credentials.`);
    setProviderActionsVisible(true);
  }

  function wait(ms: number): Promise<void> {
    return new Promise((resolve) => {
      setTimeout(resolve, ms);
    });
  }

  function pollJob(jobId: string, maxAttempts: number): Promise<unknown> {
    let attempts = 0;

    async function tick(): Promise<unknown> {
      attempts += 1;
      logInfo("job.poll", { jobId, attempt: attempts, maxAttempts });

      const job: unknown = await (client as MessagingClient).getJobResult({ jobId });
      const typedJob = job as { status?: number } | null;

      if (!typedJob || typeof typedJob.status !== "number") {
        throw new Error("Unexpected getJobResult response shape.");
      }

      // 102 means the job is still running — any other numeric status (200, 207 Multi-Status from bulk endpoints, 4xx/5xx,
      // ...) means the job finished. Whether that's a success or failure is
      // for getDownstreamFailure to decide from the embedded body, not this
      // poll loop — it should only ever reject on "never finished".
      if (typedJob.status === 102) {
        if (attempts >= maxAttempts) {
          throw new Error("Timed out waiting for scheduled job completion.");
        }

        logInfo("job.poll.pending", { jobId, attempt: attempts, status: typedJob.status });
        await wait(1000);
        return tick();
      }

      logInfo("job.poll.completed", { jobId, attempt: attempts, status: typedJob.status });
      return job;
    }

    return tick();
  }

  function getDownstreamFailure(jobResult: unknown): DownstreamFailure | null {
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
  function buildTemplateProcessMetadataQueryRequest(templateName: string): BoomiSendRequest {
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

  // ComponentMetadata returns one row per VERSION, and a deleted component's
  // old rows keep deleted=false — so deleted=false proves nothing about what
  // the Boomi UI shows. The live signal is currentVersion: a live component
  // has exactly one currentVersion=true row, a deleted one has none (Boomi
  // clears the flag rather than re-marking another row). A component is
  // therefore live iff ANY of its rows is currentVersion=true; its display
  // name is taken from that row, else from its newest row.
  // createdDate/modifiedDate come from the live (currentVersion) row, as
  // Boomi's ISO date strings; "" when the row has none.
  type ProcessMetadataItem = { componentId: string; name: string; folderId: string; createdDate: string; modifiedDate: string };

  function collectNewestProcessMetadataIds(source: unknown): ProcessMetadataItem[] {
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

  // Finds the provider's template process by its Create Template name when the
  // gateway has no route for it. Returns null when it doesn't exist (so the
  // caller can report "no template" exactly as before).
  async function findTemplateProcessByName(provider: Provider, pendingMessage: string): Promise<XeroProcessItem | null> {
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
  async function loadTemplateCandidates(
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
  async function checkTemplatesReady(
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

  // "Create Connection": same confirms as Copy Process, but the process
  // being copied is a template for a provider chosen here — this button is
  // deliberately independent of the provider dropdown above it.
  function handleCreateConnection(): void {
    if (!createPanelEl) {
      return;
    }

    const host = createPanelEl;

    // A second click closes the panel rather than rebuilding it.
    if (host.style.display !== "none" && host.childNodes.length) {
      host.style.display = "none";
      host.innerHTML = "";
      return;
    }

    host.innerHTML = "";
    host.appendChild(buildCreateConnectionChooser());
    host.style.display = "block";
    setStatus("Choose a provider for the new connection.");
  }

  // Step 0 of Create Connection: which provider the new connection is for.
  function buildCreateConnectionChooser(): HTMLElement {
    const panel = document.createElement("div");
    panel.className = "xero-copy-panel";

    const field = document.createElement("div");
    field.className = "xero-copy-panel__field";

    const label = document.createElement("label");
    label.textContent = "Provider";

    const select = document.createElement("select");
    CREATE_CONNECTION_PROVIDERS.forEach((provider) => {
      const option = document.createElement("option");
      option.value = provider.tag;
      option.textContent = provider.label;
      select.appendChild(option);
    });

    field.appendChild(label);
    field.appendChild(select);

    const actions = document.createElement("div");
    actions.className = "xero-copy-panel__actions";

    const continueBtn = document.createElement("button");
    continueBtn.type = "button";
    continueBtn.className = "action-btn action-btn--primary action-btn--small";
    continueBtn.textContent = "Continue";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    actions.appendChild(continueBtn);
    actions.appendChild(resultEl);

    // The three-confirm panel lands here once a provider is chosen.
    const stagesEl = document.createElement("div");

    continueBtn.addEventListener("click", () => {
      const provider = CREATE_CONNECTION_PROVIDERS.find((entry) => entry.tag === select.value);

      if (!provider) {
        setResultMessage(resultEl, false, "Choose a provider.");
        return;
      }

      openCreateConnectionStages(provider, continueBtn, resultEl, stagesEl);
    });

    panel.appendChild(field);
    panel.appendChild(actions);
    panel.appendChild(stagesEl);

    return panel;
  }

  function openCreateConnectionStages(
    provider: Provider,
    continueBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    stagesEl: HTMLElement,
    // The self-test passes its own template, which has no login saved.
    fixedTemplate?: XeroProcessItem
  ): void {
    const pendingMessage = `Finding the ${provider.label} template process...`;

    continueBtn.disabled = true;
    setResultMessage(resultEl, null);
    stagesEl.innerHTML = "";
    setBusyState(true);
    setStatus(pendingMessage);

    void (async () => {
      try {
        const routes: ApiRoute[] = await loadApiRoutes(provider.tag, "create-connection", pendingMessage);
        const { ready, notReady } = fixedTemplate
          ? { ready: [fixedTemplate], notReady: [] }
          : await checkTemplatesReady(await loadTemplateCandidates(provider, routes, pendingMessage), pendingMessage);
        // With a ready template, only the newer unfinished ones are worth a
        // mention (why is mine not used?); old abandoned ones are noise.
        const notReadyText = notReady
          .filter((entry) => !ready.length || templateNumber(entry.item.name) > templateNumber(ready[0].name))
          .map((entry) => `"${entry.item.name}" (${entry.reason})`)
          .join(", ");

        if (!ready.length) {
          setResultMessage(
            resultEl,
            "warning",
            `No ${provider.label} template is ready yet: ${notReadyText}. ` +
              "A supervisor opens it under Templates → Load Templates → Show Connector and finishes it once; then connections can be made without entering it again."
          );
          setStatus("Ready.");
          setBusyState(false);
          continueBtn.disabled = false;
          return;
        }

        const context: ProviderContext = { tag: provider.tag, label: provider.label, routes };
        const showTemplate = (template: XeroProcessItem): void => {
          logInfo("create-connection.template_resolved", {
            provider: provider.tag,
            templateProcessId: template.id,
            templateName: template.name
          });
          const panel = buildCopyProcessControls(template, "create", context);
          panel.style.display = "block";

          const heading = document.createElement("div");
          heading.className = "xero-copy-panel__heading";
          heading.textContent = `New ${provider.label} connection from "${template.name}"`;
          panel.insertBefore(heading, panel.firstChild);

          stagesEl.innerHTML = "";
          stagesEl.appendChild(panel);

          // Each template has its own login (another org, another app), so
          // with several ready ones the choice matters. Newest is preselected.
          if (ready.length > 1) {
            const field = document.createElement("div");
            field.className = "xero-copy-panel__field";
            const label = document.createElement("label");
            label.textContent = "Template";
            const select = document.createElement("select");
            ready.forEach((item) => {
              const option = document.createElement("option");
              option.value = item.id;
              option.textContent = item.name;
              option.selected = item.id === template.id;
              select.appendChild(option);
            });
            select.addEventListener("change", () => {
              const chosen = ready.find((item) => item.id === select.value);
              if (chosen) {
                showTemplate(chosen);
              }
            });
            // Once a copy is being made the template can no longer change.
            const confirmBtn = panel.querySelector(".xero-copy-panel__actions button");
            if (confirmBtn) {
              confirmBtn.addEventListener("click", () => {
                select.disabled = true;
              });
            }
            field.appendChild(label);
            field.appendChild(select);
            panel.insertBefore(field, heading.nextSibling);
          }
          setResultMessage(
            resultEl,
            true,
            `Template: "${template.name}".${notReadyText ? ` Not ready, so not offered: ${notReadyText}.` : ""}`
          );
        };
        showTemplate(ready[0]);
        setStatus("Name the new process, then confirm each step.");
      } catch (error: unknown) {
        setResultMessage(resultEl, false, `Could not find a template: ${describeBoomiError(error)}`);
        handleBoomiActionError("Create connection", error);
      }

      continueBtn.disabled = false;
      setBusyState(false);
    })();
  }

  // "Create Template": authors a brand-new folder + connection + operation +
  // process for a provider that has no template yet, then adds a gateway
  // route for it so Create Connection can find it exactly the way it finds
  // every other template (loadTemplateCandidates / isTemplateProcess).
  function handleCreateTemplate(): void {
    if (!createTemplatePanelEl) {
      return;
    }

    const host = createTemplatePanelEl;

    // A second click closes the panel rather than rebuilding it.
    if (host.style.display !== "none" && host.childNodes.length) {
      host.style.display = "none";
      host.innerHTML = "";
      return;
    }

    host.innerHTML = "";
    host.appendChild(buildCreateTemplateChooser());
    host.style.display = "block";
    setStatus("Choose a provider to build a new template for.");
  }

  // Load Templates: lists every provider's template process (names
  // containing "template", e.g. "Xero Template Process" and numbered ones
  // like "Salesforce Template Process 2") filed under the account-id root
  // folder (resolved dynamically, not hardcoded) or one of its subfolders — not every
  // template in the account — with a client-side search box over the
  // template names. Same ComponentMetadata/
  // query Create Connection already uses — type=process, deleted=false,
  // currentVersion=true, newest-non-deleted-current dedup — and the same
  // isTemplateProcess name rule instead of one exact provider name.
  function handleLoadTemplates(): void {
    if (!loadTemplatesPanelEl) {
      return;
    }

    const host = loadTemplatesPanelEl;

    // A second click closes the panel rather than rebuilding it.
    if (host.style.display !== "none" && host.childNodes.length) {
      host.style.display = "none";
      host.innerHTML = "";
      return;
    }

    host.innerHTML = "";
    host.appendChild(buildLoadTemplatesPanel());
    host.style.display = "block";
    loadTemplateProcessesInto(host);
  }

  function buildLoadTemplatesPanel(): HTMLElement {
    const panel = document.createElement("div");
    panel.className = "xero-copy-panel";

    const searchField = document.createElement("div");
    searchField.className = "xero-copy-panel__field";
    const searchLabel = document.createElement("label");
    searchLabel.textContent = "Search templates";
    const searchInput = document.createElement("input");
    searchInput.type = "text";
    searchInput.placeholder = "e.g. Xero Template Process";
    searchField.appendChild(searchLabel);
    searchField.appendChild(searchInput);

    const listEl = document.createElement("div");
    listEl.className = "xero-results-list";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    panel.appendChild(searchField);
    panel.appendChild(listEl);
    panel.appendChild(resultEl);

    return panel;
  }

  // Every non-deleted id in a Folder/query result, not just the first.
  function extractFolderIds(folderResult: unknown): string[] {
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

  // Load Templates is scoped to the account-id root folder (resolved at
  // runtime from the logged-in user via getBoomiTemplateRootFolderName() —
  // never a hardcoded name): resolve that folder and every direct
  // subfolder, so only templates filed under the account's own tree are
  // listed — same-named templates elsewhere in the account are ignored. An
  // empty set means the root folder does not exist, so nothing is shown.
  async function loadTemplateFolderIds(pendingMessage: string): Promise<Set<string>> {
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

  function parseBoomiTime(value: string): number {
    const time = value ? new Date(value).getTime() : NaN;
    return Number.isNaN(time) ? 0 : time;
  }

  // The later of a template's created and updated times (0 when unknown).
  function templateLatestTime(item: ProcessMetadataItem): number {
    return Math.max(parseBoomiTime(item.createdDate), parseBoomiTime(item.modifiedDate));
  }

  // "Created 17 Dec 2026, 10:05 · Updated 17 Dec 2026, 11:20"; the updated
  // part is left out when it is the same minute as created.
  function describeTemplateDates(item: ProcessMetadataItem): string {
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

  async function loadTemplateProcessesInto(host: HTMLElement): Promise<void> {
    const searchInput = host.querySelector("input");
    const listEl = host.querySelector(".xero-results-list");
    const resultEl = host.querySelector(".api-url-test__result");

    setStatus("Loading template processes...");

    const pendingMessage = "Loading template processes...";
    try {
      const folderIds: Set<string> = await loadTemplateFolderIds(pendingMessage);
      const queryResult: unknown = await executeBoomiRequestLogged(
        "load-templates.metadata-query",
        buildTemplateProcessMetadataQueryRequest(""),
        pendingMessage
      );
      // Same rule Create Connection uses (isTemplateProcess): "template"
      // anywhere in the name. An endsWith("template process") suffix check
      // would drop numbered templates like "Salesforce Template Process 2".
      // folderIds restricts the list to the account-id folder tree.
      const templates = collectNewestProcessMetadataIds(deepParse(queryResult))
        .filter((item) => isTemplateProcess(item.name) && folderIds.has(item.folderId))
        // Newest first: by the later of created/updated, then by name.
        .sort((a, b) => templateLatestTime(b) - templateLatestTime(a) || a.name.localeCompare(b.name));

      // The account can hold several live components with the same template name
      // (e.g. created repeatedly in different folders) — show each name once,
      // keeping the newest (the list is already sorted newest first).
      const seenNames = new Set<string>();
      const uniqueTemplates = templates.filter((item) => {
        const key = item.name.trim().toLowerCase();
        if (seenNames.has(key)) {
          return false;
        }
        seenNames.add(key);
        return true;
      });
      templates.length = 0;
      templates.push(...uniqueTemplates);

      const renderList = (filter: string): void => {
        if (!listEl) {
          return;
        }
        listEl.innerHTML = "";
        const needle = filter.trim().toLowerCase();
        const visible = needle
          ? templates.filter((item) => item.name.toLowerCase().includes(needle))
          : templates;

        if (!visible.length) {
          const empty = document.createElement("div");
          empty.textContent = needle ? `No templates matching "${filter}".` : "No template processes found.";
          empty.style.cssText = "color:#666;font-size:13px;padding:6px 0;";
          listEl.appendChild(empty);
          return;
        }

        visible.forEach((item) => {
          const row = document.createElement("div");
          row.className = "xero-result-btn";
          row.setAttribute("role", "button");
          row.tabIndex = 0;
          const name = document.createElement("span");
          name.className = "xero-result-btn__name";
          name.textContent = item.name;
          row.appendChild(name);
          const dates = describeTemplateDates(item);
          if (dates) {
            const meta = document.createElement("span");
            meta.className = "xero-result-btn__meta";
            meta.textContent = dates;
            row.appendChild(meta);
          }
          listEl.appendChild(row);

          // Clicking a template opens its connection editor underneath, the
          // same Show Connector / Update / Login flow as Load Connection.
          // Clicking again closes it; opening one closes any other.
          const toggleEditor = (): void => {
            const next = row.nextElementSibling;
            const isOpen = !!next && next.classList.contains("template-connection-editor");
            listEl.querySelectorAll(".template-connection-editor").forEach((el) => el.remove());
            listEl.querySelectorAll(".xero-result-btn.is-active").forEach((el) => el.classList.remove("is-active"));
            if (isOpen) {
              return;
            }
            row.classList.add("is-active");
            row.insertAdjacentElement(
              "afterend",
              buildTemplateConnectionEditor(item, () => {
                // Drop the deleted template and redraw with the current search.
                const index = templates.findIndex((entry) => entry.componentId === item.componentId);
                if (index >= 0) {
                  templates.splice(index, 1);
                }
                renderList(searchInput ? (searchInput as HTMLInputElement).value : "");
                setStatus(`Deleted template "${item.name}".`);
              })
            );
          };
          row.addEventListener("click", toggleEditor);
          row.addEventListener("keydown", (event: KeyboardEvent) => {
            if (event.key === "Enter" || event.key === " ") {
              event.preventDefault();
              toggleEditor();
            }
          });
        });
      };

      if (searchInput) {
        searchInput.addEventListener("input", () => {
          renderList((searchInput as HTMLInputElement).value);
        });
      }

      renderList("");
      setStatus(templates.length ? `Found ${templates.length} template process(es).` : "No template processes found.");
      logInfo("load-templates.done", { count: templates.length });
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : String(error);
      if (resultEl) {
        setResultMessage(resultEl as HTMLElement, false, message);
      }
      setStatus(`Failed to load templates: ${message}`);
    }
  }

  // Connection editor for one template process on the Create Template tab.
  // Mirrors Load Connection: loads the process and its connection, shows a
  // Show Connector button, then the OAuth2 fields with Login (test) and
  // Update (save + repackage). Self-contained, so it never touches the
  // Settings tab's currently loaded connection.
  // In-progress text for a result slot (setResultMessage(el, null) clears it).
  function showPendingMessage(el: HTMLElement, message: string): void {
    paintMessage(el, message);
  }

  // Templates tab: Deploy/Undeploy and a gateway upload test for one
  // template, so a new template can be tried before any connection is made
  // from it. The route URL comes from the gateway, the X-WSS-* fields from the
  // template's own script.
  // Microsoft templates made before the Groovy 1.5 fix import groovy.json,
  // which Boomi's "groovy" runtime does not have: every run fails with
  // "unable to resolve class groovy.json.JsonOutput". Offers to put the
  // current script into the process (the connection and its secret stay).
  function decodeXmlEntities(text: string): string {
    return text
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, (_m, code: string) => String.fromCharCode(Number(code)))
      .replace(/&amp;/g, "&");
  }

  // The current script for a Microsoft template whose stored script differs
  // from it (older version); null when it is up to date or not Microsoft.
  function currentMicrosoftScriptFor(scriptText: string): string | null {
    const current = /X-WSS-recordId/.test(scriptText)
      ? MICROSOFT_SCRIPT_HELPERS + MICROSOFT_DATAVERSE_UPLOAD_SCRIPT
      : /X-WSS-site/.test(scriptText)
        ? MICROSOFT_SCRIPT_HELPERS + MICROSOFT_GRAPH_UPLOAD_SCRIPT
        : null;
    const normalise = (text: string): string => text.replace(CONNECTION_DEFAULTS_BLOCK, "").replace(/\s+/g, " ").trim();
    return current && normalise(current) !== normalise(scriptText) ? current : null;
  }

  // Per-connection defaults. Connections made from one template share its
  // connector (one license), but each has its own process, so its upload
  // script can carry its own defaults: a table/record or site/folder used
  // when a request leaves that X-WSS-* header out, and a file name prefix.
  // They live in two marked lines inside the script's per-document loop.
  const CONNECTION_DEFAULTS_MARK = "// ind1-connection-defaults:";
  const CONNECTION_DEFAULTS_END = "// ind1-connection-defaults-end";
  const CONNECTION_DEFAULTS_BLOCK = /\n[ \t]*\/\/ ind1-connection-defaults:[^\n]*\n[^\n]*\/\/ ind1-connection-defaults-end[^\n]*/g;
  const CONNECTION_DEFAULTS_ANCHOR = /Properties props = dataContext\.getProperties\(i\)[^\n]*/;

  function supportsConnectionDefaults(scriptText: string): boolean {
    return /String hdr\(Properties /.test(scriptText) && CONNECTION_DEFAULTS_ANCHOR.test(scriptText);
  }

  function readConnectionDefaults(scriptText: string): Record<string, string> {
    const line = scriptText.split("\n").find((text) => text.includes(CONNECTION_DEFAULTS_MARK));
    if (!line) {
      return {};
    }
    try {
      const parsed: unknown = JSON.parse(line.slice(line.indexOf(CONNECTION_DEFAULTS_MARK) + CONNECTION_DEFAULTS_MARK.length).trim());
      return parsed && typeof parsed === "object" ? (parsed as Record<string, string>) : {};
    } catch {
      return {};
    }
  }

  // Single-quoted Groovy strings: no ${} interpolation to worry about.
  function groovyString(value: string): string {
    return `'${value.replace(/\\/g, "\\\\").replace(/'/g, "\\'")}'`;
  }

  function applyConnectionDefaults(scriptText: string, defaults: Record<string, string>): string {
    const clean = scriptText.replace(CONNECTION_DEFAULTS_BLOCK, "");
    const values: Record<string, string> = {};
    Object.keys(defaults).forEach((key) => {
      const value = (defaults[key] || "").replace(/[\r\n]+/g, " ").trim();
      if (value) {
        values[key] = value;
      }
    });
    if (!Object.keys(values).length) {
      return clean;
    }
    if (!CONNECTION_DEFAULTS_ANCHOR.test(clean)) {
      throw new Error("This connection's upload script has no place for defaults.");
    }
    const headerEntries = Object.keys(values).filter((key) => key !== "namePrefix");
    const map = headerEntries.length ? `[${headerEntries.map((key) => `${groovyString(key)}: ${groovyString(values[key])}`).join(", ")}]` : "[:]";
    const code =
      `Map ind1Defaults = ${map}; ` +
      `for (Object k : ind1Defaults.keySet()) { if (!hdr(props, "X-WSS-" + k, "")) props.setProperty("document.dynamic.userdefined.inheader_X-WSS-" + k, String.valueOf(ind1Defaults.get(k))) }; ` +
      `String ind1Prefix = ${groovyString(values.namePrefix || "")}; String ind1Name = hdr(props, "X-WSS-fileName", ""); ` +
      `if (ind1Prefix && ind1Name && !ind1Name.startsWith(ind1Prefix)) props.setProperty("document.dynamic.userdefined.inheader_X-WSS-fileName", ind1Prefix + ind1Name)`;
    return clean.replace(
      CONNECTION_DEFAULTS_ANCHOR,
      (anchor) => `${anchor}\n    ${CONNECTION_DEFAULTS_MARK} ${JSON.stringify(values)}\n    ${code} ${CONNECTION_DEFAULTS_END}`
    );
  }

  // Rewrites one process's upload script and, when the process is deployed,
  // redeploys it so its URL runs the new script. Used by Save defaults and by
  // Update upload script on a connection.
  async function rewriteProcessScript(
    processId: string,
    transform: (script: string) => string,
    pending: string,
    logKey: string,
    onRedeploy: () => void
  ): Promise<{ script: string; deployed: boolean }> {
    const xml = await executeBoomiRequestLogged(`${logKey}.get`, buildComponentGetRequest(processId), pending);
    if (typeof xml !== "string") {
      throw new Error("Unexpected process component response format.");
    }
    const scriptPattern = /(<(?:[A-Za-z0-9_]+:)?dataprocessscript\b[^>]*>\s*<(?:[A-Za-z0-9_]+:)?script>)([\s\S]*?)(<\/(?:[A-Za-z0-9_]+:)?script>)/;
    const match = scriptPattern.exec(xml);
    if (!match) {
      throw new Error("The process has no upload script.");
    }
    const script = transform(decodeXmlEntities(match[2]));
    const updated = xml.replace(scriptPattern, (_m, open: string, _old: string, close: string) => open + escapeXmlText(script) + close);
    await executeBoomiRequestLogged(`${logKey}.update`, buildComponentPostRequest(processId, updated), pending);
    const name = parseXmlDocument(xml).documentElement?.getAttribute("name") || "this connection";
    const deployed = (await loadDeployedProcessIds()).has(processId);
    if (deployed) {
      onRedeploy();
      const outcome = await deployProcess({ id: processId, name });
      if (!outcome.deployed) {
        throw new Error(`saved, but the redeploy was refused${outcome.message ? `: ${outcome.message}` : ""}`);
      }
    }
    return { script, deployed };
  }

  // The current script, keeping this connection's own defaults.
  function upgradeScriptKeepingDefaults(script: string): string {
    const fresh = currentMicrosoftScriptFor(script);
    return fresh ? applyConnectionDefaults(fresh, readConnectionDefaults(script)) : script;
  }

  // On a connection whose process still runs an older upload script.
  function buildConnectionScriptUpdate(): HTMLElement | null {
    const processId = currentProcessId;
    if (!processId || !currentMicrosoftScriptFor(currentProcessScriptText)) {
      return null;
    }
    const row = document.createElement("div");
    row.style.cssText = "margin-top: 12px; padding: 8px 10px; border: 1px solid #f0c36d; border-radius: 6px; background: #fff8e6; font-size: 12px;";
    const text = document.createElement("div");
    text.textContent =
      "This connection runs an older upload script. Update it to get the latest (for example, each file then says which Boomi user uploaded it). " +
      "Its URL, login and defaults are kept; a deployed connection is redeployed for you.";
    const button = document.createElement("button");
    button.type = "button";
    button.className = "action-btn action-btn--primary action-btn--small";
    button.style.marginTop = "6px";
    button.textContent = "Update upload script";
    const result = document.createElement("div");
    result.style.marginTop = "4px";
    button.addEventListener("click", async () => {
      button.disabled = true;
      const pending = "Updating the upload script...";
      showPendingMessage(result, pending);
      try {
        const outcome = await rewriteProcessScript(processId, upgradeScriptKeepingDefaults, pending, "connection-script", () =>
          showPendingMessage(result, "Updated. Redeploying so the URL runs it...")
        );
        currentProcessScriptText = outcome.script;
        logInfo("connection-script.updated", { processId, deployed: outcome.deployed });
        setResultMessage(
          result,
          true,
          outcome.deployed ? "Updated and redeployed. Uploads to this URL now use the latest script." : "Updated. Deploy the connection to use it."
        );
        text.remove();
        button.remove();
      } catch (error: unknown) {
        button.disabled = false;
        setResultMessage(result, false, `Could not update the script: ${describeBoomiError(error)}`);
      }
    });
    row.append(text, button, result);
    return row;
  }

  function buildConnectionDefaultsBox(headerNames: string[]): HTMLElement | null {
    const processId = currentProcessId;
    if (!processId || !supportsConnectionDefaults(currentProcessScriptText)) {
      return null;
    }
    const saved = readConnectionDefaults(currentProcessScriptText);
    const keys = headerNames.filter((name) => !/^(fileName|accessToken)$/i.test(name)).concat("namePrefix");

    const box = document.createElement("details");
    box.style.cssText = "margin-top: 12px; border: 1px solid #e2e7ec; border-radius: 3px; background: #fbfcfd;";
    box.open = Object.keys(saved).length > 0;
    const summary = document.createElement("summary");
    summary.textContent = "Connection defaults: what this URL uploads to when a request leaves a header out";
    summary.style.cssText = "padding: 8px 10px; font-size: 12px; font-weight: 600; color: #2c3e50; cursor: pointer;";
    const body = document.createElement("div");
    body.style.cssText = "padding: 4px 12px 12px; font-size: 12px;";
    const intro = document.createElement("div");
    intro.style.cssText = "color: #6b7885; margin-bottom: 6px; line-height: 1.5;";
    intro.textContent =
      "Give each purpose its own connection (one URL per destination); they all share the template's login and license. " +
      "A header sent with the upload still wins over these.";
    body.appendChild(intro);

    const inputs = new Map<string, HTMLInputElement>();
    keys.forEach((key) => {
      const field = document.createElement("div");
      field.className = "api-url-test-field";
      const label = document.createElement("label");
      label.textContent = key === "namePrefix" ? "File name prefix" : `Default ${key}`;
      const input = document.createElement("input");
      input.type = "text";
      input.className = "api-url-test__dynamic-input";
      input.value = saved[key] || "";
      input.placeholder = key === "namePrefix" ? "e.g. CASE- (added in front of every file name)" : UPLOAD_HEADER_HINTS[key] || "";
      field.append(label, input);
      body.appendChild(field);
      inputs.set(key, input);
    });

    const actions = document.createElement("div");
    actions.className = "api-url-test";
    const saveBtn = document.createElement("button");
    saveBtn.type = "button";
    saveBtn.className = "action-btn action-btn--primary action-btn--small";
    saveBtn.textContent = "Save defaults";
    const result = document.createElement("span");
    result.className = "api-url-test__result";
    actions.append(saveBtn, result);
    body.appendChild(actions);

    saveBtn.addEventListener("click", async () => {
      const defaults: Record<string, string> = {};
      inputs.forEach((input, key) => {
        defaults[key] = input.value.trim();
      });
      saveBtn.disabled = true;
      const pending = "Saving the connection's defaults...";
      showPendingMessage(result, pending);
      try {
        const outcome = await rewriteProcessScript(processId, (script) => applyConnectionDefaults(script, defaults), pending, "connection-defaults", () =>
          showPendingMessage(result, "Saved. Redeploying so the URL uses them...")
        );
        currentProcessScriptText = outcome.script;
        const deployed = outcome.deployed;
        logInfo("connection-defaults.saved", { processId, defaults });
        setResultMessage(result, true, deployed ? "Saved and redeployed. Uploads to this URL now use these defaults." : "Saved. Deploy the connection to use them.");
      } catch (error: unknown) {
        setResultMessage(result, false, `Could not save the defaults: ${describeBoomiError(error)}`);
      } finally {
        saveBtn.disabled = false;
      }
    });

    box.append(summary, body);
    return box;
  }

  function buildOutdatedScriptFix(item: { componentId: string; name: string }, processXml: string): HTMLElement | null {
    if (!currentMicrosoftScriptFor(extractProcessScriptText(processXml))) {
      return null;
    }
    const row = document.createElement("div");
    row.style.cssText = "margin: 6px 0; padding: 8px 10px; border: 1px solid #f0c36d; border-radius: 6px; background: #fff8e6; font-size: 12px;";
    const text = document.createElement("div");
    text.textContent =
      "This template's upload script is older than the current one (new templates get the current one automatically). " +
      "Update it here; the connection and its client secret are kept. Then Undeploy and Deploy so the endpoint runs the new script.";
    const button = document.createElement("button");
    button.type = "button";
    button.className = "action-btn action-btn--primary action-btn--small";
    button.style.marginTop = "6px";
    button.textContent = "Update upload script";
    const result = document.createElement("div");
    result.style.marginTop = "4px";
    button.addEventListener("click", async () => {
      button.disabled = true;
      const pending = "Updating the upload script...";
      showPendingMessage(result, pending);
      try {
        const xml = await executeBoomiRequestLogged("template-script.get", buildComponentGetRequest(item.componentId), pending);
        if (typeof xml !== "string") {
          throw new Error("Unexpected process component response format.");
        }
        const scriptPattern = /(<(?:[A-Za-z0-9_]+:)?dataprocessscript\b[^>]*>\s*<(?:[A-Za-z0-9_]+:)?script>)([\s\S]*?)(<\/(?:[A-Za-z0-9_]+:)?script>)/;
        const match = scriptPattern.exec(xml);
        const oldScript = match ? decodeXmlEntities(match[2]) : "";
        const fresh = match && currentMicrosoftScriptFor(oldScript) ? upgradeScriptKeepingDefaults(oldScript) : null;
        if (!match || !fresh) {
          throw new Error("The process no longer has the old script; reload the template.");
        }
        const updated = xml.replace(scriptPattern, (_m, open: string, _old: string, close: string) => open + escapeXmlText(fresh) + close);
        await executeBoomiRequestLogged("template-script.update", buildComponentPostRequest(item.componentId, updated), pending);
        const verify = await executeBoomiRequestLogged("template-script.verify", buildComponentGetRequest(item.componentId), pending);
        const verifyMatch = typeof verify === "string" ? scriptPattern.exec(verify) : null;
        if (!verifyMatch || currentMicrosoftScriptFor(decodeXmlEntities(verifyMatch[2]))) {
          throw new Error("Boomi still has the old script after the update.");
        }
        setResultMessage(result, true, "Upload script updated. Now Undeploy and Deploy, then Test Upload.");
        text.remove();
        button.remove();
      } catch (error: unknown) {
        button.disabled = false;
        setResultMessage(result, false, `Could not update the script: ${describeBoomiError(error)}`);
      }
    });
    row.append(text, button, result);
    return row;
  }

  function buildTemplateDeployAndTest(item: { componentId: string; name: string }, processXml: string): HTMLElement {
    const box = document.createElement("div");
    box.className = "form-row";
    box.setAttribute("data-template-test", "");

    const processItem: XeroProcessItem = { id: item.componentId, name: item.name, type: "process" };
    const deployRow = document.createElement("div");
    deployRow.style.cssText = "display: flex; align-items: center; gap: 4px; margin: 6px 0;";
    const badge = document.createElement("span");
    setDeploymentBadge(badge, "checking");
    badge.style.marginLeft = "0";
    const toggle = buildDeploymentToggle(processItem, badge);
    deployRow.append(badge, toggle.button);
    box.appendChild(deployRow);
    box.appendChild(toggle.panel);
    const scriptFix = buildOutdatedScriptFix(item, processXml);
    if (scriptFix) {
      box.appendChild(scriptFix);
    }
    void (async () => {
      try {
        const deployed = await loadDeployedProcessIds();
        toggle.setDeployed(deployed.has(item.componentId));
      } catch (error: unknown) {
        logError("template-test.deploy_status_failed", { message: describeBoomiError(error) });
        setDeploymentBadge(badge, "unknown");
      }
    })();

    const tester = document.createElement("div");
    tester.className = "api-url-test-wrapper";
    tester.style.marginTop = "8px";
    const heading = document.createElement("div");
    heading.style.cssText = "font-size: 12px; font-weight: 600; color: #4a5b6b; margin-bottom: 6px; word-break: break-all;";
    heading.textContent = "Test Upload — through the Boomi API gateway (the template must be deployed)";
    tester.appendChild(heading);
    box.appendChild(tester);

    const headerNames = extractDynamicHeaderNames(extractProcessScriptText(processXml)).filter((name) => !/^accessToken$/i.test(name));
    const inputs = new Map<string, HTMLInputElement>();
    const fieldsRow = document.createElement("div");
    fieldsRow.className = "api-url-test-fields";
    headerNames.forEach((name) => {
      const field = document.createElement("div");
      field.className = "api-url-test-field";
      const label = document.createElement("label");
      label.textContent = name;
      const input = document.createElement("input");
      input.type = "text";
      input.className = "api-url-test__dynamic-input";
      input.setAttribute("data-header", name);
      if (UPLOAD_HEADER_HINTS[name]) {
        input.placeholder = UPLOAD_HEADER_HINTS[name];
        input.title = UPLOAD_HEADER_HINTS[name];
      }
      field.append(label, input);
      fieldsRow.appendChild(field);
      inputs.set(name, input);
    });
    tester.appendChild(fieldsRow);
    if (inputs.has("recordId")) {
      tester.appendChild(buildRecordIdHelp("", inputs.get("entity")));
    }

    const actions = document.createElement("div");
    actions.className = "api-url-test";
    const fileInput = document.createElement("input");
    fileInput.type = "file";
    fileInput.className = "api-url-test__file-input";
    const browseBtn = document.createElement("button");
    browseBtn.type = "button";
    browseBtn.className = "action-btn action-btn--small";
    browseBtn.textContent = "Browse";
    const uploadBtn = document.createElement("button");
    uploadBtn.type = "button";
    uploadBtn.className = "action-btn action-btn--primary action-btn--small";
    uploadBtn.textContent = "Test Upload File";
    uploadBtn.disabled = true;
    const fileNameEl = document.createElement("span");
    fileNameEl.className = "api-url-test__file-name";
    fileNameEl.textContent = "No file chosen";
    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";
    actions.append(browseBtn, uploadBtn, fileNameEl, resultEl);
    tester.appendChild(actions);

    let url = "";
    const urlEl = document.createElement("div");
    urlEl.style.cssText = "font-size: 11px; color: #6b7885; margin-top: 4px; word-break: break-all;";
    showPendingMessage(urlEl, "Finding the template's API route...");
    tester.appendChild(urlEl);
    void (async () => {
      try {
        const gateway = await ensureApiGateway("template-test", "");
        const xml: unknown = await executeBoomiRequestLogged("template-test.webservice-get", buildComponentGetRequest(gateway.componentId), "");
        const route = typeof xml === "string" ? collectApiRoutes(xml).find((entry) => entry.processId === item.componentId) : undefined;
        if (!route) {
          setResultMessage(urlEl, false, "This template has no API route, so it cannot be called.");
          return;
        }
        url = buildApiUrlForRoute(route, { tag: route.objectName, label: route.objectName, routes: [route] });
        urlEl.textContent = url || "Could not build the route URL (the gateway spec is not loaded yet).";
        urlEl.style.color = "#6b7885";
        uploadBtn.disabled = !url || !fileInput.files || !fileInput.files[0];
      } catch (error: unknown) {
        setResultMessage(urlEl, false, `Could not find the route: ${describeBoomiError(error)}`);
      }
    })();

    browseBtn.addEventListener("click", () => fileInput.click());
    fileInput.addEventListener("change", () => {
      const file = fileInput.files && fileInput.files[0] ? fileInput.files[0] : null;
      fileNameEl.textContent = file ? file.name : "No file chosen";
      const fileNameInput = inputs.get("fileName");
      if (file && fileNameInput && !fileNameInput.value) {
        fileNameInput.value = file.name;
      }
      uploadBtn.disabled = !file || !url;
      setResultMessage(resultEl, null);
    });
    uploadBtn.addEventListener("click", () => {
      const file = fileInput.files && fileInput.files[0] ? fileInput.files[0] : null;
      if (!file || !url) {
        return;
      }
      const headerValues: Record<string, string> = {};
      inputs.forEach((input, name) => {
        headerValues[name] = input.value.trim();
      });
      uploadBtn.disabled = true;
      showPendingMessage(resultEl, `Uploading ${file.name}...`);
      void (async () => {
        try {
          const base64Body = await readFileAsBase64(file);
          const result = await executeBoomiRequest(buildTestUploadRequest(url, base64Body, headerValues), `Uploading ${file.name}...`);
          logInfo("template-test.upload.response", result);
          const outcome = describeUploadResult(result);
          setResultMessage(resultEl, outcome.ok, outcome.message);
        } catch (error: unknown) {
          setResultMessage(resultEl, false, `${describeGatewayUploadError(error)} (${describeBoomiError(error)})`);
          handleBoomiActionError("Template test upload", error);
        }
        uploadBtn.disabled = false;
        setStatus("Ready.");
      })();
    });

    return box;
  }

  function buildTemplateConnectionEditor(
    item: { componentId: string; name: string },
    onDeleted: () => void
  ): HTMLElement {
    const panel = document.createElement("div");
    panel.className = "xero-copy-panel template-connection-editor";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    const toggleActions = document.createElement("div");
    toggleActions.className = "xero-copy-panel__actions";
    toggleActions.style.display = "none";

    const showConnectorBtn = document.createElement("button");
    showConnectorBtn.type = "button";
    showConnectorBtn.className = "action-btn action-btn--primary action-btn--small";
    showConnectorBtn.textContent = "Show Connector";
    toggleActions.appendChild(showConnectorBtn);

    const connectorSection = document.createElement("div");
    connectorSection.style.display = "none";

    const heading = document.createElement("div");
    heading.className = "xero-copy-panel__heading";
    heading.textContent = "Template connector (OAuth2)";

    const fieldsEl = document.createElement("div");
    fieldsEl.className = "xero-copy-panel__fields";

    const updateActions = document.createElement("div");
    updateActions.className = "xero-copy-panel__actions";

    const updateBtn = document.createElement("button");
    updateBtn.type = "button";
    updateBtn.className = "action-btn action-btn--primary action-btn--small";
    updateBtn.textContent = "Update";

    const updateResultEl = document.createElement("span");
    updateResultEl.className = "api-url-test__result";

    updateActions.appendChild(updateBtn);
    updateActions.appendChild(updateResultEl);

    connectorSection.appendChild(heading);
    connectorSection.appendChild(fieldsEl);
    connectorSection.appendChild(updateActions);

    // Delete: a first click reveals what will happen, Confirm Delete does it.
    const deleteActions = document.createElement("div");
    deleteActions.className = "xero-copy-panel__actions";

    const deleteBtn = document.createElement("button");
    deleteBtn.type = "button";
    deleteBtn.className = "action-btn action-btn--danger action-btn--small";
    deleteBtn.textContent = "Delete Template";
    // Greyed out until the usage check below confirms nothing uses it.
    deleteBtn.disabled = true;

    const usageNoteEl = document.createElement("span");
    usageNoteEl.className = "api-url-test__result";
    showPendingMessage(usageNoteEl, "Checking whether this template is used...");

    deleteActions.appendChild(deleteBtn);
    deleteActions.appendChild(usageNoteEl);

    void (async () => {
      try {
        const usedBy: string[] = await findTemplateUsage(item.componentId);
        if (usedBy.length) {
          setResultMessage(usageNoteEl, "warning", `In use by ${usedBy.join(", ")} — cannot delete.`);
          return;
        }
        deleteBtn.disabled = false;
        setResultMessage(usageNoteEl, null);
      } catch (error: unknown) {
        logError("template-usage.check_failed", { processId: item.componentId, message: describeBoomiError(error) });
        setResultMessage(usageNoteEl, false, `Could not check usage: ${describeBoomiError(error)}`);
      }
    })();

    const deleteConfirm = document.createElement("div");
    deleteConfirm.style.display = "none";

    const deleteWarning = document.createElement("div");
    deleteWarning.className = "xero-copy-panel__warning";
    deleteWarning.textContent =
      `Undeploys "${item.name}", deletes its packages and deletes the process itself from Boomi. ` +
      "Its connector stays in Boomi.";

    const deleteConfirmActions = document.createElement("div");
    deleteConfirmActions.className = "xero-copy-panel__actions";

    const confirmDeleteBtn = document.createElement("button");
    confirmDeleteBtn.type = "button";
    confirmDeleteBtn.className = "action-btn action-btn--danger action-btn--small";
    confirmDeleteBtn.textContent = "Confirm Delete";

    const deleteResultEl = document.createElement("span");
    deleteResultEl.className = "api-url-test__result";

    deleteConfirmActions.appendChild(confirmDeleteBtn);
    deleteConfirmActions.appendChild(deleteResultEl);
    deleteConfirm.appendChild(deleteWarning);
    deleteConfirm.appendChild(deleteConfirmActions);

    deleteBtn.addEventListener("click", () => {
      deleteConfirm.style.display = deleteConfirm.style.display === "none" ? "block" : "none";
    });

    confirmDeleteBtn.addEventListener("click", () => {
      handleDeleteTemplate(item, confirmDeleteBtn, deleteResultEl, onDeleted);
    });

    // Token state of the template's connection, with the link to Generate it in
    // Boomi and a Check again button (same line the Settings tab shows).
    const tokenStatusEl = document.createElement("div");
    tokenStatusEl.className = "form-row";
    tokenStatusEl.style.display = "none";

    panel.appendChild(resultEl);
    panel.appendChild(tokenStatusEl);
    panel.appendChild(toggleActions);
    panel.appendChild(connectorSection);
    panel.appendChild(deleteActions);
    panel.appendChild(deleteConfirm);

    let connectionId: string | null = null;
    let connectionXml: string | null = null;
    let fields: OAuthField[] = [];
    let inputs: HTMLInputElement[] = [];

    // Secrets render blank (Boomi only returns their ciphertext); blank means
    // "keep the stored value" in buildUpdatedConnectionXml, so say so.
    const renderFields = (xmlText: string): void => {
      fields = extractOAuthFieldsForCopy(xmlText);
      inputs = renderCopyConnectorFields(fieldsEl, fields);
      appendMicrosoftConnectionGuide(fieldsEl, xmlText, connectionId || undefined);
      const encryptedStatus = extractOAuthEncryptedStatus(xmlText);
      applyStoredCredentialPlaceholders(fields, inputs, xmlText);
      fields.forEach((field, index) => {
        // Token exists server-side — show the test bar. Upload will use a
        // pasted/typed token if any, else prompt the user to login again.
        if (
          field.source === "credentials" &&
          field.attribute === "accessToken" &&
          encryptedStatus.accessTokenIsSet &&
          inputs[index]
        ) {
          const hostRow = inputs[index].closest(".form-row");
          if (hostRow) {
            showOAuthTestConnectionSection(hostRow as HTMLElement);
          }
        }
      });
    };

    showPendingMessage(resultEl, "Loading connection...");

    void (async () => {
      try {
        const processXml: unknown = await executeBoomiRequestLogged(
          "template-connection.process-get",
          buildComponentGetRequest(item.componentId),
          ""
        );
        if (typeof processXml !== "string") {
          throw new Error("Unexpected component response format.");
        }
        const id = extractConnectionId(processXml);
        panel.insertBefore(buildTemplateDeployAndTest(item, processXml), deleteActions);
        const connectionResponse: unknown = await executeBoomiRequestLogged(
          "template-connection.connection-get",
          buildComponentGetRequest(id),
          ""
        );
        if (typeof connectionResponse !== "string") {
          throw new Error("Unexpected connection response format.");
        }
        connectionId = id;
        connectionXml = connectionResponse;

        const xml = connectionXml as string;
        try {
          extractOAuthFields(xml);
        } catch (error: unknown) {
          logInfo("template-connection.no_oauth_settings", {
            template: item.name,
            message: error instanceof Error ? error.message : String(error)
          });
          setResultMessage(resultEl, "warning", NO_OAUTH_CONNECTOR_LABEL);
          return;
        }

        const encryptedStatus = extractOAuthEncryptedStatus(xml);
        toggleActions.style.display = "";
        // Client credentials store no token: the saved secret is what makes
        // the template ready, so that is green too.
        const clientCredentialsReady = /grantType="client_credentials"/.test(xml) && encryptedStatus.clientSecretIsSet;
        setResultMessage(
          resultEl,
          encryptedStatus.isConfigured || clientCredentialsReady ? true : "warning",
          encryptedStatus.isConfigured
            ? "Connection loaded."
            : /grantType="client_credentials"/.test(xml)
              ? encryptedStatus.clientSecretIsSet
                ? "Connection loaded. Boomi gets the token itself (client credentials)."
                : "Connection loaded — click Show Connector, type the app's client secret and Update. No sign-in is needed (client credentials)."
              : "Connection loaded — fill in the connector and Update, then Generate the token in Boomi (see below)."
        );
        loadTokenStatus(tokenStatusEl, xml, id, false, true);
        logInfo("template-connection.loaded", {
          template: item.name,
          processId: item.componentId,
          connectionId,
          accessTokenIsSet: encryptedStatus.accessTokenIsSet,
          clientSecretIsSet: encryptedStatus.clientSecretIsSet
        });
      } catch (error: unknown) {
        logError("template-connection.load_failed", { template: item.name, message: describeBoomiError(error) });
        setResultMessage(resultEl, false, `Could not load connection: ${describeBoomiError(error)}`);
      }
    })();

    showConnectorBtn.addEventListener("click", () => {
      if (!connectionXml) {
        return;
      }
      renderFields(connectionXml);
      connectorSection.style.display = "block";
      toggleActions.style.display = "none";
    });

    updateBtn.addEventListener("click", () => {
      if (!connectionId || !connectionXml) {
        setResultMessage(updateResultEl, false, "Connection not loaded.");
        return;
      }

      const id = connectionId;
      const values = readConnectorValues(fields, inputs);

      updateBtn.disabled = true;
      showPendingMessage(updateResultEl, "Updating connection...");

      void (async () => {
        try {
          // Built on what Boomi has now, not on what this panel loaded: the
          // token may have been generated in Boomi in between.
          const current: unknown = await executeBoomiRequestLogged("template-connection.update-get", buildComponentGetRequest(id), "");
          if (typeof current !== "string") {
            throw new Error("Unexpected connection response format.");
          }
          const updatedXml = buildUpdatedConnectionXml(current, values);
          await executeBoomiRequestLogged("template-connection.update-post", buildComponentPostRequest(id, updatedXml), "");
          // Read back rather than caching what was sent: Boomi returns the
          // secrets re-encrypted, and the form should reflect what is stored.
          const xml: unknown = await executeBoomiRequestLogged(
            "template-connection.update-reread",
            buildComponentGetRequest(id),
            ""
          );
          if (typeof xml === "string") {
            connectionXml = xml;
            renderFields(xml);
          }
          showPendingMessage(updateResultEl, "Packaging template process...");
          // Same as Load Connection's Update: repackage the process so the
          // updated connector is deployable, not just saved.
          await executeBoomiRequestLogged(
            "template-connection.package",
            buildPackagedComponentRequest(item.componentId),
            ""
          );
          logInfo("template-connection.update.success", { template: item.name, connectionId: id });
          loadTokenStatus(tokenStatusEl, connectionXml as string, id, true, true);

          // Live processes keep the connection version they were packaged
          // with, so every one sharing this connector is deployed again.
          showPendingMessage(updateResultEl, "Finding the connections that use this template...");
          let outcome: { redeployed: string[]; failed: string[] };
          try {
            const users: ConnectionUser[] = await findConnectionUsers(id);
            outcome = await redeployLiveProcesses(users, (message) => showPendingMessage(updateResultEl, message));
          } catch (error: unknown) {
            throw new Error(`the connector is saved, but the connections using it were not redeployed: ${describeBoomiError(error)}. Click Update again.`);
          }
          const environmentName = currentEnvironment ? currentEnvironment.name : "";
          if (outcome.failed.length) {
            setResultMessage(
              updateResultEl,
              "warning",
              `Connector saved, but still running the old version in ${environmentName}: ${outcome.failed.join(", ")}. Click Update again to retry.`
            );
          } else {
            setResultMessage(
              updateResultEl,
              true,
              outcome.redeployed.length
                ? `Connector saved and redeployed in ${environmentName}: ${outcome.redeployed.join(", ")}.`
                : "Connection updated and template process packaged."
            );
          }
        } catch (error: unknown) {
          logError("template-connection.update_failed", { template: item.name, message: describeBoomiError(error) });
          setResultMessage(updateResultEl, false, `Update failed: ${describeBoomiError(error)}`);
        }

        updateBtn.disabled = false;
      })();
    });

    return panel;
  }

  // Components that use a component, as "Name (type)". Boomi's
  // ComponentReference covers every kind of use — an API Service route to a
  // process shows up here as a reference from the webservice. References are
  // kept per parent version, so only those from a parent's current, live
  // version count; older versions that used to reference it do not.
  // ignoreParentIds drops references the caller's own action removes anyway.
  // parentCache shares parent lookups across a list of checks.
  async function queryComponentParentVersions(componentId: string, ignoreParentIds: string[] = []): Promise<Map<string, number>> {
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

  async function findComponentUsage(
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

  // ── Shared template connection ──────────────────────────────────────────
  //
  // A connection made by Create Connection is a copy of the template's process
  // that keeps pointing at the template's own connection component. The
  // supervisor saves the client secret (or generates the token) once, on the
  // template; nobody enters it again, and one Standard license covers every
  // process using it. Two things follow:
  //  - the connector is edited on the template only (Settings shows it read-only);
  //  - a deployed process runs the connection version it was packaged with, so
  //    Update on the template repackages and redeploys every live process using it.

  type ConnectionUser = { id: string; name: string };

  // Live processes whose current version uses a connection, the template included.
  async function findConnectionUsers(connectionId: string): Promise<ConnectionUser[]> {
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

  // Repackages and redeploys the processes that are live in the current
  // environment, so they run the connection as it is saved now.
  async function redeployLiveProcesses(
    users: ConnectionUser[],
    onProgress: (message: string) => void
  ): Promise<{ redeployed: string[]; failed: string[] }> {
    const redeployed: string[] = [];
    const failed: string[] = [];
    const environment = currentEnvironment;
    if (!environment || !users.length) {
      return { redeployed, failed };
    }
    const deployed: Set<string> = await loadDeployedProcessIds();
    const live = users.filter((user) => deployed.has(user.id));
    await runSequentially(live, async (user, index) => {
      onProgress(`Redeploying "${user.name}" (${index + 1} of ${live.length})...`);
      try {
        const { deployResult } = await packageAndDeployComponent(
          "shared-connection.redeploy",
          user.id,
          environment.id,
          "Redeployed after the shared template connection was updated",
          ""
        );
        const outcome = describeDeployOutcome(deployResult);
        if (outcome.deployed) {
          redeployed.push(user.name);
        } else {
          failed.push(`"${user.name}"${outcome.message ? ` (${outcome.message})` : ""}`);
        }
      } catch (error: unknown) {
        failed.push(`"${user.name}" (${describeBoomiError(error)})`);
      }
    });
    logInfo("shared-connection.redeployed", { redeployed, failed });
    return { redeployed, failed };
  }

  // What still has to be done on a template's connection before connections can
  // share it; "" when it is ready. "Saved" is all Boomi reveals: whether the
  // credentials work is what the template's Test Upload is for.
  function describeMissingTemplateSetup(connectionXml: string): string {
    let fields: OAuthField[];
    try {
      fields = extractOAuthFields(connectionXml);
    } catch {
      return ""; // No OAuth 2.0 block: nothing to save.
    }
    const status = extractOAuthEncryptedStatus(connectionXml);
    if (!findConnectorValue(fields, "httpSettings", "url")) {
      return "no Connection URL saved";
    }
    if (/grantType="client_credentials"/.test(connectionXml)) {
      return status.clientSecretIsSet ? "" : "no client secret saved";
    }
    return status.accessTokenIsSet ? "" : "token not generated in Boomi yet";
  }

  // Why a template cannot be deleted: everything using its process, plus the
  // connections that share its connector (deleting the template would leave
  // them with no screen to change the login on).
  async function findTemplateUsage(processId: string): Promise<string[]> {
    const usedBy: string[] = await findComponentUsage(processId);
    const processXml: unknown = await executeBoomiRequestLogged("template-usage.process-get", buildComponentGetRequest(processId), "");
    if (typeof processXml !== "string") {
      throw new Error("Unexpected component response format.");
    }
    let connectionId: string;
    try {
      connectionId = extractConnectionId(processXml);
    } catch {
      return usedBy; // No connector, so nothing to share.
    }
    const users = (await findConnectionUsers(connectionId)).filter((user) => user.id !== processId);
    if (!users.length) {
      return usedBy;
    }
    // Delete Connection removes the route and deployment but leaves the process
    // component in Boomi; such a leftover is not a connection any more.
    const active: Set<string> = await loadDeployedProcessIds();
    const gateway: ApiGateway = await findApiGateway("template-usage", "");
    const webserviceXml: unknown = await executeBoomiRequestLogged("template-usage.webservice-get", buildComponentGetRequest(gateway.componentId), "");
    if (typeof webserviceXml !== "string") {
      throw new Error("Unexpected webservice component response format.");
    }
    collectApiRoutes(webserviceXml).forEach((route) => active.add(route.processId));
    return usedBy.concat(users.filter((user) => active.has(user.id)).map((user) => `"${user.name}" (shares its connector)`));
  }

  // Deletes a template process that nothing uses (findTemplateUsage):
  // undeploy, delete its packages (a deployed or packaged component counts as
  // in use), then delete the component itself. Its connector stays in Boomi.
  function handleDeleteTemplate(
    item: { componentId: string; name: string },
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onDeleted: () => void
  ): void {
    const pendingMessage = `Deleting template "${item.name}"...`;
    confirmBtn.disabled = true;
    showPendingMessage(resultEl, "Checking usage...");

    // Checked again here, not just when the editor opened: something may
    // have started using the template since.
    void (async () => {
      try {
        const usedBy: string[] = await findTemplateUsage(item.componentId);
        if (usedBy.length) {
          throw new Error(`In use by ${usedBy.join(", ")} — cannot delete.`);
        }

        showPendingMessage(resultEl, "Undeploying...");
        const deploymentQueryResult: unknown = await executeBoomiRequestLogged(
          "delete-template.deployment-query",
          buildDeploymentQueryByComponentRequest(item.componentId),
          pendingMessage
        );
        const deploymentIds = collectQueryResultValues(deepParse(deploymentQueryResult), "id");
        logInfo("delete-template.deployments_found", { processId: item.componentId, deploymentIds });
        await runSequentially(deploymentIds, async (deploymentId, index) => {
          await executeBoomiRequestLogged(
            `delete-template.undeploy.${index + 1}-of-${deploymentIds.length}`,
            buildDeployedPackageDeleteRequest(deploymentId),
            pendingMessage
          );
        });

        showPendingMessage(resultEl, "Deleting packages...");
        const packageQueryResult: unknown = await executeBoomiRequestLogged(
          "delete-template.package-query",
          buildPackagedComponentQueryRequest(item.componentId),
          pendingMessage
        );
        const packageIds = collectQueryResultValues(deepParse(packageQueryResult), "packageId");
        logInfo("delete-template.packages_found", { processId: item.componentId, packageIds });
        await runSequentially(packageIds, async (packageId, index) => {
          await executeBoomiRequestLogged(
            `delete-template.package-delete.${index + 1}-of-${packageIds.length}`,
            buildPackagedComponentDeleteRequest(packageId),
            pendingMessage
          );
        });

        showPendingMessage(resultEl, "Deleting process...");
        await executeBoomiRequestLogged(
          "delete-template.component-delete",
          buildComponentDeleteRequest(item.componentId),
          pendingMessage
        );
        logInfo("delete-template.success", { processId: item.componentId, name: item.name });
        onDeleted();
      } catch (error: unknown) {
        logError("delete-template.failed", { processId: item.componentId, message: describeBoomiError(error) });
        setResultMessage(resultEl, false, `Delete failed: ${describeBoomiError(error)}`);
        setStatus("");
        confirmBtn.disabled = false;
      }
    })();
  }

  function buildCreateTemplateChooser(): HTMLElement {
    const panel = document.createElement("div");
    panel.className = "xero-copy-panel";

    const providerField = document.createElement("div");
    providerField.className = "xero-copy-panel__field";
    const providerLabel = document.createElement("label");
    providerLabel.textContent = "Provider";
    const select = document.createElement("select");
    CREATE_CONNECTION_PROVIDERS.forEach((provider) => {
      const option = document.createElement("option");
      option.value = provider.tag;
      option.textContent = provider.label;
      select.appendChild(option);
    });
    providerField.appendChild(providerLabel);
    providerField.appendChild(select);

    // Microsoft templates: the Entra app's IDs (never its secret, which is
    // typed into the template's connector afterwards).
    const makeField = (labelText: string, placeholder: string): { field: HTMLElement; input: HTMLInputElement } => {
      const field = document.createElement("div");
      field.className = "xero-copy-panel__field";
      const label = document.createElement("label");
      label.textContent = labelText;
      const input = document.createElement("input");
      input.type = "text";
      input.placeholder = placeholder;
      input.autocomplete = "off";
      field.appendChild(label);
      field.appendChild(input);
      return { field, input };
    };
    const tenantField = makeField("Microsoft tenant ID", "Directory (tenant) ID from the Entra app registration");
    const clientField = makeField("App client ID", "Application (client) ID from the Entra app registration");
    const orgField = makeField("Dynamics org URL", "https://<org>.crm5.dynamics.com");
    const microsoftNote = document.createElement("div");
    microsoftNote.className = "xero-copy-panel__warning";
    microsoftNote.textContent =
      "Uses the client-credentials grant: Boomi gets the token itself, nobody signs in. The app needs admin-consented " +
      "application permissions (Graph: Sites.ReadWrite.All; Dataverse: an Application User with a security role). " +
      "Its client secret is typed into the template's connector after it is created.";
    const microsoftFields = document.createElement("div");
    microsoftFields.append(microsoftNote, buildCreateTemplateMicrosoftGuide(clientField.input), tenantField.field, clientField.field, orgField.field);
    const syncMicrosoftFields = (): void => {
      microsoftFields.style.display = isMicrosoftProvider(select.value) ? "" : "none";
      orgField.field.style.display = select.value === "dynamics365dataverse" ? "" : "none";
    };
    select.addEventListener("change", syncMicrosoftFields);
    syncMicrosoftFields();

    const urlPathField = document.createElement("div");
    urlPathField.className = "xero-copy-panel__field";
    const urlPathLabel = document.createElement("label");
    urlPathLabel.textContent = "API urlPath";
    const urlPathInput = document.createElement("input");
    urlPathInput.type = "text";
    urlPathInput.placeholder = "template";
    urlPathField.appendChild(urlPathLabel);
    urlPathField.appendChild(urlPathInput);

    const actions = document.createElement("div");
    actions.className = "xero-copy-panel__actions";

    const confirmBtn = document.createElement("button");
    confirmBtn.type = "button";
    confirmBtn.className = "action-btn action-btn--primary action-btn--small";
    confirmBtn.textContent = "Create Template";

    const resultEl = document.createElement("span");
    resultEl.className = "api-url-test__result";

    actions.appendChild(confirmBtn);
    actions.appendChild(resultEl);

    confirmBtn.addEventListener("click", () => {
      const provider = CREATE_CONNECTION_PROVIDERS.find((entry) => entry.tag === select.value);

      if (!provider) {
        setResultMessage(resultEl, false, "Choose a provider.");
        return;
      }

      let microsoft: MicrosoftTemplateSettings | undefined;
      if (isMicrosoftProvider(provider.tag)) {
        const settings = readMicrosoftTemplateSettings(provider.tag, tenantField.input.value, clientField.input.value, orgField.input.value);
        if (typeof settings === "string") {
          setResultMessage(resultEl, false, settings);
          return;
        }
        microsoft = settings;
      }

      handleCreateTemplateConfirm(provider, urlPathInput, confirmBtn, resultEl, microsoft);
    });

    panel.appendChild(providerField);
    panel.appendChild(microsoftFields);
    panel.appendChild(urlPathField);
    panel.appendChild(actions);

    return panel;
  }

  function handleCreateTemplateConfirm(
    provider: Provider,
    urlPathInput: HTMLInputElement,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    microsoft?: MicrosoftTemplateSettings
  ): void {
    const templateName = `${provider.label} Template Process`;
    const rootFolderName = getBoomiTemplateRootFolderName();

    if (!rootFolderName) {
      setResultMessage(resultEl, false, "Could not derive the root folder name — no logged-in user email found.");
      return;
    }

    let blueprint: TemplateBlueprint;
    try {
      blueprint = buildTemplateBlueprint(provider.tag, microsoft);
    } catch (error: unknown) {
      setResultMessage(resultEl, false, describeBoomiError(error));
      return;
    }

    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(`Building the ${provider.label} template...`);

    let routesForRoute: ApiRoute[] = [];

    void (async () => {
      try {
        const routes: ApiRoute[] = await loadApiRoutes(provider.tag, "create-template", "Finding existing routes...");
        routesForRoute = routes;
        const rootFolderResult: unknown = await executeBoomiRequestLogged(
          "create-template.root-folder-query",
          buildFolderQueryRequest(rootFolderName),
          `Finding root folder "${rootFolderName}"...`
        );

        let rootFolderId: string;
        const existingRootFolderId = extractFolderId(rootFolderResult, false);

        if (existingRootFolderId) {
          rootFolderId = existingRootFolderId;
        } else {
          setStatus(`Creating root folder "${rootFolderName}"...`);
          const created: unknown = await executeBoomiRequestLogged(
            "create-template.root-folder-create",
            buildFolderCreateRequest(rootFolderName, ""),
            `Creating root folder "${rootFolderName}"...`
          );
          const createdFolderId = extractFolderId(created);
          if (!createdFolderId) {
            throw new Error(`Root folder "${rootFolderName}" was created but returned no id.`);
          }
          rootFolderId = createdFolderId;
        }

        let folderId: string;
        setStatus(`Finding folder "${provider.label}"...`);
        const providerFolderResult: unknown = await executeBoomiRequestLogged(
          "create-template.provider-folder-query",
          buildFolderQueryRequest(provider.label, rootFolderId),
          `Finding folder "${provider.label}"...`
        );
        const existingFolderId = extractFolderId(providerFolderResult, false);
        if (existingFolderId) {
          folderId = existingFolderId;
        } else {
          setStatus(`Creating folder "${provider.label}"...`);
          const created: unknown = await executeBoomiRequestLogged(
            "create-template.provider-folder-create",
            buildFolderCreateRequest(provider.label, rootFolderId),
            `Creating folder "${provider.label}"...`
          );
          const createdFolderId = extractFolderId(created);
          if (!createdFolderId) {
            throw new Error(`Folder "${provider.label}" was created but returned no id.`);
          }
          folderId = createdFolderId;
        }

        const folderFullPath = `${rootFolderName}/${provider.label}`;

        setStatus("Creating the connection...");
        const connectionResult: unknown = await executeBoomiRequestLogged(
          "create-template.connection-create",
          buildComponentCreateRequest(
            buildNewOAuth2ConnectionXml(
              `${provider.label} HTTP Client Connection`,
              folderId,
              provider.label,
              folderFullPath,
              blueprint.connection
            )
          ),
          "Creating the connection..."
        );
        if (typeof connectionResult !== "string") {
          throw new Error("Unexpected create-connection response format.");
        }
        const connectionId = extractComponentId(connectionResult);
        // Boomi numbers duplicate names ("... Connection 8"), so read back the
        // name and folder it actually saved for the Generate instructions.
        const savedConnection = parseXmlDocument(connectionResult).documentElement;
        const connectionName =
          (savedConnection && savedConnection.getAttribute("name")) || `${provider.label} HTTP Client Connection`;
        const connectionFolder = (savedConnection && savedConnection.getAttribute("folderFullPath")) || folderFullPath;

        setStatus("Creating the operation...");
        const operationResult: unknown = await executeBoomiRequestLogged(
          "create-template.operation-create",
          buildComponentCreateRequest(
            buildNewHttpOperationXml(`${provider.label} HTTP Send Operation`, folderId, provider.label, folderFullPath, blueprint.operation)
          ),
          "Creating the operation..."
        );
        if (typeof operationResult !== "string") {
          throw new Error("Unexpected create-operation response format.");
        }
        const operationId = extractComponentId(operationResult);

        setStatus("Creating the listen operation...");
        const listenOperationResult: unknown = await executeBoomiRequestLogged(
          "create-template.listen-operation-create",
          buildComponentCreateRequest(
            buildNewWssListenOperationXml(
              `${provider.label} WSS Listen Operation`,
              folderId,
              provider.label,
              folderFullPath,
              provider.tag
            )
          ),
          "Creating the listen operation..."
        );
        if (typeof listenOperationResult !== "string") {
          throw new Error("Unexpected create-listen-operation response format.");
        }
        const listenOperationId = extractComponentId(listenOperationResult);

        setStatus("Creating the template process...");
        const processResult: unknown = await executeBoomiRequestLogged(
          "create-template.process-create",
          buildComponentCreateRequest(
            buildNewTemplateProcessXml(
              templateName,
              folderId,
              provider.label,
              folderFullPath,
              connectionId,
              operationId,
              listenOperationId,
              blueprint.script
            )
          ),
          "Creating the template process..."
        );
        if (typeof processResult !== "string") {
          throw new Error("Unexpected create-process response format.");
        }
        const createdProcessId = extractComponentId(processResult);
        // Numbered like the connection when the name is taken ("... Process 8").
        const savedProcess = parseXmlDocument(processResult).documentElement;
        const savedTemplateName = (savedProcess && savedProcess.getAttribute("name")) || templateName;

        await executeBoomiRequestLogged(
          "create-template.package",
          buildPackagedComponentRequest(createdProcessId),
          "Packaging the template process..."
        );

        // handleAddApiEndpointConfirm reports its own status/result messages
        // and always re-enables confirmBtn — on failure it never calls
        // onSuccess, so this promise simply never resolves and the code
        // below is skipped, rather than showing a second, conflicting
        // success message.
        const processId: string = await new Promise<string>((resolve) => {
          const item: XeroProcessItem = { id: createdProcessId, name: savedTemplateName, type: "process" };
          const context: ProviderContext = { tag: provider.tag, label: provider.label, routes: routesForRoute };

          handleAddApiEndpointConfirm(item, createdProcessId, context, urlPathInput, confirmBtn, resultEl, () => {
            resolve(createdProcessId);
          });
        });

        if (blueprint.usesGenerate) {
          setResultMessage(resultEl, true, `Created "${savedTemplateName}" and added its API route.`);
          appendGenerateTokenInstructions(resultEl, connectionId, connectionName, connectionFolder);
          showNewTemplateTokenStatus(resultEl, connectionId);
        } else {
          // Client credentials: no sign-in. Boomi fetches the token itself once
          // the connection has its client secret.
          setResultMessage(
            resultEl,
            true,
            `Created "${savedTemplateName}" and added its API route. Next, in the template list below: open it, ` +
              "Show Connector, type the app's client secret and Update; then Deploy and Test Upload."
          );
        }
        setStatus("Ready.");
        logInfo("create-template.success", { provider: provider.tag, processId });
      } catch (error: unknown) {
        setResultMessage(resultEl, false, `Create template failed — ${describeBoomiError(error)}`);
        handleBoomiActionError("Create template", error);
      }

      confirmBtn.disabled = false;
    })();
  }

  // ── User tab helpers ────────────────────────────────────────────

  function switchTab(tabName: string): void {
    const tabs = document.querySelectorAll<HTMLElement>(".top-tab");
    const panes = document.querySelectorAll<HTMLElement>(".top-pane");

    tabs.forEach((tab) => {
      if (tab.getAttribute("data-top-tab") === tabName) {
        tab.classList.add("is-active");
      } else {
        tab.classList.remove("is-active");
      }
    });

    panes.forEach((pane) => {
      if (pane.id === `pane-${tabName}`) {
        pane.classList.add("is-active");
      } else {
        pane.classList.remove("is-active");
      }
    });

    // Only show OAuth action buttons when on the settings tab
    if (tabName !== "settings") {
      hideOAuthFormActions();
    } else if (tabName === "settings" && oauthConnectionFormEl && oauthConnectionFormEl.style.display !== "none" && oauthFormActionsEl) {
      oauthFormActionsEl.style.display = "flex";
    }
  }

  // The names people know these values by (Salesforce's App Manager calls the
  // client id and secret Consumer Key and Consumer Secret). The XML name stays
  // available as the label's tooltip.
  function getConnectorFieldLabel(field: OAuthField): string {
    if (field.source === "httpSettings" && field.attribute === "url") {
      return "Connection URL";
    }
    if (field.source === "authorizationTokenEndpoint") {
      return "Authorization URL";
    }
    if (field.source === "accessTokenEndpoint") {
      return "Token URL";
    }
    if (field.source === "scope") {
      return "Scope";
    }
    const credentialLabels: Record<string, string> = {
      clientId: "Client ID (Consumer Key)",
      clientSecret: "Client Secret (Consumer Secret)",
      accessTokenKey: "Access Token Key"
    };
    return (field.source === "credentials" && credentialLabels[field.attribute]) || field.label;
  }

  function buildConnectorFieldLabel(field: OAuthField): HTMLLabelElement {
    const label = document.createElement("label");
    label.textContent = getConnectorFieldLabel(field);
    label.title = field.label;
    return label;
  }

  // Set once with the template and rarely touched again, so they sit folded
  // away under Advanced instead of between the values people do change.
  function isAdvancedConnectorField(field: OAuthField): boolean {
    return field.source === "authorizationTokenEndpoint" || field.source === "accessTokenEndpoint" || field.source === "scope";
  }

  // The folded "Advanced" group at the end of a connector form, created the
  // first time an advanced field needs it.
  function getAdvancedFieldsGroup(container: HTMLElement): HTMLElement {
    let group = container.querySelector<HTMLElement>(":scope > details[data-advanced-fields]");
    if (!group) {
      group = document.createElement("details");
      group.setAttribute("data-advanced-fields", "");
      group.style.cssText = "margin-top: 8px; border: 1px solid #e2e7ec; border-radius: 3px; padding: 6px 10px;";
      const summary = document.createElement("summary");
      summary.textContent = "Advanced: token URL, authorization URL, scope";
      summary.style.cssText = "cursor: pointer; font-size: 12px; font-weight: 600; color: #4a5b6b;";
      group.appendChild(summary);
      container.appendChild(group);
    }
    return group;
  }

  // accessTokenKey is a Boomi-side label the user invents, so it is the one
  // OAuth field that gets a Random button: generates a UUID via generateUuid().
  function isAccessTokenKeyField(field: OAuthField): boolean {
    return field.source === "credentials" && field.attribute === "accessTokenKey";
  }

  // Same input+button row shape as the accessToken Login button in
  // renderCopyConnectorFields; the value lands in input.value, so the existing
  // readOAuthFieldValues/readConnectorValues pick it up on save unchanged.
  function buildAccessTokenKeyRandomRow(input: HTMLInputElement): HTMLElement {
    const tokenRow = document.createElement("div");
    tokenRow.className = "xero-copy-panel__token-row";

    const randomBtn = document.createElement("button");
    randomBtn.type = "button";
    randomBtn.className = "action-btn action-btn--small";
    randomBtn.textContent = "Random";
    randomBtn.title = "Generate a random Access Token Key";
    randomBtn.addEventListener("click", () => {
      input.value = generateUuid();
    });

    tokenRow.appendChild(input);
    tokenRow.appendChild(randomBtn);
    return tokenRow;
  }

  function generateUuid(): string {
    if (typeof crypto !== "undefined" && typeof (crypto as Crypto & { randomUUID?: () => string }).randomUUID === "function") {
      return (crypto as Crypto & { randomUUID: () => string }).randomUUID();
    }
    return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
      const r = (Math.random() * 16) | 0;
      const v = c === "x" ? r : (r & 0x3) | 0x8;
      return v.toString(16);
    });
  }

  function findBoomiUsernameForCurrentUser(doc: Document, user: LoggedInUser | null): string | null {
    const userEls = getSharedWebServerUserElements(doc);
    if (userEls.length === 0) {
      return null;
    }

    if (user) {
      const userId = (user.id || "").toLowerCase();
      const userName = (user.mail || "").toLowerCase();

      // Exact match against id or name
      for (const el of userEls) {
        const username = el.getAttribute("username") || "";
        if ((userId && username.toLowerCase() === userId) || (userName && username.toLowerCase() === userName)) {
          return username;
        }
      }

      // Suffix match: username ends with ".{id}" or ".{name}"
      for (const el of userEls) {
        const username = el.getAttribute("username") || "";
        if (userId && username.toLowerCase().endsWith(`.${userId}`)) {
          return username;
        }
        if (userName && username.toLowerCase().endsWith(`.${userName}`)) {
          return username;
        }
      }
    }

    return null;
  }
  function extractTokenForUsername(doc: Document, targetUsername: string): string | null {
    const userEls = getSharedWebServerUserElements(doc);
    for (const el of userEls) {
      if ((el.getAttribute("username") || "") === targetUsername) {
        return el.getAttribute("token");
      }
    }
    return null;
  }

  function buildUpdatedSharedWebServerXml(xmlText: string, targetUsername: string, newToken: string): string {
    const doc = parseXmlDocument(xmlText);
    const userEls = getSharedWebServerUserElements(doc);
    let found = false;

    for (const el of userEls) {
      if ((el.getAttribute("username") || "") === targetUsername) {
        el.setAttribute("token", newToken);
        found = true;
        break;
      }
    }

    if (!found) {
      throw new Error(`User "${targetUsername}" not found in SharedWebServer XML.`);
    }

    return new XMLSerializer().serializeToString(doc);
  }

  function buildSharedWebServerGetRequest(atomId: string): BoomiSendRequest {
    return {
      url: getBoomiSharedWebServerUrl(atomId),
      method: "GET",
      headers: getBoomiDefaultHeaders("application/xml"),
      skipHttpError: true,
      outputBody: true
    };
  }

  function buildSharedWebServerPostRequest(atomId: string, body: string): BoomiSendRequest {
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

  function setUserPasswordStatus(message: string, isError?: boolean): void {
    if (!userPasswordStatusEl) {
      return;
    }
    paintMessage(userPasswordStatusEl, message, isError, "#27ae60");
  }

  // Show or hide the tabs bar, tab panes, and the "Hello, user" area when the
  // logged-in user is not registered in Boomi. In that case only a simple
  // message is shown instead of the full settings UI.
  function setBoomiUserUiVisibility(visible: boolean, message?: string): void {
    const tabsBar = document.querySelector<HTMLElement>(".top-tabs");
    if (tabsBar) {
      tabsBar.style.display = visible ? "" : "none";
    }
    document.querySelectorAll<HTMLElement>(".top-pane").forEach((pane) => {
      (pane as HTMLElement).style.display = visible ? "" : "none";
    });
    const helloArea = loggedInUserEl ? loggedInUserEl.parentElement : null;
    if (helloArea) {
      helloArea.style.display = visible ? "" : "none";
    }
    let noticeEl = document.getElementById("boomi-user-notice");
    if (visible) {
      if (noticeEl) {
        noticeEl.remove();
      }
      return;
    }
    if (!noticeEl) {
      noticeEl = document.createElement("div");
      noticeEl.id = "boomi-user-notice";
      noticeEl.style.cssText = "padding: 24px 16px; font-size: 15px; color: #c0392b; background-color: #fdf0ee; border: 1px solid #e6b8b0; border-radius: 4px; margin: 16px;";
      const rootEl = document.querySelector<HTMLElement>(".r-view") || document.body;
      rootEl.appendChild(noticeEl);
    }
    noticeEl.textContent = message || "Current user is not registered in Boomi. Please contact your administrator.";
  }

  // While the Boomi account lookup is still pending, show ONLY a spinner so the
  // tabs/content do not flash before we know whether the user is registered.
  function setBoomiUserLoadingState(_loading?: boolean): void {
    setBoomiUserUiVisibility(false, "");
    const loadingEl = document.getElementById("boomi-user-notice");
    if (loadingEl) {
      loadingEl.style.color = "#2c3e50";
      loadingEl.style.backgroundColor = "#f4f7fa";
      loadingEl.style.borderColor = "#c9d6e2";
      loadingEl.innerHTML = '<span style="display:inline-block;width:16px;height:16px;margin-right:8px;vertical-align:-3px;border:2px solid #3498db;border-top-color:transparent;border-radius:50%;animation:boomi-spin 0.8s linear infinite;"></span>Checking your Boomi account...';
    }
    let styleEl = document.getElementById("boomi-spin-style");
    if (!styleEl) {
      styleEl = document.createElement("style");
      styleEl.id = "boomi-spin-style";
      styleEl.textContent = "@keyframes boomi-spin{from{transform:rotate(0deg);}to{transform:rotate(360deg);}}";
      document.head.appendChild(styleEl);
    }
  }
  // The current user's Shared Web Server user lives on one environment's
  // runtime. Looks through the account's environments other than the current
  // one and returns the first whose runtime has that user.
  async function findOtherEnvironmentOfCurrentUser(): Promise<{
    doc: Document;
    xmlText: string;
    boomiUsername: string;
    environment: BoomiEnvironment;
    atomId: string;
  } | null> {
    let environments: BoomiEnvironment[];
    try {
      environments = await findAccountEnvironments();
    } catch (_error) {
      return null;
    }
    for (const environment of environments) {
      if (currentEnvironment && environment.id === currentEnvironment.id) {
        continue;
      }
      try {
        const atomId = (await queryAttachedAtomIds(environment.id))[0];
        if (!atomId) {
          continue;
        }
        const response: unknown = await executeBoomiRequest(buildSharedWebServerGetRequest(atomId), "");
        if (typeof response !== "string") {
          continue;
        }
        const doc = parseXmlDocument(response);
        const boomiUsername = findBoomiUsernameForCurrentUser(doc, currentUser);
        if (boomiUsername) {
          return { doc, xmlText: response, boomiUsername, environment, atomId };
        }
      } catch (_error) {
        // This environment cannot be read; try the next one.
      }
    }
    return null;
  }

  async function loadUserPassword(): Promise<string | null> {
    if (!userTokenDisplayEl) {
      return null;
    }
    const tokenEl: HTMLElement = userTokenDisplayEl;
    paintMessage(tokenEl, "Loading...", false, "");
    setUserPasswordStatus("");
    if (resetTokenBtn) {
      resetTokenBtn.disabled = true;
    }
    if (!client) {
      tokenEl.textContent = "Service client unavailable.";
      setUserPasswordStatus("Messaging client not initialized.", true);
      return null;
    }
    setStatus("");
    try {
      let atomId: string = await findSharedWebServerAtomId("user-password", "");
      const response: unknown = await executeBoomiRequest(buildSharedWebServerGetRequest(atomId), "");
      setStatus("");
      if (typeof response !== "string") {
        throw new Error("Unexpected SharedWebServer response format.");
      }
      const xmlText: string = response;
      sharedWebServerXmlCache = xmlText;
      let doc: Document;
      try {
        doc = parseXmlDocument(xmlText);
      } catch (parseError) {
        const message = parseError instanceof Error ? parseError.message : String(parseError);
        tokenEl.textContent = "Failed to parse Boomi response.";
        setUserPasswordStatus(`Error parsing Shared Web Server settings: ${message}`, true);
        return null;
      }
      // The API gateway is served from this Shared Web Server's base URL.
      const baseUrlEl = collectElementsByLocalName(doc, "baseUrl")[0];
      currentApiGatewayBaseUrl = baseUrlEl && baseUrlEl.textContent ? baseUrlEl.textContent.trim() : null;
      logInfo("api-gateway.base_url", { baseUrl: currentApiGatewayBaseUrl });
      let boomiUsername = findBoomiUsernameForCurrentUser(doc, currentUser);
      // Exception: a setup user managing an account they chose is not one of
      // its users, and is let in anyway.
      const isManagingChosenAccount = needsAccountIdInput() && !!readManagedAccountId();
      // A user belongs to one environment's runtime. When it is not in the
      // default one, look in the account's other environments and switch to
      // the one that has it.
      if (!boomiUsername && !isManagingChosenAccount) {
        const other = await findOtherEnvironmentOfCurrentUser();
        if (other) {
          doc = other.doc;
          boomiUsername = other.boomiUsername;
          currentEnvironment = other.environment;
          currentEnvironmentClassification = other.environment.classification || currentEnvironmentClassification;
          currentSharedWebServerAtomId = other.atomId;
          atomId = other.atomId;
          sharedWebServerXmlCache = other.xmlText;
          const otherBaseUrlEl = collectElementsByLocalName(doc, "baseUrl")[0];
          currentApiGatewayBaseUrl = otherBaseUrlEl && otherBaseUrlEl.textContent ? otherBaseUrlEl.textContent.trim() : null;
          logInfo("user-password.environment_switched", { environment: other.environment, atomId: other.atomId });
        }
      }
      const actingUser = isManagingChosenAccount ? readActingUser() : "";
      if (actingUser) {
        const match = getSharedWebServerUserElements(doc)
          .map((el) => el.getAttribute("username") || "")
          .find((username) => username.toLowerCase() === actingUser.toLowerCase());
        if (match) {
          boomiUsername = match;
          logInfo("switch-user.acting_as", { accountId: getBoomiAccountId(), user: match });
        } else {
          // Gone from the runtime (e.g. re-created): back to administrator.
          logError("switch-user.user_not_on_runtime", { accountId: getBoomiAccountId(), user: actingUser });
          writeActingUser("");
        }
      }
      // Admins (not switched to one of the users) get the users, not a token.
      void showUserTabContent(!actingUser && (await canManageSharedWebServerUsers()), atomId, doc);
      if (!boomiUsername && isManagingChosenAccount) {
        tokenEl.textContent = "Managing as administrator";
        setUserPasswordStatus("Managing this account as an administrator; it has no Boomi user for you.");
        setBoomiUserUiVisibility(true);
        renderManagedAccountBadge();
        return getLoggedInMail();
      }
      if (!boomiUsername) {
        tokenEl.textContent = "Current user is not registered in Boomi";
        setUserPasswordStatus("No Shared Web Server user matches the current user (by id, name, or <atom:password> token).", true);
        if (resetTokenBtn) {
          resetTokenBtn.disabled = true;
        }
        setBoomiUserUiVisibility(false, "The current user is not registered in Boomi, so user settings are unavailable.");
        const noticeEl = document.getElementById("boomi-user-notice");
        if (noticeEl) {
          noticeEl.style.color = "#c0392b";
          noticeEl.style.backgroundColor = "#fdedec";
          noticeEl.style.borderColor = "#f5b7b1";
        }
        return null;
      }
      // The user is registered: drop the "Checking your Boomi account..."
      // spinner and reveal the tabs again.
      setBoomiUserUiVisibility(true);
      const passwordValue = extractTokenForUsername(doc, boomiUsername);
      currentBoomiUsername = boomiUsername;
      currentBoomiToken = passwordValue;
      tokenEl.textContent = passwordValue || "(No token yet)";
      setUserPasswordStatus(
        passwordValue
          ? `Token loaded for Boomi user "${boomiUsername}".`
          : `Boomi user "${boomiUsername}" has no token yet: press Reset Token to create one.`
      );
      if (resetTokenBtn) {
        resetTokenBtn.disabled = false;
      }
      if (isManagingChosenAccount) {
        renderManagedAccountBadge();
      }
      return boomiUsername;
    } catch (error: unknown) {
      setStatus("");
      setBoomiUserUiVisibility(true);
      const message = error instanceof Error ? error.message : String(error);
      tokenEl.textContent = "Failed to load token.";
      setUserPasswordStatus(`Error loading token: ${message}`, true);
      return null;
    }
  }

  // The User tab: the User management box for an admin, else the user's own
  // token. Built afresh from the runtime's settings each time the tab loads.
  async function showUserTabContent(isAdmin: boolean, atomId: string, doc: Document): Promise<void> {
    const managementEl = document.getElementById("user-management-section");
    const tokenSectionEl = document.getElementById("user-token-section");
    if (!managementEl || !tokenSectionEl) {
      return;
    }
    managementEl.innerHTML = "";
    if (isAdmin) {
      managementEl.appendChild(buildUserManagementEl(atomId, listSharedWebServerUsers(doc)));
    }
    managementEl.style.display = isAdmin ? "" : "none";
    tokenSectionEl.style.display = isAdmin ? "none" : "";
  }

  // Resolves to null once the token is reset, or to the reason it was not.
  function handleResetToken(): Promise<string | null> {
    if (!sharedWebServerXmlCache) {
      setUserPasswordStatus("Token data not loaded. Please open this page first.", true);
      return Promise.resolve("Token data not loaded. Please open this page first.");
    }

    let doc: Document;
    try {
      doc = parseXmlDocument(sharedWebServerXmlCache);
    } catch (error: unknown) {
      const typedError = error as { message?: string };
      setUserPasswordStatus(`XML parse error: ${typedError && typedError.message ? typedError.message : String(error)}`, true);
      return Promise.resolve(`XML parse error: ${typedError && typedError.message ? typedError.message : String(error)}`);
    }

    // The user the token was loaded for: the logged-in user's own, or the one
    // a setup user switched to (Switch user), who is not the logged-in user.
    const boomiUsername = currentBoomiUsername || findBoomiUsernameForCurrentUser(doc, currentUser);
    if (!boomiUsername) {
      setUserPasswordStatus("Current user is not registered in Boomi", true);
      return Promise.resolve("Current user is not registered in Boomi");
    }

    const newToken = generateUuid();
    let updatedXml: string;
    try {
      updatedXml = buildUpdatedSharedWebServerXml(sharedWebServerXmlCache, boomiUsername, newToken);
    } catch (error: unknown) {
      const typedError = error as { message?: string };
      setUserPasswordStatus(`Error building request: ${typedError && typedError.message ? typedError.message : String(error)}`, true);
      return Promise.resolve(`Error building request: ${typedError && typedError.message ? typedError.message : String(error)}`);
    }

    setUserPasswordStatus("Resetting token...");
    if (resetTokenBtn) {
      resetTokenBtn.disabled = true;
    }

    return (async (): Promise<string | null> => {
      let result: string | null = "Token was not reset.";
      try {
        const atomId: string = await findSharedWebServerAtomId("reset-token", "");
        await executeBoomiRequest(buildSharedWebServerPostRequest(atomId, updatedXml), "");
        setStatus("");
        sharedWebServerXmlCache = updatedXml;
        // Keep the gateway Basic auth in step with the rotated token.
        currentBoomiUsername = boomiUsername;
        currentBoomiToken = newToken;
        if (userTokenDisplayEl) {
          userTokenDisplayEl.textContent = newToken;
        }
        setUserPasswordStatus("Token reset successfully.");
        // A user who had no token yet could not load providers; with the new
        // token the gateway spec is reachable, so retry instead of leaving the
        // "no token generated yet" message up until a reload.
        if (!openApiSpec) {
          loadProviders();
        }
        result = null;
      } catch (error: unknown) {
        setStatus("");
        const typedError = error as { message?: string; downstreamFailure?: { statusCode?: number; message?: string } };
        const boomiError = typedError && typedError.downstreamFailure
          ? `[${typedError.downstreamFailure.statusCode}] ${typedError.downstreamFailure.message}`
          : (typedError && typedError.message ? typedError.message : String(error));
        setUserPasswordStatus(`Failed: ${boomiError}`, true);
        result = `Failed: ${boomiError}`;
      }

      setStatus("");
      if (resetTokenBtn) {
        resetTokenBtn.disabled = false;
      }
      return result;
    })();
  }

  // ── end User tab helpers ──────────────────────────────────────────────

  // Styles for the app's own components — the create-connection panel and its
  // provider picker, the copy panels, the connection list and the test-upload
  // rows. The Boomi panel supplies the chrome classes the markup leans on
  // (r-*, top-tab, action-btn, form-row) but knows nothing about these, so
  // they ship here rather than in styles.css, which is only the dev harness's
  // approximation of that chrome.
  const CUSTOM_UI_STYLES = `
/* First-login account setup form */

/* Account Id picker (setup users): one text box whose list of saved accounts
   opens in the flow under it, since the form scrolls and would clip a popup. */
.account-picker__list {
  margin: 4px 0 0;
  padding: 4px 0;
  list-style: none;
  max-height: 220px;
  overflow-y: auto;
  background: #fff;
  border: 1px solid #c9d6e2;
  border-radius: 4px;
  box-shadow: 0 2px 6px rgba(44, 62, 80, 0.08);
}
.account-picker__list[hidden] {
  display: none;
}
.account-picker__option {
  padding: 6px 10px;
  font-family: ui-monospace, Menlo, Consolas, monospace;
  font-size: 13px;
  color: #2c3e50;
  cursor: pointer;
}
.account-picker__option mark {
  background: #fff3c4;
  color: inherit;
  padding: 0;
}
.account-picker__option[aria-selected="true"],
.account-picker__option:hover {
  background: #e8f1fa;
}
.account-picker__option--new {
  font-family: inherit;
  color: #4a5b6b;
  border-top: 1px solid #eef2f5;
}
.account-picker__empty {
  padding: 6px 10px;
  font-size: 12px;
  color: #6b7885;
}

.account-setup {
  margin: 16px;
  padding: 16px;
  background-color: #f4f7fa;
  border: 1px solid #c9d6e2;
  border-radius: 4px;
}

/* Appended straight to the panel root, which does not scroll: keep the form
   within the viewport and scrollable so the Create button stays reachable. */
#account-setup,
#account-setup-summary {
  max-height: 70vh;
  overflow-y: auto;
  overflow-x: hidden;
  -webkit-overflow-scrolling: touch;
}

.account-setup__intro {
  margin: 0 0 12px;
  font-size: 14px;
  color: #2c3e50;
}

.account-setup__heading {
  margin: 12px 0 4px;
  font-size: 14px;
  font-weight: bold;
  color: #2c3e50;
}

.account-setup__fields {
  display: grid;
  grid-template-columns: max-content 1fr;
  gap: 2px 12px;
  margin: 0;
  font-size: 13px;
}

.account-setup__fields dt {
  color: #666;
}

.account-setup__fields dd {
  margin: 0;
  color: #2c3e50;
  overflow-wrap: anywhere;
}

.account-setup__help {
  margin: 4px 0 0;
  font-size: 12px;
  color: #666;
}

.account-setup__message {
  margin: 8px 0 0;
  font-size: 14px;
}

/* A message still in progress: green spinner in front of its text. */
.is-busy::before {
  content: "";
  display: inline-block;
  width: 12px;
  height: 12px;
  margin-right: 8px;
  vertical-align: -2px;
  border: 2px solid #27ae60;
  border-top-color: transparent;
  border-radius: 50%;
  animation: usage-spin 0.8s linear infinite;
}
@media (prefers-reduced-motion: reduce) {
  .is-busy::before {
    animation-duration: 2.4s;
  }
}

/* Test upload row, under each API URL */

.api-url-test {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 6px;
  margin-top: 6px;
}

.api-url-test__file-input {
  display: none;
}

.api-url-test__file-name {
  font-size: 12px;
  color: #6b7885;
  word-break: break-all;
}

/* "Create Connection", separated from the provider-driven actions above it */

.create-connection-section {
  margin-bottom: 16px;
  padding-top: 12px;
  border-top: 1px solid #e2e7ec;
}

.create-connection-section .form-actions {
  margin-bottom: 0;
}

.create-connection-section .xero-copy-panel {
  margin-top: 10px;
}

/* Copy Process panel, under each connection row */

.xero-result-row {
  display: flex;
  align-items: stretch;
  gap: 6px;
}

.xero-result-row .xero-result-btn {
  flex: 1;
}

.xero-result-row__copy-btn {
  flex: 0 0 auto;
  align-self: center;
  white-space: nowrap;
}

.xero-copy-panel {
  margin: 6px 0 2px;
  padding: 10px 12px;
  background: #fbfcfd;
  border: 1px solid #d5dbe1;
  border-radius: 3px;
}

.xero-copy-panel__field {
  margin-bottom: 8px;
}

.xero-copy-panel__field > label {
  display: block;
  margin-bottom: 4px;
  font-size: 13px;
  color: #4a5b6b;
}

.xero-copy-panel__field input,
.xero-copy-panel__field select {
  width: 100%;
  padding: 7px 9px;
  font-size: 13px;
  color: #2c3e50;
  background: #fff;
  border: 1px solid #bbc4cd;
  border-radius: 3px;
}

.xero-copy-panel__warning {
  margin-bottom: 8px;
  font-size: 12px;
  color: #a04400;
}

.xero-copy-panel__token-row {
  display: flex;
  align-items: center;
  gap: 8px;
}

.xero-copy-panel__token-row input {
  flex: 1;
  min-width: 0;
}

.xero-copy-panel__token-row .action-btn {
  flex: 0 0 auto;
}

.xero-copy-panel__actions {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
}

/* Each later stage stays hidden until the one before it succeeds. */

.xero-copy-panel__stage2,
.xero-copy-panel__stage3 {
  margin-top: 10px;
  padding-top: 10px;
  border-top: 1px dashed #d5dbe1;
}

.xero-copy-panel__heading {
  margin-bottom: 8px;
  font-size: 13px;
  font-weight: 600;
  color: #2c3e50;
}

.xero-copy-panel__fields .form-row {
  margin-bottom: 8px;
}

/* Connection list */

.xero-results-list {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.xero-result-btn {
  display: flex;
  flex-direction: column;
  gap: 2px;
  width: 100%;
  padding: 10px 12px;
  text-align: left;
  background: #f7f9fb;
  border: 1px solid #d5dbe1;
  border-radius: 3px;
  cursor: pointer;
}

.xero-result-btn:hover {
  background: #eef4fa;
  border-color: #1a4f8a;
}

/* Shown beside a delete icon while its usage check runs */
.usage-spinner {
  display: inline-block;
  flex: 0 0 auto;
  align-self: center;
  width: 14px;
  height: 14px;
  margin-left: 4px;
  border: 2px solid #1a4f8a;
  border-top-color: transparent;
  border-radius: 50%;
  animation: usage-spin 0.8s linear infinite;
}

@keyframes usage-spin {
  from { transform: rotate(0deg); }
  to { transform: rotate(360deg); }
}

/* Delete buttons stay greyed out while the process is in use */
.template-connection-editor .action-btn:disabled,
.template-connection-editor .action-btn:disabled:hover,
.xero-result-row .action-btn:disabled,
.xero-result-row .action-btn:disabled:hover {
  opacity: 0.4;
  cursor: not-allowed;
  filter: grayscale(1);
}

/* The template whose connection editor is open below it */
.xero-result-btn.is-active {
  background: #eef4fa;
  border-color: #1a4f8a;
}

.xero-result-btn__name {
  font-weight: 600;
  color: #2c3e50;
}

.xero-result-btn__meta {
  font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  font-size: 11px;
  color: #7b8794;
}

/* Load Connection: the small "find template" link in a row's details */
.find-template-link {
  padding: 0 4px;
  border: 1px solid #c9d3dd;
  border-radius: 3px;
  background: #fff;
  color: #1a4f8a;
  cursor: pointer;
}

.find-template-link:hover,
.find-template-link:focus-visible {
  border-color: #1a4f8a;
  background: #eef4fa;
}

/* Status */

#status-output {
  margin: 0;
  padding: 10px 12px;
  font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  font-size: 12px;
  color: #4a5b6b;
  background: #f7f9fb;
  border: 1px solid #e2e7ec;
  border-radius: 3px;
}

#status {
  font-size: 13px;
  color: #4a5b6b;
}
`;

  // Idempotent: initialize() can run more than once in the dev harness, and a
  // second <style> would be harmless but pointless.
  function injectCustomStyles(): void {
    if (document.getElementById("custom-ui-styles")) {
      return;
    }

    const style = document.createElement("style");
    style.id = "custom-ui-styles";
    style.textContent = CUSTOM_UI_STYLES;
    (document.head || document.documentElement).appendChild(style);
  }

  function initialize(): void {
    injectCustomStyles();
    loggedInUserEl = document.getElementById("logged-in-user");

    // Required .env values are checked before anything talks to Boomi, and a
    // gap is shown on the page (not only in the console) — see constants.ts.
    if (MISSING_ENV.length) {
      logError("init.config_missing", { missing: MISSING_ENV });
      if (loggedInUserEl) {
        loggedInUserEl.textContent = "Unavailable";
      }
      setBoomiUserUiVisibility(
        false,
        `Missing configuration: ${MISSING_ENV.join(", ")}. Add ${MISSING_ENV.length > 1 ? "them" : "it"} to the .env file (see .env.example), then rebuild or restart the app.`
      );
      return;
    }

    providerSelect = document.getElementById("provider-select") as HTMLSelectElement | null;
    providerMessage = document.getElementById("provider-message");
    loadBtn = document.getElementById("load-connection-btn");
    createBtn = document.getElementById("create-connection-btn");
    createPanelEl = document.getElementById("create-connection-panel");
    createTemplateBtn = document.getElementById("create-template-btn");
    createTemplatePanelEl = document.getElementById("create-template-panel");
    loadTemplatesBtn = document.getElementById("load-templates-btn");
    loadTemplatesPanelEl = document.getElementById("load-templates-panel");
    statusOutput = document.getElementById("status-output");
    statusLine = document.getElementById("status");
    loggedInUserEl = document.getElementById("logged-in-user");
    xeroResultsEl = document.getElementById("xero-results");
    xeroResultsLabelEl = document.getElementById("xero-results-label");
    xeroResultsListEl = document.getElementById("xero-results-list");
    oauthConnectionFormEl = document.getElementById("oauth-connection-form");
    oauthFormActionsEl = document.getElementById("oauth-form-actions");
    apiUrlListEl = document.getElementById("api-url-list");
    testUploadSectionEl = document.getElementById("test-upload-section");
    oauthFieldListEl = document.getElementById("oauth-field-list");
    connectorMessageEl = document.getElementById("connector-message");
    connectorSectionEl = document.getElementById("connector-section");
    connectorToggleActionsEl = document.getElementById("connector-toggle-actions");
    showConnectorBtn = document.getElementById("show-connector-btn") as HTMLButtonElement | null;
    oauthUpdateBtn = document.getElementById("oauth-update-btn");
    oauthLoginBtn = document.getElementById("oauth-login-btn");
    oauthLoginResultEl = document.getElementById("oauth-login-result");
    userTokenDisplayEl = document.getElementById("user-token-display");
    resetTokenBtn = document.getElementById("reset-token-btn") as HTMLButtonElement | null;
    userPasswordStatusEl = document.getElementById("user-password-status");
    if (resetTokenBtn) {
      resetTokenBtn.disabled = true;
      resetTokenBtn.style.transition = "opacity 0.3s ease";
    }

    // Inject fade-out style for the Reset Token button's disabled state (one-time).
    if (!document.getElementById("reset-token-btn-style")) {
      const styleEl = document.createElement("style");
      styleEl.id = "reset-token-btn-style";
      styleEl.textContent =
        "#reset-token-btn:disabled { opacity: 0.4; cursor: not-allowed; transition: opacity 0.3s ease; }";
      document.head.appendChild(styleEl);
    }

    const backButton = document.getElementById("js-back-button");
    if (backButton) {
      backButton.addEventListener("click", (event) => {
        event.preventDefault();
      });
    }

    // Tab switching
    const allTopTabs = document.querySelectorAll<HTMLElement>(".top-tab");
    allTopTabs.forEach((tab) => {
      tab.addEventListener("click", (event) => {
        event.preventDefault();
        const tabName = tab.getAttribute("data-top-tab");
        if (tabName) {
          switchTab(tabName);
          if (tabName === "user-password") {
            loadUserPassword();
          }
          if (tabName === "environments") {
            refreshEnvironmentsTab();
          }
        }
      });
    });

    // User link click → go to the User tab
    if (loggedInUserEl) {
      loggedInUserEl.addEventListener("click", (event) => {
        event.preventDefault();
        switchTab("user-password");
        loadUserPassword();
      });
    }

    if (resetTokenBtn) {
      resetTokenBtn.addEventListener("click", () => {
        void handleResetToken();
      });
    }

    const loadEnvironmentBtn = document.getElementById("load-environment-btn");
    if (loadEnvironmentBtn) {
      loadEnvironmentBtn.addEventListener("click", (event) => {
        event.preventDefault();
        loadSelectedEnvironment();
      });
    }

    // The device's real MessagingLib wins: the dev stub (messaging-lib-dev.js)
    // is also bundled by a plain "vite build", and must never replace it.
    messagingLib =
      ((window as unknown as { MessagingLib?: MessagingLibrary }).MessagingLib ||
        (window as unknown as { MessagingLibDev?: MessagingLibrary }).MessagingLibDev ||
        null);
    setStatus(
      `Initializing ${
        messagingLib === (window as unknown as { MessagingLibDev?: MessagingLibrary }).MessagingLibDev
          ? "MessagingLibDev"
          : "MessagingLib"
      }...`
    );
    // The logged-in user always comes from the messaging library — the real
    // one on the device, server/server.js (BOOMI_VALIDATE_USER_ID) in local
    // dev. Without it there is no user and no way to call Boomi, so fail
    // loudly rather than inventing a stand-in user.
    if (!messagingLib || typeof messagingLib.init !== "function") {
      setStatus("Initialization failed: Messaging library is not available.");
      logError("init.failed", { reason: "messaging_library_not_available" });
      return;
    }

    logInfo("init.start", {
      service: "printer",
      library:
        messagingLib ===
        (window as unknown as { MessagingLibDev?: MessagingLibrary }).MessagingLibDev
          ? "MessagingLibDev"
          : "MessagingLib"
    });

    const initLib = messagingLib;
    void (async () => {
      try {
        const c: MessagingClient = await initLib.init({ service: "printer" });
        client = c;
        logInfo("init.success", { hasClient: !!client });
        const user: LoggedInUser | unknown = await client.getLoggedinUser();
        renderLoggedInUser(user);
        // A setup user who was managing an account keeps doing so after a reload.
        if (needsAccountIdInput()) {
          const managedAccountId = readManagedAccountId();
          if (ACCOUNT_ID_PATTERN.test(managedAccountId)) {
            accountIdOverride = managedAccountId;
          }
        }
        // While the Boomi registration check is pending, show ONLY a spinner
        // (tabs/content hidden) so the UI does not flash and no status text is shown.
        setBoomiUserLoadingState(true);
        setStatus("");
        // Validate the logged-in user against the Boomi API on first page load,
        // not only when the User Settings tab is clicked. This disables the
        // Reset Token button right away if the user is not registered in Boomi.
        const loadAccountUser = async (): Promise<void> => {
          setBoomiUserLoadingState(true);
          const boomiUsername: string | null = await loadUserPassword();
          // Do not show "Ready." or any status — leave the status bar blank.
          setStatus("");
          if (!boomiUsername) {
            setBoomiUserUiVisibility(false);
            return undefined;
          }
          // Providers come from the tags in the customer's gateway spec.
          await loadProviders();
          return loadEnvironment();
        };
        // The user check needs the account's runtime, so a brand-new account
        // is set up first (setup form), then loadAccountUser runs.
        const ready: boolean = await ensureAccountSetup(() => {
          loadAccountUser();
        });
        if (ready) {
          await loadAccountUser();
        }
      } catch (error: unknown) {
        const typedError = error as { message?: string; stack?: string };
        logError("init.failed", {
          message: typedError && typedError.message ? typedError.message : String(error),
          stack: typedError && typedError.stack ? typedError.stack : null
        });
        if (loggedInUserEl) {
          loggedInUserEl.textContent = "Unavailable";
        }
        setStatus(
          "Initialization failed: " +
            (typedError && typedError.message ? typedError.message : String(error))
        );
      }
    })();

    if (providerSelect) {
      providerSelect.addEventListener("change", handleProviderChange);
      updateProviderUI();
    }

    if (loadBtn) {
      loadBtn.addEventListener("click", (event) => {
        event.preventDefault();
        loadXeroProcesses();
      });
    }

    if (createBtn) {
      createBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleCreateConnection();
      });
    }

    if (createTemplateBtn) {
      createTemplateBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleCreateTemplate();
      });
    }

    if (loadTemplatesBtn) {
      loadTemplatesBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleLoadTemplates();
      });
    }

    if (showConnectorBtn) {
      showConnectorBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleShowConnector();
      });
    }

    if (oauthUpdateBtn) {
      oauthUpdateBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleOAuthUpdate();
      });
    }

    if (oauthLoginBtn) {
      oauthLoginBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleOAuthLogin();
      });
    }
  }

  // ── Self-test (local dev only) ────────────────────────────────────────────
  // Boomi Customer Sync's "Test" button opens this UI on localhost and calls
  // window.boomiSelfTest(). It runs the real flows end to end, through the same
  // functions the buttons use, against the account this folder is set up for:
  // environment query and create, template create, connection query and
  // create. Then it removes what it made (routes, deployments, packages,
  // components), so the account's own newest template stays the one Create
  // Connection picks. Never registered on a deployed page.
  interface SelfTestStep {
    step: string;
    ok: boolean | "warning";
    detail: string;
    ms: number;
  }

  // setResultMessage colours: green success, orange warning, red failure.
  function readResultState(el: HTMLElement): boolean | "warning" | null {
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

  async function waitForResult(
    el: HTMLElement,
    finished: (text: string, state: boolean | "warning" | null) => boolean,
    timeoutMs: number
  ): Promise<{ text: string; state: boolean | "warning" | null }> {
    const started = Date.now();
    for (;;) {
      const text = (el.textContent || "").trim();
      const state = readResultState(el);
      if (finished(text, state)) {
        return { text, state };
      }
      if (Date.now() - started > timeoutMs) {
        throw new Error(`Timed out after ${Math.round(timeoutMs / 1000)} s${text ? ` (last message: ${text})` : ""}.`);
      }
      await wait(500);
    }
  }

  function referencedComponentIds(processXml: string): string[] {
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

  async function getComponentXml(stepLabel: string, componentId: string): Promise<string> {
    const xml: unknown = await executeBoomiRequestLogged(stepLabel, buildComponentGetRequest(componentId), "");
    if (typeof xml !== "string" || !xml.includes("Component")) {
      throw new Error(`Component ${componentId} could not be read.`);
    }
    return xml;
  }

  async function routeProcessId(provider: Provider, urlPath: string): Promise<string> {
    const routes: ApiRoute[] = await loadApiRoutes(provider.tag, "self-test", "");
    const route = routes.find((candidate) => candidate.urlPath === urlPath);
    return route ? route.processId : "";
  }

  // Removes the route, deployment and packages (as Delete Connection does),
  // then the components themselves.
  async function removeSelfTestProcess(provider: Provider, item: XeroProcessItem, componentIds: string[]): Promise<string> {
    const routes: ApiRoute[] = await loadApiRoutes(provider.tag, "self-test.cleanup", "");
    const context: ProviderContext = { tag: provider.tag, label: provider.label, routes };
    const button = document.createElement("button");
    const resultEl = document.createElement("span");
    const staleEl = document.createElement("div");
    handleDeleteConnectionConfirm(item, context, button, resultEl, staleEl, []);
    const { text, state } = await waitForResult(resultEl, (_t, s) => s !== null && !button.disabled, 5 * 60 * 1000);
    if (state === false) {
      throw new Error(text);
    }
    const failed: string[] = [];
    for (const componentId of [item.id, ...componentIds]) {
      try {
        await executeBoomiRequestLogged("self-test.component-delete", buildComponentDeleteRequest(componentId), "");
      } catch (error: unknown) {
        failed.push(`${componentId} (${describeBoomiError(error)})`);
      }
    }
    return failed.length ? `route removed; could not delete ${failed.join(", ")}` : `route, deployment and ${componentIds.length + 1} component(s) removed`;
  }

  // Why findMasterAccountRecord found nothing, by folder names only (the
  // record folder names hold the token, so only their prefixes are reported).
  async function describeMasterRecordState(): Promise<string> {
    const roots = await queryMasterFolders("self-test.master-root", { operator: "EQUALS", property: "name", argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER] });
    if (!roots[0]) {
      return `the master account has no "${MASTER_CUSTOMER_ACCOUNTS_FOLDER}" folder. Finish the account setup form in the UI once.`;
    }
    const accountFolderId = await queryMasterChildFolder(getBoomiAccountId(), roots[0].id, "self-test.master-account");
    if (!accountFolderId) {
      return `no "${getBoomiAccountId()}" folder under "${MASTER_CUSTOMER_ACCOUNTS_FOLDER}". Finish the account setup form in the UI once.`;
    }
    const children = await queryMasterFolders("self-test.master-folder", { operator: "EQUALS", property: "parentId", argument: [accountFolderId] });
    const kinds = children.map((child) => {
      const type = ENVIRONMENT_TYPES.find((entry) => child.name.startsWith(getMasterFolderPrefix(entry.classification)));
      return type ? type.classification : child.name.startsWith(getMasterFolderPrefix()) ? "legacy" : "other";
    });
    if (!kinds.some((kind) => kind !== "other")) {
      return `the account folder has no environment record (${children.length} other folder(s)). Finish the account setup form in the UI once.`;
    }
    const encrypted = children.filter((child) => /-enc\./.test(child.name)).length;
    return (
      `records found (${kinds.filter((kind) => kind !== "other").join(", ")}; ${encrypted} encrypted), but none could be used. ` +
      "Most likely VITE_RECORD_ENCRYPTION_KEY differs from the key they were saved with, or a record has no admin email folder."
    );
  }

  // microsoft: the Entra app's tenant ID, client ID and (Dataverse) org URL
  // for the Dynamics 365 providers. IDs only; the secret is never passed here.
  async function runSelfTest(
    options: { provider?: string; cleanup?: boolean; microsoft?: MicrosoftTemplateSettings } = {}
  ): Promise<SelfTestStep[]> {
    const steps: SelfTestStep[] = [];
    const provider = CREATE_CONNECTION_PROVIDERS.find((entry) => entry.tag === (options.provider || "salesforce")) || CREATE_CONNECTION_PROVIDERS[0];
    const cleanup = options.cleanup !== false;
    const stamp = new Date().toISOString().replace(/\D/g, "").slice(2, 14);
    const templatePath = `selftest-template-${stamp}`;
    const connectionPath = `selftest-connection-${stamp}`;
    const connectionName = `Self Test ${provider.label} ${stamp}`;
    let templateItem: XeroProcessItem | null = null;
    let templateRefs: string[] = [];
    let copyItem: XeroProcessItem | null = null;
    let copyRefs: string[] = [];

    // Read by the Test button while the test runs, to show progress.
    const progress = window as unknown as { boomiSelfTestProgress?: { steps: SelfTestStep[]; current: string } };
    progress.boomiSelfTestProgress = { steps, current: "" };

    const run = async (step: string, body: () => Promise<string | { ok: boolean | "warning"; detail: string }>): Promise<boolean> => {
      const started = Date.now();
      progress.boomiSelfTestProgress = { steps, current: step };
      try {
        const result = await body();
        const entry = typeof result === "string" ? { ok: true as const, detail: result } : result;
        steps.push({ step, ok: entry.ok, detail: entry.detail, ms: Date.now() - started });
        return entry.ok !== false;
      } catch (error: unknown) {
        steps.push({ step, ok: false, detail: describeBoomiError(error), ms: Date.now() - started });
        return false;
      }
    };

    // A request that never reaches Boomi (for example through a proxy that is
    // not reachable from this network) otherwise just looks like "no records".
    const reachable = await run("Reach the Boomi master account", async () => {
      const raw: unknown = await executeBoomiRequestLogged(
        "self-test.master-reach",
        buildMasterFolderRequest("query", { QueryFilter: { expression: { operator: "EQUALS", property: "name", argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER] } } }),
        ""
      );
      const parsed = deepParse(raw) as Record<string, unknown> | null;
      if (!parsed || typeof parsed !== "object" || !("numberOfResults" in parsed)) {
        const text = typeof raw === "string" ? raw : JSON.stringify(raw);
        throw new Error(
          `Boomi did not answer as expected${enableProxy ? " (requests go through VITE_CORPORATE_PROXY_URL; is that proxy reachable from this network?)" : ""}: ${String(text).slice(0, 200)}`
        );
      }
      return `answered${enableProxy ? " (through the corporate proxy)" : ""}`;
    });
    if (!reachable) {
      return steps;
    }

    const accountReady = await run("Account set up for this folder", async () => {
      const record = await findMasterAccountRecord();
      if (!record) {
        throw new Error(`No usable setup record for ${getBoomiAccountId()} in the master account: ${await describeMasterRecordState()}`);
      }
      currentBoomiAuthHeader = buildAccountAuthHeader(record.adminEmail, record.apiToken);
      return `account ${getBoomiAccountId()}`;
    });
    if (!accountReady) {
      return steps;
    }

    let testEnvironmentId = "";
    await run("Query environments", async () => {
      const found = await queryEnvironments(ENVIRONMENT_TYPES.map((type) => type.classification));
      return found.length ? found.map((env) => `${env.name} (${env.classification})`).join(", ") : "none yet";
    });
    const environmentOk = await run("Create environment (Test)", async () => {
      const before = await queryEnvironments(["TEST"]);
      const provisioned = await provisionAccount("TEST");
      testEnvironmentId = provisioned.environment.id;
      const reused = before.some((env) => env.id === provisioned.environment.id);
      return `${reused ? "already there, reused (an account has one Test environment)" : "created"}: ${provisioned.environment.name}, runtime ${provisioned.runtime.name || provisioned.runtime.id} ${provisioned.runtime.status}`;
    });
    if (environmentOk) {
      await run("Query environment", async () => {
        const found = await queryEnvironments(["TEST"]);
        if (!found.some((env) => env.id === testEnvironmentId)) {
          throw new Error("The Test environment is not returned by Environment/query.");
        }
        const atoms = await queryAttachedAtomIds(testEnvironmentId);
        if (!atoms.length) {
          throw new Error("The Test environment has no runtime attached.");
        }
        return `found, ${atoms.length} runtime(s) attached`;
      });
    }

    const templateOk = await run(`Create template (${provider.label})`, async () => {
      const input = document.createElement("input");
      input.value = templatePath;
      const button = document.createElement("button");
      const resultEl = document.createElement("div");
      handleCreateTemplateConfirm(provider, input, button, resultEl, options.microsoft);
      const { text } = await waitForResult(
        resultEl,
        (t, s) => /^Created "/.test(t) || (s === false && !button.disabled),
        8 * 60 * 1000
      );
      if (!/^Created "/.test(text)) {
        throw new Error(text);
      }
      const name = (text.match(/^Created "([^"]+)"/) || [])[1] || `${provider.label} Template Process`;
      const processId = await routeProcessId(provider, templatePath);
      if (!processId) {
        throw new Error(`Created "${name}", but its route ${templatePath} was not found.`);
      }
      templateItem = { id: processId, name, type: "process" } as XeroProcessItem;
      templateRefs = referencedComponentIds(await getComponentXml("self-test.template-get", processId));
      return `${name}, route /${templatePath}`;
    });

    if (templateOk && templateItem) {
      const template = templateItem as XeroProcessItem;
      await run("Query connection (template's connector)", async () => {
        let connectionXml = "";
        for (const id of templateRefs) {
          const xml = await getComponentXml("self-test.connection-get", id);
          if (/type="connector-settings"/.test(xml)) {
            connectionXml = xml;
            break;
          }
        }
        if (!connectionXml) {
          throw new Error("The template has no connection component.");
        }
        const connName = parseXmlDocument(connectionXml).documentElement.getAttribute("name") || "";
        return `${connName}; ${describeMissingTemplateSetup(connectionXml) || "login saved"}`;
      });

      await run("Create connection", async () => {
        const button = document.createElement("button");
        const resultEl = document.createElement("span");
        const stagesEl = document.createElement("div");
        // Always the test's own template. Its copy shares that template's
        // components, so cleaning up can never reach a real template's.
        openCreateConnectionStages(provider, button, resultEl, stagesEl, template);
        await waitForResult(resultEl, (_t, s) => s !== null && !button.disabled, 3 * 60 * 1000);
        if (readResultState(resultEl) === false || !stagesEl.firstElementChild) {
          throw new Error(resultEl.textContent || "Create Connection did not open.");
        }
        const panel = stagesEl.firstElementChild as HTMLElement;
        const nameInput = panel.querySelector(".xero-copy-panel__field input") as HTMLInputElement;
        const confirmBtn = panel.querySelector(".xero-copy-panel__actions button") as HTMLButtonElement;
        const confirmResult = panel.querySelector(".xero-copy-panel__actions .api-url-test__result") as HTMLElement;
        const stage2 = panel.querySelector(".xero-copy-panel__stage2") as HTMLElement;
        nameInput.value = connectionName;
        confirmBtn.click();
        // Stops on success (stage 2 opens) or on a red failure / orange warning
        // such as "No free Standard connector license", which re-enables Confirm.
        await waitForResult(
          confirmResult,
          (_t, s) => stage2.style.display === "block" || ((s === false || s === "warning") && !confirmBtn.disabled),
          5 * 60 * 1000
        );
        if (stage2.style.display !== "block") {
          throw new Error(`Copy step: ${confirmResult.textContent}`);
        }
        const urlInput = stage2.querySelector("input") as HTMLInputElement;
        const addBtn = stage2.querySelector("button") as HTMLButtonElement;
        const apiResult = stage2.querySelector(".api-url-test__result") as HTMLElement;
        urlInput.value = connectionPath;
        addBtn.click();
        const { text, state } = await waitForResult(
          apiResult,
          (t, s) => /^(Route added|Process deployed)/.test(t) || (s === false && !addBtn.disabled),
          8 * 60 * 1000
        );
        const processId = await routeProcessId(provider, connectionPath);
        if (processId) {
          copyItem = { id: processId, name: connectionName, type: "process" } as XeroProcessItem;
          copyRefs = referencedComponentIds(await getComponentXml("self-test.copy-get", processId)).filter((id) => !templateRefs.includes(id));
        }
        if (state === false) {
          throw new Error(text);
        }
        return { ok: state === true ? true : "warning", detail: `${connectionName}, route /${connectionPath}: ${text}` };
      });
    }

    if (cleanup) {
      if (copyItem) {
        const item = copyItem as XeroProcessItem;
        await run("Clean up: test connection", () => removeSelfTestProcess(provider, item, copyRefs));
      }
      if (templateItem) {
        const item = templateItem as XeroProcessItem;
        await run("Clean up: test template", () => removeSelfTestProcess(provider, item, templateRefs));
      }
    }
    progress.boomiSelfTestProgress = { steps, current: "" };
    return steps;
  }

  if (isLocalDevHost) {
    (window as unknown as { boomiSelfTest?: typeof runSelfTest }).boomiSelfTest = runSelfTest;
  }

  // The Boomi platform loads this while the document is still parsing; the dev
  // harness injects the markup first and imports this afterwards. The OAuth
  // callback page is neither — it only relays a code and closes.
  if (isOAuthCallbackPage()) {
    handleOAuthCallbackPage();
  } else if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", initialize);
  } else {
    initialize();
  }
})();