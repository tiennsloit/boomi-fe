// What the screens share while the page is open.
// `state` is data (the logged-in user, the account, what is loaded);
// `els` is the page elements index.ts looks up once at startup.
// These were the shared variables of index.ts; the names are unchanged.

import type { ApiGateway, ApiRoute, BoomiEnvironment, LoggedInUser, MessagingLibrary, OAuthField } from "./types";

export const state = {
  // Classification of the environment to deploy to. Defaults to TEST and is
  // replaced by whatever the account setup check finds (or the user picks on
  // the setup form), so a Production-only account deploys to PROD.
  currentEnvironmentClassification: "TEST",
  messagingLib: null as MessagingLibrary | null,
  // Every API URL currently listed, kept for the "Test Boomi Connection"
  // section under Test Connection (which is built on demand, not with the list).
  gatewayTestEntries: [] as Array<{ label: string; url: string }>,
  // Fields currently rendered, paired positionally with their inputs.
  oauthFields: [] as OAuthField[],
  currentUser: null as LoggedInUser | null,
  sharedWebServerXmlCache: null as string | null,
  // Last OpenAPI spec fetched from the customer's gateway; source of both the
  // provider list and the API URL rows.
  openApiSpec: null as unknown,
  // The account's API Service component and the routes it publishes. The
  // process list is built from these routes rather than from openapi.json, so
  // a route appears as soon as it exists instead of waiting for the gateway's
  // spec to be regenerated.
  currentApiGateway: null as ApiGateway | null,
  currentApiRoutes: [] as ApiRoute[],
  currentEnvironment: null as BoomiEnvironment | null,
  // The Atom hosting this account's Shared Web Server, discovered once (see
  // findSharedWebServerAtomId) rather than assumed.
  currentSharedWebServerAtomId: null as string | null,
  // Shared Web Server credentials, reused as Basic auth for the API gateway.
  currentBoomiUsername: null as string | null,
  currentBoomiToken: null as string | null,
  currentConnectionId: null as string | null,
  // Who may edit the connector on screen: "unknown" until checked, "own" when
  // no template uses it, "shared" when it belongs to a template.
  currentConnectorOwnership: "unknown" as "unknown" | "own" | "shared",
  currentConnectionXml: null as string | null,
  // The process the loaded connection belongs to — needed so a connector
  // update can also repackage that process, not the connection itself.
  currentProcessId: null as string | null,
  // The Groovy script of the loaded connection's process (for its defaults).
  currentProcessScriptText: "",
  // X-WSS-* header names (e.g. ["fileName", "id"]) the loaded process's
  // Groovy script actually reads. Empty until a process is loaded.
  currentUploadHeaderNames: [] as string[],
  // Credentials for the logged-in user's account. There is no default: they
  // are set once the master account record is found or the setup form is
  // submitted, and any account call made before that fails loudly (see
  // getBoomiDefaultHeaders).
  currentBoomiAuthHeader: null as string | null,
  accountIdOverride: "",
  // Providers come from the tags in the customer's API gateway OpenAPI spec,
  // published under the same account id as the platform API. The gateway's
  // base URL is the runtime's own Shared Web Server baseUrl (e.g.
  // "https://c01-sg.integrate-test.boomi.com"), read in loadUserPassword —
  // it differs per runtime cloud, so it is never hardcoded.
  currentApiGatewayBaseUrl: null as string | null,
  // The API Service is deployed to an environment when a route is added to it;
  // an environment created later has no deployment. Returns true only when it
  // was missing and has just been deployed. Tried once per page load.
  apiServiceRedeployTried: false,
  environmentsTabList: [] as BoomiEnvironment[],
  environmentsTabBusy: false,
  accountSetupInProgress: false,
  // Templates' operations, fetched once per Load Connection (the first time
  // a row's "find template" is clicked) and reused for every other row.
  templateOperationsCache: null as Promise<Array<{ name: string; operationIds: Set<string> }>> | null,
  // Puts a freshly issued token on the form. The form's own save button is
  // still what writes it to the connection.
  oauthTestConnectionAccessToken: ""
};

export const els = {
  providerSelect: null as HTMLSelectElement | null,
  providerMessage: null as HTMLElement | null,
  loadBtn: null as HTMLElement | null,
  createBtn: null as HTMLElement | null,
  createPanelEl: null as HTMLElement | null,
  createTemplateBtn: null as HTMLElement | null,
  createTemplatePanelEl: null as HTMLElement | null,
  loadTemplatesBtn: null as HTMLElement | null,
  loadTemplatesPanelEl: null as HTMLElement | null,
  statusOutput: null as HTMLElement | null,
  statusLine: null as HTMLElement | null,
  loggedInUserEl: null as HTMLElement | null,
  xeroResultsEl: null as HTMLElement | null,
  xeroResultsLabelEl: null as HTMLElement | null,
  xeroResultsListEl: null as HTMLElement | null,
  oauthConnectionFormEl: null as HTMLElement | null,
  oauthFormActionsEl: null as HTMLElement | null,
  apiUrlListEl: null as HTMLElement | null,
  testUploadSectionEl: null as HTMLElement | null,
  oauthFieldListEl: null as HTMLElement | null,
  connectorMessageEl: null as HTMLElement | null,
  connectorSectionEl: null as HTMLElement | null,
  connectorToggleActionsEl: null as HTMLElement | null,
  showConnectorBtn: null as HTMLButtonElement | null,
  oauthFieldInputs: [] as HTMLInputElement[],
  oauthUpdateBtn: null as HTMLElement | null,
  oauthLoginBtn: null as HTMLElement | null,
  oauthLoginResultEl: null as HTMLElement | null,
  userTokenDisplayEl: null as HTMLElement | null,
  resetTokenBtn: null as HTMLButtonElement | null,
  userPasswordStatusEl: null as HTMLElement | null
};
