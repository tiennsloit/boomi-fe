// Shared shapes used across the Boomi settings UI (moved out of index.ts).

export interface MessagingClient {
  getLoggedinUser: () => Promise<unknown>;
  executeFlow: (request: { name: string; body: unknown }) => Promise<unknown>;
  getJobResult: (request: { jobId: string }) => Promise<unknown>;
}

export interface MessagingLibrary {
  init: (options: { service: string }) => Promise<MessagingClient>;
}

export interface DownstreamFailure {
  statusCode: number;
  message: string;
  raw: Record<string, unknown>;
}

export interface LoggedInUser {
  firstName?: string;
  id?: string;
  mail?: string;
}

export interface BoomiSendRequest {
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

export interface XeroProcessItem {
  id: string;
  name: string;
  type: string;
  // Load Connection fills these from ComponentMetadata (Boomi ISO dates).
  createdDate?: string;
  modifiedDate?: string;
}

// One editable value discovered in the connection XML. Nothing about the
// shape of a connector is hardcoded; labels are the XML's own names.
export interface OAuthField {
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
export interface ApiOperation {
  label: string;
  path: string;
  summary: string;
}

export interface Provider {
  // Tag as written in the OpenAPI spec, e.g. "salesforce".
  tag: string;
  // Display name shown in the dropdown, e.g. "Salesforce".
  label: string;
}

export interface BoomiEnvironment {
  id: string;
  name: string;
  classification: string;
}

export interface OAuthEncryptedStatus {
  accessTokenIsSet: boolean;
  clientSecretIsSet: boolean;
  isConfigured: boolean;
}

export interface PreflightCheckResult {
  ok: boolean | "skipped";
  label: string;
  detail: string;
}

export interface MasterAccountRecord {
  folderId: string;
  apiToken: string;
  adminEmail: string;
}

export interface AccountSetupStatus {
  environment: BoomiEnvironment | null;
  hasRuntime: boolean;
}

// Reuses an existing environment of the chosen classification and its
// runtime when present, so pressing Continue again after a partial failure
// does not create duplicates.
export interface ProvisionedAccount {
  environment: BoomiEnvironment;
  runtime: { id: string; name: string; status: string; type: string };
  sharedWebServer: SharedWebServerInfo;
}

export interface SharedWebServerInfo {
  apiType: string;
  // Shared Web Server user ids (the "username" attribute), as read during
  // setup — usually none yet on a brand-new runtime.
  users: string[];
}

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
export interface MicrosoftTemplateSettings {
  tenantId: string;
  clientId: string;
  // Dataverse only, e.g. https://<org>.crm5.dynamics.com
  orgUrl: string;
}

export interface TemplateBlueprint {
  connection: { grantType: string; url: string; authorizeUrl: string; tokenUrl: string; scope: string; clientId: string };
  operation: { dataContentType: string; staticHeaders: Array<[string, string]> };
  // Groovy, already escaped for the process XML.
  script: string;
  // true when the token comes from a person signing in (Generate in Boomi).
  usesGenerate: boolean;
}

export interface MicrosoftConnectionInfo {
  kind: "graph" | "dataverse";
  tenantId: string;
  clientId: string;
  orgUrl: string;
  secretSet: boolean;
}

export type DeployOutcome = { deployed: boolean; message?: string };

export interface AuthorizationCodeResult {
  code: string;
  codeVerifier: string;
  redirectUri: string;
}

// What the provider returns from the device-authorization request. The user
// code and the verification URI are shown to the user; the device code is
// what the poll below sends back, and is never displayed.
export interface DeviceAuthorization {
  deviceCode: string;
  userCode: string;
  verificationUri: string;
  // Same URI with the user code already in it. Optional — not every
  // provider sends one, and it is offered as a link rather than replacing
  // the code, because a link does not survive being read out to a phone.
  verificationUriComplete: string;
  intervalMs: number;
}

// An API Service whose urlPath is the account id, with what decides between
// two of them: how many routes it has and when it was created.
export interface ApiServiceCandidate {
  componentId: string;
  routeCount: number;
  createdDate: string;
}

// Which provider a panel is working on, and the routes that provider
// publishes. The results list takes this from the dropdown; "Create
// Connection" builds its own, so the two never read each other's state.
export interface ProviderContext {
  tag: string;
  label: string;
  routes: ApiRoute[];
}

// One <route> published by the API Service component: which process it
// invokes, the urlPath that reaches it, and the provider it belongs to
// (objectName is the same value the OpenAPI spec uses as its tag).
export interface ApiRoute {
  processId: string;
  urlPath: string;
  objectName: string;
}

// One currently-deployed API Service component and the environment it runs
// in, straight off a Deployment/query result.
export interface DeployedWebservice {
  componentId: string;
  environmentId: string;
}

// The account's API gateway, once the bulk scan has identified it: the
// component the new route was written into, and where to redeploy it.
export interface ApiGateway {
  componentId: string;
  environmentId: string;
}

// What a completed Copy Process leaves behind for the stages that follow it:
// the new process component, the connection copied alongside it, and the
// source connection XML the connector stage prefills its form from.
export interface CopyProcessOutcome {
  newComponentId: string;
  newConnectionId: string | null;
  sourceConnectionXml: string | null;
  sharedConnection: boolean;
}

// sharedConnection: the copy uses the source's connection component itself.
export interface CopiedConnection {
  sourceConnectionId: string | null;
  newConnectionId: string | null;
  sourceConnectionXml: string | null;
}

// The same three-confirm panel serves both entry points: "Copy Process"
// copies the row it sits under, "Create Connection" copies the provider's
// template process. Only the wording differs — the work is identical.
export type CopyPanelMode = "copy" | "create";

export type TokenState = "checking" | "ready" | "missing" | "refused";

export type TokenHolder = { id: string; name: string; savedAt: string };

// What one status line shows. Kept per element, because the Settings form
// and the template panel each have their own line.
export interface TokenStatusView {
  connectionId: string;
  connectionXml: string;
  accessTokenKey: string;
  holder: TokenHolder | null;
  state: TokenState;
  // Show a "Generate in Boomi" button when there is no usable token. Used by
  // the template panel, where Generate is the main next step.
  generateButton: boolean;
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
export type ProcessMetadataItem = { componentId: string; name: string; folderId: string; createdDate: string; modifiedDate: string };

export type ConnectionUser = { id: string; name: string };

// ── Self-test (local dev only) ────────────────────────────────────────────
// Boomi Customer Sync's "Test" button opens this UI on localhost and calls
// window.boomiSelfTest(). It runs the real flows end to end, through the same
// functions the buttons use, against the account this folder is set up for:
// environment query and create, template create, connection query and
// create. Then it removes what it made (routes, deployments, packages,
// components), so the account's own newest template stays the one Create
// Connection picks. Never registered on a deployed page.
export interface SelfTestStep {
  step: string;
  ok: boolean | "warning";
  detail: string;
  ms: number;
}
