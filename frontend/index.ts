import { MISSING_ENV } from "./constants";
import type {
  AccountSetupStatus,
  ApiGateway,
  ApiOperation,
  ApiRoute,
  AuthorizationCodeResult,
  BoomiSendRequest,
  ConnectionUser,
  CopiedConnection,
  CopyPanelMode,
  CopyProcessOutcome,
  DeployOutcome,
  DeviceAuthorization,
  DownstreamFailure,
  LoggedInUser,
  MessagingClient,
  MessagingLibrary,
  MicrosoftConnectionInfo,
  MicrosoftTemplateSettings,
  OAuthField,
  PreflightCheckResult,
  Provider,
  ProviderContext,
  ProvisionedAccount,
  SelfTestStep,
  TemplateBlueprint,
  TokenHolder,
  TokenState,
  TokenStatusView,
  XeroProcessItem
} from "./types";
import {
  ENCRYPTED_CREDENTIAL_ATTRIBUTES,
  OAUTH_ACCESS_TOKEN_PATH,
  applyStoredCredentialPlaceholders,
  buildApiServiceWebserviceXml,
  buildCopyProcessXml,
  buildNewHttpOperationXml,
  buildNewOAuth2ConnectionXml,
  buildNewWssListenOperationXml,
  buildUpdatedSharedWebServerXml,
  collectElementsByLocalName,
  decodeXmlEntities,
  escapeXmlText,
  extractComponentId,
  extractConnectionId,
  extractDynamicHeaderNames,
  extractOAuthEncryptedStatus,
  extractOAuthFields,
  extractOAuthFieldsForCopy,
  extractProcessScriptText,
  extractTokenForUsername,
  findElementByLocalNames,
  getComponentVersion,
  getFirstChildByLocalName,
  parseXmlDocument,
  readConnectionUrl,
  removeEncryptedValueEntry,
  serializeXmlNode
} from "./boomi-xml";
import {
  SilentAbort,
  chunkArray,
  deepParse,
  formatAgo,
  formatSavedAt,
  generateUuid,
  logError,
  logInfo,
  runSequentially,
  wait
} from "./util";
import { CUSTOM_UI_STYLES } from "./custom-ui-styles";
import {
  SHARED_WEB_SERVER_USER_NAME,
  addSharedWebServerUserToDoc,
  getSharedWebServerUserElements,
  listSharedWebServerUsers,
  setSharedWebServerUserToken,
  sharedWebServerUserHasToken,
  sharedWebServerUserName,
  sharedWebServerUserSuffix,
  usersNotOnRuntime
} from "./shared-web-server-users";
import {
  ApiGatewayNotFoundError,
  collectApiRoutes,
  collectDeployedWebservices,
  collectNewestProcessMetadataIds,
  collectProviderTags,
  collectQueryResultValues,
  collectWebserviceMetadataIds,
  componentIdOf,
  describeBoomiError,
  describeDeployOutcome,
  describeLicenses,
  describeProcessDates,
  describeTemplateDates,
  extractFolderId,
  findApiUrlForProcess,
  findRouteForProcess,
  getApiServerUrl,
  getRouteTemplateProcessId,
  isServedOpenApiSpec,
  isTemplateProcess,
  processLatestTime,
  readResultState,
  referencedComponentIds,
  requireQueryResult,
  templateLatestTime,
  templateNumber,
  toProviderLabel
} from "./boomi-replies";
import {
  CREATE_CONNECTION_PROVIDERS,
  DATAVERSE_NAME_COLUMNS,
  ENTRA_APP_LIST_URL,
  POWER_PLATFORM_ENVIRONMENTS_URL,
  UPLOAD_HEADER_HINTS,
  applyConnectionDefaults,
  buildNewTemplateProcessXml,
  buildTemplateBlueprint,
  currentMicrosoftScriptFor,
  dataverseEntitySet,
  describeMissingTemplateSetup,
  entraAppUrl,
  findConnectorValue,
  isMicrosoftProvider,
  readConnectionDefaults,
  readMicrosoftConnectionInfo,
  supportsConnectionDefaults,
  upgradeScriptKeepingDefaults
} from "./templates";
import {
  TEST_UPLOAD_CONTENT_TYPE,
  UPLOAD_VERIFY_QUERIES,
  describeGatewayUploadError,
  describeUploadResult,
  describeVerifiedUpload,
  findQueryRecords,
  readFileAsBase64
} from "./upload-results";
import {
  enableProxy,
  executeBoomiRequest,
  executeBoomiRequestLogged,
  hasMessagingClient,
  isLocalDevHost,
  setMessagingClient,
  setStatusReporter
} from "./boomi-api";
import { els, state } from "./state";
import {
  BOOMI_BULK_MAX_ITEMS,
  buildAccountAuthHeader,
  buildApiGatewayAuthHeader,
  buildComponentBulkGetRequest,
  buildComponentCreateRequest,
  buildComponentGetRequest,
  buildComponentPostRequest,
  buildDeployedPackageDeleteRequest,
  buildDeployedPackageRequest,
  buildDeploymentQueryByComponentRequest,
  buildDeploymentQueryRequest,
  buildFolderCreateRequest,
  buildFolderQueryRequest,
  buildOpenApiSpecRequest,
  buildPackagedComponentDeleteRequest,
  buildPackagedComponentQueryRequest,
  buildPackagedComponentRequest,
  buildSharedWebServerGetRequest,
  buildSharedWebServerPostRequest,
  buildTemplateProcessMetadataQueryRequest,
  buildWebserviceMetadataQueryRequest,
  getApiGatewayAccountUrl,
  getBoomiAccountId,
  getBoomiApiServiceName,
  getBoomiBuildComponentUrl,
  getBoomiComponentMetadataQueryUrl,
  getBoomiComponentMetadataUrl,
  getBoomiDefaultHeaders,
  getBoomiOAuthCallbackUrl,
  getBoomiTemplateRootFolderName,
  getOpenApiSpecUrl
} from "./boomi-requests";
import {
  ENVIRONMENT_TYPES,
  MASTER_CUSTOMER_ACCOUNTS_FOLDER,
  buildMasterFolderRequest,
  describeMasterRecordState,
  findMasterAccountRecord,
  listMasterAccountEnvironments,
  listMasterAccounts,
  saveMasterAccountRecordIfMissing,
  listMasterAccountUsers,
  saveMasterAccountUsers,
  updateMasterAccountToken
} from "./master-records";
import {
  ACCOUNT_ID_PATTERN,
  checkAccountSetup,
  findAccountEnvironments,
  findBoomiUsernameForCurrentUser,
  findOtherEnvironmentOfCurrentUser,
  findSharedWebServerAtomId,
  getAccountSetupDenial,
  getAllowedEnvironmentTypes,
  getAtomInfo,
  getEnvironmentLabel,
  getFreeStandardLicenses,
  getLoggedInMail,
  loadEnvironment,
  needsAccountIdInput,
  provisionAccount,
  queryAttachedAtomIds,
  queryEnvironments,
  readSharedWebServerInfo
} from "./account-setup";
import {
  ENCRYPTED_CREDENTIAL_PATHS,
  attachProcessDates,
  checkTemplatesReady,
  copyProcessConnection,
  fetchComponentSavedAt,
  findComponentUsage,
  findConnectionOrigin,
  findConnectionUsers,
  getComponentXml,
  loadProcessesByIds,
  loadTemplateCandidates,
  loadTemplateFolderIds,
  readMicrosoftTemplateSettings
} from "./components";
import {
  loadDeployedProcessIds,
  packageAndDeployComponent,
  redeployLiveProcesses,
  undeployProcess
} from "./deployments";
import {
  buildAddApiRouteXml,
  buildApiUrlForRoute,
  buildRenameApiRouteXml,
  buildRouteOperations,
  ensureApiServiceMetaInfo,
  ensureApiServicesFolder,
  findStaleRoutes,
  findWebserviceComponentIdViaBulk,
  getOriginalUrlPathSegment,
  updateGatewayRoutes
} from "./api-gateway";
import {
  NO_OAUTH_CONNECTOR_LABEL,
  buildAccessTokenProbeRequest,
  buildAuthorizeProbeRequest,
  buildClientCredentialsProbeRequest,
  buildOAuthTestUploadRequest,
  buildTestUploadRequest,
  describeAuthorizeProbeError,
  extractAccessToken,
  isTokenRefusedReply,
  readAuthorizeProbeError,
  resolveProviderOAuthUrl
} from "./oauth";

(function () {

  // The paths reported in <bns:encryptedValues>. Both must be isSet="true"
  // before the OAuth 2.0 credential fields are worth showing.





  // The account a setup user chose to manage, kept for the browser session
  // (gone when the browser closes) so a reload keeps managing it.
  const MANAGED_ACCOUNT_STORAGE_KEY = "boomiSettings.managedAccountId";

  const OAUTH_TOKEN_STORAGE_KEY = "boomiSettings.oauthLoginTokens";
  const ACTING_USER_STORAGE_KEY = "boomiSettings.actingUser";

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
  // unavailable: users of a deleted environment or runtime, shown but not
  // offered (they cannot log in any more).
  function buildActingUserSelect(users: string[], chosen: string, unavailable: string[] = []): HTMLSelectElement {
    const selectEl = document.createElement("select");
    const gone = new Set(unavailable.map((user) => user.toLowerCase()));
    const add = (value: string, text: string, disabled = false) => {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = text;
      option.disabled = disabled;
      option.selected = value === chosen;
      selectEl.appendChild(option);
    };
    add("", "Administrator (no user)");
    users.forEach((user) => {
      const isGone = gone.has(user.toLowerCase());
      add(user, isGone ? `${user} (not available)` : user, isGone);
    });
    return selectEl;
  }

  // Shows which account is being managed, with a way back to the setup form.
  function renderManagedAccountBadge(): void {
    const helloArea = els.loggedInUserEl ? els.loggedInUserEl.parentElement : null;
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
    const actingUser = state.currentBoomiUsername && readActingUser() ? state.currentBoomiUsername : "";
    // "Hello, <user>" names who the app works as; the setup user's own login
    // (which still decides what they may do) moves into the badge.
    if (els.loggedInUserEl && state.currentUser) {
      const ownName = (state.currentUser.firstName || state.currentUser.id || state.currentUser.mail || "") as string;
      els.loggedInUserEl.textContent = actingUser || ownName;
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
        const live = state.sharedWebServerXmlCache
          ? getSharedWebServerUserElements(parseXmlDocument(state.sharedWebServerXmlCache)).map((el) => el.getAttribute("username") || "")
          : [];
        const users = [...saved, ...live].filter((user, index, all) => !!user && all.indexOf(user) === index);
        // Without the runtime's list nothing can be told apart, so none is marked.
        const selectEl = buildActingUserSelect(users, actingUser, live.length ? usersNotOnRuntime(saved, live) : []);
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



  function setStatus(value: unknown): void {
    if (typeof value === "string") {
      if (els.statusLine) {
        paintMessage(els.statusLine, value, false, "");
      }
      if (els.statusOutput) {
        els.statusOutput.textContent = "";
      }
      return;
    }

    let textValue: string;
    try {
      textValue = JSON.stringify(value, null, 2);
    } catch (_err) {
      textValue = String(value);
    }

    if (els.statusOutput) {
      els.statusOutput.textContent = textValue;
    }

    if (els.statusLine) {
      const message =
        value && typeof value === "object" && "message" in (value as Record<string, unknown>)
          ? (value as { message?: unknown }).message
          : null;
      els.statusLine.textContent = typeof message === "string" && message ? message : "See status output.";
    }
  }

  // boomi-api.ts reports request progress through this.
  setStatusReporter(setStatus);

  function renderLoggedInUser(user: unknown): void {
    state.currentUser = user as LoggedInUser | null;
    // The gateway and Shared Web Server atom are cached per account, and the
    // account id is derived from this user.
    state.currentApiGateway = null;
    state.currentSharedWebServerAtomId = null;

    if (!els.loggedInUserEl) {
      return;
    }

    const typedUser = user as LoggedInUser | null;
    els.loggedInUserEl.textContent =
      typedUser && (typedUser.id || typedUser.mail || typedUser.firstName)
        ? (typedUser.firstName || typedUser.id || typedUser.mail) as string
        : "Unknown user";
  }

  function clearXeroResults(): void {
    if (els.xeroResultsListEl) {
      els.xeroResultsListEl.innerHTML = "";
    }

    if (els.xeroResultsEl) {
      els.xeroResultsEl.style.display = "none";
    }

    state.currentConnectionId = null;
    state.currentConnectionXml = null;
    state.currentProcessId = null;
    state.currentApiRoutes = [];
    hideTokenStatus();
    state.currentUploadHeaderNames = [];
    clearOAuthForm();
    hideConnectorMessage();
  }

  // Drops the rendered connector rows so nothing from a previous connection or
  // provider is left behind in the DOM.
  function clearOAuthForm(): void {
    hideOAuthConnectionForm();
    hideConnectorMessage();
    state.oauthFields = [];
    els.oauthFieldInputs = [];

    if (els.oauthFieldListEl) {
      els.oauthFieldListEl.innerHTML = "";
    }

    if (els.apiUrlListEl) {
      els.apiUrlListEl.innerHTML = "";
    }

    if (els.testUploadSectionEl) {
      els.testUploadSectionEl.innerHTML = "";
      els.testUploadSectionEl.style.display = "";
    }

    state.gatewayTestEntries = [];
  }

  function hideOAuthConnectionForm(): void {
    if (els.oauthConnectionFormEl) {
      els.oauthConnectionFormEl.style.display = "none";
    }
    hideConnectorSection();
    hideConnectorToggle();
  }

  // Shows the API URLs. The connector fields stay behind "Show Connector".
  function showOAuthConnectionForm(): void {
    if (els.oauthConnectionFormEl) {
      els.oauthConnectionFormEl.style.display = "block";
    }
  }

  // The login notices sit next to the actions bar rather than inside it — that
  // is what puts them on their own full-width line under the button — so
  // hiding the bar has to take them with it, or they are left behind on a tab
  // that has no Login button at all.
  function hideOAuthFormActions(): void {
    if (els.oauthFormActionsEl) {
      els.oauthFormActionsEl.style.display = "none";
    }

    if (els.oauthLoginResultEl) {
      clearDeviceLoginPrompt(els.oauthLoginResultEl);
      clearManualLoginFallback(els.oauthLoginResultEl);
      clearBrowserLoginFallback(els.oauthLoginResultEl);
    }
  }

  function hideConnectorSection(): void {
    if (els.connectorSectionEl) {
      els.connectorSectionEl.style.display = "none";
    }

    hideOAuthFormActions();
  }

  // "Show Connector": reveal the credential fields and their actions.
  function showConnectorSection(): void {
    hideConnectorToggle();
    if (els.connectorSectionEl) {
      els.connectorSectionEl.style.display = "block";
    }
    if (els.oauthFormActionsEl) {
      els.oauthFormActionsEl.style.display = "flex";
    }
  }

  function hideConnectorToggle(): void {
    if (els.connectorToggleActionsEl) {
      els.connectorToggleActionsEl.style.display = "none";
    }
  }

  function showConnectorToggle(): void {
    if (els.connectorToggleActionsEl) {
      els.connectorToggleActionsEl.style.display = "flex";
    }
  }

  // Ordinary guidance reads as plain text; only real failures are coloured.
  function setProviderMessage(message: string, isError?: boolean): void {
    if (!els.providerMessage) {
      return;
    }

    paintMessage(els.providerMessage, message, isError, "#4a5b6b");
  }

  function hideConnectorMessage(): void {
    if (els.connectorMessageEl) {
      els.connectorMessageEl.style.display = "none";
    }
  }

  function showConnectorMessage(message: string): void {
    if (els.connectorMessageEl) {
      paintMessage(els.connectorMessageEl, message, false, "");
      els.connectorMessageEl.style.display = "block";
    }
  }

  // Builds one labelled text input per value found in the connection XML.
  function renderOAuthFields(fields: OAuthField[]): void {
    state.oauthFields = fields;
    els.oauthFieldInputs = [];

    if (!els.oauthFieldListEl) {
      return;
    }

    const list = els.oauthFieldListEl;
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

      els.oauthFieldInputs.push(input);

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
    if (!testRows.length && state.currentConnectionXml && /grantType="client_credentials"/.test(state.currentConnectionXml)) {
      const row = document.createElement("div");
      row.className = "form-row";
      list.appendChild(row);
      ensureBoomiGatewayTestSection(row);
    }

    applyStoredCredentialPlaceholders(fields, els.oauthFieldInputs, state.currentConnectionXml);

    // Nothing to log in with unless the connector's fields are on screen.
    if (els.oauthLoginBtn) {
      (els.oauthLoginBtn as HTMLButtonElement).disabled = !fields.length;
    }

    if (els.oauthLoginResultEl) {
      setResultMessage(els.oauthLoginResultEl, null);
    }
  }

  function readOAuthFieldValues(): OAuthField[] {
    return state.oauthFields.map((field, index) => {
      const input = els.oauthFieldInputs[index];
      return { ...field, value: input ? input.value.trim() : field.value };
    });
  }

  // API URL rows for the selected provider, read from the gateway spec.
  function renderApiUrlRows(prefix: string, entries: ApiOperation[], context: ProviderContext): void {
    if (!els.apiUrlListEl) {
      return;
    }

    const list = els.apiUrlListEl;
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
    if (!els.testUploadSectionEl) {
      return null;
    }

    const section = els.testUploadSectionEl;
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
    state.gatewayTestEntries.push(registered);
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
    const boomiHandlesToken = !!state.currentConnectionXml && /authenticationType="OAUTH2"/.test(state.currentConnectionXml);
    const uploadHeaderNames = state.currentUploadHeaderNames.filter(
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
      ? buildRecordIdHelp(readMicrosoftConnectionInfo(state.currentConnectionXml)?.orgUrl || "", headerInputs.get("entity"))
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
      button.addEventListener("click", async () => {
        const copying = navigator.clipboard.writeText(getText());
        try {
          await copying;
        } catch {
          button.textContent = "Copy failed";
          return;
        }
        button.textContent = "Copied";
        setTimeout(() => (button.textContent = label), 1500);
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
    const username = (): string => state.currentBoomiUsername || "";
    const token = (): string => state.currentBoomiToken || "";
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
        copyBtn.addEventListener("click", async () => {
          const copying = navigator.clipboard.writeText(searchText);
          try {
            await copying;
          } catch {
            copyBtn.textContent = "Copy failed";
            return;
          }
          copyBtn.textContent = "Copied";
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

  async function handleOAuthTestUpload(
    url: string,
    file: File,
    accessToken: string,
    accountId: string,
    button: HTMLButtonElement,
    resultEl: HTMLElement
  ): Promise<void> {
    button.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(`Uploading ${file.name} to ${url}...`);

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

      if (!state.gatewayTestEntries.length) {
        const note = document.createElement("div");
        note.className = "api-url-test-fields__empty";
        note.textContent = "No API endpoint published for this connection.";
        body.appendChild(note);
        return;
      }

      state.gatewayTestEntries.forEach((entry, index) => {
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
    if (els.testUploadSectionEl) {
      els.testUploadSectionEl.style.display = "none";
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
  async function handleValidateCredentials(
    fields: OAuthField[],
    inputs: HTMLInputElement[],
    accessTokenInput: HTMLInputElement,
    validateBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): Promise<void> {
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
    const isClientCredentials = !!state.currentConnectionXml && /grantType="client_credentials"/.test(state.currentConnectionXml);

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
          basicAuthUser: state.currentBoomiUsername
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
        const connectionUrl = readConnectionUrl(state.currentConnectionXml);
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
    [els.loadBtn, els.createBtn, els.createTemplateBtn].forEach((button) => {
      // Skip disabled buttons: an inline opacity here would override the
      // disabled styling and make them look available.
      if (!button || (button as HTMLButtonElement).disabled) {
        return;
      }

      button.style.pointerEvents = isBusy ? "none" : "auto";
      button.style.opacity = isBusy ? "0.6" : "1";
    });
  }

  function renderProviderOptions(providers: Provider[], preferred: string): void {
    if (!els.providerSelect) {
      return;
    }

    const select = els.providerSelect;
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
    if (!els.providerSelect) {
      return;
    }

    const select = els.providerSelect;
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
    if (!els.providerSelect || !hasMessagingClient()) {
      return;
    }

    const previous = els.providerSelect.value;
    const authorization = buildApiGatewayAuthHeader();

    if (!authorization) {
      // A registered Shared Web Server user may simply have no token generated
      // yet — a valid state, but the gateway's Basic auth needs that token.
      const message = state.currentBoomiUsername
        ? `Cannot load providers: user "${state.currentBoomiUsername}" has no token generated yet. Generate one on the User tab.`
        : "Cannot load providers without your user token.";
      logError("providers.load_skipped", {
        reason: state.currentBoomiUsername ? "user_token_not_generated" : "no_shared_web_server_user",
        username: state.currentBoomiUsername
      });
      setProviderPlaceholder("No providers", message, true);
      if (state.currentBoomiUsername && els.providerMessage) {
        // The token is made here too, not only on the User tab; a
        // successful reset reloads the providers, which replaces this message.
        const generateBtn = document.createElement("a");
        generateBtn.href = "#";
        generateBtn.className = "action-btn action-btn--primary";
        generateBtn.style.marginLeft = "8px";
        generateBtn.textContent = "Generate token";
        const username = state.currentBoomiUsername;
        generateBtn.addEventListener("click", (event) => {
          event.preventDefault();
          setProviderMessage(`Generating a token for "${username}"...`);
          void handleResetToken().then((problem) => {
            if (problem) {
              setProviderMessage(`Could not generate a token for "${username}": ${problem}`, true);
            }
          });
        });
        els.providerMessage.appendChild(generateBtn);
      }
      return;
    }

    if (!state.currentApiGatewayBaseUrl) {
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
      state.openApiSpec = deepParse(spec);
      const found = collectProviderTags(state.openApiSpec);

      if (found.length) {
        return found;
      }

      // The spec only tags routes whose processes are deployed, so with every
      // process undeployed it is empty although the API Service is fine. Take
      // the providers from the routes instead, so a connection can still be
      // chosen and deployed again.
      if (isServedOpenApiSpec(state.openApiSpec)) {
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
          await wait(6000);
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


  async function deployApiServiceIfMissing(): Promise<boolean> {
    if (state.apiServiceRedeployTried || !state.currentEnvironment) {
      return false;
    }
    state.apiServiceRedeployTried = true;

    try {
      // No deployment-record check: Boomi's deployment query can keep listing
      // an API Service that was undeployed, while its gateway already answers
      // 401. The gateway failing to list providers is the real signal.
      state.currentApiGateway = null;
      const gateway = await findApiGateway("api-service.find", "");
      const { deployResult } = await packageAndDeployComponent(
        "api-service.redeploy",
        gateway.componentId,
        state.currentEnvironment.id,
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

  // ---- Account setup (environment + cloud runtime on first login) ----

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
        }</p>${askAccountId ? '\n        <p class="account-setup__saved" id="account-setup-saved" aria-live="polite"></p>' : ""}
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
  let savedSetupLookup = 0;
  function fillSavedSetup(formEl: HTMLElement, accountId: string): void {
    const tokenInput = formEl.querySelector<HTMLInputElement>(".js-token-input");
    const emailInput = formEl.querySelector<HTMLInputElement>(".js-email-input");
    // Shown under the Account Id, where the user is looking when they pick one.
    const messageEl = formEl.querySelector<HTMLElement>("#account-setup-saved");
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
    if (state.currentBoomiUsername && state.currentBoomiUsername.toLowerCase() === username.toLowerCase()) {
      state.currentBoomiToken = token;
      if (els.userTokenDisplayEl) {
        els.userTokenDisplayEl.textContent = token;
      }
      if (!state.openApiSpec) {
        loadProviders();
      }
    }
    return { token };
  }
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
    // Saved in the master account but not on this runtime (filled in below).
    const unavailableEl = document.createElement("div");
    unavailableEl.className = "user-management__unavailable";
    boxEl.appendChild(unavailableEl);
    let savedUsers: string[] = [];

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
    const renderUnavailable = () => {
      unavailableEl.innerHTML = "";
      const gone = usersNotOnRuntime(savedUsers, users);
      if (!gone.length) {
        return;
      }
      const titleEl = document.createElement("p");
      titleEl.className = "account-setup__help";
      titleEl.textContent =
        "Saved in the master account, but not on this runtime: their environment or runtime was deleted, so they can no longer log in. Create them again above if they are still needed.";
      const tableEl = document.createElement("dl");
      tableEl.className = "account-setup__fields";
      gone.forEach((user) => {
        const dt = document.createElement("dt");
        dt.textContent = user;
        dt.style.cssText = "font-family: ui-monospace, Menlo, Consolas, monospace; color: #6b7885;";
        const dd = document.createElement("dd");
        const badgeEl = document.createElement("span");
        badgeEl.className = "user-management__badge";
        badgeEl.textContent = "Not available";
        dd.appendChild(badgeEl);
        tableEl.append(dt, dd);
      });
      unavailableEl.append(titleEl, tableEl);
    };
    const renderUsers = () => {
      renderUnavailable();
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
    void listMasterAccountUsers(getBoomiAccountId())
      .then((saved) => {
        savedUsers = saved;
        renderUnavailable();
      })
      .catch((error: unknown) => {
        // Only the list of old users is missing; the runtime's users work.
        logError("user-management.master_users_failed", { message: describeBoomiError(error) });
      });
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

  // Environment, runtime and Shared Web Server details — shown after account
  // setup and when an environment is loaded on the Environments tab.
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


  function setEnvironmentsStatus(message: string, isError?: boolean): void {
    const statusEl = document.getElementById("environments-status");
    if (statusEl) {
      paintMessage(statusEl, message, isError);
    }
  }

  function setEnvironmentsTabBusy(busy: boolean): void {
    state.environmentsTabBusy = busy;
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
      state.environmentsTabList = environments
        .slice()
        .sort((a, b) => order.indexOf(a.classification) - order.indexOf(b.classification));

      selectEl.innerHTML = "";
      state.environmentsTabList.forEach((environment) => {
        const option = document.createElement("option");
        option.value = environment.id;
        option.textContent = `${getEnvironmentLabel(environment.classification)} — ${environment.name}`;
        selectEl.appendChild(option);
      });
      const preferredId = selectId || (state.currentEnvironment ? state.currentEnvironment.id : "");
      if (preferredId && state.environmentsTabList.some((environment) => environment.id === preferredId)) {
        selectEl.value = preferredId;
      }
      selectEl.disabled = !state.environmentsTabList.length;

      actionsEl.querySelectorAll(".js-create-environment").forEach((el) => el.remove());
      ENVIRONMENT_TYPES.filter(
        (type) => !state.environmentsTabList.some((environment) => environment.classification === type.classification)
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
        loadBtn.disabled = !state.environmentsTabList.length;
      }
      setEnvironmentsStatus(state.environmentsTabList.length ? "" : "This account has no Test or Production environment.");
    } catch (error: unknown) {
      logError("environments.list_failed", { message: describeBoomiError(error) });
      setEnvironmentsStatus(`Failed to load environments: ${describeBoomiError(error)}`, true);
    }
  }

  function loadSelectedEnvironment(): void {
    const selectEl = document.getElementById("environment-select") as HTMLSelectElement | null;
    const environment = state.environmentsTabList.find((entry) => selectEl && entry.id === selectEl.value);
    if (!environment || state.environmentsTabBusy) {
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
    if (state.environmentsTabBusy) {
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
      if (state.environmentsTabBusy) {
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

      const previousAuthHeader = state.currentBoomiAuthHeader;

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
          state.currentBoomiAuthHeader = buildAccountAuthHeader(adminEmail, apiToken);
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
          state.currentBoomiAuthHeader = previousAuthHeader;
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


  // Search button of the setup user's form: looks the typed account up with
  // the typed admin email + API token (or, with both left empty, the saved
  // "<env>-<accountId>-<token>" master record). An account that already has an
  // environment is loaded and its record saved for next time; otherwise the
  // environment type and Create button are revealed.
  function handleAccountSetupSearch(formEl: HTMLElement, onReady: () => void): void {
    if (state.accountSetupInProgress) {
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
    state.accountSetupInProgress = true;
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

    const previousAccountId = state.accountIdOverride;
    const previousAuthHeader = state.currentBoomiAuthHeader;
    const restoreCredentials = () => {
      state.currentBoomiAuthHeader = previousAuthHeader;
      state.accountIdOverride = previousAccountId;
    };

    void (async () => {
      try {
        state.accountIdOverride = enteredAccountId;
        showMessage("Searching for the account's environment...");
        const credentials = await resolveSetupCredentials(apiToken, typedEmail);
        if (typeof credentials === "string") {
          restoreCredentials();
          showMessage(credentials, true);
          return;
        }
        const adminEmail = credentials.adminEmail;
        state.currentBoomiAuthHeader = buildAccountAuthHeader(adminEmail, credentials.apiToken);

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
                state.currentEnvironment = chosen;
                state.currentEnvironmentClassification = chosen.classification || state.currentEnvironmentClassification;
                state.currentSharedWebServerAtomId = null;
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
        state.accountSetupInProgress = false;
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
    if (state.accountSetupInProgress) {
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

    state.accountSetupInProgress = true;
    if (continueBtn) {
      continueBtn.style.pointerEvents = "none";
      continueBtn.style.opacity = "0.6";
    }

    const previousAccountId = state.accountIdOverride;
    const previousAuthHeader = state.currentBoomiAuthHeader;
    const restoreCredentials = () => {
      state.currentBoomiAuthHeader = previousAuthHeader;
      state.accountIdOverride = previousAccountId;
    };

    let provisioned: ProvisionedAccount | null = null;

    void (async () => {
      try {
        // Only a setup user types the account id; others keep the derived one.
        // Set first: the saved setup is looked up under this account.
        if (accountIdInput && askAccountId) {
          state.accountIdOverride = enteredAccountId;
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
        state.currentBoomiAuthHeader = buildAccountAuthHeader(adminEmail, apiToken);
        const result = await provisionAccount(classification);
        provisioned = result;
        await saveMasterAccountUsers(result.sharedWebServer.users);
        const environment = result.environment;
        state.currentEnvironment = environment;
        state.currentEnvironmentClassification = environment.classification || classification;
        // The user check reads this runtime's Shared Web Server directly.
        state.currentSharedWebServerAtomId = result.runtime.id;
        showMessage("Saving account record...");
        try {
          // An account whose environment was deleted (and is now created
          // again) keeps one record: the old one is updated to this token.
          await updateMasterAccountToken(apiToken, adminEmail, [environment.classification || classification]);
        } catch (error: unknown) {
          // The account itself is set up; only the reuse-on-next-login record
          // failed, so carry on and say so.
          logError("account-setup.master_record_failed", { message: describeBoomiError(error) });
          setStatus(`Environment set up, but the master account record was not saved: ${describeBoomiError(error)}`);
        }
        logInfo("account-setup.complete", {
          accountId: getBoomiAccountId(),
          classification: state.currentEnvironmentClassification,
          environment: state.currentEnvironment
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
        state.accountSetupInProgress = false;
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

    state.currentBoomiAuthHeader = buildAccountAuthHeader(record.adminEmail, record.apiToken);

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
      state.currentEnvironment = status.environment;
      state.currentEnvironmentClassification = status.environment.classification || state.currentEnvironmentClassification;
      return true;
    }

    showAccountSetupForm(onReady);
    return false;
  }

  // ── Create Template: building brand-new components from scratch ──────────
  //
  // Unlike Create Connection (which copies an already-working template),
  // Create Template authors the template itself: a connector-settings
  // connection, a connector-action operation, and a process — none of which
  // exist yet for a provider that has never been set up before.



  // ── Microsoft setup guide ────────────────────────────────────────────────
  // Where each value comes from, as direct links, so setting up a Dynamics
  // 365 template or connection is a matter of following them. Shown wherever
  // a Microsoft connection's fields are edited.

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
      const copying = navigator.clipboard.writeText(text);
      try {
        await copying;
        copied = true;
      } catch {
        copied = false;
      }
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
    button.addEventListener("click", async () => {
      const href = link.href;
      const copied = await copyText(href);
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

  // Confirms the cached API Service component still exists in Boomi. A cached
  // id can go stale when the API Service is deleted from the account while this
  // page keeps it in memory; using it would die later with "component not
  // found". A live component resolves the cached gateway; a deleted one clears
  // the cache and resolves null so the caller re-discovers/recreates it.
  // Non-"not found" failures (network, auth) are rethrown unchanged.
  async function validateCachedApiGateway(stepPrefix: string, pendingMessage: string): Promise<ApiGateway | null> {
    if (!state.currentApiGateway) {
      return null;
    }

    const cached = state.currentApiGateway;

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
        state.currentApiGateway = null;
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
      state.currentApiGateway = null;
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
    if (state.currentApiGateway) {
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
      state.currentApiGateway = gateway;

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
    return adoptGateway(componentId, state.currentEnvironment ? state.currentEnvironment.id : "");
  }

  // findApiGateway only ever FINDS the account's API Service; on a brand-new
  // account there is none to find, so the first connection could never be
  // created. ensureApiGateway reuses the existing one when present and only
  // creates the single shared "API Service [accountId]" (inside the single
  // "API Services" folder) when discovery comes up empty — that is what keeps
  // every provider on one API Service, adding routes instead of new services.
  async function ensureApiGateway(stepPrefix: string, pendingMessage: string): Promise<ApiGateway> {
    if (state.currentApiGateway) {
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
      const environmentId = state.currentEnvironment ? state.currentEnvironment.id : "";

      logInfo("api-gateway.created", {
        accountId,
        componentId,
        environmentId,
        folderFullPath: folder.folderFullPath
      });

      const gateway: ApiGateway = { componentId, environmentId };
      state.currentApiGateway = gateway;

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


  function getSelectedProviderTag(): string {
    const option = els.providerSelect ? els.providerSelect.selectedOptions[0] : null;
    return option ? option.getAttribute("data-provider-tag") || "" : "";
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
    if (!els.xeroResultsEl || !els.xeroResultsListEl) {
      return;
    }

    els.xeroResultsListEl.innerHTML = "";
    els.xeroResultsEl.style.display = "block";

    if (!items.length) {
      const emptyState = document.createElement("div");
      emptyState.textContent = "No matching processes found.";
      els.xeroResultsListEl.appendChild(emptyState);
      return;
    }

    const context: ProviderContext = {
      tag: getSelectedProviderTag(),
      label: getSelectedProvider(),
      routes: state.currentApiRoutes
    };

    const deleteButtons: Array<{ item: XeroProcessItem; button: HTMLButtonElement; spinner: HTMLElement }> = [];
    const deploymentBadges: Array<{ item: XeroProcessItem; badge: HTMLElement; setDeployed?: (deployed: boolean | null) => void }> = [];

    // A new list: template operations are fetched again if asked for.
    state.templateOperationsCache = null;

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
          (route ? buildApiUrlForRoute(route, context) : "") || findApiUrlForProcess(state.openApiSpec, item.name);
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

        els.xeroResultsListEl?.appendChild(itemWrapper);
      });

    checkDeleteConnectionAvailability(deleteButtons);
    checkDeploymentStatus(deploymentBadges);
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

  async function checkDeploymentStatus(
    badges: Array<{ item: XeroProcessItem; badge: HTMLElement; setDeployed?: (deployed: boolean | null) => void }>
  ): Promise<void> {
    if (!badges.length) {
      return;
    }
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
  }

  // ---- Undeploy / Deploy without deleting anything ----
  // A deployed connection holds a Standard connector license. Undeploying takes
  // its endpoint offline and gives the license back (DELETE DeployedPackage);
  // the process, its connection, token and API route all stay, so Deploy
  // brings it back as it was.

  // Packages the process's current version and deploys it to the current
  // environment. Boomi refuses when no connector license is free.
  async function deployProcess(item: { id: string; name: string }): Promise<DeployOutcome> {
    if (!state.currentEnvironment) {
      throw new Error("No environment is selected.");
    }
    const { deployResult } = await packageAndDeployComponent(
      "deploy-process",
      item.id,
      state.currentEnvironment.id,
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
      gateway.environmentId || state.currentEnvironment.id,
      "Redeploying API Service via API",
      "Redeploying the API gateway..."
    );
    const gatewayOutcome = describeDeployOutcome(gatewayResult);
    if (!gatewayOutcome.deployed) {
      return { deployed: false, message: `the process is deployed, but the API gateway redeploy was rejected${gatewayOutcome.message ? `: ${gatewayOutcome.message}` : ""}` };
    }
    return outcome;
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

    confirmBtn.addEventListener("click", async () => {
      confirmBtn.disabled = true;
      showPendingMessage(resultEl, `Undeploying "${item.name}"...`);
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
  async function checkDeleteConnectionAvailability(
    rows: Array<{ item: XeroProcessItem; button: HTMLButtonElement; spinner: HTMLElement }>
  ): Promise<void> {
    if (!rows.length) {
      return;
    }

    const parentCache = new Map<string, Promise<unknown>>();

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
  }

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

  async function handleUpdateApiUrlConfirm(
    route: ApiRoute,
    context: ProviderContext,
    input: HTMLInputElement,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onRenamed: (newUrlPath: string) => void
  ): Promise<void> {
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

  async function handleDeleteConnectionConfirm(
    item: XeroProcessItem,
    context: ProviderContext,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    staleEl: HTMLElement,
    alsoRemoveProcessIds: string[]
  ): Promise<void> {
    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus(`Removing the API route for "${item.name}"...`);

    let gateway: ApiGateway | null = null;
    let removedUrlPaths: string[] = [];
    let connectionId: string | null = null;

    // Re-checked here, not only when the list rendered: something may have
    // started using the process since. The gateway's own route is what this
    // delete removes, so its reference does not count.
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


  // applyConnectorLoginToken runs for whichever panel the Login button is in,
  // so reveal that panel's (and every other rendered panel's) section.
  function getOAuthTestConnectionHosts(): HTMLElement[] {
    return Array.from(document.querySelectorAll<HTMLElement>(".form-row"));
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
      return state.oauthTestConnectionAccessToken || readStoredOAuthToken(state.currentConnectionId);
    }
    return live || state.oauthTestConnectionAccessToken || readStoredOAuthToken(state.currentConnectionId);
  }

  function applyConnectorLoginToken(
    tokenResult: unknown,
    accessTokenInput: HTMLInputElement,
    resultEl: HTMLElement,
    tokenUrl: string
  ): void {
    const token = extractAccessToken(tokenResult);

    accessTokenInput.value = token.accessToken;
    state.oauthTestConnectionAccessToken = token.accessToken;
    writeStoredOAuthToken(state.currentConnectionId, token.accessToken);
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
  async function handleConnectorLogin(
    fields: OAuthField[],
    inputs: HTMLInputElement[],
    accessTokenInput: HTMLInputElement,
    loginBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): Promise<void> {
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
  }

  // The original redirect-based flow, kept for providers with no device flow.
  // It opens the provider's login in a pop-up and waits for the callback page
  // to relay the authorization code back — which is exactly the part a
  // sandboxed frame can break, so the manual URL/code fallback stays with it.
  async function startBrowserLogin(
    authorizeUrl: string,
    tokenUrl: string,
    clientId: string,
    clientSecret: string,
    scope: string,
    accessTokenInput: HTMLInputElement,
    loginBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): Promise<void> {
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
  }

  function readConnectorValues(fields: OAuthField[], inputs: HTMLInputElement[]): OAuthField[] {
    return fields.map((field, index) => {
      const input = inputs[index];
      return { ...field, value: input ? input.value.trim() : field.value };
    });
  }

  async function handleCopyProcessConfirm(
    item: XeroProcessItem,
    nameInput: HTMLInputElement,
    mode: CopyPanelMode,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onSuccess: (outcome: CopyProcessOutcome) => void
  ): Promise<void> {
    const newName = nameInput.value.trim() || nameInput.placeholder || `${item.name} Copy`;
    const sourceLabel = mode === "create" ? `template "${item.name}"` : `"${item.name}"`;

    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    resultEl.parentElement?.parentElement?.querySelector(":scope > .license-free-list")?.remove();
    setStatus(`Copying ${sourceLabel}...`);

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
    retryBtn.addEventListener("click", async () => {
      retryBtn.disabled = true;
      setStatus("Deploying the copied process...");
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
    });
    resultEl.appendChild(retryBtn);
  }

  // Stage 3, the last confirm: write the typed-in OAuth2 values to the copied
  // connection, then package and deploy both the copied process and the API
  // gateway the new route was added to — until that redeployment the route and
  // the copy exist only as saved components, not as anything callable.
  async function handleCopyConnectorConfirm(
    connectionId: string,
    processComponentId: string,
    gateway: ApiGateway | null,
    fields: OAuthField[],
    packageVersion: string,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement
  ): Promise<void> {
    confirmBtn.disabled = true;
    setResultMessage(resultEl, null);
    setStatus("Updating the copied connector...");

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

  async function handleAddApiEndpointConfirm(
    item: XeroProcessItem,
    copiedComponentId: string,
    context: ProviderContext,
    urlPathInput: HTMLInputElement,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onSuccess: (gateway: ApiGateway) => void
  ): Promise<void> {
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
  }

  async function loadXeroCredentials(item: XeroProcessItem): Promise<void> {
    // Collapse whatever the previously selected connection showed.
    clearOAuthForm();
    hideConnectorMessage();
    state.currentUploadHeaderNames = [];
    setBusyState(true);
    setStatus("In progress");

    try {
      const componentXml: unknown = await executeBoomiRequest(buildComponentGetRequest(item.id), "In progress");

      if (typeof componentXml !== "string") {
        throw new Error("Unexpected component response format.");
      }

      const connectionId = extractConnectionId(componentXml);
      console.log("[custom-ui-dev] xero component XML", componentXml);

      try {
        state.currentProcessScriptText = extractProcessScriptText(componentXml);
        state.currentUploadHeaderNames = extractDynamicHeaderNames(state.currentProcessScriptText);
      } catch (error: unknown) {
        state.currentProcessScriptText = "";
        state.currentUploadHeaderNames = [];
        logError("upload.headers.discover_failed", {
          processName: item.name,
          message: error instanceof Error ? error.message : String(error)
        });
      }

      logInfo("upload.headers.discovered", {
        processName: item.name,
        headers: state.currentUploadHeaderNames
      });

      const connectionXml: unknown = await executeBoomiRequest(buildComponentGetRequest(connectionId), "In progress");

      if (typeof connectionXml !== "string") {
        throw new Error("Unexpected connection response format.");
      }

      console.log("[custom-ui-dev] xero connection XML", connectionXml);

      state.currentConnectionId = connectionId;
      state.currentConnectorOwnership = "unknown";
      state.currentConnectionXml = connectionXml;
      state.currentProcessId = item.id;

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
        state.currentApiRoutes = routes;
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

  async function handleOAuthUpdate(): Promise<void> {
    if (!state.currentConnectionId || !state.currentConnectionXml) {
      setStatus("No connection loaded. Select a connection first.");
      return;
    }
    if (state.currentConnectorOwnership !== "own") {
      setStatus("This connector belongs to a template. Change it on the template.");
      return;
    }

    const connectionId = state.currentConnectionId;
    const processId = state.currentProcessId;
    const fields = readOAuthFieldValues();

    let updatedXml: string;
    try {
      updatedXml = buildUpdatedConnectionXml(state.currentConnectionXml, fields);
    } catch (error: unknown) {
      const typedError = error as { message?: string };
      setStatus(`Error building update: ${typedError && typedError.message ? typedError.message : String(error)}`);
      return;
    }

    setBusyState(true);
    setStatus("Updating connection...");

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
        state.currentConnectionXml = connectionXml;

        const encryptedStatus = extractOAuthEncryptedStatus(connectionXml);
        logInfo("connection.update.stored", {
          connectionId,
          accessTokenIsSet: encryptedStatus.accessTokenIsSet,
          clientSecretIsSet: encryptedStatus.clientSecretIsSet
        });

        try {
          renderOAuthFields(extractOAuthFields(connectionXml));
          appendMicrosoftConnectionGuide(els.oauthFieldListEl, connectionXml, connectionId);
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
        if (state.currentEnvironment) {
          setStatus("Packaging and deploying process...");
          const { deployResult } = await packageAndDeployComponent(
            "connection.update",
            processId,
            state.currentEnvironment.id,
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
  }

  // Same client-credentials exchange the Create Connection panel uses, run
  // against the connection currently loaded on the Settings tab.
  function handleOAuthLogin(): void {
    if (!els.oauthLoginBtn || !els.oauthLoginResultEl) {
      return;
    }

    const accessTokenIndex = state.oauthFields.findIndex(
      (field) => field.source === "credentials" && field.attribute === "accessToken"
    );
    const accessTokenInput = accessTokenIndex >= 0 ? els.oauthFieldInputs[accessTokenIndex] : null;

    if (!accessTokenInput) {
      setResultMessage(els.oauthLoginResultEl, false, "This connector has no accessToken field.");
      return;
    }

    handleConnectorLogin(
      state.oauthFields,
      els.oauthFieldInputs,
      accessTokenInput,
      els.oauthLoginBtn as HTMLButtonElement,
      els.oauthLoginResultEl
    );
  }

  // Renders the API URLs for the selected provider, plus either the button that
  // reveals the connector fields or the "no connector" notice.
  function renderConnectionView(hasConnector: boolean): void {
    if (!state.currentConnectionXml) {
      setStatus("No connection loaded. Select a connection first.");
      return;
    }

    const tag = getSelectedProviderTag();
    // Only the routes that invoke the process on screen. Listing every route
    // the provider publishes put the template's endpoint on a brand new
    // connection — and, worse, wired its Update button to the template's
    // route, so renaming there would have moved the template's own URL.
    const processRoutes = state.currentApiRoutes.filter((route) => route.processId === state.currentProcessId);

    renderApiUrlRows(getApiServerUrl(state.openApiSpec), buildRouteOperations(processRoutes, tag), {
      tag,
      label: getSelectedProvider(),
      // The full list: renaming has to be able to see a clash with any other
      // endpoint on the gateway, not just this connection's.
      routes: state.currentApiRoutes
    });

    // hasConnector only says whether the credentials are *set*. A connection
    // with an OAuth 2.0 block but no token yet — every connection this app
    // creates starts that way — still needs its fields and the Login button,
    // or there is no way to give it one.
    let fields: OAuthField[];

    try {
      fields = extractOAuthFields(state.currentConnectionXml);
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
    appendMicrosoftConnectionGuide(els.oauthFieldListEl, state.currentConnectionXml, componentIdOf(state.currentConnectionXml));
    showOAuthConnectionForm();
    showConnectorToggle();

    hideConnectorMessage();
    renderTokenStatus(state.currentConnectionXml, state.currentConnectionId || "");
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

  function ensureTokenStatusEl(): HTMLElement | null {
    let el = document.getElementById("token-status");
    if (!el && els.connectorMessageEl && els.connectorMessageEl.parentElement) {
      el = document.createElement("div");
      el.id = "token-status";
      el.className = "form-row";
      els.connectorMessageEl.parentElement.insertBefore(el, els.connectorMessageEl.nextSibling);
    }
    return el;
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
      copyBtn.addEventListener("click", async () => {
        const copying = navigator.clipboard.writeText(callbackUrl);
        try {
          await copying;
        } catch {
          copyBtn.textContent = "Copy failed";
          return;
        }
        copyBtn.textContent = "Copied";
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

    const findHolder = async (): Promise<TokenHolder | null> => {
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
    };

    void (async () => {
      try {
        const holder = await findHolder();
        if (tokenStatusViews.get(el) !== view || view.connectionId !== connectionId) {
          return;
        }
        view.holder = holder;
        view.state = holder ? "ready" : "missing";
        paintTokenStatus(el);
        if (el.id === "token-status") {
          setStatus("Connection loaded.");
        }
      } catch (error: unknown) {
        logError("connection.token_status_failed", { message: describeBoomiError(error) });
        if (tokenStatusViews.get(el) !== view || view.connectionId !== connectionId) {
          return;
        }
        // The flag on this connection is still known even if the lookup failed.
        const ownTokenSet = extractOAuthEncryptedStatus(view.connectionXml).accessTokenIsSet;
        view.holder = ownTokenSet ? { id: connectionId, name: "this connection", savedAt: "" } : null;
        view.state = ownTokenSet ? "ready" : "missing";
        paintTokenStatus(el);
      }
    })();
  }

  function handleShowConnector(): void {
    showConnectorSection();
    setStatus("Credentials loaded.");
    checkConnectorOwnership();
  }

  // A template's connector is edited on the template, since a change here
  // would reach every connection sharing it. Stays locked until Boomi has said
  // whose it is, and when that cannot be read.
  async function checkConnectorOwnership(): Promise<void> {
    const connectionId = state.currentConnectionId;
    const processId = state.currentProcessId;
    if (!connectionId || !els.oauthFieldListEl) {
      return;
    }
    const note = document.createElement("div");
    note.className = "form-row";
    note.setAttribute("data-connector-ownership", "");
    showPendingMessage(note, "Checking whether this connector belongs to a template...");
    els.oauthFieldListEl.querySelectorAll("[data-connector-ownership]").forEach((el) => el.remove());
    els.oauthFieldListEl.insertBefore(note, els.oauthFieldListEl.firstChild);
    setConnectorLocked(true);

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
    if (state.currentConnectionId !== connectionId || state.currentProcessId !== processId || !note.isConnected) {
      return;
    }
    if (failure) {
      setResultMessage(note, "warning", `Could not check whether this connector belongs to a template, so it is read-only: ${failure}`);
    } else if (templateName) {
      state.currentConnectorOwnership = "shared";
      setResultMessage(
        note,
        true,
        `Uses the login saved on template "${templateName}". To change it, open that template under Templates → Load Templates.`
      );
    } else {
      state.currentConnectorOwnership = "own";
      note.remove();
      setConnectorLocked(false);
    }
  }

  function setConnectorLocked(locked: boolean): void {
    els.oauthFieldInputs.forEach((input, index) => {
      const field = state.oauthFields[index];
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
    [els.oauthUpdateBtn, els.oauthLoginBtn].forEach((button) => {
      if (button) {
        button.style.display = locked ? "none" : "";
      }
    });
  }

  function getSelectedProvider(): string {
    return els.providerSelect ? els.providerSelect.value : "";
  }

  // Only the provider-driven action hides with the dropdown; "Create
  // Connection" chooses its own provider, so it always stays available.
  function setProviderActionsVisible(visible: boolean): void {
    if (els.loadBtn) {
      els.loadBtn.style.display = visible ? "inline-block" : "none";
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

    if (els.xeroResultsLabelEl) {
      els.xeroResultsLabelEl.textContent = provider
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

  // "Create Connection": same confirms as Copy Process, but the process
  // being copied is a template for a provider chosen here — this button is
  // deliberately independent of the provider dropdown above it.
  function handleCreateConnection(): void {
    if (!els.createPanelEl) {
      return;
    }

    const host = els.createPanelEl;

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

  async function openCreateConnectionStages(
    provider: Provider,
    continueBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    stagesEl: HTMLElement,
    // The self-test passes its own template, which has no login saved.
    fixedTemplate?: XeroProcessItem
  ): Promise<void> {
    const pendingMessage = `Finding the ${provider.label} template process...`;

    continueBtn.disabled = true;
    setResultMessage(resultEl, null);
    stagesEl.innerHTML = "";
    setBusyState(true);
    setStatus(pendingMessage);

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
  }

  // "Create Template": authors a brand-new folder + connection + operation +
  // process for a provider that has no template yet, then adds a gateway
  // route for it so Create Connection can find it exactly the way it finds
  // every other template (loadTemplateCandidates / isTemplateProcess).
  function handleCreateTemplate(): void {
    if (!els.createTemplatePanelEl) {
      return;
    }

    const host = els.createTemplatePanelEl;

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
    if (!els.loadTemplatesPanelEl) {
      return;
    }

    const host = els.loadTemplatesPanelEl;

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

  // On a connection whose process still runs an older upload script.
  function buildConnectionScriptUpdate(): HTMLElement | null {
    const processId = state.currentProcessId;
    if (!processId || !currentMicrosoftScriptFor(state.currentProcessScriptText)) {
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
        state.currentProcessScriptText = outcome.script;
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
    const processId = state.currentProcessId;
    if (!processId || !supportsConnectionDefaults(state.currentProcessScriptText)) {
      return null;
    }
    const saved = readConnectionDefaults(state.currentProcessScriptText);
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
        state.currentProcessScriptText = outcome.script;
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
    uploadBtn.addEventListener("click", async () => {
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

    updateBtn.addEventListener("click", async () => {
      if (!connectionId || !connectionXml) {
        setResultMessage(updateResultEl, false, "Connection not loaded.");
        return;
      }

      const id = connectionId;
      const values = readConnectorValues(fields, inputs);

      updateBtn.disabled = true;
      showPendingMessage(updateResultEl, "Updating connection...");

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
        const environmentName = state.currentEnvironment ? state.currentEnvironment.name : "";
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
    });

    return panel;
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
  async function handleDeleteTemplate(
    item: { componentId: string; name: string },
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    onDeleted: () => void
  ): Promise<void> {
    const pendingMessage = `Deleting template "${item.name}"...`;
    confirmBtn.disabled = true;
    showPendingMessage(resultEl, "Checking usage...");

    // Checked again here, not just when the editor opened: something may
    // have started using the template since.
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

  async function handleCreateTemplateConfirm(
    provider: Provider,
    urlPathInput: HTMLInputElement,
    confirmBtn: HTMLButtonElement,
    resultEl: HTMLElement,
    microsoft?: MicrosoftTemplateSettings
  ): Promise<void> {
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
    } else if (tabName === "settings" && els.oauthConnectionFormEl && els.oauthConnectionFormEl.style.display !== "none" && els.oauthFormActionsEl) {
      els.oauthFormActionsEl.style.display = "flex";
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

  function setUserPasswordStatus(message: string, isError?: boolean): void {
    if (!els.userPasswordStatusEl) {
      return;
    }
    paintMessage(els.userPasswordStatusEl, message, isError, "#27ae60");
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
    const helloArea = els.loggedInUserEl ? els.loggedInUserEl.parentElement : null;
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
  async function loadUserPassword(): Promise<string | null> {
    if (!els.userTokenDisplayEl) {
      return null;
    }
    const tokenEl: HTMLElement = els.userTokenDisplayEl;
    paintMessage(tokenEl, "Loading...", false, "");
    setUserPasswordStatus("");
    if (els.resetTokenBtn) {
      els.resetTokenBtn.disabled = true;
    }
    if (!hasMessagingClient()) {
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
      state.sharedWebServerXmlCache = xmlText;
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
      state.currentApiGatewayBaseUrl = baseUrlEl && baseUrlEl.textContent ? baseUrlEl.textContent.trim() : null;
      logInfo("api-gateway.base_url", { baseUrl: state.currentApiGatewayBaseUrl });
      let boomiUsername = findBoomiUsernameForCurrentUser(doc, state.currentUser);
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
          state.currentEnvironment = other.environment;
          state.currentEnvironmentClassification = other.environment.classification || state.currentEnvironmentClassification;
          state.currentSharedWebServerAtomId = other.atomId;
          atomId = other.atomId;
          state.sharedWebServerXmlCache = other.xmlText;
          const otherBaseUrlEl = collectElementsByLocalName(doc, "baseUrl")[0];
          state.currentApiGatewayBaseUrl = otherBaseUrlEl && otherBaseUrlEl.textContent ? otherBaseUrlEl.textContent.trim() : null;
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
        if (els.resetTokenBtn) {
          els.resetTokenBtn.disabled = true;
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
      state.currentBoomiUsername = boomiUsername;
      state.currentBoomiToken = passwordValue;
      tokenEl.textContent = passwordValue || "(No token yet)";
      setUserPasswordStatus(
        passwordValue
          ? `Token loaded for Boomi user "${boomiUsername}".`
          : `Boomi user "${boomiUsername}" has no token yet: press Reset Token to create one.`
      );
      if (els.resetTokenBtn) {
        els.resetTokenBtn.disabled = false;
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
    if (!state.sharedWebServerXmlCache) {
      setUserPasswordStatus("Token data not loaded. Please open this page first.", true);
      return Promise.resolve("Token data not loaded. Please open this page first.");
    }

    let doc: Document;
    try {
      doc = parseXmlDocument(state.sharedWebServerXmlCache);
    } catch (error: unknown) {
      const typedError = error as { message?: string };
      setUserPasswordStatus(`XML parse error: ${typedError && typedError.message ? typedError.message : String(error)}`, true);
      return Promise.resolve(`XML parse error: ${typedError && typedError.message ? typedError.message : String(error)}`);
    }

    // The user the token was loaded for: the logged-in user's own, or the one
    // a setup user switched to (Switch user), who is not the logged-in user.
    const boomiUsername = state.currentBoomiUsername || findBoomiUsernameForCurrentUser(doc, state.currentUser);
    if (!boomiUsername) {
      setUserPasswordStatus("Current user is not registered in Boomi", true);
      return Promise.resolve("Current user is not registered in Boomi");
    }

    const newToken = generateUuid();
    let updatedXml: string;
    try {
      updatedXml = buildUpdatedSharedWebServerXml(state.sharedWebServerXmlCache, boomiUsername, newToken);
    } catch (error: unknown) {
      const typedError = error as { message?: string };
      setUserPasswordStatus(`Error building request: ${typedError && typedError.message ? typedError.message : String(error)}`, true);
      return Promise.resolve(`Error building request: ${typedError && typedError.message ? typedError.message : String(error)}`);
    }

    setUserPasswordStatus("Resetting token...");
    if (els.resetTokenBtn) {
      els.resetTokenBtn.disabled = true;
    }

    return (async (): Promise<string | null> => {
      let result: string | null = "Token was not reset.";
      try {
        const atomId: string = await findSharedWebServerAtomId("reset-token", "");
        await executeBoomiRequest(buildSharedWebServerPostRequest(atomId, updatedXml), "");
        setStatus("");
        state.sharedWebServerXmlCache = updatedXml;
        // Keep the gateway Basic auth in step with the rotated token.
        state.currentBoomiUsername = boomiUsername;
        state.currentBoomiToken = newToken;
        if (els.userTokenDisplayEl) {
          els.userTokenDisplayEl.textContent = newToken;
        }
        setUserPasswordStatus("Token reset successfully.");
        // A user who had no token yet could not load providers; with the new
        // token the gateway spec is reachable, so retry instead of leaving the
        // "no token generated yet" message up until a reload.
        if (!state.openApiSpec) {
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
      if (els.resetTokenBtn) {
        els.resetTokenBtn.disabled = false;
      }
      return result;
    })();
  }

  // ── end User tab helpers ──────────────────────────────────────────────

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
    els.loggedInUserEl = document.getElementById("logged-in-user");

    // Required .env values are checked before anything talks to Boomi, and a
    // gap is shown on the page (not only in the console) — see constants.ts.
    if (MISSING_ENV.length) {
      logError("init.config_missing", { missing: MISSING_ENV });
      if (els.loggedInUserEl) {
        els.loggedInUserEl.textContent = "Unavailable";
      }
      setBoomiUserUiVisibility(
        false,
        `Missing configuration: ${MISSING_ENV.join(", ")}. Add ${MISSING_ENV.length > 1 ? "them" : "it"} to the .env file (see .env.example), then rebuild or restart the app.`
      );
      return;
    }

    els.providerSelect = document.getElementById("provider-select") as HTMLSelectElement | null;
    els.providerMessage = document.getElementById("provider-message");
    els.loadBtn = document.getElementById("load-connection-btn");
    els.createBtn = document.getElementById("create-connection-btn");
    els.createPanelEl = document.getElementById("create-connection-panel");
    els.createTemplateBtn = document.getElementById("create-template-btn");
    els.createTemplatePanelEl = document.getElementById("create-template-panel");
    els.loadTemplatesBtn = document.getElementById("load-templates-btn");
    els.loadTemplatesPanelEl = document.getElementById("load-templates-panel");
    els.statusOutput = document.getElementById("status-output");
    els.statusLine = document.getElementById("status");
    els.loggedInUserEl = document.getElementById("logged-in-user");
    els.xeroResultsEl = document.getElementById("xero-results");
    els.xeroResultsLabelEl = document.getElementById("xero-results-label");
    els.xeroResultsListEl = document.getElementById("xero-results-list");
    els.oauthConnectionFormEl = document.getElementById("oauth-connection-form");
    els.oauthFormActionsEl = document.getElementById("oauth-form-actions");
    els.apiUrlListEl = document.getElementById("api-url-list");
    els.testUploadSectionEl = document.getElementById("test-upload-section");
    els.oauthFieldListEl = document.getElementById("oauth-field-list");
    els.connectorMessageEl = document.getElementById("connector-message");
    els.connectorSectionEl = document.getElementById("connector-section");
    els.connectorToggleActionsEl = document.getElementById("connector-toggle-actions");
    els.showConnectorBtn = document.getElementById("show-connector-btn") as HTMLButtonElement | null;
    els.oauthUpdateBtn = document.getElementById("oauth-update-btn");
    els.oauthLoginBtn = document.getElementById("oauth-login-btn");
    els.oauthLoginResultEl = document.getElementById("oauth-login-result");
    els.userTokenDisplayEl = document.getElementById("user-token-display");
    els.resetTokenBtn = document.getElementById("reset-token-btn") as HTMLButtonElement | null;
    els.userPasswordStatusEl = document.getElementById("user-password-status");
    if (els.resetTokenBtn) {
      els.resetTokenBtn.disabled = true;
      els.resetTokenBtn.style.transition = "opacity 0.3s ease";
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
    if (els.loggedInUserEl) {
      els.loggedInUserEl.addEventListener("click", (event) => {
        event.preventDefault();
        switchTab("user-password");
        loadUserPassword();
      });
    }

    if (els.resetTokenBtn) {
      els.resetTokenBtn.addEventListener("click", () => {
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
    state.messagingLib =
      ((window as unknown as { MessagingLib?: MessagingLibrary }).MessagingLib ||
        (window as unknown as { MessagingLibDev?: MessagingLibrary }).MessagingLibDev ||
        null);
    setStatus(
      `Initializing ${
        state.messagingLib === (window as unknown as { MessagingLibDev?: MessagingLibrary }).MessagingLibDev
          ? "MessagingLibDev"
          : "MessagingLib"
      }...`
    );
    // The logged-in user always comes from the messaging library — the real
    // one on the device, server/server.js (BOOMI_VALIDATE_USER_ID) in local
    // dev. Without it there is no user and no way to call Boomi, so fail
    // loudly rather than inventing a stand-in user.
    if (!state.messagingLib || typeof state.messagingLib.init !== "function") {
      setStatus("Initialization failed: Messaging library is not available.");
      logError("init.failed", { reason: "messaging_library_not_available" });
      return;
    }

    logInfo("init.start", {
      service: "printer",
      library:
        state.messagingLib ===
        (window as unknown as { MessagingLibDev?: MessagingLibrary }).MessagingLibDev
          ? "MessagingLibDev"
          : "MessagingLib"
    });

    const initLib = state.messagingLib;
    void (async () => {
      try {
        const c: MessagingClient = await initLib.init({ service: "printer" });
        setMessagingClient(c);
        logInfo("init.success", { hasClient: hasMessagingClient() });
        const user: LoggedInUser | unknown = await c.getLoggedinUser();
        renderLoggedInUser(user);
        // A setup user who was managing an account keeps doing so after a reload.
        if (needsAccountIdInput()) {
          const managedAccountId = readManagedAccountId();
          if (ACCOUNT_ID_PATTERN.test(managedAccountId)) {
            state.accountIdOverride = managedAccountId;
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
        if (els.loggedInUserEl) {
          els.loggedInUserEl.textContent = "Unavailable";
        }
        setStatus(
          "Initialization failed: " +
            (typedError && typedError.message ? typedError.message : String(error))
        );
      }
    })();

    if (els.providerSelect) {
      els.providerSelect.addEventListener("change", handleProviderChange);
      updateProviderUI();
    }

    if (els.loadBtn) {
      els.loadBtn.addEventListener("click", (event) => {
        event.preventDefault();
        loadXeroProcesses();
      });
    }

    if (els.createBtn) {
      els.createBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleCreateConnection();
      });
    }

    if (els.createTemplateBtn) {
      els.createTemplateBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleCreateTemplate();
      });
    }

    if (els.loadTemplatesBtn) {
      els.loadTemplatesBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleLoadTemplates();
      });
    }

    if (els.showConnectorBtn) {
      els.showConnectorBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleShowConnector();
      });
    }

    if (els.oauthUpdateBtn) {
      els.oauthUpdateBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleOAuthUpdate();
      });
    }

    if (els.oauthLoginBtn) {
      els.oauthLoginBtn.addEventListener("click", (event) => {
        event.preventDefault();
        handleOAuthLogin();
      });
    }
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
      state.currentBoomiAuthHeader = buildAccountAuthHeader(record.adminEmail, record.apiToken);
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