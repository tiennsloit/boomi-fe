// Setting up a customer account: its environments, cloud runtime and Shared Web Server,
// and who is allowed to set an account up.
// No screen code. Moved out of index.ts unchanged.

import type {
  AccountSetupStatus,
  BoomiEnvironment,
  LoggedInUser,
  ProvisionedAccount,
  SharedWebServerInfo
} from "./types";
import { executeBoomiRequest, executeBoomiRequestLogged, hasMessagingClient } from "./boomi-api";
import {
  buildBoomiJsonRequest,
  buildEnvironmentQueryRequest,
  buildOnlineAtomQueryRequest,
  buildSharedWebServerGetRequest,
  buildSharedWebServerPostRequest,
  getBoomiAccountId,
  getBoomiBaseUrl,
  getBoomiDefaultHeaders
} from "./boomi-requests";
import {
  collectEnvironments,
  collectQueryResultValues,
  describeBoomiError,
  pickCloudId,
  requireQueryResult
} from "./boomi-replies";
import { ENVIRONMENT_TYPES } from "./master-records";
import { deepParse, logError, logInfo, wait } from "./util";
import {
  collectElementsByLocalName,
  getSharedWebServerUserElements,
  parseXmlDocument,
  serializeXmlNode
} from "./boomi-xml";
import { state } from "./state";
import { PRODUCTION_SETUP_USER_EMAIL, TEST_ONLY_SETUP_USER_EMAIL } from "./constants";

// Cached per page load, same pattern as findApiGateway() below. The Shared
// Web Server is the one on the runtime attached to the account's environment
// (Test by default, see ensureAccountSetup); only when no environment is
// known is the first online Atom assumed to host it.
export async function findSharedWebServerAtomId(stepPrefix: string, pendingMessage: string): Promise<string> {
  if (state.currentSharedWebServerAtomId) {
    return state.currentSharedWebServerAtomId;
  }

  if (state.currentEnvironment) {
    const environment = state.currentEnvironment;
    const atomIds = await queryAttachedAtomIds(environment.id);
    if (!atomIds.length) {
      throw new Error(`No runtime is attached to environment "${environment.name}".`);
    }
    logInfo(`${stepPrefix}.environment-atom`, { environment, atomId: atomIds[0] });
    state.currentSharedWebServerAtomId = atomIds[0];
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

  state.currentSharedWebServerAtomId = atomId;
  return atomId;
}

// Resolves the account's environment for the configured classification.
export async function loadEnvironment(): Promise<void> {
  if (!hasMessagingClient()) {
    return;
  }

  const environmentRequest = buildEnvironmentQueryRequest();
  try {
    const queryResult: unknown = await executeBoomiRequest(environmentRequest, "");
    const environments = collectEnvironments(deepParse(queryResult));
    state.currentEnvironment = environments[0] || null;

    logInfo("environment.loaded", {
      accountId: getBoomiAccountId(),
      classification: state.currentEnvironmentClassification,
      matched: environments.length,
      environment: state.currentEnvironment
    });
  } catch (error: unknown) {
    state.currentEnvironment = null;
    logError("environment.load_failed", {
      classification: state.currentEnvironmentClassification,
      message: error instanceof Error ? error.message : String(error)
    });
  }
}

export async function queryEnvironments(classifications: string[]): Promise<BoomiEnvironment[]> {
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

export async function queryAttachedAtomIds(environmentId: string): Promise<string[]> {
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
export async function checkAccountSetup(): Promise<AccountSetupStatus> {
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

export async function createCloudRuntime(classification: string, label: string): Promise<string> {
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

export async function getAtomInfo(atomId: string): Promise<ProvisionedAccount["runtime"]> {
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

export async function provisionAccount(classification: string): Promise<ProvisionedAccount> {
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
export const SHARED_WEB_SERVER_API_TYPE = "ADVANCED";

// A freshly attached cloud runtime's Shared Web Server can take a moment to
// become readable, so the GET is retried a few times before giving up.
export async function getSharedWebServerXmlWithRetry(atomId: string, attemptsLeft: number): Promise<string> {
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

export async function ensureSharedWebServerApiType(atomId: string): Promise<SharedWebServerInfo> {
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

// Read-only counterpart of ensureSharedWebServerApiType: loading an
// environment must never change its Shared Web Server.
export async function readSharedWebServerInfo(atomId: string): Promise<SharedWebServerInfo> {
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

export function getEnvironmentLabel(classification: string): string {
  return ENVIRONMENT_TYPES.find((type) => type.classification === classification)?.label || classification;
}

export function getLoggedInMail(): string {
  return (state.currentUser && state.currentUser.mail ? state.currentUser.mail : "").trim().toLowerCase();
}

// The two setup users name the account to set up themselves instead of it
// being read from their mail domain.
export function needsAccountIdInput(): boolean {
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
export function getAccountSetupDenial(classification: string, adminEmail: string): string | null {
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

export const ACCOUNT_ID_PATTERN = /^[A-Za-z0-9._-]+$/;

// Production may be set up only by PRODUCTION_SETUP_USER_EMAIL; everyone
// else is offered Test alone.
export function getAllowedEnvironmentTypes(): typeof ENVIRONMENT_TYPES {
  return getLoggedInMail() === PRODUCTION_SETUP_USER_EMAIL.toLowerCase()
    ? ENVIRONMENT_TYPES
    : ENVIRONMENT_TYPES.filter((type) => type.classification === "TEST");
}

// The account's Test/Production environments that have a runtime attached,
// Test first.
export async function findAccountEnvironments(): Promise<BoomiEnvironment[]> {
  const found = await queryEnvironments(ENVIRONMENT_TYPES.map((type) => type.classification));
  const withRuntime: BoomiEnvironment[] = [];
  for (const environment of found) {
    if ((await queryAttachedAtomIds(environment.id)).length) {
      withRuntime.push(environment);
    }
  }
  return withRuntime.sort((a, b) => Number(b.classification === "TEST") - Number(a.classification === "TEST"));
}

// Free Standard connector licenses in the current environment's class
// (standardTest for a Test environment, standard for Production), from the
// Account object's licensing block. Each new connection deployed takes one.
// Null when it cannot be read, so callers carry on rather than block.
export async function getFreeStandardLicenses(): Promise<{ free: number; purchased: number; used: number } | null> {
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
    const key = /^test$/i.test(state.currentEnvironmentClassification || "") ? "standardTest" : "standard";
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

export function findBoomiUsernameForCurrentUser(doc: Document, user: LoggedInUser | null): string | null {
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

// The current user's Shared Web Server user lives on one environment's
// runtime. Looks through the account's environments other than the current
// one and returns the first whose runtime has that user.
export async function findOtherEnvironmentOfCurrentUser(): Promise<{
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
    if (state.currentEnvironment && environment.id === state.currentEnvironment.id) {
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
      const boomiUsername = findBoomiUsernameForCurrentUser(doc, state.currentUser);
      if (boomiUsername) {
        return { doc, xmlText: response, boomiUsername, environment, atomId };
      }
    } catch (_error) {
      // This environment cannot be read; try the next one.
    }
  }
  return null;
}
