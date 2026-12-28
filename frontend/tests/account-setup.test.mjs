// account-setup.ts: is the account ready, and who may set it up.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp, fakeClient, queryResult, bodyOf, TEST_ENV } from "./helpers.mjs";

let app;
beforeEach(() => {
  app = loadApp();
  app.state.currentBoomiAuthHeader = "Basic account-login";
});

function loginAs(mail) {
  app.state.currentUser = { mail };
}

// Answers Environment/query and EnvironmentAtomAttachment/query.
function boomiWith(environments, runtimesByEnvironment = {}) {
  const client = fakeClient((send) => {
    if (send.url.endsWith("/Environment/query")) {
      return queryResult(environments);
    }
    if (send.url.endsWith("/EnvironmentAtomAttachment/query")) {
      const environmentId = bodyOf(send).QueryFilter.expression.argument[0];
      return queryResult((runtimesByEnvironment[environmentId] || []).map((atomId) => ({ atomId, environmentId })));
    }
    throw new Error("unexpected request " + send.url);
  });
  app.boomiApi.setMessagingClient(client);
  return client;
}

const TEST_ENVIRONMENT = { id: "env-test", name: "Test", classification: "TEST" };
const PROD_ENVIRONMENT = { id: "env-prod", name: "Production", classification: "PROD" };

test("checkAccountSetup asks for Test and Production environments of the user's account", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  const client = boomiWith([]);
  await app.accountSetup.checkAccountSetup();
  assert.equal(client.sent[0].url, "https://api.boomi.com/api/rest/v1/acme-ABC123/Environment/query");
  assert.equal(client.sent[0].headers.Authorization, "Basic account-login");
  const expression = bodyOf(client.sent[0]).QueryFilter.expression;
  assert.equal(expression.operator, "or");
  assert.deepEqual(expression.nestedExpression.map((e) => e.argument[0]), ["TEST", "PROD"]);
});

test("checkAccountSetup: no environment yet", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  boomiWith([]);
  assert.deepEqual(await app.accountSetup.checkAccountSetup(), { environment: null, hasRuntime: false });
});

test("checkAccountSetup: an environment with a runtime is ready", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  boomiWith([TEST_ENVIRONMENT], { "env-test": ["atom-1"] });
  assert.deepEqual(await app.accountSetup.checkAccountSetup(), { environment: TEST_ENVIRONMENT, hasRuntime: true });
});

test("checkAccountSetup: an environment without a runtime is reported as not ready", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  boomiWith([TEST_ENVIRONMENT]);
  assert.deepEqual(await app.accountSetup.checkAccountSetup(), { environment: TEST_ENVIRONMENT, hasRuntime: false });
});

test("checkAccountSetup looks at Test before Production, whatever order Boomi lists them in", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  boomiWith([PROD_ENVIRONMENT, TEST_ENVIRONMENT], { "env-test": ["atom-1"], "env-prod": ["atom-2"] });
  assert.equal((await app.accountSetup.checkAccountSetup()).environment.id, "env-test");
});

test("checkAccountSetup falls through to Production when only it has a runtime", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  boomiWith([PROD_ENVIRONMENT, TEST_ENVIRONMENT], { "env-prod": ["atom-2"] });
  assert.deepEqual(await app.accountSetup.checkAccountSetup(), { environment: PROD_ENVIRONMENT, hasRuntime: true });
});

test("checkAccountSetup: when no environment has a runtime, Test is the one reported", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  boomiWith([PROD_ENVIRONMENT, TEST_ENVIRONMENT]);
  assert.deepEqual(await app.accountSetup.checkAccountSetup(), { environment: TEST_ENVIRONMENT, hasRuntime: false });
});

test("checkAccountSetup reports a refused login instead of 'no environment'", async () => {
  loginAs("user@acme-ABC123.XYZ789");
  app.boomiApi.setMessagingClient(fakeClient(() => ({ status: 200, body: { statusCode: 200, body: '{"message":"Access denied"}' } })));
  await assert.rejects(app.accountSetup.checkAccountSetup(), /Could not look up the account's environments: Access denied/);
});

test("the logged-in mail is compared trimmed and in lower case", () => {
  loginAs("  User@Acme.COM ");
  assert.equal(app.accountSetup.getLoggedInMail(), "user@acme.com");
  app.state.currentUser = null;
  assert.equal(app.accountSetup.getLoggedInMail(), "");
});

test("only the two setup users are asked to type an account id", () => {
  loginAs(TEST_ENV.VITE_PRODUCTION_SETUP_USER_EMAIL.toUpperCase());
  assert.equal(app.accountSetup.needsAccountIdInput(), true);
  loginAs(TEST_ENV.VITE_TEST_ONLY_SETUP_USER_EMAIL);
  assert.equal(app.accountSetup.needsAccountIdInput(), true);
  loginAs("user@acme-ABC123.XYZ789");
  assert.equal(app.accountSetup.needsAccountIdInput(), false);
});

test("with no setup users configured, nobody is treated as one", () => {
  app = loadApp({ env: { ...TEST_ENV, VITE_PRODUCTION_SETUP_USER_EMAIL: "", VITE_TEST_ONLY_SETUP_USER_EMAIL: "" } });
  app.state.currentUser = { mail: "" };
  assert.equal(app.accountSetup.needsAccountIdInput(), false, "an empty mail must not match an unset setting");
  app.state.currentUser = { mail: "user@acme-ABC123.XYZ789" };
  assert.equal(app.accountSetup.needsAccountIdInput(), false);
});

test("only the production setup user may choose Production", () => {
  loginAs(TEST_ENV.VITE_PRODUCTION_SETUP_USER_EMAIL);
  assert.deepEqual(app.accountSetup.getAllowedEnvironmentTypes().map((t) => t.classification), ["TEST", "PROD"]);
  loginAs(TEST_ENV.VITE_TEST_ONLY_SETUP_USER_EMAIL);
  assert.deepEqual(app.accountSetup.getAllowedEnvironmentTypes().map((t) => t.classification), ["TEST"]);
  loginAs("user@acme-ABC123.XYZ789");
  assert.deepEqual(app.accountSetup.getAllowedEnvironmentTypes().map((t) => t.classification), ["TEST"]);
});

const NOT_REGISTERED = "Current user is not registered in Boomi. Please contact your administrator.";

test("setup is refused when the logged-in user has no mail address", () => {
  loginAs("no-at-sign");
  assert.equal(app.accountSetup.getAccountSetupDenial("TEST", "admin@acme.com"), NOT_REGISTERED);
});

test("the production setup user may set up either environment", () => {
  loginAs(TEST_ENV.VITE_PRODUCTION_SETUP_USER_EMAIL);
  assert.equal(app.accountSetup.getAccountSetupDenial("TEST", "anyone@acme.com"), null);
  assert.equal(app.accountSetup.getAccountSetupDenial("PROD", "anyone@acme.com"), null);
});

test("the test-only setup user may set up Test but not Production", () => {
  loginAs(TEST_ENV.VITE_TEST_ONLY_SETUP_USER_EMAIL);
  assert.equal(app.accountSetup.getAccountSetupDenial("TEST", "anyone@acme.com"), null);
  assert.equal(app.accountSetup.getAccountSetupDenial("PROD", "anyone@acme.com"), "This user can only set up a Test environment.");
});

test("an ordinary user may set up Test only with their own mail as the admin email", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.equal(app.accountSetup.getAccountSetupDenial("TEST", " User@acme-ABC123.XYZ789 "), null, "compared trimmed, any letter case");
  assert.equal(app.accountSetup.getAccountSetupDenial("TEST", "someone-else@acme-ABC123.XYZ789"), NOT_REGISTERED);
});

test("an ordinary user may never set up Production", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.equal(app.accountSetup.getAccountSetupDenial("PROD", "user@acme-ABC123.XYZ789"), NOT_REGISTERED);
});

test("environment labels: known ones by name, unknown ones as they are", () => {
  assert.equal(app.accountSetup.getEnvironmentLabel("TEST"), "Test");
  assert.equal(app.accountSetup.getEnvironmentLabel("PROD"), "Production");
  assert.equal(app.accountSetup.getEnvironmentLabel("STAGING"), "STAGING");
});

test("account ids may hold letters, digits, dot, dash and underscore only", () => {
  const pattern = app.accountSetup.ACCOUNT_ID_PATTERN;
  assert.ok(pattern.test("acme-ABC123"));
  assert.ok(pattern.test("customer_1.com"));
  assert.ok(!pattern.test("acme/ABC123"), "a slash would change the request path");
  assert.ok(!pattern.test("acme ABC123"));
  assert.ok(!pattern.test(""));
});

// The Shared Web Server lists the users allowed through the API gateway.
const usersDoc = (...usernames) =>
  app.xml.parseXmlDocument(`<s>${usernames.map((u) => `<users username="${u}" token="t"/>`).join("")}</s>`);

test("the gateway user is matched to the logged-in user by id or mail, in any letter case", () => {
  const doc = usersDoc("Alice@Acme.com", "bob-id");
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(doc, { mail: "alice@acme.com" }), "Alice@Acme.com");
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(doc, { id: "BOB-ID" }), "bob-id");
});

test("a gateway username ending in .<id> or .<mail> also matches", () => {
  const doc = usersDoc("prefix.alice@acme.com", "tenant.bob-id");
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(doc, { mail: "alice@acme.com" }), "prefix.alice@acme.com");
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(doc, { id: "bob-id" }), "tenant.bob-id");
});

test("an exact match wins over a suffix match listed earlier", () => {
  const doc = usersDoc("tenant.bob-id", "bob-id");
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(doc, { id: "bob-id" }), "bob-id");
});

test("no gateway user is returned when nothing matches, there are no users, or nobody is logged in", () => {
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(usersDoc("carol@acme.com"), { id: "bob-id", mail: "bob@acme.com" }), null);
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(usersDoc(), { id: "bob-id" }), null);
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(usersDoc("bob-id"), null), null);
  assert.equal(app.accountSetup.findBoomiUsernameForCurrentUser(usersDoc("bob-id"), {}), null, "a user with no id and no mail matches nobody");
});
