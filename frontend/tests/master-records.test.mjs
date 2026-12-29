// master-records.ts: the customer account records kept as folders in the
// master Boomi account:
//   Customer Accounts / <accountId> / <ENV>-<accountId>-<stored token> / <admin email>
// The tests run the real save and find code against an in-memory folder store.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp, fakeClient, ok, queryResult, bodyOf, TEST_ENV } from "./helpers.mjs";

// Answers the master account's Folder API from a list of folders.
function folderStore(initial = []) {
  const folders = initial.map((f) => ({ ...f }));
  let nextId = 1;
  const matches = (folder, expression) => {
    if (expression.operator === "and") {
      return expression.nestedExpression.every((nested) => matches(folder, nested));
    }
    if (expression.operator === "EQUALS") {
      return String(folder[expression.property] ?? "") === expression.argument[0];
    }
    throw new Error("folderStore: unsupported operator " + expression.operator);
  };
  const respond = (send) => {
    const body = bodyOf(send);
    if (send.url.endsWith("/Folder/query")) {
      return queryResult(folders.filter((folder) => matches(folder, body.QueryFilter.expression)));
    }
    const update = send.url.match(/\/Folder\/([^/]+)$/);
    if (update && update[1] !== "query") {
      const folder = folders.find((entry) => entry.id === decodeURIComponent(update[1]));
      if (!folder) throw new Error("folderStore: no folder " + update[1]);
      Object.assign(folder, { name: body.name, parentId: body.parentId ?? folder.parentId });
      return ok(folder);
    }
    if (send.url.endsWith("/Folder")) {
      const created = { id: "new-" + nextId++, name: body.name, parentId: body.parentId };
      folders.push(created);
      return ok(created);
    }
    throw new Error("folderStore: unexpected request " + send.url);
  };
  return { folders, respond };
}

let app;
let client;
let store;

function start(initialFolders) {
  app = loadApp();
  store = folderStore(initialFolders);
  client = fakeClient(store.respond);
  app.boomiApi.setMessagingClient(client);
  app.state.currentUser = { mail: "user@acme-ABC123.XYZ789" };
}

beforeEach(() => start([]));

const RECORD = (tokenFolderName, extra = []) => [
  { id: "root", name: "Customer Accounts", parentId: "" },
  { id: "acct", name: "acme-ABC123", parentId: "root" },
  { id: "rec", name: tokenFolderName, parentId: "acct" },
  { id: "mail", name: "admin@acme.com", parentId: "rec" },
  ...extra
];

test("every master request goes to the master account with the master login", async () => {
  await app.masterRecords.findMasterAccountRecord();
  const send = client.sent[0];
  assert.equal(send.url, `https://api.boomi.com/api/rest/v1/${TEST_ENV.VITE_BOOMI_MASTER_ACCOUNT_ID}/Folder/query`);
  assert.equal(send.method, "POST");
  assert.equal(
    atob(send.headers.Authorization.replace(/^Basic /, "")),
    `${TEST_ENV.VITE_BOOMI_MASTER_USER_EMAIL}:${TEST_ENV.VITE_BOOMI_MASTER_API_TOKEN}`
  );
});

test("folder names start with the environment and the account id", () => {
  assert.equal(app.masterRecords.getMasterFolderPrefix("TEST"), "TEST-acme-ABC123-");
  assert.equal(app.masterRecords.getMasterFolderPrefix(), "acme-ABC123-", "records saved before environments existed");
});

test("no record at all: nothing found, and the search stops early", async () => {
  assert.equal(await app.masterRecords.findMasterAccountRecord(), null);
  assert.equal(client.sent.length, 1, "without the root folder there is nothing more to ask");
});

test("a record with a plain token is found", async () => {
  start(RECORD("TEST-acme-ABC123-plain-token-1"));
  assert.deepEqual(await app.masterRecords.findMasterAccountRecord(), { folderId: "rec", apiToken: "plain-token-1", adminEmail: "admin@acme.com" });
});

test("a record with an encrypted token is found and decrypted", async () => {
  const stored = await loadApp().recordCrypto.encryptToken("secret-token-1", TEST_ENV.VITE_RECORD_ENCRYPTION_KEY);
  start(RECORD(`TEST-acme-ABC123-${stored}`));
  const record = await app.masterRecords.findMasterAccountRecord();
  assert.equal(record.apiToken, "secret-token-1");
  assert.equal(record.adminEmail, "admin@acme.com");
});

test("a token saved with another encryption key counts as no record", async () => {
  // So the setup form asks for the token again, instead of logging in with ciphertext.
  const stored = await loadApp().recordCrypto.encryptToken("secret-token-1", "some-other-key");
  start(RECORD(`TEST-acme-ABC123-${stored}`));
  assert.equal(await app.masterRecords.findMasterAccountRecord(), null);
  assert.ok(app.logs.some((entry) => entry[2] && entry[2].stage === "account-setup.master_record_undecryptable"));
});

test("a record with no admin email folder counts as no record", async () => {
  start(RECORD("TEST-acme-ABC123-plain-token-1").filter((folder) => folder.id !== "mail"));
  assert.equal(await app.masterRecords.findMasterAccountRecord(), null);
});

test("a folder that is only the prefix, with no token after it, is not a record", async () => {
  start(RECORD("TEST-acme-ABC123-"));
  assert.equal(await app.masterRecords.findMasterAccountRecord(), null);
});

test("with records for both environments, Test is preferred; asking for one gets that one", async () => {
  start(
    RECORD("PROD-acme-ABC123-prod-token", [
      { id: "rec-test", name: "TEST-acme-ABC123-test-token", parentId: "acct" },
      { id: "mail-test", name: "tester@acme.com", parentId: "rec-test" }
    ])
  );
  assert.equal((await app.masterRecords.findMasterAccountRecord()).apiToken, "test-token");
  assert.equal((await app.masterRecords.findMasterAccountRecord("PROD")).apiToken, "prod-token");
  assert.equal((await app.masterRecords.findMasterAccountRecord("TEST")).adminEmail, "tester@acme.com");
});

test("an old record without an environment prefix is still found, but not when one environment is asked for", async () => {
  start(RECORD("acme-ABC123-old-token"));
  assert.equal((await app.masterRecords.findMasterAccountRecord()).apiToken, "old-token");
  assert.equal(await app.masterRecords.findMasterAccountRecord("PROD"), null);
});

test("another account's record is never returned", async () => {
  start(RECORD("TEST-acme-ABC123-plain-token-1"));
  app.state.currentUser = { mail: "user@other-ZZZ999.XYZ789" };
  assert.equal(await app.masterRecords.findMasterAccountRecord(), null);
});

test("saving a record creates the four folders, with the token encrypted", async () => {
  await app.masterRecords.saveMasterAccountRecord("secret-token-1", "BOOMI_TOKEN.admin@acme.com", "TEST");
  const names = store.folders.map((folder) => folder.name);
  assert.equal(names.length, 4);
  assert.equal(names[0], "Customer Accounts");
  assert.equal(names[1], "acme-ABC123");
  assert.match(names[2], /^TEST-acme-ABC123-enc\.[A-Za-z0-9_-]+$/);
  assert.equal(names[3], "admin@acme.com", "the BOOMI_TOKEN. prefix is not stored");
  assert.ok(!names.join(" ").includes("secret-token-1"), "the token is never written in the clear");
  // each folder sits inside the one before it
  assert.equal(store.folders[1].parentId, store.folders[0].id);
  assert.equal(store.folders[2].parentId, store.folders[1].id);
  assert.equal(store.folders[3].parentId, store.folders[2].id);
});

test("a saved record can be found again", async () => {
  await app.masterRecords.saveMasterAccountRecord("secret-token-1", "admin@acme.com", "PROD");
  const record = await app.masterRecords.findMasterAccountRecord("PROD");
  assert.equal(record.apiToken, "secret-token-1");
  assert.equal(record.adminEmail, "admin@acme.com");
});

test("saving the same record twice creates nothing new", async () => {
  await app.masterRecords.saveMasterAccountRecord("secret-token-1", "admin@acme.com", "TEST");
  await app.masterRecords.saveMasterAccountRecord("secret-token-1", "admin@acme.com", "TEST");
  assert.equal(store.folders.length, 4);
});

test("saveMasterAccountRecordIfMissing leaves an existing record alone", async () => {
  start(RECORD("TEST-acme-ABC123-plain-token-1"));
  await app.masterRecords.saveMasterAccountRecordIfMissing("another-token", "someone@acme.com", "TEST");
  assert.equal(store.folders.length, 4, "nothing was added");
});

test("saveMasterAccountRecordIfMissing saves when there is none", async () => {
  await app.masterRecords.saveMasterAccountRecordIfMissing("secret-token-1", "admin@acme.com", "TEST");
  assert.equal((await app.masterRecords.findMasterAccountRecord("TEST")).apiToken, "secret-token-1");
});

test("saveMasterAccountRecordIfMissing logs a failure instead of throwing", async () => {
  app.boomiApi.setMessagingClient(fakeClient(() => ({ status: 200, body: { statusCode: 500, body: "Boomi is down" } })));
  await app.masterRecords.saveMasterAccountRecordIfMissing("secret-token-1", "admin@acme.com", "TEST");
  assert.ok(app.logs.some((entry) => entry[2] && entry[2].stage === "account-setup.master_record_failed"));
});

test("a folder Boomi marks as deleted is not reused", async () => {
  start([{ id: "old-root", name: "Customer Accounts", parentId: "", deleted: true }]);
  await app.masterRecords.saveMasterAccountRecord("secret-token-1", "admin@acme.com", "TEST");
  const liveRoots = store.folders.filter((folder) => folder.name === "Customer Accounts" && !folder.deleted);
  assert.equal(liveRoots.length, 1, "a new root was created beside the deleted one");
});

test("listMasterAccounts lists the accounts under the root, sorted by name", async () => {
  start([
    { id: "root", name: "Customer Accounts", parentId: "" },
    { id: "b", name: "zeta-ACC", parentId: "root" },
    { id: "a", name: "alpha-ACC", parentId: "root" },
    { id: "x", name: "not-an-account", parentId: "elsewhere" }
  ]);
  assert.deepEqual(await app.masterRecords.listMasterAccounts(), [
    { id: "a", name: "alpha-ACC" },
    { id: "b", name: "zeta-ACC" }
  ]);
});

test("listMasterAccounts gives an empty list when the root folder does not exist", async () => {
  assert.deepEqual(await app.masterRecords.listMasterAccounts(), []);
});

test("a refused master login is reported, not read as 'no record'", async () => {
  app.boomiApi.setMessagingClient(fakeClient(() => ok("<UserMessage><Data>Authentication failed.</Data></UserMessage>")));
  await assert.rejects(app.masterRecords.findMasterAccountRecord(), /Could not look up the setup records in the master account: Authentication failed\./);
});

test("a new environment with a new token updates the saved record instead of adding a second one", async () => {
  // The old environment was deleted; its record still holds the old token.
  start(RECORD("TEST-acme-ABC123-old-token"));
  await app.masterRecords.updateMasterAccountToken("new-token", "BOOMI_TOKEN.admin@acme.com", ["TEST"]);
  const records = store.folders.filter((folder) => folder.parentId === "acct" && folder.name.startsWith("TEST-"));
  assert.equal(records.length, 1, "still one Test record");
  const found = await app.masterRecords.findMasterAccountRecord("TEST");
  assert.equal(found.apiToken, "new-token");
  assert.equal(found.adminEmail, "admin@acme.com");
});
