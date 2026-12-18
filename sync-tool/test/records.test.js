"use strict";
const { test } = require("node:test");
const assert = require("node:assert/strict");
const path = require("node:path");
const { pathToFileURL } = require("node:url");
const { readSavedTokens, accountIdFrom } = require("../lib/records");

const env = {
  VITE_BOOMI_MASTER_ACCOUNT_ID: "master-AAAAAA",
  VITE_BOOMI_MASTER_USER_EMAIL: "BOOMI_TOKEN.admin@example.test",
  VITE_BOOMI_MASTER_API_TOKEN: "master-token",
  BOOMI_VALIDATE_USER_ID: "user1@acme-BBBBBB.CCCCCC",
  VITE_RECORD_ENCRYPTION_KEY: "record-secret"
};

// A master account holding the given folders: [id, parentId, name].
function fakeMaster(folders, calls) {
  return async (url, options) => {
    calls.push(url);
    const { expression } = JSON.parse(options.body).QueryFilter;
    const terms = expression.nestedExpression || [expression];
    const result = folders
      .filter(([id, parentId, name]) => terms.every((t) => ({ parentId, name })[t.property] === t.argument[0]))
      .map(([id, parentId, name]) => ({ id, parentId, name }));
    return new Response(JSON.stringify({ numberOfResults: result.length, result }));
  };
}

test("the account comes from the signed-in user, as in the UI", () => {
  assert.equal(accountIdFrom("user1@acme-BBBBBB.CCCCCC"), "acme-BBBBBB");
  assert.equal(accountIdFrom("acme-BBBBBB.CCCCCC"), "acme-BBBBBB");
});

test("shows the raw token of records encrypted by the UI's own code", async () => {
  const ui = await import(pathToFileURL(path.resolve(__dirname, "..", "..", "frontend", "record-crypto.ts")).href);
  const sealed = await ui.encryptToken("aaaa1111-test-token", env.VITE_RECORD_ENCRYPTION_KEY);
  const calls = [];
  const fetchImpl = fakeMaster(
    [
      ["root", "", "Customer Accounts"],
      ["acc", "root", "acme-BBBBBB"],
      ["old", "acc", "acme-BBBBBB-plain-old-token"],
      ["rec", "acc", `TEST-acme-BBBBBB-${sealed}`],
      ["m1", "rec", "owner@example.test"],
      ["m2", "old", "owner@example.test"]
    ],
    calls
  );
  const result = await readSavedTokens({ env, fetchImpl });
  assert.deepEqual(
    result.records.map((r) => [r.environment, r.token, r.encrypted, Boolean(r.usedAtStart)]),
    [["Test", "aaaa1111-test-token", true, true], ["Older record", "plain-old-token", false, false]]
  );
  assert.ok(calls.every((url) => url.endsWith("/master-AAAAAA/Folder/query")), "only reads folders");

  const wrongKey = await readSavedTokens({ env: { ...env, VITE_RECORD_ENCRYPTION_KEY: "other" }, fetchImpl });
  assert.match(wrongKey.records[0].problem, /Cannot be decrypted/);
  assert.equal(wrongKey.records[0].token, "");
});

test("a refused master token is reported", async () => {
  const fetchImpl = async () => new Response(JSON.stringify({ message: "Authentication failed." }), { status: 401 });
  await assert.rejects(readSavedTokens({ env, fetchImpl }), /401: Authentication failed/);
});
