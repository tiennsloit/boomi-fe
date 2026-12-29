// shared-web-server-users.ts: the users of a runtime's Shared Web Server.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const { sharedWebServerUsers } = loadApp();

test("users saved in the master account but missing on the runtime are not available", () => {
  const saved = ["acme-AB12CD.OLD111", "user1@acme-AB12CD.OLD111", "user1@acme-AB12CD.NEW222"];
  const runtime = ["acme-AB12CD.NEW222", "User1@acme-AB12CD.NEW222"];
  assert.deepEqual(sharedWebServerUsers.usersNotOnRuntime(saved, runtime), ["acme-AB12CD.OLD111", "user1@acme-AB12CD.OLD111"]);
});

test("nothing is unavailable when every saved user is on the runtime", () => {
  assert.deepEqual(sharedWebServerUsers.usersNotOnRuntime(["a@x.Y"], ["a@x.Y", "b@x.Y"]), []);
  assert.deepEqual(sharedWebServerUsers.usersNotOnRuntime([], ["a@x.Y"]), []);
});

test("a user saved twice is listed once", () => {
  assert.deepEqual(sharedWebServerUsers.usersNotOnRuntime(["old@x.Y", "old@x.Y", ""], []), ["old@x.Y"]);
});
