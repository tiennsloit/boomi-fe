// record-crypto.ts: the customer API token kept in a master record folder name.
// A bug here makes every saved customer account unreadable, so the format and
// the round trip are pinned down.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const { recordCrypto } = loadApp();
const { encryptToken, decryptToken, isEncryptedToken, ENCRYPTED_TOKEN_PREFIX } = recordCrypto;

test("a token survives encrypt then decrypt", async () => {
  const stored = await encryptToken("0a1b2c3d-token", "secret-1");
  assert.equal(await decryptToken(stored, "secret-1"), "0a1b2c3d-token");
});

test("the stored form starts with the prefix and uses only folder-name-safe characters", async () => {
  const stored = await encryptToken("0a1b2c3d-token", "secret-1");
  assert.equal(ENCRYPTED_TOKEN_PREFIX, "enc.");
  assert.ok(stored.startsWith("enc."));
  assert.match(stored.slice(4), /^[A-Za-z0-9_-]+$/, "base64url without padding");
  assert.ok(!stored.includes("0a1b2c3d-token"), "the token itself is not readable in the stored form");
});

test("the same token and key always give the same stored form", async () => {
  // ensureMasterFolder() finds an existing record by folder name: a different
  // result each time would create a duplicate folder on every retry.
  assert.equal(await encryptToken("same-token", "secret-1"), await encryptToken("same-token", "secret-1"));
});

test("different tokens, or different keys, give different stored forms", async () => {
  const base = await encryptToken("token-a", "secret-1");
  assert.notEqual(base, await encryptToken("token-b", "secret-1"));
  assert.notEqual(base, await encryptToken("token-a", "secret-2"));
});

test("each token gets its own IV", async () => {
  // AES-GCM must never use one IV for two different messages under one key.
  // The stored form is base64url(iv + ciphertext + tag); the IV is the first 12 bytes.
  const ivOf = (stored) => Buffer.from(stored.slice(4), "base64url").subarray(0, 12).toString("hex");
  const ivs = new Set();
  for (const token of ["token-a", "token-b", "token-c", "another-token-entirely"]) {
    ivs.add(ivOf(await encryptToken(token, "secret-1")));
  }
  assert.equal(ivs.size, 4);
});

test("decrypting with another key fails instead of returning garbage", async () => {
  const stored = await encryptToken("token-a", "secret-1");
  await assert.rejects(decryptToken(stored, "secret-2"));
});

test("a stored form that was altered is rejected", async () => {
  const stored = await encryptToken("token-a", "secret-1");
  const last = stored.slice(-1);
  const altered = stored.slice(0, -1) + (last === "A" ? "B" : "A");
  await assert.rejects(decryptToken(altered, "secret-1"));
});

test("an empty key is refused with a message that names the variable", async () => {
  await assert.rejects(encryptToken("token-a", ""), /VITE_RECORD_ENCRYPTION_KEY is not set/);
  await assert.rejects(decryptToken("enc.AAAA", ""), /VITE_RECORD_ENCRYPTION_KEY is not set/);
});

test("isEncryptedToken tells stored tokens from plain ones", async () => {
  assert.equal(isEncryptedToken(await encryptToken("token-a", "secret-1")), true);
  assert.equal(isEncryptedToken("0a1b2c3d-plain-token"), false);
  assert.equal(isEncryptedToken(""), false);
});

test("tokens with non-ASCII characters and long tokens round-trip", async () => {
  for (const token of ["tökén-ß-日本", "x".repeat(500)]) {
    assert.equal(await decryptToken(await encryptToken(token, "secret-1"), "secret-1"), token);
  }
});
