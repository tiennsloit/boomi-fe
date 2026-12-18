"use strict";
// Reads the saved setup records of one customer account out of the master
// account and decrypts their tokens, so the owner of the settings file can see
// which token the app is really using. Read-only: it only queries folders.
//
// Layout (written by the UI, frontend/index.ts):
//   Customer Accounts / <accountId> / <TEST|PROD>-<accountId>-<token> / <admin email>
// <token> is "enc.<base64url(iv + ciphertext + tag)>" (frontend/record-crypto.ts),
// or the plain token in older records ("<accountId>-<token>" is older still).

const crypto = require("node:crypto");

const API_ROOT = "https://api.boomi.com/api/rest/v1";
const ROOT_FOLDER = "Customer Accounts";
const ENCRYPTED = "enc.";
const KINDS = [
  { prefix: "TEST-", label: "Test" },
  { prefix: "PROD-", label: "Production" },
  { prefix: "", label: "Older record" }
];

// The same rule the UI uses to get the account from the signed-in user.
function accountIdFrom(userId) {
  const mail = String(userId || "");
  if (!mail.includes("@")) {
    return mail.split(".")[0] || "";
  }
  return (mail.split("@")[1] || "").replace(/\.[A-Z0-9]{6}$/, "");
}

function decryptToken(value, secret) {
  if (!secret) {
    throw new Error("VITE_RECORD_ENCRYPTION_KEY is not set.");
  }
  const key = crypto.createHash("sha256").update(`enc:${secret}`).digest();
  const packed = Buffer.from(value.slice(ENCRYPTED.length), "base64url");
  const decipher = crypto.createDecipheriv("aes-256-gcm", key, packed.subarray(0, 12));
  decipher.setAuthTag(packed.subarray(packed.length - 16));
  return Buffer.concat([decipher.update(packed.subarray(12, packed.length - 16)), decipher.final()]).toString("utf8");
}

async function readSavedTokens({ env, accountId, fetchImpl = fetch }) {
  const master = env.VITE_BOOMI_MASTER_ACCOUNT_ID;
  const user = env.VITE_BOOMI_MASTER_USER_EMAIL;
  const token = env.VITE_BOOMI_MASTER_API_TOKEN;
  if (!master || !user || !token) {
    throw new Error("The settings file needs the master account id, user and API token.");
  }
  const wanted = String(accountId || accountIdFrom(env.BOOMI_VALIDATE_USER_ID)).trim();
  if (!/^[A-Za-z0-9._-]+$/.test(wanted)) {
    throw new Error("Enter the customer's account id (letters, digits, '.', '-' and '_').");
  }
  const authorization = `Basic ${Buffer.from(`${user}:${token}`).toString("base64")}`;

  async function post(path, body, contentType) {
    const response = await fetchImpl(`${API_ROOT}/${encodeURIComponent(master)}/${path}`, {
      method: "POST",
      headers: { Authorization: authorization, "Content-Type": contentType, Accept: "application/json" },
      body
    });
    const text = await response.text();
    let data = null;
    try {
      data = JSON.parse(text);
    } catch {
      // not JSON: an error page
    }
    if (!response.ok || !data) {
      const why = (data && data.message) || text.replace(/<[^>]*>/g, " ").replace(/\s+/g, " ").trim().slice(0, 200) || "no answer";
      throw new Error(`The master account ${master} answered ${response.status}: ${why}`);
    }
    return data;
  }

  async function folders(...conditions) {
    const terms = conditions.map(([property, value]) => ({ operator: "EQUALS", property, argument: [value] }));
    const expression = terms.length === 1 ? terms[0] : { operator: "and", nestedExpression: terms };
    let page = await post("Folder/query", JSON.stringify({ QueryFilter: { expression } }), "application/json");
    const found = [...(page.result || [])];
    while (page.queryToken) {
      page = await post("Folder/queryMore", page.queryToken, "text/plain");
      found.push(...(page.result || []));
    }
    return found.filter((folder) => folder.deleted !== true);
  }

  const [root] = await folders(["name", ROOT_FOLDER]);
  const [account] = root ? await folders(["name", wanted], ["parentId", root.id]) : [];
  if (!account) {
    return { master, accountId: wanted, records: [] };
  }
  const children = await folders(["parentId", account.id]);
  const records = [];
  for (const kind of KINDS) {
    const prefix = `${kind.prefix}${wanted}-`;
    for (const folder of children.filter((item) => item.name.startsWith(prefix) && item.name.length > prefix.length)) {
      const [email] = await folders(["parentId", folder.id]);
      const stored = folder.name.slice(prefix.length);
      const record = { environment: kind.label, adminEmail: email ? email.name : "", encrypted: stored.startsWith(ENCRYPTED), token: "", problem: "" };
      try {
        record.token = record.encrypted ? decryptToken(stored, env.VITE_RECORD_ENCRYPTION_KEY) : stored;
      } catch {
        record.problem = "Cannot be decrypted with this file's VITE_RECORD_ENCRYPTION_KEY.";
      }
      if (!email) {
        record.problem = "No admin email folder inside; the app ignores this record.";
      }
      records.push(record);
    }
  }
  // The app signs in with the first kind found, if that record is usable.
  if (records.length && !records[0].problem) {
    records[0].usedAtStart = true;
  }
  return { master, accountId: wanted, records };
}

module.exports = { readSavedTokens, accountIdFrom, decryptToken };
