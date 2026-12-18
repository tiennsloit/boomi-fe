"use strict";
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { parseEnv } = require("node:util");
const { accountFile, accountForm, resolveAccount, writeAccount, updateAccount, checkMaster } = require("../lib/account");
const { listProfiles } = require("../lib/launcher");

const EXAMPLE = fs.readFileSync(path.join(__dirname, "..", "..", ".env.example"), "utf8");

function project(files = {}) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "account-"));
  for (const [name, text] of Object.entries({ ".env.example": EXAMPLE, ...files })) {
    fs.writeFileSync(path.join(root, name), text);
  }
  return root;
}

const typed = {
  VITE_BOOMI_MASTER_ACCOUNT_ID: "newco-AB12CD",
  VITE_BOOMI_MASTER_USER_EMAIL: "me@newco.example",
  VITE_BOOMI_MASTER_API_TOKEN: "tok-123",
  VITE_RECORD_ENCRYPTION_KEY: "key-abc",
  BOOMI_VALIDATE_USER_ID: "admin@newco-AB12CD.ABC123"
};

test("profile names map to root settings files", () => {
  assert.equal(accountFile(""), ".env");
  assert.equal(accountFile("Default"), ".env");
  assert.equal(accountFile("acme"), ".env.acme");
  assert.throws(() => accountFile("../x"));
  assert.throws(() => accountFile("example"));
});

test("a saved file has every setting .env.example asks for, so the profile can start", () => {
  const root = project();
  writeAccount(root, ".env", typed);
  const env = parseEnv(fs.readFileSync(path.join(root, ".env"), "utf8"));
  assert.equal(env.VITE_BOOMI_MASTER_USER_EMAIL, "BOOMI_TOKEN.me@newco.example");
  assert.equal(env.BOOMI_MASTER_API_TOKEN, "tok-123");
  assert.equal(env.WEB_DEV_PORT, "5180");
  assert.equal(env.VITE_MESSAGING_API, "http://localhost:5002/message");
  const [profile] = listProfiles(root);
  assert.deepEqual(profile.problems, []);
  assert.equal(profile.account, "newco-AB12CD");
  assert.equal(profile.customerAccount, "newco-AB12CD");
});

test("changing a file keeps the old one as a backup that is not listed, and blank secrets keep their value", () => {
  const root = project();
  writeAccount(root, ".env", typed, { now: 1 });
  const { backup } = writeAccount(root, ".env", { ...typed, VITE_BOOMI_MASTER_API_TOKEN: "", VITE_BOOMI_MASTER_ACCOUNT_ID: "other-XY12ZZ" }, { now: 2 });
  assert.equal(backup, ".env.bak-2");
  const env = parseEnv(fs.readFileSync(path.join(root, ".env"), "utf8"));
  assert.equal(env.VITE_BOOMI_MASTER_API_TOKEN, "tok-123");
  assert.equal(env.VITE_BOOMI_MASTER_ACCOUNT_ID, "other-XY12ZZ");
  assert.deepEqual(listProfiles(root).map((p) => p.location), [".env"]);
});

test("the form never returns a saved secret", () => {
  const root = project();
  writeAccount(root, ".env", typed);
  const form = accountForm(root, ".env");
  assert.ok(!JSON.stringify(form).includes("tok-123"));
  assert.ok(!JSON.stringify(form).includes("key-abc"));
  assert.ok(form.secretsSet.includes("VITE_BOOMI_MASTER_API_TOKEN"));
  assert.equal(form.values.VITE_BOOMI_MASTER_USER_EMAIL, "me@newco.example");
});

test("missing or malformed values are named, and nothing is written", () => {
  const { problems } = resolveAccount({ ...typed, BOOMI_VALIDATE_USER_ID: "newco-AB12CD", VITE_BOOMI_MASTER_API_TOKEN: "", WEB_DEV_PORT: "5002" });
  assert.ok(problems.some((p) => p.startsWith("Device login user")));
  assert.ok(problems.some((p) => p.startsWith("Platform API token")));
  assert.ok(problems.some((p) => p.includes("ports must differ")));
  const root = project();
  assert.throws(() => writeAccount(root, ".env", {}));
  assert.ok(!fs.existsSync(path.join(root, ".env")));
});

test("checkMaster reports Boomi's reason, never the token", async () => {
  const refused = await checkMaster(resolveAccount(typed).values, async () => ({
    ok: false,
    status: 403,
    text: async () => "<UserMessage><Data>User me failed authentication or authorization.</Data></UserMessage>"
  }));
  assert.equal(refused.ok, false);
  assert.match(refused.message, /HTTP 403.*failed authentication/);
  let sent;
  const fine = await checkMaster(resolveAccount(typed).values, async (url, options) => {
    sent = { url, options };
    return { ok: true, status: 200, text: async () => JSON.stringify({ name: "NewCo", status: "active" }) };
  });
  assert.equal(fine.ok, true);
  assert.match(fine.message, /NewCo/);
  assert.equal(sent.url, "https://api.boomi.com/api/rest/v1/newco-AB12CD/Account/newco-AB12CD");
  assert.equal(Buffer.from(sent.options.headers.Authorization.slice(6), "base64").toString(), "BOOMI_TOKEN.me@newco.example:tok-123");
});

test("the theme is saved per settings file, other lines stay, and generic means no setting", () => {
  const { setTheme } = require("../lib/account");
  const root = project();
  writeAccount(root, ".env.acme", typed);
  const file = path.join(root, ".env.acme");
  const before = fs.readFileSync(file, "utf8");
  const themes = [{ id: "generic" }, { id: "red" }];
  setTheme(file, "red", themes);
  assert.equal(parseEnv(fs.readFileSync(file, "utf8")).VITE_UI_THEME, "red");
  assert.equal(listProfiles(root).find((p) => p.location === ".env.acme").theme, "red");
  setTheme(file, "red", themes);
  assert.equal(fs.readFileSync(file, "utf8").match(/VITE_UI_THEME/g).length, 1);
  setTheme(file, "generic", themes);
  assert.equal(fs.readFileSync(file, "utf8"), before.replace(/\n+$/, "\n"));
  assert.equal(listProfiles(root).find((p) => p.location === ".env.acme").theme, "generic");
  assert.throws(() => setTheme(file, "purple", themes), /Unknown theme/);
});

test("changing the account keeps the chosen theme and hand-added settings", () => {
  const { setTheme } = require("../lib/account");
  const root = project();
  writeAccount(root, ".env", typed, { now: 1 });
  setTheme(path.join(root, ".env"), "red", [{ id: "red" }]);
  fs.appendFileSync(path.join(root, ".env"), "MY_EXTRA=keep me\n");
  writeAccount(root, ".env", { ...typed, VITE_BOOMI_MASTER_ACCOUNT_ID: "other-XY12ZZ" }, { now: 2 });
  const env = parseEnv(fs.readFileSync(path.join(root, ".env"), "utf8"));
  assert.equal(env.VITE_UI_THEME, "red");
  assert.equal(env.MY_EXTRA, "keep me");
  assert.equal(env.VITE_BOOMI_MASTER_ACCOUNT_ID, "other-XY12ZZ");
});

test("themes are the files in frontend/themes, named by their own comment", () => {
  const { listThemes } = require("../lib/themes");
  const root = project();
  assert.deepEqual(listThemes(root).map((t) => t.id), ["generic"]);
  fs.mkdirSync(path.join(root, "frontend", "themes"), { recursive: true });
  fs.writeFileSync(path.join(root, "frontend", "themes", "red.css"), "/* Theme: Red (Acme) */\n:root{}\n");
  fs.writeFileSync(path.join(root, "frontend", "themes", "teal.css"), ":root{}\n");
  fs.writeFileSync(path.join(root, "frontend", "themes", "Bad Name.css"), "");
  assert.deepEqual(listThemes(root), [
    { id: "generic", label: "Generic (blue)" },
    { id: "red", label: "Red (Acme)" },
    { id: "teal", label: "Teal" }
  ]);
});

test("a customer folder's .env gets a new token in place, and its backup stays outside the folder", () => {
  const folder = path.join(project(), "acme");
  const backupDir = path.join(project(), "backups");
  fs.mkdirSync(folder);
  const file = path.join(folder, ".env");
  const original = [
    "# Acme settings",
    "BOOMI_VALIDATE_USER_ID=admin@newco-AB12CD.ABC123",
    "BOOMI_MASTER_API_TOKEN=older",
    "VITE_BOOMI_MASTER_ACCOUNT_ID=newco-AB12CD",
    "VITE_BOOMI_MASTER_USER_EMAIL=BOOMI_TOKEN.me@newco.example",
    "VITE_BOOMI_MASTER_API_TOKEN=old-token",
    "",
    "# Key",
    "VITE_RECORD_ENCRYPTION_KEY=key-abc",
    "MY_EXTRA=1",
    ""
  ].join("\n");
  fs.writeFileSync(file, original);
  const form = accountForm(project(), file);
  assert.ok(!JSON.stringify(form).includes("old-token"));

  const { changed, backup } = updateAccount(file, { ...form.values, VITE_BOOMI_MASTER_API_TOKEN: "new-token" }, { backupDir, now: 5 });
  assert.deepEqual(changed.sort(), ["BOOMI_MASTER_API_TOKEN", "VITE_BOOMI_MASTER_API_TOKEN"]);
  assert.equal(fs.readFileSync(file, "utf8"), original.replace("=older", "=new-token").replace("=old-token", "=new-token"));
  assert.deepEqual(fs.readdirSync(folder), [".env"]);
  assert.equal(fs.readFileSync(backup, "utf8"), original);

  assert.deepEqual(updateAccount(file, form.values, { backupDir, now: 6 }), { changed: [], backup: "" });
  assert.throws(() => updateAccount(file, { ...form.values, BOOMI_VALIDATE_USER_ID: "bad" }, { backupDir }), /Device login user/);
});
