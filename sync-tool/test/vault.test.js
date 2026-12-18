"use strict";
const { test } = require("node:test");
const assert = require("node:assert/strict");
const crypto = require("node:crypto");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { createVault } = require("../lib/vault");
const { listProfiles } = require("../lib/launcher");

// An in-memory AWS: one account, one bucket, one key.
function fakeAws() {
  const key = crypto.randomBytes(32).toString("base64");
  const objects = new Map();
  const arg = (args, name) => args[args.indexOf(name) + 1];
  const aws = async (args) => {
    const ok = (out = "") => ({ code: 0, out, err: "" });
    if (args[0] === "sts") return ok("123456789012\n");
    if (args[0] === "ssm") return ok(`${key}\n`);
    if (args[1] === "head-bucket") return ok();
    if (args[1] === "put-object") {
      objects.set(arg(args, "--key"), fs.readFileSync(arg(args, "--body")));
      return ok();
    }
    if (args[1] === "get-object") {
      const body = objects.get(arg(args, "--key"));
      if (!body) return { code: 254, out: "", err: "NoSuchKey" };
      fs.writeFileSync(args[args.indexOf("--key") + 2], body);
      return ok();
    }
    return { code: 1, out: "", err: `unexpected ${args.join(" ")}` };
  };
  return { aws, objects };
}

function folderWith(files) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "vaulttest-"));
  for (const [name, text] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(root, name)), { recursive: true });
    fs.writeFileSync(path.join(root, name), text);
  }
  return root;
}

const read = (root, name) => fs.readFileSync(path.join(root, name), "utf8");

test("files saved on one computer load on another, sealed in between", async () => {
  const { aws, objects } = fakeAws();
  const customer = path.join(folderWith({ "acme/.env": "TOKEN=folder-secret\n" }), "acme");
  const first = folderWith({ ".env": "TOKEN=top-secret\n", ".env.acme": "TOKEN=acme-secret\n", ".env.example": "TOKEN=\n", ".env.local": "X=1\n" });
  const saved = await createVault({ root: first, folders: [customer], aws }).save();
  assert.deepEqual(saved.saved, [".env", ".env.acme", "customers/acme/.env", "customers/acme/"]);
  assert.ok(!objects.get("vault/boomi-settings.json").toString().includes("secret"));
  assert.ok(!JSON.stringify(saved).includes("top-secret"));

  const second = folderWith({ ".env.example": "TOKEN=\n" });
  const loaded = await createVault({ root: second, aws }).load();
  assert.deepEqual(loaded.written, [".env", ".env.acme"]);
  assert.deepEqual(loaded.skipped.sort(), ["customers/acme/", "customers/acme/.env"]);
  assert.equal(read(second, ".env.acme"), "TOKEN=acme-secret\n");
  if (process.platform !== "win32") assert.equal(fs.statSync(path.join(second, ".env")).mode & 0o777, 0o600);

  const there = path.join(folderWith({ "acme/readme": "" }), "acme");
  await createVault({ root: second, folders: [there], aws }).load();
  assert.equal(read(there, ".env"), "TOKEN=folder-secret\n");
});

test("a different local file is never lost, and its copies are not profiles", async () => {
  const { aws } = fakeAws();
  await createVault({ root: folderWith({ ".env": "A=vault\n" }), aws }).save();
  const root = folderWith({ ".env": "A=mine\n" });
  const vault = createVault({ root, aws });
  assert.equal((await vault.status()).rows[0].state, "differs");

  const kept = await vault.load();
  assert.deepEqual(kept.kept, [".env"]);
  assert.equal(read(root, ".env"), "A=mine\n");
  assert.equal(read(root, ".env.from-vault"), "A=vault\n");

  const replaced = await vault.load({ replace: true });
  assert.deepEqual(replaced.written, [".env"]);
  assert.equal(read(root, ".env"), "A=vault\n");
  const backup = fs.readdirSync(root).find((name) => name.startsWith(".env.bak-"));
  assert.equal(read(root, backup), "A=mine\n");

  assert.deepEqual(listProfiles(root).map((p) => p.location), [".env"]);
  assert.deepEqual((await vault.save()).saved, []);
});

test("a name in the vault cannot write outside the settings files", async () => {
  const { aws, objects } = fakeAws();
  const source = folderWith({ ".env": "A=1\n" });
  await createVault({ root: source, aws }).save();
  const doc = JSON.parse(objects.get("vault/boomi-settings.json"));
  const entry = doc.files[".env"];
  doc.files = { "../escape": entry, "server/server.js": entry, "customers/../.env": entry, ".env.example": entry };
  objects.set("vault/boomi-settings.json", Buffer.from(JSON.stringify(doc)));
  const root = folderWith({});
  const result = await createVault({ root, aws }).load({ replace: true });
  assert.deepEqual(result.written, []);
  assert.deepEqual(fs.readdirSync(root), []);
});

test("a computer without AWS sign-in is told what to do", async () => {
  const vault = createVault({ root: folderWith({}), aws: async () => ({ code: 255, out: "", err: "Unable to locate credentials" }) });
  await assert.rejects(vault.status(), /aws configure/);
});

test("customer folders come back on another computer without adding them again", async () => {
  const { aws, objects } = fakeAws();
  const parent = folderWith({
    "acme/.env": "TOKEN=folder-secret\n",
    "acme/custom-ui-app/package.json": "{}\n",
    "acme/custom-ui-app/index.css": ":root{--brand:#123}\n",
    "acme/custom-ui-app/node_modules/x/index.js": "skip\n",
    "acme/custom-ui-app/dist/app.js": "skip\n",
    "acme/custom-ui-app/.env.local": "SKIP=1\n",
    "acme/custom-messaging-api/package.json": "{}\n"
  });
  const acme = path.join(parent, "acme");
  const first = folderWith({ ".env": "A=1\n" });
  const saved = await createVault({ root: first, folders: [acme], aws }).save();
  assert.ok(saved.saved.includes("customers/acme/"));
  const sealed = objects.get("vault/boomi-settings/folders/acme.sealed").toString();
  assert.ok(sealed.startsWith("enc:v1:") && !sealed.includes("brand"));
  assert.deepEqual((await createVault({ root: first, folders: [acme], aws }).save()).saved, [], "unchanged folder is not uploaded again");

  const second = folderWith({});
  const status = await createVault({ root: second, aws }).status();
  assert.equal(status.rows.find((row) => row.rel === "customers/acme/").state, "only in vault");

  const home = fs.mkdtempSync(path.join(os.tmpdir(), "customers-"));
  const loaded = await createVault({ root: second, aws }).load({ customersDir: home });
  const made = path.join(home, "acme");
  assert.deepEqual(loaded.added, [made]);
  assert.equal(read(made, "custom-ui-app/index.css"), ":root{--brand:#123}\n");
  assert.equal(read(made, ".env"), "TOKEN=folder-secret\n");
  assert.ok(!fs.existsSync(path.join(made, "custom-ui-app/node_modules")));
  assert.ok(!fs.existsSync(path.join(made, "custom-ui-app/dist")));
  assert.ok(!fs.existsSync(path.join(made, "custom-ui-app/.env.local")));
  const profile = listProfiles(second, loaded.added).find((p) => p.kind === "folder");
  assert.deepEqual(profile.problems, []);

  // Loading again adds nothing and changes nothing.
  const again = await createVault({ root: second, folders: [made], aws }).load({ customersDir: home });
  assert.deepEqual(again.added, []);
  assert.ok(again.rows.filter((row) => row.rel.startsWith("customers/")).every((row) => row.state === "same"));
});

test("an existing non-customer folder with the same name is never overwritten", async () => {
  const { aws } = fakeAws();
  const acme = path.join(folderWith({ "acme/.env": "A=1\n", "acme/custom-ui-app/package.json": "{}", "acme/custom-messaging-api/package.json": "{}" }), "acme");
  await createVault({ root: folderWith({}), folders: [acme], aws }).save();
  const home = folderWith({ "acme/notes.txt": "mine\n" });
  await assert.rejects(createVault({ root: folderWith({}), aws }).load({ customersDir: home }), /not a customer folder/);
  assert.equal(read(home, "acme/notes.txt"), "mine\n");
});

test("theme files travel in the vault, sealed, and land in frontend/themes", async () => {
  const { aws, objects } = fakeAws();
  const first = folderWith({ ".env": "A=1\n", "frontend/themes/red.css": "/* Theme: Red */ :root{--brand-primary:#123456}\n", "frontend/themes/notes.txt": "x" });
  const saved = await createVault({ root: first, aws }).save();
  assert.ok(saved.saved.includes("frontend/themes/red.css"));
  assert.ok(!saved.saved.includes("frontend/themes/notes.txt"));
  assert.ok(!objects.get("vault/boomi-settings.json").toString().includes("123456"));
  const second = folderWith({});
  const loaded = await createVault({ root: second, aws }).load();
  assert.ok(loaded.written.includes("frontend/themes/red.css"));
  assert.equal(read(second, "frontend/themes/red.css"), "/* Theme: Red */ :root{--brand-primary:#123456}\n");
});
