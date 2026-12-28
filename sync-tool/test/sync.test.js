"use strict";
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { execFileSync } = require("node:child_process");

const { DEFAULT_MAP, validateMap } = require("../lib/config");
const sync = require("../lib/sync");
const { APPLY_PS1, APPLY_CMD } = require("../lib/applier");

const SECRET = "super-secret-value-123";

function tmp() {
  return fs.mkdtempSync(path.join(os.tmpdir(), "sync-tool-"));
}
function write(root, rel, text) {
  const file = path.join(root, rel);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, text);
}

const MAP = {
  ...DEFAULT_MAP,
  files: [
    { from: "frontend/index.ts", to: "ui/src/index.ts" },
    { from: "frontend/constants.ts", to: "ui/src/constants.ts" }
  ],
  buildScript: "ui/build-bundle.mjs"
};

function fixture() {
  const source = tmp();
  const target = tmp();
  write(source, "frontend/index.ts", "a\nb\nc\n");
  write(
    source,
    "frontend/constants.ts",
    'export const A = requireEnv("VITE_ACCOUNT");\nexport const B = readEnv("VITE_SETUP_EMAIL");\nexport const C = readEnv("VITE_MESSAGING_API");\n'
  );
  return { source, target };
}

test("compare: identical, eol-only, different and missing", () => {
  const { source, target } = fixture();
  write(target, "ui/src/index.ts", "a\r\nb\r\nc\r\n"); // same but CRLF
  let rows = sync.compare(source, target, MAP);
  assert.equal(rows[0].status, "eol-only");
  assert.equal(rows[1].status, "missing-in-target");

  write(target, "ui/src/index.ts", "a\nb\nOLD\n");
  write(target, "ui/src/constants.ts", fs.readFileSync(path.join(source, "frontend/constants.ts")));
  rows = sync.compare(source, target, MAP);
  assert.equal(rows[0].status, "different");
  assert.deepEqual([rows[0].added, rows[0].removed], [1, 1]); // "c" new vs "OLD" old
  assert.equal(rows[1].status, "identical");
  assert.deepEqual(rows.filter(sync.needsSync).map((r) => r.to), ["ui/src/index.ts"]);
});

test("checkTarget reports setting names only, never values", () => {
  const { source, target } = fixture();
  write(target, ".env", `VITE_ACCOUNT=${SECRET}\nVITE_SETUP_EMAIL=${SECRET}\n`);
  write(target, "ui/build-bundle.mjs", 'const PRODUCTION_ENV_KEYS = [\n  "VITE_ACCOUNT"\n];\n');
  const result = sync.checkTarget(source, target, MAP);
  assert.ok(!JSON.stringify(result).includes(SECRET));
  assert.equal(result.problems.length, 1);
  assert.match(result.problems[0], /VITE_SETUP_EMAIL.*PRODUCTION_ENV_KEYS/);
  const messaging = result.keys.find((k) => k.key === "VITE_MESSAGING_API");
  assert.equal(messaging.production, false); // dev-only keys are never expected in the bundle
});

test("checkTarget flags a missing required setting and a missing env file", () => {
  const { source, target } = fixture();
  assert.match(sync.checkTarget(source, target, MAP).problems[0], /No \.env found/);
  write(target, ".env", "VITE_ACCOUNT=\n");
  const result = sync.checkTarget(source, target, MAP);
  assert.ok(result.problems.some((p) => /VITE_ACCOUNT is required but is empty/.test(p)));
});

test("a map may not point at env files, node_modules, or outside the folder", () => {
  const bad = (to) => validateMap({ files: [{ from: "frontend/index.ts", to }] });
  assert.ok(bad(".env").length);
  assert.ok(bad("ui/.env.production").length);
  assert.ok(bad("node_modules/x.js").length);
  assert.ok(bad("../outside.ts").length);
  assert.ok(bad("C:\\abs.ts").length);
  assert.equal(validateMap(DEFAULT_MAP).length, 0);
});

test("the customer's theme and platform settings are protected from syncing", () => {
  const bad = (to) => validateMap({ files: [{ from: "frontend/styles.css", to }] });
  assert.ok(bad("ui/src/custom-ui/index.css").length);
  assert.ok(bad("ui/src/custom-ui/index.html").length);
  assert.ok(bad("ui/public/vendor/theme.min.css").length);
  assert.ok(bad("ui/settings/screen.json").length);
  // the sources of the default map are logic only, never theme files
  assert.ok(DEFAULT_MAP.files.every((f) => !/\.css$|index\.html?$/i.test(f.to)));
  assert.throws(
    () => sync.exportBundle(tmp(), { ...DEFAULT_MAP, files: [] }, tmp(), { rows: [{ from: "frontend/styles.css", to: "ui/index.css", status: "different" }] }),
    /customer's own theme/
  );
});

test("exportBundle writes files, a matching manifest, the Windows applier and a valid zip", () => {
  const { source, target } = fixture();
  write(target, "ui/src/index.ts", "old\n");
  const rows = sync.compare(source, target, MAP);
  const out = tmp();
  const { bundleDir, zipPath, manifest } = sync.exportBundle(source, MAP, out, { rows });

  assert.equal(manifest.files.length, 2);
  for (const file of manifest.files) {
    const data = fs.readFileSync(path.join(bundleDir, "files", file.target));
    assert.equal(sync.sha256(data), file.sha256);
  }
  assert.deepEqual(manifest.requiredKeys, ["VITE_ACCOUNT"]);
  assert.ok(manifest.productionKeys.includes("VITE_SETUP_EMAIL"));
  assert.ok(!manifest.productionKeys.includes("VITE_MESSAGING_API"));
  assert.ok(fs.existsSync(path.join(bundleDir, "apply.cmd")));
  assert.ok(fs.existsSync(path.join(bundleDir, "apply.ps1")));

  if (fs.existsSync("/usr/bin/unzip")) {
    const listing = execFileSync("/usr/bin/unzip", ["-t", zipPath], { encoding: "utf8" });
    assert.match(listing, /No errors detected/);
  }
});

test("exportBundle skips files that are already identical, and refuses when none are left", () => {
  const { source, target } = fixture();
  write(target, "ui/src/index.ts", fs.readFileSync(path.join(source, "frontend/index.ts")));
  write(target, "ui/src/constants.ts", "different\n");
  const out = tmp();
  const result = sync.exportBundle(source, MAP, out, { rows: sync.compare(source, target, MAP) });
  assert.deepEqual(result.manifest.files.map((f) => f.target), ["ui/src/constants.ts"]);

  write(target, "ui/src/constants.ts", fs.readFileSync(path.join(source, "frontend/constants.ts")));
  assert.throws(() => sync.exportBundle(source, MAP, out, { rows: sync.compare(source, target, MAP) }), /Nothing to bundle/);
});

test("exportBundle refuses when a guarded word appears in a bundled file", () => {
  const { source } = fixture();
  write(source, "frontend/index.ts", "// built for AcmeCorp\n");
  assert.throws(() => sync.exportBundle(source, MAP, tmp(), { guardWords: ["acmecorp"] }), /guarded words found in frontend\/index\.ts/);
  assert.doesNotThrow(() => sync.exportBundle(source, MAP, tmp(), { guardWords: [] }));
});

test("bundled files are normalised to LF so hashes match on any machine", () => {
  const { source } = fixture();
  write(source, "frontend/index.ts", "a\r\nb\r\n");
  const { bundleDir, manifest } = sync.exportBundle(source, MAP, tmp());
  const entry = manifest.files.find((f) => f.target === "ui/src/index.ts");
  const data = fs.readFileSync(path.join(bundleDir, "files", entry.target));
  assert.ok(!data.includes(13));
  assert.equal(entry.sha256, sync.sha256(data));
});

test("the Windows applier is plain ASCII with CRLF line endings and no JS leftovers", () => {
  const ps1 = APPLY_PS1.replace(/\r?\n/g, "\r\n");
  assert.ok(/^[\x00-\x7f]*$/.test(ps1), "apply.ps1 must be ASCII");
  assert.ok(/^[\x00-\x7f]*$/.test(APPLY_CMD), "apply.cmd must be ASCII");
  assert.ok(!ps1.includes("${"), "no unexpanded JS template");
  assert.ok(/\r\n/.test(APPLY_CMD) && !/[^\r]\n/.test(APPLY_CMD));
  assert.ok(ps1.includes('.Replace("`r`n", "`n")'), "PowerShell line-ending normalisation present");
  assert.ok(!/Get-Content[^\n]*\.env/i.test(ps1.replace(/Get-Content -LiteralPath \$path/g, "")), "applier must not print env values");
});

test("env names: quoted empty values count as empty, comments are ignored", () => {
  const names = sync.parseEnvNames('A=1\nB=\nC=""\nD=\'\'\n# E=1\n');
  assert.deepStrictEqual(names, { A: "set", B: "empty", C: "empty", D: "empty" });
});

test("bundle refuses a backslash path into a forbidden folder", () => {
  const rows = [{ from: "frontend/index.ts", to: "app\\node_modules\\x.ts", status: "different" }];
  assert.throws(() => sync.exportBundle(path.resolve(__dirname, "../.."), DEFAULT_MAP, os.tmpdir(), { rows, all: true }), /never be synced/);
});

test("frontend only leaves out the dev-only messaging API files", () => {
  const { frontendOnly } = require("../lib/config");
  const files = frontendOnly(DEFAULT_MAP).files.map((entry) => entry.to);
  const shared = DEFAULT_MAP.files.filter((entry) => !entry.devOnly);
  assert.ok(shared.length >= 4);
  assert.strictEqual(files.length, shared.length);
  assert.ok(files.every((to) => to.startsWith("custom-ui-app/")));
  assert.strictEqual(DEFAULT_MAP.files.length, shared.length + 3);
  assert.deepStrictEqual(validateMap(JSON.parse(fs.readFileSync(path.join(__dirname, "..", "sync-map.example.json"), "utf8"))), []);
});

// ---- Customer template and new customers ----
const template = require("../lib/template");
const envFields = require("../lib/env-fields");
const { makeZip } = require("../lib/zip");
const { readZip } = require("../lib/unzip");

test("env form covers every setting the code reads", () => {
  const root = path.resolve(__dirname, "../..");
  const formKeys = new Set(envFields.ALL_FIELDS.map((field) => field.key));
  const names = sync.readSettingNames(root, DEFAULT_MAP);
  // Only the server files that are synced to a customer (not this project's mock server).
  const server = DEFAULT_MAP.files.filter((entry) => entry.from.startsWith("server/"))
    .flatMap((entry) => [...fs.readFileSync(path.join(root, entry.from), "utf8").matchAll(/requireEnv\(([^)]*)\)/g)])
    .flatMap((m) => [...m[1].matchAll(/"([A-Z0-9_]+)"/g)].map((x) => x[1]));
  const missing = [...names.required, ...names.optional, ...server].filter((key) => !formKeys.has(key) && key !== "VITE_BOOMI_MOCK_API_ROOT");
  assert.deepStrictEqual(missing, []);
});

test("zip reader reads what the zip writer wrote", () => {
  const entries = [{ name: "a/b.txt", data: Buffer.from("hello\n") }, { name: "c.bin", data: Buffer.alloc(5000, 7) }];
  assert.deepStrictEqual(readZip(makeZip(entries)).map((e) => [e.name, e.data.toString("hex")]), entries.map((e) => [e.name, e.data.toString("hex")]));
});

function fakeCustomer(dir) {
  const write = (rel, text) => { fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true }); fs.writeFileSync(path.join(dir, rel), text); };
  write(".env", `VITE_BOOMI_MASTER_API_TOKEN=${SECRET}\nMESSAGING_API_PORT=5002\n`);
  write(".env.example", "X=1\n");
  write("custom-ui-app/src/custom-ui/index.css", ":root {\n  --brand-primary: #1f6feb;\n  --brand-ink: #1c2430;\n}\n.a { box-shadow: 0 0 0 3px rgba(31,111,235,.14); }\n");
  write("custom-ui-app/src/custom-ui/index.html", '<link rel="stylesheet" href="./css/index.css?v=7">');
  write("custom-ui-app/src/custom-ui/index.js", "old");
  write("custom-ui-app/node_modules/x/index.js", "dep");
  write("custom-ui-app/dist/js/index.js", SECRET);
  write("custom-ui-app/dist.zip", "zip");
  write("boomi-settings-main/.env", SECRET);
  write("custom-messaging-api/server.js", "server");
}

test("template leaves out env files, build output, dependencies and leftovers", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "tpl-"));
  fakeCustomer(dir);
  const names = template.collectTemplateFiles(dir, DEFAULT_MAP).map((f) => f.name);
  assert.deepStrictEqual(names, ["custom-messaging-api/server.js", "custom-ui-app/src/custom-ui/index.css", "custom-ui-app/src/custom-ui/index.html"]);
  const built = template.buildTemplate(dir, DEFAULT_MAP, { sourceCommit: "abc" });
  assert.ok(!built.zip.includes(Buffer.from(SECRET)));
});

test("template is refused when a .env value appears in a file", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "tpl-"));
  fakeCustomer(dir);
  fs.writeFileSync(path.join(dir, "custom-messaging-api/server.js"), `const t = "${SECRET}";`);
  assert.throws(() => template.buildTemplate(dir, DEFAULT_MAP), (error) => /VITE_BOOMI_MASTER_API_TOKEN/.test(error.message) && !error.message.includes(SECRET));
});

test("colours: tokens are read and changed, tints follow the main colour", () => {
  const css = ":root {\n  --brand-primary: #1f6feb;\n  --brand-ink: #1c2430;\n}\n.a { color: rgba(31,111,235,.14); }\n";
  assert.deepStrictEqual(template.readThemeColors(css).map((c) => [c.name, c.value]), [["--brand-primary", "#1f6feb"], ["--brand-ink", "#1c2430"]]);
  const out = template.applyThemeColors(css, { "--brand-primary": "#0078d4", "--brand-ink": "#1c2430" });
  assert.match(out, /--brand-primary: #0078d4;/);
  assert.match(out, /rgba\(0,120,212,\.14\)/);
  assert.match(out, /--brand-ink: #1c2430;/);
  assert.strictEqual(template.bumpCssVersion('href="./css/index.css?v=7"'), 'href="./css/index.css?v=8"');
});

test("new customer: folder from template with .env, colours and latest code", () => {
  const src = fs.mkdtempSync(path.join(os.tmpdir(), "tpl-"));
  fakeCustomer(src);
  const { zip } = template.buildTemplate(src, DEFAULT_MAP);
  const parent = fs.mkdtempSync(path.join(os.tmpdir(), "cust-"));
  const env = {
    VITE_BOOMI_MASTER_ACCOUNT_ID: "acme-ABC123",
    VITE_BOOMI_MASTER_USER_EMAIL: "admin@acme.example",
    VITE_BOOMI_MASTER_API_TOKEN: "tok en#1",
    VITE_RECORD_ENCRYPTION_KEY: template.newRecordKey()
  };
  const result = template.createCustomer({
    templateZip: zip, parentDir: parent, folderName: "acme", customerName: "Acme", env,
    colors: { "--brand-primary": "#0078d4" }, sourceRoot: path.resolve(__dirname, "../.."), map: DEFAULT_MAP
  });
  const dest = path.join(parent, "acme");
  const written = sync.parseEnvNames(fs.readFileSync(path.join(dest, ".env"), "utf8"));
  assert.strictEqual(written.VITE_BOOMI_MASTER_API_TOKEN, "set");
  assert.strictEqual(written.MESSAGING_API_PORT, "set");
  assert.match(fs.readFileSync(path.join(dest, ".env"), "utf8"), /VITE_BOOMI_MASTER_API_TOKEN='tok en#1'/);
  assert.match(fs.readFileSync(path.join(dest, DEFAULT_MAP.themeFile), "utf8"), /--brand-primary: #0078d4/);
  assert.match(fs.readFileSync(path.join(dest, DEFAULT_MAP.themeHtml), "utf8"), /v=8/);
  assert.strictEqual(result.colorsChanged, 1);
  assert.strictEqual(result.copied.length, DEFAULT_MAP.files.length);
  assert.ok(sync.compare(path.resolve(__dirname, "../.."), dest, DEFAULT_MAP).every((row) => row.status === "identical"));
  assert.ok(sync.checkTarget(path.resolve(__dirname, "../.."), dest, DEFAULT_MAP).problems.every((p) => /PRODUCTION_ENV_KEYS|build-bundle/.test(p)) );
  assert.throws(() => template.createCustomer({ templateZip: zip, parentDir: parent, folderName: "acme", env, map: DEFAULT_MAP }), /already exists/);
  assert.throws(() => template.createCustomer({ templateZip: zip, parentDir: parent, folderName: "x", env: {}, map: DEFAULT_MAP }), /required/);
});

test("template is refused when a token is written into the code", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "tpl-"));
  fakeCustomer(dir);
  fs.writeFileSync(path.join(dir, "custom-messaging-api/server.js"), 'const T = process.env.API_TOKEN || "1a234567-abc8-90d1-23e4-56f78a901234";');
  assert.throws(() => template.buildTemplate(dir, DEFAULT_MAP), /hard-coded token/);
});

test("web version: page has the browser bridge, calls need the key and the right host", async () => {
  const { startWebServer } = require("../lib/web");
  const handlers = { defaults: () => ({ hello: "world" }), "web-open": () => "no" };
  const web = await startWebServer({ handlers, publicDir: path.join(__dirname, "..", "public"), port: 5390 });
  try {
    const base = `http://127.0.0.1:${web.port}`;
    const key = new URL(web.url).searchParams.get("key");
    const page = await (await fetch(base + "/")).text();
    assert.match(page, /window\.syncApi = api/);
    assert.match(page, /connect-src 'self'/);
    const call = (name, headers = {}) => fetch(`${base}/api/${name}`, { method: "POST", headers: { "content-type": "application/json", ...headers }, body: "{}" });
    assert.strictEqual((await call("defaults")).status, 403);
    assert.strictEqual((await call("defaults", { "x-sync-key": "wrong" })).status, 403);
    assert.deepStrictEqual(await (await call("defaults", { "x-sync-key": key })).json(), { ok: true, result: { hello: "world" } });
    assert.strictEqual((await call("defaults", { "x-sync-key": key, origin: "http://evil.example" })).status, 403);
    assert.strictEqual((await call("web-open", { "x-sync-key": key })).status, 404);
    const wrongHost = await new Promise((resolve) => {
      require("node:http").request({ host: "127.0.0.1", port: web.port, path: "/", headers: { host: "evil.example" } }, (res) => { res.resume(); resolve(res.statusCode); }).end();
    });
    assert.strictEqual(wrongHost, 421);
  } finally {
    web.close();
  }
});
