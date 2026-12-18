"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { prepareDistribution, customerEnv } = require("../lib/distribute");

function write(file, text) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, text);
}

function fakeProject() {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "dist-root-"));
  write(path.join(root, "frontend", "package.json"), JSON.stringify({ scripts: { dev: "vite", build: "vite build", "build:boomi": "node build-boomi.mjs" } }));
  write(path.join(root, "frontend", "index.ts"), "export {};\n");
  write(path.join(root, "frontend", "scripts", "ensure-packages.mjs"), "// ok\n");
  write(path.join(root, "frontend", "themes", "red.css"), "/* Theme: Red */\n");
  write(path.join(root, "frontend", "themes", "blue.css"), "/* Theme: Blue */\n");
  write(path.join(root, "frontend", "node_modules", "x", "index.js"), "");
  write(path.join(root, "frontend", "build", "index.js"), "");
  write(path.join(root, "frontend", "_verify_thing.cjs"), "");
  write(path.join(root, "frontend", "sf_component.xml"), "");
  write(path.join(root, "frontend", ".claude-memory", "a.md"), "");
  write(path.join(root, "frontend", ".DS_Store"), "");
  write(path.join(root, "server", "package.json"), JSON.stringify({ scripts: { dev: "node dev.js", start: "node server.js" } }));
  write(path.join(root, "server", "server.js"), "");
  write(path.join(root, "server", "scripts", "ensure-packages.mjs"), "// ok\n");
  write(path.join(root, "server", ".env"), "SHOULD_NOT_COPY=1\n");
  write(path.join(root, ".env.example"), "MESSAGING_API_PORT=\n");
  write(path.join(root, ".gitignore"), ".env\n");
  write(path.join(root, ".gu-memory", "x.md"), "");
  write(path.join(root, ".env.acme"), "# acme\nVITE_BOOMI_MASTER_API_TOKEN=secret-token\nMESSAGING_API_PORT=5012\nWEB_DEV_PORT=5181\nVITE_CORPORATE_PROXY_URL=http://u:p@proxy:9090\nVITE_UI_THEME=blue\n");
  return root;
}

test("distribute: copies frontend and server without local-only files, writes .env and the chosen theme", () => {
  const root = fakeProject();
  const dest = fs.mkdtempSync(path.join(os.tmpdir(), "dist-dest-"));
  const { dir, files } = prepareDistribution({ root, envFile: path.join(root, ".env.acme"), theme: "red", dest, name: "acme" });

  assert.equal(dir, path.join(dest, "acme-boomi-settings"));
  for (const want of [".env", "START-HERE.md", ".env.example", ".gitignore", "frontend/index.ts", "frontend/themes/red.css", "server/server.js"]) {
    assert.ok(files.includes(want), want);
  }
  for (const never of ["frontend/themes/blue.css", "frontend/node_modules/x/index.js", "frontend/build/index.js", "frontend/_verify_thing.cjs", "frontend/sf_component.xml", "frontend/.claude-memory/a.md", "frontend/.DS_Store", "server/.env"]) {
    assert.ok(!fs.existsSync(path.join(dir, never)), never);
  }
  assert.ok(!fs.existsSync(path.join(dir, ".gu-memory")));

  const env = fs.readFileSync(path.join(dir, ".env"), "utf8");
  assert.match(env, /VITE_BOOMI_MASTER_API_TOKEN=secret-token/, "the company's settings are ready");
  assert.match(env, /^VITE_UI_THEME=red$/m, "the chosen theme");
  assert.doesNotMatch(env, /VITE_UI_THEME=blue/);
  assert.doesNotMatch(env, /CORPORATE_PROXY|proxy:9090/, "this computer's proxy stays here");

  const ui = JSON.parse(fs.readFileSync(path.join(dir, "frontend", "package.json"), "utf8")).scripts;
  assert.equal(ui.start, "vite");
  assert.equal(ui.prestart, "node scripts/ensure-packages.mjs");
  assert.equal(ui.build, "node build-dist.mjs", "build makes dist/ with index.html, css/, js/");
  assert.equal(ui["build:boomi"], "node build-boomi.mjs");
  assert.equal(ui.prebuild, "node scripts/ensure-packages.mjs");
  const api = JSON.parse(fs.readFileSync(path.join(dir, "server", "package.json"), "utf8")).scripts;
  assert.equal(api.start, "node server.js");
  assert.equal(api.prestart, "node scripts/ensure-packages.mjs");

  const guide = fs.readFileSync(path.join(dir, "START-HERE.md"), "utf8");
  assert.match(guide, /npm run start/);
  assert.match(guide, /localhost:5181/);
});

test("distribute: generic theme copies no theme; refuses an existing folder, a missing theme and a folder inside the project", () => {
  const root = fakeProject();
  const dest = fs.mkdtempSync(path.join(os.tmpdir(), "dist-dest-"));
  const envFile = path.join(root, ".env.acme");
  const { dir } = prepareDistribution({ root, envFile, theme: "generic", dest, name: "acme" });
  assert.ok(!fs.existsSync(path.join(dir, "frontend", "themes")));
  assert.doesNotMatch(fs.readFileSync(path.join(dir, ".env"), "utf8"), /VITE_UI_THEME/);

  assert.throws(() => prepareDistribution({ root, envFile, theme: "generic", dest, name: "acme" }), /already exists/);
  assert.throws(() => prepareDistribution({ root, envFile, theme: "green", dest, name: "other" }), /not on this computer/);
  assert.throws(() => prepareDistribution({ root, envFile, theme: "../x", dest, name: "other2" }), /not a theme name/);
  assert.throws(() => prepareDistribution({ root, envFile, theme: "generic", dest: root, name: "inside" }), /outside the project/);
  assert.ok(!fs.existsSync(path.join(root, "inside-boomi-settings")));
});

test("distribute: customerEnv keeps comments and other values, drops ENV_FILE and proxies", () => {
  const out = customerEnv(
    "# a comment\nA=1\nENV_FILE=.env.x\nHTTPS_PROXY=http://p\nVITE_UI_THEME=old\n" +
      "# (off-network) VITE_CORPORATE_PROXY_URL=http://user:pass@proxy:9090\n# VITE_CORPORATE_PROXY_URL=\n# OTHER=https://u:p@host/x\n",
    "generic"
  );
  assert.match(out, /# a comment\nA=1\n/);
  assert.doesNotMatch(out, /ENV_FILE|HTTPS_PROXY|VITE_UI_THEME|CORPORATE_PROXY|user:pass|u:p@/, "active and commented proxies and credentials in URLs are dropped");
});
