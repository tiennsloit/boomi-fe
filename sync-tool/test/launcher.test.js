"use strict";
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const net = require("node:net");
const os = require("node:os");
const path = require("node:path");
const { listProfiles, profileEnv, pickPort, createRunner } = require("../lib/launcher");

function write(root, files) {
  for (const [name, text] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(root, name)), { recursive: true });
    fs.writeFileSync(path.join(root, name), text);
  }
}

function project() {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "launcher-"));
  write(root, {
    ".env.example": "BOOMI_MASTER_API_TOKEN=\nVITE_BOOMI_MASTER_ACCOUNT_ID=\n# VITE_OPTIONAL=\n",
    ".env": "BOOMI_MASTER_API_TOKEN=default-secret\nVITE_BOOMI_MASTER_ACCOUNT_ID=default-acct\nVITE_ONLY_DEFAULT=leak\n",
    ".env.acme": "VITE_BOOMI_MASTER_ACCOUNT_ID=acme-acct\nWEB_DEV_PORT=5300\n",
    ".env.local": "X=1\n"
  });
  return root;
}

test("lists env files as profiles, without secrets, and names what is missing", () => {
  const profiles = listProfiles(project());
  assert.deepEqual(profiles.map((p) => p.name), ["Default", "acme"]);
  assert.equal(profiles[1].account, "acme-acct");
  assert.deepEqual(profiles[1].problems, ["missing settings: BOOMI_MASTER_API_TOKEN"]);
  assert.ok(!JSON.stringify(profiles).includes("default-secret"));
});

test("a profile never borrows a setting from another env file", () => {
  const env = profileEnv(project(), ".env.acme", { apiPort: 6001, uiPort: 6002 });
  assert.equal(env.BOOMI_MASTER_API_TOKEN, "");
  assert.equal(env.VITE_ONLY_DEFAULT, "");
  assert.equal(env.VITE_BOOMI_MASTER_ACCOUNT_ID, "acme-acct");
  assert.equal(env.ENV_FILE, ".env.acme");
  assert.equal(env.WEB_DEV_PORT, "6002");
  assert.equal(env.VITE_MESSAGING_API, "http://localhost:6001/message");
});

test("a busy port is skipped", async () => {
  const server = net.createServer();
  await new Promise((resolve) => server.listen(0, resolve));
  const { port } = server.address();
  try {
    assert.notEqual(await pickPort(port), port);
  } finally {
    server.close();
  }
});

test("starts the API and UI with the chosen file's settings, then stops them", async () => {
  const root = project();
  const serve = (key) => `require("node:http").createServer((q, r) => r.end(process.env.VITE_BOOMI_MASTER_ACCOUNT_ID)).listen(Number(process.env.${key}));\n`;
  write(root, {
    "server/server.js": serve("MESSAGING_API_PORT"),
    "server/node_modules/.keep": "",
    "frontend/node_modules/vite/bin/vite.js": serve("WEB_DEV_PORT")
  });
  const runner = createRunner({ root, timeoutMs: 15000 });
  const acme = listProfiles(root).find((p) => p.name === "acme");
  try {
    const result = await runner.start(acme);
    assert.equal(result.state, "running", result.error);
    assert.equal(await (await fetch(result.url)).text(), "acme-acct");
    runner.stop(acme.id);
    assert.equal(runner.status(acme.id).state, "stopped");
  } finally {
    runner.stopAll();
  }
});

test("a server that exits is reported with its message", async () => {
  const root = project();
  write(root, { "server/server.js": 'console.error("Missing TOKEN"); process.exit(1);\n', "server/node_modules/.keep": "", "frontend/node_modules/.keep": "" });
  const runner = createRunner({ root, timeoutMs: 15000 });
  const result = await runner.start(listProfiles(root)[0]);
  assert.equal(result.state, "error");
  assert.match(result.error, /Missing TOKEN/);
});

test("a customer folder runs its own code on the chosen ports", async () => {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), "customer-"));
  const serve = (key) => `require("node:http").createServer((q, r) => r.end(process.env.VITE_MESSAGING_API)).listen(Number(process.env.${key}));\n`;
  write(folder, {
    ".env": "VITE_BOOMI_MASTER_ACCOUNT_ID=folder-acct\n",
    "custom-messaging-api/package.json": "{}",
    "custom-messaging-api/server.js": serve("MESSAGING_API_PORT"),
    "custom-messaging-api/node_modules/.keep": "",
    "custom-ui-app/package.json": "{}",
    "custom-ui-app/node_modules/vite/bin/vite.js": serve("WEB_DEV_PORT")
  });
  const profile = listProfiles("", [folder])[0];
  assert.equal(profile.account, "folder-acct");
  const runner = createRunner({ root: "", timeoutMs: 15000 });
  try {
    const result = await runner.start(profile);
    assert.equal(result.state, "running", result.error);
    assert.equal(await (await fetch(result.url)).text(), `http://localhost:${result.apiPort}/message`);
  } finally {
    runner.stopAll();
  }
});

test("the login user is chosen at start and switched by restarting only the API", async () => {
  const root = project();
  const api = 'require("node:http").createServer((q, r) => r.end(process.env.BOOMI_VALIDATE_USER_ID)).listen(Number(process.env.MESSAGING_API_PORT));\n';
  const ui = `require("node:http").createServer((q, r) => r.end(String(process.pid))).listen(Number(process.env.WEB_DEV_PORT));\n`;
  write(root, {
    ".env.acme": "VITE_BOOMI_MASTER_ACCOUNT_ID=acme-acct\nBOOMI_VALIDATE_USER_ID=user@acme-AB12CD.ABC123\nVITE_PRODUCTION_SETUP_USER_EMAIL=admin@setup.example\n",
    "server/server.js": api,
    "server/node_modules/.keep": "",
    "frontend/node_modules/vite/bin/vite.js": ui
  });
  const runner = createRunner({ root, timeoutMs: 15000 });
  const acme = listProfiles(root).find((p) => p.name === "acme");
  assert.deepEqual(acme.setupUsers, [{ user: "admin@setup.example", role: "sets up Test and Production" }]);
  const apiUser = async (run) => (await fetch(`http://localhost:${run.apiPort}/`)).text();
  try {
    const started = await runner.start(acme, { loginUser: "admin@setup.example" });
    assert.equal(started.state, "running", started.error);
    assert.equal(await apiUser(started), "admin@setup.example");
    const uiPid = await (await fetch(started.url)).text();

    const switched = await runner.switchUser(acme.id, "user@acme-AB12CD.ABC123");
    assert.equal(switched.state, "running", switched.error);
    assert.equal(switched.loginUser, "user@acme-AB12CD.ABC123");
    assert.equal(switched.apiPort, started.apiPort);
    assert.equal(await apiUser(switched), "user@acme-AB12CD.ABC123");
    assert.equal(await (await fetch(switched.url)).text(), uiPid, "the UI dev server keeps running");
  } finally {
    runner.stopAll();
  }
});
