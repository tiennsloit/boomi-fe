"use strict";
// "Pick a customer and run it". A profile is either
//   - an env file at the project root (.env, .env.<company>): this project's own
//     UI and messaging API, started with that file's settings; or
//   - a customer folder (custom-ui-app + custom-messaging-api with its own .env).
// Setting values stay in this process: the window only gets account ids, user
// names, ports and the *names* of missing settings, never tokens or keys.

const { spawn } = require("node:child_process");
const fs = require("node:fs");
const http = require("node:http");
const net = require("node:net");
const path = require("node:path");
const { parseEnv } = require("node:util");
const { isEnvName } = require("./vault");
const { accountIdFrom } = require("./records");

const FOLDER_UI = "custom-ui-app";
const FOLDER_API = "custom-messaging-api";

const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function readEnv(file) {
  try {
    return parseEnv(fs.readFileSync(file, "utf8"));
  } catch {
    return {};
  }
}

function rootEnvFiles(root) {
  try {
    return fs
      .readdirSync(root)
      .filter((name) => isEnvName(name) && fs.statSync(path.join(root, name)).isFile())
      .sort();
  } catch {
    return [];
  }
}

// The settings every project profile needs: the uncommented names in .env.example.
function requiredKeys(root) {
  return Object.keys(readEnv(path.join(root, ".env.example")));
}

function summary(values) {
  return {
    account: values.VITE_BOOMI_MASTER_ACCOUNT_ID || "",
    masterUser: String(values.VITE_BOOMI_MASTER_USER_EMAIL || "").replace(/^BOOMI_TOKEN\./, ""),
    user: values.BOOMI_VALIDATE_USER_ID || "",
    // The two users the UI lets set up environments (see .env.example).
    setupUsers: [
      { user: String(values.VITE_PRODUCTION_SETUP_USER_EMAIL || "").trim(), role: "sets up Test and Production" },
      { user: String(values.VITE_TEST_ONLY_SETUP_USER_EMAIL || "").trim(), role: "sets up Test only" }
    ].filter((entry) => entry.user),
    customerAccount: accountIdFrom(values.BOOMI_VALIDATE_USER_ID),
    uiPort: Number(values.WEB_DEV_PORT) || 0,
    apiPort: Number(values.MESSAGING_API_PORT) || 0,
    proxy: Boolean(values.VITE_CORPORATE_PROXY_URL),
    theme: String(values.VITE_UI_THEME || "").trim().toLowerCase() || "generic"
  };
}

function folderProblems(folder) {
  const problems = [];
  for (const part of [FOLDER_UI, FOLDER_API]) {
    if (!fs.existsSync(path.join(folder, part, "package.json"))) {
      problems.push(`${part}/package.json is missing`);
    }
  }
  if (!fs.existsSync(path.join(folder, ".env"))) {
    problems.push(".env is missing");
  }
  return problems;
}

function listProfiles(root, folders = []) {
  const required = root ? requiredKeys(root) : [];
  const project = (root ? rootEnvFiles(root) : []).map((file) => {
    const values = readEnv(path.join(root, file));
    const missing = required.filter((key) => !String(values[key] || "").trim());
    return {
      id: `env:${file}`,
      kind: "env",
      name: file === ".env" ? "Default" : file.slice(".env.".length),
      envFile: path.join(root, file),
      location: file,
      problems: missing.length ? [`missing settings: ${missing.join(", ")}`] : [],
      ...summary(values)
    };
  });
  const customers = folders.map((folder) => ({
    id: `folder:${folder}`,
    kind: "folder",
    name: path.basename(folder),
    folder,
    envFile: path.join(folder, ".env"),
    location: folder,
    problems: folderProblems(folder),
    ...summary(readEnv(path.join(folder, ".env"))),
    // A customer folder has its own index.css and UI kit, not a theme here.
    theme: "own"
  }));
  return [...project, ...customers];
}

// Environment for a project profile. Every setting named in any root env file is
// set, to this profile's value or to "", so that Vite and the API can never fill
// a gap from another company's file (.env is otherwise Vite's fallback).
function profileEnv(root, file, { apiPort, uiPort, skipProxy = false }) {
  const env = {};
  for (const name of [".env.example", ...rootEnvFiles(root)]) {
    for (const key of Object.keys(readEnv(path.join(root, name)))) {
      env[key] = "";
    }
  }
  Object.assign(env, readEnv(path.join(root, file)));
  if (skipProxy) {
    env.VITE_CORPORATE_PROXY_URL = "";
  }
  return { ...env, ENV_FILE: file, ...portEnv(apiPort, uiPort) };
}

function portEnv(apiPort, uiPort) {
  return {
    MESSAGING_API_PORT: String(apiPort),
    WEB_DEV_PORT: String(uiPort),
    VITE_MESSAGING_API: `http://localhost:${apiPort}/message`
  };
}

// True when something answers on the port (IPv4 or IPv6) or it cannot be bound.
async function portBusy(port) {
  const answers = (host) =>
    new Promise((resolve) => {
      const socket = net.connect(port, host);
      const done = (value) => {
        socket.destroy();
        resolve(value);
      };
      socket.once("connect", () => done(true));
      socket.once("error", () => done(false));
      socket.setTimeout(1000, () => done(false));
    });
  if ((await answers("127.0.0.1")) || (await answers("::1"))) {
    return true;
  }
  return new Promise((resolve) => {
    const server = net.createServer();
    server.once("error", () => resolve(true));
    server.listen(port, () => server.close(() => resolve(false)));
  });
}

// The profile's own port when free, else the next free one above it.
async function pickPort(preferred, taken = new Set()) {
  const first = preferred > 0 ? preferred : 5200;
  for (let port = first; port < first + 100; port += 1) {
    if (!taken.has(port) && !(await portBusy(port))) {
      return port;
    }
  }
  throw new Error(`No free port from ${first} to ${first + 99}.`);
}

// PATH as a login shell would have it, so a packaged app also finds node/npm.
function toolPath() {
  const extra = process.platform === "win32" ? [] : ["/opt/homebrew/bin", "/usr/local/bin", "/usr/bin"];
  return [...(process.env.PATH || "").split(path.delimiter), ...extra].filter(Boolean).join(path.delimiter);
}

function findProgram(name) {
  const exts = process.platform === "win32" ? [".cmd", ".exe"] : [""];
  for (const dir of toolPath().split(path.delimiter)) {
    for (const ext of exts) {
      const candidate = path.join(dir, name + ext);
      if (fs.existsSync(candidate)) {
        return candidate;
      }
    }
  }
  return null;
}

function nodeCommand() {
  const node = findProgram("node");
  return node ? { command: node, env: {} } : { command: process.execPath, env: { ELECTRON_RUN_AS_NODE: "1" } };
}

function httpAnswers(url) {
  return new Promise((resolve) => {
    const req = http.get(url, (res) => {
      res.resume();
      resolve(res.statusCode < 500);
    });
    req.on("error", () => resolve(false));
    req.setTimeout(3000, () => {
      req.destroy();
      resolve(false);
    });
  });
}

function createRunner({ root, timeoutMs = 60000 } = {}) {
  const runs = new Map(); // profile id -> run

  const view = (run) => ({
    state: run.state,
    phase: run.phase,
    error: run.error,
    url: run.state === "running" ? run.url : "",
    uiPort: run.uiPort,
    apiPort: run.apiPort,
    loginUser: run.loginUser || ""
  });

  function launch(run, name, command, args, { cwd, env, shell = false }) {
    const child = spawn(command, args, { cwd, env: { ...process.env, PATH: toolPath(), ...env }, stdio: ["ignore", "pipe", "pipe"], windowsHide: true, shell });
    const handle = { name, child, output: [], exited: null };
    const collect = (chunk) => {
      handle.output.push(...chunk.toString("utf8").split(/\r?\n/).filter(Boolean));
      handle.output = handle.output.slice(-40);
    };
    child.stdout.on("data", collect);
    child.stderr.on("data", collect);
    const gone = (code) => {
      handle.exited = code === null ? "stopped" : code;
      if (run.state === "running" && !handle.replaced) {
        fail(run, `${name} stopped: ${handle.output.slice(-3).join(" / ").slice(0, 600) || `exit ${handle.exited}`}`);
      }
    };
    child.on("exit", gone);
    child.on("error", (error) => {
      handle.output.push(error.message);
      gone(1);
    });
    run.processes.push(handle);
    return handle;
  }

  function killAll(run) {
    for (const handle of run.processes) {
      if (handle.exited === null) {
        handle.child.kill();
      }
    }
  }

  function fail(run, message) {
    run.state = "error";
    run.phase = "";
    run.error = message;
    killAll(run);
  }

  async function waitFor(run, what, check, handle) {
    const started = Date.now();
    while (Date.now() - started < timeoutMs) {
      if (run.state !== "starting") {
        throw new Error("Stopped.");
      }
      if (handle.exited !== null) {
        throw new Error(`${what} stopped: ${handle.output.slice(-5).join(" / ").slice(0, 600) || `exit ${handle.exited}`}`);
      }
      if (await check()) {
        return;
      }
      await wait(300);
    }
    throw new Error(`${what} did not start within ${Math.round(timeoutMs / 1000)} s.`);
  }

  async function install(run, dir) {
    if (fs.existsSync(path.join(dir, "node_modules"))) {
      return;
    }
    run.phase = `Installing packages in ${path.basename(dir)} (first run only)…`;
    const npm = findProgram("npm");
    if (!npm) {
      throw new Error(`npm was not found. Install Node.js, or run "npm install" in ${dir} yourself.`);
    }
    // npm is a .cmd file on Windows, which only runs through a shell.
    const windows = process.platform === "win32";
    const handle = launch(run, "npm install", windows ? `"${npm}"` : npm, ["install", "--no-audit", "--no-fund"], { cwd: dir, env: {}, shell: windows });
    await new Promise((resolve) => {
      handle.child.once("exit", resolve);
      handle.child.once("error", resolve);
    });
    if (handle.exited !== 0) {
      throw new Error(`npm install failed in ${dir}: ${handle.output.slice(-5).join(" / ").slice(0, 600)}`);
    }
  }

  async function boot(run, profile, options) {
    const isFolder = profile.kind === "folder";
    const apiDir = isFolder ? path.join(profile.folder, FOLDER_API) : path.join(root, "server");
    const uiDir = isFolder ? path.join(profile.folder, FOLDER_UI) : path.join(root, "frontend");
    if (isFolder && folderProblems(profile.folder).length) {
      throw new Error(`This is not a complete customer folder: ${folderProblems(profile.folder).join(", ")}.`);
    }
    await install(run, apiDir);
    await install(run, uiDir);

    const taken = new Set();
    for (const other of runs.values()) {
      if (other !== run && (other.state === "running" || other.state === "starting")) {
        taken.add(other.apiPort).add(other.uiPort);
      }
    }
    run.apiPort = await pickPort(profile.apiPort, taken);
    taken.add(run.apiPort);
    run.uiPort = await pickPort(profile.uiPort, taken);

    let env;
    if (isFolder) {
      env = { ...portEnv(run.apiPort, run.uiPort), ...(options.skipProxy ? { VITE_CORPORATE_PROXY_URL: "" } : {}) };
    } else {
      env = profileEnv(root, profile.location, { apiPort: run.apiPort, uiPort: run.uiPort, skipProxy: options.skipProxy });
    }
    const node = nodeCommand();
    run.apiDir = apiDir;
    run.apiEnv = { ...node.env, ...env };

    run.phase = "Starting the messaging API…";
    await startApi(run, options.loginUser);

    run.phase = "Starting the UI…";
    const vite = path.join(uiDir, "node_modules", "vite", "bin", "vite.js");
    if (!fs.existsSync(vite)) {
      throw new Error(`Vite is not installed in ${uiDir}; run npm install there.`);
    }
    const ui = launch(run, "UI dev server", node.command, [vite], { cwd: uiDir, env: run.apiEnv });
    run.url = `http://localhost:${run.uiPort}/`;
    await waitFor(run, "The UI dev server", () => httpAnswers(run.url), ui);
  }

  // The messaging API reports BOOMI_VALIDATE_USER_ID as the logged-in user, and
  // the passed environment wins over its .env (dotenv does not override), so a
  // login user chosen here needs no change to the settings file. Only the API
  // reads it: switching user restarts the API alone, never Vite.
  async function startApi(run, loginUser) {
    const node = nodeCommand();
    // Trust the OS certificate store too (TLS-inspecting corporate proxies).
    const caArgs = process.allowedNodeEnvironmentFlags.has("--use-system-ca") && !node.env.ELECTRON_RUN_AS_NODE ? ["--use-system-ca"] : [];
    const env = loginUser ? { ...run.apiEnv, BOOMI_VALIDATE_USER_ID: loginUser } : run.apiEnv;
    run.api = launch(run, "messaging API", node.command, [...caArgs, path.join(run.apiDir, "server.js")], { cwd: run.apiDir, env });
    await waitFor(run, "The messaging API", () => portBusy(run.apiPort), run.api);
    run.loginUser = env.BOOMI_VALIDATE_USER_ID || "";
  }

  async function switchUser(id, loginUser) {
    const run = runs.get(id);
    if (!run || run.state !== "running" || !run.api) {
      throw new Error("It is not running.");
    }
    const old = run.api;
    old.replaced = true;
    run.state = "starting";
    run.phase = `Signing in as ${loginUser}…`;
    try {
      if (old.exited === null) {
        const exited = new Promise((resolve) => old.child.once("exit", resolve));
        old.child.kill();
        await exited;
      }
      // The old API must have let go of the port before the new one is awaited.
      const freed = Date.now();
      while ((await portBusy(run.apiPort)) && Date.now() - freed < 5000) {
        await wait(100);
      }
      await startApi(run, loginUser);
      run.state = "running";
      run.phase = "";
    } catch (error) {
      if (run.state === "starting") {
        fail(run, error.message || String(error));
      }
    }
    return view(run);
  }

  // One start at a time, so two profiles never pick the same free port.
  let queue = Promise.resolve();

  function start(profile, options = {}) {
    const current = runs.get(profile.id);
    if (current && (current.state === "running" || current.state === "starting")) {
      return current.done.then(() => view(current));
    }
    const run = { state: "starting", phase: "Starting…", error: "", url: "", uiPort: 0, apiPort: 0, processes: [], done: null };
    runs.set(profile.id, run);
    run.done = queue
      .then(() => (run.state === "starting" ? boot(run, profile, options) : null))
      .then(() => {
        if (run.state === "starting") {
          run.state = "running";
          run.phase = "";
        }
      })
      .catch((error) => {
        if (run.state === "starting") {
          fail(run, error.message || String(error));
        }
      });
    queue = run.done;
    return run.done.then(() => view(run));
  }

  function stop(id) {
    const run = runs.get(id);
    if (run) {
      run.state = "stopped";
      run.phase = "";
      run.error = "";
      killAll(run);
    }
  }

  return {
    start,
    stop,
    switchUser,
    stopAll: () => [...runs.keys()].forEach(stop),
    status: (id) => (runs.has(id) ? view(runs.get(id)) : { state: "stopped", phase: "", error: "", url: "", uiPort: 0, apiPort: 0 })
  };
}

module.exports = { listProfiles, profileEnv, pickPort, portBusy, folderProblems, createRunner };
