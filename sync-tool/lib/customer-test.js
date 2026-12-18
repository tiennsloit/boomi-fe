"use strict";
// "Test" for a customer folder: starts that folder's own messaging API and UI
// dev server on free localhost ports (its .env, its code), opens the UI in a
// hidden window and runs the UI's built-in self-test (window.boomiSelfTest in
// index.ts). The self-test uses the real buttons' code against the folder's
// Boomi account, then removes what it created.
//
// Electron main process only.

const { BrowserWindow } = require("electron");
const { spawn } = require("node:child_process");
const crypto = require("node:crypto");
const fs = require("node:fs");
const net = require("node:net");
const path = require("node:path");
const http = require("node:http");

const UI_DIR = "custom-ui-app";
const API_DIR = "custom-messaging-api";

const jobs = new Map();
const running = new Set(); // { kill() } for everything started, so quitting stops it

const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function freePort() {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    server.once("error", reject);
    server.listen(0, "127.0.0.1", () => {
      const { port } = server.address();
      server.close(() => resolve(port));
    });
  });
}

// PATH as a login shell would have it, so a packaged app also finds node/npm.
function toolPath() {
  const extra = process.platform === "win32" ? [] : ["/opt/homebrew/bin", "/usr/local/bin", "/usr/bin"];
  return [...(process.env.PATH || "").split(path.delimiter), ...extra].filter(Boolean).join(path.delimiter);
}

function findProgram(name) {
  const exts = process.platform === "win32" ? [".cmd", ".exe", ""] : [""];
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

// System Node if there is one, else Electron's own Node.
function nodeCommand() {
  const node = findProgram("node");
  return node ? { command: node, env: {} } : { command: process.execPath, env: { ELECTRON_RUN_AS_NODE: "1" } };
}

function startProcess(job, name, command, args, { cwd, env }) {
  const child = spawn(command, args, { cwd, env: { ...process.env, PATH: toolPath(), ...env }, stdio: ["ignore", "pipe", "pipe"], windowsHide: true });
  const handle = { name, child, output: [], exited: null, kill: () => { try { child.kill(); } catch { /* already gone */ } } };
  const collect = (chunk) => {
    handle.output.push(...chunk.toString("utf8").split(/\r?\n/).filter(Boolean));
    handle.output = handle.output.slice(-40);
  };
  child.stdout.on("data", collect);
  child.stderr.on("data", collect);
  child.on("exit", (code) => {
    handle.exited = code === null ? "stopped" : code;
    running.delete(handle);
  });
  running.add(handle);
  job.processes.push(handle);
  return handle;
}

function runToEnd(job, name, command, args, options) {
  return new Promise((resolve, reject) => {
    const handle = startProcess(job, name, command, args, options);
    handle.child.on("exit", (code) => (code === 0 ? resolve() : reject(new Error(`${name} failed (exit ${code}): ${handle.output.slice(-5).join(" / ")}`))));
    handle.child.on("error", (error) => reject(new Error(`${name} could not start: ${error.message}`)));
  });
}

function httpOk(url) {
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

function portOpen(port) {
  return new Promise((resolve) => {
    const socket = net.connect(port, "127.0.0.1");
    socket.once("connect", () => {
      socket.destroy();
      resolve(true);
    });
    socket.once("error", () => resolve(false));
  });
}

async function waitFor(what, check, handle, timeoutMs) {
  const started = Date.now();
  while (Date.now() - started < timeoutMs) {
    if (await check()) {
      return;
    }
    if (handle && handle.exited !== null) {
      throw new Error(`${handle.name} stopped: ${handle.output.slice(-6).join(" / ") || `exit ${handle.exited}`}`);
    }
    await wait(500);
  }
  throw new Error(`${what} did not start within ${Math.round(timeoutMs / 1000)} s.`);
}

async function findSelfTestFrame(win, timeoutMs) {
  const started = Date.now();
  while (Date.now() - started < timeoutMs) {
    for (const frame of win.webContents.mainFrame.framesInSubtree) {
      try {
        if ((await frame.executeJavaScript("typeof window.boomiSelfTest")) === "function") {
          return frame;
        }
      } catch {
        // frame still loading
      }
    }
    await wait(1000);
  }
  throw new Error("The UI loaded but has no self-test. Bring the latest shared code to this folder (Compare, then sync) and try again.");
}

async function runJob(job, folder, { cleanup }) {
  const uiDir = path.join(folder, UI_DIR);
  const apiDir = path.join(folder, API_DIR);
  for (const dir of [uiDir, apiDir]) {
    if (!fs.existsSync(path.join(dir, "package.json"))) {
      throw new Error(`${path.relative(folder, dir)}/package.json is missing; is this a customer folder?`);
    }
  }
  if (!fs.existsSync(path.join(folder, ".env"))) {
    throw new Error("The folder has no .env.");
  }

  // 1. Packages.
  for (const dir of [apiDir, uiDir]) {
    if (!fs.existsSync(path.join(dir, "node_modules"))) {
      job.phase = `Installing packages in ${path.basename(dir)} (first run only)…`;
      const npm = findProgram("npm");
      if (!npm) {
        throw new Error(`npm was not found. Install Node.js, or run "npm install" in ${dir} yourself.`);
      }
      await runToEnd(job, `npm install (${path.basename(dir)})`, npm, ["install", "--no-audit", "--no-fund"], { cwd: dir, env: {} });
    }
  }

  // 2. Servers, on free ports so nothing already running is disturbed.
  job.phase = "Starting the folder's messaging API and UI…";
  const node = nodeCommand();
  const apiPort = await freePort();
  const uiPort = await freePort();
  const api = startProcess(job, "messaging API", node.command, [path.join(apiDir, "server.js")], {
    cwd: apiDir,
    env: { ...node.env, MESSAGING_API_PORT: String(apiPort) }
  });
  await waitFor("The messaging API", () => portOpen(apiPort), api, 30000);
  const vite = path.join(uiDir, "node_modules", "vite", "bin", "vite.js");
  if (!fs.existsSync(vite)) {
    throw new Error(`Vite is not installed in ${UI_DIR}; run npm install there.`);
  }
  const ui = startProcess(job, "UI dev server", node.command, [vite], {
    cwd: uiDir,
    env: { ...node.env, WEB_DEV_PORT: String(uiPort), VITE_MESSAGING_API: `http://localhost:${apiPort}/message` }
  });
  const uiUrl = `http://localhost:${uiPort}/`;
  await waitFor("The UI dev server", () => httpOk(uiUrl), ui, 60000);

  // 3. The UI in a hidden window, then its self-test.
  job.phase = "Loading the UI…";
  const win = new BrowserWindow({ show: false, width: 1280, height: 900, webPreferences: { contextIsolation: true, sandbox: true } });
  job.window = win;
  await win.loadURL(uiUrl);
  const frame = await findSelfTestFrame(win, 60000);

  job.phase = "Running the self-test against Boomi (can take several minutes)…";
  const poll = setInterval(async () => {
    try {
      const progress = JSON.parse(await frame.executeJavaScript("JSON.stringify(window.boomiSelfTestProgress || null)"));
      if (progress) {
        job.steps = progress.steps;
        job.current = progress.current;
      }
    } catch {
      // ignore; the final result below is what counts
    }
  }, 2000);
  try {
    const result = await frame.executeJavaScript(`window.boomiSelfTest(${JSON.stringify({ cleanup })}).then((steps) => JSON.stringify(steps))`, true);
    job.steps = JSON.parse(result);
    job.current = "";
  } finally {
    clearInterval(poll);
  }
}

function finish(job) {
  for (const handle of job.processes) {
    handle.kill();
  }
  if (job.window && !job.window.isDestroyed()) {
    job.window.destroy();
  }
  job.window = null;
}

function start(folder, options) {
  for (const job of jobs.values()) {
    if (job.state === "running" && job.folder === folder) {
      return { jobId: job.id };
    }
  }
  const job = { id: crypto.randomUUID(), folder, state: "running", phase: "Starting…", current: "", steps: [], error: "", processes: [], window: null, startedAt: Date.now() };
  jobs.set(job.id, job);
  runJob(job, folder, options)
    .then(() => {
      job.state = job.steps.some((step) => step.ok === false) ? "failed" : "passed";
    })
    .catch((error) => {
      job.state = "error";
      job.error = error.message || String(error);
    })
    .finally(() => {
      job.phase = "";
      finish(job);
    });
  return { jobId: job.id };
}

function status(jobId) {
  const job = jobs.get(jobId);
  if (!job) {
    throw new Error("Unknown test run.");
  }
  return {
    state: job.state,
    phase: job.phase,
    current: job.current,
    steps: job.steps,
    error: job.error,
    seconds: Math.round((Date.now() - job.startedAt) / 1000)
  };
}

function stopAll() {
  for (const job of jobs.values()) {
    finish(job);
  }
  for (const handle of running) {
    handle.kill();
  }
}

module.exports = { start, status, stopAll };
