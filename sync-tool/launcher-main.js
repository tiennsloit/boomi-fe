"use strict";
// The launcher window: choose a customer, start it, open it. Opened by
// "npm run launch" here, or "npm run app" in the project root.

const { app, BrowserWindow, ipcMain, dialog, shell, session, clipboard } = require("electron");
const { spawn } = require("node:child_process");
const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const { parseEnv } = require("node:util");
const { listProfiles, folderProblems, createRunner } = require("./lib/launcher");
const { createVault } = require("./lib/vault");
const { readSavedTokens } = require("./lib/records");
const { accountFile, accountForm, resolveAccount, writeAccount, updateAccount, checkMaster, readEnv, setTheme } = require("./lib/account");
const { listThemes } = require("./lib/themes");
const { prepareDistribution } = require("./lib/distribute");

const iconPath = path.join(__dirname, "build", "icon.png");
const settingsFile = () => path.join(app.getPath("userData"), "launcher.json");

function readSettings() {
  try {
    return JSON.parse(fs.readFileSync(settingsFile(), "utf8"));
  } catch {
    return {};
  }
}

function saveSettings(patch) {
  fs.mkdirSync(path.dirname(settingsFile()), { recursive: true });
  fs.writeFileSync(settingsFile(), JSON.stringify({ ...readSettings(), ...patch }, null, 2));
}

const isProjectRoot = (folder) => Boolean(folder) && fs.existsSync(path.join(folder, "frontend", "package.json")) && fs.existsSync(path.join(folder, "server", "server.js"));

function projectRoot() {
  const saved = readSettings().projectRoot;
  const beside = app.isPackaged ? "" : path.resolve(__dirname, "..");
  return [saved, beside].find(isProjectRoot) || "";
}

let runner = null;
let runnerRoot = null;
function currentRunner() {
  const root = projectRoot();
  if (!runner || runnerRoot !== root) {
    if (runner) {
      runner.stopAll();
    }
    runner = createRunner({ root });
    runnerRoot = root;
  }
  return runner;
}

const savedFolders = () => (readSettings().folders || []).filter((folder) => typeof folder === "string");
const profiles = () => listProfiles(projectRoot(), savedFolders());

function profileById(id) {
  const profile = profiles().find((item) => item.id === id);
  if (!profile) {
    throw new Error("That customer is no longer in the list.");
  }
  return profile;
}

// Local development only: who the messaging API reports as logged in, chosen
// per profile so an admin can switch between a setup user and a normal user
// without editing the settings file. Kept in launcher.json, never in .env,
// so it is never part of a distribution or a Boomi build.
const LOGIN_USER = /^[^\s@]+@[^\s@]+$/;
const RECENT_LOGIN_USERS = 8;

const loginUsers = () => readSettings().loginUsers || {};

function loginChoice(id) {
  const saved = loginUsers()[id] || {};
  return {
    chosen: typeof saved.chosen === "string" ? saved.chosen : "",
    recent: (Array.isArray(saved.recent) ? saved.recent : []).filter((user) => typeof user === "string")
  };
}

function saveLoginChoice(id, chosen) {
  const { recent } = loginChoice(id);
  const next = chosen ? [chosen, ...recent.filter((user) => user !== chosen)].slice(0, RECENT_LOGIN_USERS) : recent;
  saveSettings({ loginUsers: { ...loginUsers(), [id]: { chosen, recent: next } } });
}

function currentVault() {
  const root = projectRoot();
  if (!root) {
    throw new Error("Choose the project folder first.");
  }
  return createVault({ root, folders: savedFolders() });
}

async function ask(message, detail, buttons) {
  const { response } = await dialog.showMessageBox(mainWindow, { type: "question", message, detail, buttons: [...buttons, "Cancel"], defaultId: buttons.length, cancelId: buttons.length });
  return response < buttons.length ? buttons[response] : null;
}

const describe = (rows) => rows.map((row) => `${row.rel}${row.savedBy ? `  (vault: ${row.savedAt.slice(0, 16).replace("T", " ")} UTC by ${row.savedBy})` : ""}`).join("\n");

let mainWindow = null;
const uiWindows = new Map(); // profile id -> BrowserWindow

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 820,
    height: 720,
    title: "Boomi Launcher",
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    webPreferences: { preload: path.join(__dirname, "preload-launcher.js"), contextIsolation: true, nodeIntegration: false, sandbox: true }
  });
  mainWindow.setMenuBarVisibility(false);
  mainWindow.webContents.on("will-navigate", (event) => event.preventDefault());
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  mainWindow.loadFile(path.join(__dirname, "public", "launcher.html"));
  // The launcher is what stops things, so closing it quits, even with customer
  // windows still open.
  mainWindow.on("closed", () => {
    mainWindow = null;
    app.quit();
  });
}

// The customer's UI in its own window. Each customer gets its own browser
// storage, so a reused port never shows one customer another one's data.
function openUi(profile, url) {
  const existing = uiWindows.get(profile.id);
  if (existing && !existing.isDestroyed()) {
    existing.loadURL(url);
    existing.focus();
    return;
  }
  const partition = `persist:customer-${crypto.createHash("sha256").update(profile.id).digest("hex").slice(0, 16)}`;
  const win = new BrowserWindow({
    width: 1100,
    height: 860,
    title: `${profile.name} - Boomi Settings`,
    webPreferences: { partition, contextIsolation: true, nodeIntegration: false, sandbox: true }
  });
  win.on("page-title-updated", (event) => {
    event.preventDefault();
    win.setTitle(`${profile.name} - Boomi Settings`);
  });
  // Sign-in popups (the UI opens them blank, then navigates) stay in the app.
  win.webContents.setWindowOpenHandler(() => ({ action: "allow" }));
  win.loadURL(url);
  win.on("closed", () => uiWindows.delete(profile.id));
  uiWindows.set(profile.id, win);
}

function closeUi(id) {
  const win = uiWindows.get(id);
  if (win && !win.isDestroyed()) {
    win.destroy();
  }
}

const handlers = {
  list() {
    const active = currentRunner();
    return {
      projectRoot: projectRoot(),
      lastId: readSettings().lastId || "",
      themes: listThemes(projectRoot()),
      profiles: profiles().map(({ envFile, folder, ...shown }) => ({ ...shown, login: loginChoice(shown.id), run: active.status(shown.id) }))
    };
  },

  async start({ id, skipProxy }) {
    const profile = profileById(id);
    saveSettings({ lastId: id });
    const result = await currentRunner().start(profile, { skipProxy: Boolean(skipProxy), loginUser: loginChoice(id).chosen });
    if (result.state === "running") {
      openUi(profile, result.url);
    }
    return result;
  },

  // user "" goes back to the settings file's BOOMI_VALIDATE_USER_ID. A running
  // profile restarts only its messaging API, then its window reloads.
  async "set-login-user"({ id, user }) {
    const profile = profileById(id);
    const chosen = String(user || "").trim();
    if (chosen && !LOGIN_USER.test(chosen)) {
      throw new Error("Enter an email address, or a device user like name@<account ID>.ABC123.");
    }
    saveLoginChoice(id, chosen === profile.user ? "" : chosen);
    const runner = currentRunner();
    if (runner.status(id).state !== "running") {
      return runner.status(id);
    }
    const result = await runner.switchUser(id, chosen || profile.user);
    const win = uiWindows.get(id);
    if (result.state === "running" && win && !win.isDestroyed()) {
      win.webContents.reloadIgnoringCache();
    }
    return result;
  },

  stop(id) {
    closeUi(id);
    currentRunner().stop(id);
  },

  open({ id, browser }) {
    const { url } = currentRunner().status(id);
    if (!url) {
      throw new Error("It is not running.");
    }
    if (browser) {
      shell.openExternal(url);
    } else {
      openUi(profileById(id), url);
    }
  },

  // Opens the settings file in a text editor. Tokens are typed there, not here.
  "edit-settings"(id) {
    const { envFile } = profileById(id);
    const [command, args] =
      process.platform === "darwin" ? ["open", ["-t", envFile]] : process.platform === "win32" ? ["notepad.exe", [envFile]] : ["xdg-open", [envFile]];
    spawn(command, args, { detached: true, stdio: "ignore" }).unref();
  },

  // The saved customer tokens, decrypted, shown only when asked for. Uses the
  // machine's certificates and the file's proxy, like the customer's own run.
  async "show-tokens"({ id, accountId, skipProxy }) {
    const env = parseEnv(fs.readFileSync(profileById(id).envFile, "utf8"));
    const proxy = skipProxy ? "" : env.VITE_CORPORATE_PROXY_URL || "";
    const reader = session.fromPartition(proxy ? "token-reader-proxy" : "token-reader");
    await reader.setProxy(proxy ? { proxyRules: proxy } : { mode: "system" });
    return readSavedTokens({ env, accountId, fetchImpl: (url, options) => reader.fetch(url, options) });
  },

  // Saves the look for a project profile; a running one restarts to show it.
  async "set-theme"({ id, theme }) {
    const profile = profileById(id);
    if (profile.kind !== "env") {
      throw new Error("A customer folder has its own look (its index.css), not a theme from here.");
    }
    setTheme(profile.envFile, theme, listThemes(projectRoot()));
    const running = currentRunner().status(id).state;
    if (running === "running" || running === "starting") {
      handlers.stop(id);
      return handlers.start({ id });
    }
    return null;
  },

  // The "Token & settings" form. id: the customer to change, or empty for a new
  // project profile. Never returns a saved secret.
  "account-form"(id) {
    const root = projectRoot();
    if (!root) {
      throw new Error("Choose the project folder first.");
    }
    return accountForm(root, id ? profileById(id).envFile : "");
  },

  // Signs in to the master account with what is typed (a blank token uses the
  // saved one), through the file's proxy unless told to skip it.
  async "account-check"({ id, values, skipProxy }) {
    const existing = id ? readEnv(profileById(id).envFile) : {};
    const { values: resolved } = resolveAccount(values || {}, existing);
    const missing = ["VITE_BOOMI_MASTER_ACCOUNT_ID", "VITE_BOOMI_MASTER_USER_EMAIL", "VITE_BOOMI_MASTER_API_TOKEN"].filter((key) => !resolved[key]);
    if (missing.length) {
      return { ok: false, message: "Fill in the master account ID, user email and API token first." };
    }
    const proxy = skipProxy ? "" : resolved.VITE_CORPORATE_PROXY_URL;
    const checker = session.fromPartition(proxy ? "account-check-proxy" : "account-check");
    await checker.setProxy(proxy ? { proxyRules: proxy } : { mode: "system" });
    return checkMaster(resolved, (url, options) => checker.fetch(url, options));
  },

  // Writes the settings file (old one kept as a backup), then starts it if asked.
  async "account-save"({ id: existingId, name, values, start }) {
    const root = projectRoot();
    if (!root) {
      throw new Error("Choose the project folder first.");
    }
    const profile = existingId ? profileById(existingId) : null;
    const target = profile ? profile.location : accountFile(name);
    if (!profile && fs.existsSync(path.join(root, target))) {
      throw new Error(`${target} already exists. Use "Token & settings…" on its card to change it.`);
    }
    const id = profile ? profile.id : `env:${target}`;
    // Written first: a refused value leaves a running customer alone.
    const written =
      profile && profile.kind === "folder"
        ? updateAccount(profile.envFile, values || {}, { backupDir: path.join(app.getPath("userData"), "settings-backups") })
        : writeAccount(root, target, values || {}, { name: name || "" });
    const wasRunning = ["running", "starting"].includes(currentRunner().status(id).state);
    if (wasRunning) {
      handlers.stop(id);
    }
    const tokenTyped = Boolean(String((values || {}).VITE_BOOMI_MASTER_API_TOKEN || "").trim());
    const result = { file: profile && profile.kind === "folder" ? `${profile.name}/.env` : target, backup: written.backup, id, tokenChanged: Boolean(profile) && tokenTyped };
    if (start || wasRunning) {
      result.run = await handlers.start({ id });
    }
    return result;
  },

  // The Customer Sync window (customer folders, template, new customer) as its
  // own process, so closing either window leaves the other alone.
  "open-sync"() {
    const args = app.isPackaged ? ["--sync"] : [app.getAppPath(), "--sync"];
    const env = { ...process.env };
    delete env.ELECTRON_RUN_AS_NODE;
    spawn(process.execPath, args, { detached: true, stdio: "ignore", env }).unref();
  },

  // A ready-to-run copy for this company, for a customer's computer: frontend,
  // server, its settings and its theme. The folder holds secrets: zip it, send
  // it, then delete it.
  async "prepare-distribution"(id) {
    const profile = profileById(id);
    if (profile.kind !== "env") {
      throw new Error("A customer folder is already a copy of its own: zip that folder instead (without node_modules).");
    }
    const picked = await dialog.showOpenDialog(mainWindow, {
      title: `Where should the copy for ${profile.name} go?`,
      buttonLabel: "Put the copy here",
      defaultPath: app.getPath("desktop"),
      properties: ["openDirectory", "createDirectory"]
    });
    if (picked.canceled) {
      return null;
    }
    const result = prepareDistribution({ root: projectRoot(), envFile: profile.envFile, theme: profile.theme, dest: picked.filePaths[0], name: profile.name });
    shell.showItemInFolder(path.join(result.dir, "START-HERE.md"));
    return { dir: result.dir, count: result.files.length, theme: profile.theme };
  },

  "copy-text"(text) {
    clipboard.writeText(String(text));
  },

  async "add-folder"() {
    const picked = await dialog.showOpenDialog(mainWindow, { title: "Customer folder (holds custom-ui-app and custom-messaging-api)", properties: ["openDirectory"] });
    if (picked.canceled) {
      return null;
    }
    const folder = picked.filePaths[0];
    const problems = folderProblems(folder);
    if (problems.length) {
      throw new Error(`Not a customer folder: ${problems.join(", ")}.`);
    }
    saveSettings({ folders: [...new Set([...savedFolders(), folder])] });
    return folder;
  },

  "remove-folder"(id) {
    handlers.stop(id);
    saveSettings({ folders: savedFolders().filter((folder) => `folder:${folder}` !== id) });
  },

  "vault-status": () => currentVault().status(),

  async "vault-save"() {
    const vault = currentVault();
    const before = await vault.status();
    const changing = before.rows.filter((row) => row.state === "only here" || row.state === "differs");
    if (!changing.length) {
      return { ...before, saved: [] };
    }
    const replaced = changing.filter((row) => row.state === "differs");
    const detail =
      `Uploaded encrypted to your private AWS vault:\n${describe(changing)}` +
      (replaced.length ? "\n\nFiles that differ replace the vault copy (the vault keeps older versions)." : "");
    return (await ask("Save these settings files to the vault?", detail, ["Save to vault"])) ? vault.save() : null;
  },

  async "vault-load"() {
    const vault = currentVault();
    const before = await vault.status();
    // Customer folders only in the vault are made under one parent folder,
    // asked for once and remembered.
    const missing = before.rows.filter((row) => row.folder && row.state === "only in vault");
    let customersDir = readSettings().customersDir || "";
    if (missing.length && !(customersDir && fs.existsSync(customersDir))) {
      const picked = await dialog.showOpenDialog(mainWindow, {
        title: `Where should the customer folders go? (${missing.map((row) => row.rel.split("/")[1]).join(", ")})`,
        buttonLabel: "Put customer folders here",
        defaultPath: path.dirname(projectRoot()),
        properties: ["openDirectory", "createDirectory"]
      });
      customersDir = picked.canceled ? "" : picked.filePaths[0];
      if (customersDir) {
        saveSettings({ customersDir });
      }
    }
    const different = before.rows.filter((row) => !row.folder && row.state === "differs");
    let replace = false;
    if (different.length) {
      const choice = await ask(
        "Some files here differ from the vault",
        `${describe(different)}\n\n"Use the vault copy" keeps yours as a .bak file. "Keep mine" saves the vault copy next to yours as .from-vault.`,
        ["Use the vault copy", "Keep mine"]
      );
      if (!choice) {
        return null;
      }
      replace = choice === "Use the vault copy";
    }
    const result = await vault.load({ replace, customersDir });
    if (result.added.length) {
      saveSettings({ folders: [...new Set([...savedFolders(), ...result.added])] });
    }
    return result;
  },

  async "pick-project"() {
    const picked = await dialog.showOpenDialog(mainWindow, { title: "Project folder (holds frontend and server)", properties: ["openDirectory"] });
    if (picked.canceled) {
      return null;
    }
    if (!isProjectRoot(picked.filePaths[0])) {
      throw new Error("That folder has no frontend and server folders.");
    }
    saveSettings({ projectRoot: picked.filePaths[0] });
    return picked.filePaths[0];
  }
};

for (const [name, handler] of Object.entries(handlers)) {
  ipcMain.handle(`launcher:${name}`, (_event, args) => handler(args));
}

app.whenReady().then(() => {
  if (process.platform === "darwin" && app.dock && fs.existsSync(iconPath)) {
    app.dock.setIcon(iconPath);
  }
  createWindow();
});
app.on("before-quit", () => runner && runner.stopAll());
for (const signal of ["SIGINT", "SIGTERM"]) {
  process.on(signal, () => app.quit());
}
