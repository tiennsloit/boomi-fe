"use strict";
// Electron shell around lib/. All file, S3 and Boomi work happens here in the
// main process. The window reaches it through preload.js; the web version
// ("Use web instead") reaches the very same handlers over a localhost-only
// HTTP server (lib/web.js).

// "--launcher" is the other window in this app: choose a customer and run it.
// The packaged app (the DMG) opens the launcher unless started with --sync;
// the launcher's "Customer Sync…" button does that.
const wantsLauncher =
  process.argv.includes("--launcher") || (require("electron").app.isPackaged && !process.argv.includes("--sync") && !process.argv.includes("--web"));
if (wantsLauncher) {
  require("./launcher-main");
  return;
}

const { app, BrowserWindow, ipcMain, dialog, shell } = require("electron");
const fs = require("node:fs");
const path = require("node:path");
const { loadMap, loadGuardWords, frontendOnly, DEFAULT_TEMPLATE_STORE } = require("./lib/config");
const sync = require("./lib/sync");
const template = require("./lib/template");
const s3 = require("./lib/s3");
const { ENV_GROUPS, ALL_FIELDS } = require("./lib/env-fields");
const { startWebServer } = require("./lib/web");
const customerTest = require("./lib/customer-test");

const toolDir = __dirname;
// Run from the project folder, the source is the folder above this one. In the
// packaged app there is no such folder, so the user picks it once and it is
// remembered; the optional sync-map.json / guard.local.json then live in the
// app's data folder instead.
const defaultSource = app.isPackaged ? "" : path.resolve(toolDir, "..");
const configDir = () => (app.isPackaged ? app.getPath("userData") : toolDir);
const iconPath = path.join(__dirname, "build", "icon.png");

const settingsFile = () => path.join(app.getPath("userData"), "settings.json");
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

function isFolder(folder) {
  try {
    return typeof folder === "string" && fs.statSync(folder).isDirectory();
  } catch {
    return false;
  }
}

function loadUsableMap(onlyFrontend = false) {
  const loaded = loadMap(configDir());
  if (loaded.problems.length) {
    throw new Error(`The sync map (${loaded.source}) is not usable: ${loaded.problems.join(" ")}`);
  }
  return onlyFrontend ? { ...loaded, map: frontendOnly(loaded.map) } : loaded;
}

let mainWindow = null;
function createWindow() {
  mainWindow = new BrowserWindow({
    width: 980,
    height: 780,
    title: "Boomi Customer Sync",
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true, nodeIntegration: false, sandbox: true }
  });
  mainWindow.setMenuBarVisibility(false);
  mainWindow.webContents.on("will-navigate", (event) => event.preventDefault());
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  mainWindow.loadFile(path.join(__dirname, "public", "index.html"));
  mainWindow.on("closed", () => {
    mainWindow = null;
  });
}

// Dialogs: attached to the app window when there is one (web mode may have none).
const dialogParent = () => (mainWindow && !mainWindow.isDestroyed() ? mainWindow : undefined);

// ---- Customer template (private S3 bucket) and new customers ----

const storeFrom = (input) => {
  const store = { ...DEFAULT_TEMPLATE_STORE, ...(input || {}) };
  saveSettings({ templateStore: { bucket: store.bucket, region: store.region, profile: store.profile } });
  return store;
};

let loadedTemplate = null; // { zip } kept between "load" and "create"
// Values read from another customer's .env ("Copy settings from a folder").
// They stay here in the main process and go straight into the new .env; the
// page only learns which settings were filled.
let copiedEnv = { folder: "", values: {} };

let web = null; // { url, close }

const handlers = {
  defaults() {
    const settings = readSettings();
    const { map, source, problems } = loadMap(configDir());
    return {
      sourceRoot: isFolder(settings.sourceRoot) ? settings.sourceRoot : defaultSource,
      targetRoot: isFolder(settings.targetRoot) ? settings.targetRoot : "",
      outDir: settings.outDir || app.getPath("desktop"),
      version: app.getVersion(),
      mapName: map.name,
      mapSource: source,
      mapProblems: problems,
      files: map.files,
      guardWords: loadGuardWords(configDir()).length,
      templateStore: { ...DEFAULT_TEMPLATE_STORE, ...(settings.templateStore || {}) },
      customerParent: isFolder(settings.customerParent) ? settings.customerParent : path.dirname(defaultSource || app.getPath("documents")),
      webUrl: web ? web.url : ""
    };
  },

  async "pick-folder"(title) {
    const result = await dialog.showOpenDialog(dialogParent(), { title, properties: ["openDirectory", "createDirectory"] });
    return result.canceled ? null : result.filePaths[0];
  },

  compare({ sourceRoot, targetRoot, frontendOnly: onlyFrontend }) {
    if (!isFolder(sourceRoot)) {
      throw new Error("The source folder does not exist.");
    }
    const { map } = loadUsableMap(Boolean(onlyFrontend));
    saveSettings({ sourceRoot });
    if (!targetRoot) {
      return { rows: sync.compare(sourceRoot, null, map), check: null };
    }
    if (!isFolder(targetRoot)) {
      throw new Error("The customer folder does not exist.");
    }
    saveSettings({ targetRoot });
    return { rows: sync.compare(sourceRoot, targetRoot, map), check: sync.checkTarget(sourceRoot, targetRoot, map) };
  },

  export({ sourceRoot, targetRoot, outDir, all, frontendOnly: onlyFrontend }) {
    if (!isFolder(sourceRoot) || !isFolder(outDir)) {
      throw new Error("Pick a source folder and an output folder that exist.");
    }
    const { map } = loadUsableMap(Boolean(onlyFrontend));
    const rows = targetRoot && isFolder(targetRoot) ? sync.compare(sourceRoot, targetRoot, map) : null;
    const result = sync.exportBundle(sourceRoot, map, outDir, { rows, all: Boolean(all), guardWords: loadGuardWords(configDir()) });
    saveSettings({ outDir });
    return { bundleDir: result.bundleDir, zipPath: result.zipPath, files: result.manifest.files.map(({ target, bytes }) => ({ target, bytes })) };
  },

  reveal(target) {
    if (typeof target === "string" && fs.existsSync(target)) {
      shell.showItemInFolder(target);
    }
  },

  "template-info": (store) => s3.templateInfo(storeFrom(store)),

  async "template-publish"(storeInput) {
    const store = storeFrom(storeInput);
    const picked = await dialog.showOpenDialog(dialogParent(), { title: "Customer folder to make the template from", properties: ["openDirectory"] });
    if (picked.canceled) {
      return null;
    }
    const folder = picked.filePaths[0];
    const { map } = loadUsableMap();
    const sourceRoot = readSettings().sourceRoot || defaultSource;
    const built = template.buildTemplate(folder, map, { sourceCommit: sourceRoot ? sync.gitCommit(sourceRoot) : "unknown" });
    const answer = await dialog.showMessageBox(dialogParent(), {
      type: "question",
      buttons: ["Upload", "Cancel"],
      defaultId: 1,
      cancelId: 1,
      message: `Replace the customer template with ${path.basename(folder)}?`,
      detail:
        `${built.files.length} files (${Math.round(built.zip.length / 1024)} KB zipped) go to s3://${store.bucket}/${store.key}.\n\n` +
        "Left out: .env files, node_modules, build output, backups and old leftovers. " +
        "The previous template is kept as an older version in the bucket."
    });
    if (answer.response !== 0) {
      return null;
    }
    const result = await s3.uploadTemplate(store, built.zip, built.info);
    return { ...result, files: built.files.length, folder };
  },

  async "template-load"(storeInput) {
    const store = storeFrom(storeInput);
    const { map } = loadUsableMap();
    const downloaded = await s3.downloadTemplate(store);
    const parsed = template.readTemplate(downloaded.zip);
    const css = parsed.files.find((file) => file.name === map.themeFile);
    loadedTemplate = { zip: downloaded.zip };
    copiedEnv = { folder: "", values: {} };
    return {
      files: parsed.files.length,
      createdAt: parsed.info.createdAt || downloaded.lastModified,
      colors: css ? template.readThemeColors(css.data.toString("utf8")) : [],
      groups: ENV_GROUPS
    };
  },

  "new-record-key": () => template.newRecordKey(),

  // Reads another customer folder's .env for the settings the form knows.
  // Returns only the names that were found.
  "env-from-folder"(folder) {
    if (!isFolder(folder)) {
      throw new Error("That folder does not exist.");
    }
    const text = fs.readFileSync(path.join(folder, ".env"), "utf8");
    const values = {};
    for (const line of text.split(/\r?\n/)) {
      const match = line.match(/^\s*([A-Za-z0-9_]+)\s*=\s*(.*?)\s*$/);
      if (!match || line.trim().startsWith("#")) {
        continue;
      }
      const value = match[2].replace(/^'(.*)'$|^"(.*)"$/, (_m, a, b) => (a !== undefined ? a : b));
      if (value && ALL_FIELDS.some((field) => field.key === match[1] && !field.noCopy)) {
        values[match[1]] = value;
      }
    }
    copiedEnv = { folder, values };
    return { folder, keys: Object.keys(values) };
  },

  "env-copy-clear"() {
    copiedEnv = { folder: "", values: {} };
    return true;
  },

  "customer-create"(args) {
    if (!loadedTemplate) {
      throw new Error("Load the template first.");
    }
    const { map } = loadUsableMap();
    const sourceRoot = isFolder(args.sourceRoot) ? args.sourceRoot : "";
    // What was typed wins over what was copied from another folder.
    const env = { ...copiedEnv.values };
    for (const [key, value] of Object.entries(args.env || {})) {
      if (typeof value === "string" && value.trim()) {
        env[key] = value;
      }
    }
    const result = template.createCustomer({
      templateZip: loadedTemplate.zip,
      parentDir: args.parentDir,
      folderName: args.folderName,
      customerName: args.customerName,
      env,
      colors: args.colors,
      sourceRoot,
      map,
      copyLatest: Boolean(args.copyLatest)
    });
    copiedEnv = { folder: "", values: {} };
    saveSettings({ customerParent: args.parentDir });
    return result;
  },

  // Runs the folder's own UI on free localhost ports and its self-test.
  "customer-test-start": ({ folder, cleanup }) => {
    if (!isFolder(folder)) {
      throw new Error("That customer folder does not exist.");
    }
    return customerTest.start(folder, { cleanup: cleanup !== false });
  },
  "customer-test-status": (jobId) => customerTest.status(jobId),

  async "web-open"() {
    if (!web) {
      web = await startWebServer({ handlers, publicDir: path.join(__dirname, "public"), port: Number(process.env.SYNC_WEB_PORT) || 5300 });
    }
    await shell.openExternal(web.url);
    return { url: web.url };
  }
};

for (const [name, handler] of Object.entries(handlers)) {
  ipcMain.handle(name, (_event, args) => handler(args));
}

app.whenReady().then(async () => {
  if (process.platform === "darwin" && app.dock && fs.existsSync(iconPath)) {
    app.dock.setIcon(iconPath); // when run with npm start; the packaged app carries its own icon
  }
  if (process.argv.includes("--web")) {
    // npm run web: no window, just the browser version.
    await handlers["web-open"]();
    console.log(`Boomi Customer Sync (web): ${web.url}`);
    return;
  }
  createWindow();
});
app.on("activate", () => {
  if (!mainWindow && app.isReady()) {
    createWindow();
  }
});
app.on("window-all-closed", () => {
  // Keep serving the browser version while it is open.
  if (!web) {
    app.quit();
  }
});
app.on("before-quit", () => {
  customerTest.stopAll();
  if (web) {
    web.close();
  }
});
