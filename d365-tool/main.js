// Electron launcher: starts the local server and shows a button that opens it.
const { app, BrowserWindow, ipcMain, dialog, shell } = require("electron");
const path = require("node:path");

const PORT = process.env.PORT || 3838;
const TOOL_URL = `http://127.0.0.1:${PORT}`;
let toolWin = null;

function createLauncher() {
  const win = new BrowserWindow({ width: 420, height: 260, resizable: false, title: "Microsoft Tools", webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true } });
  win.setMenuBarVisibility(false);
  win.loadFile(path.join(__dirname, "launcher.html"));
}

ipcMain.on("open-tool", () => {
  if (toolWin && !toolWin.isDestroyed()) return toolWin.focus();
  toolWin = new BrowserWindow({ width: 800, height: 900, title: "Dynamics 365 + SharePoint Tool" });
  // Links to Entra / Microsoft sign-in open in the default browser (where you are already signed in), never inside the app.
  toolWin.webContents.setWindowOpenHandler(({ url }) => {
    try { const u = new URL(url); if (u.protocol === "https:") shell.openExternal(u.toString()); } catch {}
    return { action: "deny" };
  });
  toolWin.loadURL(TOOL_URL);
});

// Start the local server. If the port is taken by another copy of this tool, reuse it; otherwise explain and quit.
async function startServer() {
  let r;
  try { r = await require("./server.js").ready; } catch (e) { r = { ok: false, error: e }; }
  if (r.ok) return true;
  if (r.error && r.error.code === "EADDRINUSE") {
    try {
      const j = await (await fetch(`${TOOL_URL}/api/defaults`)).json();
      if (j && Array.isArray(j.profiles)) return true; // the same tool is already serving this port
    } catch {}
    dialog.showErrorBox("Port in use", `Port ${PORT} is already used by another program, so the tool cannot start.\n\nQuit that program and open the app again. (Browser login uses http://localhost:${PORT}/callback, so keep this port if you use that flow.)`);
    return false;
  }
  dialog.showErrorBox("Server failed to start", String((r.error && r.error.message) || r.error));
  return false;
}

app.whenReady().then(async () => {
  // dev (npm start): show the app icon in the Dock; the packaged app gets it from the bundle
  const devIcon = path.join(__dirname, "build", "icon.png");
  if (process.platform === "darwin" && app.dock && require("node:fs").existsSync(devIcon)) app.dock.setIcon(devIcon);
  if (!(await startServer())) return app.quit();
  createLauncher();
  app.on("activate", () => BrowserWindow.getAllWindows().length === 0 && createLauncher());
});
app.on("window-all-closed", () => app.quit());
