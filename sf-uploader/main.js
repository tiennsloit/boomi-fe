// Electron launcher: starts the local uploader server and shows a button that opens it.
const { app, BrowserWindow, ipcMain } = require("electron");
const path = require("node:path");

const PORT = process.env.PORT || 3737;
const TOOL_URL = `http://127.0.0.1:${PORT}`;

let toolWin = null;

function startServer() {
  try {
    require("./server.js"); // listens on 127.0.0.1:PORT
  } catch (e) {
    console.error("Server failed to start:", e.message);
  }
}

function createLauncher() {
  const win = new BrowserWindow({
    width: 420,
    height: 260,
    resizable: false,
    title: "Salesforce Tools",
    webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true },
  });
  win.setMenuBarVisibility(false);
  win.loadFile(path.join(__dirname, "launcher.html"));
}

ipcMain.on("open-oauth-tool", () => {
  if (toolWin && !toolWin.isDestroyed()) return toolWin.focus();
  toolWin = new BrowserWindow({ width: 760, height: 860, title: "OAuth2 Test Tool" });
  toolWin.loadURL(TOOL_URL);
});

app.whenReady().then(() => {
  startServer();
  createLauncher();
  app.on("activate", () => BrowserWindow.getAllWindows().length === 0 && createLauncher());
});

app.on("window-all-closed", () => app.quit());
