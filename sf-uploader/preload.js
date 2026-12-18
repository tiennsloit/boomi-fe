const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("launcher", { openOAuthTool: () => ipcRenderer.send("open-oauth-tool") });
