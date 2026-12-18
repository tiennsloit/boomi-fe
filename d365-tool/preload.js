const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("launcher", { openTool: () => ipcRenderer.send("open-tool") });
