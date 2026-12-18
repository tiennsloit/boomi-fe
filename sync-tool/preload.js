"use strict";
const { contextBridge, ipcRenderer } = require("electron");

// Page calls -> handler names in main.js (same list as lib/web.js; the sandboxed
// preload cannot load local files, so it is repeated here).
const API_NAMES = {
  defaults: "defaults",
  pickFolder: "pick-folder",
  compare: "compare",
  exportBundle: "export",
  reveal: "reveal",
  templateInfo: "template-info",
  templatePublish: "template-publish",
  templateLoad: "template-load",
  newRecordKey: "new-record-key",
  envFromFolder: "env-from-folder",
  envCopyClear: "env-copy-clear",
  createCustomer: "customer-create",
  testStart: "customer-test-start",
  testStatus: "customer-test-status",
  openWeb: "web-open"
};

const api = { isWeb: false };
for (const [method, name] of Object.entries(API_NAMES)) {
  api[method] = (args) => ipcRenderer.invoke(name, args);
}
contextBridge.exposeInMainWorld("syncApi", api);
