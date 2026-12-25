"use strict";
const { contextBridge, ipcRenderer } = require("electron");

const call = (name) => (args) => ipcRenderer.invoke(`launcher:${name}`, args);

contextBridge.exposeInMainWorld("launcher", {
  list: call("list"),
  start: call("start"),
  stop: call("stop"),
  open: call("open"),
  editSettings: call("edit-settings"),
  addFolder: call("add-folder"),
  removeFolder: call("remove-folder"),
  pickProject: call("pick-project"),
  showTokens: call("show-tokens"),
  copyText: call("copy-text"),
  prepareDistribution: call("prepare-distribution"),
  openSync: call("open-sync"),
  setTheme: call("set-theme"),
  setLoginUser: call("set-login-user"),
  accountForm: call("account-form"),
  accountCheck: call("account-check"),
  accountSave: call("account-save"),
  vaultStatus: call("vault-status"),
  vaultSave: call("vault-save"),
  vaultLoad: call("vault-load")
});
