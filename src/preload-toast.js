"use strict";
const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("lingganToast", {
  onClick: () => ipcRenderer.send("toast:click"),
  onShow: (callback) => {
    ipcRenderer.on("toast:show", (event, payload) => callback(payload));
  },
});
