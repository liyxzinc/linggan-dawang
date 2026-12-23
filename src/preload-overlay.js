"use strict";
const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("linggan", {
  save: (payload) => ipcRenderer.invoke("overlay:save", payload),
  cancel: () => ipcRenderer.send("overlay:cancel"),
  chooseTarget: () => ipcRenderer.send("overlay:choose-target"),
  ready: () => ipcRenderer.send("overlay:ready"),
  resizeWindow: (height) => ipcRenderer.send("overlay:resize", height),
  setImeMode: (active) => ipcRenderer.send("overlay:ime-mode", !!active),
  log: (...args) => ipcRenderer.send("overlay:log", ...args),
  onInit: (callback) => {
    ipcRenderer.on("overlay:init", (event, payload) => callback(payload));
  },
  onState: (callback) => {
    ipcRenderer.on("overlay:state", (event, state) => callback(state));
  },
});
