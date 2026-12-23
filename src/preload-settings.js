"use strict";
const { contextBridge, ipcRenderer } = require("electron");

const invoke = (channel, ...args) => ipcRenderer.invoke(channel, ...args);

contextBridge.exposeInMainWorld("linggan", {
  getState: () => invoke("settings:get-state"),
  setHotkeys: (hotkeys) => invoke("settings:set-hotkeys", hotkeys),
  setDefaultType: (type) => invoke("settings:set-default-type", type),
  chooseTarget: (mode) => invoke("settings:choose-target", mode),
  openTarget: () => invoke("settings:open-target"),
  openFolder: () => invoke("settings:open-folder"),
  openDataFolder: () => invoke("settings:open-data-folder"),
  openScreenPermission: () => invoke("settings:open-screen-permission"),
  retry: () => invoke("settings:retry"),
  startSession: (kind) => invoke("settings:start-session", kind),
  setAutoLaunch: (enabled) => invoke("settings:set-auto-launch", enabled),
  openLog: () => invoke("settings:open-log"),
  onState: (callback) => {
    ipcRenderer.on("state:update", (event, state) => callback(state));
  },
  onSection: (callback) => {
    ipcRenderer.on("settings:section", (event, section) => callback(section));
  },
});
