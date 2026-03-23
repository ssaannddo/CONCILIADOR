const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("api", {
  pickFile: (opts) => ipcRenderer.invoke("pick-file", opts),
  pickSave: (opts) => ipcRenderer.invoke("pick-save", opts),
  run: (payload) => ipcRenderer.invoke("run", payload),
  openPath: (payload) => ipcRenderer.invoke("open-path", payload)
});