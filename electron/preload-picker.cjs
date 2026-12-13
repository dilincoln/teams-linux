// Preload for the screen sharing picker (Windows).
const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("picker", {
  onSources: (listener) => ipcRenderer.on("sources", (_e, sources) => listener(sources)),
  pick: (id) => ipcRenderer.send("picker-pick", id),
});
