const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('studentForm', {
    export: link => ipcRenderer.invoke('students:export', link),
    onProgress: callback => ipcRenderer.on('students:progress', (_event, percent) => callback(percent)),
});
