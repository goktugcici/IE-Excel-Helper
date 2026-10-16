const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
    openFile: () => ipcRenderer.invoke('dialog:openFile'),
    saveFile: (defaultName) => ipcRenderer.invoke('dialog:saveFile', defaultName),
    showSaveDialog: (options) => ipcRenderer.invoke('dialog:showSaveDialog', options),
    selectDirectory: () => ipcRenderer.invoke('dialog:selectDirectory'),
    readFile: (filePath) => ipcRenderer.invoke('excel:readFile', filePath),
    writeFile: (filePath, sheetName, dataMatrix, lang) => ipcRenderer.invoke('excel:writeFile', { filePath, sheetName, dataMatrix, lang }),
    generateTemplate: (templateKey, filePath) => ipcRenderer.invoke('excel:generateTemplate', { templateKey, filePath }),
    exportSpecializedReport: (reportType, filePath, data, lang) => ipcRenderer.invoke('excel:exportSpecializedReport', { reportType, filePath, data, lang }),

    // Shell & App
    openExternal: (url) => ipcRenderer.invoke('shell:openExternal', url),
    showItemInFolder: (fullPath) => ipcRenderer.invoke('shell:showItemInFolder', fullPath),
    getAppVersion: () => ipcRenderer.invoke('app:getVersion'),
    
    // electron-store handlers
    storeGet: (key) => ipcRenderer.invoke('store:get', key),
    storeSet: (key, val) => ipcRenderer.invoke('store:set', key, val),

    // License handlers (Lisans doğrulama)
    getLicenseStatus: () => ipcRenderer.invoke('license:getStatus'),
    activateLicense: (key) => ipcRenderer.invoke('license:activate', key),
    deactivateLicense: () => ipcRenderer.invoke('license:deactivate'),
    checkLicense: () => ipcRenderer.invoke('license:periodicCheck'),
    
    // Helper to identify desktop context
    isDesktop: true
});
