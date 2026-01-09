const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('api', {
    openFile: () => ipcRenderer.invoke('dialog:openFile'),
    loadGuiren: (paths) => ipcRenderer.invoke('import:guiren', paths),
    loadXinhua: (paths) => ipcRenderer.invoke('import:xinhua', paths),
    exportJson: () => ipcRenderer.invoke('json:export'),
    importJson: () => ipcRenderer.invoke('json:import'),
    
    findSwaps: (data) => ipcRenderer.invoke('algo:findSwaps', data),
    getFree: (data) => ipcRenderer.invoke('algo:getFree', data),
    getSchedule: (data) => ipcRenderer.invoke('algo:getSchedule', data),
    getClasses: (data) => ipcRenderer.invoke('algo:getClasses', data),
    
    // 🔥 新增排名功能介面
    getRank: (data) => ipcRenderer.invoke('algo:getRank', data)
});