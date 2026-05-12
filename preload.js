const { contextBridge, ipcRenderer } = require('electron');

// 暴露安全的API给渲染进程
contextBridge.exposeInMainWorld('electronAPI', {
  // 文件操作
  selectFile: (options) => ipcRenderer.invoke('select-file', options),
  saveFile: (options) => ipcRenderer.invoke('save-file', options),
  readFile: (filePath) => ipcRenderer.invoke('read-file', filePath),
  writeFile: (filePath, content, type) => ipcRenderer.invoke('write-file', filePath, content, type),

  // 数据存储
  saveData: (key, data) => ipcRenderer.invoke('save-data', key, data),
  getData: (key) => ipcRenderer.invoke('get-data', key),
  clearData: (key) => ipcRenderer.invoke('clear-data', key),

  // 平台配置
  getPlatformConfig: (platform) => ipcRenderer.invoke('get-platform-config', platform),

  // 日志
  log: (message) => ipcRenderer.send('log-message', message),

  // Excel支持
  getXlsxPath: () => ipcRenderer.invoke('get-xlsx-path')
});
