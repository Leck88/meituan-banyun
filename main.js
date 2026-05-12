const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1200,
    height: 800,
    minWidth: 900,
    minHeight: 600,
    title: '外卖商家数据搬运工具',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow.loadFile('index.html');
}

app.whenReady().then(() => {
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});

// ============ 文件处理 API ============

ipcMain.handle('select-file', async (event, options) => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: options?.title || '选择文件',
    filters: options?.filters || [
      { name: '数据文件', extensions: ['json', 'csv', 'xlsx', 'xls'] },
      { name: 'JSON', extensions: ['json'] },
      { name: 'CSV', extensions: ['csv'] },
      { name: 'Excel', extensions: ['xlsx', 'xls'] },
      { name: '所有文件', extensions: ['*'] }
    ],
    properties: ['openFile']
  });

  if (result.canceled) {
    return { success: false, canceled: true };
  }

  return { success: true, filePath: result.filePaths[0] };
});

ipcMain.handle('save-file', async (event, options) => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: options?.title || '保存文件',
    defaultPath: options?.defaultPath || 'data.json',
    filters: options?.filters || [
      { name: 'JSON', extensions: ['json'] },
      { name: 'CSV', extensions: ['csv'] },
      { name: 'Excel', extensions: ['xlsx'] }
    ]
  });

  if (result.canceled) {
    return { success: false, canceled: true };
  }

  return { success: true, filePath: result.filePath };
});

ipcMain.handle('read-file', async (event, filePath) => {
  try {
    const ext = path.extname(filePath).toLowerCase();
    const data = fs.readFileSync(filePath);

    if (ext === '.xlsx' || ext === '.xls') {
      return { success: true, type: 'excel', data: data.toString('base64') };
    } else {
      return { success: true, type: 'text', data: data.toString('utf-8') };
    }
  } catch (err) {
    return { success: false, message: err.message };
  }
});

ipcMain.handle('write-file', async (event, filePath, content, type) => {
  try {
    if (type === 'base64') {
      fs.writeFileSync(filePath, Buffer.from(content, 'base64'));
    } else {
      fs.writeFileSync(filePath, content, 'utf-8');
    }
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
});

ipcMain.handle('get-xlsx-path', async () => {
  const xlsxPath = path.join(__dirname, 'node_modules', 'xlsx', 'dist', 'xlsx.full.min.js');
  if (fs.existsSync(xlsxPath)) {
    return { success: true, path: xlsxPath };
  }
  return { success: false };
});

// ============ 数据存储 API ============

const dataStorePath = path.join(__dirname, 'data_store.json');

ipcMain.handle('save-data', async (event, key, data) => {
  try {
    let store = {};
    if (fs.existsSync(dataStorePath)) {
      store = JSON.parse(fs.readFileSync(dataStorePath, 'utf-8'));
    }
    store[key] = data;
    fs.writeFileSync(dataStorePath, JSON.stringify(store, null, 2), 'utf-8');
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
});

ipcMain.handle('get-data', async (event, key) => {
  try {
    if (!fs.existsSync(dataStorePath)) {
      return { success: true, data: null };
    }
    const store = JSON.parse(fs.readFileSync(dataStorePath, 'utf-8'));
    return { success: true, data: store[key] || null };
  } catch (err) {
    return { success: false, message: err.message };
  }
});

ipcMain.handle('clear-data', async (event, key) => {
  try {
    if (fs.existsSync(dataStorePath)) {
      const store = JSON.parse(fs.readFileSync(dataStorePath, 'utf-8'));
      if (key) {
        delete store[key];
      } else {
        store = {};
      }
      fs.writeFileSync(dataStorePath, JSON.stringify(store, null, 2), 'utf-8');
    }
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
});

ipcMain.handle('get-platform-config', async (event, platform) => {
  const configs = {
    meituan: {
      name: '美团外卖',
      color: '#FFD700',
      exportTip: '商家后台 → 商品管理 → 导出全部商品',
      importTip: '商家后台 → 商品管理 → 批量导入'
    },
    taobao: {
      name: '淘宝闪购',
      color: '#FF5000',
      exportTip: '千牛工作台 → 商品管理 → 导出商品',
      importTip: '千牛工作台 → 商品管理 → 批量导入'
    },
    jd: {
      name: '京东到家',
      color: '#E1251B',
      exportTip: '商家后台 → 商品管理 → 导出商品',
      importTip: '商家后台 → 商品管理 → 批量导入'
    }
  };
  return configs[platform] || null;
});

ipcMain.on('log-message', (event, message) => {
  console.log('[主进程]', message);
});
