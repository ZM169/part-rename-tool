const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1200,
    height: 800,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false
    }
  });
  mainWindow.loadFile('index.html');
  // 打包时注释掉下面这行，关闭开发者工具
  mainWindow.webContents.openDevTools();
}

app.whenReady().then(createWindow);
app.on('window-all-closed', () => app.quit());

// 1. 选择文件夹
ipcMain.handle('select-folder', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: '请选择零件根文件夹',
    properties: ['openDirectory'],
    buttonLabel: '确定'
  });
  return result.canceled ? null : result.filePaths[0];
});

// 2. 递归获取所有子文件夹的文件（核心修改：强制Windows风格自然排序）
ipcMain.handle('get-all-files', async (event, rootFolder) => {
  function scanRecursive(folder, root, list = []) {
    // 1. 读取原始文件列表
    let items = fs.readdirSync(folder);
    
    // ==================== 核心修复：Windows风格自然排序 ====================
    // 使用 Intl.Collator 实现和Windows资源管理器完全一致的排序
    // numeric: true -> 把数字当成数值比较
    // sensitivity: 'base' -> 忽略大小写，兼容Windows
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
    items.sort(collator.compare);
    // ========================================================================
    
    for (const item of items) {
      const fullPath = path.join(folder, item);
      if (fs.statSync(fullPath).isDirectory()) {
        scanRecursive(fullPath, root, list);
      } else {
        list.push({
          id: Date.now() + Math.random().toString(36).slice(2),
          name: item,
          path: fullPath,
          relative: path.relative(root, fullPath),
          dir: path.dirname(fullPath),
          ext: path.extname(item).slice(1).toLowerCase()
        });
      }
    }
    return list;
  }
  return scanRecursive(rootFolder, rootFolder);
});

// 3. 执行批量原地重命名
ipcMain.handle('execute-rename', async (event, renameList) => {
  const result = { success: 0, fail: 0, errors: [] };
  for (const item of renameList) {
    try {
      const newPath = path.join(item.dir, item.newName);
      fs.renameSync(item.oldPath, newPath);
      result.success++;
    } catch (error) {
      result.fail++;
      result.errors.push({ file: item.relative, msg: error.message });
    }
  }
  return result;
});

// 4. 选择Excel文件
ipcMain.handle('select-excel', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: '选择工艺库Excel文件',
    properties: ['openFile'],
    filters: [{ name: 'Excel文件', extensions: ['xlsx', 'xls'] }],
    buttonLabel: '确定'
  });
  return result.canceled ? null : result.filePaths[0];
});

// 5. 读取Excel工作表列表
ipcMain.handle('get-excel-sheets', async (event, excelPath) => {
  try {
    if (!fs.existsSync(excelPath)) return { success: false, msg: '文件不存在' };
    const workbook = XLSX.readFile(excelPath);
    const sheetNames = workbook.SheetNames.filter(name => name.trim() !== '');
    if (sheetNames.length === 0) return { success: false, msg: 'Excel内无有效工作表' };
    return { success: true, sheetNames: sheetNames };
  } catch (error) {
    return { success: false, msg: '读取Excel失败：' + error.message };
  }
});

// 6. 读取工作表数据
ipcMain.handle('get-sheet-data', async (event, excelPath, sheetName) => {
  try {
    if (!fs.existsSync(excelPath)) return { success: false, msg: '文件不存在' };
    const workbook = XLSX.readFile(excelPath);
    if (!workbook.SheetNames.includes(sheetName)) return { success: false, msg: '工作表不存在' };
    
    const worksheet = workbook.Sheets[sheetName];
    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
    if (jsonData.length === 0) return { success: false, msg: '工作表内无数据' };
    
    const headers = jsonData[0].map((h, idx) => h ? h.toString().trim() : `列${idx + 1}`);
    const data = jsonData.slice(1).filter(row => row.some(cell => cell !== '' && cell != null));
    
    return { success: true, headers: headers, data: data };
  } catch (error) {
    return { success: false, msg: '读取工作表失败：' + error.message };
  }
});