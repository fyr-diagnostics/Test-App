const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');

function createWindow() {
  const win = new BrowserWindow({
    width: 1280,
    height: 800,
    minWidth: 900,
    minHeight: 600,
    backgroundColor: '#0f0f1a',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
    title: 'FYR Figure Generator',
  });
  win.loadFile('index.html');
}

app.whenReady().then(() => {
  createWindow();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

ipcMain.handle('dialog:openFile', async () => {
  const { canceled, filePaths } = await dialog.showOpenDialog({
    title: 'Open Data File',
    filters: [
      { name: 'Data Files', extensions: ['csv', 'tsv', 'xlsx', 'xls'] },
    ],
    properties: ['openFile'],
  });
  if (canceled || !filePaths.length) return null;
  const filePath = filePaths[0];
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.xlsx' || ext === '.xls') {
    const buffer = fs.readFileSync(filePath);
    return { filePath, ext, data: buffer.toString('base64'), encoding: 'base64' };
  }
  return { filePath, ext, data: fs.readFileSync(filePath, 'utf-8'), encoding: 'utf8' };
});

ipcMain.handle('dialog:saveImage', async (event, { defaultName, format, dataUrl }) => {
  const ext = format === 'svg' ? 'svg' : 'png';
  const { canceled, filePath } = await dialog.showSaveDialog({
    title: 'Save Figure',
    defaultPath: defaultName || `figure.${ext}`,
    filters: [format === 'svg'
      ? { name: 'SVG Image', extensions: ['svg'] }
      : { name: 'PNG Image', extensions: ['png'] }],
  });
  if (canceled || !filePath) return { success: false };
  try {
    if (format === 'svg') {
      fs.writeFileSync(filePath, dataUrl, 'utf-8');
    } else {
      fs.writeFileSync(filePath, Buffer.from(dataUrl.replace(/^data:image\/png;base64,/, ''), 'base64'));
    }
    return { success: true, filePath };
  } catch (err) {
    return { success: false, error: err.message };
  }
});
