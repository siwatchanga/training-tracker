const { app, BrowserWindow, dialog } = require('electron');
const path = require('path');
const { autoUpdater } = require('electron-updater');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false,
    },
  });

  const isDev = !app.isPackaged;
  if (isDev) {
    mainWindow.loadURL('http://localhost:5173');
    mainWindow.webContents.openDevTools();
  } else {
    mainWindow.loadFile(path.join(__dirname, 'dist', 'index.html'));
  }

  mainWindow.on('closed', () => (mainWindow = null));
}

app.whenReady().then(() => {
  createWindow();
  autoUpdater.checkForUpdatesAndNotify();
});

autoUpdater.on('update-downloaded', () => {
  dialog.showMessageBox({
    type: 'info',
    title: 'อัปเดตระบบ',
    message: 'มีเวอร์ชันใหม่ดาวน์โหลดเสร็จแล้ว โปรแกรมจะรีสตาร์ทเพื่อติดตั้ง',
    buttons: ['ติดตั้งและรีสตาร์ท']
  }).then(() => {
    setImmediate(() => autoUpdater.quitAndInstall());
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});