const { app, BrowserWindow, dialog, session } = require('electron');
const { execFileSync, spawn } = require('node:child_process');
const net = require('node:net');
const path = require('node:path');

const APP_NAME = 'Word 样式清理工具';
let backendProcess = null;
let mainWindow = null;

function reservePort() {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    server.unref();
    server.on('error', reject);
    server.listen(0, '127.0.0.1', () => {
      const { port } = server.address();
      server.close(error => (error ? reject(error) : resolve(port)));
    });
  });
}

function startBackend(port) {
  const environment = { ...process.env, WORD_STYLE_CLEANER_PORT: String(port), PYTHONUTF8: '1' };
  if (app.isPackaged) {
    const executable = path.join(process.resourcesPath, 'backend', 'word-style-cleaner-backend.exe');
    backendProcess = spawn(executable, [], {
      env: environment, windowsHide: true, stdio: 'ignore',
    });
  } else {
    backendProcess = spawn('python', ['app.py'], {
      cwd: path.join(__dirname, '..'), env: environment, windowsHide: true, stdio: 'ignore',
    });
  }

  backendProcess.once('exit', code => {
    backendProcess = null;
    if (!app.isQuitting && code !== 0) {
      dialog.showErrorBox(APP_NAME, '本地文档处理服务意外退出，请重新启动程序。');
    }
  });
}

async function waitForBackend(baseUrl) {
  const deadline = Date.now() + 30000;
  while (Date.now() < deadline) {
    if (!backendProcess) throw new Error('后台进程未能启动');
    try {
      const response = await fetch(baseUrl + '/health');
      if (response.ok) return;
    } catch (_error) {
      // The one-file Python backend needs a moment to unpack on first launch.
    }
    await new Promise(resolve => setTimeout(resolve, 200));
  }
  throw new Error('等待本地文档处理服务启动超时');
}

function configureDownloads() {
  session.defaultSession.on('will-download', (_event, item) => {
    item.setSaveDialogOptions({
      title: '导出处理后的 Word 文档',
      buttonLabel: '保存',
      defaultPath: item.getFilename(),
    });
  });
}

async function createWindow(baseUrl) {
  mainWindow = new BrowserWindow({
    width: 720, height: 700,
    minWidth: 640, minHeight: 620,
    maxWidth: 840, maxHeight: 900,
    maximizable: false,
    center: true,
    title: APP_NAME, show: false, autoHideMenuBar: true, backgroundColor: '#f0f2f5',
    icon: app.isPackaged ? process.execPath : path.join(__dirname, '..', 'build-resources', 'icon.png'),
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
  });

  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (!url.startsWith(baseUrl)) event.preventDefault();
  });
  mainWindow.once('ready-to-show', () => mainWindow.show());
  mainWindow.on('closed', () => { mainWindow = null; });
  await mainWindow.loadURL(baseUrl);
}

async function launch() {
  try {
    const port = await reservePort();
    const baseUrl = 'http://127.0.0.1:' + port;
    startBackend(port);
    await waitForBackend(baseUrl);
    configureDownloads();
    await createWindow(baseUrl);
  } catch (error) {
    dialog.showErrorBox(APP_NAME, '程序启动失败：' + error.message);
    app.quit();
  }
}

const singleInstance = app.requestSingleInstanceLock();
if (!singleInstance) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });
  app.whenReady().then(launch);
}

function stopBackend() {
  if (!backendProcess) return;
  const pid = backendProcess.pid;
  backendProcess = null;
  try {
    if (process.platform === 'win32') {
      execFileSync('taskkill.exe', ['/pid', String(pid), '/t', '/f'], {
        windowsHide: true,
        stdio: 'ignore',
      });
    } else {
      process.kill(pid, 'SIGTERM');
    }
  } catch (_error) {
    // The backend may already have exited on its own.
  }
}

app.on('before-quit', () => {
  app.isQuitting = true;
  stopBackend();
});
app.on('window-all-closed', () => app.quit());
