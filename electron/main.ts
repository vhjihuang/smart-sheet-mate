import { app, BrowserWindow, Menu } from 'electron';
import * as path from 'path';
import { closeChatEngine } from './chat/chatEngine';
import { getTemplateProfileService } from './services/templateProfileStore';
import { recoverPendingWrite } from './services/writeRecoveryService';
import { closeTaskManager, getTaskManager } from './tasks/service';
import { configureMatchCellEditHandler, configureTemplateProfileService } from './tools/excelTools';
import { getMainWindow, getWorkspaceService, setMainWindow } from './ipc/ipcContext';
import { registerChatIpc } from './ipc/registerChatIpc';
import { registerExcelIpc } from './ipc/registerExcelIpc';
import { registerMatchIpc, suggestMatchCellEdits } from './ipc/registerMatchIpc';
import { registerTaskIpc } from './ipc/registerTaskIpc';

const isDev = !app.isPackaged;

if (isDev) {
  process.env['ELECTRON_DISABLE_SECURITY_WARNINGS'] = 'true';
}

app.commandLine.appendSwitch('disable-features', 'MojoIpcz');

const gotTheLock = app.requestSingleInstanceLock();
if (!gotTheLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    const window = getMainWindow();
    if (window) {
      if (window.isMinimized()) window.restore();
      window.focus();
    }
  });
}

function createWindow(): void {
  const window = new BrowserWindow({
    width: 1360,
    height: 860,
    minWidth: 1024,
    minHeight: 680,
    title: '智能表格助手',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
    autoHideMenuBar: true,
  });

  if (process.platform === 'darwin') {
    Menu.setApplicationMenu(Menu.buildFromTemplate([
      { role: 'appMenu' },
      { role: 'editMenu' },
      { role: 'windowMenu' },
    ]));
  } else {
    window.setMenu(null);
  }

  if (isDev) {
    window.loadURL('http://localhost:5173');
    window.webContents.openDevTools({ mode: 'detach' });
  } else {
    window.loadFile(path.join(__dirname, '../../dist/index.html'));
  }

  window.on('closed', () => {
    setMainWindow(null);
  });

  setMainWindow(window);
}

const registerAllIpc = (): void => {
  registerExcelIpc();
  registerChatIpc();
  registerTaskIpc();
  registerMatchIpc();
};

registerAllIpc();

app.whenReady().then(async () => {
  configureTemplateProfileService(getTemplateProfileService());
  configureMatchCellEditHandler(suggestMatchCellEdits);

  try {
    const manager = getTaskManager();
    const service = getWorkspaceService();
    for (const taskId of await service.listTaskIds()) {
      const workspace = await service.read(taskId);
      if (!workspace || !manager.getTask(taskId)) continue;
      const recovery = await recoverPendingWrite(workspace);
      if (recovery.recovered || recovery.error) {
        manager.recordAudit(taskId, 'system', 'working_copy.recovered', recovery);
      }
      if (recovery.action === 'rolled_back') manager.markWorkingCopyRestored(taskId);
    }
    manager.recoverInterruptedTasks();
  } catch (error) {
    console.error('[startup] 任务恢复失败', error);
  }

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

app.on('before-quit', () => {
  void closeChatEngine();
  closeTaskManager();
});
