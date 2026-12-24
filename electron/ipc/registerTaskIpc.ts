import { app, dialog, ipcMain, shell } from 'electron';
import * as path from 'path';
import {
  exportWorkingCopy,
  listWorkingCopyBackups,
  restoreBackup,
  restoreLatestBackup,
} from '../services/workingCopyService';
import { recoverPendingWrite } from '../services/writeRecoveryService';
import { getTaskManager } from '../tasks/service';
import {
  getWorkspaceService,
  rememberTemplateProfile,
  runningTasks,
  sourceProfileLookup,
  templateProfileLookup,
  withHeaderDerivations,
} from './ipcContext';
import {
  openOutputSchema,
  parseIpcInput,
  resolveIssueSchema,
  restoreWorkingCopySchema,
  taskIdSchema,
  taskListSchema,
} from './ipcSchemas';

const isAllowedSpreadsheetOutput = (filePath: string): boolean => {
  const extension = path.extname(filePath).toLowerCase();
  if (extension !== '.xls' && extension !== '.xlsx') return false;
  const resolved = path.resolve(filePath);
  const workspacesRoot = path.resolve(app.getPath('userData'), 'workspaces');
  if (resolved.startsWith(`${workspacesRoot}${path.sep}`)) return true;
  const tasks = getTaskManager().listTasks(500);
  return tasks.some((task) => [task.outputPath, task.targetPath, task.sourcePath]
    .filter((candidate): candidate is string => Boolean(candidate))
    .some((candidate) => path.resolve(candidate) === resolved));
};

export const registerTaskIpc = (): void => {
  ipcMain.handle('task:get', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return null;
    return getTaskManager().getTask(parsed.data.taskId);
  });

  ipcMain.handle('task:list', async (event, rawParams?: unknown) => {
    void event;
    const parsed = parseIpcInput(taskListSchema, rawParams);
    const limit = parsed.ok ? (parsed.data?.limit ?? 20) : 20;
    return getTaskManager().listTasks(limit);
  });

  ipcMain.handle('task:delete', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId } = parsed.data;
    if (runningTasks.has(taskId)) {
      return { ok: false, error: '任务正在对话中，请等本轮结束后再删除' };
    }
    try {
      getTaskManager().deleteTask(taskId);
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) };
    }
    try {
      await getWorkspaceService().remove(taskId);
    } catch (error) {
      return { ok: true, warning: `任务已删除，但工作区清理失败：${error instanceof Error ? error.message : String(error)}` };
    }
    return { ok: true };
  });

  ipcMain.handle('task:detail', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return { task: null, issues: [], audit: [], executions: [] };
    const { taskId } = parsed.data;
    const manager = getTaskManager();
    return {
      task: manager.getTask(taskId),
      issues: manager.listIssues(taskId),
      audit: manager.listAudit(taskId),
      executions: manager.listToolExecutions(taskId),
    };
  });

  ipcMain.handle('task:workspace', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return null;
    return getWorkspaceService().read(parsed.data.taskId);
  });

  ipcMain.handle('task:openOutput', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(openOutputSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { filePath, reveal } = parsed.data;
    if (!isAllowedSpreadsheetOutput(filePath)) {
      return { ok: false, error: '仅允许打开已登记的 Excel 表格文件' };
    }
    const resolvedPath = path.resolve(filePath);
    if (reveal) {
      shell.showItemInFolder(resolvedPath);
      return { ok: true };
    }
    const message = await shell.openPath(resolvedPath);
    return message ? { ok: false, error: message } : { ok: true };
  });

  ipcMain.handle('task:getMatchContext', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return null;
    const { taskId } = parsed.data;
    const workspace = await getWorkspaceService().read(taskId);
    const context = await getWorkspaceService().readMatchContext(taskId);
    if (!context || !workspace) return context;
    return {
      ...context,
      mappings: await withHeaderDerivations(context.input, context.mappings ?? [], workspace.targetPath),
    };
  });

  ipcMain.handle('task:listMessages', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return [];
    return getTaskManager().listChatMessages(parsed.data.taskId);
  });

  ipcMain.handle('task:resolveIssue', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(resolveIssueSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId, issueId, resolution } = parsed.data;
    const issue = getTaskManager().resolveIssue(taskId, issueId, resolution);
    return issue ? { ok: true, issue } : { ok: false, error: '问题不存在或已处理' };
  });

  ipcMain.handle('task:exportWorkingCopy', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId } = parsed.data;
    const workspace = await getWorkspaceService().read(taskId);
    if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

    const recovery = await recoverPendingWrite(workspace);
    if (recovery.error) return { ok: false, error: `工作副本恢复失败，暂不能导出：${recovery.error}` };
    if (recovery.recovered) {
      getTaskManager().recordAudit(taskId, 'system', 'working_copy.recovered', recovery);
    }

    const extension = path.extname(workspace.targetPath).toLowerCase() || '.xlsx';
    const defaultPath = path.join(
      path.dirname(workspace.targetPath),
      `${path.basename(workspace.targetPath, extension)}-已更新${extension}`,
    );
    const save = await dialog.showSaveDialog({
      title: '导出更新后的工作副本',
      defaultPath,
      filters: [{ name: extension === '.xls' ? 'Excel 97-2003' : 'Excel 工作簿', extensions: [extension.slice(1)] }],
    });
    if (save.canceled || !save.filePath) return { ok: false, canceled: true };

    const result = await exportWorkingCopy(workspace, save.filePath);
    const manager = getTaskManager();
    if (result.ok && result.outputPath) {
      manager.markExported(taskId, result.outputPath);
      manager.recordAudit(taskId, 'system', 'working_copy.exported', { outputPath: result.outputPath });
      manager.resolveOpenIssues(taskId, '工作副本导出成功后自动归档旧问题');
      const context = await getWorkspaceService().readMatchContext(taskId);
      if (context) {
        await rememberTemplateProfile(
          templateProfileLookup(workspace.targetPath, context.input),
          context.mappings ?? [],
          sourceProfileLookup(context.input),
        );
      }
    } else {
      manager.recordAudit(taskId, 'system', 'working_copy.export_failed', { error: result.error });
    }
    return result;
  });

  ipcMain.handle('task:listWorkingCopyBackups', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return [];
    const workspace = await getWorkspaceService().read(parsed.data.taskId);
    if (!workspace) return [];
    return listWorkingCopyBackups(workspace);
  });

  ipcMain.handle('task:restoreWorkingCopy', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(restoreWorkingCopySchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId, backupPath } = parsed.data;
    const workspace = await getWorkspaceService().read(taskId);
    if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

    const result = backupPath
      ? await restoreBackup(workspace, backupPath)
      : await restoreLatestBackup(workspace);
    if (!result.ok) {
      getTaskManager().recordAudit(taskId, 'system', 'working_copy.restore_failed', { error: result.error });
      return result;
    }

    const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
    const reset = Object.fromEntries(
      Object.entries(resolutions).map(([key, resolution]) => [
        key,
        { ...resolution, appliedAt: undefined, appliedOperationId: undefined, appliedTargetRow: undefined },
      ]),
    );
    await getWorkspaceService().writeMatchResolutions(taskId, reset);
    getTaskManager().markWorkingCopyRestored(taskId);
    getTaskManager().recordAudit(taskId, 'system', 'working_copy.restored', {
      restoredFrom: result.restoredFrom,
    });
    return { ...result, resolutions: reset };
  });
};
