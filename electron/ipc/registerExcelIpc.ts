import { dialog, ipcMain } from 'electron';
import * as path from 'path';
import { selectSourceFile, loadTemplateFile } from '../services/excelReader';
import { executeExport } from '../services/exportService';
import { inspectExportPlan } from '../services/exportPlanner';
import { buildExportPayload } from '../services/exportRequest';
import { getTaskManager } from '../tasks/service';
import type { ExportRequest } from '../../shared/exportPlan';
import {
  getMainWindow,
  getWorkspaceService,
  rememberTemplateProfile,
  sourceProfileLookup,
} from './ipcContext';
import { exportRequestSchema, parseIpcInput } from './ipcSchemas';

export const registerExcelIpc = (): void => {
  ipcMain.handle('excel:selectSource', async () => {
    const window = getMainWindow();
    if (!window) return { SelectStatus: 0, Message: '窗口未就绪' };
    return selectSourceFile(window);
  });

  ipcMain.handle('excel:loadTemplate', async () => {
    const window = getMainWindow();
    if (!window) return { LoadStatus: 0, Message: '窗口未就绪' };
    return loadTemplateFile(window);
  });

  ipcMain.handle('excel:authorizeOverwrite', async (event, rawRequest: unknown) => {
    void event;
    const parsed = parseIpcInput(exportRequestSchema, rawRequest);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const request = parsed.data as ExportRequest;

    const workspace = request.taskId ? await getWorkspaceService().read(request.taskId) : null;
    const effectiveRequest: ExportRequest = {
      ...request,
      overwriteAuthorized: true,
      templatePath: workspace ? workspace.workingCopyPath : request.templatePath,
    };
    const response = await inspectExportPlan(buildExportPayload(effectiveRequest));
    if (response.Status !== 1 || !response.Plan) {
      return { ok: false, error: response.Message || '填入计划检查失败' };
    }

    return {
      ok: true,
      plan: response.Plan,
      exportRequest: { ...request, planToken: response.Plan.planToken, overwriteAuthorized: true },
    };
  });

  ipcMain.handle('excel:export', async (event, rawRequest: unknown) => {
    void event;
    const window = getMainWindow();
    if (!window) return { ok: false, error: '窗口未就绪' };
    const parsed = parseIpcInput(exportRequestSchema, rawRequest);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const request = parsed.data as ExportRequest;

    const workspace = request.taskId ? await getWorkspaceService().read(request.taskId) : null;
    const defaultTemplatePath = workspace?.targetPath ?? request.templatePath;
    const extension = path.extname(defaultTemplatePath).toLowerCase();
    const defaultPath = path.join(
      path.dirname(defaultTemplatePath),
      `${path.basename(defaultTemplatePath, extension)}-已填入${extension}`,
    );
    const save = await dialog.showSaveDialog(window, {
      title: '导出填入结果',
      defaultPath,
      filters: [
        {
          name: extension === '.xls' ? 'Excel 97-2003 工作簿' : 'Excel 工作簿',
          extensions: [extension.replace('.', '')],
        },
      ],
      properties: ['createDirectory', 'showOverwriteConfirmation'],
    });
    if (save.canceled || !save.filePath) return { ok: false, canceled: true };

    if (workspace && path.resolve(save.filePath) === path.resolve(workspace.targetPath)) {
      return { ok: false, error: '为保护目标原表，请选择其他导出位置' };
    }
    const effectiveRequest = workspace
      ? { ...request, templatePath: workspace.workingCopyPath }
      : request;

    const manager = getTaskManager();
    const taskId = request.taskId;
    if (taskId) {
      try {
        manager.markWaitingForExport(taskId);
      } catch {
      }
    }

    const result = await executeExport(effectiveRequest, save.filePath);
    if (result.ok) {
      await rememberTemplateProfile(
        {
          templatePath: workspace?.targetPath ?? request.templatePath,
          sheetIndex: Number(request.templateSheetIndex ?? 1) - 1,
          headerStartRow: Number(request.templateHeaderStartRow),
          headerEndRow: Number(request.templateHeaderEndRow),
          dataStartRow: Number(request.templateDataStartRow),
        },
        request.mappings,
        sourceProfileLookup(request),
      );
    }
    if (taskId) {
      if (result.ok) {
        manager.markExported(taskId, save.filePath);
      } else {
        manager.markExportFailed(taskId, result.error ?? '导出失败');
      }
    }
    return result;
  });
};
