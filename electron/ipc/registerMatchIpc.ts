import { ipcMain } from 'electron';
import { inspectMatchKeys, previewStudentMatch, previewStudentMatchDetail } from '../services/matchingService';
import { applyMatchResolutions } from '../services/matchWriteService';
import { previewWorkingCopyWithResolutions } from '../services/sheetPreviewService';
import { clearPendingWrite, recoverPendingWrite } from '../services/writeRecoveryService';
import type { MatchCellEditInput, MatchCellEditSuggestResult } from '../tools/excelTools';
import { getTaskManager } from '../tasks/service';
import type { ExportRequest } from '../../shared/exportPlan';
import type {
  MatchCellOverrides,
  MatchContext,
  MatchInputBase,
  MatchKeyPlan,
  MatchResolution,
} from '../../shared/studentMatch';
import {
  getMainWindow,
  getWorkspaceService,
  rememberTemplateProfile,
  sourceProfileLookup,
  templateProfileLookup,
  withHeaderDerivations,
} from './ipcContext';
import {
  inspectMatchKeysSchema,
  matchResolutionSchema,
  parseIpcInput,
  previewMatchDetailSchema,
  previewMatchSchema,
  taskIdSchema,
} from './ipcSchemas';

export const suggestMatchCellEdits = async (
  taskId: string,
  edits: MatchCellEditInput[],
): Promise<MatchCellEditSuggestResult> => {
  const workspace = await getWorkspaceService().read(taskId).catch(() => null);
  if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };
  const context = await getWorkspaceService().readMatchContext(taskId);
  if (!context?.input) return { ok: false, error: '还没有匹配结果，请先生成匹配预览' };

  const preview = await previewStudentMatchDetail(
    { ...context.input, targetPath: workspace.workingCopyPath },
    context.keys,
    context.mappings,
  );
  const mappings = preview.mappings ?? context.mappings ?? [];
  const colLabels = new Map(mappings.map((mapping) => [
    mapping.targetColId,
    mapping.targetName || mapping.targetColId,
  ]));
  const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
  const details: Array<{ sourceRow: number; targetColId: string; targetName: string }> = [];

  for (const edit of edits) {
    const row = preview.rows.find((item) => item.sourceRow === edit.sourceRow);
    if (!row) return { ok: false, error: `源第 ${edit.sourceRow} 行不在匹配结果中` };
    if (!colLabels.has(edit.targetColId)) {
      return { ok: false, error: `目标列 ${edit.targetColId} 不在当前映射中` };
    }
    const existing = resolutions[String(row.sourceRow)];
    if (row.status === 'ambiguous' && !existing?.targetRow) {
      return { ok: false, error: `源第 ${row.sourceRow} 行有多个候选，请先让用户在匹配页选定目标行` };
    }
    const targetRow = existing?.targetRow ?? row.candidates[0]?.targetRow;
    const action: MatchResolution['action'] = existing?.action
      ?? (row.status === 'missing' ? 'new' : row.status === 'conflict' ? 'keep_target' : 'choose');
    if (action === 'choose' && !targetRow) {
      return { ok: false, error: `源第 ${row.sourceRow} 行无法确定目标行` };
    }
    resolutions[String(row.sourceRow)] = {
      ...existing,
      sourceRow: row.sourceRow,
      action,
      targetRow: action === 'new' ? undefined : targetRow,
      cellOverrides: { ...(existing?.cellOverrides ?? {}), [edit.targetColId]: edit.value },
      updatedAt: new Date().toISOString(),
      appliedAt: undefined,
      appliedOperationId: undefined,
      appliedTargetRow: undefined,
    } satisfies MatchResolution;
    details.push({
      sourceRow: edit.sourceRow,
      targetColId: edit.targetColId,
      targetName: colLabels.get(edit.targetColId) ?? edit.targetColId,
    });
  }

  await getWorkspaceService().writeMatchResolutions(taskId, resolutions);
  getMainWindow()?.webContents.send('student:resolutionsChanged', { taskId });
  const markedRows = new Set(details.map((detail) => detail.sourceRow)).size;
  return {
    ok: true,
    markedRows,
    details,
    message: `已在「处理匹配」页标记 ${markedRows} 行共 ${details.length} 处人工改值，尚未写入；需用户点「应用写入」后才会生效`,
  };
};

export const registerMatchIpc = (): void => {
  ipcMain.handle('student:inspectMatchKeys', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(inspectMatchKeysSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    return inspectMatchKeys(
      parsed.data.input as MatchInputBase,
      parsed.data.keys as MatchKeyPlan[],
    );
  });

  ipcMain.handle('student:previewMatch', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(previewMatchSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    return previewStudentMatch(
      parsed.data.input as MatchInputBase,
      parsed.data.keys as MatchKeyPlan[],
      parsed.data.mappings as ExportRequest['mappings'] | undefined,
    );
  });

  ipcMain.handle('student:previewMatchDetail', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(previewMatchDetailSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const params = parsed.data;
    const workspace = params.taskId ? await getWorkspaceService().read(params.taskId) : null;
    const baseInput = params.input as MatchInputBase;
    const input = workspace
      ? { ...baseInput, targetPath: workspace.workingCopyPath }
      : baseInput;
    const existingContext = params.taskId
      ? await getWorkspaceService().readMatchContext(params.taskId)
      : null;
    const providedMappings = (params.mappings as ExportRequest['mappings'] | undefined)
      ?? existingContext?.mappings
      ?? [];
    const templatePath = workspace?.targetPath ?? baseInput.targetPath;
    const mappings = await withHeaderDerivations(input, providedMappings, templatePath);
    const keys = params.keys as MatchKeyPlan[];
    const preview = await previewStudentMatchDetail(input, keys, mappings);
    if (params.taskId && workspace) {
      await getWorkspaceService().writeMatchPreview(params.taskId, preview);
      await getWorkspaceService().writeMatchContext(params.taskId, {
        input,
        keys,
        mappings: preview.mappings ?? mappings,
        summary: preview.summary,
        savedAt: new Date().toISOString(),
      });
    }
    return preview;
  });

  ipcMain.handle('student:getMatchResolutions', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return {};
    return getWorkspaceService().readMatchResolutions(parsed.data.taskId);
  });

  ipcMain.handle('student:saveMatchResolution', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(matchResolutionSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId, resolution } = parsed.data;
    const workspace = await getWorkspaceService().read(taskId);
    if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

    if (resolution.action === 'choose' && !Number.isInteger(resolution.targetRow)) {
      return { ok: false, error: '确认匹配时必须指定目标行' };
    }

    const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
    const previous = resolutions[String(resolution.sourceRow)];
    const overrides: MatchCellOverrides | undefined = (() => {
      const raw = resolution.cellOverrides;
      if (!raw || typeof raw !== 'object') return undefined;
      const entries = Object.entries(raw)
        .filter(([key, value]) => /^col-\d+$/.test(key) && typeof value === 'string')
        .map(([key, value]) => [key, value.trim()] as const)
        .filter(([, value]) => value !== '');
      if (entries.length === 0) return undefined;
      return Object.fromEntries(entries.slice(0, 60));
    })();
    if (overrides && Object.values(overrides).some((value) => value.length > 500)) {
      return { ok: false, error: '人工改值内容过长，请缩短后再保存' };
    }
    const changed = !previous
      || previous.action !== resolution.action
      || previous.targetRow !== resolution.targetRow
      || JSON.stringify(previous.cellOverrides ?? {}) !== JSON.stringify(overrides ?? {});
    const record: MatchResolution = {
      ...previous,
      ...resolution,
      cellOverrides: overrides,
      updatedAt: new Date().toISOString(),
      appliedAt: changed ? undefined : previous?.appliedAt,
      appliedOperationId: changed ? undefined : previous?.appliedOperationId,
      appliedTargetRow: changed ? undefined : previous?.appliedTargetRow,
    };
    resolutions[String(record.sourceRow)] = record;
    await getWorkspaceService().writeMatchResolutions(taskId, resolutions);
    getTaskManager().recordAudit(taskId, 'user', 'match.resolved', record);
    return { ok: true, resolutions };
  });

  ipcMain.handle('student:applyResolutions', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId } = parsed.data;
    const workspace = await getWorkspaceService().read(taskId);
    if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

    const recovery = await recoverPendingWrite(workspace);
    if (recovery.error) return { ok: false, error: `上次写入恢复失败：${recovery.error}` };
    if (recovery.recovered) {
      getTaskManager().recordAudit(taskId, 'system', 'working_copy.recovered', recovery);
    }

    const context = await getWorkspaceService().readMatchContext(taskId);
    if (!context) return { ok: false, error: '缺少匹配上下文，请先打开纠正页确认匹配结果' };

    const enrichedContext: MatchContext = {
      ...context,
      mappings: await withHeaderDerivations(context.input, context.mappings ?? [], workspace.targetPath),
    };
    const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
    const result = await applyMatchResolutions(workspace, enrichedContext, resolutions);
    if (result.ok && result.resolutions) {
      await getWorkspaceService().writeMatchResolutions(taskId, result.resolutions);
      await clearPendingWrite(workspace);
      await rememberTemplateProfile(
        templateProfileLookup(workspace.targetPath, context.input),
        enrichedContext.mappings ?? [],
        sourceProfileLookup(context.input),
      );
    }
    getTaskManager().recordAudit(
      taskId,
      'system',
      result.ok ? 'match.applied' : 'match.apply_failed',
      {
        operationId: result.operationId,
        updatedRowCount: result.updatedRowCount,
        appendedRowCount: result.appendedRowCount,
        writtenCellCount: result.writtenCellCount,
        error: result.error,
      },
    );
    return result;
  });

  ipcMain.handle('student:previewWorkingCopy', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(taskIdSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { taskId } = parsed.data;
    const workspace = await getWorkspaceService().read(taskId);
    if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

    const recovery = await recoverPendingWrite(workspace);
    if (recovery.error) return { ok: false, error: `上次写入恢复失败：${recovery.error}` };

    const context = await getWorkspaceService().readMatchContext(taskId);
    if (!context) {
      return { ok: false, error: '还没有匹配方案：请等助手完成匹配预览，或先打开「处理匹配」页' };
    }

    const enrichedContext: MatchContext = {
      ...context,
      mappings: await withHeaderDerivations(context.input, context.mappings ?? [], workspace.targetPath),
    };
    const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
    return previewWorkingCopyWithResolutions(workspace, enrichedContext, resolutions);
  });
};
