import { app, BrowserWindow, dialog, ipcMain, Menu, shell } from 'electron';
import * as path from 'path';
import { selectSourceFile, loadTemplateFile } from './services/excelReader';
import {
  cancelChatSession,
  sendChatMessage,
  resetChatSession,
  closeChatEngine,
  type ChatEvent,
  type ChatRuntimeHooks,
  type ChatSeedMessage,
} from './chat/chatEngine';
import { createChatHistoryRecorder } from './chat/chatHistory';
import { describeLlmConfig, saveLlmConfig, type LlmConfig } from './chat/llmConfig';
import { executeExport } from './services/exportService';
import { WorkspaceService } from './services/workspaceService';
import { inspectMatchKeys, previewStudentMatch, previewStudentMatchDetail } from './services/matchingService';
import { applyMatchResolutions } from './services/matchWriteService';
import { configureMatchCellEditHandler, configureTemplateProfileService } from './tools/excelTools';
import type { MatchCellEditInput, MatchCellEditSuggestResult } from './tools/excelTools';
import { getTemplateProfileService } from './services/templateProfileStore';
import type { TemplateProfileLookup } from './services/templateProfileService';
import { applyHeaderDerivations, mergeHeaderDerivations, profileColumnsToMappings } from '../shared/templateProfile';
import { previewWorkingCopyWithResolutions } from './services/sheetPreviewService';
import {
  exportWorkingCopy,
  listWorkingCopyBackups,
  restoreBackup,
  restoreLatestBackup,
} from './services/workingCopyService';
import { clearPendingWrite, recoverPendingWrite } from './services/writeRecoveryService';
import { getTaskManager, closeTaskManager } from './tasks/service';
import type { ExportMapping, ExportPlanIssue, ExportRequest } from '../shared/exportPlan';
import type {
  MatchCellOverrides,
  MatchContext,
  MatchInputBase,
  MatchKeyPlan,
  MatchResolution,
  MatchSummary,
} from '../shared/studentMatch';

let mainWindow: BrowserWindow | null = null;

/** 正在跑的对话任务；删除任务时只拦这一种，避免误删运行中的任务 */
const runningTasks = new Set<string>();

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
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1360,
    height: 860,
    minWidth: 1024,
    minHeight: 680,
    title: '智能表格助手',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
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
    mainWindow.setMenu(null);
  }

  if (isDev) {
    mainWindow.loadURL('http://localhost:5173');
    // 开发模式下自动打开 DevTools
    mainWindow.webContents.openDevTools({ mode: 'detach' });
  } else {
    mainWindow.loadFile(path.join(__dirname, '../../dist/index.html'));
  }

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

// ══════════════════════════════════════════
// IPC Handlers — 源文件流水线
// ══════════════════════════════════════════

ipcMain.handle('excel:selectSource', async () => {
  if (!mainWindow) return { SelectStatus: 0, Message: '窗口未就绪' };
  return selectSourceFile(mainWindow);
});

// ══════════════════════════════════════════
// IPC Handlers — 模板流水线（独立于源文件）
// ══════════════════════════════════════════

ipcMain.handle('excel:loadTemplate', async () => {
  if (!mainWindow) return { LoadStatus: 0, Message: '窗口未就绪' };
  return loadTemplateFile(mainWindow);
});

// ══════════════════════════════════════════
// IPC Handlers — 对话（AI 驱动填入）
// ══════════════════════════════════════════

/** 对话是流式的，主进程主动把事件推给渲染层 */
const pushChatEvent = (event: ChatEvent) => {
  mainWindow?.webContents.send('chat:event', event);
};

ipcMain.handle('chat:config', async (event) => {
  void event;
  return describeLlmConfig();
});

ipcMain.handle('chat:saveConfig', async (event, patch: Partial<LlmConfig>) => {
  void event;
  // apiKey 留空表示不修改，避免用户只想换 model 时把已存的 key 清掉
  const { apiKey, ...rest } = patch;
  saveLlmConfig(apiKey && apiKey.trim() !== '' ? { ...rest, apiKey: apiKey.trim() } : rest);
  return describeLlmConfig();
});

let workspaceService: WorkspaceService | null = null;

const getWorkspaceService = (): WorkspaceService => {
  if (!workspaceService) {
    workspaceService = new WorkspaceService(path.join(app.getPath('userData'), 'workspaces'));
  }
  return workspaceService;
};

const templateProfileLookup = (templatePath: string, rows: {
  targetSheetIndex?: number;
  targetHeaderStartRow: number;
  targetHeaderEndRow: number;
  targetDataStartRow: number;
}): TemplateProfileLookup => ({
  templatePath,
  sheetIndex: Number(rows.targetSheetIndex ?? 1) - 1,
  headerStartRow: Number(rows.targetHeaderStartRow),
  headerEndRow: Number(rows.targetHeaderEndRow),
  dataStartRow: Number(rows.targetDataStartRow),
});

/** 档案只是加速缓存：保存失败不影响写入或导出结果。 */
const rememberTemplateProfile = async (
  lookup: TemplateProfileLookup,
  mappings: ExportRequest['mappings'],
): Promise<void> => {
  if (!Array.isArray(mappings) || mappings.length === 0) return;
  try {
    await getTemplateProfileService().saveFromMappings(lookup, mappings);
  } catch (error) {
    console.warn('[template-profile] 保存模板档案失败', error);
  }
};

/** 用模板档案补上表头可确定的列（序号、固定值、身份证派生列）。 */
const withHeaderDerivations = async (
  input: MatchInputBase,
  mappings: ExportMapping[],
  templatePath: string,
): Promise<ExportMapping[]> => {
  try {
    const profile = await getTemplateProfileService().find(
      templateProfileLookup(templatePath, input),
    );
    if (!profile) return mappings;
    return mappings.length === 0
      ? profileColumnsToMappings(applyHeaderDerivations(profile.columns))
      : mergeHeaderDerivations(profile.columns, mappings);
  } catch {
    return mappings;
  }
};

/** 判断两次映射是否等价：只比较影响写入结果的字段。 */
const mappingsKey = (mappings?: ExportMapping[]): string => JSON.stringify(
  (mappings ?? []).map((mapping) => ({
    targetColId: mapping.targetColId,
    sourceId: mapping.sourceId ?? null,
    value: mapping.value ?? null,
    sequence: mapping.sequence ?? null,
    steps: mapping.steps ?? null,
  })),
);

/** 对话里改过映射后清掉“已应用”标记，否则再次应用会跳过所有行。 */
const resetAppliedWhenMappingsChanged = async (
  taskId: string,
  previous: MatchContext | null,
  next: MatchContext,
): Promise<void> => {
  if (mappingsKey(previous?.mappings) === mappingsKey(next.mappings)) return;
  const resolutions = await getWorkspaceService().readMatchResolutions(taskId);
  const entries = Object.entries(resolutions);
  if (entries.length === 0) return;
  const reset = Object.fromEntries(entries.map(([key, resolution]) => [
    key,
    { ...resolution, appliedAt: undefined, appliedTargetRow: undefined },
  ]));
  await getWorkspaceService().writeMatchResolutions(taskId, reset);
};

/** 匹配工具的入参是扁平的，这里还原成可落盘的匹配上下文。 */
const matchContextFromToolArgs = async (
  args: Record<string, unknown> | null,
  summary?: MatchSummary,
): Promise<MatchContext | null> => {
  if (!args) return null;
  const input: MatchInputBase = {
    sourcePath: String(args.sourcePath ?? ''),
    targetPath: String(args.templatePath ?? ''),
    sourceSheetIndex: Number(args.sourceSheetIndex ?? 1),
    sourceHeaderStartRow: Number(args.sourceHeaderStartRow),
    sourceHeaderEndRow: Number(args.sourceHeaderEndRow),
    sourceDataStartRow: Number(args.sourceDataStartRow),
    targetSheetIndex: Number(args.templateSheetIndex ?? 1),
    targetHeaderStartRow: Number(args.templateHeaderStartRow),
    targetHeaderEndRow: Number(args.templateHeaderEndRow),
    targetDataStartRow: Number(args.templateDataStartRow),
  };
  if (!input.sourcePath || !input.targetPath) return null;
  const keys = Array.isArray(args.keys) ? (args.keys as MatchKeyPlan[]) : [];
  if (keys.length === 0) return null;

  const rawMappings = Array.isArray(args.mappings) ? (args.mappings as ExportMapping[]) : [];
  // 模型省略或漏写派生列时，用模板档案补齐，保证预览与应用一致
  const mappings = await withHeaderDerivations(input, rawMappings, input.targetPath);
  return { input, keys, mappings, summary, savedAt: new Date().toISOString() };
};

/** 把工具执行和计划结果写入任务库；chatEngine 不直接依赖任务层。 */
const createTaskHooks = (taskId: string, workingCopyPath?: string): ChatRuntimeHooks => {
  const manager = getTaskManager();
  // 任务里只有一个源文件和一份模板，模型猜错或漏传时以任务记录为准
  const taskSourcePath = manager.getTask(taskId)?.sourcePath;
  // 记住最近一次匹配预览的入参，工具成功后立即落盘上下文
  let lastMatchArgs: Record<string, unknown> | null = null;
  return {
    prepareToolArgs: (toolName, input) => {
      if (!input || typeof input !== 'object') return input;
      const raw = input as Record<string, unknown>;
      let prepared = raw;
      if (taskSourcePath) {
        prepared = { ...prepared, sourcePath: taskSourcePath };
      }
      if (workingCopyPath && toolName !== 'get_source_columns') {
        prepared = { ...prepared, templatePath: workingCopyPath };
      }
      if (toolName === 'preview_student_match') lastMatchArgs = prepared;
      // 任务 id 由主进程注入，避免模型编造或跨任务写入
      if (toolName === 'propose_match_cell_edits') prepared = { ...prepared, taskId };
      return prepared;
    },
    onToolStart: (toolName, input) => {
      if (toolName === 'inspect_export_plan') manager.markPlanning(taskId);
      return manager.recordToolStart(taskId, toolName, input);
    },
    onToolResult: (executionId, toolName, output) => {
      manager.recordToolResult(executionId, taskId, toolName, output);
      if (toolName === 'preview_student_match') {
        const payload = output as {
          ok?: boolean;
          summary?: MatchSummary;
        };
        if (payload?.ok && payload.summary) {
          const { ambiguousCount = 0, conflictCount = 0, autoApplyAllowed } = payload.summary;
          if (ambiguousCount > 0 || conflictCount > 0 || autoApplyAllowed === false) {
            manager.markWaitingForUser(taskId);
          } else {
            // 全部匹配通过：本轮结束后即可去纠正页确认写入，不该一直停在“分析中”
            manager.markReadyForReview(taskId);
          }
          // 匹配成功即落盘上下文：工作台「预览结果」不必先打开纠正页或点应用
          const args = lastMatchArgs;
          lastMatchArgs = null;
          void matchContextFromToolArgs(args, payload.summary)
            .then(async (context) => {
              if (!context) return;
              const previous = await getWorkspaceService().readMatchContext(taskId);
              await getWorkspaceService().writeMatchContext(taskId, context);
              await resetAppliedWhenMappingsChanged(taskId, previous, context);
            })
            .catch((error) => console.warn('[match-context] 保存匹配上下文失败', error));
        }
        return;
      }
      if (toolName !== 'inspect_export_plan') return;
      const payload = output as { ok?: boolean; canExport?: boolean; issues?: ExportPlanIssue[] };
      if (!payload?.ok) return;
      manager.replacePlanIssues(taskId, payload.issues ?? []);
      if (payload.canExport) manager.markReadyForReview(taskId);
    },
    onToolError: (executionId, toolName, error) => {
      manager.recordToolError(executionId, taskId, toolName, error);
    },
  };
};

ipcMain.handle('chat:send', async (event, params: {
  sessionId: string;
  text: string;
  displayText?: string;
  files?: string[];
  taskId?: string;
  sourcePath?: string;
  targetPath?: string;
}) => {
  void event;
  const manager = getTaskManager();
  const existing = params.taskId ? manager.getTask(params.taskId) : null;
  const task = existing && existing.status !== 'EXPORTED' && existing.status !== 'CANCELLED'
    ? manager.updateFiles(
      existing.id,
      params.sourcePath ?? existing.sourcePath,
      params.targetPath ?? existing.targetPath,
    )
    : manager.createTask({ sourcePath: params.sourcePath, targetPath: params.targetPath });

  // 打开旧任务继续对话时，把此前的文本消息作为模型上下文
  const history = manager.listChatMessages(task.id);
  const seed: ChatSeedMessage[] = history
    .filter((message) => (
      (message.role === 'user' || message.role === 'assistant') && message.content.trim() !== ''
    ))
    .map((message) => ({
      role: message.role === 'user' ? 'user' : 'assistant',
      content: message.content,
    }));

  manager.appendChatMessage(task.id, {
    role: 'user',
    content: params.displayText ?? params.text,
    files: params.files,
  });

  let workingCopyPath: string | undefined;
  try {
    if (task.sourcePath && task.targetPath) {
      const workspace = await getWorkspaceService().ensure(task.id, task.sourcePath, task.targetPath);
      manager.setWorkingPath(task.id, workspace.workingCopyPath);
      workingCopyPath = workspace.workingCopyPath;
    }
  } catch (error) {
    // 工作副本创建失败不阻断对话，但会记录在控制台；后续写工作副本时会再次校验
    console.error('[workspace] 创建失败', error);
  }

  try {
    manager.markAnalyzing(task.id);
  } catch {
    // 状态迁移失败不应阻断对话；审计里会留下失败记录
  }

  const recorder = createChatHistoryRecorder(manager, task.id);
  runningTasks.add(task.id);
  const emit = (chatEvent: ChatEvent) => {
    recorder.attach(chatEvent);
    if (chatEvent.type === 'done') {
      runningTasks.delete(task.id);
      // 本轮没有产出计划（例如在追问用户）时，状态回落为等待用户，避免任务永远显示“分析中”
      const current = manager.getTask(task.id);
      if (current?.status === 'ANALYZING') {
        try {
          manager.markWaitingForUser(task.id);
        } catch {
          // 状态迁移失败不影响对话结果
        }
      }
    }
    pushChatEvent(chatEvent);
  };

  // 不 await：整轮流式进行，结果通过 chat:event 推送
  void sendChatMessage(params.sessionId, params.text, emit, createTaskHooks(task.id, workingCopyPath), seed);
  return { Status: 1, taskId: task.id };
});

// ══════════════════════════════════════════
// IPC Handlers — 任务状态
// ══════════════════════════════════════════

ipcMain.handle('task:get', async (event, params: { taskId: string }) => {
  void event;
  return getTaskManager().getTask(params.taskId);
});

ipcMain.handle('task:list', async (event, params?: { limit?: number }) => {
  void event;
  return getTaskManager().listTasks(params?.limit ?? 20);
});

ipcMain.handle('task:delete', async (event, params: { taskId: string }) => {
  void event;
  if (runningTasks.has(params.taskId)) {
    return { ok: false, error: '任务正在对话中，请等本轮结束后再删除' };
  }
  try {
    getTaskManager().deleteTask(params.taskId);
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) };
  }
  // 数据库记录先删；工作区清理失败不阻塞，避免任务列表残留已删除任务
  try {
    await getWorkspaceService().remove(params.taskId);
  } catch (error) {
    return { ok: true, warning: `任务已删除，但工作区清理失败：${error instanceof Error ? error.message : String(error)}` };
  }
  return { ok: true };
});

ipcMain.handle('task:detail', async (event, params: { taskId: string }) => {
  void event;
  const manager = getTaskManager();
  return {
    task: manager.getTask(params.taskId),
    issues: manager.listIssues(params.taskId),
    audit: manager.listAudit(params.taskId),
    executions: manager.listToolExecutions(params.taskId),
  };
});

ipcMain.handle('task:workspace', async (event, params: { taskId: string }) => {
  void event;
  return getWorkspaceService().read(params.taskId);
});

/** 导出后直接打开文件，或到文件夹里定位；路径由主进程按“打开现有文件”的用途调用 */
ipcMain.handle('task:openOutput', async (event, params: { filePath: string; reveal?: boolean }) => {
  void event;
  if (!params?.filePath) return { ok: false, error: '文件路径为空' };
  if (params.reveal) {
    shell.showItemInFolder(params.filePath);
    return { ok: true };
  }
  const message = await shell.openPath(params.filePath);
  return message ? { ok: false, error: message } : { ok: true };
});

ipcMain.handle('task:getMatchContext', async (event, params: { taskId: string }) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  const context = await getWorkspaceService().readMatchContext(params.taskId);
  if (!context || !workspace) return context;
  return {
    ...context,
    mappings: await withHeaderDerivations(context.input, context.mappings ?? [], workspace.targetPath),
  };
});

ipcMain.handle('task:listMessages', async (event, params: { taskId: string }) => {
  void event;
  return getTaskManager().listChatMessages(params.taskId);
});

ipcMain.handle('task:resolveIssue', async (
  event,
  params: { taskId: string; issueId: string; resolution?: unknown },
) => {
  void event;
  const issue = getTaskManager().resolveIssue(params.taskId, params.issueId, params.resolution);
  return issue ? { ok: true, issue } : { ok: false, error: '问题不存在或已处理' };
});

// ══════════════════════════════════════════
// IPC Handlers — 学生匹配（本地完整结果，不经过模型）
// ══════════════════════════════════════════

ipcMain.handle('student:inspectMatchKeys', async (
  event,
  params: { input: MatchInputBase; keys: MatchKeyPlan[] },
) => {
  void event;
  return inspectMatchKeys(params.input, params.keys);
});

ipcMain.handle('student:previewMatch', async (
  event,
  params: { input: MatchInputBase; keys: MatchKeyPlan[]; mappings?: ExportRequest['mappings'] },
) => {
  void event;
  return previewStudentMatch(params.input, params.keys, params.mappings);
});

ipcMain.handle('student:previewMatchDetail', async (
  event,
  params: {
    taskId?: string;
    input: MatchInputBase;
    keys: MatchKeyPlan[];
    mappings?: ExportRequest['mappings'];
  },
) => {
  void event;
  const workspace = params.taskId ? await getWorkspaceService().read(params.taskId) : null;
  const input = workspace
    ? { ...params.input, targetPath: workspace.workingCopyPath }
    : params.input;
  // 调用方可能只传 keys；已有映射不能被覆盖成 undefined，否则后续应用会因缺少映射失败
  const existingContext = params.taskId
    ? await getWorkspaceService().readMatchContext(params.taskId)
    : null;
  const providedMappings = params.mappings ?? existingContext?.mappings ?? [];
  // 既没有显式映射、也没有任务上下文时，复用模板档案；用原始模板路径做指纹，
  // 因为 input.targetPath 已被替换成工作副本。
  const templatePath = workspace?.targetPath ?? params.input.targetPath;
  const mappings = await withHeaderDerivations(input, providedMappings, templatePath);
  const preview = await previewStudentMatchDetail(input, params.keys, mappings);
  if (params.taskId && workspace) {
    await getWorkspaceService().writeMatchPreview(params.taskId, preview);
    await getWorkspaceService().writeMatchContext(params.taskId, {
      input,
      keys: params.keys,
      // 保存本次实际使用的映射（可能来自模板档案），避免派生列被漏写
      mappings: preview.mappings ?? mappings,
      summary: preview.summary,
      savedAt: new Date().toISOString(),
    });
  }
  return preview;
});

ipcMain.handle('student:getMatchResolutions', async (
  event,
  params: { taskId: string },
) => {
  void event;
  return getWorkspaceService().readMatchResolutions(params.taskId);
});

ipcMain.handle('student:saveMatchResolution', async (
  event,
  params: { taskId: string; resolution: Omit<MatchResolution, "updatedAt"> },
) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

  const resolution = params.resolution;
  const allowedActions: MatchResolution["action"][] = ["confirm", "choose", "new", "ignore", "keep_target"];
  if (!resolution || !Number.isInteger(resolution.sourceRow) || !allowedActions.includes(resolution.action)) {
    return { ok: false, error: '无效的匹配处理结果' };
  }
  if (resolution.action === "choose" && !Number.isInteger(resolution.targetRow)) {
    return { ok: false, error: '确认匹配时必须指定目标行' };
  }

  const resolutions = await getWorkspaceService().readMatchResolutions(params.taskId);
  const previous = resolutions[String(resolution.sourceRow)];
  // 人工改值只保留 col-N 键和非空字符串；空值视为撤销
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
    // 重新处理会清除已应用标记，允许下一次重新写入
    appliedAt: changed ? undefined : previous?.appliedAt,
    appliedTargetRow: changed ? undefined : previous?.appliedTargetRow,
  };
  resolutions[String(record.sourceRow)] = record;
  await getWorkspaceService().writeMatchResolutions(params.taskId, resolutions);
  getTaskManager().recordAudit(params.taskId, 'user', 'match.resolved', record);
  return { ok: true, resolutions };
});

ipcMain.handle('student:applyResolutions', async (
  event,
  params: { taskId: string },
) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

  // 先处理上次写入留下的日志，再读取处理结果，避免在未恢复的工作副本上继续写
  const recovery = await recoverPendingWrite(workspace);
  if (recovery.error) return { ok: false, error: `上次写入恢复失败：${recovery.error}` };
  if (recovery.recovered) {
    getTaskManager().recordAudit(params.taskId, 'system', 'working_copy.recovered', recovery);
  }

  const context = await getWorkspaceService().readMatchContext(params.taskId);
  if (!context) return { ok: false, error: '缺少匹配上下文，请先打开纠正页确认匹配结果' };

  // 旧上下文可能漏掉表头可确定的派生列，写入前按模板档案补齐
  const enrichedContext: MatchContext = {
    ...context,
    mappings: await withHeaderDerivations(context.input, context.mappings ?? [], workspace.targetPath),
  };
  const resolutions = await getWorkspaceService().readMatchResolutions(params.taskId);
  const result = await applyMatchResolutions(workspace, enrichedContext, resolutions);
  if (result.ok && result.resolutions) {
    await getWorkspaceService().writeMatchResolutions(params.taskId, result.resolutions);
    // 处理结果落盘后才能清理日志，否则崩溃恢复会误判为未完成
    await clearPendingWrite(workspace);
    await rememberTemplateProfile(
      templateProfileLookup(workspace.targetPath, context.input),
      enrichedContext.mappings ?? [],
    );
  }
  getTaskManager().recordAudit(
    params.taskId,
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

ipcMain.handle('student:previewWorkingCopy', async (
  event,
  params: { taskId: string },
) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

  // 预览也基于已恢复的工作副本，避免展示半写入状态
  const recovery = await recoverPendingWrite(workspace);
  if (recovery.error) return { ok: false, error: `上次写入恢复失败：${recovery.error}` };

  const context = await getWorkspaceService().readMatchContext(params.taskId);
  if (!context) {
    return { ok: false, error: '还没有匹配方案：请等助手完成匹配预览，或先打开「处理匹配」页' };
  }

  const enrichedContext: MatchContext = {
    ...context,
    mappings: await withHeaderDerivations(context.input, context.mappings ?? [], workspace.targetPath),
  };
  const resolutions = await getWorkspaceService().readMatchResolutions(params.taskId);
  return previewWorkingCopyWithResolutions(workspace, enrichedContext, resolutions);
});

ipcMain.handle('task:exportWorkingCopy', async (
  event,
  params: { taskId: string },
) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

  // 导出前先确认没有未完成的写入，避免把半成品工作副本导出
  const recovery = await recoverPendingWrite(workspace);
  if (recovery.error) return { ok: false, error: `工作副本恢复失败，暂不能导出：${recovery.error}` };
  if (recovery.recovered) {
    getTaskManager().recordAudit(params.taskId, 'system', 'working_copy.recovered', recovery);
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
    manager.markExported(params.taskId, result.outputPath);
    manager.recordAudit(params.taskId, 'system', 'working_copy.exported', { outputPath: result.outputPath });
    manager.resolveOpenIssues(params.taskId, '工作副本导出成功后自动归档旧问题');
    const context = await getWorkspaceService().readMatchContext(params.taskId);
    if (context) {
      await rememberTemplateProfile(
        templateProfileLookup(workspace.targetPath, context.input),
        context.mappings ?? [],
      );
    }
  } else {
    manager.recordAudit(params.taskId, 'system', 'working_copy.export_failed', { error: result.error });
  }
  return result;
});

ipcMain.handle('task:listWorkingCopyBackups', async (
  event,
  params: { taskId: string },
) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  if (!workspace) return [];
  return listWorkingCopyBackups(workspace);
});

ipcMain.handle('task:restoreWorkingCopy', async (
  event,
  params: { taskId: string; backupPath?: string },
) => {
  void event;
  const workspace = await getWorkspaceService().read(params.taskId);
  if (!workspace) return { ok: false, error: '任务工作区不存在，请重新开始任务' };

  const result = params.backupPath
    ? await restoreBackup(workspace, params.backupPath)
    : await restoreLatestBackup(workspace);
  if (!result.ok) {
    getTaskManager().recordAudit(params.taskId, 'system', 'working_copy.restore_failed', { error: result.error });
    return result;
  }

  // 恢复后撤销“已应用”标记，允许重新应用处理结果
  const resolutions = await getWorkspaceService().readMatchResolutions(params.taskId);
  const reset = Object.fromEntries(
    Object.entries(resolutions).map(([key, resolution]) => [
      key,
      { ...resolution, appliedAt: undefined, appliedTargetRow: undefined },
    ]),
  );
  await getWorkspaceService().writeMatchResolutions(params.taskId, reset);
  getTaskManager().markWorkingCopyRestored(params.taskId);
  getTaskManager().recordAudit(params.taskId, 'system', 'working_copy.restored', {
    restoredFrom: result.restoredFrom,
  });
  return { ...result, resolutions: reset };
});

// ══════════════════════════════════════════
// IPC Handlers — 用户确认后导出
// ══════════════════════════════════════════

ipcMain.handle('excel:export', async (event, request: ExportRequest) => {
  void event;
  if (!mainWindow) return { ok: false, error: '窗口未就绪' };
  if (!request || typeof request.templatePath !== 'string' || request.templatePath === '') {
    return { ok: false, error: '导出请求无效' };
  }

  // 有工作区时只从工作副本写，目标原表始终只读
  const workspace = request.taskId ? await getWorkspaceService().read(request.taskId) : null;
  const defaultTemplatePath = workspace?.targetPath ?? request.templatePath;
  const extension = path.extname(defaultTemplatePath).toLowerCase();
  const defaultPath = path.join(
    path.dirname(defaultTemplatePath),
    `${path.basename(defaultTemplatePath, extension)}-已填入${extension}`,
  );
  const save = await dialog.showSaveDialog(mainWindow, {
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
      // 状态已变化时仍允许导出，结果由 exportService 再次校验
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

ipcMain.handle('chat:reset', async (event, params: { sessionId: string }) => {
  void event;
  resetChatSession(params.sessionId);
  return { Status: 1 };
});

ipcMain.handle('chat:cancel', async (event, params: { sessionId: string }) => {
  void event;
  return { ok: cancelChatSession(params.sessionId) };
});

// ══════════════════════════════════════════
// App 生命周期
// ══════════════════════════════════════════

/**
 * 对话里的人工改值只落成“待确认的处理结果”，不直接写文件。
 * 目标行/动作的推导与「处理匹配」页保持一致，避免两边语义不同。
 */
const suggestMatchCellEdits = async (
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
    // 多个候选人时不替用户做主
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
      appliedTargetRow: undefined,
    } satisfies MatchResolution;
    details.push({
      sourceRow: edit.sourceRow,
      targetColId: edit.targetColId,
      targetName: colLabels.get(edit.targetColId) ?? edit.targetColId,
    });
  }

  await getWorkspaceService().writeMatchResolutions(taskId, resolutions);
  // 页面可能正开着，通知它重新读取，避免用户应用了没看见的改动
  mainWindow?.webContents.send('student:resolutionsChanged', { taskId });
  const markedRows = new Set(details.map((detail) => detail.sourceRow)).size;
  return {
    ok: true,
    markedRows,
    details,
    message: `已在「处理匹配」页标记 ${markedRows} 行共 ${details.length} 处人工改值，尚未写入；需用户点「应用写入」后才会生效`,
  };
};

app.whenReady().then(async () => {
  // 模板档案依赖 userData 路径，必须在 app ready 之后初始化
  configureTemplateProfileService(getTemplateProfileService());
  configureMatchCellEditHandler(suggestMatchCellEdits);

  // 启动时先恢复上次中断留下的工作副本和任务状态，再打开窗口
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
    // 恢复失败不阻断应用启动，用户仍可打开任务手动处理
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
  // 释放对话会话与任务库资源
  void closeChatEngine();
  closeTaskManager();
});
