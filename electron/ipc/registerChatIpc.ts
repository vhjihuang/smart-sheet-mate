import { ipcMain } from 'electron';
import {
  cancelChatSession,
  resetChatSession,
  sendChatMessage,
  type ChatEvent,
  type ChatRuntimeHooks,
  type ChatSeedMessage,
} from '../chat/chatEngine';
import { createChatHistoryRecorder } from '../chat/chatHistory';
import { describeLlmConfig, saveLlmConfig } from '../chat/llmConfig';
import { getTaskManager } from '../tasks/service';
import type { ExportPlanIssue } from '../../shared/exportPlan';
import type { MatchSummary } from '../../shared/studentMatch';
import {
  getMainWindow,
  getWorkspaceService,
  matchContextFromToolArgs,
  resetAppliedWhenMappingsChanged,
  runningTasks,
} from './ipcContext';
import {
  chatSendSchema,
  llmConfigPatchSchema,
  parseIpcInput,
  sessionIdSchema,
} from './ipcSchemas';

const pushChatEvent = (sessionId: string, event: ChatEvent): void => {
  getMainWindow()?.webContents.send('chat:event', { ...event, sessionId });
};

const createTaskHooks = (taskId: string, workingCopyPath?: string): ChatRuntimeHooks => {
  const manager = getTaskManager();
  const taskSourcePath = manager.getTask(taskId)?.sourcePath;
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
            manager.markReadyForReview(taskId);
          }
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

export const registerChatIpc = (): void => {
  ipcMain.handle('chat:config', async (event) => {
    void event;
    return describeLlmConfig();
  });

  ipcMain.handle('chat:saveConfig', async (event, rawPatch: unknown) => {
    void event;
    const parsed = parseIpcInput(llmConfigPatchSchema, rawPatch);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    const { apiKey, ...rest } = parsed.data;
    saveLlmConfig(apiKey && apiKey.trim() !== '' ? { ...rest, apiKey: apiKey.trim() } : rest);
    return describeLlmConfig();
  });

  ipcMain.handle('chat:send', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(chatSendSchema, rawParams);
    if (!parsed.ok) return { Status: 0, ok: false, error: parsed.error };
    const params = parsed.data;

    const manager = getTaskManager();
    const existing = params.taskId ? manager.getTask(params.taskId) : null;
    const task = existing && existing.status !== 'EXPORTED' && existing.status !== 'CANCELLED'
      ? manager.updateFiles(
        existing.id,
        params.sourcePath ?? existing.sourcePath,
        params.targetPath ?? existing.targetPath,
      )
      : manager.createTask({ sourcePath: params.sourcePath, targetPath: params.targetPath });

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
      console.error('[workspace] 创建失败', error);
    }

    try {
      manager.markAnalyzing(task.id);
    } catch {
    }

    const recorder = createChatHistoryRecorder(manager, task.id);
    runningTasks.add(task.id);
    const emit = (chatEvent: ChatEvent) => {
      recorder.attach(chatEvent);
      if (chatEvent.type === 'done') {
        runningTasks.delete(task.id);
        const current = manager.getTask(task.id);
        if (current?.status === 'ANALYZING') {
          try {
            manager.markWaitingForUser(task.id);
          } catch {
          }
        }
      }
      pushChatEvent(params.sessionId, chatEvent);
    };

    void sendChatMessage(params.sessionId, params.text, emit, createTaskHooks(task.id, workingCopyPath), seed);
    return { Status: 1, taskId: task.id };
  });

  ipcMain.handle('chat:reset', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(sessionIdSchema, rawParams);
    if (!parsed.ok) return { Status: 0, ok: false, error: parsed.error };
    resetChatSession(parsed.data.sessionId);
    return { Status: 1 };
  });

  ipcMain.handle('chat:cancel', async (event, rawParams: unknown) => {
    void event;
    const parsed = parseIpcInput(sessionIdSchema, rawParams);
    if (!parsed.ok) return { ok: false, error: parsed.error };
    return { ok: cancelChatSession(parsed.data.sessionId) };
  });
};
