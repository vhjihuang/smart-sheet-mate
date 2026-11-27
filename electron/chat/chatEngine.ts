import * as fs from 'fs';
import * as path from 'path';
import { streamText, isStepCount, jsonSchema, tool, type ModelMessage, type ToolSet } from 'ai';
import { createLlmModel, loadLlmConfig } from './llmConfig';
import { TOOL_DEFINITIONS, runTool } from '../tools/excelTools';

/**
 * 对话驱动的填入引擎。
 *
 * 模型只负责读结构、判断字段关系、生成并校验填入计划。
 * Agent 没有导出工具：计划通过后由用户在界面确认，主进程再调用 exportService 执行。
 */
export type ChatEvent =
  | { type: 'text-delta'; text: string }
  | { type: 'tool-call'; toolCallId: string; toolName: string; input: unknown }
  | { type: 'tool-result'; toolCallId: string; toolName: string; output: unknown }
  | { type: 'done' }
  | { type: 'error'; message: string };

/** 打开旧任务时用于恢复模型上下文的最小历史。 */
export interface ChatSeedMessage {
  role: 'user' | 'assistant';
  content: string;
}

type Emit = (event: ChatEvent) => void;

/** 主进程可挂的任务审计钩子；chatEngine 本身不依赖任务层。 */
export interface ChatRuntimeHooks {
  /** 在工具执行前改写参数，例如把 templatePath 指向任务工作副本 */
  prepareToolArgs?: (toolName: string, input: unknown) => unknown;
  onToolStart?: (toolName: string, input: unknown) => string | null | void;
  onToolResult?: (executionId: string | null, toolName: string, output: unknown) => void;
  onToolError?: (executionId: string | null, toolName: string, error: unknown) => void;
}

interface ChatSession {
  messages: ModelMessage[];
}

const sessions = new Map<string, ChatSession>();

/** 正在跑的轮次，用户点“停止生成”时用来中断流式请求 */
const activeTurns = new Map<string, AbortController>();

const getSession = (sessionId: string): ChatSession => {
  const existing = sessions.get(sessionId);
  if (existing) return existing;
  const created: ChatSession = { messages: [] };
  sessions.set(sessionId, created);
  return created;
};

// ──────────────────────────────────────────
// 工具层：与应用内 Agent 同进程，工具定义与执行只此一份
// ──────────────────────────────────────────

const buildTools = (hooks?: ChatRuntimeHooks): ToolSet => Object.fromEntries(
  TOOL_DEFINITIONS.map((definition) => [
    definition.name,
    tool({
      description: definition.description,
      inputSchema: jsonSchema(definition.inputSchema),
      execute: async (args) => {
        const finalArgs = (hooks?.prepareToolArgs?.(definition.name, args) ?? args) as Record<string, unknown>;
        const executionId = hooks?.onToolStart?.(definition.name, finalArgs) ?? null;
        try {
          const result = await runTool(definition.name, finalArgs);
          hooks?.onToolResult?.(executionId, definition.name, result);
          return result;
        } catch (error) {
          hooks?.onToolError?.(executionId, definition.name, error);
          throw error;
        }
      },
    }),
  ]),
);

export const closeChatEngine = (): Promise<void> => {
  sessions.clear();
  return Promise.resolve();
};

// ──────────────────────────────────────────
// 判断依据：SKILL.md 是唯一来源，应用内 Agent 与外部 Agent 共用
// ──────────────────────────────────────────

let skillPrompt: string | undefined;
let skillLoaded = false;

/** 读取打包后的 SKILL.md 正文（去掉 YAML frontmatter）作为系统指令 */
const loadSkillPrompt = (): string | undefined => {
  if (skillLoaded) return skillPrompt;
  skillLoaded = true;
  // 编译后路径为 dist-electron/electron/chat，运行时资源在 dist-electron/skills
  const skillPath = path.join(__dirname, '../../skills/excel-template-fill/SKILL.md');
  try {
    skillPrompt = fs
      .readFileSync(skillPath, 'utf8')
      .replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n/, '')
      .trim();
  } catch {
    // 缺失时不影响对话，只是没有流程指引；打日志避免流程规则悄悄失效
    console.warn('[chat] 未能加载 SKILL.md：', skillPath);
    skillPrompt = undefined;
  }
  return skillPrompt;
};

// ──────────────────────────────────────────
// 单轮对话
// ──────────────────────────────────────────

const runTurn = async (
  session: ChatSession,
  emit: Emit,
  hooks?: ChatRuntimeHooks,
  signal?: AbortSignal,
): Promise<void> => {
  const model = createLlmModel(loadLlmConfig());

  const result = streamText({
    model,
    tools: buildTools(hooks),
    // 判断流程来自同一份 SKILL.md，不在这里硬编码
    system: loadSkillPrompt(),
    // streamText 默认只跑一步工具循环，读结构 → 判断 → 出计划需要多步串起来
    stopWhen: isStepCount(10),
    messages: session.messages,
    abortSignal: signal,
  });

  for await (const part of result.fullStream) {
    switch (part.type) {
      case 'text-delta':
        emit({ type: 'text-delta', text: part.text });
        break;
      case 'tool-call':
        emit({ type: 'tool-call', toolCallId: part.toolCallId, toolName: part.toolName, input: part.input });
        break;
      case 'tool-result':
        emit({
          type: 'tool-result',
          toolCallId: part.toolCallId,
          toolName: part.toolName,
          output: part.output,
        });
        break;
      case 'error':
        emit({ type: 'error', message: friendlyChatError(part.error) });
        break;
      default:
        break;
    }
  }

  const response = await result.response;
  session.messages.push(...response.messages);
};

const guardedRunTurn = async (
  sessionId: string,
  session: ChatSession,
  emit: Emit,
  hooks: ChatRuntimeHooks | undefined,
  controller: AbortController,
): Promise<void> => {
  let cancelled = false;
  try {
    await runTurn(session, emit, hooks, controller.signal);
  } catch (error) {
    // 用户主动停止不算报错，只是这轮没有结果
    cancelled = controller.signal.aborted;
    if (!cancelled) emit({ type: 'error', message: friendlyChatError(error) });
  } finally {
    activeTurns.delete(sessionId);
    if (cancelled) {
      // 回滚这一轮的用户消息，重试时不会把同一句话发两遍
      const last = session.messages[session.messages.length - 1];
      if (last?.role === 'user') session.messages.pop();
    }
    // 无论成功、失败还是取消都发 done，前端据此解除 busy 和运行中状态
    emit({ type: 'done' });
  }
};

/** 把供应商的原始报错翻译成用户能照做的提示，覆盖 Key 缺失、额度用尽、限流、上下文超长与网络问题。 */
export const friendlyChatError = (error: unknown): string => {
  const raw = error instanceof Error ? error.message : String(error);
  const text = raw.toLowerCase();
  const has = (...keys: string[]) => keys.some((key) => text.includes(key));
  const hasStatus = (status: number) => new RegExp(`(^|\\D)${status}(\\D|$)`).test(text);

  if (has('未配置 api key', '未配置 baseurl')) {
    return raw.replace(/^\[llm\]\s*/, '');
  }
  if (has('incorrect api key', 'invalid api key', 'invalid_api_key', 'authentication')
    || hasStatus(401)) {
    return '模型的 API Key 无效或已过期，请打开右上角「模型设置」重新填写';
  }
  if (has('insufficient_quota', 'insufficient quota', 'exceeded your current quota',
    'quota exceeded', 'balance', '余额不足', '欠费', 'arrears')) {
    return '模型账户额度已用尽，请充值或更换 API Key 后重试';
  }
  if (has('rate limit', 'too many requests') || hasStatus(429)) {
    return '模型服务正在限流，请稍等片刻再发送';
  }
  if (has('context_length', 'context length', 'maximum context', 'too many tokens', 'prompt is too long')) {
    return '这轮对话超出模型上下文长度，请新建对话后重试';
  }
  if (has('econnrefused', 'enotfound', 'etimedout', 'fetch failed', 'network', 'socket hang up')) {
    return '连不上模型服务，请检查网络、代理或模型地址';
  }
  return raw;
};

export const sendChatMessage = async (
  sessionId: string,
  text: string,
  emit: Emit,
  hooks?: ChatRuntimeHooks,
  seed?: ChatSeedMessage[],
): Promise<void> => {
  const session = getSession(sessionId);
  // 新会话才需要恢复历史，避免同一会话里重复注入
  if (session.messages.length === 0 && seed && seed.length > 0) {
    const history: ModelMessage[] = seed.map((item) => (
      item.role === 'user'
        ? { role: 'user', content: item.content }
        : { role: 'assistant', content: item.content }
    ));
    session.messages.push(...history);
  }
  session.messages.push({ role: 'user', content: text });
  const controller = new AbortController();
  activeTurns.set(sessionId, controller);
  await guardedRunTurn(sessionId, session, emit, hooks, controller);
};

/** 中断当前轮次；返回 false 表示没有正在跑的请求 */
export const cancelChatSession = (sessionId: string): boolean => {
  const controller = activeTurns.get(sessionId);
  if (!controller) return false;
  controller.abort();
  return true;
};

export const resetChatSession = (sessionId: string): void => {
  activeTurns.get(sessionId)?.abort();
  activeTurns.delete(sessionId);
  sessions.delete(sessionId);
};
