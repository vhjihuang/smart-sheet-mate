import * as fs from 'fs';
import * as path from 'path';
import { streamText, isStepCount, jsonSchema, tool, type ModelMessage, type ToolSet } from 'ai';
import { createLlmModel, loadLlmConfig } from './llmConfig';
import { TOOL_DEFINITIONS, runTool } from '../tools/excelTools';

export type ChatEvent =
  | { type: 'text-delta'; text: string }
  | { type: 'tool-call'; toolCallId: string; toolName: string; input: unknown }
  | { type: 'tool-result'; toolCallId: string; toolName: string; output: unknown }
  | { type: 'done' }
  | { type: 'error'; message: string };

export interface ChatSeedMessage {
  role: 'user' | 'assistant';
  content: string;
}

type Emit = (event: ChatEvent) => void;

export interface ChatRuntimeHooks {
  prepareToolArgs?: (toolName: string, input: unknown) => unknown;
  onToolStart?: (toolName: string, input: unknown) => string | null | void;
  onToolResult?: (executionId: string | null, toolName: string, output: unknown) => void;
  onToolError?: (executionId: string | null, toolName: string, error: unknown) => void;
}

interface ChatSession {
  messages: ModelMessage[];
}

const sessions = new Map<string, ChatSession>();

const activeTurns = new Map<string, AbortController>();

const getSession = (sessionId: string): ChatSession => {
  const existing = sessions.get(sessionId);
  if (existing) return existing;
  const created: ChatSession = { messages: [] };
  sessions.set(sessionId, created);
  return created;
};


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


let skillPrompt: string | undefined;
let skillLoaded = false;

const loadSkillPrompt = (): string | undefined => {
  if (skillLoaded) return skillPrompt;
  skillLoaded = true;
  const skillPath = path.join(__dirname, '../../skills/excel-template-fill/SKILL.md');
  try {
    skillPrompt = fs
      .readFileSync(skillPath, 'utf8')
      .replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n/, '')
      .trim();
  } catch {
    console.warn('[chat] 未能加载 SKILL.md：', skillPath);
    skillPrompt = undefined;
  }
  return skillPrompt;
};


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
    system: loadSkillPrompt(),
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
  userMessage: ModelMessage,
): Promise<void> => {
  let cancelled = false;
  try {
    await runTurn(session, emit, hooks, controller.signal);
  } catch (error) {
    cancelled = controller.signal.aborted;
    if (!cancelled) emit({ type: 'error', message: friendlyChatError(error) });
  } finally {
    if (activeTurns.get(sessionId) === controller) {
      activeTurns.delete(sessionId);
    }
    if (cancelled) {
      const last = session.messages[session.messages.length - 1];
      if (last === userMessage) session.messages.pop();
    }
    emit({ type: 'done' });
  }
};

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
  if (activeTurns.has(sessionId)) {
    emit({ type: 'error', message: '上一轮对话尚未结束，请等待完成或先点击停止' });
    emit({ type: 'done' });
    return;
  }
  const session = getSession(sessionId);
  if (session.messages.length === 0 && seed && seed.length > 0) {
    const history: ModelMessage[] = seed.map((item) => (
      item.role === 'user'
        ? { role: 'user', content: item.content }
        : { role: 'assistant', content: item.content }
    ));
    session.messages.push(...history);
  }
  const userMessage: ModelMessage = { role: 'user', content: text };
  session.messages.push(userMessage);
  const controller = new AbortController();
  activeTurns.set(sessionId, controller);
  await guardedRunTurn(sessionId, session, emit, hooks, controller, userMessage);
};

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
