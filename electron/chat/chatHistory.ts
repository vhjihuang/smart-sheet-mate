import { randomUUID } from 'node:crypto';
import type { TaskManager } from '../tasks/TaskManager';

/**
 * 对话历史记录器只消费流事件，不改变事件本身；
 * 记录失败不阻断对话，避免历史持久化影响主流程。
 */
type HistoryEvent =
  | { type: 'text-delta'; text: string }
  | { type: 'tool-call'; toolCallId: string; toolName: string; input: unknown }
  | { type: 'tool-result'; toolCallId: string; toolName: string; output: unknown }
  | { type: 'error'; message: string }
  | { type: 'done' };

export interface ChatHistoryRecorder {
  attach: (event: HistoryEvent) => void;
}

export const createChatHistoryRecorder = (
  manager: TaskManager,
  taskId: string,
): ChatHistoryRecorder => {
  let assistantId: string | null = null;
  let assistantText = '';

  const flushAssistant = () => {
    if (assistantId && assistantText.trim() !== '') {
      manager.appendChatMessage(taskId, {
        id: assistantId,
        role: 'assistant',
        content: assistantText,
      });
    }
    assistantId = null;
    assistantText = '';
  };

  // provider 的 toolCallId 只保证单轮内唯一，加任务前缀避免跨轮冲突
  const toolMessageId = (toolCallId: string) => `${taskId}:${toolCallId}`;

  return {
    attach: (event) => {
      try {
        switch (event.type) {
          case 'text-delta':
            if (!assistantId) assistantId = randomUUID();
            assistantText += event.text;
            break;
          case 'tool-call':
            flushAssistant();
            manager.appendChatMessage(taskId, {
              id: toolMessageId(event.toolCallId),
              role: 'tool',
              content: '',
              toolName: event.toolName,
              toolInput: event.input,
              status: 'running',
            });
            break;
          case 'tool-result':
            manager.completeChatToolMessage(taskId, toolMessageId(event.toolCallId), event.output);
            break;
          case 'error':
            flushAssistant();
            manager.appendChatMessage(taskId, {
              role: 'error',
              content: event.message,
              status: 'error',
            });
            break;
          case 'done':
            flushAssistant();
            break;
          default:
            break;
        }
      } catch (error) {
        console.error('[chat-history] 记录失败', error);
      }
    },
  };
};
