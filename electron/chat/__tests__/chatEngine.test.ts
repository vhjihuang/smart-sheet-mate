// @vitest-environment node
import { afterEach, describe, expect, it, vi } from "vitest";

const streamTextMock = vi.hoisted(() => vi.fn());

vi.mock("ai", () => ({
  streamText: streamTextMock,
  isStepCount: (count: number) => count,
  jsonSchema: (schema: unknown) => schema,
  tool: (definition: unknown) => definition,
}));

vi.mock("../llmConfig", () => ({
  loadLlmConfig: () => ({
    providerId: "deepseek",
    baseURL: "https://api.deepseek.com/v1",
    model: "deepseek-chat",
    apiKey: "sk-test",
  }),
  createLlmModel: () => "mock-model",
}));

vi.mock("../../tools/excelTools", () => ({
  TOOL_DEFINITIONS: [],
  runTool: vi.fn(),
}));

import {
  cancelChatSession,
  closeChatEngine,
  friendlyChatError,
  resetChatSession,
  sendChatMessage,
  type ChatEvent,
} from "../chatEngine";

afterEach(async () => {
  streamTextMock.mockReset();
  await closeChatEngine();
});

describe("friendlyChatError", () => {
  it("将常见网络与鉴权错误转换为中文提示", () => {
    expect(friendlyChatError(new Error("401 Unauthorized"))).toContain("API Key 无效或已过期");
    expect(friendlyChatError(new Error("insufficient_quota"))).toContain("额度已用尽");
    expect(friendlyChatError(new Error("429 Too Many Requests"))).toContain("限流");
    expect(friendlyChatError(new Error("maximum context length exceeded"))).toContain("上下文长度");
    expect(friendlyChatError(new Error("fetch failed ECONNREFUSED"))).toContain("连不上模型服务");
  });
});

describe("sendChatMessage", () => {
  it("流式推送文本与工具事件并在结束后发送 done", async () => {
    streamTextMock.mockReturnValue({
      fullStream: (async function* () {
        yield { type: "text-delta", text: "你好" };
        yield { type: "tool-call", toolCallId: "c1", toolName: "get_source_columns", input: {} };
        yield { type: "tool-result", toolCallId: "c1", toolName: "get_source_columns", output: { ok: true } };
      })(),
      response: Promise.resolve({
        messages: [{ role: "assistant", content: "你好" }],
      }),
    });

    const events: ChatEvent[] = [];
    await sendChatMessage("session-1", "帮我检查模板", (event) => events.push(event));

    expect(events).toEqual([
      { type: "text-delta", text: "你好" },
      { type: "tool-call", toolCallId: "c1", toolName: "get_source_columns", input: {} },
      { type: "tool-result", toolCallId: "c1", toolName: "get_source_columns", output: { ok: true } },
      { type: "done" },
    ]);
  });

  it("同一 sessionId 并发发送时拒绝第二轮且不覆盖首轮句柄", async () => {
    let releaseFirstTurn: (() => void) | undefined;
    const firstTurnGate = new Promise<void>((resolve) => {
      releaseFirstTurn = resolve;
    });

    streamTextMock.mockImplementation(() => ({
      fullStream: (async function* () {
        yield { type: "text-delta", text: "第一轮开始" };
        await firstTurnGate;
        yield { type: "text-delta", text: "第一轮结束" };
      })(),
      response: Promise.resolve({
        messages: [{ role: "assistant", content: "第一轮开始第一轮结束" }],
      }),
    }));

    const firstEvents: ChatEvent[] = [];
    const secondEvents: ChatEvent[] = [];
    const firstPromise = sendChatMessage("session-concurrent", "第一句", (event) => firstEvents.push(event));

    await Promise.resolve();
    await sendChatMessage("session-concurrent", "第二句", (event) => secondEvents.push(event));

    expect(secondEvents).toEqual([
      { type: "error", message: "上一轮对话尚未结束，请等待完成或先点击停止" },
      { type: "done" },
    ]);

    releaseFirstTurn?.();
    await firstPromise;
    expect(firstEvents[firstEvents.length - 1]).toEqual({ type: "done" });
  });

  it("取消进行中的轮次时不发射错误事件并允许重新发送", async () => {
    streamTextMock.mockImplementation(({ abortSignal }: { abortSignal?: AbortSignal }) => ({
      fullStream: (async function* () {
        yield { type: "text-delta", text: "处理中" };
        if (abortSignal?.aborted) throw new Error("aborted");
        await new Promise<void>((_, reject) => {
          abortSignal?.addEventListener("abort", () => reject(new Error("aborted")), { once: true });
        });
      })(),
      response: Promise.resolve({ messages: [] }),
    }));

    const events: ChatEvent[] = [];
    const turnPromise = sendChatMessage("session-cancel", "长任务", (event) => events.push(event));

    await Promise.resolve();
    expect(cancelChatSession("session-cancel")).toBe(true);
    await turnPromise;

    expect(events.some((event) => event.type === "error")).toBe(false);
    expect(events[events.length - 1]).toEqual({ type: "done" });
    resetChatSession("session-cancel");
  });
});
