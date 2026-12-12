// @vitest-environment node
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import type { DatabaseSync } from "node:sqlite";
import { openTaskDatabase } from "../../tasks/database";
import { TaskManager } from "../../tasks/TaskManager";
import { TaskRepository } from "../../tasks/TaskRepository";
import { createChatHistoryRecorder } from "../chatHistory";

let tempDirectory: string;
let db: DatabaseSync;
let manager: TaskManager;

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-chat-"));
  db = openTaskDatabase(path.join(tempDirectory, "tasks.sqlite"));
  manager = new TaskManager(new TaskRepository(db));
});

afterEach(async () => {
  db.close();
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("createChatHistoryRecorder", () => {
  it("把一轮对话拆成助手文本、工具调用和最终回复", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    const recorder = createChatHistoryRecorder(manager, task.id);

    recorder.attach({ type: "text-delta", text: "我先读取" });
    recorder.attach({ type: "text-delta", text: "源文件结构。" });
    recorder.attach({
      type: "tool-call",
      toolCallId: "call-1",
      toolName: "get_source_columns",
      input: { sourcePath: "/a.xlsx" },
    });
    recorder.attach({
      type: "tool-result",
      toolCallId: "call-1",
      toolName: "get_source_columns",
      output: { ok: true, columns: [] },
    });
    recorder.attach({ type: "text-delta", text: "读取完成。" });
    recorder.attach({ type: "done" });

    const messages = manager.listChatMessages(task.id);
    expect(messages.map((message) => message.role)).toEqual(["assistant", "tool", "assistant"]);
    expect(messages[0].content).toBe("我先读取源文件结构。");
    expect(messages[1].id).toMatch(new RegExp(`^${task.id}:[^:]+:call-1$`));
    expect(messages[1].status).toBe("success");
    expect(messages[1].toolOutputJson).toBe(JSON.stringify({ ok: true, columns: [] }));
    expect(messages[2].content).toBe("读取完成。");
  });

  it("工具失败和错误事件也能留下记录", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    const recorder = createChatHistoryRecorder(manager, task.id);

    recorder.attach({
      type: "tool-call",
      toolCallId: "call-2",
      toolName: "inspect_export_plan",
      input: {},
    });
    recorder.attach({
      type: "tool-result",
      toolCallId: "call-2",
      toolName: "inspect_export_plan",
      output: { ok: false, error: "模板不可写" },
    });
    recorder.attach({ type: "error", message: "模型调用失败" });
    recorder.attach({ type: "done" });

    const messages = manager.listChatMessages(task.id);
    expect(messages.map((message) => message.role)).toEqual(["tool", "error"]);
    expect(messages[0].status).toBe("error");
    expect(messages[1].content).toBe("模型调用失败");
  });

  it("跨轮复用相同 toolCallId 时不会产生主键冲突或覆写旧结果", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    const firstTurn = createChatHistoryRecorder(manager, task.id);
    firstTurn.attach({ type: "tool-call", toolCallId: "call_0", toolName: "get_source_columns", input: { round: 1 } });
    firstTurn.attach({ type: "tool-result", toolCallId: "call_0", toolName: "get_source_columns", output: { ok: true, round: 1 } });
    firstTurn.attach({ type: "done" });

    const secondTurn = createChatHistoryRecorder(manager, task.id);
    secondTurn.attach({ type: "tool-call", toolCallId: "call_0", toolName: "get_source_columns", input: { round: 2 } });
    secondTurn.attach({ type: "tool-result", toolCallId: "call_0", toolName: "get_source_columns", output: { ok: true, round: 2 } });
    secondTurn.attach({ type: "done" });

    const messages = manager.listChatMessages(task.id);
    expect(messages).toHaveLength(2);
    expect(messages[0].id).not.toBe(messages[1].id);
    expect(messages[0].toolOutputJson).toBe(JSON.stringify({ ok: true, round: 1 }));
    expect(messages[1].toolOutputJson).toBe(JSON.stringify({ ok: true, round: 2 }));
  });
});
