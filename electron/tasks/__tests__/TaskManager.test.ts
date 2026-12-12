// @vitest-environment node
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import type { DatabaseSync } from "node:sqlite";
import { openTaskDatabase } from "../database";
import { TaskManager } from "../TaskManager";
import { TaskRepository } from "../TaskRepository";

let tempDirectory: string;
let dbPath: string;
let db: DatabaseSync;
let manager: TaskManager;

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-tasks-"));
  dbPath = path.join(tempDirectory, "tasks.sqlite");
  db = openTaskDatabase(dbPath);
  manager = new TaskManager(new TaskRepository(db));
});

afterEach(async () => {
  db.close();
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("TaskManager", () => {
  it("创建任务时按文件是否齐全决定初始状态", () => {
    const empty = manager.createTask();
    expect(empty.status).toBe("CREATED");

    const ready = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    expect(ready.status).toBe("FILES_SELECTED");
    expect(manager.listAudit(ready.id).some((log) => log.action === "task.created")).toBe(true);
  });

  it("按状态机推进并在导出后关闭状态", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.markAnalyzing(task.id);
    manager.markPlanning(task.id);
    manager.markReadyForReview(task.id);
    manager.markWaitingForExport(task.id);
    const exported = manager.markExported(task.id, "/out.xlsx");

    expect(exported.status).toBe("EXPORTED");
    expect(exported.outputPath).toBe("/out.xlsx");
    expect(() => manager.markAnalyzing(task.id)).toThrow(/非法任务状态迁移/);
    expect(manager.listAudit(task.id).length).toBeGreaterThanOrEqual(6);
  });

  it("导出失败会退回待复核状态", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.markAnalyzing(task.id);
    manager.markPlanning(task.id);
    manager.markReadyForReview(task.id);
    manager.markWaitingForExport(task.id);

    const failed = manager.markExportFailed(task.id, "文件被占用");
    expect(failed.status).toBe("READY_FOR_REVIEW");
    expect(failed.errorMessage).toBe("文件被占用");
  });

  it("记录工具执行与计划问题", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    const executionId = manager.recordToolStart(task.id, "inspect_export_plan", { sourcePath: "/a.xlsx" });
    manager.recordToolResult(executionId, task.id, "inspect_export_plan", { ok: true, canExport: false });

    const executions = manager.listToolExecutions(task.id);
    expect(executions).toHaveLength(1);
    expect(executions[0].status).toBe("success");

    manager.replacePlanIssues(task.id, [
      { code: "TARGET_CELLS_NOT_EMPTY", level: "error", message: "目标区域有内容", locations: ["A5"] },
    ]);
    expect(manager.listIssues(task.id)).toHaveLength(1);

    manager.replacePlanIssues(task.id, []);
    expect(manager.listIssues(task.id)).toHaveLength(0);
  });

  it("匹配需要人工处理时进入等待状态", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.markAnalyzing(task.id);
    const waiting = manager.markWaitingForUser(task.id);

    expect(waiting.status).toBe("WAITING_FOR_USER");
    expect(manager.listAudit(task.id).some((log) => log.action === "task.status_changed")).toBe(true);
  });

  it("创建工作区后能把工作副本路径写回任务", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    const updated = manager.setWorkingPath(task.id, "/workspaces/task/working-copy.xlsx");

    expect(updated.workingPath).toBe("/workspaces/task/working-copy.xlsx");
    expect(manager.listAudit(task.id).some((log) => log.action === "task.workspace_ready")).toBe(true);
  });

  it("人工标记问题已处理并留下审计", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.replacePlanIssues(task.id, [{
      code: "TARGET_CELLS_NOT_EMPTY",
      level: "error",
      message: "目标单元格已有内容",
    }]);
    const issue = manager.listIssues(task.id)[0];

    const resolved = manager.resolveIssue(task.id, issue.id);
    expect(resolved?.status).toBe("resolved");
    expect(resolved?.resolvedAt).toBeTruthy();
    expect(manager.listIssues(task.id)[0].status).toBe("resolved");
    expect(manager.listAudit(task.id).some((log) => log.action === "issue.resolved")).toBe(true);
    expect(manager.resolveIssue(task.id, issue.id)).toBeNull();
  });

  it("导出成功后归档所有未处理问题，避免旧模板的阻断继续展示", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.replacePlanIssues(task.id, [{
      code: "TARGET_CELLS_NOT_EMPTY",
      level: "error",
      message: "目标单元格已有内容",
    }, {
      code: "TARGET_ROWS_NOT_RESERVED",
      level: "error",
      message: "预留区域不足",
    }]);

    expect(manager.resolveOpenIssues(task.id, "导出成功")).toBe(2);
    expect(manager.listIssues(task.id).every((issue) => issue.status === "resolved")).toBe(true);
    expect(manager.listAudit(task.id).some((log) => log.action === "task.issues_auto_resolved")).toBe(true);

    expect(manager.resolveOpenIssues(task.id, "导出成功")).toBe(0);
  });

  it("删除任务时级联清理问题与审计记录", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.replacePlanIssues(task.id, [{
      code: "TARGET_CELLS_NOT_EMPTY",
      level: "error",
      message: "目标单元格已有内容",
    }]);
    manager.recordAudit(task.id, "user", "task.created", {});
    expect(manager.listIssues(task.id)).toHaveLength(1);

    manager.deleteTask(task.id);

    expect(manager.getTask(task.id)).toBeNull();
    expect(manager.listIssues(task.id)).toEqual([]);
    expect(manager.listAudit(task.id)).toEqual([]);
    expect(manager.listTasks().some((item) => item.id === task.id)).toBe(false);
  });

  it("启动时把运行中的任务标记为中断", () => {
    const first = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    const second = manager.createTask({ sourcePath: "/c.xlsx", targetPath: "/d.xlsx" });
    manager.markAnalyzing(first.id);
    manager.markAnalyzing(second.id);
    manager.markPlanning(second.id);

    expect(manager.recoverInterruptedTasks()).toBe(2);
    expect(manager.getTask(first.id)?.status).toBe("INTERRUPTED");
    expect(manager.getTask(second.id)?.status).toBe("INTERRUPTED");
    expect(manager.listAudit(first.id).some((log) => log.action === "task.interrupted_on_startup")).toBe(true);
  });

  it("重启后任务仍可读取", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    db.close();

    db = openTaskDatabase(dbPath);
    manager = new TaskManager(new TaskRepository(db));
    expect(manager.getTask(task.id)?.sourcePath).toBe("/a.xlsx");
  });

  it("持久化对话消息并在重启后按顺序读取", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.appendChatMessage(task.id, {
      role: "user",
      content: "把学生名单填进报名表",
      files: ["/a.xlsx", "/b.xlsx"],
    });
    manager.appendChatMessage(task.id, {
      id: "tool-1",
      role: "tool",
      content: "",
      toolName: "get_source_columns",
      toolInput: { sourcePath: "/a.xlsx" },
      status: "running",
    });
    manager.completeChatToolMessage(task.id, "tool-1", { ok: true });
    manager.appendChatMessage(task.id, { role: "assistant", content: "已读取源文件结构" });

    db.close();
    db = openTaskDatabase(dbPath);
    manager = new TaskManager(new TaskRepository(db));

    const messages = manager.listChatMessages(task.id);
    expect(messages.map((message) => message.role)).toEqual(["user", "tool", "assistant"]);
    expect(messages[0].filesJson).toBe(JSON.stringify(["/a.xlsx", "/b.xlsx"]));
    expect(messages[1].toolName).toBe("get_source_columns");
    expect(messages[1].status).toBe("success");
    expect(messages[1].toolOutputJson).toBe(JSON.stringify({ ok: true }));
    expect(messages[2].content).toBe("已读取源文件结构");
  });

  it("导出失败后再次导出成功会清空旧错误信息", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.markAnalyzing(task.id);
    manager.markPlanning(task.id);
    manager.markReadyForReview(task.id);
    manager.markWaitingForExport(task.id);
    manager.markExportFailed(task.id, "目标文件被占用");

    const exported = manager.markExported(task.id, "/out/final.xlsx");
    expect(exported.status).toBe("EXPORTED");
    expect(exported.errorMessage).toBeNull();
  });

  it("启动恢复会处理导出等待中的任务并结束残留的运行中工具", () => {
    const task = manager.createTask({ sourcePath: "/a.xlsx", targetPath: "/b.xlsx" });
    manager.markAnalyzing(task.id);
    manager.markPlanning(task.id);
    manager.markReadyForReview(task.id);
    manager.markWaitingForExport(task.id);
    manager.recordToolStart(task.id, "inspect_export_plan", {});
    manager.appendChatMessage(task.id, {
      id: "stale-tool",
      role: "tool",
      content: "",
      toolName: "inspect_export_plan",
      status: "running",
    });

    const recoveredCount = manager.recoverInterruptedTasks();
    expect(recoveredCount).toBe(1);
    expect(manager.getTask(task.id)?.status).toBe("INTERRUPTED");
    expect(manager.listToolExecutions(task.id)[0]?.status).toBe("error");
    expect(manager.listChatMessages(task.id)[0]?.status).toBe("error");
  });
});
