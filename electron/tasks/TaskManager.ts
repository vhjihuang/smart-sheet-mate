import { randomUUID } from "node:crypto";
import type { ExportPlanIssue } from "../../shared/exportPlan";
import { TaskRepository } from "./TaskRepository";
import type {
  AppendChatMessageInput,
  AuditLog,
  ChatMessage,
  CreateTaskInput,
  Task,
  TaskIssue,
  TaskStatus,
  ToolExecution,
} from "./types";

const ALLOWED_TRANSITIONS: Record<TaskStatus, TaskStatus[]> = {
  CREATED: ["FILES_SELECTED", "ANALYZING", "CANCELLED", "FAILED"],
  FILES_SELECTED: ["ANALYZING", "CANCELLED", "FAILED"],
  ANALYZING: ["PLANNING", "READY_FOR_REVIEW", "WAITING_FOR_USER", "FAILED", "CANCELLED", "INTERRUPTED"],
  PLANNING: ["ANALYZING", "EXECUTING", "VERIFYING", "READY_FOR_REVIEW", "WAITING_FOR_USER", "FAILED", "CANCELLED", "INTERRUPTED"],
  EXECUTING: ["VERIFYING", "WAITING_FOR_USER", "FAILED", "CANCELLED", "INTERRUPTED"],
  VERIFYING: ["EXECUTING", "READY_FOR_REVIEW", "WAITING_FOR_USER", "FAILED", "CANCELLED", "INTERRUPTED"],
  WAITING_FOR_USER: ["ANALYZING", "PLANNING", "EXECUTING", "CANCELLED", "FAILED"],
  READY_FOR_REVIEW: ["ANALYZING", "WAITING_FOR_EXPORT", "PLANNING", "FAILED", "CANCELLED"],
  WAITING_FOR_EXPORT: ["EXPORTED", "READY_FOR_REVIEW", "FAILED", "CANCELLED"],
  EXPORTED: [],
  FAILED: ["ANALYZING"],
  CANCELLED: [],
  INTERRUPTED: ["ANALYZING", "CANCELLED"],
};

const now = (): string => new Date().toISOString();

const safeJson = (value: unknown): string => {
  try {
    return JSON.stringify(value ?? null);
  } catch {
    return JSON.stringify(String(value));
  }
};

/** 可选字段没有值时保持 NULL，避免和显式的 null 混淆。 */
const optionalJson = (value: unknown): string | null => (
  value === undefined ? null : safeJson(value)
);

/**
 * 任务状态规则集中在这里：只有本类能改任务状态，写入数据库的每一次变化都附审计记录。
 * Agent 和界面都不能直接操作 tasks 表。
 */
export class TaskManager {
  constructor(private readonly repository: TaskRepository) {}

  createTask(input: CreateTaskInput = {}): Task {
    const timestamp = now();
    const sourcePath = input.sourcePath ?? "";
    const targetPath = input.targetPath ?? "";
    const task: Task = {
      id: randomUUID(),
      status: sourcePath && targetPath ? "FILES_SELECTED" : "CREATED",
      sourcePath,
      targetPath,
      workingPath: input.workingPath ?? "",
      outputPath: null,
      createdAt: timestamp,
      updatedAt: timestamp,
      errorMessage: null,
    };
    this.repository.createTask(task);
    this.audit(task.id, "system", "task.created", {
      sourcePath,
      targetPath,
      status: task.status,
    });
    return task;
  }

  getTask(id: string): Task | null {
    return this.repository.getTask(id);
  }

  listTasks(limit = 20): Task[] {
    return this.repository.listTasks(limit);
  }

  /** 删除任务记录；运行中的对话由主进程拦截，这里不做状态限制。 */
  deleteTask(id: string): Task {
    const task = this.requireTask(id);
    this.repository.deleteTask(id);
    return task;
  }

  updateFiles(id: string, sourcePath: string, targetPath: string): Task {
    const task = this.requireTask(id);
    if (task.status === "EXPORTED" || task.status === "CANCELLED") {
      throw new Error(`任务已结束，不能再修改文件：${task.status}`);
    }
    const status = task.status === "CREATED" || task.status === "FILES_SELECTED"
      ? (sourcePath && targetPath ? "FILES_SELECTED" : "CREATED")
      : task.status;
    this.repository.updateFiles(id, sourcePath, targetPath, task.workingPath, status, now());
    if (task.sourcePath !== sourcePath || task.targetPath !== targetPath) {
      this.audit(id, "user", "task.files_updated", { sourcePath, targetPath });
    }
    return this.requireTask(id);
  }

  setWorkingPath(id: string, workingPath: string): Task {
    this.requireTask(id);
    this.repository.setWorkingPath(id, workingPath, now());
    this.audit(id, "system", "task.workspace_ready", { workingPath });
    return this.requireTask(id);
  }

  transition(id: string, to: TaskStatus, reason = "", errorMessage: string | null = null): Task {
    const task = this.requireTask(id);
    if (task.status === to) return task;
    if (!ALLOWED_TRANSITIONS[task.status].includes(to)) {
      throw new Error(`非法任务状态迁移：${task.status} → ${to}`);
    }
    this.repository.updateStatus(id, to, now(), errorMessage);
    this.audit(id, "system", "task.status_changed", { from: task.status, to, reason });
    return this.requireTask(id);
  }

  markAnalyzing(id: string): Task {
    return this.transition(id, "ANALYZING", "开始分析文件");
  }

  markPlanning(id: string): Task {
    const task = this.requireTask(id);
    if (task.status === "ANALYZING" || task.status === "READY_FOR_REVIEW") {
      return this.transition(id, "PLANNING", "开始生成填入计划");
    }
    return task;
  }

  markReadyForReview(id: string): Task {
    const task = this.requireTask(id);
    if (task.status === "ANALYZING" || task.status === "PLANNING") {
      return this.transition(id, "READY_FOR_REVIEW", "计划已通过校验");
    }
    return task;
  }

  markWaitingForExport(id: string): Task {
    return this.transition(id, "WAITING_FOR_EXPORT", "用户确认导出");
  }

  markWaitingForUser(id: string): Task {
    const task = this.requireTask(id);
    if (["ANALYZING", "PLANNING", "EXECUTING", "VERIFYING", "WAITING_FOR_USER"].includes(task.status)) {
      return this.transition(id, "WAITING_FOR_USER", "等待人工处理匹配");
    }
    return task;
  }

  markExported(id: string, outputPath: string): Task {
    const task = this.requireTask(id);
    const exportable: TaskStatus[] = [
      "ANALYZING",
      "PLANNING",
      "EXECUTING",
      "VERIFYING",
      "WAITING_FOR_USER",
      "READY_FOR_REVIEW",
      "WAITING_FOR_EXPORT",
      "EXPORTED",
    ];
    if (!exportable.includes(task.status)) return task;
    this.repository.setOutput(id, outputPath, "EXPORTED", now());
    this.audit(id, "system", "task.exported", { outputPath });
    return this.requireTask(id);
  }

  markWorkingCopyRestored(id: string): Task {
    const task = this.requireTask(id);
    if (task.status === "EXPORTED") {
      this.repository.updateStatus(id, "WAITING_FOR_USER", now(), null);
      this.audit(id, "system", "task.status_changed", {
        from: task.status,
        to: "WAITING_FOR_USER",
        reason: "恢复工作副本备份",
      });
    }
    return this.requireTask(id);
  }

  markExportFailed(id: string, errorMessage: string): Task {
    const task = this.requireTask(id);
    if (task.status === "WAITING_FOR_EXPORT") {
      this.repository.updateStatus(id, "READY_FOR_REVIEW", now(), errorMessage);
      this.audit(id, "system", "task.export_failed", { errorMessage });
      return this.requireTask(id);
    }
    return task;
  }

  markFailed(id: string, errorMessage: string): Task {
    return this.transition(id, "FAILED", "任务失败", errorMessage);
  }

  markInterrupted(id: string): Task {
    return this.transition(id, "INTERRUPTED", "应用中断");
  }

  /** 应用启动时把上次未完成的任务标记为中断，避免永远停在运行中状态。 */
  recoverInterruptedTasks(): number {
    const activeStatuses: TaskStatus[] = ["ANALYZING", "PLANNING", "EXECUTING", "VERIFYING"];
    const tasks = this.repository.listTasksByStatuses(activeStatuses);
    for (const task of tasks) {
      this.repository.updateStatus(
        task.id,
        "INTERRUPTED",
        now(),
        "应用上次退出时任务尚未完成，可继续对话恢复",
      );
      this.audit(task.id, "system", "task.interrupted_on_startup", { from: task.status });
    }
    return tasks.length;
  }

  recordToolStart(taskId: string, toolName: string, args: unknown): string {
    const execution: ToolExecution = {
      id: randomUUID(),
      taskId,
      toolName,
      argumentsJson: safeJson(args),
      resultJson: null,
      status: "running",
      startedAt: now(),
      finishedAt: null,
    };
    this.repository.insertToolExecution(execution);
    this.audit(taskId, "agent", "tool.started", { toolName, executionId: execution.id });
    return execution.id;
  }

  recordToolResult(executionId: string | null, taskId: string, toolName: string, output: unknown): void {
    if (!executionId) return;
    const success = Boolean((output as { ok?: boolean } | null)?.ok);
    this.repository.finishToolExecution(
      executionId,
      success ? "success" : "error",
      safeJson(output),
      now(),
    );
    this.audit(taskId, "agent", "tool.finished", { toolName, executionId, success });
  }

  recordToolError(executionId: string | null, taskId: string, toolName: string, error: unknown): void {
    if (!executionId) return;
    const message = error instanceof Error ? error.message : String(error);
    this.repository.finishToolExecution(executionId, "error", safeJson({ error: message }), now());
    this.audit(taskId, "agent", "tool.failed", { toolName, executionId, message });
  }

  replacePlanIssues(taskId: string, issues: ExportPlanIssue[]): void {
    this.repository.deleteOpenIssues(taskId);
    const timestamp = now();
    for (const issue of issues) {
      const record: TaskIssue = {
        id: randomUUID(),
        taskId,
        type: issue.code,
        severity: issue.level,
        locationJson: safeJson(issue.locations ?? []),
        description: issue.message,
        suggestedActionsJson: "[]",
        status: "open",
        resolutionJson: null,
        createdAt: timestamp,
        resolvedAt: null,
      };
      this.repository.insertIssue(record);
    }
    this.audit(taskId, "system", "task.issues_updated", { count: issues.length });
  }

  listIssues(taskId: string): TaskIssue[] {
    return this.repository.listIssues(taskId);
  }

  /** 人工标记问题已处理；已经处理过的问题返回 null。 */
  resolveIssue(taskId: string, issueId: string, resolution: unknown = { note: "人工标记已处理" }): TaskIssue | null {
    this.requireTask(taskId);
    const issue = this.repository.listIssues(taskId).find((item) => item.id === issueId);
    if (!issue || issue.status === "resolved") return null;
    const resolvedAt = now();
    const resolutionJson = safeJson(resolution);
    this.repository.resolveIssue(issueId, taskId, resolutionJson, resolvedAt);
    this.audit(taskId, "user", "issue.resolved", { issueId, type: issue.type });
    return {
      ...issue,
      status: "resolved",
      resolutionJson,
      resolvedAt,
    };
  }

  /** 导出成功后归档所有未处理问题：旧模板/旧映射时期的判定不应继续以 open 展示。 */
  resolveOpenIssues(taskId: string, note: string): number {
    this.requireTask(taskId);
    const count = this.repository.resolveOpenIssues(
      taskId,
      safeJson({ note }),
      now(),
    );
    if (count > 0) {
      this.audit(taskId, "system", "task.issues_auto_resolved", { count, note });
    }
    return count;
  }

  listAudit(taskId: string): AuditLog[] {
    return this.repository.listAudit(taskId);
  }

  listToolExecutions(taskId: string): ToolExecution[] {
    return this.repository.listToolExecutions(taskId);
  }

  /** 记录一条对话消息；工具调用由调用方传入 provider 的 toolCallId 作为 id。 */
  appendChatMessage(taskId: string, input: AppendChatMessageInput): ChatMessage {
    this.requireTask(taskId);
    const message: ChatMessage = {
      id: input.id ?? randomUUID(),
      taskId,
      role: input.role,
      content: input.content,
      filesJson: input.files && input.files.length > 0 ? safeJson(input.files) : null,
      toolName: input.toolName ?? null,
      toolInputJson: optionalJson(input.toolInput),
      toolOutputJson: optionalJson(input.toolOutput),
      status: input.status ?? null,
      createdAt: now(),
    };
    this.repository.insertChatMessage(message);
    return message;
  }

  /** 工具返回后补齐结果；ok === false 视为工具级失败，其余按成功处理。 */
  completeChatToolMessage(taskId: string, id: string, output: unknown): void {
    this.requireTask(taskId);
    const ok = (output as { ok?: boolean } | null | undefined)?.ok;
    this.repository.updateChatToolResult(id, taskId, safeJson(output), ok === false ? "error" : "success");
  }

  listChatMessages(taskId: string): ChatMessage[] {
    return this.repository.listChatMessages(taskId);
  }

  /** 供人工纠正等上层流程写入审计，不暴露状态修改能力。 */
  recordAudit(taskId: string, actor: AuditLog["actor"], action: string, details: unknown): void {
    this.requireTask(taskId);
    this.audit(taskId, actor, action, details);
  }

  private requireTask(id: string): Task {
    const task = this.repository.getTask(id);
    if (!task) throw new Error(`任务不存在：${id}`);
    return task;
  }

  private audit(taskId: string, actor: AuditLog["actor"], action: string, details: unknown): void {
    this.repository.addAudit({
      id: randomUUID(),
      taskId,
      actor,
      action,
      detailsJson: safeJson(details),
      createdAt: now(),
    });
  }
}
