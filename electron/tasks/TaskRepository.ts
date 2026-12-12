import type { DatabaseSync } from "node:sqlite";
import type { AuditLog, ChatMessage, Task, TaskIssue, TaskStatus, ToolExecution } from "./types";

interface TaskRow {
  id: string;
  status: string;
  source_path: string;
  target_path: string;
  working_path: string;
  output_path: string | null;
  created_at: string;
  updated_at: string;
  error_message: string | null;
}

interface ToolExecutionRow {
  id: string;
  task_id: string;
  tool_name: string;
  arguments_json: string;
  result_json: string | null;
  status: string;
  started_at: string;
  finished_at: string | null;
}

interface IssueRow {
  id: string;
  task_id: string;
  type: string;
  severity: string;
  location_json: string | null;
  description: string;
  suggested_actions_json: string | null;
  status: string;
  resolution_json: string | null;
  created_at: string;
  resolved_at: string | null;
}

interface AuditRow {
  id: string;
  task_id: string;
  actor: string;
  action: string;
  details_json: string | null;
  created_at: string;
}

interface ChatMessageRow {
  id: string;
  task_id: string;
  role: string;
  content: string;
  files_json: string | null;
  tool_name: string | null;
  tool_input_json: string | null;
  tool_output_json: string | null;
  status: string | null;
  created_at: string;
}

const toTask = (row: TaskRow): Task => ({
  id: row.id,
  status: row.status as TaskStatus,
  sourcePath: row.source_path,
  targetPath: row.target_path,
  workingPath: row.working_path,
  outputPath: row.output_path,
  createdAt: row.created_at,
  updatedAt: row.updated_at,
  errorMessage: row.error_message,
});

const toToolExecution = (row: ToolExecutionRow): ToolExecution => ({
  id: row.id,
  taskId: row.task_id,
  toolName: row.tool_name,
  argumentsJson: row.arguments_json,
  resultJson: row.result_json,
  status: row.status as ToolExecution["status"],
  startedAt: row.started_at,
  finishedAt: row.finished_at,
});

const toIssue = (row: IssueRow): TaskIssue => ({
  id: row.id,
  taskId: row.task_id,
  type: row.type,
  severity: row.severity,
  locationJson: row.location_json,
  description: row.description,
  suggestedActionsJson: row.suggested_actions_json,
  status: row.status as TaskIssue["status"],
  resolutionJson: row.resolution_json,
  createdAt: row.created_at,
  resolvedAt: row.resolved_at,
});

const toAudit = (row: AuditRow): AuditLog => ({
  id: row.id,
  taskId: row.task_id,
  actor: row.actor as AuditLog["actor"],
  action: row.action,
  detailsJson: row.details_json,
  createdAt: row.created_at,
});

const toChatMessage = (row: ChatMessageRow): ChatMessage => ({
  id: row.id,
  taskId: row.task_id,
  role: row.role as ChatMessage["role"],
  content: row.content,
  filesJson: row.files_json,
  toolName: row.tool_name,
  toolInputJson: row.tool_input_json,
  toolOutputJson: row.tool_output_json,
  status: row.status as ChatMessage["status"],
  createdAt: row.created_at,
});

export class TaskRepository {
  constructor(private readonly db: DatabaseSync) {}

  createTask(task: Task): void {
    this.db.prepare(`
      INSERT INTO tasks (
        id, status, source_path, target_path, working_path,
        output_path, created_at, updated_at, error_message
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      task.id,
      task.status,
      task.sourcePath,
      task.targetPath,
      task.workingPath,
      task.outputPath,
      task.createdAt,
      task.updatedAt,
      task.errorMessage,
    );
  }

  getTask(id: string): Task | null {
    const row = this.db.prepare("SELECT * FROM tasks WHERE id = ?").get(id) as TaskRow | undefined;
    return row ? toTask(row) : null;
  }

  listTasks(limit = 20): Task[] {
    const rows = this.db.prepare(
      "SELECT * FROM tasks ORDER BY updated_at DESC LIMIT ?",
    ).all(limit) as unknown as TaskRow[];
    return rows.map(toTask);
  }

  runInTransaction<T>(work: () => T): T {
    this.db.exec("BEGIN");
    try {
      const value = work();
      this.db.exec("COMMIT");
      return value;
    } catch (error) {
      try {
        this.db.exec("ROLLBACK");
      } catch {
      }
      throw error;
    }
  }

  deleteTask(id: string): void {
    this.runInTransaction(() => {
      this.db.prepare("DELETE FROM tool_executions WHERE task_id = ?").run(id);
      this.db.prepare("DELETE FROM issues WHERE task_id = ?").run(id);
      this.db.prepare("DELETE FROM audit_logs WHERE task_id = ?").run(id);
      this.db.prepare("DELETE FROM chat_messages WHERE task_id = ?").run(id);
      this.db.prepare("DELETE FROM tasks WHERE id = ?").run(id);
    });
  }

  listTasksByStatuses(statuses: TaskStatus[]): Task[] {
    if (statuses.length === 0) return [];
    const placeholders = statuses.map(() => "?").join(", ");
    const rows = this.db.prepare(
      `SELECT * FROM tasks WHERE status IN (${placeholders}) ORDER BY updated_at DESC`,
    ).all(...statuses) as unknown as TaskRow[];
    return rows.map(toTask);
  }

  updateStatus(id: string, status: TaskStatus, updatedAt: string, errorMessage: string | null = null): void {
    this.db.prepare(
      "UPDATE tasks SET status = ?, updated_at = ?, error_message = ? WHERE id = ?",
    ).run(status, updatedAt, errorMessage, id);
  }

  updateFiles(
    id: string,
    sourcePath: string,
    targetPath: string,
    workingPath: string,
    status: TaskStatus,
    updatedAt: string,
  ): void {
    this.db.prepare(`
      UPDATE tasks
      SET source_path = ?, target_path = ?, working_path = ?, status = ?, updated_at = ?
      WHERE id = ?
    `).run(sourcePath, targetPath, workingPath, status, updatedAt, id);
  }

  setOutput(id: string, outputPath: string, status: TaskStatus, updatedAt: string): void {
    this.db.prepare(
      "UPDATE tasks SET output_path = ?, status = ?, updated_at = ?, error_message = NULL WHERE id = ?",
    ).run(outputPath, status, updatedAt, id);
  }

  setWorkingPath(id: string, workingPath: string, updatedAt: string): void {
    this.db.prepare(
      "UPDATE tasks SET working_path = ?, updated_at = ? WHERE id = ?",
    ).run(workingPath, updatedAt, id);
  }

  insertToolExecution(execution: ToolExecution): void {
    this.db.prepare(`
      INSERT INTO tool_executions (
        id, task_id, tool_name, arguments_json, result_json,
        status, started_at, finished_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      execution.id,
      execution.taskId,
      execution.toolName,
      execution.argumentsJson,
      execution.resultJson,
      execution.status,
      execution.startedAt,
      execution.finishedAt,
    );
  }

  finishToolExecution(
    id: string,
    status: "success" | "error",
    resultJson: string,
    finishedAt: string,
  ): void {
    this.db.prepare(
      "UPDATE tool_executions SET status = ?, result_json = ?, finished_at = ? WHERE id = ?",
    ).run(status, resultJson, finishedAt, id);
  }

  listToolExecutions(taskId: string): ToolExecution[] {
    const rows = this.db.prepare(
      "SELECT * FROM tool_executions WHERE task_id = ? ORDER BY started_at ASC",
    ).all(taskId) as unknown as ToolExecutionRow[];
    return rows.map(toToolExecution);
  }

  deleteOpenIssues(taskId: string): void {
    this.db.prepare("DELETE FROM issues WHERE task_id = ? AND status = 'open'").run(taskId);
  }

  insertIssue(issue: TaskIssue): void {
    this.db.prepare(`
      INSERT INTO issues (
        id, task_id, type, severity, location_json, description,
        suggested_actions_json, status, resolution_json, created_at, resolved_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      issue.id,
      issue.taskId,
      issue.type,
      issue.severity,
      issue.locationJson,
      issue.description,
      issue.suggestedActionsJson,
      issue.status,
      issue.resolutionJson,
      issue.createdAt,
      issue.resolvedAt,
    );
  }

  listIssues(taskId: string): TaskIssue[] {
    const rows = this.db.prepare(
      "SELECT * FROM issues WHERE task_id = ? ORDER BY created_at ASC",
    ).all(taskId) as unknown as IssueRow[];
    return rows.map(toIssue);
  }

  resolveIssue(
    id: string,
    taskId: string,
    resolutionJson: string,
    resolvedAt: string,
  ): void {
    this.db.prepare(
      "UPDATE issues SET status = 'resolved', resolution_json = ?, resolved_at = ? WHERE id = ? AND task_id = ?",
    ).run(resolutionJson, resolvedAt, id, taskId);
  }

  resolveOpenIssues(taskId: string, resolutionJson: string, resolvedAt: string): number {
    const result = this.db.prepare(
      "UPDATE issues SET status = 'resolved', resolution_json = ?, resolved_at = ? WHERE task_id = ? AND status = 'open'",
    ).run(resolutionJson, resolvedAt, taskId);
    return Number(result.changes);
  }

  addAudit(log: AuditLog): void {
    this.db.prepare(`
      INSERT INTO audit_logs (id, task_id, actor, action, details_json, created_at)
      VALUES (?, ?, ?, ?, ?, ?)
    `).run(log.id, log.taskId, log.actor, log.action, log.detailsJson, log.createdAt);
  }

  listAudit(taskId: string): AuditLog[] {
    const rows = this.db.prepare(
      "SELECT * FROM audit_logs WHERE task_id = ? ORDER BY created_at ASC",
    ).all(taskId) as unknown as AuditRow[];
    return rows.map(toAudit);
  }

  insertChatMessage(message: ChatMessage): void {
    this.db.prepare(`
      INSERT INTO chat_messages (
        id, task_id, role, content, files_json, tool_name,
        tool_input_json, tool_output_json, status, created_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      message.id,
      message.taskId,
      message.role,
      message.content,
      message.filesJson,
      message.toolName,
      message.toolInputJson,
      message.toolOutputJson,
      message.status,
      message.createdAt,
    );
  }

  updateChatToolResult(
    id: string,
    taskId: string,
    toolOutputJson: string,
    status: ChatMessage["status"],
  ): void {
    this.db.prepare(
      "UPDATE chat_messages SET tool_output_json = ?, status = ? WHERE id = ? AND task_id = ?",
    ).run(toolOutputJson, status, id, taskId);
  }

  failRunningToolsForTask(taskId: string, finishedAt: string): void {
    const errorPayload = JSON.stringify({ error: "应用异常退出导致工具执行中断" });
    this.db.prepare(
      "UPDATE tool_executions SET status = 'error', result_json = COALESCE(result_json, ?), finished_at = ? WHERE task_id = ? AND status = 'running'",
    ).run(errorPayload, finishedAt, taskId);
    this.db.prepare(
      "UPDATE chat_messages SET status = 'error', tool_output_json = COALESCE(tool_output_json, ?) WHERE task_id = ? AND role = 'tool' AND status = 'running'",
    ).run(errorPayload, taskId);
  }

  listChatMessages(taskId: string): ChatMessage[] {
    const rows = this.db.prepare(
      "SELECT * FROM chat_messages WHERE task_id = ? ORDER BY created_at ASC, rowid ASC",
    ).all(taskId) as unknown as ChatMessageRow[];
    return rows.map(toChatMessage);
  }
}
