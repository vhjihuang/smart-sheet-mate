/** 任务状态机与持久化模型的公共类型。 */

export type TaskStatus =
  | "CREATED"
  | "FILES_SELECTED"
  | "ANALYZING"
  | "PLANNING"
  | "EXECUTING"
  | "VERIFYING"
  | "WAITING_FOR_USER"
  | "READY_FOR_REVIEW"
  | "WAITING_FOR_EXPORT"
  | "EXPORTED"
  | "FAILED"
  | "CANCELLED"
  | "INTERRUPTED";

export interface Task {
  id: string;
  status: TaskStatus;
  sourcePath: string;
  targetPath: string;
  workingPath: string;
  outputPath: string | null;
  createdAt: string;
  updatedAt: string;
  errorMessage: string | null;
}

export interface ToolExecution {
  id: string;
  taskId: string;
  toolName: string;
  argumentsJson: string;
  resultJson: string | null;
  status: "running" | "success" | "error";
  startedAt: string;
  finishedAt: string | null;
}

export interface TaskIssue {
  id: string;
  taskId: string;
  type: string;
  severity: string;
  locationJson: string | null;
  description: string;
  suggestedActionsJson: string | null;
  status: "open" | "resolved";
  resolutionJson: string | null;
  createdAt: string;
  resolvedAt: string | null;
}

export interface AuditLog {
  id: string;
  taskId: string;
  actor: "system" | "agent" | "user";
  action: string;
  detailsJson: string | null;
  createdAt: string;
}

export type ChatMessageRole = "user" | "assistant" | "tool" | "error";

/** 持久化到任务库的对话消息，用于打开旧任务时恢复工作台。 */
export interface ChatMessage {
  id: string;
  taskId: string;
  role: ChatMessageRole;
  content: string;
  filesJson: string | null;
  toolName: string | null;
  toolInputJson: string | null;
  toolOutputJson: string | null;
  status: "running" | "success" | "error" | null;
  createdAt: string;
}

export interface AppendChatMessageInput {
  id?: string;
  role: ChatMessageRole;
  content: string;
  files?: string[];
  toolName?: string;
  toolInput?: unknown;
  toolOutput?: unknown;
  status?: ChatMessage["status"];
}

export interface CreateTaskInput {
  sourcePath?: string;
  targetPath?: string;
  workingPath?: string;
}
