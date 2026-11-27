import type { ExportMapping } from "../../shared/exportPlan";
import type { MatchInputBase, MatchKeyPlan } from "../../shared/studentMatch";

export type {
  ExportMapping,
  ExportPlan,
  ExportPlanColumnFormat,
  ExportPlanColumnFormatVariant,
  ExportPlanFormatKind,
  ExportPlanIssue,
  ExportPlanIssueLevel,
  ExportPlanResponse,
  ExportPlanSheet,
  ExportPlanSourceRow,
  ExportPlanStyleSource,
  ExportRequest,
  ExportResult,
  ExportVerificationReport,
  TemplateCompatibilityReport,
  TemplateCompatibilityStatus,
  TemplateFeatureSummary,
} from "../../shared/exportPlan";

export type {
  MatchApplyResult,
  MatchCandidateDetail,
  MatchCellValue,
  MatchContext,
  MatchInputBase,
  MatchKeyField,
  MatchKeyPlan,
  MatchKeyStats,
  MatchPreview,
  MatchPreviewDetail,
  MatchResolution,
  MatchResolutionAction,
  MatchResolutionMap,
  MatchRowDetail,
  MatchRowResult,
  MatchRowStatus,
  MatchSummary,
  WorkingCopyBackup,
  WorkingCopyExportResult,
  WorkingCopyRestoreResult,
} from "../../shared/studentMatch";

export interface TaskView {
  id: string;
  status: string;
  sourcePath: string;
  targetPath: string;
  workingPath: string;
  outputPath: string | null;
  createdAt: string;
  updatedAt: string;
  errorMessage: string | null;
}

export interface TaskIssueView {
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

export interface AuditLogView {
  id: string;
  taskId: string;
  actor: "system" | "agent" | "user";
  action: string;
  detailsJson: string | null;
  createdAt: string;
}

export interface ToolExecutionView {
  id: string;
  taskId: string;
  toolName: string;
  argumentsJson: string;
  resultJson: string | null;
  status: "running" | "success" | "error";
  startedAt: string;
  finishedAt: string | null;
}

export interface TaskDetailView {
  task: TaskView;
  issues: TaskIssueView[];
  audit: AuditLogView[];
  executions: ToolExecutionView[];
}

export interface TaskMessageView {
  id: string;
  taskId: string;
  role: "user" | "assistant" | "tool" | "error";
  content: string;
  filesJson: string | null;
  toolName: string | null;
  toolInputJson: string | null;
  toolOutputJson: string | null;
  status: "running" | "success" | "error" | null;
  createdAt: string;
}

export interface WorkspaceInfoView {
  taskId: string;
  dir: string;
  sourcePath: string;
  targetPath: string;
  sourceCopyPath: string;
  targetOriginalPath: string;
  workingCopyPath: string;
  createdAt: string;
  updatedAt: string;
}

export interface MatchWorkbenchRequest {
  input: MatchInputBase;
  keys: MatchKeyPlan[];
  mappings?: ExportMapping[];
}

/** preload 通过 contextBridge 暴露的桥接方法集合 */
interface ElectronAPI {
  [key: string]: ((...args: unknown[]) => unknown) | undefined;
}

declare global {
  interface Window {
    electronAPI?: ElectronAPI;
  }
}
