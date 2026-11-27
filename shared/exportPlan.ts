import type { SharedTransformStep } from "./transform";

export type ExportPlanIssueLevel = "error" | "warning";

export interface ExportPlanIssue {
  code: string;
  level: ExportPlanIssueLevel;
  message: string;
  locations?: string[];
}

export interface ExportPlanSheet {
  name: string;
  state: "visible" | "hidden" | "veryHidden";
}

export type TemplateCompatibilityStatus = "compatible" | "review" | "blocked";

export interface TemplateFeatureSummary {
  formulaCount: number;
  mergeCount: number;
  dataValidationCount: number;
  conditionalFormattingCount: number;
  tableCount: number;
  chartCount: number;
  imageCount: number;
  externalLinkCount: number;
  pivotTableCount: number;
  embeddedObjectCount: number;
  hiddenSheetCount: number;
  protectedSheetCount: number;
  targetSheetProtected: boolean;
  hasWorkbookProtection: boolean;
  hasDigitalSignature: boolean;
  hasMacros: boolean;
  activeXControlCount: number;
}

export interface TemplateCompatibilityReport {
  status: TemplateCompatibilityStatus;
  summary: TemplateFeatureSummary;
}

export interface ExportVerificationReport {
  modifiedCellCount: number;
  verifiedFormulaCount: number;
  preservedSheetCount: number;
  verifiedComponentCount: number;
  recalculationRequired: boolean;
}

export interface ExportPlanSourceRow {
  rowNumber: number;
  reason: "blank" | "repeated-header" | "numbering-helper" | "summary-row" | "possible-note";
}

export type ExportPlanFormatKind =
  | "general"
  | "text"
  | "number"
  | "percentage"
  | "date"
  | "unknown";

export type ExportPlanStyleSource = "cell" | "row" | "column" | "default";

export interface ExportPlanColumnFormatVariant {
  formatKind: ExportPlanFormatKind;
  formatCode: string;
  styleSource: ExportPlanStyleSource;
  cellCount: number;
  locations: string[];
}

export interface ExportPlanColumnFormat {
  column: string;
  targetName: string;
  inspectedCellCount: number;
  mixed: boolean;
  unknownCellCount: number;
  variants: ExportPlanColumnFormatVariant[];
}

export interface ExportPlan {
  sourceSheetName: string;
  sourceHeaderStartRow: number;
  sourceHeaderEndRow: number;
  sourceDataStartRow: number;
  sourceDataRowCount: number;
  sourceSkippedRowCount: number;
  sourceReviewRowCount: number;
  sourceSkippedRows: ExportPlanSourceRow[];
  sourceReviewRows: ExportPlanSourceRow[];
  templateSheetName: string;
  templateHeaderStartRow: number;
  templateHeaderEndRow: number;
  writeStartRow: number;
  writeEndRow: number;
  templateSafeCapacity: number;
  templateLastSafeRow: number;
  capacityLimitingColumns: string[];
  mappedColumnCount: number;
  writeTypeSummary: {
    textCellCount: number;
    numericCellCount: number;
    warningCellCount: number;
  };
  columnFormats: ExportPlanColumnFormat[];
  workbookSheetCount: number;
  preservedSheets: ExportPlanSheet[];
  compatibility: TemplateCompatibilityReport;
  planToken: string;
  issues: ExportPlanIssue[];
  canExport: boolean;
}

export interface ExportPlanResponse {
  Status: number;
  Message: string;
  Plan?: ExportPlan;
}

/** 源列到目标列的映射，Agent 与导出服务共用 */
export interface ExportMapping {
  id?: string;
  targetColId: string;
  targetName?: string;
  /** 源列 ID；固定值或序号列可省略 */
  sourceId?: string;
  sourceLabel?: string;
  /** 固定值：整列写入该值，优先于 sourceId */
  value?: string;
  /** 序号：按目标数据区行号写入 1..N */
  sequence?: boolean;
  forceText?: boolean;
  steps?: SharedTransformStep[];
}

/**
 * 用户确认导出所需的完整请求。
 * 由 inspect_export_plan 生成并随计划一起返回；Agent 没有导出工具，实际执行由界面触发。
 */
export interface ExportRequest {
  sourcePath: string;
  sourceSheetIndex?: number;
  sourceHeaderStartRow: number;
  sourceHeaderEndRow: number;
  sourceDataStartRow: number;
  templatePath: string;
  templateSheetIndex?: number;
  templateHeaderStartRow: number;
  templateHeaderEndRow: number;
  templateDataStartRow: number;
  mappings: ExportMapping[];
  planToken: string;
  /** 由界面附加，用于把导出结果写回任务状态 */
  taskId?: string;
}

export interface ExportResult {
  ok: boolean;
  canceled?: boolean;
  error?: string;
  issues?: ExportPlanIssue[];
  outputPath?: string;
  outputSha256?: string;
  templateSha256?: string;
  modifiedCellCount?: number;
  verification?: ExportVerificationReport;
  summary?: string;
}
