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
  occupiedMappedCells: string[];
  overwriteAuthorized: boolean;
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

export interface ExportMapping {
  id?: string;
  targetColId: string;
  targetName?: string;
  sourceId?: string;
  sourceLabel?: string;
  value?: string;
  sequence?: boolean;
  forceText?: boolean;
  steps?: SharedTransformStep[];
}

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
  overwriteAuthorized?: boolean;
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
  overwrittenCells?: string[];
  verification?: ExportVerificationReport;
  summary?: string;
}
