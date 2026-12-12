import type { ExportMapping } from "./exportPlan";

export type MatchFieldKind = "unique_id" | "name" | "class" | "other";

export interface MatchKeyField {
  sourceId: string;
  targetColId: string;
  label?: string;
  kind: MatchFieldKind;
}

export interface MatchKeyPlan {
  id: string;
  fields: MatchKeyField[];
  reason?: string;
}

export type MatchRowStatus = "matched" | "ambiguous" | "missing" | "conflict";

export interface MatchRowResult {
  sourceRow: number;
  targetRows: number[];
  status: MatchRowStatus;
  keyMasked: string;
  reasons: string[];
}

export interface MatchSummary {
  sourceRowCount: number;
  targetRowCount: number;
  matchedCount: number;
  ambiguousCount: number;
  missingCount: number;
  conflictCount: number;
  targetOnlyCount: number;
  autoMergeAllowed: boolean;
  autoApplyAllowed: boolean;
  conflictCheckComplete: boolean;
  uncheckedMappingCount: number;
  keyUniqueInSource: boolean;
  keyUniqueInTarget: boolean;
  containsUniqueIdentifier: boolean;
  coverage: number;
}

export interface MatchIssueCount {
  code: string;
  count: number;
}

export interface MatchPreview {
  summary: MatchSummary;
  rows: MatchRowResult[];
  issues: MatchIssueCount[];
  warnings?: string[];
}

export interface MatchCellValue {
  label: string;
  value: string;
}

export interface MatchCandidateDetail {
  targetRow: number;
  values: MatchCellValue[];
  valuesByColId?: Record<string, string>;
}

export interface MatchRowDetail extends MatchRowResult {
  sourceValues: MatchCellValue[];
  candidates: MatchCandidateDetail[];
}

export interface MatchPreviewDetail extends Omit<MatchPreview, "rows"> {
  rows: MatchRowDetail[];
  sourceColumns: string[];
  targetColumns: string[];
  mappings?: ExportMapping[];
}

export type MatchResolutionAction = "confirm" | "choose" | "new" | "ignore" | "keep_target";

export type MatchCellOverrides = Record<string, string>;

export interface MatchResolution {
  sourceRow: number;
  action: MatchResolutionAction;
  targetRow?: number;
  note?: string;
  updatedAt: string;
  cellOverrides?: MatchCellOverrides;
  appliedAt?: string;
  appliedOperationId?: string;
  appliedTargetRow?: number;
}

export type MatchResolutionMap = Record<string, MatchResolution>;

export interface MatchContext {
  input: MatchInputBase;
  keys: MatchKeyPlan[];
  mappings?: ExportMapping[];
  summary?: MatchSummary;
  savedAt: string;
}

export interface MatchApplyResult {
  ok: boolean;
  error?: string;
  operationId?: string;
  updatedRowCount?: number;
  appendedRowCount?: number;
  writtenCellCount?: number;
  skippedCellCount?: number;
  backupPath?: string;
  workingCopyPath?: string;
  message?: string;
  issues?: string[];
  warnings?: string[];
  resolutions?: MatchResolutionMap;
}

export interface WorkingCopyExportResult {
  ok: boolean;
  canceled?: boolean;
  error?: string;
  outputPath?: string;
  message?: string;
}

export interface WorkingCopyBackup {
  path: string;
  fileName: string;
  createdAt: string;
  sizeBytes: number;
  kind: "apply" | "before_restore";
}

export interface WorkingCopyRestoreResult {
  ok: boolean;
  error?: string;
  restoredFrom?: string;
  safetyBackupPath?: string;
  message?: string;
  resolutions?: MatchResolutionMap;
}

export interface MatchKeyStats {
  keyId: string;
  fields: MatchKeyField[];
  sourceNonEmpty: number;
  targetNonEmpty: number;
  sourceUnique: number;
  targetUnique: number;
  sourceDuplicateGroups: number;
  targetDuplicateGroups: number;
  overlapUnique: number;
  coverage: number;
  uniqueInSource: boolean;
  uniqueInTarget: boolean;
  containsUniqueIdentifier: boolean;
  autoMergeAllowed: boolean;
}

export interface MatchKeyInspection {
  keys: MatchKeyStats[];
  sourceRowCount: number;
  targetRowCount: number;
}

export interface MatchInputBase {
  sourcePath: string;
  targetPath: string;
  sourceSheetIndex?: number;
  sourceHeaderStartRow: number;
  sourceHeaderEndRow: number;
  sourceDataStartRow: number;
  targetSheetIndex?: number;
  targetHeaderStartRow: number;
  targetHeaderEndRow: number;
  targetDataStartRow: number;
}
