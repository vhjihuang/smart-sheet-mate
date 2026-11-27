/** 学生匹配的公共类型：AI 提出匹配键，程序做确定性计算与安全校验。 */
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
  /** 不阻断流程但必须让人知道的问题，例如身份证不合规导致生日/年龄无法生成 */
  warnings?: string[];
}

export interface MatchCellValue {
  label: string;
  value: string;
}

export interface MatchCandidateDetail {
  targetRow: number;
  values: MatchCellValue[];
  /** 按映射列 id（col-N）索引的目标值，供人工改值编辑器回显 */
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
  /** 本次实际使用的映射：来自调用方或模板档案 */
  mappings?: ExportMapping[];
}

export type MatchResolutionAction = "confirm" | "choose" | "new" | "ignore" | "keep_target";

/** 人工改的单元格值：key 为 col-<n>（目标列 0-based），写入时优先于映射结果 */
export type MatchCellOverrides = Record<string, string>;

export interface MatchResolution {
  sourceRow: number;
  action: MatchResolutionAction;
  targetRow?: number;
  note?: string;
  updatedAt: string;
  /** 人工指定优先写入的值；空字符串表示撤销该单元格的人工值 */
  cellOverrides?: MatchCellOverrides;
  /** 已经写入工作副本的时间；同一条处理结果不会重复应用 */
  appliedAt?: string;
  /** 标记为新学生时实际写入的目标行 */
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
  /** 需要人工关注但未阻断写入的问题，例如身份证格式不合法导致派生列为空 */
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
