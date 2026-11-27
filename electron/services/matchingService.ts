/**
 * 学生匹配的确定性执行层。
 *
 * 这里不判断“姓名是不是同一个人”，只按 AI 给出的匹配键计算结果：
 * - 键是否唯一、覆盖多少、哪些行歧义/冲突；
 * - 仅姓名等非唯一标识不自动合并；
 * - 冲突只报告，不自动覆盖。
 * 所有返回值都不包含学生姓名、证件号等原始值，避免随工具结果发给远程模型。
 */
import * as fs from "node:fs/promises";
import * as XLSX from "xlsx";
import { selectSourceRows } from "../../shared/sourceRowSelection";
import { applyPipeline, normalizeTransformSteps } from "../../shared/transform";
import type { ExportMapping } from "../../shared/exportPlan";
import type {
  MatchCellValue,
  MatchInputBase,
  MatchIssueCount,
  MatchKeyInspection,
  MatchKeyPlan,
  MatchKeyStats,
  MatchPreview,
  MatchPreviewDetail,
  MatchRowResult,
  MatchSummary,
} from "../../shared/studentMatch";
import { collectDataQualityWarnings } from "./dataQualityService";

export interface IndexedRow {
  rowNumber: number;
  values: unknown[];
}

interface KeyContext {
  plan: MatchKeyPlan;
  sourceIndexes: number[];
  targetIndexes: number[];
  containsUniqueIdentifier: boolean;
}

const hasValue = (value: unknown): boolean => value != null && String(value).trim() !== "";

const hasAnyValue = (row: unknown[]): boolean => Array.isArray(row) && row.some(hasValue);

const columnIndex = (id: string, prefix: "src" | "col"): number => {
  const match = String(id ?? "").match(new RegExp(`^${prefix}-(\\d+)$`));
  return match ? Number(match[1]) : -1;
};

/** 只做确定性的文本归一化：全角转半角、去空白、统一大小写。 */
export const normalizeMatchValue = (value: unknown): string => String(value ?? "")
  .replace(/[\uFF01-\uFF5E]/g, (char) => String.fromCharCode(char.charCodeAt(0) - 0xfee0))
  .replace(/\s+/g, "")
  .toUpperCase();

/** 工具结果里只出现脱敏值，例如 张*、9900********0011。 */
export const maskMatchValue = (value: unknown): string => {
  const text = String(value ?? "").trim();
  if (!text) return "(空)";
  if (text.length <= 2) return "*".repeat(text.length);
  if (text.length <= 6) return `${text[0]}${"*".repeat(text.length - 2)}${text.slice(-1)}`;
  return `${text.slice(0, 2)}${"*".repeat(Math.min(6, text.length - 4))}${text.slice(-2)}`;
};

const readSheetRows = async (filePath: string, sheetIndex: number): Promise<unknown[][]> => {
  const buffer = await fs.readFile(filePath);
  const workbook = XLSX.read(buffer, { type: "buffer", cellDates: true, raw: false });
  const sheetName = workbook.SheetNames[sheetIndex];
  if (!sheetName) throw new Error(`工作表 ${sheetIndex + 1} 不存在`);
  return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
    header: 1,
    raw: false,
    defval: "",
  }) as unknown[][];
};

const loadSourceRows = async (input: MatchInputBase): Promise<IndexedRow[]> => {
  const allRows = await readSheetRows(input.sourcePath, (input.sourceSheetIndex ?? 1) - 1);
  const selection = selectSourceRows(allRows as string[][], {
    dataRowStart: Number(input.sourceDataStartRow) - 1,
    headerStart: Number(input.sourceHeaderStartRow) - 1,
    headerEnd: Number(input.sourceHeaderEndRow) - 1,
  });
  return selection.includedIndexes
    .map((index) => ({ rowNumber: index + 1, values: allRows[index] ?? [] }))
    .filter((row) => hasAnyValue(row.values));
};

const loadTargetRows = async (input: MatchInputBase): Promise<IndexedRow[]> => {
  const allRows = await readSheetRows(input.targetPath, (input.targetSheetIndex ?? 1) - 1);
  const rows: IndexedRow[] = [];
  for (let index = Math.max(0, Number(input.targetDataStartRow) - 1); index < allRows.length; index += 1) {
    const values = allRows[index] ?? [];
    if (hasAnyValue(values)) rows.push({ rowNumber: index + 1, values });
  }
  return rows;
};

export interface MatchRowsSnapshot {
  sourceRows: IndexedRow[];
  targetRows: IndexedRow[];
}

/** 供人工纠正后的写入服务复用同一套取行规则。 */
export const loadMatchRows = async (input: MatchInputBase): Promise<MatchRowsSnapshot> => ({
  sourceRows: await loadSourceRows(input),
  targetRows: await loadTargetRows(input),
});

const loadHeaderLabels = async (
  filePath: string,
  sheetIndex: number,
  startRow: number,
  endRow: number,
): Promise<string[]> => {
  const allRows = await readSheetRows(filePath, sheetIndex);
  const from = Math.max(0, Number(startRow) - 1);
  const to = Math.max(from + 1, Number(endRow));
  const headerRows = allRows.slice(from, to);
  const columnCount = headerRows.reduce((max, row) => Math.max(max, row?.length ?? 0), 0);
  return Array.from({ length: columnCount }, (_, index) => {
    const labels = headerRows
      .map((row) => String(row?.[index] ?? "").trim())
      .filter(Boolean);
    return labels.length ? [...new Set(labels)].join(" / ") : `列 ${index + 1}`;
  });
};

const toContext = (plan: MatchKeyPlan): KeyContext => ({
  plan,
  sourceIndexes: (plan.fields ?? []).map((field) => columnIndex(field.sourceId, "src")),
  targetIndexes: (plan.fields ?? []).map((field) => columnIndex(field.targetColId, "col")),
  containsUniqueIdentifier: (plan.fields ?? []).some((field) => field.kind === "unique_id"),
});

const buildKey = (values: unknown[], indexes: number[]): string => {
  if (indexes.length === 0 || indexes.some((index) => index < 0)) return "";
  const parts = indexes.map((index) => normalizeMatchValue(values[index]));
  if (parts.some((part) => part === "")) return "";
  return parts.join("\u0001");
};

const buildMaskedKey = (values: unknown[], indexes: number[]): string => {
  if (indexes.length === 0 || indexes.some((index) => index < 0)) return "(无)";
  return indexes.map((index) => maskMatchValue(values[index])).join(" / ");
};

const indexRows = (rows: IndexedRow[], indexes: number[]): Map<string, number[]> => {
  const map = new Map<string, number[]>();
  for (const row of rows) {
    const key = buildKey(row.values, indexes);
    if (!key) continue;
    const list = map.get(key) ?? [];
    list.push(row.rowNumber);
    map.set(key, list);
  }
  return map;
};

const countDuplicateGroups = (map: Map<string, number[]>): number => {
  let count = 0;
  for (const rows of map.values()) if (rows.length > 1) count += 1;
  return count;
};

const conflictReasons = (
  sourceValues: unknown[],
  targetValues: unknown[],
  mappings: ExportMapping[] | undefined,
  targetLabels: string[] = [],
): string[] => {
  const reasons: string[] = [];
  for (const mapping of mappings ?? []) {
    // 固定值和序号是用户显式指定的覆盖值，不参与“源值与目标值不一致”的冲突统计
    if (mapping.value != null || mapping.sequence) continue;
    const sourceIndex = columnIndex(mapping.sourceId ?? "", "src");
    const targetIndex = columnIndex(mapping.targetColId, "col");
    if (sourceIndex < 0 || targetIndex < 0) continue;
    const sourceText = applyPipeline(
      String(sourceValues[sourceIndex] ?? ""),
      normalizeTransformSteps(mapping.steps),
    ).trim();
    const targetText = String(targetValues[targetIndex] ?? "").trim();
    if (targetText !== "" && sourceText !== ""
      && normalizeMatchValue(sourceText) !== normalizeMatchValue(targetText)) {
      // 带上目标列名，避免用户看到“值冲突”却不知道该看哪一列
      const label = (targetLabels[targetIndex] || mapping.targetName || mapping.targetColId)
        .replace(/:/g, " ")
        .trim();
      reasons.push(`TARGET_VALUE_CONFLICT:${mapping.targetColId}:${label}`);
    }
  }
  return [...new Set(reasons)];
};

const keyStats = (
  sourceMap: Map<string, number[]>,
  targetMap: Map<string, number[]>,
  context: KeyContext,
): MatchKeyStats => {
  const sourceDuplicateGroups = countDuplicateGroups(sourceMap);
  const targetDuplicateGroups = countDuplicateGroups(targetMap);
  const sourceUnique = sourceMap.size;
  const targetUnique = targetMap.size;
  let overlapUnique = 0;
  for (const key of sourceMap.keys()) if (targetMap.has(key)) overlapUnique += 1;
  const uniqueInSource = sourceDuplicateGroups === 0;
  const uniqueInTarget = targetDuplicateGroups === 0;
  return {
    keyId: context.plan.id,
    fields: context.plan.fields,
    sourceNonEmpty: [...sourceMap.values()].reduce((sum, rows) => sum + rows.length, 0),
    targetNonEmpty: [...targetMap.values()].reduce((sum, rows) => sum + rows.length, 0),
    sourceUnique,
    targetUnique,
    sourceDuplicateGroups,
    targetDuplicateGroups,
    overlapUnique,
    coverage: sourceUnique === 0 ? 0 : Number((overlapUnique / sourceUnique).toFixed(4)),
    uniqueInSource,
    uniqueInTarget,
    containsUniqueIdentifier: context.containsUniqueIdentifier,
    autoMergeAllowed: context.containsUniqueIdentifier && uniqueInSource && uniqueInTarget && overlapUnique > 0,
  };
};

export const inspectMatchKeys = async (
  input: MatchInputBase,
  keys: MatchKeyPlan[],
): Promise<MatchKeyInspection> => {
  if (!keys.length) throw new Error("至少需要一个候选匹配键");
  const sourceRows = await loadSourceRows(input);
  const targetRows = await loadTargetRows(input);
  const stats = keys.map((plan) => {
    const context = toContext(plan);
    return keyStats(
      indexRows(sourceRows, context.sourceIndexes),
      indexRows(targetRows, context.targetIndexes),
      context,
    );
  });
  return { keys: stats, sourceRowCount: sourceRows.length, targetRowCount: targetRows.length };
};

export const previewStudentMatch = async (
  input: MatchInputBase,
  keys: MatchKeyPlan[],
  mappings?: ExportMapping[],
): Promise<MatchPreview> => {
  if (!keys.length) throw new Error("至少需要一个匹配键");
  const sourceRows = await loadSourceRows(input);
  const targetRows = await loadTargetRows(input);
  const context = toContext(keys[0]);
  const sourceMap = indexRows(sourceRows, context.sourceIndexes);
  const targetMap = indexRows(targetRows, context.targetIndexes);
  const stats = keyStats(sourceMap, targetMap, context);
  const targetByRow = new Map(targetRows.map((row) => [row.rowNumber, row]));
  const targetLabels = await loadHeaderLabels(
    input.targetPath,
    (input.targetSheetIndex ?? 1) - 1,
    Number(input.targetHeaderStartRow),
    Number(input.targetHeaderEndRow),
  );

  // 写入前体检：身份证/电话/性别等格式问题必须提前提示，不能等写入后才发现
  const sourceLabels = await loadHeaderLabels(
    input.sourcePath,
    (input.sourceSheetIndex ?? 1) - 1,
    Number(input.sourceHeaderStartRow),
    Number(input.sourceHeaderEndRow),
  );
  const warnings = collectDataQualityWarnings(mappings, sourceRows, sourceLabels, targetLabels);

  const rows: MatchRowResult[] = [];
  const issueCounter = new Map<string, number>();
  const addIssue = (reason: string) => {
    const code = reason.split(":")[0];
    issueCounter.set(code, (issueCounter.get(code) ?? 0) + 1);
  };

  for (const sourceRow of sourceRows) {
    const key = buildKey(sourceRow.values, context.sourceIndexes);
    const keyMasked = buildMaskedKey(sourceRow.values, context.sourceIndexes);
    const candidates = key ? (targetMap.get(key) ?? []) : [];
    const reasons: string[] = [];
    let status: MatchRowResult["status"] = "matched";

    if (!key) {
      status = "missing";
      reasons.push("SOURCE_KEY_EMPTY");
    } else if (candidates.length === 0) {
      status = "missing";
      reasons.push("NO_TARGET_MATCH");
    } else if (candidates.length > 1) {
      status = "ambiguous";
      reasons.push("DUPLICATE_TARGET_KEY");
    } else if ((sourceMap.get(key)?.length ?? 0) > 1) {
      status = "ambiguous";
      reasons.push("DUPLICATE_SOURCE_KEY");
    } else {
      const target = targetByRow.get(candidates[0]);
      const conflicts = target
        ? conflictReasons(sourceRow.values, target.values, mappings, targetLabels)
        : [];
      if (conflicts.length > 0) {
        status = "conflict";
        reasons.push(...conflicts);
      } else if (!context.containsUniqueIdentifier) {
        status = "ambiguous";
        reasons.push("KEY_HAS_NO_UNIQUE_IDENTIFIER");
      }
    }

    reasons.forEach(addIssue);
    rows.push({ sourceRow: sourceRow.rowNumber, targetRows: candidates, status, keyMasked, reasons });
  }

  const sourceKeys = new Set(sourceMap.keys());
  let targetOnlyCount = 0;
  for (const [key, targetRowNumbers] of targetMap) {
    if (!sourceKeys.has(key)) targetOnlyCount += targetRowNumbers.length;
  }

  const count = (status: MatchRowResult["status"]) => rows.filter((row) => row.status === status).length;
  // 所有受支持的转换步骤都已参与冲突核对，不再有“未检查映射”
  const uncheckedMappingCount = 0;
  const conflictCheckComplete = true;
  const summary: MatchSummary = {
    sourceRowCount: sourceRows.length,
    targetRowCount: targetRows.length,
    matchedCount: count("matched"),
    ambiguousCount: count("ambiguous"),
    missingCount: count("missing"),
    conflictCount: count("conflict"),
    targetOnlyCount,
    autoMergeAllowed: stats.autoMergeAllowed,
    autoApplyAllowed: stats.autoMergeAllowed
      && conflictCheckComplete
      && count("ambiguous") === 0
      && count("conflict") === 0,
    conflictCheckComplete,
    uncheckedMappingCount,
    keyUniqueInSource: stats.uniqueInSource,
    keyUniqueInTarget: stats.uniqueInTarget,
    containsUniqueIdentifier: stats.containsUniqueIdentifier,
    coverage: stats.coverage,
  };

  const issues: MatchIssueCount[] = [...issueCounter.entries()]
    .map(([code, countValue]) => ({ code, count: countValue }))
    .sort((a, b) => b.count - a.count);

  return { summary, rows, issues, warnings };
};

/**
 * 人工纠正页使用的完整结果：带原始值和表头。
 * 只允许本地 IPC 调用，禁止接入 Agent 工具结果。
 */
export const previewStudentMatchDetail = async (
  input: MatchInputBase,
  keys: MatchKeyPlan[],
  mappings?: ExportMapping[],
): Promise<MatchPreviewDetail> => {
  const [sourceRows, targetRows, sourceHeaders, targetHeaders] = await Promise.all([
    loadSourceRows(input),
    loadTargetRows(input),
    loadHeaderLabels(
      input.sourcePath,
      (input.sourceSheetIndex ?? 1) - 1,
      input.sourceHeaderStartRow,
      input.sourceHeaderEndRow,
    ),
    loadHeaderLabels(
      input.targetPath,
      (input.targetSheetIndex ?? 1) - 1,
      input.targetHeaderStartRow,
      input.targetHeaderEndRow,
    ),
  ]);

  // 模板语义来自调用方传入的映射（首次由 Agent 提议、用户确认，之后来自模板档案）
  const effectiveMappings = mappings ?? [];
  const preview = await previewStudentMatch(input, keys, effectiveMappings);

  const context = toContext(keys[0]);
  const sourceIndexes = [...new Set([
    ...context.sourceIndexes,
    ...effectiveMappings.map((mapping) => columnIndex(mapping.sourceId ?? "", "src")),
  ].filter((index) => index >= 0))].sort((a, b) => a - b).slice(0, 30);
  const targetIndexes = [...new Set([
    ...context.targetIndexes,
    ...effectiveMappings.map((mapping) => columnIndex(mapping.targetColId, "col")),
  ].filter((index) => index >= 0))].sort((a, b) => a - b).slice(0, 30);

  const sourceByRow = new Map(sourceRows.map((row) => [row.rowNumber, row.values]));
  const targetByRow = new Map(targetRows.map((row) => [row.rowNumber, row.values]));
  const toCell = (values: unknown[] | undefined, index: number, headers: string[]): MatchCellValue => ({
    label: headers[index] ?? `列 ${index + 1}`,
    value: String(values?.[index] ?? ""),
  });

  return {
    ...preview,
    mappings: effectiveMappings,
    rows: preview.rows.map((row) => ({
      ...row,
      sourceValues: sourceIndexes.map((index) => toCell(sourceByRow.get(row.sourceRow), index, sourceHeaders)),
      candidates: row.targetRows.map((targetRow) => ({
        targetRow,
        values: targetIndexes.map((index) => toCell(targetByRow.get(targetRow), index, targetHeaders)),
        valuesByColId: Object.fromEntries(effectiveMappings.map((mapping) => [
          mapping.targetColId,
          String(targetByRow.get(targetRow)?.[columnIndex(mapping.targetColId, "col")] ?? ""),
        ])),
      })),
    })),
    sourceColumns: sourceIndexes.map((index) => sourceHeaders[index] ?? `列 ${index + 1}`),
    targetColumns: targetIndexes.map((index) => targetHeaders[index] ?? `列 ${index + 1}`),
  };
};
