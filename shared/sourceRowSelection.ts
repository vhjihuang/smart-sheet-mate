export type SourceRowSkipReason =
  | "blank"
  | "repeated-header"
  | "numbering-helper"
  | "summary-row";

export interface SourceRowDecision {
  rowIndex: number;
  rowNumber: number;
  reason: SourceRowSkipReason | "possible-note";
}

export interface SourceRowSelection {
  includedIndexes: number[];
  skippedRows: SourceRowDecision[];
  reviewRows: SourceRowDecision[];
}

export interface SourceRowSelectionOptions {
  dataRowStart: number;
  headerStart: number;
  headerEnd: number;
}

export interface SourceHeaderCandidate {
  rowNumber: number;
  nonEmptyCount: number;
  labelCount: number;
  score: number;
}

export interface SourceStructureDetection {
  /** 最终采用的表头起始行（1-based） */
  headerStartRow: number;
  headerEndRow: number;
  /** 最终采用的数据起始行（1-based），已跳过空白、编号辅助行和汇总行 */
  dataStartRow: number;
  /** 自动检测得到的表头行（1-based） */
  detectedHeaderStartRow: number;
  /** 自动检测得到的数据起始行（1-based） */
  detectedDataStartRow: number;
  headerCandidates: SourceHeaderCandidate[];
  skippedRows: Array<{
    rowNumber: number;
    reason: "numbering-helper" | "summary-row";
  }>;
}

export interface SourceStructureOptions {
  headerStartRow?: number;
  dataStartRow?: number;
}

const NOTE_PREFIXES = [
  "说明",
  "备注",
  "填表说明",
  "提示",
  "注意",
  "注:",
  "注：",
];

const SUMMARY_PREFIXES = [
  "合计",
  "总计",
  "小计",
  "共计",
  "累计",
];

const normalizeCell = (value: string | null | undefined): string => (
  String(value ?? "").trim().replace(/\s+/g, "").toLowerCase()
);

const rawValues = (row: readonly (string | null | undefined)[]): string[] => (
  row.map((value) => String(value ?? "").trim()).filter(Boolean)
);

const compactValues = (row: readonly string[]): string[] => {
  const values = row.map(normalizeCell).filter(Boolean);
  return values.filter((value, index) => value !== values[index - 1]);
};

const rowSignature = (row: readonly string[]): string => compactValues(row).join("|");

const isEmptyRow = (row: readonly (string | null | undefined)[]): boolean => (
  rawValues(row).length === 0
);

/** 形如 1*、2* 的编号辅助行，或 1、2、3… 连续序号行，不是业务数据 */
const looksLikeNumberingHelper = (row: readonly (string | null | undefined)[]): boolean => {
  const values = compactValues(rawValues(row) as string[]);
  if (values.length < 3) return false;

  const starred = values.filter((value) => /^\d+\*+$/.test(value)).length;
  if (starred / values.length >= 0.5) return true;

  if (values.length < 5) return false;
  const integers = values.map((value) => (/^\d+$/.test(value) ? Number(value) : NaN));
  if (integers.some((value) => !Number.isSafeInteger(value))) return false;
  return integers.every((value, index) => (
    index === 0 ? value === 1 : value === integers[index - 1] + 1
  ));
};

const looksLikeSummaryRow = (row: readonly (string | null | undefined)[]): boolean => {
  const values = rawValues(row);
  if (values.length === 0) return false;
  return values.some((value) => SUMMARY_PREFIXES.some((prefix) => value.startsWith(prefix)));
};

const looksLikePossibleNote = (row: readonly string[]): boolean => {
  const values = compactValues(row);
  if (values.length === 0) return false;
  const joined = values.join("");
  if (NOTE_PREFIXES.some((prefix) => joined.startsWith(prefix))) return true;
  return values.length === 1 && NOTE_PREFIXES.some((prefix) => joined.includes(prefix));
};

const isLabelLike = (value: string): boolean => {
  if (!value) return false;
  if (/^\d+(?:\.\d+)?\*?$/.test(value)) return false;
  if (/^\d{4,}[-/年]\d{1,2}(?:[-/月]\d{1,2})?/.test(value)) return false;
  return true;
};

const scoreHeaderRow = (
  row: readonly (string | null | undefined)[],
  rowNumber: number,
): SourceHeaderCandidate => {
  // 合并单元格在 SheetJS 中会展开成整行重复值，先去掉连续重复再评分
  const values = compactValues(rawValues(row) as string[]);
  const labelCount = values.filter(isLabelLike).length;
  const titlePenalty = values.length > 0 && values.length <= 2 ? 5 : 0;
  return {
    rowNumber,
    nonEmptyCount: values.length,
    labelCount,
    score: labelCount - titlePenalty,
  };
};

const skipNonDataRows = (
  rows: readonly (readonly string[])[],
  startRow: number,
): { dataStartRow: number; skippedRows: SourceStructureDetection["skippedRows"] } => {
  const skippedRows: SourceStructureDetection["skippedRows"] = [];
  let rowNumber = Math.max(1, startRow);

  while (rowNumber <= rows.length) {
    const row = rows[rowNumber - 1] ?? [];
    if (isEmptyRow(row)) {
      rowNumber += 1;
      continue;
    }
    if (looksLikeNumberingHelper(row)) {
      skippedRows.push({ rowNumber, reason: "numbering-helper" });
      rowNumber += 1;
      continue;
    }
    if (looksLikeSummaryRow(row)) {
      skippedRows.push({ rowNumber, reason: "summary-row" });
      rowNumber += 1;
      continue;
    }
    break;
  }

  return { dataStartRow: rowNumber, skippedRows };
};

/** 自动识别源表结构：前 10 个非空行里选最像表头的一行，再跳过编号/汇总行找到数据起点 */
export function detectSourceStructure(
  rows: readonly (readonly string[])[],
  options: SourceStructureOptions = {},
): SourceStructureDetection {
  const headerCandidates: SourceHeaderCandidate[] = [];
  const scanLimit = Math.min(rows.length, 10);
  for (let index = 0; index < scanLimit; index += 1) {
    const row = rows[index] ?? [];
    if (isEmptyRow(row)) continue;
    headerCandidates.push(scoreHeaderRow(row, index + 1));
  }

  const detectedCandidate = headerCandidates.reduce<SourceHeaderCandidate | null>(
    (best, candidate) => (
      !best || candidate.score > best.score ? candidate : best
    ),
    null,
  );
  const detectedHeaderStartRow = detectedCandidate?.rowNumber ?? 1;
  const detected = skipNonDataRows(rows, detectedHeaderStartRow + 1);

  const headerStartRow = Number.isInteger(options.headerStartRow)
    ? Math.max(1, Number(options.headerStartRow))
    : detectedHeaderStartRow;
  const baseDataStart = Number.isInteger(options.dataStartRow)
    ? Math.max(headerStartRow + 1, Number(options.dataStartRow))
    : headerStartRow + 1;
  const resolved = skipNonDataRows(rows, baseDataStart);

  return {
    headerStartRow,
    headerEndRow: headerStartRow,
    dataStartRow: resolved.dataStartRow,
    detectedHeaderStartRow,
    detectedDataStartRow: detected.dataStartRow,
    headerCandidates,
    skippedRows: resolved.skippedRows,
  };
}

/** 统计数据行数：排除空白、编号辅助行和汇总行 */
export function countSourceDataRows(
  rows: readonly (readonly string[])[],
  dataStartRow: number,
): number {
  let count = 0;
  for (let rowNumber = Math.max(1, dataStartRow); rowNumber <= rows.length; rowNumber += 1) {
    const row = rows[rowNumber - 1] ?? [];
    if (isEmptyRow(row) || looksLikeNumberingHelper(row) || looksLikeSummaryRow(row)) continue;
    count += 1;
  }
  return count;
}

export function selectSourceRows(
  rows: readonly (readonly string[])[],
  options: SourceRowSelectionOptions,
): SourceRowSelection {
  const headerSignatures = new Set<string>();
  const safeHeaderStart = Math.max(0, options.headerStart);
  if (options.headerEnd >= safeHeaderStart) {
    const safeHeaderEnd = Math.min(rows.length - 1, options.headerEnd);
    for (let index = safeHeaderStart; index <= safeHeaderEnd; index += 1) {
      const signature = rowSignature(rows[index] ?? []);
      if (signature) headerSignatures.add(signature);
    }
  }

  const includedIndexes: number[] = [];
  const skippedRows: SourceRowDecision[] = [];
  const reviewRows: SourceRowDecision[] = [];

  for (let index = Math.max(0, options.dataRowStart); index < rows.length; index += 1) {
    const row = rows[index] ?? [];
    const signature = rowSignature(row);
    if (!signature) {
      skippedRows.push({ rowIndex: index, rowNumber: index + 1, reason: "blank" });
      continue;
    }
    if (headerSignatures.has(signature)) {
      skippedRows.push({ rowIndex: index, rowNumber: index + 1, reason: "repeated-header" });
      continue;
    }
    if (looksLikeNumberingHelper(row)) {
      skippedRows.push({ rowIndex: index, rowNumber: index + 1, reason: "numbering-helper" });
      continue;
    }
    if (looksLikeSummaryRow(row)) {
      skippedRows.push({ rowIndex: index, rowNumber: index + 1, reason: "summary-row" });
      continue;
    }

    includedIndexes.push(index);
    if (looksLikePossibleNote(row)) {
      reviewRows.push({ rowIndex: index, rowNumber: index + 1, reason: "possible-note" });
    }
  }

  return { includedIndexes, skippedRows, reviewRows };
}
