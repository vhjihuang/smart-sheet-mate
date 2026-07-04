import type { TargetColumn, SourceColumn, ExcelRow, RowRole } from "@/types";

const normalizeHeaderCell = (cell?: string): string => cell?.trim() || "";

const HEADER_KEYWORDS = [
  "姓名",
  "名称",
  "性别",
  "身份证",
  "身份证号",
  "身份证号码",
  "学号",
  "工号",
  "班级",
  "年级",
  "学校",
  "电话",
  "手机号",
  "出生",
  "日期",
  "成绩",
  "分数",
  "地址",
  "科目",
  "编号",
  "代码",
];

const TITLE_KEYWORDS = [
  "汇总表",
  "统计表",
  "信息表",
  "模板",
  "名单",
  "名册",
  "花名册",
  "情况表",
  "台账",
  "登记表",
];

const NOTE_KEYWORDS = [
  "说明",
  "备注",
  "填表",
  "提示",
  "注意",
  "单位",
  "要求",
  "联系人",
  "联系电话",
  "注：",
  "注:",
];

const HEADER_SCAN_LIMIT = 12;
const ROWS_TO_INSPECT = 50;

interface RowProfile {
  rowIndex: number;
  values: string[];
  normalizedValues: string[];
  nonEmptyCount: number;
  uniqueCount: number;
  textLikeCount: number;
  numericLikeCount: number;
  shortLabelCount: number;
  headerKeywordHits: number;
  titleKeywordHits: number;
  noteKeywordHits: number;
  averageLength: number;
  repeatedValue: boolean;
  signature: string;
  role: Exclude<RowRole, "repeat-header">;
  headerScore: number;
  dataScore: number;
}

interface HeaderCandidate {
  start: number;
  end: number;
  effectiveRows: number[];
  score: number;
  noteGap: boolean;
}

export interface RecommendedSourceLayout {
  headerStart: number;
  headerEnd: number;
  dataStart: number;
}

export interface RecommendedTemplateHeaderRange {
  headerStart: number;
  headerEnd: number;
}

export interface LayoutRecommendationMetadata {
  rowRoles: RowRole[];
  confidence: "high" | "medium" | "low";
  hints: string[];
  effectiveHeaderRows: number[];
  repeatHeaderRows: number[];
  firstEffectiveDataRow: number;
}

export interface SourceLayoutRecommendation extends RecommendedSourceLayout {
  metadata: LayoutRecommendationMetadata;
}

export interface TemplateHeaderRecommendation extends RecommendedTemplateHeaderRange {
  metadata: LayoutRecommendationMetadata;
}

const getNonEmptyCells = (row?: ExcelRow): string[] => {
  return (row?.DataList || []).map(normalizeHeaderCell).filter(Boolean);
};

const normalizeToken = (value: string): string => {
  return value.replace(/\s+/g, "").replace(/[（(].*?[)）]/g, "").toLowerCase();
};

const normalizeSignatureTokens = (values: string[]): string[] => {
  return values
    .map(normalizeToken)
    .filter(Boolean);
};

const normalizeRowSignature = (row?: ExcelRow): string => {
  return normalizeSignatureTokens(getNonEmptyCells(row)).join("|");
};

const countKeywordHits = (values: string[], keywords: string[]): number => {
  return values.reduce((count, value) => (
    count + (keywords.some((keyword) => value.includes(keyword)) ? 1 : 0)
  ), 0);
};

const isNumericLike = (value: string): boolean => {
  return /^-?\d+([./-]\d+)*$/.test(value);
};

const isMostlyTextual = (values: string[]): boolean => {
  if (values.length === 0) return false;
  const textLikeCount = values.filter((value) => !isNumericLike(value)).length;
  return textLikeCount / values.length >= 0.6;
};

const hasGroupHeaderPattern = (currentRow?: ExcelRow, nextRow?: ExcelRow): boolean => {
  const currentValues = getNonEmptyCells(currentRow);
  const nextValues = getNonEmptyCells(nextRow);
  if (currentValues.length === 0 || nextValues.length === 0) {
    return false;
  }

  const uniqueCount = new Set(currentValues).size;
  const hasRepeatingGroups = uniqueCount < currentValues.length;
  const currentSparse = currentValues.length <= Math.max(1, nextValues.length - 1);

  return (
    isMostlyTextual(currentValues) &&
    isMostlyTextual(nextValues) &&
    nextValues.length >= 2 &&
    (hasRepeatingGroups || currentSparse)
  );
};

const compressConsecutiveLabels = (labels: string[]): string[] => {
  return labels.filter((label, index) => label !== labels[index - 1]);
};

const buildRowProfile = (row: ExcelRow | undefined, rowIndex: number): RowProfile => {
  const values = getNonEmptyCells(row);
  const normalizedValues = normalizeSignatureTokens(values);
  const nonEmptyCount = values.length;
  const uniqueCount = new Set(values).size;
  const numericLikeCount = values.filter(isNumericLike).length;
  const textLikeCount = nonEmptyCount - numericLikeCount;
  const shortLabelCount = values.filter((value) => value.length <= 8).length;
  const headerKeywordHits = countKeywordHits(values, HEADER_KEYWORDS);
  const titleKeywordHits = countKeywordHits(values, TITLE_KEYWORDS);
  const noteKeywordHits = countKeywordHits(values, NOTE_KEYWORDS);
  const averageLength = nonEmptyCount === 0
    ? 0
    : values.reduce((sum, value) => sum + value.length, 0) / nonEmptyCount;
  const repeatedValue = nonEmptyCount >= 2 && uniqueCount === 1;
  const signature = normalizedValues.join("|");

  let headerScore = 0;
  if (nonEmptyCount >= 2) headerScore += 2;
  if (textLikeCount / Math.max(1, nonEmptyCount) >= 0.7) headerScore += 2;
  if (headerKeywordHits > 0) headerScore += 3;
  if (shortLabelCount / Math.max(1, nonEmptyCount) >= 0.6) headerScore += 1;
  if (nonEmptyCount >= 3) headerScore += 1;
  if (titleKeywordHits > 0 && nonEmptyCount <= 4) headerScore -= 4;
  if (titleKeywordHits > 0 && repeatedValue) headerScore -= 3;
  if (noteKeywordHits > 0 && nonEmptyCount <= 4 && headerKeywordHits <= 1) headerScore -= 3;
  if (noteKeywordHits > 0 && repeatedValue && headerKeywordHits <= 1) headerScore -= 2;
  if (numericLikeCount === nonEmptyCount && nonEmptyCount > 0) headerScore -= 4;
  if (averageLength > 10 && nonEmptyCount <= 2) headerScore -= 2;
  if (repeatedValue && headerKeywordHits === 0) headerScore -= 2;

  let dataScore = 0;
  if (nonEmptyCount >= 2) dataScore += 2;
  if (numericLikeCount > 0) dataScore += 2;
  if (numericLikeCount > 0 && textLikeCount > 0) dataScore += 1;
  if (values.some((value) => value.length > 6)) dataScore += 1;
  if (headerKeywordHits > 0) dataScore -= 2;
  if (titleKeywordHits > 0) dataScore -= 3;
  if (noteKeywordHits > 0) dataScore -= 3;

  let role: RowProfile["role"] = "header";
  if (nonEmptyCount === 0) {
    role = "empty";
  } else if (nonEmptyCount === 1 && averageLength <= 1) {
    role = "separator";
  } else if (titleKeywordHits > 0 && averageLength >= 6 && (nonEmptyCount <= 2 || repeatedValue || uniqueCount <= 2)) {
    role = "title";
  } else if (noteKeywordHits > 0 && averageLength >= 6 && (nonEmptyCount <= 2 || (nonEmptyCount <= 4 && headerKeywordHits <= 1) || repeatedValue)) {
    role = "note";
  } else if (headerScore >= dataScore && headerScore >= 3) {
    role = "header";
  } else if (dataScore >= 3) {
    role = "data";
  } else if (nonEmptyCount <= 2 && averageLength >= 6) {
    role = "title";
  }

  return {
    rowIndex,
    values,
    normalizedValues,
    nonEmptyCount,
    uniqueCount,
    textLikeCount,
    numericLikeCount,
    shortLabelCount,
    headerKeywordHits,
    titleKeywordHits,
    noteKeywordHits,
    averageLength,
    repeatedValue,
    signature,
    role,
    headerScore,
    dataScore,
  };
};

const buildRowProfiles = (rows: ExcelRow[]): RowProfile[] => {
  return rows.slice(0, ROWS_TO_INSPECT).map((row, rowIndex) => buildRowProfile(row, rowIndex));
};

const buildHeaderCandidates = (rows: ExcelRow[], profiles: RowProfile[]): HeaderCandidate[] => {
  const candidates: HeaderCandidate[] = [];
  const maxIndex = Math.min(rows.length, HEADER_SCAN_LIMIT);

  for (let index = 0; index < maxIndex; index += 1) {
    const current = profiles[index];
    const next = profiles[index + 1];
    const afterNext = profiles[index + 2];

    if (!current || current.role !== "header") {
      continue;
    }

    candidates.push({
      start: index,
      end: index,
      effectiveRows: [index],
      score: 0,
      noteGap: false,
    });

    if (
      next?.role === "header" &&
      (
        hasGroupHeaderPattern(rows[index], rows[index + 1]) ||
        (next.headerKeywordHits > 0 && compareSignatureSimilarity(current.signature, next.signature) < 0.75)
      )
    ) {
      candidates.push({
        start: index,
        end: index + 1,
        effectiveRows: [index, index + 1],
        score: 0,
        noteGap: false,
      });
    }

    if ((next?.role === "note" || next?.role === "separator") && afterNext?.role === "header") {
      candidates.push({
        start: index,
        end: index + 2,
        effectiveRows: [index, index + 2],
        score: 0,
        noteGap: true,
      });
    }
  }

  return candidates;
};

const countDataRowsAfterCandidate = (
  candidate: HeaderCandidate,
  rows: ExcelRow[],
  profiles: RowProfile[],
): number => {
  let count = 0;
  for (let index = candidate.end + 1; index < Math.min(rows.length, candidate.end + 6); index += 1) {
    const profile = profiles[index];
    if (!profile) continue;
    if (profile.role === "empty" || profile.role === "separator" || profile.role === "note" || profile.role === "title") {
      continue;
    }
    if (profile.role === "data") {
      count += 1;
      continue;
    }
    break;
  }
  return count;
};

const scoreHeaderCandidate = (
  candidate: HeaderCandidate,
  rows: ExcelRow[],
  profiles: RowProfile[],
): number => {
  const effectiveProfiles = candidate.effectiveRows.map((index) => profiles[index]).filter(Boolean);
  const previousProfiles = profiles.slice(Math.max(0, candidate.start - 2), candidate.start);
  const nextProfiles = profiles.slice(candidate.end + 1, Math.min(rows.length, candidate.end + 5));
  const lastEffectiveProfile = effectiveProfiles[effectiveProfiles.length - 1];
  let score = effectiveProfiles.reduce((sum, profile) => sum + profile.headerScore * 2, 0);

  if (candidate.noteGap) {
    score += 1;
  }

  if (effectiveProfiles.length === 2 && hasGroupHeaderPattern(rows[candidate.effectiveRows[0]], rows[candidate.effectiveRows[1]])) {
    score += 3;
  }

  if (previousProfiles.every((profile) => ["empty", "separator", "title", "note"].includes(profile.role))) {
    score += 2;
  }

  if (previousProfiles.some((profile) => profile.role === "data")) {
    score -= 3;
  }

  if (candidate.start > 0) {
    const previousRow = rows[candidate.start - 1];
    const currentHeaderRow = rows[candidate.effectiveRows[0]];
    if (compareSignatureSimilarity(normalizeRowSignature(previousRow), normalizeRowSignature(currentHeaderRow)) >= 0.75) {
      score -= 4;
    }
  }

  if (effectiveProfiles.some((profile) => profile.role === "title" || profile.role === "note")) {
    score -= 4;
  }

  if (lastEffectiveProfile && lastEffectiveProfile.headerKeywordHits > 0) {
    score += 2;
  }

  const dataRowsAfter = countDataRowsAfterCandidate(candidate, rows, profiles);
  score += Math.min(4, dataRowsAfter * 2);

  const firstMeaningfulAfter = nextProfiles.find((profile) => !["empty", "separator", "title", "note"].includes(profile.role));
  if (firstMeaningfulAfter?.role === "data") {
    score += 2;
  } else if (firstMeaningfulAfter?.role === "header") {
    score -= 2;
  }

  if (candidate.start > 2) {
    score -= 1;
  }

  return score;
};

const pickBestHeaderCandidate = (rows: ExcelRow[], profiles: RowProfile[]) => {
  const candidates = buildHeaderCandidates(rows, profiles)
    .map((candidate) => ({
      ...candidate,
      score: scoreHeaderCandidate(candidate, rows, profiles),
    }))
    .sort((left, right) => {
      if (right.score !== left.score) {
        return right.score - left.score;
      }
      return left.start - right.start;
    });

  const bestCandidate = candidates[0] || null;
  const nextCandidate = candidates[1] || null;
  const margin = bestCandidate && nextCandidate ? bestCandidate.score - nextCandidate.score : 3;
  const confidence: LayoutRecommendationMetadata["confidence"] = !bestCandidate
    ? "low"
    : bestCandidate.score >= 16 && margin >= 3
      ? "high"
      : bestCandidate.score >= 10 && margin >= 1
        ? "medium"
        : "low";

  return {
    bestCandidate,
    confidence,
  };
};

const collectHeaderReferenceSignatures = (
  rows: ExcelRow[],
  effectiveRows: number[],
): string[] => {
  return effectiveRows
    .map((rowIndex) => normalizeRowSignature(rows[rowIndex]))
    .filter(Boolean);
};

const compareSignatureSimilarity = (signatureA: string, signatureB: string): number => {
  if (!signatureA || !signatureB) return 0;
  if (signatureA === signatureB) return 1;

  const tokensA = new Set(signatureA.split("|").filter(Boolean));
  const tokensB = new Set(signatureB.split("|").filter(Boolean));
  if (tokensA.size === 0 || tokensB.size === 0) return 0;

  let intersection = 0;
  tokensA.forEach((token) => {
    if (tokensB.has(token)) {
      intersection += 1;
    }
  });

  return intersection / Math.max(tokensA.size, tokensB.size);
};

const isRepeatHeaderRow = (
  row: ExcelRow | undefined,
  headerReferenceSignatures: string[],
): boolean => {
  const rowSignature = normalizeRowSignature(row);
  if (!rowSignature) return false;

  return headerReferenceSignatures.some((headerSignature) => compareSignatureSimilarity(rowSignature, headerSignature) >= 0.75);
};

const findRecommendedDataStart = (
  rows: ExcelRow[],
  profiles: RowProfile[],
  startIndex: number,
  headerReferenceSignatures: string[],
) => {
  const repeatHeaderRows: number[] = [];

  for (let index = startIndex; index < rows.length; index += 1) {
    const profile = profiles[index] || buildRowProfile(rows[index], index);
    if (profile.role === "empty" || profile.role === "separator" || profile.role === "title" || profile.role === "note") {
      continue;
    }

    if (isRepeatHeaderRow(rows[index], headerReferenceSignatures)) {
      repeatHeaderRows.push(index);
      continue;
    }

    if (profile.role === "header" && profile.headerKeywordHits > 0) {
      continue;
    }

    return {
      dataStart: index,
      repeatHeaderRows,
    };
  }

  return {
    dataStart: Math.min(startIndex, Math.max(0, rows.length - 1)),
    repeatHeaderRows,
  };
};

const createHints = (
  rows: ExcelRow[],
  candidate: HeaderCandidate | null,
  confidence: LayoutRecommendationMetadata["confidence"],
  repeatHeaderRows: number[],
) => {
  const hints: string[] = [];

  if (!candidate) {
    return ["未识别到明显表头，请手动确认。"];
  }

  const firstRows = rows.slice(0, candidate.start);
  if (firstRows.some((row) => countKeywordHits(getNonEmptyCells(row), TITLE_KEYWORDS) > 0)) {
    hints.push("检测到标题段，已从推荐表头中排除。");
  }

  if (candidate.noteGap) {
    hints.push("检测到表头中间夹有说明行，系统已自动跳过说明行。");
  }

  if (repeatHeaderRows.length > 0) {
    hints.push("检测到重复抬头，预览和数据起始行会自动跳过。");
  }

  if (confidence === "low") {
    hints.push("当前推荐置信度较低，建议老师点预览行确认。");
  }

  return hints;
};

const buildRowRoles = (
  rows: ExcelRow[],
  profiles: RowProfile[],
  repeatHeaderRows: number[],
): RowRole[] => {
  const rowRoles = rows.map((_, index) => profiles[index]?.role || buildRowProfile(rows[index], index).role);
  repeatHeaderRows.forEach((rowIndex) => {
    rowRoles[rowIndex] = "repeat-header";
  });
  return rowRoles;
};

const analyzeLayout = (
  rows: ExcelRow[],
  mode: "source" | "template",
): SourceLayoutRecommendation | TemplateHeaderRecommendation => {
  if (rows.length === 0) {
    const emptyMetadata: LayoutRecommendationMetadata = {
      rowRoles: [],
      confidence: "low",
      hints: ["暂无可识别数据。"],
      effectiveHeaderRows: [],
      repeatHeaderRows: [],
      firstEffectiveDataRow: 0,
    };

    return mode === "source"
      ? { headerStart: 0, headerEnd: 0, dataStart: 0, metadata: emptyMetadata }
      : { headerStart: 0, headerEnd: 0, metadata: emptyMetadata };
  }

  const profiles = buildRowProfiles(rows);
  const { bestCandidate, confidence } = pickBestHeaderCandidate(rows, profiles);
  const fallbackCandidate: HeaderCandidate = bestCandidate || {
    start: 0,
    end: 0,
    effectiveRows: [0],
    score: 0,
    noteGap: false,
  };
  const headerReferenceSignatures = collectHeaderReferenceSignatures(rows, fallbackCandidate.effectiveRows);
  const { dataStart, repeatHeaderRows } = findRecommendedDataStart(rows, profiles, fallbackCandidate.end + 1, headerReferenceSignatures);
  const metadata: LayoutRecommendationMetadata = {
    rowRoles: buildRowRoles(rows, profiles, repeatHeaderRows),
    confidence,
    hints: createHints(rows, bestCandidate, confidence, repeatHeaderRows),
    effectiveHeaderRows: fallbackCandidate.effectiveRows,
    repeatHeaderRows,
    firstEffectiveDataRow: Math.max(fallbackCandidate.end + 1, dataStart),
  };

  return mode === "source"
    ? {
        headerStart: fallbackCandidate.start,
        headerEnd: fallbackCandidate.end,
        dataStart: Math.max(fallbackCandidate.end + 1, dataStart),
        metadata,
      }
    : {
        headerStart: fallbackCandidate.start,
        headerEnd: fallbackCandidate.end,
        metadata,
      };
};

export const analyzeSourceLayout = (rows: ExcelRow[]): SourceLayoutRecommendation => {
  return analyzeLayout(rows, "source") as SourceLayoutRecommendation;
};

export const analyzeTemplateHeaderRange = (rows: ExcelRow[]): TemplateHeaderRecommendation => {
  return analyzeLayout(rows, "template") as TemplateHeaderRecommendation;
};

export const recommendSourceLayout = (rows: ExcelRow[]): RecommendedSourceLayout => {
  const recommendation = analyzeSourceLayout(rows);
  return {
    headerStart: recommendation.headerStart,
    headerEnd: recommendation.headerEnd,
    dataStart: recommendation.dataStart,
  };
};

export const recommendTemplateHeaderRange = (rows: ExcelRow[]): RecommendedTemplateHeaderRange => {
  const recommendation = analyzeTemplateHeaderRange(rows);
  return {
    headerStart: recommendation.headerStart,
    headerEnd: recommendation.headerEnd,
  };
};

const filterEffectiveHeaderRows = (
  rows: ExcelRow[],
  start: number,
  end: number,
): ExcelRow[] => {
  return rows
    .slice(start, end + 1)
    .filter((row, index) => {
      const profile = buildRowProfile(row, start + index);
      return !["empty", "separator", "note", "title"].includes(profile.role);
    });
};

export const getEffectiveHeaderRowsInRange = (
  rows: ExcelRow[],
  start: number,
  end: number,
): number[] => {
  if (rows.length === 0 || start > end) return [];
  const result: number[] = [];

  for (let index = Math.max(0, start); index <= Math.min(end, rows.length - 1); index += 1) {
    const profile = buildRowProfile(rows[index], index);
    if (!["empty", "separator", "note", "title"].includes(profile.role)) {
      result.push(index);
    }
  }

  return result;
};

export const getFirstEffectiveDataRowIndex = (
  rows: ExcelRow[],
  dataRowStart: number,
  headerRange?: { start: number; end: number } | null,
): number => {
  if (rows.length === 0) return 0;

  const profiles = buildRowProfiles(rows);
  const effectiveHeaderRows = headerRange
    ? getEffectiveHeaderRowsInRange(rows, headerRange.start, headerRange.end)
    : [];
  const headerReferenceSignatures = collectHeaderReferenceSignatures(rows, effectiveHeaderRows);
  const { dataStart } = findRecommendedDataStart(
    rows,
    profiles,
    Math.max(0, dataRowStart),
    headerReferenceSignatures,
  );

  return Math.max(0, dataStart);
};

export const getRowRolesForRange = (
  rows: ExcelRow[],
  headerRange?: { start: number; end: number } | null,
): RowRole[] => {
  if (rows.length === 0) return [];

  const profiles = buildRowProfiles(rows);
  if (!headerRange) {
    return profiles.map((profile) => profile.role);
  }

  const effectiveHeaderRows = getEffectiveHeaderRowsInRange(rows, headerRange.start, headerRange.end);
  const headerReferenceSignatures = collectHeaderReferenceSignatures(rows, effectiveHeaderRows);
  const repeatHeaderRows: number[] = [];

  for (let index = headerRange.end + 1; index < rows.length; index += 1) {
    if (isRepeatHeaderRow(rows[index], headerReferenceSignatures)) {
      repeatHeaderRows.push(index);
    }
  }

  return buildRowRoles(rows, profiles, repeatHeaderRows);
};

const buildTargetColumnsFromPaths = (columnPaths: string[][]): TargetColumn[] => {
  const columns: TargetColumn[] = [];

  columnPaths.forEach((path, colIndex) => {
    const labels = path.length > 0 ? path : [`列${colIndex + 1}`];
    let siblings = columns;

    labels.forEach((label, depth) => {
      const isLeaf = depth === labels.length - 1;

      if (isLeaf) {
        siblings.push({
          id: `col-${colIndex}`,
          label,
        });
        return;
      }

      const lastSibling = siblings[siblings.length - 1];
      if (lastSibling?.label === label && lastSibling.children) {
        siblings = lastSibling.children;
        return;
      }

      const group: TargetColumn = {
        id: `group-${colIndex}-${depth}`,
        label,
        isGroup: true,
        children: [],
      };

      siblings.push(group);
      siblings = group.children!;
    });
  });

  return columns;
};

const extractColumnLabelPath = (headerRows: ExcelRow[], colIndex: number): string[] => {
  const labels = headerRows
    .map((row) => normalizeHeaderCell(row?.DataList?.[colIndex]))
    .filter(Boolean);

  return compressConsecutiveLabels(labels);
};

export const getLeafColumns = (columns: TargetColumn[]): TargetColumn[] => {
  const result: TargetColumn[] = [];
  const traverse = (cols: TargetColumn[]) => {
    for (const col of cols) {
      if (col.children && col.children.length > 0) {
        traverse(col.children);
      } else {
        result.push(col);
      }
    }
  };
  traverse(columns);
  return result;
};

export const getColumnDepth = (column: TargetColumn): number => {
  if (!column.children || column.children.length === 0) return 1;
  return Math.max(...column.children.map(getColumnDepth)) + 1;
};

export const getMaxDepth = (columns: TargetColumn[]): number => {
  if (columns.length === 0) return 0;
  return Math.max(...columns.map(getColumnDepth));
};

export const getColumnSpan = (column: TargetColumn): number => {
  if (!column.children || column.children.length === 0) return 1;
  return column.children.reduce((sum, child) => sum + getColumnSpan(child), 0);
};

export const generateId = () => `mapping-${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;

export const getColumnLabel = (index: number): string => {
  let label = "";
  let n = index;
  while (n >= 0) {
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26) - 1;
  }
  return label;
};

export const parseSourceColumns = (
  rowsData: ExcelRow[],
  start: number,
  end: number,
): SourceColumn[] => {
  if (!rowsData || rowsData.length === 0 || start > end) return [];

  const headerRows = filterEffectiveHeaderRows(rowsData, start, end);
  if (headerRows.length === 0) return [];
  const colCount = Math.max(...headerRows.map((row) => row.DataList.length));

  return Array.from({ length: colCount }, (_, colIndex) => ({
    id: `src-${colIndex}`,
    label: extractColumnLabelPath(headerRows, colIndex).join("/") || `列${colIndex + 1}`,
  }));
};

export const parseTargetColumnsFromRows = (
  rows: ExcelRow[],
  headerRowStart: number,
  headerRowEnd: number,
): TargetColumn[] => {
  if (rows.length === 0) return [];

  const start = Math.max(0, Math.min(headerRowStart, rows.length - 1));
  const end = Math.max(start, Math.min(headerRowEnd, rows.length - 1));
  const headerRows = filterEffectiveHeaderRows(rows, start, end);
  const columnCount = Math.max(...headerRows.map((row) => row.DataList.length), 0);

  if (headerRows.length === 0) {
    return [];
  }

  if (headerRows.length === 1) {
    const headerRow = headerRows[0];
    return Array.from({ length: columnCount }, (_, index) => ({
      id: `col-${index}`,
      label: normalizeHeaderCell(headerRow.DataList[index]) || `列${index + 1}`,
    }));
  }

  const columnPaths = Array.from(
    { length: columnCount },
    (_, colIndex) => extractColumnLabelPath(headerRows, colIndex),
  );

  return buildTargetColumnsFromPaths(columnPaths);
};
