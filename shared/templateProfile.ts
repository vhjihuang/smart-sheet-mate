import type { ExportMapping } from "./exportPlan";

export type TemplateColumnAction = "map" | "derive" | "skip";

export interface TemplateProfileFingerprint {
  sheetName: string;
  headerStartRow: number;
  headerEndRow: number;
  dataStartRow: number;
  headerHash: string;
}

export interface TemplateProfileColumn {
  targetColId: string;
  colIndex: number;
  targetName: string;
  action: TemplateColumnAction;
  mappings: ExportMapping[];
  skipReason?: string;
}

export interface TemplateProfile {
  version: 1;
  fingerprint: TemplateProfileFingerprint;
  templateFileName: string;
  columns: TemplateProfileColumn[];
  createdAt: string;
  updatedAt: string;
}

export const profileColumnsToMappings = (columns: TemplateProfileColumn[]): ExportMapping[] => columns
  .filter((column) => column.action !== "skip" && column.mappings.length > 0)
  .flatMap((column) => column.mappings);

const ETHNIC_GROUPS = new Set(`汉族 蒙古族 回族 藏族 维吾尔族 苗族 彝族 壮族 布依族 朝鲜族 满族 侗族 瑶族 白族
土家族 哈尼族 哈萨克族 傣族 黎族 傈僳族 佤族 畲族 高山族 拉祜族 水族 东乡族 纳西族 景颇族 柯尔克孜族 土族
达斡尔族 仫佬族 羌族 布朗族 撒拉族 毛南族 仡佬族 锡伯族 阿昌族 普米族 塔吉克族 怒族 乌孜别克族 俄罗斯族
鄂温克族 德昂族 保安族 裕固族 京族 塔塔尔族 独龙族 鄂伦春族 赫哲族 门巴族 珞巴族 基诺族`.split(/\s+/));

const compactHeader = (text: string): string => String(text ?? "").replace(/[\s\u3000]+/g, "");

const describesIdentity = (header: string): boolean => /身份证|证件号/.test(header);

export const applyHeaderDerivations = (
  columns: TemplateProfileColumn[],
  options?: { identitySourceId?: string },
): TemplateProfileColumn[] => {
  const identitySourceId = options
    ? options.identitySourceId
    : columns
      .filter((column) => describesIdentity(compactHeader(column.targetName)))
      .flatMap((column) => column.mappings)
      .find((mapping) => mapping.sourceId)?.sourceId;

  return columns.map((column) => {
    if (column.action !== "skip") return column;
    const header = compactHeader(column.targetName);
    const base = { targetColId: column.targetColId };

    if (header === "序号") {
      return { ...column, action: "derive", mappings: [{ ...base, sequence: true }], skipReason: undefined };
    }
    if (ETHNIC_GROUPS.has(header)) {
      return { ...column, action: "derive", mappings: [{ ...base, value: header }], skipReason: undefined };
    }
    if (!identitySourceId) return column;

    const source = { ...base, sourceId: identitySourceId };
    if (header.includes("学籍号") && describesIdentity(header)) {
      return {
        ...column,
        action: "derive",
        mappings: [{ ...source, forceText: true, steps: [{ type: "PREFIX", params: { text: "G" } }] }],
        skipReason: undefined,
      };
    }
    if (header.startsWith("出生")) {
      return {
        ...column,
        action: "derive",
        mappings: [{ ...source, forceText: true, steps: [{ type: "ID_BIRTHDATE", params: {} }] }],
        skipReason: undefined,
      };
    }
    if (header === "年龄") {
      return {
        ...column,
        action: "derive",
        mappings: [{ ...source, steps: [{ type: "ID_AGE", params: {} }] }],
        skipReason: undefined,
      };
    }
    return column;
  });
};

export const resolveProfileColumnsForSource = (
  columns: TemplateProfileColumn[],
  sourceHeaders: string[],
): TemplateProfileColumn[] => {
  const indexByHeader = new Map<string, number>();
  const duplicateHeaders = new Set<string>();
  sourceHeaders.forEach((label, index) => {
    const key = compactHeader(label);
    if (!key) return;
    if (indexByHeader.has(key)) {
      duplicateHeaders.add(key);
      return;
    }
    indexByHeader.set(key, index);
  });

  return columns.map((column) => {
    if (column.action === "skip" || column.mappings.length === 0) return column;
    const resolvedMappings: ExportMapping[] = [];
    for (const mapping of column.mappings) {
      if (mapping.value != null || mapping.sequence) {
        resolvedMappings.push(mapping);
        continue;
      }
      if (mapping.sourceLabel) {
        const key = compactHeader(mapping.sourceLabel);
        if (!key || duplicateHeaders.has(key)) continue;
        const matchedIndex = indexByHeader.get(key);
        if (matchedIndex === undefined) continue;
        resolvedMappings.push({ ...mapping, sourceId: `src-${matchedIndex}` });
        continue;
      }
      if (mapping.sourceId) {
        const match = mapping.sourceId.match(/^src-(\d+)$/);
        if (match && Number(match[1]) < sourceHeaders.length) {
          resolvedMappings.push(mapping);
        }
      }
    }
    if (resolvedMappings.length === 0) {
      return {
        ...column,
        action: "skip",
        mappings: [],
        skipReason: "源表未找到匹配列，请重新映射",
      };
    }
    return { ...column, mappings: resolvedMappings };
  });
};

export const mergeHeaderDerivations = (
  columns: TemplateProfileColumn[],
  mappings: ExportMapping[],
): ExportMapping[] => {
  const covered = new Set(mappings.map((mapping) => mapping.targetColId));
  const identityTargets = new Set(
    columns
      .filter((column) => describesIdentity(compactHeader(column.targetName)))
      .map((column) => column.targetColId),
  );
  const identitySourceId = mappings
    .filter((mapping) => identityTargets.has(mapping.targetColId))
    .find((mapping) => mapping.sourceId)?.sourceId;
  const skippedOnly = columns.filter((column) => column.action === "skip");
  const derived = profileColumnsToMappings(
    applyHeaderDerivations(skippedOnly, { identitySourceId }),
  ).filter((mapping) => !covered.has(mapping.targetColId));
  return derived.length > 0 ? [...mappings, ...derived] : mappings;
};
