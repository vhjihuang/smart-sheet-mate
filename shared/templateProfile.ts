/**
 * 模板档案：一份模板只确认一次列语义，之后按指纹复用。
 *
 * 代码不再用表头正则猜列语义；档案记录用户确认过的列映射与跳过原因。
 */
import type { ExportMapping } from "./exportPlan";

export type TemplateColumnAction = "map" | "derive" | "skip";

/** 指纹只看与列语义相关的部分，工作副本写入后仍能命中同一模板。 */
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
  /** skip 列为空；map/derive 列可含多条，按顺序拼接 */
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

/** 档案列还原成可直接用于计划与写入的映射。 */
export const profileColumnsToMappings = (columns: TemplateProfileColumn[]): ExportMapping[] => columns
  .filter((column) => column.action !== "skip" && column.mappings.length > 0)
  .flatMap((column) => column.mappings);

const ETHNIC_GROUPS = new Set(`汉族 蒙古族 回族 藏族 维吾尔族 苗族 彝族 壮族 布依族 朝鲜族 满族 侗族 瑶族 白族
土家族 哈尼族 哈萨克族 傣族 黎族 傈僳族 佤族 畲族 高山族 拉祜族 水族 东乡族 纳西族 景颇族 柯尔克孜族 土族
达斡尔族 仫佬族 羌族 布朗族 撒拉族 毛南族 仡佬族 锡伯族 阿昌族 普米族 塔吉克族 怒族 乌孜别克族 俄罗斯族
鄂温克族 德昂族 保安族 裕固族 京族 塔塔尔族 独龙族 鄂伦春族 赫哲族 门巴族 珞巴族 基诺族`.split(/\s+/));

const compactHeader = (text: string): string => String(text ?? "").replace(/[\s\u3000]+/g, "");

const describesIdentity = (header: string): boolean => /身份证|证件号/.test(header);

/**
 * 表头本身就能确定的列：序号、整列固定值（如「汉族」）、以及从身份证派生的列。
 * 只补档案里 action 为 skip 的列，不覆盖用户已确认的映射。
 */
export const applyHeaderDerivations = (columns: TemplateProfileColumn[]): TemplateProfileColumn[] => {
  const identitySourceId = columns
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

/** 把表头可确定的列补进现有映射；已有 targetColId 的映射保持不变。 */
export const mergeHeaderDerivations = (
  columns: TemplateProfileColumn[],
  mappings: ExportMapping[],
): ExportMapping[] => {
  const covered = new Set(mappings.map((mapping) => mapping.targetColId));
  const derived = profileColumnsToMappings(applyHeaderDerivations(columns))
    .filter((mapping) => !covered.has(mapping.targetColId));
  return derived.length > 0 ? [...mappings, ...derived] : mappings;
};
