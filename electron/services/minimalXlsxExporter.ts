import * as fs from "node:fs";
import * as path from "node:path";
import JSZip from "jszip";
import type {
  ExportVerificationReport,
  TemplateFeatureSummary,
} from "../../shared/exportPlan";

const WORKBOOK_PATH = "xl/workbook.xml";
const WORKBOOK_RELS_PATH = "xl/_rels/workbook.xml.rels";
const STYLES_PATH = "xl/styles.xml";
const SHARED_STRINGS_PATH = "xl/sharedStrings.xml";

export interface MinimalCellWrite {
  row: number;
  column: number;
  value: string;
  forceText: boolean;
  overwrite?: boolean;
}

export interface MinimalTemplateInspection {
  sheetName: string;
  sheetPath: string;
  existingRows: number[];
  existingCells: string[];
  formulaLocations: string[];
  compatibilitySummary: TemplateFeatureSummary;
}

export type TemplateCellFormatKind = "general" | "text" | "number" | "percentage" | "date" | "unknown";

export interface MinimalWriteTypeDecision {
  address: string;
  writeAs: "text" | "number";
  formatKind: TemplateCellFormatKind;
  formatCode: string;
  styleSource: "cell" | "row" | "column" | "default";
  numberValue?: string;
  warningCode?: "DATE_TEXT_FALLBACK" | "NUMERIC_TEXT_FALLBACK" | "PERCENTAGE_TEXT_FALLBACK";
}

interface WorksheetReference {
  name: string;
  path: string;
  state: "visible" | "hidden" | "veryHidden";
}

interface WorkbookSnapshot {
  entryNames: string[];
  sheetTags: string[];
  formulas: string[];
  merges: string[];
  dataValidations: string[];
  conditionalFormattings: string[];
}

interface NumberFormat {
  id: number;
  code: string;
  kind: TemplateCellFormatKind;
}

interface StyleCatalog {
  cellFormats: NumberFormat[];
}

interface ColumnStyle {
  min: number;
  max: number;
  styleIndex: number;
}

interface WorksheetStyleContext {
  catalog: StyleCatalog;
  columnStyles: ColumnStyle[];
  lastCellByColumn: Map<number, string>;
  overwrite: Set<string>;
}

const getAttribute = (tag: string, name: string): string | undefined => {
  const escapedName = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = tag.match(new RegExp(`(?:^|\\s)${escapedName}=(?:"([^"]*)"|'([^']*)')`));
  return match?.[1] ?? match?.[2];
};

const decodeXml = (value: string): string => value
  .replaceAll("&quot;", '"')
  .replaceAll("&apos;", "'")
  .replaceAll("&lt;", "<")
  .replaceAll("&gt;", ">")
  .replaceAll("&amp;", "&");

const escapeXml = (value: string): string => value
  .replaceAll("&", "&amp;")
  .replaceAll("<", "&lt;")
  .replaceAll(">", "&gt;");

const encodeExcelText = (value: string): string => {
  const escapedReservedSequences = value.replace(/_x([0-9A-Fa-f]{4})_/g, "_x005F_x$1_");
  let encoded = "";

  for (let index = 0; index < escapedReservedSequences.length; index += 1) {
    const codeUnit = escapedReservedSequences.charCodeAt(index);
    const isAllowedControl = codeUnit === 0x09 || codeUnit === 0x0a || codeUnit === 0x0d;
    const isInvalidXmlControl = codeUnit < 0x20 && !isAllowedControl;
    if (isInvalidXmlControl) {
      encoded += `_x${codeUnit.toString(16).toUpperCase().padStart(4, "0")}_`;
    } else {
      encoded += escapedReservedSequences[index];
    }
  }

  return escapeXml(encoded);
};

const readZipText = async (zip: JSZip, entryPath: string): Promise<string> => {
  const entry = zip.file(entryPath);
  if (!entry) throw new Error(`模板结构不完整，缺少 ${entryPath}`);
  return entry.async("string");
};

const resolveRelationshipTarget = (target: string): string => {
  const decodedTarget = decodeXml(target).replace(/\\/g, "/");
  if (decodedTarget.startsWith("/")) return path.posix.normalize(decodedTarget.slice(1));
  return path.posix.normalize(path.posix.join(path.posix.dirname(WORKBOOK_PATH), decodedTarget));
};

const getWorksheetReferences = async (zip: JSZip): Promise<WorksheetReference[]> => {
  const [workbookXml, relationshipsXml] = await Promise.all([
    readZipText(zip, WORKBOOK_PATH),
    readZipText(zip, WORKBOOK_RELS_PATH),
  ]);
  const relationships = new Map<string, string>();

  for (const relationship of relationshipsXml.match(/<Relationship\b[^>]*\/?\s*>/g) ?? []) {
    const id = getAttribute(relationship, "Id");
    const target = getAttribute(relationship, "Target");
    const type = getAttribute(relationship, "Type") ?? "";
    if (id && target && type.endsWith("/worksheet")) {
      relationships.set(id, resolveRelationshipTarget(target));
    }
  }

  return (workbookXml.match(/<sheet\b[^>]*\/?\s*>/g) ?? []).map((sheetTag) => {
    const name = getAttribute(sheetTag, "name");
    const relationshipId = getAttribute(sheetTag, "r:id");
    const worksheetPath = relationshipId ? relationships.get(relationshipId) : undefined;
    if (!name || !worksheetPath) throw new Error("模板工作表关系无法识别");
    const rawState = getAttribute(sheetTag, "state");
    const state = rawState === "hidden" || rawState === "veryHidden" ? rawState : "visible";
    return { name: decodeXml(name), path: worksheetPath, state };
  });
};

const columnName = (column: number): string => {
  if (!Number.isInteger(column) || column < 1) throw new Error(`无效的目标列: ${column}`);
  let value = column;
  let name = "";
  while (value > 0) {
    value -= 1;
    name = String.fromCharCode(65 + (value % 26)) + name;
    value = Math.floor(value / 26);
  }
  return name;
};

export const BUILTIN_NUMBER_FORMATS: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: "$#,##0_);($#,##0)",
  6: "$#,##0_);[Red]($#,##0)",
  7: "$#,##0.00_);($#,##0.00)",
  8: "$#,##0.00_);[Red]($#,##0.00)",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "mm-dd-yy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yy h:mm",
  27: 'yyyy"年"m"月"',
  28: 'm"月"d"日"',
  29: 'm"月"d"日"',
  30: "m-d-yy",
  31: 'yyyy"年"m"月"d"日"',
  32: 'h"时"mm"分"',
  33: 'h"时"mm"分"ss"秒"',
  34: 'AM/PM h"时"mm"分"',
  35: 'AM/PM h"时"mm"分"ss"秒"',
  36: 'yyyy"年"m"月"',
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  41: "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
  42: "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
  43: "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
  44: "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mmss.0",
  48: "##0.0E+0",
  49: "@",
  50: 'yyyy"年"m"月"',
  51: 'm"月"d"日"',
  52: 'yyyy"年"m"月"',
  53: 'm"月"d"日"',
  54: 'm"月"d"日"',
  55: 'AM/PM h"时"mm"分"',
  56: 'AM/PM h"时"mm"分"ss"秒"',
  57: 'yyyy"年"m"月"',
  58: 'm"月"d"日"',
};

export const classifyNumberFormat = (formatCode: string): TemplateCellFormatKind => {
  if (formatCode === "General") return "general";

  const normalized = formatCode
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/[_*]./g, "")
    .replace(/\[(?!h\]|m\]|s\])[\s\S]*?\]/gi, "")
    .toLowerCase();
  const primarySection = normalized.split(";")[0] ?? normalized;

  if (primarySection.includes("@")) return "text";
  if (/[ydhs]/.test(primarySection) || /\[(?:h|m|s)\]/.test(primarySection)) return "date";
  if (primarySection.includes("%")) return "percentage";
  if (/[0#?]/.test(primarySection)) return "number";
  return "unknown";
};

const parseStyleCatalog = (stylesXml: string): StyleCatalog => {
  const customFormats = new Map<number, string>();
  for (const tag of stylesXml.match(/<numFmt\b[^>]*\/?\s*>/g) ?? []) {
    const id = Number(getAttribute(tag, "numFmtId"));
    const code = getAttribute(tag, "formatCode");
    if (Number.isInteger(id) && code !== undefined) customFormats.set(id, decodeXml(code));
  }

  const cellXfsXml = stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)?.[1] ?? "";
  const cellFormats = (cellXfsXml.match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) ?? []).map((tag) => {
    const id = Number(getAttribute(tag, "numFmtId") ?? 0);
    const code = customFormats.get(id) ?? BUILTIN_NUMBER_FORMATS[id] ?? "";
    return {
      id,
      code,
      kind: code ? classifyNumberFormat(code) : "unknown",
    };
  });

  return {
    cellFormats: cellFormats.length > 0
      ? cellFormats
      : [{ id: 0, code: "General", kind: "general" }],
  };
};

const readStyleCatalog = async (zip: JSZip): Promise<StyleCatalog> => {
  const stylesEntry = zip.file(STYLES_PATH);
  if (!stylesEntry) {
    return {
      cellFormats: [{ id: 0, code: "General", kind: "general" }],
    };
  }
  return parseStyleCatalog(await stylesEntry.async("string"));
};

const parseColumnStyles = (worksheetXml: string): ColumnStyle[] => {
  const colsXml = worksheetXml.match(/<cols\b[^>]*>([\s\S]*?)<\/cols>/)?.[1] ?? "";
  return (colsXml.match(/<col\b[^>]*\/?\s*>/g) ?? []).flatMap((tag) => {
    const min = Number(getAttribute(tag, "min"));
    const max = Number(getAttribute(tag, "max"));
    const styleIndex = Number(getAttribute(tag, "style"));
    if (![min, max, styleIndex].every(Number.isInteger)) return [];
    return [{ min, max, styleIndex }];
  });
};

const resolveNumberFormat = (
  cellXml: string,
  rowOpenTag: string,
  column: number,
  context: WorksheetStyleContext,
): NumberFormat & { source: MinimalWriteTypeDecision["styleSource"] } => {
  const cellStyle = getAttribute(cellXml, "s");
  if (cellStyle !== undefined) {
    return {
      ...(context.catalog.cellFormats[Number(cellStyle)] ?? { id: 0, code: "", kind: "unknown" as const }),
      source: "cell",
    };
  }

  const rowStyle = getAttribute(rowOpenTag, "s");
  if (rowStyle !== undefined && getAttribute(rowOpenTag, "customFormat") === "1") {
    return {
      ...(context.catalog.cellFormats[Number(rowStyle)] ?? { id: 0, code: "", kind: "unknown" as const }),
      source: "row",
    };
  }

  const columnStyle = context.columnStyles.find(({ min, max }) => column >= min && column <= max);
  if (columnStyle) {
    return {
      ...(context.catalog.cellFormats[columnStyle.styleIndex] ?? { id: 0, code: "", kind: "unknown" as const }),
      source: "column",
    };
  }

  return {
    ...(context.catalog.cellFormats[0] ?? { id: 0, code: "General", kind: "general" as const }),
    source: "default",
  };
};

const parseSafeNumber = (value: string): string | undefined => {
  const trimmed = value.trim();
  if (!/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/.test(trimmed)) return undefined;
  const normalized = trimmed.replaceAll(",", "");
  const digitCount = normalized.replace(/[+\-.]/g, "").replace(/^0+/, "").length || 1;
  if (digitCount > 15 || !Number.isFinite(Number(normalized))) return undefined;
  return normalized;
};

const divideDecimalByHundred = (value: string): string => {
  const sign = value.startsWith("-") ? "-" : "";
  const unsigned = value.replace(/^[+-]/, "");
  const [integerPart, decimalPart = ""] = unsigned.split(".");
  const digits = `${integerPart}${decimalPart}`;
  const decimalPosition = integerPart.length - 2;
  const result = decimalPosition <= 0
    ? `0.${"0".repeat(-decimalPosition)}${digits}`
    : `${digits.slice(0, decimalPosition)}.${digits.slice(decimalPosition)}`;
  const normalized = result
    .replace(/^0+(?=\d)/, "")
    .replace(/(\.\d*?)0+$/, "$1")
    .replace(/\.$/, "");
  return `${sign}${normalized || "0"}`;
};

const shouldWriteGeneralAsNumber = (value: string): boolean => {
  const trimmed = value.trim();
  if (!trimmed || !/^-?(0|[1-9]\d*)(\.\d+)?$/.test(trimmed)) return false;
  if (/^-?0\d+/.test(trimmed) || /^-?0\d+\./.test(trimmed)) return false;
  if (/^\d{8,}$/.test(trimmed)) return false;
  return trimmed.length <= 15 && Number.isFinite(Number(trimmed));
};

const isLongDigitIdentifier = (value: string): boolean => /^\d{11,}$/.test(value.trim());

const isLeadingZeroCode = (value: string): boolean => /^-?0\d+$/.test(value.trim());

export const decideWriteType = (
  address: string,
  value: string,
  forceText: boolean,
  format: {
    kind: TemplateCellFormatKind;
    code: string;
    source: MinimalWriteTypeDecision["styleSource"];
  },
): MinimalWriteTypeDecision => {
  const base = {
    address,
    formatKind: format.kind,
    formatCode: format.code,
    styleSource: format.source,
  };
  if (forceText || format.kind === "text" || isLongDigitIdentifier(value) || isLeadingZeroCode(value)) {
    return { ...base, writeAs: "text" };
  }

  if (format.kind === "date") {
    return {
      ...base,
      writeAs: "text",
      ...(value.trim() ? { warningCode: "DATE_TEXT_FALLBACK" as const } : {}),
    };
  }

  if (format.kind === "percentage") {
    const trimmed = value.trim();
    const hasPercentSign = trimmed.endsWith("%");
    const numericPart = hasPercentSign ? trimmed.slice(0, -1).trim() : trimmed;
    const parsed = parseSafeNumber(numericPart);
    const numericValue = parsed === undefined
      ? undefined
      : hasPercentSign
        ? divideDecimalByHundred(parsed)
        : Math.abs(Number(parsed)) <= 1
          ? parsed
          : undefined;
    return numericValue !== undefined
      ? { ...base, writeAs: "number", numberValue: numericValue }
      : {
        ...base,
        writeAs: "text",
        ...(trimmed ? { warningCode: "PERCENTAGE_TEXT_FALLBACK" as const } : {}),
      };
  }

  if (format.kind === "number") {
    const parsed = parseSafeNumber(value);
    return parsed !== undefined
      ? { ...base, writeAs: "number", numberValue: parsed }
      : {
        ...base,
        writeAs: "text",
        ...(value.trim() ? { warningCode: "NUMERIC_TEXT_FALLBACK" as const } : {}),
      };
  }

  if (format.kind === "general" && shouldWriteGeneralAsNumber(value)) {
    return { ...base, writeAs: "number", numberValue: value.trim() };
  }

  return { ...base, writeAs: "text" };
};

const removeAttribute = (tag: string, name: string): string => {
  const escapedName = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return tag.replace(new RegExp(`\\s+${escapedName}=(?:"[^"]*"|'[^']*')`, "g"), "");
};

const setAttribute = (tag: string, name: string, value: string): string => {
  const withoutAttribute = removeAttribute(tag, name);
  return withoutAttribute.replace(/\s*\/?\s*>$/, ` ${name}="${value}">`);
};

const createCellXml = (
  address: string,
  value: string,
  decision: MinimalWriteTypeDecision,
  originalCell?: string,
): string => {
  const originalOpenTag = originalCell?.match(/^<c\b[^>]*\/?\s*>/)?.[0] ?? `<c r="${address}">`;
  let openTag = removeAttribute(originalOpenTag, "t").replace(/\s*\/\s*>$/, ">");

  if (decision.writeAs === "number" && decision.numberValue !== undefined) {
    return `${openTag}<v>${decision.numberValue}</v></c>`;
  }

  openTag = setAttribute(openTag, "t", "inlineStr");
  const preserveWhitespace = /^\s|\s$/.test(value) ? ' xml:space="preserve"' : "";
  return `${openTag}<is><t${preserveWhitespace}>${encodeExcelText(value)}</t></is></c>`;
};

const cellHasContent = (cellXml: string): boolean => {
  if (/<f\b/.test(cellXml)) return true;
  const value = cellXml.match(/<v\b[^>]*>([\s\S]*?)<\/v>/)?.[1];
  if (value !== undefined && value.trim() !== "") return true;
  const inlineString = cellXml.match(/<is\b[^>]*>([\s\S]*?)<\/is>/)?.[1];
  if (inlineString === undefined) return false;
  const text = [...inlineString.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
    .map((match) => decodeXml(match[1].replace(/<[^>]+>/g, "")))
    .join("");
  return text !== "";
};

const columnIndexOfAddress = (address: string): number => {
  const letters = address.replace(/[^A-Z]/gi, "").toUpperCase();
  let column = 0;
  for (const char of letters) column = column * 26 + (char.charCodeAt(0) - 64);
  return column;
};

const insertCellXml = (rowXml: string, cellXml: string, column: number): string => {
  for (const match of rowXml.matchAll(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)) {
    const address = getAttribute(match[0], "r");
    if (address && columnIndexOfAddress(address) > column) {
      const index = match.index ?? 0;
      return `${rowXml.slice(0, index)}${cellXml}${rowXml.slice(index)}`;
    }
  }
  const closeIndex = rowXml.lastIndexOf("</row>");
  return `${rowXml.slice(0, closeIndex)}${cellXml}${rowXml.slice(closeIndex)}`;
};

const ROW_ATTRIBUTE_WHITELIST = ["ht", "customHeight", "s", "customFormat", "outlineLevel"];

const rowPattern = (rowNumber: number): RegExp => (
  new RegExp(`<row\\b[^>]*?\\br="${rowNumber}"[^>]*?(?:\\/>|>[\\s\\S]*?<\\/row>)`)
);

const findRowXml = (xml: string, rowNumber: number): string | undefined => (
  xml.match(rowPattern(rowNumber))?.[0]
);

const cloneRowXml = (anchorXml: string, rowNumber: number): string => {
  const openTag = anchorXml.match(/^<row\b[^>]*?(?:\/>|>)/)?.[0] ?? `<row r="${rowNumber}">`;
  const attributes = (openTag.match(/\s+[\w:]+="[^"]*"/g) ?? []).filter((attribute) => {
    const name = attribute.trim().split("=")[0];
    return ROW_ATTRIBUTE_WHITELIST.includes(name);
  });
  const cells = anchorXml.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? [];
  const clonedCells = cells.map((cellXml) => {
    const address = getAttribute(cellXml, "r");
    if (!address) return "";
    const column = columnName(columnIndexOfAddress(address));
    const style = getAttribute(cellXml, "s");
    const reference = `${column}${rowNumber}`;
    return style === undefined ? `<c r="${reference}"/>` : `<c r="${reference}" s="${style}"/>`;
  }).join("");

  return `<row r="${rowNumber}"${attributes.join("")}>${clonedCells}</row>`;
};

const insertRowXml = (xml: string, rowXml: string, rowNumber: number): string => {
  for (const match of xml.matchAll(/<row\b[^>]*?(?:\/>|>)/g)) {
    const existingRow = Number(getAttribute(match[0], "r"));
    if (Number.isInteger(existingRow) && existingRow > rowNumber) {
      const index = match.index ?? 0;
      return `${xml.slice(0, index)}${rowXml}${xml.slice(index)}`;
    }
  }
  const closeIndex = xml.indexOf("</sheetData>");
  if (closeIndex < 0) throw new Error("模板工作表结构无法识别");
  return `${xml.slice(0, closeIndex)}${rowXml}${xml.slice(closeIndex)}`;
};

const extendDimension = (xml: string, maxRow: number): string => xml.replace(
  /<dimension\b[^>]*\bref="([^"]+)"[^>]*\/>/,
  (tag, ref: string) => {
    const match = ref.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
    if (!match) return tag;
    const endRow = Number(match[4] ?? match[2]);
    if (endRow >= maxRow) return tag;
    const start = `${match[1]}${match[2]}`;
    const end = `${match[3] ?? match[1]}${maxRow}`;
    return `<dimension ref="${start}:${end}"/>`;
  },
);

const buildMissingCellSkeleton = (
  address: string,
  rowOpenTag: string,
  column: number,
  context: WorksheetStyleContext,
): string => {
  const inherited = context.lastCellByColumn.get(column);
  const inheritedStyle = inherited ? getAttribute(inherited, "s") : undefined;
  const columnStyle = context.columnStyles
    .find((style) => column >= style.min && column <= style.max)?.styleIndex;
  const rowStyle = getAttribute(rowOpenTag, "s");
  const styleIndex = inheritedStyle ?? (columnStyle !== undefined ? String(columnStyle) : rowStyle);
  return styleIndex === undefined
    ? `<c r="${address}"/>`
    : `<c r="${address}" s="${styleIndex}"/>`;
};

const patchRow = (
  rowXml: string,
  writes: MinimalCellWrite[],
  context: WorksheetStyleContext,
): string => {
  const rowOpenTag = rowXml.match(/^<row\b[^>]*\/?\s*>/)?.[0];
  if (!rowOpenTag) throw new Error(`模板第 ${writes[0].row} 行结构无法识别`);
  const isSelfClosing = /\/\s*>$/.test(rowOpenTag);
  let expandedRow = isSelfClosing
    ? `${rowOpenTag.replace(/\s*\/\s*>$/, ">")}</row>`
    : rowXml;

  for (const write of writes.sort((left, right) => left.column - right.column)) {
    const address = `${columnName(write.column)}${write.row}`;
    const cells = [...expandedRow.matchAll(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)];
    const existing = cells.find((match) => getAttribute(match[0], "r")?.toUpperCase() === address);

    if (existing) {
      if (cellHasContent(existing[0]) && !context.overwrite.has(address.toUpperCase())) {
        throw new Error(`目标单元格 ${address} 已有内容，已停止导出`);
      }
      const format = resolveNumberFormat(existing[0], rowOpenTag, write.column, context);
      const decision = decideWriteType(address, write.value, write.forceText, format);
      const replacement = createCellXml(address, write.value, decision, existing[0]);
      expandedRow = `${expandedRow.slice(0, existing.index)}${replacement}${expandedRow.slice((existing.index ?? 0) + existing[0].length)}`;
      continue;
    }

    const skeleton = buildMissingCellSkeleton(address, rowOpenTag, write.column, context);
    const decision = decideWriteType(
      address,
      write.value,
      write.forceText,
      resolveNumberFormat(skeleton, rowOpenTag, write.column, context),
    );
    expandedRow = insertCellXml(expandedRow, createCellXml(address, write.value, decision, skeleton), write.column);
  }

  return expandedRow;
};

const patchWorksheet = (
  worksheetXml: string,
  writes: MinimalCellWrite[],
  catalog: StyleCatalog,
  allowOverwrite: string[] = [],
  allowAppendRows = false,
): string => {
  const context = {
    catalog,
    columnStyles: parseColumnStyles(worksheetXml),
    lastCellByColumn: new Map<number, string>(),
    overwrite: new Set(allowOverwrite.map((address) => address.toUpperCase())),
  };
  const writesByRow = new Map<number, MinimalCellWrite[]>();
  writes.forEach((write) => {
    const rowWrites = writesByRow.get(write.row) ?? [];
    rowWrites.push(write);
    writesByRow.set(write.row, rowWrites);
  });
  const foundRows = new Set<number>();
  let patchedXml = worksheetXml.replace(/<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, (rowXml) => {
    const rowNumber = Number(getAttribute(rowXml, "r"));
    const rowWrites = writesByRow.get(rowNumber);
    let patchedRow = rowXml;
    if (rowWrites) {
      foundRows.add(rowNumber);
      patchedRow = patchRow(rowXml, rowWrites, context);
    }
    for (const cellXml of patchedRow.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
      const address = getAttribute(cellXml, "r");
      if (address) context.lastCellByColumn.set(columnIndexOfAddress(address), cellXml);
    }
    return patchedRow;
  });
  const missingRows = [...writesByRow.keys()]
    .filter((row) => !foundRows.has(row))
    .sort((left, right) => left - right);
  if (missingRows.length === 0) return patchedXml;
  if (!allowAppendRows) {
    throw new Error(`模板未预留第 ${missingRows.join("、")} 行，已停止导出`);
  }

  const existingRowNumbers = (worksheetXml.match(/<row\b[^>]*?(?:\/>|>)/g) ?? [])
    .map((rowXml) => Number(getAttribute(rowXml, "r")))
    .filter((rowNumber) => Number.isInteger(rowNumber) && rowNumber > 0);
  const lastExistingRow = existingRowNumbers.length > 0 ? Math.max(...existingRowNumbers) : 0;
  const blockedRows = missingRows.filter((row) => row <= lastExistingRow);
  if (blockedRows.length > 0) {
    throw new Error(`模板第 ${blockedRows.join("、")} 行不在末尾，无法追加，已停止导出`);
  }

  for (const rowNumber of missingRows) {
    const anchorXml = findRowXml(patchedXml, rowNumber - 1);
    if (!anchorXml) throw new Error(`找不到第 ${rowNumber - 1} 行作为追加样式来源`);
    patchedXml = insertRowXml(patchedXml, cloneRowXml(anchorXml, rowNumber), rowNumber);
    const rowWrites = writesByRow.get(rowNumber);
    if (rowWrites) {
      patchedXml = patchedXml.replace(rowPattern(rowNumber), (rowXml) => patchRow(rowXml, rowWrites, context));
    }
  }

  return extendDimension(patchedXml, Math.max(...missingRows));
};

const collectWriteTypeDecisions = (
  worksheetXml: string,
  writes: MinimalCellWrite[],
  catalog: StyleCatalog,
): MinimalWriteTypeDecision[] => {
  const writesByAddress = new Map(writes.map((write) => [
    `${columnName(write.column)}${write.row}`,
    write,
  ]));
  const decisions: MinimalWriteTypeDecision[] = [];
  const context = {
    catalog,
    columnStyles: parseColumnStyles(worksheetXml),
    lastCellByColumn: new Map<number, string>(),
    overwrite: new Set<string>(),
  };
  const rowOpenTagByNumber = new Map<number, string>();

  for (const rowXml of worksheetXml.match(/<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g) ?? []) {
    const rowOpenTag = rowXml.match(/^<row\b[^>]*\/?\s*>/)?.[0];
    if (!rowOpenTag) continue;
    const rowNumber = Number(getAttribute(rowOpenTag, "r"));
    if (Number.isInteger(rowNumber) && rowNumber > 0) {
      rowOpenTagByNumber.set(rowNumber, rowOpenTag);
    }
    for (const cellXml of rowXml.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
      const address = getAttribute(cellXml, "r")?.toUpperCase();
      if (!address) continue;
      context.lastCellByColumn.set(columnIndexOfAddress(address), cellXml);
      const write = writesByAddress.get(address);
      if (!write) continue;
      const format = resolveNumberFormat(cellXml, rowOpenTag, write.column, context);
      decisions.push(decideWriteType(address, write.value, write.forceText, format));
    }
  }

  const decided = new Set(decisions.map((decision) => decision.address));
  for (const write of writes) {
    const address = `${columnName(write.column)}${write.row}`;
    if (decided.has(address)) continue;
    const rowOpenTag = rowOpenTagByNumber.get(write.row) ?? `<row r="${write.row}">`;
    const skeleton = buildMissingCellSkeleton(address, rowOpenTag, write.column, context);
    const format = resolveNumberFormat(skeleton, rowOpenTag, write.column, context);
    decisions.push(decideWriteType(address, write.value, write.forceText, format));
  }

  return decisions;
};

const upsertCalcSettings = (workbookXml: string): string => {
  const calcPrMatch = workbookXml.match(/<calcPr\b[^>]*\/?\s*>/);
  if (!calcPrMatch) {
    return workbookXml.replace(
      /<\/workbook>(\s*)$/,
      '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>$1',
    );
  }

  let calcPr = calcPrMatch[0];
  calcPr = setAttribute(calcPr, "calcMode", "auto");
  calcPr = setAttribute(calcPr, "fullCalcOnLoad", "1");
  calcPr = setAttribute(calcPr, "forceFullCalc", "1");
  if (/\/\s*>$/.test(calcPrMatch[0])) calcPr = calcPr.replace(/>$/, "/>");
  return workbookXml.replace(calcPrMatch[0], calcPr);
};

const collectFormulaSnapshots = (worksheetXml: string, worksheetName: string): string[] => {
  const formulas: string[] = [];
  for (const cell of worksheetXml.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
    const address = getAttribute(cell, "r") ?? "?";
    for (const formula of cell.match(/<f\b[^>]*?(?:\/>|>[\s\S]*?<\/f>)/g) ?? []) {
      formulas.push(`${worksheetName}!${address}:${formula}`);
    }
  }
  return formulas;
};

const collectTags = (xml: string, tagName: string): string[] => {
  const escapedTagName = tagName.replace(":", "\\:");
  return xml.match(new RegExp(`<${escapedTagName}\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${escapedTagName}>)`, "g")) ?? [];
};

const countPackageFiles = (zip: JSZip, pattern: RegExp): number => (
  Object.entries(zip.files).filter(([entryName, entry]) => !entry.dir && pattern.test(entryName)).length
);

const isEnabledXmlBoolean = (value: string | undefined): boolean => (
  value === "1" || value?.toLowerCase() === "true"
);

const hasPasswordMaterial = (tag: string): boolean => [
  "password",
  "workbookPassword",
  "revisionsPassword",
  "hashValue",
].some((attribute) => Boolean(getAttribute(tag, attribute)));

const hasEnabledSheetProtection = (worksheetXml: string): boolean => {
  const tag = worksheetXml.match(/<sheetProtection\b[^>]*\/?\s*>/)?.[0];
  if (!tag) return false;
  return isEnabledXmlBoolean(getAttribute(tag, "sheet")) || hasPasswordMaterial(tag);
};

const hasEnabledWorkbookProtection = (workbookXml: string): boolean => {
  const tag = workbookXml.match(/<workbookProtection\b[^>]*\/?\s*>/)?.[0];
  if (!tag) return false;
  return ["lockStructure", "lockWindows", "lockRevision"].some((attribute) => (
    isEnabledXmlBoolean(getAttribute(tag, attribute))
  )) || hasPasswordMaterial(tag);
};

const createCompatibilitySummary = async (
  zip: JSZip,
  references: WorksheetReference[],
  worksheetEntries: Array<WorksheetReference & { xml: string }>,
  targetSheetIndex: number,
): Promise<TemplateFeatureSummary> => {
  const workbookXml = await readZipText(zip, WORKBOOK_PATH);
  const formulaCount = worksheetEntries.reduce((total, { name, xml }) => (
    total + collectFormulaSnapshots(xml, name).length
  ), 0);
  const mergeCount = worksheetEntries.reduce((total, { xml }) => (
    total + collectTags(xml, "mergeCell").length
  ), 0);
  const dataValidationCount = worksheetEntries.reduce((total, { xml }) => (
    total + collectTags(xml, "dataValidation").length + collectTags(xml, "x14:dataValidation").length
  ), 0);
  const conditionalFormattingCount = worksheetEntries.reduce((total, { xml }) => (
    total + collectTags(xml, "conditionalFormatting").length
      + collectTags(xml, "x14:conditionalFormatting").length
  ), 0);
  const protectedSheetCount = worksheetEntries.filter(({ xml }) => hasEnabledSheetProtection(xml)).length;

  return {
    formulaCount,
    mergeCount,
    dataValidationCount,
    conditionalFormattingCount,
    tableCount: countPackageFiles(zip, /^xl\/tables\/table\d+\.xml$/i),
    chartCount: countPackageFiles(zip, /^xl\/charts\/chart\d+\.xml$/i),
    imageCount: countPackageFiles(zip, /^xl\/media\//i),
    externalLinkCount: countPackageFiles(zip, /^xl\/externalLinks\/externalLink\d+\.xml$/i),
    pivotTableCount: countPackageFiles(zip, /^xl\/pivotTables\/pivotTable\d+\.xml$/i),
    embeddedObjectCount: countPackageFiles(zip, /^xl\/embeddings\//i),
    hiddenSheetCount: references.filter(({ state }) => state !== "visible").length,
    protectedSheetCount,
    targetSheetProtected: hasEnabledSheetProtection(worksheetEntries[targetSheetIndex]?.xml ?? ""),
    hasWorkbookProtection: hasEnabledWorkbookProtection(workbookXml),
    hasDigitalSignature: Object.entries(zip.files).some(([entryName, entry]) => !entry.dir && (
      entryName.toLowerCase().startsWith("_xmlsignatures/") || entryName.toLowerCase().endsWith("origin.sigs")
    )),
    hasMacros: Boolean(zip.file("xl/vbaProject.bin")),
    activeXControlCount: countPackageFiles(zip, /^xl\/activeX\/activeX\d+\.(?:xml|bin)$/i),
  };
};

const assertTemplateCanBeModified = (summary: TemplateFeatureSummary): void => {
  if (summary.hasDigitalSignature) {
    throw new Error("模板包含数字签名，修改会使签名失效，已停止导出");
  }
  if (summary.hasMacros || summary.activeXControlCount > 0) {
    throw new Error("模板包含宏或 ActiveX 组件，已停止安全导出");
  }
  if (summary.targetSheetProtected) {
    throw new Error("目标工作表已启用保护，已停止导出");
  }
};

const createSnapshot = async (zip: JSZip): Promise<WorkbookSnapshot> => {
  const references = await getWorksheetReferences(zip);
  const workbookXml = await readZipText(zip, WORKBOOK_PATH);
  const worksheetEntries = await Promise.all(references.map(async (reference) => ({
    ...reference,
    xml: await readZipText(zip, reference.path),
  })));

  return {
    entryNames: Object.keys(zip.files).sort(),
    sheetTags: workbookXml.match(/<sheet\b[^>]*\/?\s*>/g) ?? [],
    formulas: worksheetEntries.flatMap(({ name, xml }) => collectFormulaSnapshots(xml, name)),
    merges: worksheetEntries.flatMap(({ name, xml }) => collectTags(xml, "mergeCell").map((tag) => `${name}:${tag}`)),
    dataValidations: worksheetEntries.flatMap(({ name, xml }) => [
      ...collectTags(xml, "dataValidation"),
      ...collectTags(xml, "x14:dataValidation"),
    ].map((tag) => `${name}:${tag}`)),
    conditionalFormattings: worksheetEntries.flatMap(({ name, xml }) => [
      ...collectTags(xml, "conditionalFormatting"),
      ...collectTags(xml, "x14:conditionalFormatting"),
    ].map((tag) => `${name}:${tag}`)),
  };
};

const normalizeWorkbookXml = (xml: string): string => {
  if (/<calcPr\b/.test(xml)) {
    return xml.replace(
      /<calcPr\b[^>]*?(?:\/>|>[\s\S]*?<\/calcPr>)/,
      "<calcPr __CALC_SETTINGS__/>",
    );
  }
  return xml.replace(/<\/workbook>/, "<calcPr __CALC_SETTINGS__/></workbook>");
};

const normalizeTargetCellValues = (
  worksheetXml: string,
  targetAddresses: Set<string>,
): { xml: string; matchedAddresses: Set<string> } => {
  const matchedAddresses = new Set<string>();
  const xml = worksheetXml.replace(
    /<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g,
    (cellXml) => {
      const address = getAttribute(cellXml, "r")?.toUpperCase();
      if (!address || !targetAddresses.has(address)) return cellXml;
      matchedAddresses.add(address);
      const openTag = cellXml.match(/^<c\b[^>]*\/?\s*>/)?.[0];
      if (!openTag) return cellXml;
      const stableOpenTag = removeAttribute(openTag, "t").replace(/\s*\/\s*>$/, ">");
      return `${stableOpenTag}__TARGET_CELL_VALUE__</c>`;
    },
  );
  return { xml, matchedAddresses };
};

const assertEqualArrays = (before: string[], after: string[], label: string): void => {
  if (before.length !== after.length || before.some((item, index) => item !== after[index])) {
    const firstDifference = Array.from(
      { length: Math.max(before.length, after.length) },
      (_, index) => index,
    ).find((index) => before[index] !== after[index]);
    const detail = firstDifference === undefined
      ? ""
      : `（原值：${before[firstDifference] ?? "<无>"}；导出值：${after[firstDifference] ?? "<无>"}）`;
    throw new Error(`导出后${label}发生变化${detail}，已停止保存`);
  }
};

const rowNumberOf = (address: string): number => Number(address.match(/\d+$/)?.[0] ?? 0);

const stripRows = (xml: string, rows: Set<number>): string => {
  if (rows.size === 0) return xml;
  return xml.replace(/<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, (rowXml) => (
    rows.has(Number(getAttribute(rowXml, "r"))) ? "" : rowXml
  ));
};

const stripCells = (xml: string, addresses: Set<string>): string => {
  if (addresses.size === 0) return xml;
  return xml.replace(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g, (cellXml) => {
    const address = getAttribute(cellXml, "r")?.toUpperCase();
    return address && addresses.has(address) ? "" : cellXml;
  });
};

const normalizeEmptyRows = (xml: string): string => (
  xml.replace(/<row\b([^>]*?)\s*\/>/g, "<row$1></row>")
);

const normalizeDimensionTag = (xml: string): string => (
  xml.replace(/<dimension\b[^>]*\/>/, "<dimension/>")
);

const listSharedStringEntries = (sharedStringsXml: string): string[] => (
  sharedStringsXml.match(/<si\b[^>]*?(?:\/>|>[\s\S]*?<\/si>)/g) ?? []
);

const readSharedStringText = (entryXml: string): string => (
  [...entryXml.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
    .map((match) => decodeXml(match[1].replace(/<[^>]+>/g, "")))
    .join("")
);

const collectSharedStringIndexes = (worksheetXml: string): number[] | null => {
  const indexes: number[] = [];
  for (const cellXml of worksheetXml.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
    const openTag = cellXml.match(/^<c\b[^>]*\/?\s*>/)?.[0];
    if (!openTag || getAttribute(openTag, "t") !== "s") continue;
    const rawIndex = cellXml.match(/<v\b[^>]*>([\s\S]*?)<\/v>/)?.[1]?.trim();
    if (rawIndex === undefined || rawIndex === "") continue;
    const index = Number(rawIndex);
    if (!Number.isInteger(index) || index < 0) return null;
    indexes.push(index);
  }
  return indexes;
};

const scrubUnreferencedSharedStrings = async (
  originalZip: JSZip,
  outputZip: JSZip,
  references: WorksheetReference[],
): Promise<Set<number>> => {
  const scrubbedIndexes = new Set<number>();
  const sharedStringsEntry = outputZip.file(SHARED_STRINGS_PATH);
  if (!sharedStringsEntry) return scrubbedIndexes;
  const sharedStringsXml = await sharedStringsEntry.async("string");
  const entries = listSharedStringEntries(sharedStringsXml);
  if (entries.length === 0) return scrubbedIndexes;

  const referencedBefore = new Set<number>();
  const referencedAfter = new Set<number>();
  for (const reference of references) {
    const [beforeXml, afterXml] = await Promise.all([
      readZipText(originalZip, reference.path),
      readZipText(outputZip, reference.path),
    ]);
    const beforeIndexes = collectSharedStringIndexes(beforeXml);
    const afterIndexes = collectSharedStringIndexes(afterXml);
    if (!beforeIndexes || !afterIndexes) return scrubbedIndexes;
    beforeIndexes.forEach((index) => referencedBefore.add(index));
    afterIndexes.forEach((index) => referencedAfter.add(index));
  }

  const unreferencedIndexes = [...referencedBefore].filter((index) => !referencedAfter.has(index));
  if (unreferencedIndexes.length === 0) return scrubbedIndexes;
  if (unreferencedIndexes.some((index) => index >= entries.length)) return scrubbedIndexes;

  const scrubbedEntries = entries.map((entryXml, index) => (
    unreferencedIndexes.includes(index) ? "<si><t/></si>" : entryXml
  ));
  const scrubbedXml = sharedStringsXml.replace(
    /<sst\b[^>]*?(?:\/>|>[\s\S]*?<\/sst>)/,
    (block) => {
      const openTag = block.match(/^<sst\b[^>]*?\/?\s*>/)?.[0];
      if (!openTag) return block;
      return `${openTag.replace(/\s*\/\s*>$/, ">")}${scrubbedEntries.join("")}</sst>`;
    },
  );
  outputZip.file(SHARED_STRINGS_PATH, scrubbedXml, {
    createFolders: false,
    date: sharedStringsEntry.date,
  });
  unreferencedIndexes.forEach((index) => scrubbedIndexes.add(index));
  return scrubbedIndexes;
};

const assertSharedStringsScrubbed = async (
  originalZip: JSZip,
  outputZip: JSZip,
  scrubbedIndexes: Set<number>,
): Promise<void> => {
  if (scrubbedIndexes.size === 0) return;
  const [beforeXml, afterXml] = await Promise.all([
    readZipText(originalZip, SHARED_STRINGS_PATH),
    readZipText(outputZip, SHARED_STRINGS_PATH),
  ]);
  const beforeEntries = listSharedStringEntries(beforeXml);
  const afterEntries = listSharedStringEntries(afterXml);
  if (beforeEntries.length !== afterEntries.length) {
    throw new Error("导出后共享字符串表条目数量发生变化，已停止保存");
  }
  afterEntries.forEach((entryXml, index) => {
    if (!scrubbedIndexes.has(index)) {
      if (entryXml !== beforeEntries[index]) {
        throw new Error(`导出后共享字符串第 ${index + 1} 项发生变化，已停止保存`);
      }
      return;
    }
    if (readSharedStringText(entryXml) !== "") {
      throw new Error(`导出后共享字符串第 ${index + 1} 项仍保留原内容，已停止保存`);
    }
  });
};

const verifyWrittenCellValues = (
  afterWorksheet: string,
  writes: MinimalCellWrite[],
  decisionsByAddress: Map<string, MinimalWriteTypeDecision>,
): void => {
  const afterCells = new Map<string, string>();
  for (const cellXml of afterWorksheet.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
    const address = getAttribute(cellXml, "r")?.toUpperCase();
    if (address) afterCells.set(address, cellXml);
  }
  for (const write of writes) {
    const address = `${columnName(write.column)}${write.row}`.toUpperCase();
    const cellXml = afterCells.get(address);
    const decision = decisionsByAddress.get(address);
    if (!cellXml || !decision) {
      throw new Error(`导出后目标单元格 ${address} 的值或类型核对失败，已停止保存`);
    }
    const openTag = cellXml.match(/^<c\b[^>]*\/?\s*>/)?.[0] ?? "";
    const cellType = getAttribute(openTag, "t");
    if (decision.writeAs === "number" && decision.numberValue !== undefined) {
      const actualValue = cellXml.match(/<v\b[^>]*>([\s\S]*?)<\/v>/)?.[1]?.trim();
      if (
        cellType === "inlineStr"
        || cellType === "s"
        || cellType === "str"
        || actualValue === undefined
        || Number(actualValue) !== Number(decision.numberValue)
      ) {
        throw new Error(`导出后目标单元格 ${address} 的数值核对失败，已停止保存`);
      }
      continue;
    }
    if (write.value === "") {
      if (cellHasContent(cellXml)) {
        throw new Error(`导出后目标单元格 ${address} 的空值核对失败，已停止保存`);
      }
      continue;
    }
    const inlineString = cellXml.match(/<is\b[^>]*>([\s\S]*?)<\/is>/)?.[1];
    const actualText = inlineString === undefined
      ? undefined
      : [...inlineString.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
        .map((match) => decodeXml(match[1].replace(/<[^>]+>/g, "")))
        .join("");
    if (cellType !== "inlineStr" || actualText !== write.value) {
      throw new Error(`导出后目标单元格 ${address} 的文本核对失败，已停止保存`);
    }
  }
};

const verifyPreservation = async (
  originalZip: JSZip,
  outputZip: JSZip,
  targetSheetPath: string,
  beforeSnapshot: WorkbookSnapshot,
  targetAddresses: Set<string>,
  createdRows: Set<number> = new Set(),
  scrubbedSharedStringIndexes: Set<number> = new Set(),
  createdCellsInExistingRows: Set<string> = new Set(),
  writes: MinimalCellWrite[] = [],
  decisionsByAddress: Map<string, MinimalWriteTypeDecision> = new Map(),
): Promise<void> => {
  const afterSnapshot = await createSnapshot(outputZip);
  assertEqualArrays(beforeSnapshot.entryNames, afterSnapshot.entryNames, "文件结构");
  assertEqualArrays(beforeSnapshot.sheetTags, afterSnapshot.sheetTags, "工作表列表");
  assertEqualArrays(beforeSnapshot.formulas, afterSnapshot.formulas, "公式文本");
  assertEqualArrays(beforeSnapshot.merges, afterSnapshot.merges, "合并区域");
  assertEqualArrays(beforeSnapshot.dataValidations, afterSnapshot.dataValidations, "数据验证");
  assertEqualArrays(beforeSnapshot.conditionalFormattings, afterSnapshot.conditionalFormattings, "条件格式");

  for (const entryName of beforeSnapshot.entryNames) {
    if (entryName === WORKBOOK_PATH || entryName === targetSheetPath) continue;
    if (entryName === SHARED_STRINGS_PATH && scrubbedSharedStringIndexes.size > 0) continue;
    if (originalZip.files[entryName]?.dir) continue;
    const [before, after] = await Promise.all([
      originalZip.file(entryName)?.async("uint8array"),
      outputZip.file(entryName)?.async("uint8array"),
    ]);
    if (!before || !after || before.length !== after.length || before.some((byte, index) => byte !== after[index])) {
      throw new Error(`导出后模板组件 ${entryName} 发生变化，已停止保存`);
    }
  }

  const [beforeWorkbook, afterWorkbook, beforeWorksheet, afterWorksheet] = await Promise.all([
    readZipText(originalZip, WORKBOOK_PATH),
    readZipText(outputZip, WORKBOOK_PATH),
    readZipText(originalZip, targetSheetPath),
    readZipText(outputZip, targetSheetPath),
  ]);
  if (normalizeWorkbookXml(beforeWorkbook) !== normalizeWorkbookXml(afterWorkbook)) {
    throw new Error("导出后工作簿设置发生了预期外变化，已停止保存");
  }
  const normalizedBeforeWorksheet = normalizeTargetCellValues(beforeWorksheet, targetAddresses);
  const normalizedAfterWorksheet = normalizeTargetCellValues(afterWorksheet, targetAddresses);
  const requiredBeforeAddresses = [...targetAddresses].filter((address) => (
    !createdRows.has(rowNumberOf(address)) && !createdCellsInExistingRows.has(address)
  ));
  const everyBeforeMatched = requiredBeforeAddresses.every((address) => (
    normalizedBeforeWorksheet.matchedAddresses.has(address)
  ));
  const everyAfterMatched = [...targetAddresses].every((address) => (
    normalizedAfterWorksheet.matchedAddresses.has(address)
  ));
  if (!everyBeforeMatched || !everyAfterMatched) {
    throw new Error("导出后无法逐项核对全部目标单元格，已停止保存");
  }
  const comparableBefore = normalizeEmptyRows(
    normalizeDimensionTag(
      stripRows(normalizedBeforeWorksheet.xml, createdRows),
    ),
  );
  const comparableAfter = normalizeEmptyRows(
    normalizeDimensionTag(
      stripCells(
        stripRows(normalizedAfterWorksheet.xml, createdRows),
        createdCellsInExistingRows,
      ),
    ),
  );
  if (comparableBefore !== comparableAfter) {
    throw new Error("导出后目标工作表发生了写入区域之外的变化，已停止保存");
  }
  if (writes.length > 0 && decisionsByAddress.size > 0) {
    verifyWrittenCellValues(afterWorksheet, writes, decisionsByAddress);
  }
  await assertSharedStringsScrubbed(originalZip, outputZip, scrubbedSharedStringIndexes);
};

const loadXlsxZip = async (buffer: Buffer): Promise<JSZip> => {
  try {
    return await JSZip.loadAsync(buffer);
  } catch {
    throw new Error("模板文件已损坏或不是有效的 .xlsx 文件，请检查文件后重试");
  }
};

export async function inspectMinimalXlsxTemplate(
  templatePath: string,
  sheetIndex: number,
  templateBuffer?: Buffer,
): Promise<MinimalTemplateInspection> {
  const zip = await loadXlsxZip(templateBuffer ?? await fs.promises.readFile(templatePath));
  const references = await getWorksheetReferences(zip);
  const target = references[sheetIndex];
  if (!target) throw new Error(`模板工作表 ${sheetIndex + 1} 不存在`);
  const worksheetEntries = await Promise.all(references.map(async (reference) => ({
    ...reference,
    xml: await readZipText(zip, reference.path),
  })));
  const targetXml = worksheetEntries[sheetIndex].xml;
  const existingRows = (targetXml.match(/<row\b[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g) ?? [])
    .map((rowXml) => Number(getAttribute(rowXml, "r")))
    .filter((rowNumber) => Number.isInteger(rowNumber) && rowNumber > 0);
  const existingCells = (targetXml.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? [])
    .map((cellXml) => getAttribute(cellXml, "r")?.toUpperCase())
    .filter((address): address is string => Boolean(address));
  const compatibilitySummary = await createCompatibilitySummary(
    zip,
    references,
    worksheetEntries,
    sheetIndex,
  );

  return {
    sheetName: target.name,
    sheetPath: target.path,
    existingRows,
    existingCells,
    compatibilitySummary,
    formulaLocations: worksheetEntries.flatMap(({ name, xml }) => (
      collectFormulaSnapshots(xml, name).map((snapshot) => snapshot.slice(0, snapshot.indexOf(":")))
    )),
  };
}

export async function inspectMinimalXlsxWriteTypes(
  templatePath: string,
  sheetIndex: number,
  writes: MinimalCellWrite[],
  templateBuffer?: Buffer,
): Promise<MinimalWriteTypeDecision[]> {
  if (path.extname(templatePath).toLowerCase() !== ".xlsx") return [];

  const zip = await loadXlsxZip(templateBuffer ?? await fs.promises.readFile(templatePath));
  const references = await getWorksheetReferences(zip);
  const target = references[sheetIndex];
  if (!target) throw new Error(`模板工作表 ${sheetIndex + 1} 不存在`);
  const [worksheetXml, catalog] = await Promise.all([
    readZipText(zip, target.path),
    readStyleCatalog(zip),
  ]);
  return collectWriteTypeDecisions(worksheetXml, writes, catalog);
}

export async function exportMinimalXlsx(
  templatePath: string,
  outputPath: string,
  sheetIndex: number,
  writes: MinimalCellWrite[],
  templateBuffer?: Buffer,
  allowOverwrite: string[] = [],
  allowAppendRows = false,
): Promise<ExportVerificationReport> {
  if (path.extname(templatePath).toLowerCase() !== ".xlsx") {
    throw new Error("原文件最小修改导出仅支持 .xlsx 模板");
  }
  if (path.extname(outputPath).toLowerCase() !== ".xlsx") {
    throw new Error("输出文件必须使用 .xlsx 格式");
  }
  if (writes.length === 0) throw new Error("没有可写入的数据");

  const originalBuffer = templateBuffer ?? await fs.promises.readFile(templatePath);
  const originalZip = await loadXlsxZip(originalBuffer);
  const outputZip = await loadXlsxZip(originalBuffer);
  const references = await getWorksheetReferences(outputZip);
  const target = references[sheetIndex];
  if (!target) throw new Error(`模板工作表 ${sheetIndex + 1} 不存在`);
  const worksheetEntries = await Promise.all(references.map(async (reference) => ({
    ...reference,
    xml: await readZipText(outputZip, reference.path),
  })));
  const compatibilitySummary = await createCompatibilitySummary(
    outputZip,
    references,
    worksheetEntries,
    sheetIndex,
  );
  assertTemplateCanBeModified(compatibilitySummary);
  const beforeSnapshot = await createSnapshot(originalZip);

  const [worksheetXml, workbookXml, catalog] = await Promise.all([
    readZipText(outputZip, target.path),
    readZipText(outputZip, WORKBOOK_PATH),
    readStyleCatalog(outputZip),
  ]);
  const targetSheetDate = outputZip.files[target.path]?.date;
  const workbookDate = outputZip.files[WORKBOOK_PATH]?.date;
  const existingRows = new Set(
    (worksheetXml.match(/<row\b[^>]*?(?:\/>|>)/g) ?? [])
      .map((rowXml) => Number(getAttribute(rowXml, "r")))
      .filter((rowNumber) => Number.isInteger(rowNumber) && rowNumber > 0),
  );
  const existingCellAddresses = new Set(
    (worksheetXml.match(/<c\b[^>]*?(?:\/>|>)/g) ?? [])
      .map((cellXml) => getAttribute(cellXml, "r")?.toUpperCase())
      .filter((address): address is string => Boolean(address)),
  );
  const createdRows = new Set(
    allowAppendRows
      ? writes.map(({ row }) => row).filter((row) => !existingRows.has(row))
      : [],
  );
  const createdCellsInExistingRows = new Set(
    writes
      .filter(({ row }) => existingRows.has(row))
      .map(({ row, column }) => `${columnName(column)}${row}`.toUpperCase())
      .filter((address) => !existingCellAddresses.has(address)),
  );
  const decisionsByAddress = new Map(
    collectWriteTypeDecisions(worksheetXml, writes, catalog)
      .map((decision) => [decision.address.toUpperCase(), decision]),
  );
  outputZip.file(
    target.path,
    patchWorksheet(worksheetXml, writes, catalog, allowOverwrite, allowAppendRows),
    {
      createFolders: false,
      date: targetSheetDate,
    },
  );
  outputZip.file(WORKBOOK_PATH, upsertCalcSettings(workbookXml), {
    createFolders: false,
    date: workbookDate,
  });
  const scrubbedSharedStringIndexes = await scrubUnreferencedSharedStrings(
    originalZip,
    outputZip,
    references,
  );

  const outputBuffer = await outputZip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  const verificationZip = await JSZip.loadAsync(outputBuffer);
  const targetAddresses = new Set(writes.map(({ row, column }) => `${columnName(column)}${row}`));
  await verifyPreservation(
    originalZip,
    verificationZip,
    target.path,
    beforeSnapshot,
    targetAddresses,
    createdRows,
    scrubbedSharedStringIndexes,
    createdCellsInExistingRows,
    writes,
    decisionsByAddress,
  );
  await fs.promises.writeFile(outputPath, outputBuffer);
  const verifiedComponentCount = beforeSnapshot.entryNames.filter((entryName) => (
    !originalZip.files[entryName]?.dir
  )).length;
  return {
    modifiedCellCount: writes.length,
    verifiedFormulaCount: beforeSnapshot.formulas.length,
    preservedSheetCount: Math.max(0, beforeSnapshot.sheetTags.length - 1),
    verifiedComponentCount,
    recalculationRequired: beforeSnapshot.formulas.length > 0,
  };
}
