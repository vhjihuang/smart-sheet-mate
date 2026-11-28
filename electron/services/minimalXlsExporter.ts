import * as fs from "node:fs";
import * as path from "node:path";
import { createHash } from "node:crypto";
import * as XLSX from "xlsx";
import type {
  ExportPlanSheet,
  ExportVerificationReport,
  TemplateFeatureSummary,
} from "../../shared/exportPlan";
import {
  BUILTIN_NUMBER_FORMATS,
  classifyNumberFormat,
  decideWriteType,
} from "./minimalXlsxExporter";
import type {
  MinimalCellWrite,
  MinimalWriteTypeDecision,
} from "./minimalXlsxExporter";

const RECORD = {
  BOF: 0x0809,
  EOF: 0x000a,
  DIMENSION: 0x0200,
  BOUNDSHEET: 0x0085,
  FORMULA: 0x0006,
  BLANK: 0x0201,
  NUMBER: 0x0203,
  LABEL: 0x0204,
  RSTRING: 0x00d6,
  BOOLERR: 0x0205,
  STRING: 0x0207,
  ROW: 0x0208,
  INDEX: 0x020b,
  PROTECT: 0x0012,
  WINDOWPROTECT: 0x0019,
  FORMAT: 0x041e,
  XF: 0x00e0,
  LABELSST: 0x00fd,
  SST: 0x00fc,
  CONTINUE: 0x003c,
  RK: 0x027e,
  MULRK: 0x00bd,
  MULBLANK: 0x00be,
  DBCELL: 0x00d7,
  MERGEDCELLS: 0x00e5,
  DVAL: 0x01b2,
  DV: 0x01be,
  CONDFMT: 0x01b0,
} as const;

const SINGLE_CELL_RECORDS = new Set<number>([
  RECORD.FORMULA,
  RECORD.BLANK,
  RECORD.NUMBER,
  RECORD.LABEL,
  RECORD.RSTRING,
  RECORD.BOOLERR,
  RECORD.LABELSST,
  RECORD.RK,
]);
const STRUCTURE_IGNORED_RECORDS = new Set<number>([
  RECORD.BOUNDSHEET,
  RECORD.INDEX,
  RECORD.DBCELL,
  RECORD.SST,
  RECORD.CONTINUE,
  ...SINGLE_CELL_RECORDS,
  RECORD.MULRK,
  RECORD.MULBLANK,
]);

interface BiffRecord {
  id: number;
  offset: number;
  payload: Buffer;
  raw: Buffer;
}

interface BoundSheet {
  index: number;
  name: string;
  state: ExportPlanSheet["state"];
  type: number;
  offset: number;
  record: BiffRecord;
}

interface CellRecord {
  row: number;
  column: number;
  xf: number;
  kind: "blank" | "value";
  record: BiffRecord;
}

interface CfbEntry {
  content?: Uint8Array;
  size?: number;
}

interface CfbContainer {
  FullPaths: string[];
  FileIndex: CfbEntry[];
}

interface BiffContext {
  cfb: CfbContainer;
  workbookEntry: CfbEntry;
  stream: Buffer;
  records: BiffRecord[];
  sheets: BoundSheet[];
}

export interface MinimalXlsTemplateInspection {
  sheetName: string;
  sheets: ExportPlanSheet[];
  existingRows: number[];
  existingCells: string[];
  formulaLocations: string[];
  compatibilitySummary: TemplateFeatureSummary;
}

const assertOle2Biff8 = (bytes: Buffer): void => {
  if (bytes.subarray(0, 8).toString("hex") !== "d0cf11e0a1b11ae1") {
    throw new Error("模板不是有效的 OLE2/BIFF8 .xls 文件");
  }
};

const parseRecords = (buffer: Buffer): BiffRecord[] => {
  const records: BiffRecord[] = [];
  let offset = 0;
  while (offset + 4 <= buffer.length) {
    const id = buffer.readUInt16LE(offset);
    const length = buffer.readUInt16LE(offset + 2);
    const end = offset + 4 + length;
    if (end > buffer.length) throw new Error(`BIFF 记录在字节 ${offset} 处损坏`);
    records.push({
      id,
      offset,
      payload: buffer.subarray(offset + 4, end),
      raw: buffer.subarray(offset, end),
    });
    offset = end;
  }
  if (offset !== buffer.length) throw new Error("BIFF 工作簿流包含无法识别的尾部数据");
  return records;
};

const decodeUnicodeString = (buffer: Buffer, offset: number): string => {
  if (offset + 3 > buffer.length) return "";
  const characterCount = buffer.readUInt16LE(offset);
  const flags = buffer.readUInt8(offset + 2);
  let cursor = offset + 3;
  if (flags & 0x08) cursor += 2;
  if (flags & 0x04) cursor += 4;
  const isWide = Boolean(flags & 0x01);
  const byteLength = characterCount * (isWide ? 2 : 1);
  if (cursor + byteLength > buffer.length) return "";
  return buffer.subarray(cursor, cursor + byteLength).toString(isWide ? "utf16le" : "latin1");
};

const decodeBoundSheetName = (payload: Buffer): string => {
  if (payload.length < 8) return "";
  const characterCount = payload.readUInt8(6);
  const isWide = Boolean(payload.readUInt8(7) & 0x01);
  const byteLength = characterCount * (isWide ? 2 : 1);
  if (8 + byteLength > payload.length) return "";
  return payload.subarray(8, 8 + byteLength).toString(isWide ? "utf16le" : "latin1");
};

const readBoundSheets = (records: BiffRecord[]): BoundSheet[] => (
  records
    .filter(({ id }) => id === RECORD.BOUNDSHEET)
    .map((record, index) => {
      if (record.payload.length < 8) throw new Error("模板工作表目录记录损坏");
      const visibility = record.payload.readUInt8(4);
      const state = visibility === 1 ? "hidden" : visibility === 2 ? "veryHidden" : "visible";
      return {
        index,
        name: decodeBoundSheetName(record.payload),
        state,
        type: record.payload.readUInt8(5),
        offset: record.payload.readUInt32LE(0),
        record,
      };
    })
);

const loadContext = (bytes: Buffer): BiffContext => {
  assertOle2Biff8(bytes);
  const cfb = XLSX.CFB.read(bytes, { type: "buffer" }) as unknown as CfbContainer;
  const workbookEntry = (
    XLSX.CFB.find(cfb as never, "Workbook") || XLSX.CFB.find(cfb as never, "Book")
  ) as CfbEntry | null;
  if (!workbookEntry?.content) throw new Error("模板缺少 BIFF Workbook 流");
  const stream = Buffer.from(workbookEntry.content);
  const records = parseRecords(stream);
  const firstBof = records.find(({ id }) => id === RECORD.BOF);
  if (!firstBof || firstBof.payload.readUInt16LE(0) !== 0x0600) {
    throw new Error("仅支持 BIFF8 .xls 模板");
  }
  return {
    cfb,
    workbookEntry,
    stream,
    records,
    sheets: readBoundSheets(records),
  };
};

const sheetRange = (
  context: BiffContext,
  sheetIndex: number,
): { sheet: BoundSheet; start: number; end: number } => {
  const sheet = context.sheets[sheetIndex];
  if (!sheet) throw new Error(`模板工作表 ${sheetIndex + 1} 不存在`);
  if (sheet.type !== 0) throw new Error(`目标“${sheet.name}”不是普通工作表`);
  const laterOffsets = context.sheets
    .map(({ offset }) => offset)
    .filter((offset) => offset > sheet.offset);
  return {
    sheet,
    start: sheet.offset,
    end: laterOffsets.length > 0 ? Math.min(...laterOffsets) : context.stream.length,
  };
};

const getSingleCell = (record: BiffRecord): CellRecord | undefined => {
  if (!SINGLE_CELL_RECORDS.has(record.id) || record.payload.length < 6) return undefined;
  return {
    row: record.payload.readUInt16LE(0),
    column: record.payload.readUInt16LE(2),
    xf: record.payload.readUInt16LE(4),
    kind: record.id === RECORD.BLANK ? "blank" : "value",
    record,
  };
};

const expandMultiBlank = (record: BiffRecord): CellRecord[] => {
  if (record.id !== RECORD.MULBLANK || record.payload.length < 8) return [];
  const row = record.payload.readUInt16LE(0);
  const firstColumn = record.payload.readUInt16LE(2);
  const lastColumn = record.payload.readUInt16LE(record.payload.length - 2);
  return Array.from({ length: lastColumn - firstColumn + 1 }, (_, index) => ({
    row,
    column: firstColumn + index,
    xf: record.payload.readUInt16LE(4 + index * 2),
    kind: "blank" as const,
    record,
  }));
};

interface MultiRkCell {
  row: number;
  column: number;
  xf: number;
  rk: Buffer;
}

const expandMultiRk = (record: BiffRecord): MultiRkCell[] => {
  if (record.id !== RECORD.MULRK || record.payload.length < 12) return [];
  const row = record.payload.readUInt16LE(0);
  const firstColumn = record.payload.readUInt16LE(2);
  const lastColumn = record.payload.readUInt16LE(record.payload.length - 2);
  return Array.from({ length: lastColumn - firstColumn + 1 }, (_, index) => {
    const base = 4 + index * 6;
    return {
      row,
      column: firstColumn + index,
      xf: record.payload.readUInt16LE(base),
      rk: record.payload.subarray(base + 2, base + 6),
    };
  });
};

const collectCellRecords = (
  context: BiffContext,
  sheetIndex: number,
): CellRecord[] => {
  const { start, end } = sheetRange(context, sheetIndex);
  return context.records.flatMap((record) => {
    if (record.offset < start || record.offset >= end) return [];
    const single = getSingleCell(record);
    if (single) return [single];
    if (record.id === RECORD.MULBLANK) return expandMultiBlank(record);
    if (record.id === RECORD.MULRK && record.payload.length >= 12) {
      const row = record.payload.readUInt16LE(0);
      const firstColumn = record.payload.readUInt16LE(2);
      const lastColumn = record.payload.readUInt16LE(record.payload.length - 2);
      return Array.from({ length: lastColumn - firstColumn + 1 }, (_, index) => ({
        row,
        column: firstColumn + index,
        xf: record.payload.readUInt16LE(4 + index * 6),
        kind: "value" as const,
        record,
      }));
    }
    return [];
  });
};

const columnName = (column: number): string => XLSX.utils.encode_col(column - 1);
const cellAddress = (row: number, column: number): string => (
  XLSX.utils.encode_cell({ r: row, c: column })
);

const readCustomFormats = (records: BiffRecord[]): Map<number, string> => {
  const formats = new Map<number, string>();
  records.forEach((record) => {
    if (record.id !== RECORD.FORMAT || record.payload.length < 5) return;
    const formatId = record.payload.readUInt16LE(0);
    const value = decodeUnicodeString(record.payload, 2);
    if (value) formats.set(formatId, value);
  });
  return formats;
};

const readXfFormats = (records: BiffRecord[]): number[] => (
  records
    .filter(({ id }) => id === RECORD.XF)
    .map(({ payload }) => payload.length >= 4 ? payload.readUInt16LE(2) : 0)
);

const formatForXf = (
  xf: number,
  xfFormats: number[],
  customFormats: Map<number, string>,
): { code: string; kind: ReturnType<typeof classifyNumberFormat> } => {
  const formatId = xfFormats[xf] ?? 0;
  const code = customFormats.get(formatId) ?? BUILTIN_NUMBER_FORMATS[formatId] ?? "";
  return {
    code,
    kind: code ? classifyNumberFormat(code) : "unknown",
  };
};

const collectFormulaLocations = (workbook: XLSX.WorkBook): string[] => (
  workbook.SheetNames.flatMap((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    if (!worksheet?.["!ref"]) return [];
    const range = XLSX.utils.decode_range(worksheet["!ref"]);
    const locations: string[] = [];
    for (let row = range.s.r; row <= range.e.r; row += 1) {
      for (let column = range.s.c; column <= range.e.c; column += 1) {
        const address = cellAddress(row, column);
        if (worksheet[address]?.f) locations.push(`${sheetName}!${address}`);
      }
    }
    return locations;
  })
);

const hasEnabledProtection = (
  records: BiffRecord[],
  start: number,
  end: number,
): boolean => records.some((record) => (
  record.offset >= start
  && record.offset < end
  && record.id === RECORD.PROTECT
  && record.payload.length >= 2
  && record.payload.readUInt16LE(0) !== 0
));

const countRecords = (
  records: BiffRecord[],
  id: number,
): number => records.filter((record) => record.id === id).length;

const collectCompatibility = (
  context: BiffContext,
  workbook: XLSX.WorkBook,
  sheetIndex: number,
): TemplateFeatureSummary => {
  const { start, end } = sheetRange(context, sheetIndex);
  const paths = context.cfb.FullPaths.map((entry) => entry.toLowerCase());
  const targetSheetProtected = hasEnabledProtection(context.records, start, end);
  const firstSheetOffset = Math.min(...context.sheets.map(({ offset }) => offset));
  const globalRecords = context.records.filter(({ offset }) => offset < firstSheetOffset);
  const formulaLocations = collectFormulaLocations(workbook);

  return {
    formulaCount: formulaLocations.length,
    mergeCount: workbook.SheetNames.reduce(
      (total, name) => total + (workbook.Sheets[name]["!merges"]?.length ?? 0),
      0,
    ),
    dataValidationCount: countRecords(context.records, RECORD.DV),
    conditionalFormattingCount: countRecords(context.records, RECORD.CONDFMT),
    tableCount: 0,
    chartCount: context.sheets.filter(({ type }) => type === 2).length,
    imageCount: paths.filter((entry) => entry.includes("msofbt") || entry.includes("pictures")).length,
    externalLinkCount: 0,
    pivotTableCount: paths.filter((entry) => entry.includes("pivot")).length,
    embeddedObjectCount: paths.filter((entry) => entry.includes("objectpool")).length,
    hiddenSheetCount: context.sheets.filter(({ state }) => state !== "visible").length,
    protectedSheetCount: context.sheets.filter((_, index) => {
      const range = sheetRange(context, index);
      return hasEnabledProtection(context.records, range.start, range.end);
    }).length,
    targetSheetProtected,
    hasWorkbookProtection: globalRecords.some((record) => (
      [RECORD.PROTECT, RECORD.WINDOWPROTECT].includes(record.id as 0x0012 | 0x0019)
      && record.payload.length >= 2
      && record.payload.readUInt16LE(0) !== 0
    )),
    hasDigitalSignature: paths.some((entry) => entry.includes("digitalsignature")),
    hasMacros: paths.some((entry) => (
      entry.includes("_vba_project_cur") || entry.endsWith("/vba") || entry.endsWith("/project")
    )),
    activeXControlCount: paths.filter((entry) => entry.includes("activex")).length,
  };
};

const readWorkbook = (bytes: Buffer): XLSX.WorkBook => XLSX.read(bytes, {
  type: "buffer",
  raw: true,
  cellFormula: true,
  cellNF: true,
  cellStyles: true,
  sheetStubs: true,
});

export async function inspectMinimalXlsTemplate(
  templatePath: string,
  sheetIndex: number,
  templateBuffer?: Buffer,
): Promise<MinimalXlsTemplateInspection> {
  if (path.extname(templatePath).toLowerCase() !== ".xls") {
    throw new Error("BIFF8 检查仅支持 .xls 模板");
  }
  const bytes = templateBuffer ?? await fs.promises.readFile(templatePath);
  const context = loadContext(bytes);
  const workbook = readWorkbook(bytes);
  const { sheet, start, end } = sheetRange(context, sheetIndex);
  const cells = collectCellRecords(context, sheetIndex);
  const rows = context.records
    .filter((record) => record.offset >= start && record.offset < end && record.id === RECORD.ROW)
    .map(({ payload }) => payload.readUInt16LE(0) + 1);

  return {
    sheetName: sheet.name,
    sheets: context.sheets.map(({ name, state }) => ({ name, state })),
    existingRows: [...new Set(rows)].sort((left, right) => left - right),
    existingCells: cells.map(({ row, column }) => cellAddress(row, column)),
    formulaLocations: collectFormulaLocations(workbook),
    compatibilitySummary: collectCompatibility(context, workbook, sheetIndex),
  };
}

export async function inspectMinimalXlsWriteTypes(
  templatePath: string,
  sheetIndex: number,
  writes: MinimalCellWrite[],
  templateBuffer?: Buffer,
): Promise<MinimalWriteTypeDecision[]> {
  if (path.extname(templatePath).toLowerCase() !== ".xls") return [];
  const bytes = templateBuffer ?? await fs.promises.readFile(templatePath);
  const context = loadContext(bytes);
  sheetRange(context, sheetIndex);
  const cells = collectCellRecords(context, sheetIndex);
  const cellMap = new Map(cells.map((cell) => [cellAddress(cell.row, cell.column), cell]));
  const xfFormats = readXfFormats(context.records);
  const customFormats = readCustomFormats(context.records);

  return writes.map((write) => {
    const address = `${columnName(write.column)}${write.row}`;
    const cell = cellMap.get(address);
    const format = cell
      ? formatForXf(cell.xf, xfFormats, customFormats)
      : { code: "", kind: "unknown" as const };
    return decideWriteType(address, write.value, write.forceText, {
      ...format,
      source: cell ? "cell" : "default",
    });
  });
}

const makeRecord = (id: number, payload: Buffer): Buffer => {
  const header = Buffer.alloc(4);
  header.writeUInt16LE(id, 0);
  header.writeUInt16LE(payload.length, 2);
  return Buffer.concat([header, payload]);
};

const makeBlank = (row: number, column: number, xf: number): Buffer => {
  const payload = Buffer.alloc(6);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  return makeRecord(RECORD.BLANK, payload);
};

const makeNumber = (
  row: number,
  column: number,
  xf: number,
  value: number,
): Buffer => {
  const payload = Buffer.alloc(14);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  payload.writeDoubleLE(value, 6);
  return makeRecord(RECORD.NUMBER, payload);
};

const makeLabel = (
  row: number,
  column: number,
  xf: number,
  value: string,
): Buffer => {
  if (value.length > 32767) throw new Error(`目标单元格 ${cellAddress(row, column)} 文本过长`);
  const compressed = [...value].every((character) => character.codePointAt(0)! <= 0xff);
  const characters = Buffer.from(value, compressed ? "latin1" : "utf16le");
  const payload = Buffer.alloc(9 + characters.length);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  payload.writeUInt16LE(value.length, 6);
  payload.writeUInt8(compressed ? 0 : 1, 8);
  characters.copy(payload, 9);
  return makeRecord(RECORD.LABEL, payload);
};

const makeRk = (row: number, column: number, xf: number, rk: Buffer): Buffer => {
  const payload = Buffer.alloc(10);
  payload.writeUInt16LE(row, 0);
  payload.writeUInt16LE(column, 2);
  payload.writeUInt16LE(xf, 4);
  rk.copy(payload, 6);
  return makeRecord(RECORD.RK, payload);
};

const makeRowRecord = (sourcePayload: Buffer, row: number): Buffer => {
  const payload = sourcePayload.length >= 16 ? Buffer.from(sourcePayload) : Buffer.alloc(16);
  if (sourcePayload.length < 16) payload.writeUInt16LE(0x00ff, 6);
  payload.writeUInt16LE(row, 0);
  return makeRecord(RECORD.ROW, payload);
};

const makeDimensionRecord = (
  sourcePayload: Buffer,
  lastRowIndex: number,
): Buffer => {
  const payload = sourcePayload.length >= 8 ? Buffer.from(sourcePayload) : Buffer.alloc(8);
  payload.writeUInt16LE(Math.max(payload.readUInt16LE(2), lastRowIndex + 1), 2);
  return makeRecord(RECORD.DIMENSION, payload);
};

const structuralFingerprint = (records: BiffRecord[]): string => {
  const hash = createHash("sha256");
  records.forEach((record) => {
    if (!STRUCTURE_IGNORED_RECORDS.has(record.id)) hash.update(record.raw);
  });
  return hash.digest("hex");
};

const snapshotNonTargetCells = (
  workbook: XLSX.WorkBook,
  targetSheetIndex: number,
  targets: Set<string>,
): string[] => workbook.SheetNames.flatMap((sheetName, sheetIndex) => {
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet?.["!ref"]) return [];
  const range = XLSX.utils.decode_range(worksheet["!ref"]);
  const snapshots: string[] = [];
  for (let row = range.s.r; row <= range.e.r; row += 1) {
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      const address = cellAddress(row, column);
      if (sheetIndex === targetSheetIndex && targets.has(address)) continue;
      const cell = worksheet[address];
      if (!cell || (cell.v === undefined && !cell.f)) continue;
      snapshots.push(JSON.stringify([
        sheetName,
        address,
        cell.t ?? "",
        cell.v ?? "",
        cell.f ?? "",
        cell.z ?? "",
      ]));
    }
  }
  return snapshots;
});

const snapshotNonTargetCellRecords = (
  context: BiffContext,
  sheetIndex: number,
  targets: Set<string>,
): string[] => collectCellRecords(context, sheetIndex)
  .filter(({ row, column }) => !targets.has(cellAddress(row, column)))
  .map(({ row, column, xf, kind }) => `${cellAddress(row, column)}:${kind}:${xf}`);

const snapshotOtherOleStreams = (context: BiffContext): string[] => (
  context.cfb.FullPaths.flatMap((entryPath, index) => {
    const normalized = entryPath.replace(/\\/g, "/").toLowerCase();
    if (normalized === "/" || normalized === "root entry/") return [];
    if (normalized.endsWith("/workbook") || normalized.endsWith("/book")) return [];
    const content = context.cfb.FileIndex[index]?.content;
    const digest = content
      ? createHash("sha256").update(content).digest("hex")
      : "";
    return [`${entryPath}:${digest}`];
  })
);

const assertEqual = (left: unknown, right: unknown, message: string): void => {
  if (JSON.stringify(left) !== JSON.stringify(right)) throw new Error(message);
};

type CharRange = { buffer: Buffer; start: number; end: number };

const createSstCursor = (segments: Buffer[], startOffset: number) => {
  let segmentIndex = 0;
  let position = startOffset;

  const readBytes = (length: number): Buffer | null => {
    const parts: Buffer[] = [];
    let remaining = length;
    while (remaining > 0) {
      const buffer = segments[segmentIndex];
      if (!buffer) return null;
      const available = buffer.length - position;
      if (available <= 0) {
        segmentIndex += 1;
        position = 0;
        continue;
      }
      const take = Math.min(available, remaining);
      parts.push(buffer.subarray(position, position + take));
      position += take;
      remaining -= take;
    }
    return Buffer.concat(parts);
  };

  const readCharacters = (byteLength: number, expectedWidth: 1 | 2): CharRange[] | null => {
    const ranges: CharRange[] = [];
    let remaining = byteLength;
    while (remaining > 0) {
      const buffer = segments[segmentIndex];
      if (!buffer) return null;
      const available = buffer.length - position;
      if (available <= 0) {
        segmentIndex += 1;
        if (!segments[segmentIndex]) return null;
        const option = segments[segmentIndex][0];
        if ((option === 1 ? 2 : 1) !== expectedWidth) return null;
        position = 1;
        continue;
      }
      const take = Math.min(available, remaining);
      ranges.push({ buffer, start: position, end: position + take });
      position += take;
      remaining -= take;
    }
    return ranges;
  };

  const skipBytes = (length: number): boolean => {
    let remaining = length;
    while (remaining > 0) {
      const buffer = segments[segmentIndex];
      if (!buffer) return false;
      const available = buffer.length - position;
      if (available <= 0) {
        segmentIndex += 1;
        position = 0;
        continue;
      }
      const take = Math.min(available, remaining);
      position += take;
      remaining -= take;
    }
    return true;
  };

  const readString = (): CharRange[] | null => {
    const header = readBytes(3);
    if (!header) return null;
    const characterCount = header.readUInt16LE(0);
    const flags = header.readUInt8(2);
    let richRuns = 0;
    let extendedSize = 0;
    if (flags & 0x08) {
      const runs = readBytes(2);
      if (!runs) return null;
      richRuns = runs.readUInt16LE(0);
    }
    if (flags & 0x04) {
      const extended = readBytes(4);
      if (!extended) return null;
      extendedSize = extended.readUInt32LE(0);
    }
    const width: 1 | 2 = flags & 0x01 ? 2 : 1;
    const ranges = readCharacters(characterCount * width, width);
    if (!ranges) return null;
    if (richRuns > 0 && !skipBytes(richRuns * 4)) return null;
    if (extendedSize > 0 && !skipBytes(extendedSize)) return null;
    return ranges;
  };

  return { readString };
};

const scrubUnreferencedSstStrings = (stream: Buffer): number => {
  const records = parseRecords(stream);
  const used = new Set<number>();
  for (const record of records) {
    if (record.id === RECORD.LABELSST && record.payload.length >= 10) {
      used.add(record.payload.readUInt32LE(6));
    }
  }

  let scrubbed = 0;
  for (let index = 0; index < records.length; index += 1) {
    if (records[index].id !== RECORD.SST || records[index].payload.length < 8) continue;
    const segments: Buffer[] = [records[index].payload];
    let cursorIndex = index + 1;
    while (records[cursorIndex]?.id === RECORD.CONTINUE) {
      segments.push(records[cursorIndex].payload);
      cursorIndex += 1;
    }
    const uniqueCount = records[index].payload.readUInt32LE(4);
    const cursor = createSstCursor(segments, 8);
    for (let entry = 0; entry < uniqueCount; entry += 1) {
      const ranges = cursor.readString();
      if (!ranges) break;
      if (used.has(entry)) continue;
      for (const range of ranges) range.buffer.fill(0, range.start, range.end);
      scrubbed += 1;
    }
    index = cursorIndex - 1;
  }
  return scrubbed;
};

export async function exportMinimalXls(
  templatePath: string,
  outputPath: string,
  sheetIndex: number,
  writes: MinimalCellWrite[],
  templateBuffer?: Buffer,
  allowOverwrite: string[] = [],
  allowAppendRows = false,
): Promise<ExportVerificationReport> {
  if (path.extname(templatePath).toLowerCase() !== ".xls") {
    throw new Error("BIFF8 最小修改导出仅支持 .xls 模板");
  }
  if (path.extname(outputPath).toLowerCase() !== ".xls") {
    throw new Error("输出文件必须保持 .xls 格式");
  }
  if (writes.length === 0) throw new Error("没有可写入的数据");

  const originalBytes = templateBuffer ?? await fs.promises.readFile(templatePath);
  const context = loadContext(originalBytes);
  const originalWorkbook = readWorkbook(originalBytes);
  const { start, end } = sheetRange(context, sheetIndex);
  const compatibility = collectCompatibility(context, originalWorkbook, sheetIndex);
  if (compatibility.hasDigitalSignature) throw new Error("模板包含数字签名，已停止导出");
  if (compatibility.hasMacros || compatibility.activeXControlCount > 0) {
    throw new Error("模板包含宏或 ActiveX 组件，已停止导出");
  }
  if (compatibility.targetSheetProtected) throw new Error("目标工作表已启用保护，已停止导出");
  if (compatibility.formulaCount > 0) {
    throw new Error(".xls 模板包含公式，当前无法可靠设置重算状态，已停止导出");
  }

  const targets = new Map<string, MinimalCellWrite>();
  writes.forEach((write) => {
    const address = `${columnName(write.column)}${write.row}`;
    if (targets.has(address)) throw new Error(`目标单元格 ${address} 被重复映射`);
    targets.set(address, write);
  });
  const cells = collectCellRecords(context, sheetIndex);
  const cellMap = new Map(cells.map((cell) => [cellAddress(cell.row, cell.column), cell]));
  const rowRecordRows = new Set(
    context.records
      .filter((record) => (
        record.offset >= start
        && record.offset < end
        && record.id === RECORD.ROW
        && record.payload.length >= 2
      ))
      .map((record) => record.payload.readUInt16LE(0)),
  );
  const existingRows = new Set([...cells.map((cell) => cell.row), ...rowRecordRows]);
  const lastExistingRow = Math.max(-1, ...existingRows);
  const overwriteSet = new Set(allowOverwrite.map((address) => address.toUpperCase()));
  const missingCells: Array<{ address: string; row: number; column: number }> = [];
  const appendCells: Array<{ address: string; row: number; column: number }> = [];
  const appendedRowIndexes = new Set<number>();
  targets.forEach((_write, address) => {
    const cell = cellMap.get(address);
    if (!cell) {
      const { r, c } = XLSX.utils.decode_cell(address);
      if (!existingRows.has(r)) {
        if (!allowAppendRows || r <= lastExistingRow) {
          throw new Error(`模板未预留目标行 ${address}，已停止导出`);
        }
        appendedRowIndexes.add(r);
        appendCells.push({ address, row: r, column: c });
        return;
      }
      missingCells.push({ address, row: r, column: c });
      return;
    }
    if (cell.kind !== "blank" && !overwriteSet.has(address.toUpperCase())) {
      throw new Error(`目标单元格 ${address} 已有内容，已停止导出`);
    }
  });
  missingCells.sort((left, right) => left.row - right.row || left.column - right.column);
  appendCells.sort((left, right) => left.row - right.row || left.column - right.column);

  const decisions = await inspectMinimalXlsWriteTypes(
    templatePath,
    sheetIndex,
    writes,
    originalBytes,
  );
  const decisionMap = new Map(decisions.map((decision) => [decision.address, decision]));

  const xfForNewCell = (row: number, column: number): number => {
    const sameColumn = cells
      .filter((cell) => cell.column === column && cell.row < row)
      .sort((left, right) => right.row - left.row)[0];
    if (sameColumn) return sameColumn.xf;
    const sameRow = cells
      .filter((cell) => cell.row === row)
      .sort((left, right) => left.column - right.column)[0];
    if (sameRow) return sameRow.xf;
    const anyInColumn = cells
      .filter((cell) => cell.column === column)
      .sort((left, right) => left.row - right.row)[0];
    return anyInColumn ? anyInColumn.xf : 15;
  };

  const recordFirstCell = (record: BiffRecord): { row: number; column: number } | undefined => {
    const single = getSingleCell(record);
    if (single) return { row: single.row, column: single.column };
    if ((record.id === RECORD.MULBLANK || record.id === RECORD.MULRK) && record.payload.length >= 8) {
      return { row: record.payload.readUInt16LE(0), column: record.payload.readUInt16LE(2) };
    }
    return undefined;
  };

  const decisionForNewCell = (row: number, column: number): MinimalWriteTypeDecision => {
    const address = cellAddress(row, column);
    const write = targets.get(address);
    const ref = cells
      .filter((cell) => cell.column === column && cell.row < row)
      .sort((left, right) => right.row - left.row)[0];
    const refDecision = ref ? decisionMap.get(cellAddress(ref.row, ref.column)) : undefined;
    if (refDecision && refDecision.writeAs === "number" && write) {
      const ownValue = Number(write.value.trim());
      if (!Number.isNaN(ownValue)) return { ...refDecision, address, numberValue: String(ownValue) };
    }
    if (refDecision && write) return { ...refDecision, address, numberValue: undefined };
    const numeric = !!write && !write.forceText && /^-?\d+(\.\d+)?$/.test(write.value.trim());
    return {
      address,
      writeAs: numeric ? "number" : "text",
      numberValue: numeric ? Number(write?.value.trim()) : undefined,
    } as MinimalWriteTypeDecision;
  };

  const replacementFor = (row: number, column: number, xf: number, isNew = false): Buffer => {
    const address = cellAddress(row, column);
    const write = targets.get(address);
    if (!write) return makeBlank(row, column, xf);
    const decision = isNew ? decisionForNewCell(row, column) : decisionMap.get(address);
    if (!decision || write.value === "") return makeBlank(row, column, xf);
    if (decision.writeAs === "number" && decision.numberValue !== undefined) {
      return makeNumber(row, column, xf, Number(decision.numberValue));
    }
    return makeLabel(row, column, xf, write.value);
  };

  const outputRecords: Buffer[] = [];
  let missingIndex = 0;
  const pushMissingCell = (item: { row: number; column: number }) => {
    outputRecords.push(replacementFor(item.row, item.column, xfForNewCell(item.row, item.column), true));
  };
  const flushMissingBefore = (row: number, column: number) => {
    while (missingIndex < missingCells.length) {
      const item = missingCells[missingIndex];
      if (item.row > row || (item.row === row && item.column >= column)) break;
      pushMissingCell(item);
      missingIndex += 1;
    }
  };
  const flushAllMissing = () => {
    while (missingIndex < missingCells.length) {
      pushMissingCell(missingCells[missingIndex]);
      missingIndex += 1;
    }
  };

  const lastAppendedRow = Math.max(lastExistingRow, ...appendedRowIndexes);
  const rowRecordPayloadFor = (row: number): Buffer => {
    const source = context.records
      .filter((record) => (
        record.offset >= start
        && record.offset < end
        && record.id === RECORD.ROW
        && record.payload.length >= 2
        && record.payload.readUInt16LE(0) < row
      ))
      .sort((left, right) => (
        right.payload.readUInt16LE(0) - left.payload.readUInt16LE(0)
      ))[0];
    return source?.payload ?? Buffer.alloc(16);
  };
  const buildAppendRecords = (): Buffer[] => {
    const records: Buffer[] = [];
    [...appendedRowIndexes]
      .sort((left, right) => left - right)
      .forEach((row) => {
        records.push(makeRowRecord(rowRecordPayloadFor(row), row));
        appendCells
          .filter((cell) => cell.row === row)
          .forEach((cell) => {
            records.push(replacementFor(row, cell.column, xfForNewCell(row, cell.column), true));
          });
      });
    return records;
  };

  let appendBlockInserted = false;
  for (const record of context.records) {
    const inTargetSheet = record.offset >= start && record.offset < end;
    if (inTargetSheet) {
      const first = recordFirstCell(record);
      if (first) flushMissingBefore(first.row, first.column);
    } else if (record.offset >= end) {
      flushAllMissing();
    }
    if (inTargetSheet && record.id === RECORD.EOF && !appendBlockInserted) {
      flushAllMissing();
      if (appendCells.length > 0) outputRecords.push(...buildAppendRecords());
      appendBlockInserted = true;
    }
    if (inTargetSheet && appendedRowIndexes.size > 0 && record.id === RECORD.DIMENSION) {
      outputRecords.push(makeDimensionRecord(record.payload, lastAppendedRow));
      continue;
    }
    if (inTargetSheet && [RECORD.INDEX, RECORD.DBCELL].includes(record.id as 0x020b | 0x00d7)) {
      continue;
    }
    if (inTargetSheet && SINGLE_CELL_RECORDS.has(record.id)) {
      const cell = getSingleCell(record);
      if (cell && targets.has(cellAddress(cell.row, cell.column))) {
        outputRecords.push(replacementFor(cell.row, cell.column, cell.xf));
        continue;
      }
    }
    if (inTargetSheet && record.id === RECORD.MULRK) {
      const expanded = expandMultiRk(record);
      if (expanded.some((cell) => targets.has(cellAddress(cell.row, cell.column)))) {
        expanded.forEach((cell) => {
          outputRecords.push(
            targets.has(cellAddress(cell.row, cell.column))
              ? replacementFor(cell.row, cell.column, cell.xf)
              : makeRk(cell.row, cell.column, cell.xf, cell.rk),
          );
        });
        continue;
      }
    }
    if (inTargetSheet && record.id === RECORD.MULBLANK) {
      const expanded = expandMultiBlank(record);
      if (expanded.some(({ row, column }) => targets.has(cellAddress(row, column)))) {
        expanded.forEach(({ row, column, xf }) => {
          outputRecords.push(replacementFor(row, column, xf));
        });
        continue;
      }
    }
    outputRecords.push(Buffer.from(record.raw));
  }
  flushAllMissing();

  let outputStream = Buffer.concat(outputRecords);
  const delta = outputStream.length - context.stream.length;
  if (delta !== 0) {
    const reparsed = parseRecords(outputStream);
    outputStream = Buffer.concat(reparsed.map((record) => {
      if (record.id !== RECORD.BOUNDSHEET || record.payload.length < 4) return record.raw;
      const oldOffset = record.payload.readUInt32LE(0);
      if (oldOffset <= start) return record.raw;
      const payload = Buffer.from(record.payload);
      payload.writeUInt32LE(oldOffset + delta, 0);
      return makeRecord(record.id, payload);
    }));
  }
  scrubUnreferencedSstStrings(outputStream);

  context.workbookEntry.content = outputStream;
  context.workbookEntry.size = outputStream.length;
  const outputBytes = Buffer.from(XLSX.CFB.write(context.cfb as never, { type: "buffer" }));
  const outputContext = loadContext(outputBytes);
  const outputWorkbook = readWorkbook(outputBytes);
  const targetAddresses = new Set(targets.keys());

  assertEqual(
    outputWorkbook.SheetNames,
    originalWorkbook.SheetNames,
    "导出后工作表列表发生变化，已停止保存",
  );
  assertEqual(
    originalWorkbook.SheetNames.map((name) => (
      (originalWorkbook.Sheets[name]["!merges"] ?? []).map(XLSX.utils.encode_range)
    )),
    outputWorkbook.SheetNames.map((name) => (
      (outputWorkbook.Sheets[name]["!merges"] ?? []).map(XLSX.utils.encode_range)
    )),
    "导出后合并区域发生变化，已停止保存",
  );
  assertEqual(
    snapshotNonTargetCells(originalWorkbook, sheetIndex, targetAddresses),
    snapshotNonTargetCells(outputWorkbook, sheetIndex, targetAddresses),
    "导出后非目标单元格发生变化，已停止保存",
  );
  assertEqual(
    snapshotNonTargetCellRecords(context, sheetIndex, targetAddresses),
    snapshotNonTargetCellRecords(outputContext, sheetIndex, targetAddresses),
    "导出后非目标单元格记录或样式发生变化，已停止保存",
  );
  assertEqual(
    snapshotOtherOleStreams(context),
    snapshotOtherOleStreams(outputContext),
    "导出后工作簿外部 OLE2 组件发生变化，已停止保存",
  );
  if (missingCells.length === 0
    && appendedRowIndexes.size === 0
    && structuralFingerprint(context.records) !== structuralFingerprint(outputContext.records)) {
    throw new Error("导出后 BIFF 工作簿结构发生预期外变化，已停止保存");
  }
  const createdCells = [...missingCells, ...appendCells];
  if (createdCells.length > 0) {
    const outputAddresses = new Set(
      collectCellRecords(outputContext, sheetIndex).map((cell) => cellAddress(cell.row, cell.column)),
    );
    createdCells.forEach((item) => {
      if (!outputAddresses.has(item.address)) {
        throw new Error(`导出后未能创建目标单元格 ${item.address}，已停止保存`);
      }
    });
  }

  const newAddresses = new Set(createdCells.map((item) => item.address));
  const outputSheet = outputWorkbook.Sheets[outputWorkbook.SheetNames[sheetIndex]];
  writes.forEach((write) => {
    const address = `${columnName(write.column)}${write.row}`;
    const decision = newAddresses.has(address)
      ? decisionForNewCell(write.row - 1, write.column - 1)
      : decisionMap.get(address);
    const actual = outputSheet[address]?.v ?? "";
    const expected = decision?.writeAs === "number" && decision.numberValue !== undefined
      ? Number(decision.numberValue)
      : write.value;
    if (actual !== expected) {
      throw new Error(`导出后目标单元格 ${address} 的值核对失败，已停止保存`);
    }
  });

  await fs.promises.writeFile(outputPath, outputBytes);
  return {
    modifiedCellCount: writes.length,
    verifiedFormulaCount: 0,
    preservedSheetCount: Math.max(0, context.sheets.length - 1),
    verifiedComponentCount: context.cfb.FullPaths.length,
    recalculationRequired: false,
  };
}
