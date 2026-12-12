import * as fs from "fs";
import * as path from "path";
import { createHash } from "node:crypto";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import type {
  ExportPlan,
  ExportPlanColumnFormat,
  ExportPlanIssue,
  ExportPlanResponse,
  ExportPlanSheet,
  TemplateFeatureSummary,
} from "../../shared/exportPlan";
import type {
  SharedMappingNode,
  SharedSlotConfig,
} from "../../shared/transform";
import {
  inspectMinimalXlsxTemplate,
  inspectMinimalXlsxWriteTypes,
} from "./minimalXlsxExporter";
import type {
  MinimalCellWrite,
  MinimalWriteTypeDecision,
} from "./minimalXlsxExporter";
import {
  inspectMinimalXlsTemplate,
  inspectMinimalXlsWriteTypes,
} from "./minimalXlsExporter";
import { selectSourceRows } from "../../shared/sourceRowSelection";
import { aggregateValues, applyPipeline } from "../../shared/transform";

export interface ExportTransformRule {
  targetColId: string;
  targetName: string;
  mappings: SharedMappingNode[];
  slotConfig: SharedSlotConfig;
  forceText: boolean;
}

export interface ExportPayload {
  SourcePath: string;
  TemplatePath: string;
  SourceHeaderRows: { Start: number; End: number };
  DataRowStart: number;
  TemplateHeaderRows: { Start: number; End: number };
  TemplateDataRowStart: number;
  CurrentSheetIndex: number;
  TemplateSheetIndex: number;
  ConfirmedPlanToken?: string;
  OverwriteAuthorized?: boolean;
  TransformRules: ExportTransformRule[];
}

const isNonEmptySourceRow = (row: string[]): boolean => (
  row.some((cell) => cell != null && String(cell).trim() !== "")
);

const hasMeaningfulCellValue = (cell: ExcelJS.Cell): boolean => {
  if (cell.formula) return true;
  const value = cell.value;
  if (value === null || value === undefined) return false;
  if (typeof value === "string") return value.trim() !== "";
  return true;
};

const getMappedColumnIndexes = (rules: ExportTransformRule[]): number[] => {
  const indexes = new Set<number>();
  rules.forEach((rule) => {
    if (!rule.mappings?.length) return;
    const match = rule.targetColId.match(/^col-(\d+)$/);
    if (match) indexes.add(Number(match[1]) + 1);
  });
  return [...indexes].sort((left, right) => left - right);
};

const getColumnName = (columnIndex: number): string => {
  let value = columnIndex;
  let name = "";
  while (value > 0) {
    value -= 1;
    name = String.fromCharCode(65 + (value % 26)) + name;
    value = Math.floor(value / 26);
  }
  return name;
};

const calculateSafeCapacity = (
  writeStartRow: number,
  mappedColumnIndexes: number[],
  existingCells: Set<string>,
  occupiedCells: Set<string>,
): {
  capacity: number;
  lastSafeRow: number;
  limitingColumns: string[];
} => {
  const reservedRows = [...existingCells].flatMap((address) => {
    const match = address.match(/\d+$/);
    return match ? [Number(match[0])] : [];
  });
  const maxReservedRow = reservedRows.length > 0 ? Math.max(...reservedRows) : writeStartRow - 1;
  let row = writeStartRow;

  while (row <= maxReservedRow) {
    const rowIsSafe = mappedColumnIndexes.every((columnIndex) => {
      const address = `${getColumnName(columnIndex)}${row}`;
      return existingCells.has(address) && !occupiedCells.has(address);
    });
    if (!rowIsSafe) break;
    row += 1;
  }

  const limitingColumns = mappedColumnIndexes
    .filter((columnIndex) => {
      const address = `${getColumnName(columnIndex)}${row}`;
      return !existingCells.has(address) || occupiedCells.has(address);
    })
    .map(getColumnName);
  const capacity = row - writeStartRow;
  return {
    capacity,
    lastSafeRow: capacity > 0 ? row - 1 : writeStartRow - 1,
    limitingColumns,
  };
};

const loadTemplateWorkbook = async (
  templatePath: string,
  templateBuffer: Buffer,
): Promise<ExcelJS.Workbook> => {
  const workbook = new ExcelJS.Workbook();
  const extension = path.extname(templatePath).toLowerCase();

  if (extension === ".xlsx") {
    const excelBuffer = templateBuffer as unknown as Parameters<typeof workbook.xlsx.load>[0];
    await workbook.xlsx.load(excelBuffer);
    return workbook;
  }

  throw new Error("模板文件格式不支持，请使用 .xlsx 文件");
};

const tokenPayload = (payload: ExportPayload) => ({
  SourceHeaderRows: payload.SourceHeaderRows,
  DataRowStart: payload.DataRowStart,
  TemplateHeaderRows: payload.TemplateHeaderRows,
  TemplateDataRowStart: payload.TemplateDataRowStart,
  CurrentSheetIndex: payload.CurrentSheetIndex,
  TemplateSheetIndex: payload.TemplateSheetIndex,
  OverwriteAuthorized: payload.OverwriteAuthorized === true,
  TransformRules: payload.TransformRules,
});

export const computeExportPlanToken = (
  payload: ExportPayload,
  sourceBuffer: Buffer,
  templateBuffer: Buffer,
): string => {
  const hash = createHash("sha256");
  hash.update("smart-sheet-mate-export-plan-v1\0");
  hash.update(sourceBuffer);
  hash.update("\0");
  hash.update(templateBuffer);
  hash.update("\0");
  hash.update(JSON.stringify(tokenPayload(payload)));
  return hash.digest("hex");
};

const emptyCompatibilitySummary = (): TemplateFeatureSummary => ({
  formulaCount: 0,
  mergeCount: 0,
  dataValidationCount: 0,
  conditionalFormattingCount: 0,
  tableCount: 0,
  chartCount: 0,
  imageCount: 0,
  externalLinkCount: 0,
  pivotTableCount: 0,
  embeddedObjectCount: 0,
  hiddenSheetCount: 0,
  protectedSheetCount: 0,
  targetSheetProtected: false,
  hasWorkbookProtection: false,
  hasDigitalSignature: false,
  hasMacros: false,
  activeXControlCount: 0,
});

const collectMergeConflicts = (
  worksheet: ExcelJS.Worksheet,
  writeStartRow: number,
  writeEndRow: number,
  mappedColumnIndexes: number[],
): string[] => {
  const conflicts: string[] = [];

  worksheet.model.merges.forEach((rangeAddress) => {
    const range = XLSX.utils.decode_range(rangeAddress);
    const startRow = range.s.r + 1;
    const endRow = range.e.r + 1;
    const intersectsRows = startRow <= writeEndRow && endRow >= writeStartRow;
    const intersectsMappedColumn = mappedColumnIndexes.some((column) => (
      column >= range.s.c + 1 && column <= range.e.c + 1
    ));

    if (intersectsRows && intersectsMappedColumn) conflicts.push(rangeAddress);
  });

  return conflicts;
};

const collectOccupiedMappedCells = (
  worksheet: ExcelJS.Worksheet,
  writeStartRow: number,
  writeEndRow: number,
  mappedColumnIndexes: number[],
): string[] => {
  const locations: string[] = [];

  for (let rowIndex = writeStartRow; rowIndex <= writeEndRow; rowIndex += 1) {
    mappedColumnIndexes.forEach((columnIndex) => {
      const cell = worksheet.getCell(rowIndex, columnIndex);
      if (hasMeaningfulCellValue(cell)) locations.push(cell.address);
    });
  }

  return locations;
};

const collectUnmappedContent = (
  worksheet: ExcelJS.Worksheet,
  writeStartRow: number,
  writeEndRow: number,
  mappedColumnIndexes: number[],
  headerStartRow: number,
  headerEndRow: number,
): { formulas: string[]; staticValues: string[]; preservedSequenceValues: string[] } => {
  const mappedColumns = new Set(mappedColumnIndexes);
  const formulas: string[] = [];
  const staticValues: string[] = [];
  const preservedSequenceValues: string[] = [];
  const staticCellsByColumn = new Map<number, Array<{ address: string; value: unknown }>>();

  for (let rowIndex = writeStartRow; rowIndex <= writeEndRow; rowIndex += 1) {
    worksheet.getRow(rowIndex).eachCell({ includeEmpty: false }, (cell, columnIndex) => {
      if (!mappedColumns.has(columnIndex) && hasMeaningfulCellValue(cell)) {
        if (cell.formula) formulas.push(cell.address);
        else {
          const cells = staticCellsByColumn.get(columnIndex) ?? [];
          cells.push({ address: cell.address, value: cell.value });
          staticCellsByColumn.set(columnIndex, cells);
        }
      }
    });
  }

  staticCellsByColumn.forEach((cells, columnIndex) => {
    const headerValues = Array.from(
      { length: headerEndRow - headerStartRow + 1 },
      (_, index) => worksheet.getCell(headerStartRow + index, columnIndex).value,
    );
    if (isPreallocatedSequenceColumn(
      headerValues,
      cells.map(({ value }) => value),
      writeEndRow - writeStartRow + 1,
    )) {
      preservedSequenceValues.push(...cells.map(({ address }) => address));
      return;
    }
    staticValues.push(...cells.map(({ address }) => address));
  });

  return { formulas, staticValues, preservedSequenceValues };
};

const hasMeaningfulXlsCell = (cell: XLSX.CellObject | undefined): boolean => {
  if (!cell) return false;
  if (cell.f) return true;
  if (cell.v === null || cell.v === undefined) return false;
  return typeof cell.v !== "string" || cell.v.trim() !== "";
};

const collectXlsOccupiedMappedCells = (
  worksheet: XLSX.WorkSheet,
  writeStartRow: number,
  writeEndRow: number,
  mappedColumnIndexes: number[],
): string[] => {
  const locations: string[] = [];
  for (let row = writeStartRow; row <= writeEndRow; row += 1) {
    mappedColumnIndexes.forEach((column) => {
      const address = `${getColumnName(column)}${row}`;
      if (hasMeaningfulXlsCell(worksheet[address])) locations.push(address);
    });
  }
  return locations;
};

const collectXlsMergeConflicts = (
  worksheet: XLSX.WorkSheet,
  writeStartRow: number,
  writeEndRow: number,
  mappedColumnIndexes: number[],
): string[] => (worksheet["!merges"] ?? []).flatMap((range) => {
  const startRow = range.s.r + 1;
  const endRow = range.e.r + 1;
  const intersectsRows = startRow <= writeEndRow && endRow >= writeStartRow;
  const intersectsMappedColumn = mappedColumnIndexes.some((column) => (
    column >= range.s.c + 1 && column <= range.e.c + 1
  ));
  return intersectsRows && intersectsMappedColumn ? [XLSX.utils.encode_range(range)] : [];
});

const collectXlsUnmappedContent = (
  worksheet: XLSX.WorkSheet,
  writeStartRow: number,
  writeEndRow: number,
  mappedColumnIndexes: number[],
  headerStartRow: number,
  headerEndRow: number,
): { formulas: string[]; staticValues: string[]; preservedSequenceValues: string[] } => {
  const mappedColumns = new Set(mappedColumnIndexes);
  const formulas: string[] = [];
  const staticValues: string[] = [];
  const preservedSequenceValues: string[] = [];
  const staticCellsByColumn = new Map<number, Array<{ address: string; value: unknown }>>();
  const range = worksheet["!ref"] ? XLSX.utils.decode_range(worksheet["!ref"]) : undefined;
  if (!range) return { formulas, staticValues, preservedSequenceValues };

  for (let row = writeStartRow; row <= writeEndRow; row += 1) {
    for (let column = range.s.c + 1; column <= range.e.c + 1; column += 1) {
      if (mappedColumns.has(column)) continue;
      const address = `${getColumnName(column)}${row}`;
      const cell = worksheet[address];
      if (!hasMeaningfulXlsCell(cell)) continue;
      if (cell?.f) formulas.push(address);
      else {
        const cells = staticCellsByColumn.get(column) ?? [];
        cells.push({ address, value: cell?.v });
        staticCellsByColumn.set(column, cells);
      }
    }
  }

  staticCellsByColumn.forEach((cells, columnIndex) => {
    const columnName = getColumnName(columnIndex);
    const headerValues = Array.from(
      { length: headerEndRow - headerStartRow + 1 },
      (_, index) => worksheet[`${columnName}${headerStartRow + index}`]?.v,
    );
    if (isPreallocatedSequenceColumn(
      headerValues,
      cells.map(({ value }) => value),
      writeEndRow - writeStartRow + 1,
    )) {
      preservedSequenceValues.push(...cells.map(({ address }) => address));
      return;
    }
    staticValues.push(...cells.map(({ address }) => address));
  });

  return { formulas, staticValues, preservedSequenceValues };
};

const normalizeSequenceHeader = (value: unknown): string => (
  String(value ?? "").replace(/[\s:：]/g, "")
);

const parseSequenceInteger = (value: unknown): number | null => {
  if (typeof value === "number") return Number.isSafeInteger(value) ? value : null;
  const normalized = String(value ?? "").trim();
  if (!/^\d+$/.test(normalized)) return null;
  const parsed = Number(normalized);
  return Number.isSafeInteger(parsed) ? parsed : null;
};

const isPreallocatedSequenceColumn = (
  headerValues: unknown[],
  values: unknown[],
  expectedRowCount: number,
): boolean => {
  const hasSequenceHeader = headerValues.some((value) => (
    /^(序号|编号|行号|序列号)$/.test(normalizeSequenceHeader(value))
  ));
  if (!hasSequenceHeader || values.length !== expectedRowCount || values.length === 0) {
    return false;
  }

  const integers = values.map(parseSequenceInteger);
  if (integers.some((value) => value === null)) return false;
  return integers.every((value, index) => (
    index === 0 || value === (integers[index - 1] as number) + 1
  ));
};

const addIssue = (
  issues: ExportPlanIssue[],
  issue: ExportPlanIssue,
): void => {
  issues.push({
    ...issue,
    locations: issue.locations?.slice(0, 12),
  });
};

export const buildMinimalCellWrites = (
  sourceRows: string[][],
  rules: ExportTransformRule[],
  writeStartRow: number,
  dataStartRow = writeStartRow,
): MinimalCellWrite[] => {
  const writes: MinimalCellWrite[] = [];
  sourceRows.forEach((sourceRow, rowOffset) => {
    const row = writeStartRow + rowOffset;
    rules.forEach((rule) => {
      const match = rule.targetColId.match(/^col-(\d+)$/);
      if (!match) return;
      const values = rule.mappings.map((node) => {
        if (node.value != null) return applyPipeline(String(node.value), node.steps || []);
        if (node.sequence) return String(row - dataStartRow + 1);
        const sourceColumn = Number(node.sourceId.replace("src-", ""));
        const rawValue = sourceRow[sourceColumn] == null ? "" : String(sourceRow[sourceColumn]);
        return applyPipeline(rawValue, node.steps || []);
      });
      writes.push({
        row,
        column: Number(match[1]) + 1,
        value: aggregateValues(values, rule.slotConfig),
        forceText: rule.forceText,
      });
    });
  });
  return writes;
};

const buildFormatInspectionWrites = (
  writeStartRow: number,
  safeCapacity: number,
  mappedColumnIndexes: number[],
): MinimalCellWrite[] => Array.from(
  { length: safeCapacity },
  (_, rowOffset) => mappedColumnIndexes.map((column) => ({
    row: writeStartRow + rowOffset,
    column,
    value: "",
    forceText: false,
  })),
).flat();

const summarizeColumnFormats = (
  decisions: MinimalWriteTypeDecision[],
  rules: ExportTransformRule[],
  mappedColumnIndexes: number[],
): ExportPlanColumnFormat[] => {
  const targetNames = new Map<string, string>();
  rules.forEach((rule) => {
    const match = rule.targetColId.match(/^col-(\d+)$/);
    if (match && rule.mappings?.length > 0) {
      targetNames.set(getColumnName(Number(match[1]) + 1), rule.targetName);
    }
  });

  return mappedColumnIndexes.map((columnIndex) => {
    const column = getColumnName(columnIndex);
    const columnDecisions = decisions.filter(({ address }) => (
      address.match(/^[A-Z]+/)?.[0] === column
    ));
    const variants = new Map<string, ExportPlanColumnFormat["variants"][number]>();

    columnDecisions.forEach((decision) => {
      const key = [
        decision.formatKind,
        decision.formatCode,
        decision.styleSource,
      ].join("\0");
      const existing = variants.get(key);
      if (existing) {
        existing.cellCount += 1;
        if (existing.locations.length < 12) existing.locations.push(decision.address);
        return;
      }
      variants.set(key, {
        formatKind: decision.formatKind,
        formatCode: decision.formatCode,
        styleSource: decision.styleSource,
        cellCount: 1,
        locations: [decision.address],
      });
    });

    const formatSignatures = new Set(columnDecisions.map((decision) => (
      `${decision.formatKind}\0${decision.formatCode}`
    )));
    return {
      column,
      targetName: targetNames.get(column) ?? `第 ${column} 列`,
      inspectedCellCount: columnDecisions.length,
      mixed: formatSignatures.size > 1,
      unknownCellCount: columnDecisions.filter(({ formatKind }) => formatKind === "unknown").length,
      variants: [...variants.values()],
    };
  });
};

export async function inspectExportPlan(payload: ExportPayload): Promise<ExportPlanResponse> {
  try {
    if (!Number.isInteger(payload.TemplateDataRowStart) || payload.TemplateDataRowStart < 0) {
      return { Status: 0, Message: "模板数据起始行无效" };
    }
    if (payload.TemplateDataRowStart <= payload.TemplateHeaderRows.End) {
      return { Status: 0, Message: "模板数据起始行必须位于模板表头之后" };
    }

    await fs.promises.access(payload.SourcePath, fs.constants.R_OK);
    await fs.promises.access(payload.TemplatePath, fs.constants.R_OK);
    const [sourceBuffer, templateBuffer] = await Promise.all([
      fs.promises.readFile(payload.SourcePath),
      fs.promises.readFile(payload.TemplatePath),
    ]);

    const validRules = payload.TransformRules.filter((rule) => rule.mappings?.length > 0);
    const mappedColumnIndexes = getMappedColumnIndexes(validRules);
    if (mappedColumnIndexes.length === 0) {
      return { Status: 0, Message: "请至少完成一个有效字段映射" };
    }

    const sourceWorkbook = XLSX.read(sourceBuffer, {
      type: "buffer",
      cellDates: true,
      raw: false,
    });
    const sourceSheetName = sourceWorkbook.SheetNames[payload.CurrentSheetIndex ?? 0];
    if (!sourceSheetName) {
      return { Status: 0, Message: "选择的源工作表不存在" };
    }

    const sourceWorksheet = sourceWorkbook.Sheets[sourceSheetName];
    const sourceRows = XLSX.utils.sheet_to_json<string[]>(sourceWorksheet, {
      header: 1,
      raw: false,
      defval: "",
    });
    const sourceSelection = selectSourceRows(sourceRows, {
      dataRowStart: payload.DataRowStart,
      headerStart: payload.SourceHeaderRows.Start,
      headerEnd: payload.SourceHeaderRows.End,
    });
    const sourceDataRows = sourceSelection.includedIndexes
      .map((index) => sourceRows[index])
      .filter((row): row is string[] => Boolean(row) && isNonEmptySourceRow(row));
    if (sourceDataRows.length === 0) {
      return { Status: 0, Message: "源文件没有可写入的数据行" };
    }

    const writeStartRow = payload.TemplateDataRowStart + 1;
    const writeEndRow = writeStartRow + sourceDataRows.length - 1;
    const writes = buildMinimalCellWrites(sourceDataRows, validRules, writeStartRow);
    const templateExtension = path.extname(payload.TemplatePath).toLowerCase();
    if (templateExtension !== ".xlsx" && templateExtension !== ".xls") {
      return { Status: 0, Message: "模板格式不支持安全导出，请使用 .xlsx 或 BIFF8 .xls 模板" };
    }

    const templateSheetIndex = payload.TemplateSheetIndex ?? 0;
    let templateSheetName = "";
    let workbookSheetCount = 0;
    let preservedSheets: ExportPlanSheet[] = [];
    let occupiedMappedCells: string[] = [];
    let mergeConflicts: string[] = [];
    let unmappedContent: {
      formulas: string[];
      staticValues: string[];
      preservedSequenceValues: string[];
    } = {
      formulas: [],
      staticValues: [],
      preservedSequenceValues: [],
    };
    let existingTemplateCells = new Set<string>();
    let existingTemplateRows: number[] = [];
    let occupiedTemplateCells = new Set<string>();
    let formulaLocations: string[] = [];
    let compatibilitySummary = emptyCompatibilitySummary();
    let writeTypeDecisions: Awaited<ReturnType<typeof inspectMinimalXlsxWriteTypes>> = [];

    if (templateExtension === ".xlsx") {
      const templateWorkbook = await loadTemplateWorkbook(payload.TemplatePath, templateBuffer);
      const templateWorksheet = templateWorkbook.worksheets[templateSheetIndex];
      if (!templateWorksheet) {
        return { Status: 0, Message: "选择的模板工作表不存在" };
      }
      const minimalInspection = await inspectMinimalXlsxTemplate(
        payload.TemplatePath,
        templateSheetIndex,
        templateBuffer,
      );
      writeTypeDecisions = await inspectMinimalXlsxWriteTypes(
        payload.TemplatePath,
        templateSheetIndex,
        writes,
        templateBuffer,
      );
      templateSheetName = templateWorksheet.name;
      workbookSheetCount = templateWorkbook.worksheets.length;
      preservedSheets = templateWorkbook.worksheets
        .filter((worksheet) => worksheet.id !== templateWorksheet.id)
        .map((worksheet) => ({ name: worksheet.name, state: worksheet.state }));
      occupiedMappedCells = collectOccupiedMappedCells(
        templateWorksheet,
        writeStartRow,
        writeEndRow,
        mappedColumnIndexes,
      );
      mergeConflicts = collectMergeConflicts(
        templateWorksheet,
        writeStartRow,
        writeEndRow,
        mappedColumnIndexes,
      );
      unmappedContent = collectUnmappedContent(
        templateWorksheet,
        writeStartRow,
        writeEndRow,
        mappedColumnIndexes,
        payload.TemplateHeaderRows.Start + 1,
        payload.TemplateHeaderRows.End + 1,
      );
      existingTemplateCells = new Set(minimalInspection.existingCells);
      existingTemplateRows = minimalInspection.existingRows;
      occupiedTemplateCells = new Set(
        minimalInspection.existingCells.filter((address) => (
          hasMeaningfulCellValue(templateWorksheet.getCell(address))
        )),
      );
      formulaLocations = minimalInspection.formulaLocations;
      compatibilitySummary = minimalInspection.compatibilitySummary;
    } else {
      const templateWorkbook = XLSX.read(templateBuffer, {
        type: "buffer",
        raw: true,
        cellFormula: true,
        sheetStubs: true,
      });
      const templateWorksheetName = templateWorkbook.SheetNames[templateSheetIndex];
      const templateWorksheet = templateWorkbook.Sheets[templateWorksheetName];
      if (!templateWorksheetName || !templateWorksheet) {
        return { Status: 0, Message: "选择的模板工作表不存在" };
      }
      const minimalInspection = await inspectMinimalXlsTemplate(
        payload.TemplatePath,
        templateSheetIndex,
        templateBuffer,
      );
      writeTypeDecisions = await inspectMinimalXlsWriteTypes(
        payload.TemplatePath,
        templateSheetIndex,
        writes,
        templateBuffer,
      );
      templateSheetName = minimalInspection.sheetName;
      workbookSheetCount = minimalInspection.sheets.length;
      preservedSheets = minimalInspection.sheets.filter((_, index) => index !== templateSheetIndex);
      occupiedMappedCells = collectXlsOccupiedMappedCells(
        templateWorksheet,
        writeStartRow,
        writeEndRow,
        mappedColumnIndexes,
      );
      mergeConflicts = collectXlsMergeConflicts(
        templateWorksheet,
        writeStartRow,
        writeEndRow,
        mappedColumnIndexes,
      );
      unmappedContent = collectXlsUnmappedContent(
        templateWorksheet,
        writeStartRow,
        writeEndRow,
        mappedColumnIndexes,
        payload.TemplateHeaderRows.Start + 1,
        payload.TemplateHeaderRows.End + 1,
      );
      existingTemplateCells = new Set(minimalInspection.existingCells);
      existingTemplateRows = minimalInspection.existingRows;
      occupiedTemplateCells = new Set(
        minimalInspection.existingCells.filter((address) => (
          hasMeaningfulXlsCell(templateWorksheet[address])
        )),
      );
      formulaLocations = minimalInspection.formulaLocations;
      compatibilitySummary = minimalInspection.compatibilitySummary;
    }

    const missingReservedCells = Array.from(
      { length: sourceDataRows.length },
      (_, index) => writeStartRow + index,
    )
      .flatMap((rowNumber) => mappedColumnIndexes.map((columnIndex) => (
        `${getColumnName(columnIndex)}${rowNumber}`
      )))
      .filter((address) => !existingTemplateCells.has(address));
    const rowNumberOfAddress = (address: string): number => (
      Number(address.match(/\d+$/)?.[0] ?? 0)
    );
    const existingTemplateRowNumbers = new Set([
      ...existingTemplateRows,
      ...[...existingTemplateCells].map(rowNumberOfAddress).filter((rowNumber) => rowNumber > 0),
    ]);
    const missingRowNumbers = [...new Set(
      missingReservedCells.map(rowNumberOfAddress),
    )].filter((rowNumber) => rowNumber > 0).sort((left, right) => left - right);
    const lastExistingRow = existingTemplateRowNumbers.size > 0
      ? Math.max(...existingTemplateRowNumbers)
      : 0;
    const missingCellsInExistingRows = missingReservedCells.filter((address) => (
      existingTemplateRowNumbers.has(rowNumberOfAddress(address))
    ));
    const missingRowsWithoutRowRecord = missingRowNumbers.filter((rowNumber) => (
      !existingTemplateRowNumbers.has(rowNumber)
    ));
    const blockedRowNumbers = missingRowsWithoutRowRecord.filter((rowNumber) => (
      rowNumber <= lastExistingRow
    ));
    const appendableRowNumbers = missingRowsWithoutRowRecord.filter((rowNumber) => (
      rowNumber > lastExistingRow
    ));
    const canAppendRows = (templateExtension === ".xlsx" || templateExtension === ".xls")
      && appendableRowNumbers.length > 0
      && blockedRowNumbers.length === 0;
    const safeCapacity = calculateSafeCapacity(
      writeStartRow,
      mappedColumnIndexes,
      existingTemplateCells,
      occupiedTemplateCells,
    );
    const effectiveCapacity = canAppendRows
      ? Math.max(safeCapacity.capacity, writeEndRow - writeStartRow + 1)
      : safeCapacity.capacity;
    const formatInspectionRows = Math.max(effectiveCapacity, sourceDataRows.length);
    const formatInspectionWrites = buildFormatInspectionWrites(
      writeStartRow,
      formatInspectionRows,
      mappedColumnIndexes,
    );
    const columnFormatDecisions = templateExtension === ".xlsx"
      ? await inspectMinimalXlsxWriteTypes(
        payload.TemplatePath,
        templateSheetIndex,
        formatInspectionWrites,
        templateBuffer,
      )
      : await inspectMinimalXlsWriteTypes(
        payload.TemplatePath,
        templateSheetIndex,
        formatInspectionWrites,
        templateBuffer,
      );
    const columnFormats = summarizeColumnFormats(
      columnFormatDecisions,
      validRules,
      mappedColumnIndexes,
    );
    const issues: ExportPlanIssue[] = [];

    if (compatibilitySummary.hasDigitalSignature) {
      addIssue(issues, {
        code: "DIGITAL_SIGNATURE_INVALIDATED",
        level: "error",
        message: "模板包含数字签名，任何单元格修改都会使签名失效。请先由模板提供方另存为无签名副本。",
      });
    }

    if (compatibilitySummary.hasMacros || compatibilitySummary.activeXControlCount > 0) {
      addIssue(issues, {
        code: "ACTIVE_CONTENT_UNSUPPORTED",
        level: "error",
        message: `模板包含宏或 ${compatibilitySummary.activeXControlCount} 个 ActiveX 组件，当前安全导出不会处理可执行内容。请使用不含宏和控件的副本。`,
      });
    }

    if (compatibilitySummary.targetSheetProtected) {
      addIssue(issues, {
        code: "TARGET_SHEET_PROTECTED",
        level: "error",
        message: `目标工作表“${templateSheetName}”已启用保护。为避免绕过模板权限，系统不会直接修改，请先让模板提供方解除保护。`,
      });
    }

    if (occupiedMappedCells.length > 0) {
      if (payload.OverwriteAuthorized === true) {
        addIssue(issues, {
          code: "TARGET_CELLS_OVERWRITE_AUTHORIZED",
          level: "warning",
          message: `你已授权覆盖 ${occupiedMappedCells.length} 个已有内容的目标单元格。导出文件中的这些单元格将写入新值，原模板文件不会被修改。`,
          locations: occupiedMappedCells,
        });
      } else {
        addIssue(issues, {
          code: "TARGET_CELLS_NOT_EMPTY",
          level: "error",
          message: `预计写入区域有 ${occupiedMappedCells.length} 个目标单元格已有内容，继续将造成覆盖。`,
          locations: occupiedMappedCells,
        });
      }
    }

    if (mergeConflicts.length > 0) {
      addIssue(issues, {
        code: "MERGED_RANGE_CONFLICT",
        level: "error",
        message: `预计写入区域与 ${mergeConflicts.length} 个合并区域冲突，无法安全写入。`,
        locations: mergeConflicts,
      });
    }

    if (blockedRowNumbers.length > 0) {
      addIssue(issues, {
        code: "RESERVED_ROWS_INSUFFICIENT",
        level: "error",
        message: `模板预留区域不足：第 ${blockedRowNumbers.join("、")} 行未在原文件中预留，且不在末尾，无法追加。为避免样式变化，系统不会自动新增行。`,
        locations: missingReservedCells.filter((address) => (
          blockedRowNumbers.includes(rowNumberOfAddress(address))
        )),
      });
    }

    if (missingCellsInExistingRows.length > 0) {
      addIssue(issues, {
        code: "MISSING_RESERVED_CELLS_IN_EXISTING_ROWS",
        level: "warning",
        message: `模板预留区域缺少 ${missingCellsInExistingRows.length} 个目标单元格。导出时将在已有行内新建这些单元格，并沿用同列样式。`,
        locations: missingCellsInExistingRows,
      });
    }

    if (canAppendRows) {
      addIssue(issues, {
        code: "APPEND_ROWS_WITH_CLONED_STYLE",
        level: "warning",
        message: `模板末尾缺少 ${appendableRowNumbers.length} 行。导出时将在第 ${lastExistingRow} 行之后追加，并复制该行样式。`,
        locations: appendableRowNumbers.map((rowNumber) => `第 ${rowNumber} 行`),
      });
    }

    if (templateExtension === ".xls" && formulaLocations.length > 0) {
      addIssue(issues, {
        code: "XLS_FORMULA_RECALC_UNSUPPORTED",
        level: "error",
        message: `.xls 模板包含 ${formulaLocations.length} 个公式。当前无法可靠设置 BIFF8 重算状态，已停止导出。`,
        locations: formulaLocations,
      });
    } else if (formulaLocations.length > 0) {
      addIssue(issues, {
        code: "FORMULAS_PRESERVED",
        level: "warning",
        message: `模板包含 ${formulaLocations.length} 个公式。导出将保留公式文本，并要求 Excel/WPS 打开时完整重算。`,
        locations: formulaLocations,
      });
    }

    if (sourceSelection.reviewRows.length > 0) {
      addIssue(issues, {
        code: "POSSIBLE_SOURCE_NOTES_INCLUDED",
        level: "warning",
        message: `源数据中有 ${sourceSelection.reviewRows.length} 行疑似说明内容。系统不会自动删除，它们将作为数据写入，请确认。`,
        locations: sourceSelection.reviewRows.map(({ rowNumber }) => `源文件第 ${rowNumber} 行`),
      });
    }

    const mixedFormatColumns = columnFormats.filter(({ mixed }) => mixed);
    if (mixedFormatColumns.length > 0) {
      addIssue(issues, {
        code: "MIXED_TEMPLATE_COLUMN_FORMATS",
        level: "warning",
        message: `目标列 ${mixedFormatColumns.map(({ column }) => column).join("、")} 的预留单元格使用了不同格式。系统仍按每个单元格自身格式决定写入类型，请核对列级格式体检中的差异。`,
        locations: mixedFormatColumns.flatMap(({ variants }) => (
          variants.flatMap(({ locations }) => locations)
        )),
      });
    }

    const unknownFormatColumns = columnFormats.filter(({ unknownCellCount }) => unknownCellCount > 0);
    if (unknownFormatColumns.length > 0) {
      const unknownCellCount = unknownFormatColumns.reduce(
        (total, column) => total + column.unknownCellCount,
        0,
      );
      addIssue(issues, {
        code: "UNKNOWN_TEMPLATE_CELL_FORMATS",
        level: "warning",
        message: `目标列 ${unknownFormatColumns.map(({ column }) => column).join("、")} 有 ${unknownCellCount} 个预留单元格使用无法可靠解释的自定义格式。系统将保守按文本写入，请核对显示结果。`,
        locations: unknownFormatColumns.flatMap(({ variants }) => (
          variants
            .filter(({ formatKind }) => formatKind === "unknown")
            .flatMap(({ locations }) => locations)
        )),
      });
    }

    const dateFallbacks = writeTypeDecisions.filter(({ warningCode }) => warningCode === "DATE_TEXT_FALLBACK");
    if (dateFallbacks.length > 0) {
      addIssue(issues, {
        code: "DATE_VALUES_KEPT_AS_TEXT",
        level: "warning",
        message: `有 ${dateFallbacks.length} 个目标单元格使用日期或时间格式。为避免把显示文本误算成 Excel 日期序列，当前将按文本写入，请导出后核对。`,
        locations: dateFallbacks.map(({ address }) => address),
      });
    }

    const numericFallbacks = writeTypeDecisions.filter(({ warningCode }) => warningCode === "NUMERIC_TEXT_FALLBACK");
    if (numericFallbacks.length > 0) {
      addIssue(issues, {
        code: "NUMERIC_FORMAT_VALUE_MISMATCH",
        level: "warning",
        message: `有 ${numericFallbacks.length} 个值无法安全转换为数字，但模板使用数字格式；系统将保留原文本，避免静默改值。`,
        locations: numericFallbacks.map(({ address }) => address),
      });
    }

    const percentageFallbacks = writeTypeDecisions.filter(({ warningCode }) => warningCode === "PERCENTAGE_TEXT_FALLBACK");
    if (percentageFallbacks.length > 0) {
      addIssue(issues, {
        code: "PERCENTAGE_FORMAT_VALUE_MISMATCH",
        level: "warning",
        message: `有 ${percentageFallbacks.length} 个值无法无歧义地转换为百分比。仅“92%”或 0 到 1 的小数会按百分比数值写入，其余保留文本。`,
        locations: percentageFallbacks.map(({ address }) => address),
      });
    }

    if (compatibilitySummary.hasWorkbookProtection) {
      addIssue(issues, {
        code: "WORKBOOK_STRUCTURE_PROTECTED",
        level: "warning",
        message: "模板启用了工作簿结构保护；其他 Sheet 和保护设置会原样保留，建议导出后确认工作簿可正常打开。",
      });
    }

    if (compatibilitySummary.externalLinkCount > 0) {
      addIssue(issues, {
        code: "EXTERNAL_LINKS_PRESENT",
        level: "warning",
        message: `模板包含 ${compatibilitySummary.externalLinkCount} 个外部工作簿链接。链接定义会原样保留，但其结果取决于外部文件是否可访问。`,
      });
    }

    if (compatibilitySummary.pivotTableCount > 0 || compatibilitySummary.embeddedObjectCount > 0) {
      addIssue(issues, {
        code: "COMPLEX_OBJECTS_PRESENT",
        level: "warning",
        message: `模板包含 ${compatibilitySummary.pivotTableCount} 个透视表和 ${compatibilitySummary.embeddedObjectCount} 个嵌入对象；组件会原样保留，导出后建议检查刷新状态。`,
      });
    }

    if (unmappedContent.staticValues.length > 0) {
      addIssue(issues, {
        code: "STATIC_CONTENT_IN_WRITE_ROWS",
        level: "error",
        message: `预计写入行内还有 ${unmappedContent.staticValues.length} 个未映射的固定内容，该区域可能不是模板数据预留区。`,
        locations: unmappedContent.staticValues,
      });
    }

    if (unmappedContent.preservedSequenceValues.length > 0) {
      addIssue(issues, {
        code: "PREFILLED_SEQUENCE_PRESERVED",
        level: "warning",
        message: `预计写入行内有 ${unmappedContent.preservedSequenceValues.length} 个连续预填序号；导出不会修改这些单元格。`,
        locations: unmappedContent.preservedSequenceValues,
      });
    }

    if (unmappedContent.formulas.length > 0) {
      addIssue(issues, {
        code: "UNMAPPED_FORMULAS_IN_WRITE_ROWS",
        level: "warning",
        message: `预计写入行内有 ${unmappedContent.formulas.length} 个未映射公式；导出将保留公式文本并触发重新计算。`,
        locations: unmappedContent.formulas,
      });
    }

    if (compatibilitySummary.dataValidationCount > 0 || compatibilitySummary.conditionalFormattingCount > 0) {
      addIssue(issues, {
        code: "ADVANCED_RULES_PRESENT",
        level: "warning",
        message: `模板包含 ${compatibilitySummary.dataValidationCount} 组数据验证和 ${compatibilitySummary.conditionalFormattingCount} 组条件格式；最小修改导出会保持这些规则的原始结构。`,
      });
    }

    const plan: ExportPlan = {
      sourceSheetName,
      sourceHeaderStartRow: payload.SourceHeaderRows.Start + 1,
      sourceHeaderEndRow: payload.SourceHeaderRows.End + 1,
      sourceDataStartRow: (sourceSelection.includedIndexes[0] ?? payload.DataRowStart) + 1,
      sourceDataRowCount: sourceDataRows.length,
      sourceSkippedRowCount: sourceSelection.skippedRows.length,
      sourceReviewRowCount: sourceSelection.reviewRows.length,
      sourceSkippedRows: sourceSelection.skippedRows.slice(0, 20).map(({ rowNumber, reason }) => ({
        rowNumber,
        reason,
      })),
      sourceReviewRows: sourceSelection.reviewRows.slice(0, 20).map(({ rowNumber, reason }) => ({
        rowNumber,
        reason,
      })),
      templateSheetName,
      templateHeaderStartRow: payload.TemplateHeaderRows.Start + 1,
      templateHeaderEndRow: payload.TemplateHeaderRows.End + 1,
      writeStartRow,
      writeEndRow,
      templateSafeCapacity: effectiveCapacity,
      templateLastSafeRow: canAppendRows
        ? Math.max(safeCapacity.lastSafeRow, writeEndRow)
        : safeCapacity.lastSafeRow,
      capacityLimitingColumns: safeCapacity.limitingColumns,
      mappedColumnCount: mappedColumnIndexes.length,
      writeTypeSummary: {
        textCellCount: writeTypeDecisions.filter(({ writeAs }) => writeAs === "text").length,
        numericCellCount: writeTypeDecisions.filter(({ writeAs }) => writeAs === "number").length,
        warningCellCount: writeTypeDecisions.filter(({ warningCode }) => Boolean(warningCode)).length,
      },
      columnFormats,
      workbookSheetCount,
      preservedSheets,
      occupiedMappedCells,
      overwriteAuthorized: payload.OverwriteAuthorized === true,
      compatibility: {
        status: issues.some((issue) => issue.level === "error")
          ? "blocked"
          : issues.some((issue) => issue.level === "warning")
            ? "review"
            : "compatible",
        summary: compatibilitySummary,
      },
      planToken: computeExportPlanToken(payload, sourceBuffer, templateBuffer),
      issues,
      canExport: !issues.some((issue) => issue.level === "error"),
    };

    return {
      Status: 1,
      Message: plan.canExport ? "填入计划检查通过" : "填入计划存在阻塞风险",
      Plan: plan,
    };
  } catch (error: unknown) {
    const message = error instanceof Error ? error.message : "未知错误";
    return { Status: 0, Message: `填入计划检查失败: ${message}` };
  }
}
