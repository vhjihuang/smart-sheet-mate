// @vitest-environment node

import { afterAll, beforeAll, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import {
  exportMinimalXls,
  inspectMinimalXlsTemplate,
  inspectMinimalXlsWriteTypes,
} from "../../../electron/services/minimalXlsExporter";

const fixtureRoot = path.resolve("fixtures/template-corpus/real-2026-summary");
const blankTemplatePath = path.join(fixtureRoot, "template-blank.xls");
const partialTemplatePath = path.join(fixtureRoot, "template-partial.xls");
const registrationFixtureRoot = path.resolve(
  "fixtures/template-corpus/real-2025-registration",
);
const registrationBlankPath = path.join(registrationFixtureRoot, "template-blank.xls");
const tempRoot = path.join(os.tmpdir(), `smart-sheet-mate-biff-${Date.now()}`);
const outputPath = path.join(tempRoot, "output.xls");

describe("BIFF8 原文件最小修改导出", () => {
  beforeAll(async () => {
    await fs.mkdir(tempRoot, { recursive: true });
  });

  afterAll(async () => {
    await fs.rm(tempRoot, { recursive: true, force: true });
  });

  it("识别真实匿名模板的预留单元格和兼容性", async () => {
    const inspection = await inspectMinimalXlsTemplate(blankTemplatePath, 0);

    expect(inspection.sheetName).toBe("Sheet1");
    expect(inspection.sheets).toEqual([{ name: "Sheet1", state: "visible" }]);
    expect(inspection.existingRows).toEqual(expect.arrayContaining([1, 3, 4, 69]));
    expect(inspection.existingCells).toEqual(expect.arrayContaining(["A4", "D4", "N69"]));
    expect(inspection.existingCells).not.toContain("A69");
    expect(inspection.existingCells).not.toContain("O69");
    expect(inspection.formulaLocations).toEqual([]);
    expect(inspection.compatibilitySummary).toEqual(expect.objectContaining({
      formulaCount: 0,
      mergeCount: 2,
      targetSheetProtected: false,
      hasMacros: false,
    }));
  });

  it("计划和执行使用同一类型判断并保持长编号文本", async () => {
    const writes = [
      { row: 4, column: 1, value: "1", forceText: false },
      { row: 4, column: 3, value: "测试学生甲", forceText: false },
      { row: 4, column: 4, value: "990000201201010011", forceText: true },
      { row: 4, column: 9, value: "14", forceText: false },
      { row: 4, column: 14, value: "19000000001", forceText: true },
    ];
    const decisions = await inspectMinimalXlsWriteTypes(blankTemplatePath, 0, writes);

    expect(decisions).toEqual(expect.arrayContaining([
      expect.objectContaining({ address: "A4", writeAs: "number", numberValue: "1" }),
      expect.objectContaining({ address: "C4", writeAs: "text" }),
      expect.objectContaining({ address: "D4", writeAs: "text" }),
      expect.objectContaining({ address: "I4", writeAs: "number", numberValue: "14" }),
      expect.objectContaining({ address: "N4", writeAs: "text" }),
    ]));

    const verification = await exportMinimalXls(blankTemplatePath, outputPath, 0, writes);
    expect(verification).toEqual(expect.objectContaining({
      modifiedCellCount: writes.length,
      verifiedFormulaCount: 0,
      preservedSheetCount: 0,
      recalculationRequired: false,
    }));

    const bytes = await fs.readFile(outputPath);
    expect(bytes.subarray(0, 8).toString("hex")).toBe("d0cf11e0a1b11ae1");
    const cfb = XLSX.CFB.read(bytes, { type: "buffer" });
    const workbookEntry = XLSX.CFB.find(cfb, "Workbook");
    const workbookStream = Buffer.from(workbookEntry?.content ?? []);
    let recordOffset = 0;
    let foundIdAsLabel = false;
    while (recordOffset + 4 <= workbookStream.length) {
      const recordId = workbookStream.readUInt16LE(recordOffset);
      const recordLength = workbookStream.readUInt16LE(recordOffset + 2);
      if (
        recordId === 0x0204
        && recordLength >= 9
        && workbookStream.readUInt16LE(recordOffset + 4) === 3
        && workbookStream.readUInt16LE(recordOffset + 6) === 3
      ) {
        foundIdAsLabel = true;
      }
      recordOffset += 4 + recordLength;
    }
    expect(foundIdAsLabel).toBe(true);
    const workbook = XLSX.read(bytes, { type: "buffer", raw: true });
    const worksheet = workbook.Sheets.Sheet1;
    expect(worksheet.A4.v).toBe(1);
    expect(worksheet.C4.v).toBe("测试学生甲");
    expect(worksheet.D4.v).toBe("990000201201010011");
    expect(worksheet.I4.v).toBe(14);
    expect(worksheet.N4.v).toBe("19000000001");
    expect(worksheet.A5).toBeUndefined();
    expect(worksheet["!ref"]).toBe("A1:O69");
    expect((worksheet["!merges"] ?? []).map(XLSX.utils.encode_range)).toEqual([
      "A1:O1",
      "A2:O2",
    ]);
  });

  it("目标单元格已有内容时最终写入仍应阻断", async () => {
    await expect(exportMinimalXls(partialTemplatePath, outputPath, 0, [
      { row: 4, column: 3, value: "不应覆盖", forceText: false },
    ])).rejects.toThrow("目标单元格 C4 已有内容");
  });

  it("显式授权后可覆盖既有的数值与文本单元格", async () => {
    const overwriteOutputPath = path.join(tempRoot, "overwrite-output.xls");
    await exportMinimalXls(partialTemplatePath, overwriteOutputPath, 0, [
      { row: 4, column: 1, value: "9", forceText: false },
      { row: 4, column: 3, value: "覆盖学生甲", forceText: false },
    ], undefined, ["A4", "C4"]);

    const workbook = XLSX.readFile(overwriteOutputPath, { raw: true });
    const worksheet = workbook.Sheets.Sheet1;
    expect(worksheet.A4.v).toBe(9);
    expect(worksheet.C4.v).toBe("覆盖学生甲");
    expect(worksheet.B4.v).toBe("2024年级5班");
    expect(worksheet["!ref"]).toBe("A1:O69");
  });

  it("允许在 BIFF8 模板末尾追加行并复制上一行样式", async () => {
    const appendOutputPath = path.join(tempRoot, "append-output.xls");
    await exportMinimalXls(blankTemplatePath, appendOutputPath, 0, [
      { row: 70, column: 1, value: "68", forceText: false },
      { row: 70, column: 3, value: "追加学生甲", forceText: false },
      { row: 70, column: 4, value: "990000201201010099", forceText: true },
    ], undefined, [], true);

    const bytes = await fs.readFile(appendOutputPath);
    const workbook = XLSX.read(bytes, { type: "buffer", raw: true });
    const worksheet = workbook.Sheets.Sheet1;
    expect(worksheet.A70.v).toBe(68);
    expect(worksheet.C70.v).toBe("追加学生甲");
    expect(worksheet.D70.v).toBe("990000201201010099");
    expect(worksheet["!ref"]).toBe("A1:O70");
    expect((worksheet["!merges"] ?? []).map(XLSX.utils.encode_range)).toEqual([
      "A1:O1",
      "A2:O2",
    ]);

    const cfb = XLSX.CFB.read(bytes, { type: "buffer" });
    const workbookEntry = XLSX.CFB.find(cfb, "Workbook");
    const stream = Buffer.from(workbookEntry?.content ?? []);
    const rowHeights = new Map<number, number>();
    let offset = 0;
    while (offset + 4 <= stream.length) {
      const id = stream.readUInt16LE(offset);
      const length = stream.readUInt16LE(offset + 2);
      if (id === 0x0208 && length >= 16) {
        rowHeights.set(stream.readUInt16LE(offset + 4), stream.readUInt16LE(offset + 10));
      }
      offset += 4 + length;
    }
    expect(rowHeights.get(68)).toBe(rowHeights.get(67));
    expect([...rowHeights.keys()].filter((row) => row === 68)).toHaveLength(1);
  });

  it("未开启末尾追加时不得写入模板之外的行", async () => {
    await expect(exportMinimalXls(blankTemplatePath, outputPath, 0, [
      { row: 70, column: 3, value: "越界学生", forceText: false },
    ])).rejects.toThrow("模板未预留目标行 C70");
  });

  it("第二个真实模板应保持不同表头、合并和预留边界", async () => {
    const inspection = await inspectMinimalXlsTemplate(registrationBlankPath, 0);
    expect(inspection.existingRows).toEqual(expect.arrayContaining([1, 5, 6, 71]));
    expect(inspection.existingCells).toEqual(expect.arrayContaining(["A6", "N20", "M71"]));
    expect(inspection.existingCells).not.toContain("A21");
    expect(inspection.existingCells).not.toContain("N21");
    expect(inspection.compatibilitySummary.mergeCount).toBe(3);

    const registrationOutputPath = path.join(tempRoot, "registration-output.xls");
    await exportMinimalXls(registrationBlankPath, registrationOutputPath, 0, [
      { row: 6, column: 1, value: "1", forceText: false },
      { row: 6, column: 6, value: "测试学生甲", forceText: true },
      { row: 6, column: 7, value: "990000201201010011", forceText: true },
      { row: 6, column: 12, value: "19000000001", forceText: true },
      { row: 6, column: 14, value: "虚构测试数据", forceText: true },
    ]);

    const workbook = XLSX.readFile(registrationOutputPath, { raw: true });
    const worksheet = workbook.Sheets.Sheet1;
    expect(worksheet.A6.v).toBe(1);
    expect(worksheet.F6.v).toBe("测试学生甲");
    expect(worksheet.G6.v).toBe("990000201201010011");
    expect(worksheet.L6.v).toBe("19000000001");
    expect(worksheet.N6.v).toBe("虚构测试数据");
    expect((worksheet["!merges"] ?? []).map(XLSX.utils.encode_range)).toEqual([
      "A2:N2",
      "A3:N3",
      "A4:N4",
    ]);
  });

  it("BIFF8 追加行正确更新 DIMENSIONS 的 rwMac 且不破坏身份证号与百分比", async () => {
    const templatePath = path.join(tempRoot, "append-biff8.xls");
    const appendOutputPath = path.join(tempRoot, "append-biff8-output.xls");
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ["身份证号", "比例", "编号"],
      ["450881201111021717", 0.5, "00123"],
    ]);
    sheet.B2.z = "0%";
    sheet.C2.z = "@";
    XLSX.utils.book_append_sheet(workbook, sheet, "Sheet1");
    XLSX.writeFile(workbook, templatePath, { bookType: "xls" });

    await exportMinimalXls(templatePath, appendOutputPath, 0, [
      { row: 3, column: 1, value: "450881201203040019", forceText: false },
      { row: 3, column: 2, value: "85%", forceText: false },
      { row: 3, column: 3, value: "00456", forceText: false },
    ], undefined, [], true);

    const outputWorkbook = XLSX.readFile(appendOutputPath, { raw: true });
    const outputSheet = outputWorkbook.Sheets.Sheet1;
    expect(outputSheet["!ref"]).toBe("A1:C3");
    expect(outputSheet.A3.v).toBe("450881201203040019");
    expect(outputSheet.B3.v).toBe(0.85);
    expect(outputSheet.C3.v).toBe("00456");
  });
});
