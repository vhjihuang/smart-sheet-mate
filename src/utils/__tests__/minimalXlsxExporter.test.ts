// @vitest-environment node

import { afterAll, beforeAll, describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import {
  exportMinimalXlsx,
  inspectMinimalXlsxTemplate,
  inspectMinimalXlsxWriteTypes,
} from "../../../electron/services/minimalXlsxExporter";

const tempRoot = path.join(os.tmpdir(), `smart-sheet-mate-minimal-${Date.now()}`);
const templatePath = path.join(tempRoot, "template.xlsx");
const outputPath = path.join(tempRoot, "output.xlsx");
const repeatedOutputPath = path.join(tempRoot, "output-repeated.xlsx");
const protectedTemplatePath = path.join(tempRoot, "protected-template.xlsx");
const typeTemplatePath = path.join(tempRoot, "type-template.xlsx");
const typeOutputPath = path.join(tempRoot, "type-output.xlsx");
const basicEducationLedgerPath = path.resolve(
  "fixtures/template-corpus/real-2025-basic-education-ledger/template.xlsx",
);
const basicEducationLedgerOutputPath = path.join(tempRoot, "basic-education-ledger-output.xlsx");

const readEntry = async (filePath: string, entryPath: string): Promise<string> => {
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  const entry = zip.file(entryPath);
  if (!entry) throw new Error(`missing ${entryPath}`);
  return entry.async("string");
};

describe("OOXML 原文件最小修改导出", () => {
  beforeAll(async () => {
    await fs.mkdir(tempRoot, { recursive: true });
    const workbook = new ExcelJS.Workbook();
    (workbook as ExcelJS.Workbook & { calcMode?: string }).calcMode = "manual";
    const dataSheet = workbook.addWorksheet("数据填报");
    dataSheet.getCell("A1").value = "姓名";
    dataSheet.getCell("B1").value = "学号";
    ["A2", "B2", "A3", "B3"].forEach((address) => {
      const cell = dataSheet.getCell(address);
      cell.numFmt = "@";
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE8B2" } };
      cell.border = { bottom: { style: "thin", color: { argb: "FF666666" } } };
    });
    (dataSheet as ExcelJS.Worksheet & {
      dataValidations: { add(range: string, validation: ExcelJS.DataValidation): void };
    }).dataValidations.add("B2:B3", {
      type: "textLength",
      operator: "between",
      allowBlank: true,
      formulae: [1, 20],
    });
    const containsTextRule: ExcelJS.ContainsTextRuleType = {
      type: "containsText",
      operator: "containsText",
      text: "张",
      priority: 1,
      style: { font: { bold: true } },
    };
    (containsTextRule as ExcelJS.ContainsTextRuleType & { formulae?: string[] }).formulae = [
      "NOT(ISERROR(SEARCH(\"张\",A2)))",
    ];
    dataSheet.addConditionalFormatting({
      ref: "A2:A3",
      rules: [containsTextRule],
    });

    const instructions = workbook.addWorksheet("填表说明");
    instructions.getCell("A1").value = "请勿修改公式";
    instructions.getCell("B2").value = {
      formula: "COUNTA('数据填报'!A2:A3)",
      result: 0,
    };
    instructions.mergeCells("A4:C4");
    instructions.getCell("A4").value = "其他 Sheet 内容";
    instructions.addTable({
      name: "Requirements",
      ref: "A6",
      headerRow: true,
      columns: [{ name: "项目" }, { name: "要求" }],
      rows: [["提交", "保留全部工作表"]],
    });
    const imageId = workbook.addImage({
      base64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
      extension: "png",
    });
    instructions.addImage(imageId, "D1:E3");
    await workbook.xlsx.writeFile(templatePath);

    const protectedWorkbook = new ExcelJS.Workbook();
    await protectedWorkbook.xlsx.readFile(templatePath);
    await protectedWorkbook.getWorksheet("数据填报")?.protect("template-password", {});
    await protectedWorkbook.xlsx.writeFile(protectedTemplatePath);

    const typeWorkbook = new ExcelJS.Workbook();
    const typeSheet = typeWorkbook.addWorksheet("类型测试");
    ["A2", "B2", "C2", "D2", "E2", "F2", "A3", "C4"].forEach((address) => {
      typeSheet.getCell(address).border = { bottom: { style: "thin" } };
    });
    typeSheet.getCell("A2").numFmt = "@";
    typeSheet.getCell("B2").numFmt = "0.00";
    typeSheet.getCell("C2").numFmt = "0.00%";
    typeSheet.getCell("D2").numFmt = "yyyy-mm-dd";
    typeSheet.getCell("A3").numFmt = "0.00";
    typeSheet.getCell("C4").numFmt = "0.00%";
    await typeWorkbook.xlsx.writeFile(typeTemplatePath);

    const typeZip = await JSZip.loadAsync(await fs.readFile(typeTemplatePath));
    const typeSheetEntry = typeZip.file("xl/worksheets/sheet1.xml");
    if (!typeSheetEntry) throw new Error("missing type worksheet");
    let typeSheetXml = await typeSheetEntry.async("string");
    const numberStyle = typeSheetXml.match(/<c r="B2" s="(\d+)"/)?.[1];
    if (!numberStyle) throw new Error("missing numeric style");
    typeSheetXml = typeSheetXml
      .replace(/(<c r="A3") s="\d+"/, "$1")
      .replace(/<row r="3"([^>]*)>/, (_match, attributes: string) => (
        `<row r="3"${attributes.replace(/\s+(?:s|customFormat)="[^"]*"/g, "")} s="${numberStyle}" customFormat="1">`
      ))
      .replace(/(<c r="E2") s="\d+"/, "$1");
    typeSheetXml = typeSheetXml.includes("<cols>")
      ? typeSheetXml.replace("</cols>", `<col min="5" max="5" style="${numberStyle}"/></cols>`)
      : typeSheetXml.replace("<sheetData>", `<cols><col min="5" max="5" style="${numberStyle}"/></cols><sheetData>`);
    typeZip.file("xl/worksheets/sheet1.xml", typeSheetXml);
    await fs.writeFile(typeTemplatePath, await typeZip.generateAsync({ type: "nodebuffer" }));
  });

  afterAll(async () => {
    await fs.rm(tempRoot, { recursive: true, force: true });
  });

  it("只写目标单元格，并原样保留公式、样式和其他工作表 XML", async () => {
    const inspection = await inspectMinimalXlsxTemplate(templatePath, 0);
    expect(inspection.sheetName).toBe("数据填报");
    expect(inspection.existingRows).toEqual(expect.arrayContaining([2, 3]));
    expect(inspection.formulaLocations).toContain("填表说明!B2");
    expect(inspection.compatibilitySummary).toEqual(expect.objectContaining({
      formulaCount: 1,
      mergeCount: 1,
      dataValidationCount: 1,
      conditionalFormattingCount: 1,
      tableCount: 1,
      imageCount: 1,
      hasWorkbookProtection: false,
    }));

    const writes = [
      { row: 2, column: 1, value: "张三", forceText: false },
      { row: 2, column: 2, value: "00123456", forceText: true },
      { row: 3, column: 1, value: "李四", forceText: false },
      { row: 3, column: 2, value: "12345678", forceText: false },
    ];
    const verification = await exportMinimalXlsx(templatePath, outputPath, 0, writes);
    await exportMinimalXlsx(templatePath, repeatedOutputPath, 0, writes);
    expect(verification).toEqual(expect.objectContaining({
      modifiedCellCount: 4,
      verifiedFormulaCount: 1,
      preservedSheetCount: 1,
      recalculationRequired: true,
    }));
    expect(verification.verifiedComponentCount).toBeGreaterThan(10);

    const [beforeSheet, afterSheet, beforeStyles, afterStyles, beforeInstructions, afterInstructions, workbookXml] = await Promise.all([
      readEntry(templatePath, "xl/worksheets/sheet1.xml"),
      readEntry(outputPath, "xl/worksheets/sheet1.xml"),
      readEntry(templatePath, "xl/styles.xml"),
      readEntry(outputPath, "xl/styles.xml"),
      readEntry(templatePath, "xl/worksheets/sheet2.xml"),
      readEntry(outputPath, "xl/worksheets/sheet2.xml"),
      readEntry(outputPath, "xl/workbook.xml"),
    ]);

    expect(afterSheet).not.toBe(beforeSheet);
    expect(afterSheet).toContain('<c r="A2" s="1" t="inlineStr"><is><t>张三</t></is></c>');
    expect(afterSheet).toContain('<c r="B2" s="1" t="inlineStr"><is><t>00123456</t></is></c>');
    expect(afterSheet).toContain('<c r="B3" s="1" t="inlineStr"><is><t>12345678</t></is></c>');
    expect(afterStyles).toBe(beforeStyles);
    expect(afterInstructions).toBe(beforeInstructions);
    expect(afterInstructions).toContain("COUNTA(&apos;数据填报&apos;!A2:A3)");
    expect(workbookXml).toMatch(/<calcPr\b[^>]*calcMode="auto"[^>]*fullCalcOnLoad="1"[^>]*forceFullCalc="1"/);

    const outputWorkbook = new ExcelJS.Workbook();
    await outputWorkbook.xlsx.readFile(outputPath);
    expect(outputWorkbook.getWorksheet("数据填报")?.getCell("A2").value).toBe("张三");
    expect(outputWorkbook.getWorksheet("数据填报")?.getCell("B2").value).toBe("00123456");
    expect(outputWorkbook.getWorksheet("填表说明")?.getCell("B2").formula).toBe("COUNTA('数据填报'!A2:A3)");
    expect(outputWorkbook.getWorksheet("数据填报")?.getCell("A2").style)
      .toEqual(outputWorkbook.getWorksheet("数据填报")?.getCell("A3").style);
    expect(await fs.readFile(repeatedOutputPath)).toEqual(await fs.readFile(outputPath));
  });

  it("覆盖共享字符串单元格后必须擦除不再被引用的原值", async () => {
    const sharedStringsTemplatePath = path.join(tempRoot, "shared-strings-template.xlsx");
    const sharedStringsOutputPath = path.join(tempRoot, "shared-strings-output.xlsx");
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("数据填报");
    worksheet.getCell("A1").value = "姓名";
    worksheet.getCell("A2").value = "旧姓名";
    worksheet.getCell("B2").value = "保留内容";
    await workbook.xlsx.writeFile(sharedStringsTemplatePath, { useSharedStrings: true });

    await exportMinimalXlsx(
      sharedStringsTemplatePath,
      sharedStringsOutputPath,
      0,
      [{ row: 2, column: 1, value: "新姓名", forceText: false }],
      undefined,
      ["A2"],
    );

    const [beforeSharedStrings, afterSharedStrings] = await Promise.all([
      readEntry(sharedStringsTemplatePath, "xl/sharedStrings.xml"),
      readEntry(sharedStringsOutputPath, "xl/sharedStrings.xml"),
    ]);
    expect(beforeSharedStrings).toContain("旧姓名");
    expect(afterSharedStrings).not.toContain("旧姓名");
    expect(afterSharedStrings).toContain("<si><t>姓名</t></si>");
    expect(afterSharedStrings).toContain("<si><t>保留内容</t></si>");

    const outputWorkbook = new ExcelJS.Workbook();
    await outputWorkbook.xlsx.readFile(sharedStringsOutputPath);
    expect(outputWorkbook.getWorksheet("数据填报")?.getCell("A2").value).toBe("新姓名");
    expect(outputWorkbook.getWorksheet("数据填报")?.getCell("B2").value).toBe("保留内容");
  });

  it("目标行未在模板中预留时拒绝新增行", async () => {
    await expect(exportMinimalXlsx(templatePath, outputPath, 0, [
      { row: 4, column: 1, value: "王五", forceText: false },
    ])).rejects.toThrow("模板未预留第 4 行");
  });

  it("允许在模板末尾追加行并复制上一行样式", async () => {
    const appendOutputPath = path.join(tempRoot, "output-append.xlsx");
    const verification = await exportMinimalXlsx(
      templatePath,
      appendOutputPath,
      0,
      [{ row: 4, column: 1, value: "王五", forceText: false }],
      undefined,
      [],
      true,
    );

    expect(verification.modifiedCellCount).toBe(1);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(appendOutputPath);
    const sheet = workbook.getWorksheet("数据填报");
    expect(sheet?.getCell("A4").value).toBe("王五");
    expect(sheet?.getCell("A4").style).toEqual(sheet?.getCell("A3").style);
  });

  it("只在模板末尾追加，末尾之前缺行仍拒绝", async () => {
    const footerTemplatePath = path.join(tempRoot, "footer-template.xlsx");
    const footerWorkbook = new ExcelJS.Workbook();
    const footerSheet = footerWorkbook.addWorksheet("数据填报");
    footerSheet.getCell("A1").value = "姓名";
    footerSheet.getCell("A2").numFmt = "@";
    footerSheet.getCell("A5").value = "页脚";
    await footerWorkbook.xlsx.writeFile(footerTemplatePath);

    await expect(exportMinimalXlsx(footerTemplatePath, outputPath, 0, [
      { row: 3, column: 1, value: "张三", forceText: false },
    ], undefined, [], true)).rejects.toThrow("不在末尾");
  });

  it("不为缺少目录项的真实多 Sheet 模板新增 ZIP 结构", async () => {
    const verification = await exportMinimalXlsx(
      basicEducationLedgerPath,
      basicEducationLedgerOutputPath,
      1,
      [{ row: 4, column: 2, value: "450000", forceText: true }],
    );
    expect(verification).toEqual(expect.objectContaining({
      modifiedCellCount: 1,
      verifiedFormulaCount: 2,
      preservedSheetCount: 4,
      recalculationRequired: true,
    }));

    const [beforeZip, afterZip] = await Promise.all([
      JSZip.loadAsync(await fs.readFile(basicEducationLedgerPath)),
      JSZip.loadAsync(await fs.readFile(basicEducationLedgerOutputPath)),
    ]);
    expect(Object.keys(afterZip.files).sort()).toEqual(Object.keys(beforeZip.files).sort());
    expect(afterZip.file("xl/worksheets/")).toBeNull();
    expect(await readEntry(basicEducationLedgerOutputPath, "xl/worksheets/sheet2.xml"))
      .toMatch(/<c r="B4" s="\d+" t="inlineStr"><is><t>450000<\/t><\/is><\/c>/);
    expect(await readEntry(basicEducationLedgerOutputPath, "xl/worksheets/sheet5.xml"))
      .toBe(await readEntry(basicEducationLedgerPath, "xl/worksheets/sheet5.xml"));
  });

  it("最终写出时再次检查目标 Sheet 保护状态", async () => {
    await expect(exportMinimalXlsx(protectedTemplatePath, outputPath, 0, [
      { row: 2, column: 1, value: "王五", forceText: false },
    ])).rejects.toThrow("目标工作表已启用保护");
  });

  it("按模板单元格、行和列样式决定文本或数值写入类型", async () => {
    const writes = [
      { row: 2, column: 1, value: "1234567", forceText: false },
      { row: 2, column: 2, value: "92.5", forceText: false },
      { row: 2, column: 3, value: "92%", forceText: false },
      { row: 2, column: 4, value: "2026-09-01", forceText: false },
      { row: 2, column: 5, value: "77", forceText: false },
      { row: 2, column: 6, value: "123456789012345678", forceText: false },
      { row: 3, column: 1, value: "88", forceText: false },
      { row: 4, column: 3, value: "92", forceText: false },
    ];
    const decisions = await inspectMinimalXlsxWriteTypes(typeTemplatePath, 0, writes);

    expect(decisions).toEqual(expect.arrayContaining([
      expect.objectContaining({ address: "A2", formatKind: "text", writeAs: "text" }),
      expect.objectContaining({ address: "B2", formatKind: "number", writeAs: "number", numberValue: "92.5" }),
      expect.objectContaining({ address: "C2", formatKind: "percentage", writeAs: "number", numberValue: "0.92" }),
      expect.objectContaining({ address: "D2", formatKind: "date", writeAs: "text", warningCode: "DATE_TEXT_FALLBACK" }),
      expect.objectContaining({ address: "E2", styleSource: "column", formatKind: "number", writeAs: "number" }),
      expect.objectContaining({ address: "F2", formatKind: "general", writeAs: "text" }),
      expect.objectContaining({ address: "A3", styleSource: "row", formatKind: "number", writeAs: "number" }),
      expect.objectContaining({ address: "C4", formatKind: "percentage", writeAs: "text", warningCode: "PERCENTAGE_TEXT_FALLBACK" }),
    ]));

    await exportMinimalXlsx(typeTemplatePath, typeOutputPath, 0, writes);
    const outputSheetXml = await readEntry(typeOutputPath, "xl/worksheets/sheet1.xml");
    expect(outputSheetXml).toContain('<c r="A2" s="1" t="inlineStr"><is><t>1234567</t></is></c>');
    expect(outputSheetXml).toMatch(/<c r="B2" s="\d+"><v>92\.5<\/v><\/c>/);
    expect(outputSheetXml).toMatch(/<c r="C2" s="\d+"><v>0\.92<\/v><\/c>/);
    expect(outputSheetXml).toMatch(/<c r="D2" s="\d+" t="inlineStr"><is><t>2026-09-01<\/t><\/is><\/c>/);
    expect(outputSheetXml).toMatch(/<c r="F2" s="\d+" t="inlineStr"><is><t>123456789012345678<\/t><\/is><\/c>/);
  });

  it("手机号等长数字即使目标列是数值格式也按文本写入", async () => {
    const decisions = await inspectMinimalXlsxWriteTypes(typeTemplatePath, 0, [
      { row: 2, column: 2, value: "13800138000", forceText: false },
    ]);

    expect(decisions).toEqual([
      expect.objectContaining({ address: "B2", writeAs: "text" }),
    ]);
  });

  it("已有行补建无样式单元格时生成合法 XML 并通过保真校验", async () => {
    const sparsePath = path.join(tempRoot, "sparse-unstyled.xlsx");
    const sparseOutputPath = path.join(tempRoot, "sparse-unstyled-output.xlsx");
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("数据");
    sheet.getCell("A1").value = "姓名";
    sheet.getCell("A2").value = "张三";
    await workbook.xlsx.writeFile(sparsePath);

    await exportMinimalXlsx(sparsePath, sparseOutputPath, 0, [
      { row: 2, column: 2, value: "99", forceText: false },
    ]);

    const sheetXml = await readEntry(sparseOutputPath, "xl/worksheets/sheet1.xml");
    expect(sheetXml).toContain('<c r="B2"><v>99</v></c>');
    const outputWorkbook = new ExcelJS.Workbook();
    await outputWorkbook.xlsx.readFile(sparseOutputPath);
    expect(outputWorkbook.getWorksheet("数据")?.getCell("B2").value).toBe(99);
  });

  it("前导零编码即使在数值格式列中也按文本写入", async () => {
    const decisions = await inspectMinimalXlsxWriteTypes(typeTemplatePath, 0, [
      { row: 2, column: 2, value: "00123", forceText: false },
    ]);

    expect(decisions).toEqual([
      expect.objectContaining({ address: "B2", writeAs: "text" }),
    ]);

    const leadingZeroOut = path.join(tempRoot, "leading-zero-out.xlsx");
    await exportMinimalXlsx(typeTemplatePath, leadingZeroOut, 0, [
      { row: 2, column: 2, value: "00123", forceText: false },
    ]);
    const sheetXml = await readEntry(leadingZeroOut, "xl/worksheets/sheet1.xml");
    expect(sheetXml).toContain('t="inlineStr"><is><t>00123</t></is></c>');
  });

  it("损坏或非 ZIP 的 xlsx 模板返回明确中文错误", async () => {
    const brokenPath = path.join(tempRoot, "broken.xlsx");
    await fs.writeFile(brokenPath, "not a valid xlsx file", "utf8");
    await expect(inspectMinimalXlsxTemplate(brokenPath, 0)).rejects.toThrow(
      "模板文件已损坏或不是有效的 .xlsx 文件，请检查文件后重试",
    );
  });
});
