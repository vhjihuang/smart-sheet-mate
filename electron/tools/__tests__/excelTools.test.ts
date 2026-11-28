import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { configureTemplateProfileService, runTool, TOOL_DEFINITIONS } from "../excelTools";
import { TemplateProfileService } from "../../services/templateProfileService";

let tempDirectory: string;
let sourcePath: string;
let templatePath: string;

const planArgs = () => ({
  sourcePath,
  templatePath,
  sourceSheetIndex: 1,
  sourceHeaderStartRow: 1,
  sourceHeaderEndRow: 1,
  sourceDataStartRow: 2,
  templateSheetIndex: 1,
  templateHeaderStartRow: 3,
  templateHeaderEndRow: 3,
  templateDataStartRow: 4,
  mappings: [
    { targetColId: "col-0", targetName: "序号", sourceId: "src-0" },
    { targetColId: "col-1", targetName: "姓名", sourceId: "src-1" },
    { targetColId: "col-2", targetName: "身份证号", sourceId: "src-2", forceText: true },
    { targetColId: "col-3", targetName: "班级", sourceId: "src-3" },
  ],
});

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-tools-"));
  sourcePath = path.join(tempDirectory, "花名册.xlsx");
  templatePath = path.join(tempDirectory, "登记表.xlsx");

  const sourceBook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(sourceBook, XLSX.utils.aoa_to_sheet([
    ["编号", "学生姓名", "证件号码", "班级"],
    ["1", "张三", "990000201201010011", "七(1)班"],
    ["2", "李四", "990000201202020022", "七(1)班"],
  ]), "花名册");
  XLSX.writeFile(sourceBook, sourcePath, { bookType: "xlsx" });

  const templateBook = new ExcelJS.Workbook();
  const sheet = templateBook.addWorksheet("七年级登记");
  sheet.mergeCells("A1:D1");
  sheet.getCell("A1").value = "七年级学生信息登记表";
  ["序号", "姓名", "身份证号", "班级"].forEach((value, index) => {
    sheet.getCell(3, index + 1).value = value;
  });
  for (let row = 4; row <= 8; row += 1) {
    for (let column = 1; column <= 4; column += 1) {
      sheet.getCell(row, column).border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    }
  }
  await templateBook.xlsx.writeFile(templatePath);
});

afterEach(async () => {
  configureTemplateProfileService(null);
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("excelTools", () => {
  it("读取源文件结构时对长编号样例脱敏", async () => {
    const result = await runTool("get_source_columns", { sourcePath });

    expect(result.ok).toBe(true);
    expect((result.columns as Array<{ label: string }>).map((column) => column.label))
      .toEqual(["编号", "学生姓名", "证件号码", "班级"]);
    expect((result.samples as string[][])[0][2]).toBe("990000****0011");
  });

  it("计划通过后返回导出请求，且 Agent 工具集中不再暴露导出", async () => {
    const plan = await runTool("inspect_export_plan", planArgs());
    expect(plan.ok).toBe(true);
    expect(plan.canExport).toBe(true);
    expect(plan.exportRequest).toMatchObject({ planToken: plan.planToken });

    expect(TOOL_DEFINITIONS.map((item) => item.name)).not.toContain("export_with_plan");
    expect(await runTool("export_with_plan", {})).toMatchObject({ ok: false });
  });

  it("匹配工具已注册，并只返回统计而不返回原始值", async () => {
    const names = TOOL_DEFINITIONS.map((item) => item.name);
    expect(names).toContain("inspect_match_keys");
    expect(names).toContain("preview_student_match");

    const inspection = await runTool("inspect_match_keys", {
      ...planArgs(),
      keys: [{
        id: "key-id",
        fields: [{ sourceId: "src-2", targetColId: "col-2", kind: "unique_id" }],
      }],
    });

    expect(inspection.ok).toBe(true);
    const serialized = JSON.stringify(inspection);
    expect(serialized).not.toContain("990000201201010011");
    expect(serialized).not.toContain("张三");
  });

  it("自动识别标题行、表头行和编号辅助行", async () => {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([
      ["某校学生台账"],
      ["序号", "学生姓名", "班级", "性别"],
      ["1*", "2*", "3*", "4*"],
      ["1", "张三", "一班", "男"],
      ["2", "李四", "二班", "女"],
    ]), "台账");
    XLSX.writeFile(book, sourcePath, { bookType: "xlsx" });

    const result = await runTool("get_source_columns", { sourcePath });

    expect(result.headerRows).toEqual({ start: 2, end: 2 });
    expect(result.dataStartRow).toBe(4);
    expect(result.dataRowCount).toBe(2);
    expect(result.structure).toMatchObject({
      detectedHeaderStartRow: 2,
      detectedDataStartRow: 4,
      skippedRows: [{ rowNumber: 3, reason: "numbering-helper" }],
    });
  });

  it("表头或数据起始行传错时给出修正建议", async () => {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([
      ["某校学生台账"],
      ["序号", "学生姓名", "班级", "性别"],
      ["1*", "2*", "3*", "4*"],
      ["1", "张三", "一班", "男"],
    ]), "台账");
    XLSX.writeFile(book, sourcePath, { bookType: "xlsx" });

    const result = await runTool("get_source_columns", {
      sourcePath,
      sourceHeaderStartRow: 1,
      sourceHeaderEndRow: 1,
      sourceDataStartRow: 3,
    });

    expect(result.dataStartRow).toBe(4);
    const warnings = (result.structure as { warnings: Array<{ code: string }> }).warnings;
    expect(warnings.map(({ code }) => code)).toEqual(expect.arrayContaining([
      "HEADER_ROW_LOOKS_WRONG",
      "DATA_START_ROW_SKIPPED_NON_DATA",
    ]));
  });

  it("没有模板档案时只返回列名，不猜列语义", async () => {
    const fixture = path.join(
      process.cwd(),
      "fixtures/template-corpus/real-2026-summary/template-partial.xls",
    );

    const result = await runTool("get_template_structure", {
      templatePath: fixture,
      templateSheetIndex: 1,
      templateHeaderStartRow: 3,
      templateHeaderEndRow: 3,
      templateDataStartRow: 4,
    });

    expect(result.profile).toEqual({ matched: false });
    expect(result.profileMappings).toEqual([]);
    const columns = result.targetColumns as Array<Record<string, unknown>>;
    expect(columns.length).toBeGreaterThan(0);
    for (const column of columns) {
      expect(typeof column.targetName).toBe("string");
      expect(column).not.toHaveProperty("action");
      expect(column).not.toHaveProperty("rule");
    }
  });

  it("模板档案命中时直接返回确认过的映射", async () => {
    const fixture = path.join(
      process.cwd(),
      "fixtures/template-corpus/real-2026-summary/template-partial.xls",
    );
    const service = new TemplateProfileService(path.join(tempDirectory, "profiles"));
    await service.saveFromMappings(
      {
        templatePath: fixture,
        sheetIndex: 0,
        headerStartRow: 3,
        headerEndRow: 3,
        dataStartRow: 4,
      },
      [
        { targetColId: "col-6", sourceId: "src-3", steps: [{ type: "PREFIX", params: { text: "G" } }] },
        { targetColId: "col-7", sourceId: "src-3", steps: [{ type: "ID_BIRTHDATE", params: {} }] },
      ],
    );
    configureTemplateProfileService(service);

    const result = await runTool("get_template_structure", {
      templatePath: fixture,
      templateSheetIndex: 1,
      templateHeaderStartRow: 3,
      templateHeaderEndRow: 3,
      templateDataStartRow: 4,
    });

    expect(result.profile).toMatchObject({ matched: true });
    expect((result.profileMappings as Array<{ targetColId: string }>).map((mapping) => mapping.targetColId))
      .toEqual(["col-0", "col-5", "col-6", "col-7", "col-8"]);

    const columns = result.targetColumns as Array<{ targetColId: string; action: string; skipReason?: string }>;
    expect(columns.find((column) => column.targetColId === "col-6")).toMatchObject({ action: "derive" });
    expect(columns.find((column) => column.targetColId === "col-0")).toMatchObject({ action: "derive" });
    expect(columns.find((column) => column.targetColId === "col-5")).toMatchObject({ action: "derive" });
    expect(columns.find((column) => column.targetColId === "col-8")).toMatchObject({ action: "derive" });
  });

  it("真实 .xls 合并标题行不应被识别为表头", async () => {
    const summaryFixture = path.join(
      process.cwd(),
      "fixtures/template-corpus/real-2026-summary/template-partial.xls",
    );
    const registrationFixture = path.join(
      process.cwd(),
      "fixtures/template-corpus/real-2025-registration/template-partial.xls",
    );

    const summary = await runTool("get_source_columns", { sourcePath: summaryFixture, sampleRowCount: 1 });
    expect(summary.headerRows).toEqual({ start: 3, end: 3 });
    expect(summary.dataStartRow).toBe(4);
    expect(summary.structure.detectedHeaderStartRow).toBe(3);

    const registration = await runTool("get_source_columns", {
      sourcePath: registrationFixture,
      sampleRowCount: 1,
    });
    expect(registration.headerRows).toEqual({ start: 5, end: 5 });
    expect(registration.dataStartRow).toBe(6);
    expect(registration.structure.detectedHeaderStartRow).toBe(5);
  });

  it("重复列名要显式提示，不能只按列名映射", async () => {
    const duplicatePath = path.join(tempDirectory, "重复表头.xlsx");
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([
      ["序号", "姓名", "身份证号", "姓名"],
      [1, "张三", "990000201201010011", "李四"],
    ]), "登记");
    XLSX.writeFile(book, duplicatePath, { bookType: "xlsx" });

    const result = await runTool("get_template_structure", {
      templatePath: duplicatePath,
      templateSheetIndex: 1,
      templateHeaderStartRow: 1,
      templateHeaderEndRow: 1,
      templateDataStartRow: 2,
    });

    const warnings = result.headerWarnings as Array<Record<string, unknown>>;
    expect(warnings).toEqual(expect.arrayContaining([
      expect.objectContaining({
        code: "DUPLICATE_HEADER_NAME",
        targetName: "姓名",
        columnIndexes: [1, 3],
      }),
    ]));

    const columns = result.targetColumns as Array<{ targetColId: string; targetName: string }>;
    expect(columns.filter((column) => column.targetName === "姓名").map((column) => column.targetColId))
      .toEqual(["col-1", "col-3"]);
  });

  it("工作表序号越界时返回明确错误而不是抛异常", async () => {
    const result = await runTool("get_template_structure", {
      templatePath,
      templateSheetIndex: 99,
    });

    expect(result.ok).toBe(false);
    expect(String(result.error)).toContain("不存在");
  });

  it("模板文件不存在时返回友好错误", async () => {
    const result = await runTool("get_template_structure", {
      templatePath: path.join(tempDirectory, "不存在.xlsx"),
      templateSheetIndex: 0,
    });

    expect(result.ok).toBe(false);
    expect(String(result.error)).not.toContain("ENOENT");
  });
});
