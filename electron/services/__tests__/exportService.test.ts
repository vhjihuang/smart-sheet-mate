import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { runTool } from "../../tools/excelTools";
import { executeExport } from "../exportService";
import { inspectExportPlan } from "../exportPlanner";
import { buildExportPayload } from "../exportRequest";
import type { ExportRequest } from "../../../shared/exportPlan";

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

const createRequest = async (): Promise<ExportRequest> => {
  const plan = await runTool("inspect_export_plan", planArgs());
  expect(plan.ok).toBe(true);
  return plan.exportRequest as ExportRequest;
};

const createAuthorizedRequest = async (): Promise<ExportRequest> => {
  const request = await createRequest();
  const response = await inspectExportPlan(buildExportPayload({ ...request, overwriteAuthorized: true }));
  expect(response.Status).toBe(1);
  return { ...request, planToken: response.Plan?.planToken ?? "", overwriteAuthorized: true };
};

const fillTemplateDataRow = async (): Promise<void> => {
  const templateBook = new ExcelJS.Workbook();
  await templateBook.xlsx.readFile(templatePath);
  const sheet = templateBook.getWorksheet("七年级登记");
  if (!sheet) throw new Error("模板缺少目标工作表");
  ["1", "旧姓名", "990000201201010099", "旧班级"].forEach((value, index) => {
    sheet.getCell(4, index + 1).value = value;
  });
  await templateBook.xlsx.writeFile(templatePath);
};

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-export-"));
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
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("exportService", () => {
  it("按用户确认的请求写出保真结果", async () => {
    const request = await createRequest();
    const outputPath = path.join(tempDirectory, "结果.xlsx");

    const result = await executeExport(request, outputPath);
    expect(result.ok).toBe(true);
    expect(result.modifiedCellCount).toBeGreaterThan(0);

    const outputBook = XLSX.read(await fs.readFile(outputPath), { type: "buffer", raw: false });
    const outputSheet = outputBook.Sheets[outputBook.SheetNames[0]];
    const firstRow = [0, 1, 2, 3].map((column) => (
      String(outputSheet[XLSX.utils.encode_cell({ r: 3, c: column })]?.v ?? "")
    ));
    expect(firstRow).toEqual(["1", "张三", "990000201201010011", "七(1)班"]);
  });

  it("从字节一致的工作副本导出时计划凭证仍然有效", async () => {
    const request = await createRequest();
    const workingCopyPath = path.join(tempDirectory, "working-copy.xlsx");
    await fs.copyFile(templatePath, workingCopyPath);

    const result = await executeExport(
      { ...request, templatePath: workingCopyPath },
      path.join(tempDirectory, "工作副本导出.xlsx"),
    );
    expect(result.ok).toBe(true);
  });

  it("目标区已有内容时默认拒绝导出", async () => {
    await fillTemplateDataRow();
    const request = await createRequest();

    const result = await executeExport(request, path.join(tempDirectory, "默认.xlsx"));

    expect(result.ok).toBe(false);
    expect(result.issues).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "TARGET_CELLS_NOT_EMPTY" }),
    ]));
  });

  it("用户授权覆盖后导出并列出被覆盖单元格", async () => {
    await fillTemplateDataRow();
    const request = await createAuthorizedRequest();
    const outputPath = path.join(tempDirectory, "授权覆盖.xlsx");

    const result = await executeExport(request, outputPath);

    expect(result.ok).toBe(true);
    expect(result.overwrittenCells).toEqual(expect.arrayContaining(["A4", "B4", "C4", "D4"]));

    const outputBook = XLSX.read(await fs.readFile(outputPath), { type: "buffer", raw: false });
    const outputSheet = outputBook.Sheets[outputBook.SheetNames[0]];
    const firstRow = [0, 1, 2, 3].map((column) => (
      String(outputSheet[XLSX.utils.encode_cell({ r: 3, c: column })]?.v ?? "")
    ));
    expect(firstRow).toEqual(["1", "张三", "990000201201010011", "七(1)班"]);
  });

  it("计划失效后拒绝导出", async () => {
    const request = await createRequest();
    const result = await executeExport(
      { ...request, planToken: "0".repeat(64) },
      path.join(tempDirectory, "伪造.xlsx"),
    );
    expect(result.ok).toBe(false);
  });

  it("拒绝覆盖模板自身", async () => {
    const request = await createRequest();
    const result = await executeExport(request, templatePath);
    expect(result.ok).toBe(false);
  });

  it("拒绝覆盖源文件", async () => {
    const request = await createRequest();
    const result = await executeExport(request, sourcePath);
    expect(result.ok).toBe(false);
  });

  it("拒绝与模板不一致的扩展名", async () => {
    const request = await createRequest();
    const result = await executeExport(request, path.join(tempDirectory, "结果.xls"));
    expect(result.ok).toBe(false);
  });
});
