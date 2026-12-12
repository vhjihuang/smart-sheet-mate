import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { WorkspaceService, type WorkspaceInfo } from "../workspaceService";
import { applyMatchResolutions, findLastReservedRow } from "../matchWriteService";
import { previewStudentMatch } from "../matchingService";
import type { MatchContext, MatchResolutionMap } from "../../../shared/studentMatch";
import type { ExportMapping } from "../../../shared/exportPlan";

let tempDirectory: string;
let sourcePath: string;
let targetPath: string;
let workspaceService: WorkspaceService;
let workspace: WorkspaceInfo;

const mappings: ExportMapping[] = [
  { targetColId: "col-0", targetName: "学号", sourceId: "src-0" },
  { targetColId: "col-1", targetName: "姓名", sourceId: "src-1" },
  { targetColId: "col-2", targetName: "班级", sourceId: "src-2" },
  { targetColId: "col-3", targetName: "身份证号", sourceId: "src-3", forceText: true },
];

const context: MatchContext = {
  input: {
    sourcePath: "",
    targetPath: "",
    sourceSheetIndex: 1,
    sourceHeaderStartRow: 1,
    sourceHeaderEndRow: 1,
    sourceDataStartRow: 2,
    targetSheetIndex: 1,
    targetHeaderStartRow: 3,
    targetHeaderEndRow: 3,
    targetDataStartRow: 4,
  },
  keys: [{
    id: "key-id",
    fields: [{ sourceId: "src-0", targetColId: "col-0", kind: "unique_id", label: "学号" }],
  }],
  mappings,
  savedAt: "2026-01-01T00:00:00.000Z",
};

const resolution = (sourceRow: number, action: MatchResolutionMap[string]["action"], targetRow?: number) => ({
  sourceRow,
  action,
  targetRow,
  updatedAt: "2026-01-01T00:00:00.000Z",
});

const readCell = async (filePath: string, row: number, column: number): Promise<string> => {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(filePath);
  return String(book.worksheets[0].getCell(row, column).value ?? "");
};

const readXlsCell = async (filePath: string, row: number, column: number): Promise<string> => {
  const book = XLSX.readFile(filePath);
  const sheet = book.Sheets[book.SheetNames[0]];
  const cell = sheet?.[XLSX.utils.encode_cell({ r: row - 1, c: column - 1 })];
  return String(cell?.v ?? "");
};

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-match-write-"));
  sourcePath = path.join(tempDirectory, "source.xlsx");
  targetPath = path.join(tempDirectory, "target.xlsx");

  const sourceBook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(sourceBook, XLSX.utils.aoa_to_sheet([
    ["学号", "姓名", "班级", "身份证号"],
    ["S001", "张三", "一班", "990001"],
    ["S002", "李四", "一班", "990002"],
    ["S003", "王五", "二班", "990003"],
    ["S004", "赵六", "二班", "990004"],
  ]), "花名册");
  XLSX.writeFile(sourceBook, sourcePath, { bookType: "xlsx" });

  const targetBook = new ExcelJS.Workbook();
  const sheet = targetBook.addWorksheet("登记表");
  sheet.mergeCells("A1:D1");
  sheet.getCell("A1").value = "学生登记表";
  ["学号", "姓名", "班级", "身份证号"].forEach((value, index) => {
    sheet.getCell(3, index + 1).value = value;
  });
  ["S001", "张三", "一班", "990001"].forEach((value, index) => {
    sheet.getCell(4, index + 1).value = value;
  });
  ["S002", "李四四", "一班", "990002"].forEach((value, index) => {
    sheet.getCell(5, index + 1).value = value;
  });
  ["S005", "钱七", "二班", "990005"].forEach((value, index) => {
    sheet.getCell(6, index + 1).value = value;
  });
  for (let row = 4; row <= 10; row += 1) {
    for (let column = 1; column <= 4; column += 1) {
      sheet.getCell(row, column).border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    }
  }
  await targetBook.xlsx.writeFile(targetPath);

  workspaceService = new WorkspaceService(path.join(tempDirectory, "workspaces"));
  workspace = await workspaceService.ensure("task-1", sourcePath, targetPath);
  context.input.sourcePath = sourcePath;
  context.input.targetPath = targetPath;
});

afterEach(async () => {
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("matchWriteService", () => {
  it(".xls 按实际映射列计算预留行", async () => {
    const fixture = path.resolve("fixtures/template-corpus/real-2025-registration/template-partial.xls");

    expect(await findLastReservedRow(fixture, 0, [1, 2, 3, 4, 5, 6, 7, 8], 11)).toBe(20);
    expect(await findLastReservedRow(fixture, 0, [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13], 11)).toBe(71);
    expect(await findLastReservedRow(fixture, 0, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14], 11)).toBe(20);
  });

  it(".xls 可以把新学生写入预留行", async () => {
    const fixture = path.resolve("fixtures/template-corpus/real-2025-registration/template-partial.xls");
    const xlsSourcePath = path.join(tempDirectory, "xls-source.xlsx");
    const sourceBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(sourceBook, XLSX.utils.aoa_to_sheet([
      ["序号", "学校名称", "学校类型", "学校所属乡镇", "所在年级班级", "学生姓名", "身份证号", "性别"],
      [6, "新学校", "初中", "新镇", "2025年级1班", "新学生", "990000201206060066", "男"],
    ]), "花名册");
    XLSX.writeFile(sourceBook, xlsSourcePath, { bookType: "xlsx" });

    const xlsWorkspace = await workspaceService.ensure("task-xls", xlsSourcePath, fixture);
    const xlsContext: MatchContext = {
      input: {
        sourcePath: xlsSourcePath,
        targetPath: fixture,
        sourceSheetIndex: 1,
        sourceHeaderStartRow: 1,
        sourceHeaderEndRow: 1,
        sourceDataStartRow: 2,
        targetSheetIndex: 1,
        targetHeaderStartRow: 5,
        targetHeaderEndRow: 5,
        targetDataStartRow: 6,
      },
      keys: [{
        id: "key-id",
        fields: [{ sourceId: "src-6", targetColId: "col-6", kind: "unique_id", label: "身份证号" }],
      }],
      mappings: [
        { targetColId: "col-0", targetName: "序号", sourceId: "src-0" },
        { targetColId: "col-1", targetName: "学校名称", sourceId: "src-1" },
        { targetColId: "col-2", targetName: "学校类型", sourceId: "src-2" },
        { targetColId: "col-3", targetName: "学校所属乡镇", sourceId: "src-3" },
        { targetColId: "col-4", targetName: "所在年级班级", sourceId: "src-4" },
        { targetColId: "col-5", targetName: "学生姓名", sourceId: "src-5" },
        { targetColId: "col-6", targetName: "身份证号", sourceId: "src-6", forceText: true },
        { targetColId: "col-7", targetName: "性别", sourceId: "src-7" },
      ],
      savedAt: "2026-01-01T00:00:00.000Z",
    };

    const result = await applyMatchResolutions(xlsWorkspace, xlsContext, {
      "2": resolution(2, "new"),
    });

    expect(result.ok, result.error).toBe(true);
    expect(result.appendedRowCount).toBe(1);
    expect(await readXlsCell(xlsWorkspace.workingCopyPath, 11, 1)).toBe("6");
    expect(await readXlsCell(xlsWorkspace.workingCopyPath, 11, 2)).toBe("新学校");
    expect(await readXlsCell(xlsWorkspace.workingCopyPath, 11, 6)).toBe("新学生");
    expect(await readXlsCell(xlsWorkspace.workingCopyPath, 11, 7)).toBe("990000201206060066");
    expect(await readXlsCell(fixture, 11, 6)).toBe("");
  });

  it("按人工裁决更新已有行、新增预留行，并保持目标原表不变", async () => {
    const resolutions: MatchResolutionMap = {
      "2": resolution(2, "choose", 4),
      "3": resolution(3, "confirm", 5),
      "4": resolution(4, "ignore"),
      "5": resolution(5, "new"),
    };

    const result = await applyMatchResolutions(workspace, context, resolutions);

    expect(result.ok, result.error).toBe(true);
    expect(result.updatedRowCount).toBe(1);
    expect(result.appendedRowCount).toBe(1);
    expect(result.writtenCellCount).toBeGreaterThan(0);

    expect(await readCell(workspace.workingCopyPath, 5, 2)).toBe("李四");
    expect(await readCell(workspace.workingCopyPath, 7, 1)).toBe("S004");
    expect(await readCell(workspace.workingCopyPath, 7, 2)).toBe("赵六");

    expect(await readCell(targetPath, 5, 2)).toBe("李四四");
    expect(await readCell(targetPath, 7, 1)).toBe("");
    expect(await readCell(workspace.targetOriginalPath, 5, 2)).toBe("李四四");

    expect(result.resolutions?.["5"]?.appliedTargetRow).toBe(7);
    expect(result.resolutions?.["3"]?.appliedAt).toBeTruthy();
    expect(result.backupPath && await fs.access(result.backupPath).then(() => true, () => false)).toBe(true);
  });

  it("人工改值优先写入，即使映射值与原值一致", async () => {
    const resolutions: MatchResolutionMap = {
      "2": {
        ...resolution(2, "choose", 4),
        cellOverrides: { "col-1": "张叁", "col-2": "三班" },
      },
      "3": resolution(3, "confirm", 5),
      "4": resolution(4, "ignore"),
      "5": resolution(5, "new"),
    };

    const result = await applyMatchResolutions(workspace, context, resolutions);

    expect(result.ok, result.error).toBe(true);
    expect(await readCell(workspace.workingCopyPath, 4, 2)).toBe("张叁");
    expect(await readCell(workspace.workingCopyPath, 4, 3)).toBe("三班");
    expect(await readCell(targetPath, 4, 2)).toBe("张三");
  });

  it(".xls 覆盖文本后擦除 SST 里的旧值", async () => {
    const xlsSourcePath = path.join(tempDirectory, "sst-source.xlsx");
    const sourceBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(sourceBook, XLSX.utils.aoa_to_sheet([
      ["学号", "姓名"],
      ["S001", "新姓名测试"],
    ]), "花名册");
    XLSX.writeFile(sourceBook, xlsSourcePath, { bookType: "xlsx" });

    const xlsTargetPath = path.join(tempDirectory, "sst-target.xls");
    const targetBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(targetBook, XLSX.utils.aoa_to_sheet([
      ["学号", "姓名"],
      ["S001", "旧姓名测试"],
      ["", ""],
    ]), "登记表");
    XLSX.writeFile(targetBook, xlsTargetPath, { bookType: "biff8" });

    const sstWorkspace = await workspaceService.ensure("task-sst", xlsSourcePath, xlsTargetPath);
    const sstContext: MatchContext = {
      input: {
        sourcePath: xlsSourcePath,
        targetPath: xlsTargetPath,
        sourceSheetIndex: 1,
        sourceHeaderStartRow: 1,
        sourceHeaderEndRow: 1,
        sourceDataStartRow: 2,
        targetSheetIndex: 1,
        targetHeaderStartRow: 1,
        targetHeaderEndRow: 1,
        targetDataStartRow: 2,
      },
      keys: [{
        id: "key-id",
        fields: [{ sourceId: "src-0", targetColId: "col-0", kind: "unique_id", label: "学号" }],
      }],
      mappings: [
        { targetColId: "col-0", targetName: "学号", sourceId: "src-0" },
        { targetColId: "col-1", targetName: "姓名", sourceId: "src-1" },
      ],
      savedAt: "2026-01-01T00:00:00.000Z",
    };

    const result = await applyMatchResolutions(sstWorkspace, sstContext, {
      "2": resolution(2, "confirm", 2),
    });

    expect(result.ok, result.error).toBe(true);
    const bytes = await fs.readFile(sstWorkspace.workingCopyPath);
    expect(bytes.includes(Buffer.from("旧姓名测试", "utf16le"))).toBe(false);
    expect(bytes.includes(Buffer.from("新姓名测试", "utf16le"))).toBe(true);
    expect(await readXlsCell(sstWorkspace.workingCopyPath, 2, 2)).toBe("新姓名测试");
  });

  it("没有预留行时可在 .xlsx 末尾追加新学生并复制样式", async () => {
    const appendTargetPath = path.join(tempDirectory, "target-append.xlsx");
    const appendBook = new ExcelJS.Workbook();
    const appendSheet = appendBook.addWorksheet("登记表");
    appendSheet.mergeCells("A1:D1");
    appendSheet.getCell("A1").value = "学生登记表";
    ["学号", "姓名", "班级", "身份证号"].forEach((value, index) => {
      appendSheet.getCell(3, index + 1).value = value;
    });
    [["S001", "张三", "一班", "990001"], ["S002", "李四四", "一班", "990002"]]
      .forEach((values, rowIndex) => {
        values.forEach((value, columnIndex) => {
          appendSheet.getCell(4 + rowIndex, columnIndex + 1).value = value;
        });
      });
    for (let row = 4; row <= 5; row += 1) {
      for (let column = 1; column <= 4; column += 1) {
        appendSheet.getCell(row, column).border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" },
        };
      }
    }
    await appendBook.xlsx.writeFile(appendTargetPath);

    const appendWorkspace = await workspaceService.ensure("task-append", sourcePath, appendTargetPath);
    const appendContext: MatchContext = {
      ...context,
      input: { ...context.input, targetPath: appendTargetPath },
    };
    const result = await applyMatchResolutions(appendWorkspace, appendContext, {
      "2": resolution(2, "choose", 4),
      "3": resolution(3, "confirm", 5),
      "4": resolution(4, "new"),
      "5": resolution(5, "new"),
    });

    expect(result.ok, result.error).toBe(true);
    expect(result.appendedRowCount).toBe(2);
    expect(await readCell(appendWorkspace.workingCopyPath, 6, 1)).toBe("S003");
    expect(await readCell(appendWorkspace.workingCopyPath, 7, 1)).toBe("S004");
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(appendWorkspace.workingCopyPath);
    const sheet = workbook.worksheets[0];
    expect(sheet.getCell(6, 1).style).toEqual(sheet.getCell(5, 1).style);
    expect(await readCell(appendTargetPath, 6, 1)).toBe("");
  });

  it("同一批处理结果重复应用不会重复新增", async () => {
    const resolutions: MatchResolutionMap = {
      "2": resolution(2, "choose", 4),
      "3": resolution(3, "confirm", 5),
      "4": resolution(4, "ignore"),
      "5": resolution(5, "new"),
    };
    const first = await applyMatchResolutions(workspace, context, resolutions);
    expect(first.ok, first.error).toBe(true);

    const second = await applyMatchResolutions(workspace, context, first.resolutions ?? resolutions);
    expect(second.ok).toBe(true);
    expect(second.appendedRowCount).toBe(0);
    expect(await readCell(workspace.workingCopyPath, 8, 1)).toBe("");
  });

  it("仍有未处理行时拒绝写入", async () => {
    const resolutions: MatchResolutionMap = {
      "2": resolution(2, "choose", 4),
      "4": resolution(4, "ignore"),
    };

    const result = await applyMatchResolutions(workspace, context, resolutions);

    expect(result.ok).toBe(false);
    expect(result.error).toContain("未处理");
    expect(await readCell(workspace.workingCopyPath, 5, 2)).toBe("李四四");
  });

  it("身份证不是 18 位时派生列为空，并返回人工提示", async () => {
    const badSourcePath = path.join(tempDirectory, "bad-source.xlsx");

    const sourceBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(sourceBook, XLSX.utils.aoa_to_sheet([
      ["学号", "姓名", "班级", "身份证号"],
      ["S001", "李烨杨", "一班", "45021201104110838"],
    ]), "花名册");
    XLSX.writeFile(sourceBook, badSourcePath, { bookType: "xlsx" });

    const badWorkspace = await workspaceService.ensure("task-bad-id", badSourcePath, targetPath);
    const badContext: MatchContext = {
      ...context,
      input: {
        ...context.input,
        sourcePath: badSourcePath,
        targetPath,
      },
      mappings: [
        { targetColId: "col-0", targetName: "学号", sourceId: "src-0" },
        { targetColId: "col-1", targetName: "姓名", sourceId: "src-1" },
        { targetColId: "col-2", targetName: "班级", sourceId: "src-2" },
        {
          targetColId: "col-3",
          targetName: "出生日期",
          sourceId: "src-3",
          steps: [{ type: "ID_BIRTHDATE", params: {} }],
        },
      ],
    };

    const result = await applyMatchResolutions(badWorkspace, badContext, {
      "2": resolution(2, "choose", 4),
    });

    expect(result.ok, result.error).toBe(true);
    expect(result.warnings?.length).toBe(1);
    expect(result.warnings?.[0]).toContain("李*杨");
    expect(result.warnings?.[0]).toContain("450212****0838");
    expect(result.message).toContain("需要人工核对");
  });

  it("固定值和序号映射不静默覆盖目标已有不同内容，并在预览中标记冲突", async () => {
    const conflictTargetPath = path.join(tempDirectory, "target-fixed-conflict.xlsx");
    const targetBook = new ExcelJS.Workbook();
    const sheet = targetBook.addWorksheet("登记表");
    sheet.getCell("A1").value = "学生登记表";
    ["序号", "学号", "姓名", "民族"].forEach((value, index) => {
      sheet.getCell(3, index + 1).value = value;
    });
    sheet.getCell(4, 1).value = "99";
    sheet.getCell(4, 2).value = "S001";
    sheet.getCell(4, 3).value = "张三";
    sheet.getCell(4, 4).value = "回族";
    await targetBook.xlsx.writeFile(conflictTargetPath);

    const fixedMappings = [
      { targetColId: "col-0", targetName: "序号", sequence: true },
      { targetColId: "col-1", targetName: "学号", sourceId: "src-0" },
      { targetColId: "col-2", targetName: "姓名", sourceId: "src-1" },
      { targetColId: "col-3", targetName: "民族", value: "汉族" },
    ];
    const previewInput = {
      sourcePath,
      targetPath: conflictTargetPath,
      sourceSheetIndex: 1,
      sourceHeaderStartRow: 1,
      sourceHeaderEndRow: 1,
      sourceDataStartRow: 2,
      targetSheetIndex: 1,
      targetHeaderStartRow: 3,
      targetHeaderEndRow: 3,
      targetDataStartRow: 4,
    };
    const preview = await previewStudentMatch(
      previewInput,
      [{ id: "key-id", fields: [{ sourceId: "src-0", targetColId: "col-1", kind: "unique_id", label: "学号" }] }],
      fixedMappings,
    );
    expect(preview.rows[0]?.status).toBe("conflict");
    expect(preview.rows[0]?.reasons).toEqual(expect.arrayContaining([
      expect.stringContaining("TARGET_VALUE_CONFLICT:col-0:"),
      expect.stringContaining("TARGET_VALUE_CONFLICT:col-3:"),
    ]));

    const fixedWorkspace = await workspaceService.ensure("task-fixed-conflict", sourcePath, conflictTargetPath);
    const fixedContext: MatchContext = {
      input: previewInput,
      keys: [{ id: "key-id", fields: [{ sourceId: "src-0", targetColId: "col-1", kind: "unique_id", label: "学号" }] }],
      mappings: fixedMappings,
      savedAt: "2026-01-01T00:00:00.000Z",
    };

    const result = await applyMatchResolutions(fixedWorkspace, fixedContext, {
      "2": resolution(2, "choose", 4),
      "3": resolution(3, "ignore"),
      "4": resolution(4, "ignore"),
      "5": resolution(5, "ignore"),
    });

    expect(result.ok, result.error).toBe(true);
    const verifyBook = new ExcelJS.Workbook();
    await verifyBook.xlsx.readFile(fixedWorkspace.workingCopyPath);
    const verifySheet = verifyBook.getWorksheet("登记表");
    expect(verifySheet?.getCell(4, 1).value).toBe("99");
    expect(verifySheet?.getCell(4, 4).value).toBe("回族");
  });
});
