// @vitest-environment node

import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { WorkspaceService, type WorkspaceInfo } from "../workspaceService";
import { previewWorkingCopyWithResolutions } from "../sheetPreviewService";
import type { MatchContext, MatchResolutionMap } from "../../../shared/studentMatch";

let tempDirectory: string;
let workspaceService: WorkspaceService;
let workspace: WorkspaceInfo;
let context: MatchContext;

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-sheet-preview-"));
  const sourcePath = path.join(tempDirectory, "source.xlsx");
  const targetPath = path.join(tempDirectory, "target.xlsx");

  const sourceBook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(sourceBook, XLSX.utils.aoa_to_sheet([
    ["学号", "姓名", "班级", "身份证号"],
    ["S001", "张三", "一班", "450881201112016258"],
    ["S002", "李四", "二班", "450881201202026258"],
  ]), "花名册");
  XLSX.writeFile(sourceBook, sourcePath, { bookType: "xlsx" });

  const targetBook = new ExcelJS.Workbook();
  const sheet = targetBook.addWorksheet("登记表");
  sheet.mergeCells("A1:D1");
  sheet.getCell("A1").value = "学生登记表";
  ["学号", "姓名", "班级", "出生日期"].forEach((value, index) => {
    sheet.getCell(3, index + 1).value = value;
  });
  sheet.getCell(3, 1).font = { bold: true };
  sheet.getCell(3, 1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFFFF00" },
  };
  ["S001", "张三", "一班"].forEach((value, index) => {
    sheet.getCell(4, index + 1).value = value;
  });
  for (let row = 4; row <= 6; row += 1) {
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
  workspace = await workspaceService.ensure("task-preview", sourcePath, targetPath);
  context = {
    input: {
      sourcePath,
      targetPath,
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
    savedAt: "2026-01-01T00:00:00.000Z",
  };
});

afterEach(async () => {
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("sheetPreviewService", () => {
  it("在临时副本上预演写入并返回整表快照，不改动工作副本", async () => {
    const resolutions: MatchResolutionMap = {
      "3": {
        sourceRow: 3,
        action: "new",
        updatedAt: "2026-01-01T00:00:00.000Z",
      },
    };

    const result = await previewWorkingCopyWithResolutions(workspace, context, resolutions);

    expect(result.ok).toBe(true);
    expect(result.snapshot).toBeTruthy();
    const snapshot = result.snapshot!;
    expect(snapshot.sheetName).toBe("登记表");
    expect(snapshot.merges).toContainEqual({
      startRow: 0,
      startColumn: 0,
      endRow: 0,
      endColumn: 3,
    });
    expect(snapshot.rows[3]?.map((cell) => cell?.text)).toEqual([
      "S001",
      "张三",
      "一班",
      "2011-12-01",
    ]);
    expect(snapshot.rows[3]?.[3]?.changed).toBe("value");
    expect(snapshot.changedCellCount).toBeGreaterThan(0);
    expect(snapshot.firstChangedRow).toBe(3);
    expect(snapshot.headerRows).toEqual({ startRow: 2, endRow: 2 });
    expect(snapshot.rows[2]?.[0]?.style).toMatchObject({
      bold: true,
      backgroundColor: "#ffff00",
    });
    expect(snapshot.rows[3]?.[0]?.style).toMatchObject({ border: true });
    expect(snapshot.rows[4]?.map((cell) => cell?.text)).toEqual([
      "S002",
      "李四",
      "二班",
      "2012-02-02",
    ]);

    const live = XLSX.readFile(workspace.workingCopyPath, { sheetStubs: true });
    const liveSheet = live.Sheets[live.SheetNames[0]];
    expect(liveSheet?.B5?.v).toBeUndefined();
  });
});
