import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import { TemplateProfileService, type TemplateProfileLookup } from "../templateProfileService";
import { profileColumnsToMappings } from "../../../shared/templateProfile";

let tempDirectory: string;
let templatePath: string;
let service: TemplateProfileService;

const writeTemplate = (filePath: string, headers: string[]): void => {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([headers]), "学生");
  XLSX.writeFile(book, filePath, { bookType: "xlsx" });
};

const lookup = (filePath = templatePath): TemplateProfileLookup => ({
  templatePath: filePath,
  sheetIndex: 0,
  headerStartRow: 1,
  headerEndRow: 1,
  dataStartRow: 2,
});

beforeEach(async () => {
  tempDirectory = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-profile-"));
  templatePath = path.join(tempDirectory, "template.xlsx");
  writeTemplate(templatePath, ["序号", "姓名", "身份证号", "学籍号", "出生日期", "年龄", "民族"]);
  service = new TemplateProfileService(path.join(tempDirectory, "profiles"));
});

afterEach(async () => {
  await fs.rm(tempDirectory, { recursive: true, force: true });
});

describe("TemplateProfileService", () => {
  it("复制出的工作副本仍命中同一档案", async () => {
    const mappings = [
      { targetColId: "col-1", sourceId: "src-1" },
      {
        targetColId: "col-3",
        sourceId: "src-2",
        steps: [{ type: "PREFIX" as const, params: { text: "G" } }],
      },
    ];
    await service.saveFromMappings(lookup(), mappings);

    const workingCopyPath = path.join(tempDirectory, "working-copy.xlsx");
    await fs.copyFile(templatePath, workingCopyPath);

    const profile = await service.find(lookup(workingCopyPath));
    expect(profile?.columns.find((column) => column.targetColId === "col-3")?.action).toBe("derive");
    expect(profileColumnsToMappings(profile?.columns ?? [])).toEqual(mappings);
  });

  it("表头变化后档案失效", async () => {
    await service.saveFromMappings(lookup(), [{ targetColId: "col-1", sourceId: "src-1" }]);

    const changedPath = path.join(tempDirectory, "changed.xlsx");
    writeTemplate(changedPath, ["序号", "姓名", "身份证号", "学籍编号", "出生日期", "年龄", "民族"]);

    expect(await service.find(lookup(changedPath))).toBeNull();
  });

  it("未映射列记为 skip，空表头单独说明", async () => {
    const emptyHeaderPath = path.join(tempDirectory, "empty-header.xlsx");
    writeTemplate(emptyHeaderPath, ["序号", "姓名", "身份证号", "", "年龄"]);

    await service.saveFromMappings(lookup(emptyHeaderPath), [
      { targetColId: "col-1", sourceId: "src-1" },
    ]);
    const profile = await service.find(lookup(emptyHeaderPath));
    const byId = new Map((profile?.columns ?? []).map((column) => [column.targetColId, column]));

    expect(byId.get("col-0")).toMatchObject({
      action: "skip",
      skipReason: "本次未映射，保留模板原值",
    });
    expect(byId.get("col-3")).toMatchObject({
      action: "skip",
      skipReason: "表头为空",
    });
    expect(byId.get("col-1")).toMatchObject({ action: "map" });
    expect(byId.get("col-1")?.mappings).toEqual([{ targetColId: "col-1", sourceId: "src-1" }]);
  });

  it("表头带空格或换行时按去空白后的列名识别，纯空白表头仍算空", async () => {
    const messyPath = path.join(tempDirectory, "messy-header.xlsx");
    writeTemplate(messyPath, ["序号", " 姓名 ", "身份证号\n", "   ", "年龄"]);

    await service.saveFromMappings(lookup(messyPath), [
      { targetColId: "col-1", sourceId: "src-1" },
      { targetColId: "col-2", sourceId: "src-2" },
    ]);
    const profile = await service.find(lookup(messyPath));
    const byId = new Map((profile?.columns ?? []).map((column) => [column.targetColId, column]));

    expect(byId.get("col-1")?.targetName).toBe("姓名");
    expect(byId.get("col-2")?.targetName).toBe("身份证号");
    expect(byId.get("col-3")).toMatchObject({
      action: "skip",
      skipReason: "表头为空",
    });
  });
});
