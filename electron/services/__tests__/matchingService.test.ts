import { afterEach, beforeEach, describe, expect, it } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as XLSX from "xlsx";
import { inspectMatchKeys, previewStudentMatch, previewStudentMatchDetail } from "../matchingService";
import type { ExportMapping } from "../../../shared/exportPlan";
import type { MatchInputBase, MatchKeyPlan } from "../../../shared/studentMatch";

let tmp: string;
let sourcePath: string;
let targetPath: string;
let cleanTargetPath: string;

const HEADERS = ["学号", "姓名", "班级", "身份证号"];

const writeWorkbook = (filePath: string, rows: unknown[][]): void => {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([HEADERS, ...rows]), "学生");
  XLSX.writeFile(book, filePath, { bookType: "xlsx" });
};

const input = (target = targetPath): MatchInputBase => ({
  sourcePath,
  targetPath: target,
  sourceSheetIndex: 1,
  sourceHeaderStartRow: 1,
  sourceHeaderEndRow: 1,
  sourceDataStartRow: 2,
  targetSheetIndex: 1,
  targetHeaderStartRow: 1,
  targetHeaderEndRow: 1,
  targetDataStartRow: 2,
});

const KEY_ID: MatchKeyPlan = {
  id: "key-id",
  fields: [{ sourceId: "src-0", targetColId: "col-0", kind: "unique_id", label: "学号" }],
};

const KEY_NAME: MatchKeyPlan = {
  id: "key-name",
  fields: [{ sourceId: "src-1", targetColId: "col-1", kind: "name", label: "姓名" }],
};

const KEY_NAME_CLASS: MatchKeyPlan = {
  id: "key-name-class",
  fields: [
    { sourceId: "src-1", targetColId: "col-1", kind: "name", label: "姓名" },
    { sourceId: "src-2", targetColId: "col-2", kind: "class", label: "班级" },
  ],
};

const MAPPINGS: ExportMapping[] = [
  { targetColId: "col-0", sourceId: "src-0" },
  { targetColId: "col-1", sourceId: "src-1" },
  { targetColId: "col-2", sourceId: "src-2" },
  { targetColId: "col-3", sourceId: "src-3" },
];

beforeEach(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-match-"));
  sourcePath = path.join(tmp, "source.xlsx");
  targetPath = path.join(tmp, "target.xlsx");
  cleanTargetPath = path.join(tmp, "target-clean.xlsx");

  writeWorkbook(sourcePath, [
    ["S001", "张三", "一班", "990001"],
    ["S002", "李四", "一班", "990002"],
    ["S003", "王五", "二班", "990003"],
    ["S004", "同名", "一班", "990004"],
  ]);

  // 目标表包含重复学号、冲突姓名和一个目标独有学生
  writeWorkbook(targetPath, [
    ["S001", "张三", "一班", "990001"],
    ["S002", "李四四", "一班", "990002"],
    ["S001", "张三", "一班", "990001"],
    ["S005", "赵六", "二班", "990005"],
  ]);

  writeWorkbook(cleanTargetPath, [
    ["S001", "张三", "一班", "990001"],
    ["S002", "李四", "一班", "990002"],
    ["S005", "赵六", "二班", "990005"],
  ]);
});

afterEach(async () => {
  await fs.rm(tmp, { recursive: true, force: true });
});

describe("matchingService", () => {
  it("按唯一标识匹配，并把重复键与字段冲突分开报告", async () => {
    const preview = await previewStudentMatch(input(), [KEY_ID], MAPPINGS);

    expect(preview.summary.sourceRowCount).toBe(4);
    expect(preview.summary.targetRowCount).toBe(4);
    expect(preview.summary.ambiguousCount).toBe(1);
    expect(preview.summary.conflictCount).toBe(1);
    expect(preview.summary.missingCount).toBe(2);
    expect(preview.summary.targetOnlyCount).toBe(1);
    expect(preview.summary.autoMergeAllowed).toBe(false);
    expect(preview.summary.autoApplyAllowed).toBe(false);

    const ambiguous = preview.rows.find((row) => row.sourceRow === 2);
    expect(ambiguous?.status).toBe("ambiguous");
    expect(ambiguous?.reasons).toContain("DUPLICATE_TARGET_KEY");

    const conflict = preview.rows.find((row) => row.sourceRow === 3);
    expect(conflict?.status).toBe("conflict");
    expect(conflict?.reasons.some((reason) => reason.startsWith("TARGET_VALUE_CONFLICT"))).toBe(true);
  });

  it("仅姓名匹配时不允许自动合并，即使姓名在两边都唯一", async () => {
    const preview = await previewStudentMatch(input(cleanTargetPath), [KEY_NAME], MAPPINGS);

    expect(preview.summary.containsUniqueIdentifier).toBe(false);
    expect(preview.summary.autoMergeAllowed).toBe(false);
    expect(preview.summary.matchedCount).toBe(0);
    expect(preview.summary.ambiguousCount).toBe(2);
    expect(preview.rows.find((row) => row.sourceRow === 2)?.reasons)
      .toContain("KEY_HAS_NO_UNIQUE_IDENTIFIER");
  });

  it("组合键可以匹配，但没有唯一标识仍然不自动合并", async () => {
    const preview = await previewStudentMatch(input(cleanTargetPath), [KEY_NAME_CLASS], MAPPINGS);

    expect(preview.summary.autoMergeAllowed).toBe(false);
    expect(preview.summary.ambiguousCount).toBe(2);
    expect(preview.summary.missingCount).toBe(2);
  });

  it("空匹配键会标为 missing，而不是当成匹配成功", async () => {
    writeWorkbook(sourcePath, [
      ["S001", "张三", "一班", "990001"],
      ["", "无学号", "一班", "990009"],
    ]);
    const preview = await previewStudentMatch(input(cleanTargetPath), [KEY_ID], MAPPINGS);

    const row = preview.rows.find((item) => item.sourceRow === 3);
    expect(row?.status).toBe("missing");
    expect(row?.reasons).toContain("SOURCE_KEY_EMPTY");
  });

  it("检查匹配键时返回唯一性、覆盖率和自动合并结论", async () => {
    const inspection = await inspectMatchKeys(input(cleanTargetPath), [KEY_ID, KEY_NAME]);

    const idKey = inspection.keys.find((key) => key.keyId === "key-id");
    expect(idKey).toMatchObject({
      sourceUnique: 4,
      targetUnique: 3,
      overlapUnique: 2,
      coverage: 0.5,
      uniqueInSource: true,
      uniqueInTarget: true,
      containsUniqueIdentifier: true,
      autoMergeAllowed: true,
    });

    const nameKey = inspection.keys.find((key) => key.keyId === "key-name");
    expect(nameKey?.containsUniqueIdentifier).toBe(false);
    expect(nameKey?.autoMergeAllowed).toBe(false);
  });

  it("带转换步骤的映射也参与冲突核对", async () => {
    const preview = await previewStudentMatch(input(cleanTargetPath), [KEY_ID], [
      { targetColId: "col-0", sourceId: "src-0" },
      { targetColId: "col-1", sourceId: "src-1", steps: [{ type: "PREFIX", params: { text: "X" } }] },
    ]);

    expect(preview.summary.conflictCheckComplete).toBe(true);
    expect(preview.summary.uncheckedMappingCount).toBe(0);
    // 源“张三”经前缀变换后为“X张三”，与目标“张三”不同，应计为冲突
    expect(preview.summary.conflictCount).toBeGreaterThan(0);
    expect(preview.summary.autoApplyAllowed).toBe(false);
  });

  it("人工纠正页的完整结果包含原始值和表头", async () => {
    const detail = await previewStudentMatchDetail(input(), [KEY_ID], MAPPINGS);

    expect(detail.sourceColumns).toContain("姓名");
    expect(detail.targetColumns).toContain("身份证号");
    expect(detail.mappings).toEqual(MAPPINGS);

    const row = detail.rows.find((item) => item.sourceRow === 2);
    expect(row?.sourceValues.find((cell) => cell.label === "姓名")?.value).toBe("张三");
    expect(row?.candidates[0]?.values.find((cell) => cell.label === "姓名")?.value).toBe("张三");
  });

  it("不再根据表头自动补派生映射", async () => {
    const derivedTargetPath = path.join(tmp, "derived-target.xlsx");
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([
      ["学号", "姓名", "班级", "身份证号", "学籍号", "出生日期", "年龄"],
      ["S001", "张三", "一班", "990001", "", "", ""],
    ]), "学生");
    XLSX.writeFile(book, derivedTargetPath, { bookType: "xlsx" });

    const detail = await previewStudentMatchDetail(input(derivedTargetPath), [KEY_ID], MAPPINGS);

    expect(detail.mappings).toEqual(MAPPINGS);
  });

  it("预览结果不包含姓名、证件号等原始值", async () => {
    const preview = await previewStudentMatch(input(), [KEY_ID], MAPPINGS);
    const serialized = JSON.stringify(preview);

    expect(serialized).not.toContain("张三");
    expect(serialized).not.toContain("李四");
    expect(serialized).not.toContain("990001");
    expect(serialized).not.toContain("S001");
  });
});
