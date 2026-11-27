import { describe, expect, it } from "vitest";
import { collectDataQualityWarnings } from "../dataQualityService";
import type { ExportMapping } from "../../../shared/exportPlan";

const labels = ["学号", "姓名", "班级", "身份证号", "性别", "联系电话"];

const mappings: ExportMapping[] = [
  { targetColId: "col-1", targetName: "姓名", sourceId: "src-1" },
  {
    targetColId: "col-3",
    targetName: "出生年月日",
    sourceId: "src-3",
    steps: [{ type: "ID_BIRTHDATE", params: {} }],
  },
  {
    targetColId: "col-7",
    targetName: "学籍号",
    sourceId: "src-3",
    steps: [{ type: "PREFIX", params: { prefix: "G" } }],
  },
  { targetColId: "col-5", targetName: "联系电话", sourceId: "src-5" },
];

const row = (rowNumber: number, values: unknown[]) => ({ rowNumber, values });

describe("collectDataQualityWarnings", () => {
  it("身份证位数不对时提示派生列未生成，并脱敏姓名与号码", () => {
    const warnings = collectDataQualityWarnings(mappings, [
      row(67, ["S001", "李烨杨", "一班", "45021201104110838", "男", "13800001111"]),
    ], labels);

    expect(warnings).toHaveLength(1);
    expect(warnings[0]).toContain("源第 67 行（李*杨）");
    expect(warnings[0]).toContain("450212****0838");
    expect(warnings[0]).toContain("身份证有误");
    expect(warnings[0]).toContain("仅有 17 位（标准 18 位，缺少 1 位）");
    expect(warnings[0]).toContain("生日、年龄无法生成");
    expect(warnings[0]).toContain("学籍号也无法补全");
    expect(warnings[0]).toContain("请核对源表该格后重新匹配");
  });

  it("电话含分隔符或位数不对时说明错在哪", () => {
    const warnings = collectDataQualityWarnings(mappings, [
      row(5, ["S002", "王小明", "二班", "450212201104110839", "男", "138-0000-1111"]),
    ], labels);

    expect(warnings.some((warning) => warning.includes("138****1111"))).toBe(true);
    expect(warnings.some((warning) => warning.includes("电话有误") && warning.includes("含空格或横线"))).toBe(true);
  });

  it("重复身份证按号码汇总提示", () => {
    const warnings = collectDataQualityWarnings(mappings, [
      row(5, ["S003", "张一", "三班", "450212201104110839", "男", "13800002222"]),
      row(9, ["S004", "张二", "三班", "450212201104110839", "女", "13800003333"]),
    ], labels);

    expect(warnings.filter((warning) => warning.includes("出现 2 次"))).toHaveLength(1);
    expect(warnings.some((warning) => warning.includes("属于源数据重复"))).toBe(true);
  });

  it("缺少 targetName 时按目标表头识别列语义", () => {
    const bare: ExportMapping[] = [{ targetColId: "col-5", sourceId: "src-5" }];
    const warnings = collectDataQualityWarnings(
      bare,
      [row(5, ["S006", "孙七", "五班", "450212201104110839", "男", "1380000555"])],
      labels,
      ["学号", "姓名", "班级", "身份证号", "性别", "联系电话"],
    );

    expect(warnings.some((warning) => warning.includes("电话"))).toBe(true);
  });

  it("数据合规时不产生提示", () => {
    const warnings = collectDataQualityWarnings(mappings, [
      row(5, ["S005", "赵六", "四班", "450212201104110839", "女", "13800004444"]),
    ], labels);

    expect(warnings).toEqual([]);
  });
});
