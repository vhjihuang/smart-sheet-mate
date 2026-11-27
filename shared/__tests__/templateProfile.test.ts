import { describe, expect, it } from "vitest";
import { applyHeaderDerivations, mergeHeaderDerivations, type TemplateProfileColumn } from "../templateProfile";

const column = (
  targetColId: string,
  targetName: string,
  action: TemplateProfileColumn["action"],
  mappings: TemplateProfileColumn["mappings"] = [],
): TemplateProfileColumn => ({
  targetColId,
  colIndex: Number(targetColId.replace("col-", "")),
  targetName,
  action,
  mappings,
});

const baseColumns = (): TemplateProfileColumn[] => [
  column("col-0", "序号", "skip"),
  column("col-3", "18位身份证号码", "map", [{ targetColId: "col-3", sourceId: "src-6", forceText: true }]),
  column("col-5", "汉族", "skip"),
  column("col-6", "学籍号\n（G+身份证号）", "skip"),
  column("col-7", "出生年月日", "skip"),
  column("col-8", "年龄", "skip"),
  column("col-9", "列10", "skip"),
  column("col-14", "备注", "map", [{ targetColId: "col-14", sourceId: "src-13" }]),
];

describe("applyHeaderDerivations", () => {
  it("按表头补出序号、固定值、身份证派生列", () => {
    const byId = new Map(applyHeaderDerivations(baseColumns()).map((item) => [item.targetColId, item]));

    expect(byId.get("col-0")).toMatchObject({ action: "derive", mappings: [{ targetColId: "col-0", sequence: true }] });
    expect(byId.get("col-5")).toMatchObject({ action: "derive", mappings: [{ targetColId: "col-5", value: "汉族" }] });
    expect(byId.get("col-6")?.mappings[0]).toMatchObject({
      targetColId: "col-6",
      sourceId: "src-6",
      forceText: true,
      steps: [{ type: "PREFIX", params: { text: "G" } }],
    });
    expect(byId.get("col-7")?.mappings[0]).toMatchObject({
      sourceId: "src-6",
      forceText: true,
      steps: [{ type: "ID_BIRTHDATE", params: {} }],
    });
    expect(byId.get("col-8")?.mappings[0]).toMatchObject({
      sourceId: "src-6",
      steps: [{ type: "ID_AGE", params: {} }],
    });
    // 含义不明的列和已确认的列不受影响
    expect(byId.get("col-9")).toMatchObject({ action: "skip", mappings: [] });
    expect(byId.get("col-14")).toMatchObject({ action: "map" });
  });

  it("找不到身份证源列时不生成派生映射", () => {
    const columns = baseColumns().filter((item) => item.targetColId !== "col-3");
    const byId = new Map(applyHeaderDerivations(columns).map((item) => [item.targetColId, item]));
    expect(byId.get("col-6")).toMatchObject({ action: "skip" });
    expect(byId.get("col-7")).toMatchObject({ action: "skip" });
    expect(byId.get("col-8")).toMatchObject({ action: "skip" });
    // 序号和固定值不依赖源列
    expect(byId.get("col-0")).toMatchObject({ action: "derive" });
    expect(byId.get("col-5")).toMatchObject({ action: "derive" });
  });
});

describe("mergeHeaderDerivations", () => {
  it("只补现有映射里没有的目标列", () => {
    const mappings = [
      { targetColId: "col-3", sourceId: "src-6" },
      { targetColId: "col-5", sourceId: "src-9" },
    ];
    const merged = mergeHeaderDerivations(baseColumns(), mappings);

    // 已存在的 col-5 保持模型给出的映射，不被固定值覆盖
    expect(merged.filter((mapping) => mapping.targetColId === "col-5")).toEqual([
      { targetColId: "col-5", sourceId: "src-9" },
    ]);
    expect(merged.map((mapping) => mapping.targetColId)).toEqual([
      "col-3", "col-5", "col-0", "col-6", "col-7", "col-8", "col-14",
    ]);
  });
});
