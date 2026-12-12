import { describe, expect, it } from "vitest";
import { detectSourceStructure, selectSourceRows } from "../sourceRowSelection";

describe("source row selection", () => {
  it("只自动跳过空行和与确认表头一致的重复表头", () => {
    const rows = [
      ["姓名", "班级"],
      ["张三", "一班"],
      ["", ""],
      ["姓名", "班级"],
      ["说明：请核对名单", ""],
      ["李四", "二班"],
    ];

    const result = selectSourceRows(rows, {
      dataRowStart: 1,
      headerStart: 0,
      headerEnd: 0,
    });

    expect(result.includedIndexes).toEqual([1, 4, 5]);
    expect(result.skippedRows).toEqual([
      { rowIndex: 2, rowNumber: 3, reason: "blank" },
      { rowIndex: 3, rowNumber: 4, reason: "repeated-header" },
    ]);
    expect(result.reviewRows).toEqual([
      { rowIndex: 4, rowNumber: 5, reason: "possible-note" },
    ]);
  });

  it("合并表头的预览填充值与原始重复表头使用相同签名", () => {
    const rows = [
      ["基本信息", "基本信息", "成绩", "成绩"],
      ["姓名", "班级", "语文", "数学"],
      ["张三", "一班", "90", "91"],
      ["基本信息", "", "成绩", ""],
      ["姓名", "班级", "语文", "数学"],
      ["李四", "二班", "88", "89"],
    ];

    const result = selectSourceRows(rows, {
      dataRowStart: 2,
      headerStart: 0,
      headerEnd: 1,
    });

    expect(result.includedIndexes).toEqual([2, 5]);
    expect(result.skippedRows.map(({ rowNumber }) => rowNumber)).toEqual([4, 5]);
  });

  it("处理完整工作表，不受前 100 行预览限制", () => {
    const rows = [["姓名"], ...Array.from({ length: 150 }, (_, index) => [`学生${index + 1}`])];
    rows[120] = ["姓名"];

    const result = selectSourceRows(rows, {
      dataRowStart: 1,
      headerStart: 0,
      headerEnd: 0,
    });

    expect(result.includedIndexes).toHaveLength(149);
    expect(result.skippedRows).toContainEqual({
      rowIndex: 120,
      rowNumber: 121,
      reason: "repeated-header",
    });
  });

  it("应跳过编号辅助行和汇总行", () => {
    const rows = [
      ["序号", "姓名", "班级"],
      ["1*", "2*", "3*"],
      ["1", "张三", "一班"],
      ["2", "李四", "二班"],
      ["合计", "", "2"],
    ];

    const result = selectSourceRows(rows, {
      dataRowStart: 1,
      headerStart: 0,
      headerEnd: 0,
    });

    expect(result.includedIndexes).toEqual([2, 3]);
    expect(result.skippedRows).toEqual([
      { rowIndex: 1, rowNumber: 2, reason: "numbering-helper" },
      { rowIndex: 4, rowNumber: 5, reason: "summary-row" },
    ]);
  });

  it("备注列包含合计前缀时不应误删正常学生行", () => {
    const rows = [
      ["序号", "姓名", "备注"],
      ["1", "张三", "合计参加活动3次"],
      ["合计", "", "1"],
    ];

    const result = selectSourceRows(rows, {
      dataRowStart: 1,
      headerStart: 0,
      headerEnd: 0,
    });

    expect(result.includedIndexes).toEqual([1]);
    expect(result.skippedRows).toEqual([{ rowIndex: 2, rowNumber: 3, reason: "summary-row" }]);
  });

  it("应识别标题行 + 表头行 + 编号辅助行 + 数据行的真实结构", () => {
    const rows = [
      ["某校学生台账"],
      ["序号", "学生姓名", "班级", "性别"],
      ["1*", "2*", "3*", "4*"],
      ["1", "张三", "一班", "男"],
      ["2", "李四", "二班", "女"],
    ];

    const detected = detectSourceStructure(rows);

    expect(detected.detectedHeaderStartRow).toBe(2);
    expect(detected.detectedDataStartRow).toBe(4);
    expect(detected.skippedRows).toEqual([{ rowNumber: 3, reason: "numbering-helper" }]);
  });

  it("合并单元格产生的连续重复值不应抬高标题行评分", () => {
    const rows = [
      ["某校学生台账", "某校学生台账", "某校学生台账", "某校学生台账"],
      ["序号", "学生姓名", "班级", "性别"],
      ["1", "张三", "一班", "男"],
    ];

    const detected = detectSourceStructure(rows);

    expect(detected.detectedHeaderStartRow).toBe(2);
    expect(detected.detectedDataStartRow).toBe(3);
  });

  it("调用方传错表头和数据起始行时应给出检测建议", () => {
    const rows = [
      ["某校学生台账"],
      ["序号", "学生姓名", "班级", "性别"],
      ["1*", "2*", "3*", "4*"],
      ["1", "张三", "一班", "男"],
    ];

    const detected = detectSourceStructure(rows, { headerStartRow: 1, dataStartRow: 3 });

    expect(detected.headerStartRow).toBe(1);
    expect(detected.dataStartRow).toBe(4);
    expect(detected.detectedHeaderStartRow).toBe(2);
    expect(detected.detectedDataStartRow).toBe(4);
  });
});
