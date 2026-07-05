import { render, screen } from "@testing-library/react";
import { describe, expect, it, vi } from "vitest";
import { ExcelPreview } from "@/components/ExcelPreview";
import type { ExcelRow, MergeRange } from "@/types";

const rows: ExcelRow[] = [
  // processMergedCells 已经把合并值复制到所有子单元格，模拟该行为
  { Index: 0, DataList: ["高一(5)班期中成绩", "高一(5)班期中成绩", "高一(5)班期中成绩", "高一(5)班期中成绩"] },
  { Index: 1, DataList: ["姓名", "学号", "语文", "数学"] },
  { Index: 2, DataList: ["张三", "20240105001", "85", "90"] },
];

// A1:D1 合并 - 跨 4 列单行合并
const titleMerge: MergeRange = {
  startRow: 0,
  startCol: 0,
  endRow: 0,
  endCol: 3,
};

// A2:A3 合并 - 跨 2 行单列合并
const verticalMerge: MergeRange = {
  startRow: 1,
  startCol: 0,
  endRow: 2,
  endCol: 0,
};

describe("ExcelPreview merge rendering", () => {
  it("无 merges 时退化为普通表格，每行渲染所有列", () => {
    render(<ExcelPreview rows={rows} title="源文件" />);
    // 第一行 4 个单元格都应渲染（无合并）
    const row1 = screen.getAllByText("高一(5)班期中成绩");
    expect(row1).toHaveLength(4);
  });

  it("标题行合并后只渲染一个跨列单元格", () => {
    render(<ExcelPreview rows={rows} title="源文件" merges={[titleMerge]} />);
    // 合并后第一行只渲染一个 td 包含标题
    const titleCells = screen.getAllByText("高一(5)班期中成绩");
    expect(titleCells).toHaveLength(1);
  });

  it("垂直合并的单元格只在起始行渲染", () => {
    render(<ExcelPreview rows={rows} title="源文件" merges={[verticalMerge]} />);
    // A2:A3 合并后 "姓名" 只渲染一次
    const nameCells = screen.getAllByText("姓名");
    expect(nameCells).toHaveLength(1);
  });

  it("merges 为空数组时等价于不传 merges", () => {
    const { rerender } = render(<ExcelPreview rows={rows} title="源文件" merges={[]} />);
    const emptyCells1 = screen.getAllByText("高一(5)班期中成绩");
    expect(emptyCells1).toHaveLength(4);

    rerender(<ExcelPreview rows={rows} title="源文件" />);
    const emptyCells2 = screen.getAllByText("高一(5)班期中成绩");
    expect(emptyCells2).toHaveLength(4);
  });

  it("merges 超出行数时不会崩溃", () => {
    const outOfRangeMerge: MergeRange = {
      startRow: 100,
      startCol: 0,
      endRow: 102,
      endCol: 3,
    };
    // 不应抛错
    expect(() => {
      render(<ExcelPreview rows={rows} title="源文件" merges={[outOfRangeMerge]} />);
    }).not.toThrow();
  });

  it("合并区点击触发的行号是合并起始行", () => {
    const onRowClick = vi.fn();
    render(
      <ExcelPreview
        rows={rows}
        title="源文件"
        merges={[titleMerge]}
        onRowClick={onRowClick}
      />,
    );
    // 点击第一行（合并起始行）
    const row = screen.getByText("高一(5)班期中成绩").closest("tr");
    if (row) {
      row.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    }
    expect(onRowClick).toHaveBeenCalledWith(0);
  });

  it("多个合并同时存在时均正确渲染", () => {
    render(
      <ExcelPreview
        rows={rows}
        title="源文件"
        merges={[titleMerge, verticalMerge]}
      />,
    );
    expect(screen.getAllByText("高一(5)班期中成绩")).toHaveLength(1);
    expect(screen.getAllByText("姓名")).toHaveLength(1);
  });
});
