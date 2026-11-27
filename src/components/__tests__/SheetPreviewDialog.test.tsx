import { render, screen } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { SheetPreviewDialog } from "@/components/SheetPreviewDialog";
import type { SheetPreviewSnapshot } from "../../../shared/sheetPreview";

const snapshot: SheetPreviewSnapshot = {
  sheetName: "学生名单",
  rowCount: 2,
  columnCount: 3,
  rows: [
    [
      { text: "姓名", numeric: false, style: { bold: true } },
      { text: "班级", numeric: false },
      null,
    ],
    [
      { text: "张三", numeric: false, changed: "value", style: { horizontal: "left" } },
      { text: "一班", numeric: false, changed: "appended" },
      { text: "1", numeric: true },
    ],
  ],
  merges: [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 1 }],
  columnWidths: [100, 60, 80],
  rowHeights: [30, 20],
  headerRows: { startRow: 0, endRow: 0 },
  truncated: true,
  changedCellCount: 2,
  firstChangedRow: 1,
};

beforeEach(() => {
  // jsdom 没有实现 scrollIntoView，预览会自动滚动到首个变更行
  Element.prototype.scrollIntoView = vi.fn();
});

describe("SheetPreviewDialog", () => {
  it("打开时渲染表格、合并单元格与截断提示", () => {
    render(
      <SheetPreviewDialog
        open
        loading={false}
        snapshot={snapshot}
        onOpenChange={() => {}}
      />,
    );

    expect(screen.getByText("表格只读预览")).toBeTruthy();
    expect(screen.getByText(/学生名单 · 2 行 × 3 列 · 本次将写入 2 个单元格/)).toBeTruthy();
    expect(screen.getByText("本次填入/改值")).toBeTruthy();
    expect(screen.getByText("新增行")).toBeTruthy();
    expect(screen.getByText("张三")).toBeTruthy();
    expect(screen.getByText("一班")).toBeTruthy();
    expect(screen.getByText("内容较大，仅显示前 2 行、3 列。")).toBeTruthy();

    // 合并区域只渲染左上角锚点，横跨两列
    expect(screen.getByText("姓名").closest("td")?.getAttribute("colspan")).toBe("2");
  });

  it("没有快照时展示空状态", () => {
    render(
      <SheetPreviewDialog
        open
        loading={false}
        snapshot={null}
        onOpenChange={() => {}}
      />,
    );

    expect(screen.getByText("暂无预览数据")).toBeTruthy();
    expect(screen.getByText(/按当前匹配处理结果生成，不会修改任何文件/)).toBeTruthy();
  });

  it("加载中展示提示文案", () => {
    render(
      <SheetPreviewDialog
        open
        loading
        snapshot={null}
        onOpenChange={() => {}}
      />,
    );

    expect(screen.getByText("正在生成预览…")).toBeTruthy();
  });

  it("错误信息优先于空状态展示", () => {
    render(
      <SheetPreviewDialog
        open
        loading={false}
        error="工作副本读取失败"
        snapshot={null}
        onOpenChange={() => {}}
      />,
    );

    expect(screen.getByText("工作副本读取失败")).toBeTruthy();
    expect(screen.queryByText("暂无预览数据")).toBeNull();
  });

  it("关闭时不渲染内容", () => {
    render(
      <SheetPreviewDialog
        open={false}
        loading={false}
        snapshot={snapshot}
        onOpenChange={() => {}}
      />,
    );

    expect(screen.queryByText("表格只读预览")).toBeNull();
  });

  it("按单元格样式渲染文本", () => {
    const styled: SheetPreviewSnapshot = {
      ...snapshot,
      rowCount: 1,
      columnCount: 2,
      rows: [[
        {
          text: "张三",
          numeric: true,
          style: {
            fontSize: 12,
            fontFamily: "Arial",
            italic: true,
            bold: true,
            color: "#ff0000",
            backgroundColor: "#000000",
            wrapText: false,
            horizontal: "right",
            vertical: "top",
          },
        },
        null,
      ]],
      merges: [],
      truncated: false,
      changedCellCount: 0,
    };
    render(
      <SheetPreviewDialog
        open
        loading={false}
        snapshot={styled}
        onOpenChange={() => {}}
      />,
    );

    const cell = screen.getByText("张三").closest("td");
    expect(cell).not.toBeNull();
    expect(cell?.className).toContain("tabular-nums");
    expect(cell?.style.fontSize).toBe("12pt");
    expect(cell?.style.fontFamily).toBe("Arial");
    expect(cell?.style.fontStyle).toBe("italic");
    expect(cell?.style.fontWeight).toBe("600");
    expect(cell?.style.textAlign).toBe("right");
    expect(cell?.style.verticalAlign).toBe("top");
    expect(cell?.style.whiteSpace).toBe("nowrap");
    expect(cell?.style.color).toBe("rgb(255, 0, 0)");
    expect(cell?.style.backgroundColor).toBe("rgb(0, 0, 0)");
  });

  it("首个变更行不存在时不滚动", () => {
    const empty: SheetPreviewSnapshot = {
      ...snapshot,
      rowCount: 0,
      columnCount: 1,
      rows: [],
      merges: [],
      truncated: false,
      changedCellCount: 0,
      firstChangedRow: 1,
    };
    const { rerender } = render(
      <SheetPreviewDialog
        open
        loading={false}
        snapshot={empty}
        onOpenChange={() => {}}
      />,
    );

    // 依赖变化后再执行一次滚动逻辑，确保容器已挂载且目标行不存在
    rerender(
      <SheetPreviewDialog
        open
        loading={false}
        snapshot={{ ...empty, firstChangedRow: 2 }}
        onOpenChange={() => {}}
      />,
    );

    expect(Element.prototype.scrollIntoView).not.toHaveBeenCalled();
  });
});
