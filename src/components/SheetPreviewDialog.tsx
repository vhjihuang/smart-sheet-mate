import { useEffect, useRef } from "react";
import type { CSSProperties } from "react";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import type { SheetPreviewSnapshot } from "../../shared/sheetPreview";

interface SheetPreviewDialogProps {
  open: boolean;
  loading: boolean;
  error?: string;
  message?: string;
  snapshot: SheetPreviewSnapshot | null;
  onOpenChange: (open: boolean) => void;
}

const columnLabel = (index: number): string => {
  let label = "";
  let current = index + 1;
  while (current > 0) {
    const remainder = (current - 1) % 26;
    label = String.fromCharCode(65 + remainder) + label;
    current = Math.floor((current - 1) / 26);
  }
  return label;
};

export function SheetPreviewDialog({
  open,
  loading,
  error,
  message,
  snapshot,
  onOpenChange,
}: SheetPreviewDialogProps) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const covered = new Set<string>();
  const anchors = new Map<string, { rowSpan: number; colSpan: number }>();
  snapshot?.merges.forEach((merge) => {
    anchors.set(`${merge.startRow}-${merge.startColumn}`, {
      rowSpan: merge.endRow - merge.startRow + 1,
      colSpan: merge.endColumn - merge.startColumn + 1,
    });
    for (let row = merge.startRow; row <= merge.endRow; row += 1) {
      for (let column = merge.startColumn; column <= merge.endColumn; column += 1) {
        if (row === merge.startRow && column === merge.startColumn) continue;
        covered.add(`${row}-${column}`);
      }
    }
  });

  useEffect(() => {
    if (!open || loading || snapshot?.firstChangedRow == null) return;
    const container = scrollRef.current;
    if (!container) return;
    const target = container.querySelector<HTMLElement>(
      `[data-preview-row="${snapshot.firstChangedRow}"]`,
    );
    target?.scrollIntoView({ block: "center" });
  }, [open, loading, snapshot?.firstChangedRow]);

  const changedCellCount = snapshot?.changedCellCount ?? 0;

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="flex h-[88vh] w-[96vw] max-w-[96vw] flex-col gap-0 p-0 sm:max-w-[96vw] md:max-w-[96vw]">
        <DialogHeader className="shrink-0 border-b border-slate-200 px-6 pt-5 pb-3">
          <DialogTitle>表格只读预览</DialogTitle>
          <DialogDescription>
            {snapshot
              ? `${snapshot.sheetName} · ${snapshot.rowCount} 行 × ${snapshot.columnCount} 列 · 本次将写入 ${changedCellCount} 个单元格`
              : "按当前匹配处理结果生成，不会修改任何文件"}
            。样式按模板还原；旧版 .xls 以底色和结构为主。
          </DialogDescription>
        </DialogHeader>

        {changedCellCount > 0 && (
          <div className="mx-6 mt-3 flex shrink-0 items-center gap-4 rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-900">
            <span className="inline-flex items-center gap-1">
              <span className="inline-block h-3 w-3 rounded-sm bg-amber-200" />
              本次填入/改值
            </span>
            <span className="inline-flex items-center gap-1">
              <span className="inline-block h-3 w-3 rounded-sm bg-emerald-200" />
              新增行
            </span>
            <span className="text-amber-700">已自动滚动到首个变更位置</span>
          </div>
        )}

        {message && (
          <div className="mx-6 mt-3 shrink-0 rounded-md bg-amber-50 px-3 py-2 text-xs text-amber-800">
            {message}
          </div>
        )}
        {error && (
          <div className="mx-6 mt-3 shrink-0 rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">
            {error}
          </div>
        )}

        <div ref={scrollRef} className="min-h-0 flex-1 overflow-auto px-6 py-3">
          {loading && (
            <div className="py-16 text-center text-sm text-slate-500">正在生成预览…</div>
          )}
          {!loading && !snapshot && !error && (
            <div className="py-16 text-center text-sm text-slate-500">暂无预览数据</div>
          )}
          {!loading && snapshot && snapshot.rowCount > 0 && (
            <table className="w-full border-collapse text-[13px]" style={{ tableLayout: "fixed" }}>
              <colgroup>
                <col style={{ width: 48 }} />
                {snapshot.columnWidths.map((width, index) => (
                  <col key={index} style={{ width: Math.max(48, width) }} />
                ))}
              </colgroup>
              <thead>
                <tr>
                  <th className="sticky left-0 top-0 z-30 border border-slate-300 bg-slate-100 px-1 py-1 font-medium text-slate-500" />
                  {Array.from({ length: snapshot.columnCount }, (_, index) => (
                    <th
                      key={index}
                      className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-1 py-1 text-center font-medium text-slate-600"
                    >
                      {columnLabel(index)}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {snapshot.rows.map((cells, rowIndex) => {
                  const rowHeight = snapshot.rowHeights?.[rowIndex] ?? 0;
                  const inHeader = Boolean(snapshot.headerRows
                    && rowIndex >= snapshot.headerRows.startRow
                    && rowIndex <= snapshot.headerRows.endRow);
                  return (
                    <tr
                      key={rowIndex}
                      data-preview-row={rowIndex}
                      style={rowHeight > 12 ? { height: `${rowHeight}pt` } : undefined}
                    >
                      <th className="sticky left-0 z-10 border border-slate-300 bg-slate-50 px-1 py-1 text-center font-normal text-slate-500">
                        {rowIndex + 1}
                      </th>
                      {cells.map((cell, columnIndex) => {
                        const key = `${rowIndex}-${columnIndex}`;
                        if (covered.has(key)) return null;
                        const anchor = anchors.get(key);
                        const cellStyle = cell?.style;
                        const changed = Boolean(cell?.changed);
                        // .xls 读不到对齐信息，缺省统一居中，避免同一张表左右混杂
                        const style: CSSProperties = {
                          whiteSpace: cellStyle?.wrapText === false ? "nowrap" : "pre-wrap",
                          wordBreak: "break-word",
                          textAlign: cellStyle?.horizontal ?? "center",
                          verticalAlign: cellStyle?.vertical ?? "middle",
                        };
                        if (cellStyle?.fontSize) style.fontSize = `${cellStyle.fontSize}pt`;
                        if (cellStyle?.fontFamily) style.fontFamily = cellStyle.fontFamily;
                        if (cellStyle?.italic) style.fontStyle = "italic";
                        if (cellStyle?.bold || inHeader) style.fontWeight = 600;
                        if (!changed) {
                          if (cellStyle?.color) style.color = cellStyle.color;
                          if (cellStyle?.backgroundColor) style.backgroundColor = cellStyle.backgroundColor;
                        }
                        return (
                          <td
                            key={columnIndex}
                            rowSpan={anchor?.rowSpan}
                            colSpan={anchor?.colSpan}
                            className={[
                              "border border-slate-300 px-2 py-1.5 text-slate-800",
                              cell?.numeric ? "tabular-nums" : "",
                              cell?.changed === "appended"
                                ? "bg-emerald-50 text-emerald-900"
                                : cell?.changed === "value"
                                  ? "bg-amber-100 font-medium text-amber-950"
                                  : "",
                            ].join(" ")}
                            style={style}
                          >
                            {cell?.text ?? ""}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
          {!loading && snapshot?.truncated && (
            <p className="mt-2 text-xs text-slate-500">
              内容较大，仅显示前 {snapshot.rowCount} 行、{snapshot.columnCount} 列。
            </p>
          )}
        </div>
      </DialogContent>
    </Dialog>
  );
}
