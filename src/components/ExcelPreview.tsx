import { useState, useMemo } from "react";
import { FileSpreadsheet, ChevronDown } from "lucide-react";
import type { ColWidths, ExcelRow, MergeRange, RowRole } from "@/types";
import { getColumnLabel } from "@/utils/excel";

interface ExcelPreviewProps {
  rows: ExcelRow[];
  title: string;
  headerRange?: { start: number; end: number } | null;
  dataRowStart?: number | null;
  rowRoles?: RowRole[];
  /** 合并单元格范围列表，用于还原视觉布局 */
  merges?: MergeRange[];
  /** 列宽（像素，与 SheetJS !cols 对应）；0 表示未指定，由前端兜底 */
  colWidths?: ColWidths;
  onRowClick?: (rowIndex: number) => void;
  activeSelectionLabel?: string | null;
  hintText?: string | null;
}

interface ResolvedCell {
  /** 渲染方式：normal=普通单元格，origin=合并区左上角，covered=被合并覆盖（不渲染） */
  kind: "normal" | "origin" | "covered";
  colspan?: number;
  rowspan?: number;
  /** 点击该单元格时触发的行号（合并区统一指向 startRow） */
  clickRow?: number;
}

/**
 * 构建单元格渲染信息：根据 merges 计算 colspan/rowspan 与覆盖关系
 * 复杂度 O(rows × merges × cols)，对预览规模（≤50 行 × ≤30 列 × ≤几十 merges）毫秒级
 */
function buildCellMatrix(
  rowCount: number,
  colCount: number,
  merges: MergeRange[],
): ResolvedCell[][] {
  // 预处理：把 merges 按行索引分组，加速查询
  const mergesByRow = new Map<number, MergeRange[]>();
  for (const m of merges) {
    for (let r = m.startRow; r <= m.endRow && r < rowCount; r++) {
      if (!mergesByRow.has(r)) mergesByRow.set(r, []);
      mergesByRow.set(r, mergesByRow.get(r)!.concat(m));
    }
  }

  const matrix: ResolvedCell[][] = [];
  for (let r = 0; r < rowCount; r++) {
    const rowCells: ResolvedCell[] = [];
    const rowMerges = mergesByRow.get(r) || [];
    for (let c = 0; c < colCount; c++) {
      const hit = rowMerges.find(
        (m) =>
          c >= m.startCol &&
          c <= m.endCol &&
          r >= m.startRow &&
          r <= m.endRow,
      );

      if (!hit) {
        rowCells.push({ kind: "normal" });
        continue;
      }

      if (r === hit.startRow && c === hit.startCol) {
        rowCells.push({
          kind: "origin",
          colspan: hit.endCol - hit.startCol + 1,
          rowspan: hit.endRow - hit.startRow + 1,
          clickRow: hit.startRow,
        });
      } else {
        // 被合并覆盖，跳过渲染
        rowCells.push({ kind: "covered" });
      }
    }
    matrix.push(rowCells);
  }
  return matrix;
}

export const ExcelPreview = ({
  rows,
  title,
  headerRange = null,
  dataRowStart = null,
  rowRoles = [],
  merges = [],
  colWidths = [],
  onRowClick,
  activeSelectionLabel = null,
  hintText = null,
}: ExcelPreviewProps) => {
  const isInteractive = typeof onRowClick === "function";
  const PREVIEW_LIMIT = 50;
  const [expanded, setExpanded] = useState(false);

  // 列数：取所有行最大长度，避免短行丢列
  const colCount = useMemo(
    () => (rows || []).reduce((max, r) => Math.max(max, r.DataList?.length || 0), 0),
    [rows],
  );

  const displayRows = useMemo(
    () => (expanded ? rows : (rows || []).slice(0, PREVIEW_LIMIT)),
    [rows, expanded],
  );

  // merges 按 displayRows 切片重算：endRow 不能超出实际显示行数，否则 rowspan 会越界
  const effectiveMerges = useMemo(() => {
    const limit = displayRows.length;
    return merges
      .filter((m) => m.startRow < limit)
      .map((m) => ({
        ...m,
        endRow: Math.min(m.endRow, limit - 1),
      }));
  }, [merges, displayRows.length]);

  // 预计算合并单元格矩阵（仅渲染所需范围）
  const cellMatrix = useMemo(
    () => buildCellMatrix(displayRows.length, colCount, effectiveMerges),
    [displayRows.length, colCount, effectiveMerges],
  );

  if (!rows || rows.length === 0) return null;

  const getRoleBadge = (role?: RowRole) => {
    switch (role) {
      case "title":
        return { label: "标题", className: "bg-slate-100 text-slate-600" };
      case "note":
        return { label: "说明", className: "bg-amber-100 text-amber-700" };
      case "separator":
      case "empty":
        return { label: "空隔", className: "bg-gray-100 text-gray-500" };
      case "repeat-header":
        return { label: "重复表头", className: "bg-violet-100 text-violet-700" };
      default:
        return null;
    }
  };
  const getRowRoleClassName = (role?: RowRole) => {
    switch (role) {
      case "title":
        return "bg-slate-50/80";
      case "note":
        return "bg-amber-50/80";
      case "separator":
      case "empty":
        return "bg-gray-50/60";
      case "repeat-header":
        return "bg-violet-50/80";
      default:
        return "";
    }
  };

  return (
    <div className="mt-3 border border-gray-100 rounded-lg overflow-hidden bg-white shadow-sm flex flex-col">
      {/* Header */}
      <div className="bg-gray-50/80 px-2 py-1.5 border-b border-gray-100 flex justify-between items-center backdrop-blur-sm z-10 sticky top-0">
        <div className="flex items-center gap-1.5">
          <div className="p-1 bg-blue-100 rounded">
            <FileSpreadsheet size={10} className="text-blue-600" />
          </div>
          <span className="text-[10px] font-bold text-gray-500 uppercase tracking-tight">{title} 数据预览</span>
        </div>
        <span className="text-[9px] bg-blue-50 text-blue-600 px-1.5 py-0.5 rounded-full font-black">
          已加载 {rows.length} 行
        </span>
      </div>

      {(activeSelectionLabel || hintText) && (
        <div className="border-b border-gray-100 bg-blue-50/40 px-3 py-2 text-[10px] text-blue-700">
          {activeSelectionLabel && (
            <div className="font-black uppercase tracking-wider">{activeSelectionLabel}</div>
          )}
          {hintText && <div className="mt-0.5 text-blue-600/90">{hintText}</div>}
        </div>
      )}

      {/* Scrollable Table */}
      <div className="max-h-48 overflow-auto scrollbar-thin scrollbar-thumb-gray-200 hover:scrollbar-thumb-gray-300">
        <table className="w-full table-fixed text-left border-collapse text-[10px]">
          <colgroup>
            <col className="w-[50px]" />
            {Array.from({ length: colCount }).map((_, i) => {
              const wpx = colWidths[i] || 0;
              // 有原始列宽就用之；没有就给一个保守默认（120px）保证可读
              const width = wpx > 0 ? `${wpx}px` : "120px";
              return <col key={i} style={{ width }} />;
            })}
          </colgroup>
          <thead className="sticky top-0 bg-white/95 backdrop-blur-sm shadow-sm z-10">
            <tr>
              <th className="p-1.5 border-b border-r border-gray-100 bg-gray-50/50 text-gray-400 text-center italic font-mono">#</th>
              {Array.from({ length: colCount }).map((_, i) => (
                <th
                  key={i}
                  className="p-1.5 border-b border-gray-100 font-bold text-gray-400 bg-gray-50/30 uppercase tracking-tighter"
                >
                  列 {getColumnLabel(i)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody className="divide-y divide-gray-50">
            {displayRows.map((row, i) => {
              const rowDataList = row.DataList || [];
              const resolvedRow = cellMatrix[i] || [];
              // 行级点击：合并区起点行也响应；非起点行若整行被覆盖则不响应
              const rowClickable = isInteractive;

              return (
                <tr
                  key={i}
                  role={rowClickable ? "button" : undefined}
                  tabIndex={rowClickable ? 0 : undefined}
                  aria-label={rowClickable ? `${title}第 ${i + 1} 行` : undefined}
                  onClick={rowClickable ? () => onRowClick(i) : undefined}
                  onKeyDown={rowClickable ? (event) => {
                    if (event.key === "Enter" || event.key === " ") {
                      event.preventDefault();
                      onRowClick(i);
                    }
                  } : undefined}
                  className={`group transition-colors ${
                    headerRange && i >= headerRange.start && i <= headerRange.end
                      ? "bg-blue-50/80"
                      : "hover:bg-blue-50/20"
                  } ${
                    dataRowStart === i ? "border-t-2 border-emerald-300 bg-emerald-50/70" : ""
                  } ${getRowRoleClassName(rowRoles[i])} ${rowClickable ? "cursor-pointer" : ""}`}
                >
                  <td className="p-1.5 border-r border-gray-50 bg-gray-50/20 text-gray-400 text-center font-mono font-bold group-hover:text-blue-500 transition-colors">
                    <div className="flex flex-col items-center gap-1">
                      <span>{i + 1}</span>
                      {getRoleBadge(rowRoles[i]) && (
                        <span className={`rounded px-1 py-0.5 text-[10px] font-black ${getRoleBadge(rowRoles[i])!.className}`}>
                          {getRoleBadge(rowRoles[i])!.label}
                        </span>
                      )}
                    </div>
                  </td>
                  {Array.from({ length: colCount }).map((_, j) => {
                    const cellInfo = resolvedRow[j];
                    if (!cellInfo || cellInfo.kind === "covered") {
                      // 被合并覆盖，不渲染该 <td>（左上角 cell 会用 colSpan/rowSpan 占位）
                      return null;
                    }

                    const cellValue = rowDataList[j] ?? "";
                    const isOrigin = cellInfo.kind === "origin";
                    // 合并区起点顶部对齐；所有单元格允许换行（避免长文本被截断）
                    const cellClass = isOrigin
                      ? "whitespace-normal break-words align-top"
                      : "whitespace-normal break-words";
                    // 表头行视觉强化：加粗居中
                    const isHeaderRow = headerRange
                      ? i >= headerRange.start && i <= headerRange.end
                      : false;
                    const headerClass = isHeaderRow
                      ? "text-center font-bold text-gray-800"
                      : "font-medium text-gray-600";

                    return (
                      <td
                        key={j}
                        colSpan={isOrigin ? cellInfo.colspan : undefined}
                        rowSpan={isOrigin ? cellInfo.rowspan : undefined}
                        className={`p-1.5 ${cellClass} ${headerClass} border-r border-gray-50`}
                        title={cellValue}
                      >
                        {cellValue}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
            {!expanded && rows.length > PREVIEW_LIMIT && (
              <tr>
                <td colSpan={colCount + 1} className="p-1 text-center bg-gray-50/10">
                  <button
                    onClick={(e) => { e.stopPropagation(); setExpanded(true); }}
                    className="text-[10px] text-blue-500 hover:text-blue-700 font-bold py-1 px-3 rounded-md hover:bg-blue-50 transition-colors flex items-center gap-1 mx-auto"
                  >
                    <ChevronDown size={12} /> 展开全部 {rows.length} 行
                  </button>
                </td>
              </tr>
            )}
            {expanded && rows.length > PREVIEW_LIMIT && (
              <tr>
                <td colSpan={colCount + 1} className="p-1 text-center bg-gray-50/10">
                  <button
                    onClick={(e) => { e.stopPropagation(); setExpanded(false); }}
                    className="text-[10px] text-gray-400 hover:text-gray-600 font-bold py-1 px-3 rounded-md hover:bg-gray-100 transition-colors mx-auto"
                  >
                    收起（默认显示前 {PREVIEW_LIMIT} 行）
                  </button>
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};
