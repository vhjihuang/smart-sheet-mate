import { useState } from "react";
import { FileSpreadsheet, ChevronDown } from "lucide-react";
import type { ExcelRow, RowRole } from "@/types";
import { getColumnLabel } from "@/utils/excel";

interface ExcelPreviewProps {
  rows: ExcelRow[];
  title: string;
  headerRange?: { start: number; end: number } | null;
  dataRowStart?: number | null;
  rowRoles?: RowRole[];
  onRowClick?: (rowIndex: number) => void;
  activeSelectionLabel?: string | null;
  hintText?: string | null;
}

export const ExcelPreview = ({
  rows,
  title,
  headerRange = null,
  dataRowStart = null,
  rowRoles = [],
  onRowClick,
  activeSelectionLabel = null,
  hintText = null,
}: ExcelPreviewProps) => {
  if (!rows || rows.length === 0) return null;

  const isInteractive = typeof onRowClick === "function";
  const PREVIEW_LIMIT = 50;
  const [expanded, setExpanded] = useState(false);
  const displayRows = expanded ? rows : rows.slice(0, PREVIEW_LIMIT);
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
        <table className="w-full text-left border-collapse text-[10px]">
          <thead className="sticky top-0 bg-white/95 backdrop-blur-sm shadow-sm z-10">
            <tr>
              <th className="p-1.5 border-b border-r border-gray-100 bg-gray-50/50 text-gray-400 w-10 text-center italic font-mono">#</th>
              {rows[0]?.DataList?.map((_, i) => (
                <th 
                  key={i} 
                  className="p-1.5 border-b border-gray-100 font-bold text-gray-400 bg-gray-50/30 min-w-[100px] uppercase tracking-tighter"
                >
                  列 {getColumnLabel(i)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody className="divide-y divide-gray-50">
            {displayRows.map((row, i) => (
              <tr
                key={i}
                role={isInteractive ? "button" : undefined}
                tabIndex={isInteractive ? 0 : undefined}
                aria-label={isInteractive ? `${title}第 ${i + 1} 行` : undefined}
                onClick={isInteractive ? () => onRowClick(i) : undefined}
                onKeyDown={isInteractive ? (event) => {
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
                } ${getRowRoleClassName(rowRoles[i])} ${isInteractive ? "cursor-pointer" : ""}`}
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
                {(row.DataList || []).map((cell, j) => (
                  <td 
                    key={j} 
                    className="p-1.5 text-gray-600 whitespace-nowrap truncate max-w-[180px] font-medium" 
                    title={cell}
                  >
                    {cell || <span className="text-gray-300 italic text-[9px]">null</span>}
                  </td>
                ))}
              </tr>
            ))}
            {!expanded && rows.length > PREVIEW_LIMIT && (
              <tr>
                <td colSpan={(rows[0]?.DataList?.length || 0) + 1} className="p-1 text-center bg-gray-50/10">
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
                <td colSpan={(rows[0]?.DataList?.length || 0) + 1} className="p-1 text-center bg-gray-50/10">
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
