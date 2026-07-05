import { useMemo, useState } from "react";
import { Upload, Check, Settings2 } from "lucide-react";
import { Button } from "@/components/ui/button";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue
} from "@/components/ui/select";
import {
  Collapsible,
  CollapsibleTrigger,
  CollapsibleContent,
} from "@/components/ui/collapsible";
import { ExcelPreview } from "./ExcelPreview";
import type { ColWidths, ExcelRow, MergeRange, RowRole } from "@/types";

interface SheetOption {
  SheetName: string;
}

interface SourceConfigBoxProps {
  isSheetLoaded: boolean;
  loading: boolean;
  filePath: string | null;
  sheets: SheetOption[];
  currentSheetIndex: number;
  rows: ExcelRow[];
  rowRoles: RowRole[];
  headerRowStart: number;
  headerRowEnd: number;
  isHeaderConfirmed: boolean;
  recommendationHints: string[];
  recommendationConfidence: "high" | "medium" | "low";
  merges?: MergeRange[];
  colWidths?: ColWidths;
  onImport: () => void;
  onLoadFile: () => void;
  onSheetChange: (index: number) => void;
  onSetHeaderRowStart: (row: number) => void;
  onSetHeaderRowEnd: (row: number) => void;
  dataRowStart: number;
  onSetDataRowStart: (row: number) => void;
  onConfirmHeader: () => void;
  onSkipHeader: () => void;
}

type SourceAdjustMode = "header-start" | "header-end" | "data-start" | null;

export const SourceConfigBox = ({
  isSheetLoaded,
  loading,
  filePath,
  sheets,
  currentSheetIndex,
  rows,
  rowRoles,
  headerRowStart,
  headerRowEnd,
  isHeaderConfirmed,
  recommendationHints,
  recommendationConfidence,
  merges,
  colWidths,
  onImport,
  onLoadFile,
  onSheetChange,
  onSetHeaderRowStart,
  onSetHeaderRowEnd,
  dataRowStart,
  onSetDataRowStart,
  onConfirmHeader,
  onSkipHeader
}: SourceConfigBoxProps) => {
  const [adjustMode, setAdjustMode] = useState<SourceAdjustMode>(null);
  // 高级调整默认折叠，避免初始挂载时 confidence 仍是 "low" 导致误展开
  const [showAdvancedAdjust, setShowAdvancedAdjust] = useState(false);
  const activeAdjustMode = isHeaderConfirmed || rows.length === 0 ? null : adjustMode;

  const selectionLabel = useMemo(() => {
    switch (activeAdjustMode) {
      case "header-start":
        return "正在微调：表头起始行";
      case "header-end":
        return "正在微调：表头结束行";
      case "data-start":
        return "正在微调：数据起始行";
      default:
        return null;
    }
  }, [activeAdjustMode]);

  const handlePreviewRowClick = (rowIndex: number) => {
    if (!activeAdjustMode) return;

    if (activeAdjustMode === "header-start") {
      onSetHeaderRowStart(rowIndex);
      if (rowIndex > headerRowEnd) {
        onSetHeaderRowEnd(rowIndex);
      }
      return;
    }

    if (activeAdjustMode === "header-end") {
      onSetHeaderRowEnd(rowIndex < headerRowStart ? headerRowStart : rowIndex);
      return;
    }

    onSetDataRowStart(rowIndex <= headerRowEnd ? headerRowEnd + 1 : rowIndex);
  };

  const headerSummary = headerRowStart === headerRowEnd
    ? `第 ${headerRowStart + 1} 行`
    : `第 ${headerRowStart + 1} - ${headerRowEnd + 1} 行`;
  const dataSummary = rows.length > 0
    ? `第 ${Math.min(dataRowStart + 1, rows.length)} 行开始`
    : "暂无可用数据";

  return (
    <section className="flex-1 bg-white border border-gray-200 rounded-xl p-4 shadow-sm min-w-0 flex flex-col gap-2">
      {/* File Selection Header */}
      <div className="flex items-center gap-2.5 flex-wrap pb-3 border-b border-gray-100" data-tour-id="tour-source-file">
        <div className={`w-6 h-6 rounded-full flex items-center justify-center text-xs font-bold shrink-0 ${isSheetLoaded ? "bg-green-500 text-white" : "bg-blue-500 text-white"}`}>
          {isSheetLoaded ? <Check size={14} /> : "1"}
        </div>
        <h2 className="text-sm font-bold text-gray-800 shrink-0">源文件</h2>
        
        <Button 
          onClick={onImport} 
          disabled={loading} 
          size="sm" 
          className="bg-blue-600 hover:bg-blue-700 text-white shadow-sm h-7 px-2.5 text-[11px]"
        >
          <Upload size={12} className="mr-1" /> 选择文件
        </Button>
        
        {filePath && (
          <span className="text-[10px] text-gray-400 font-mono bg-gray-50 px-1.5 py-0.5 rounded truncate max-w-[80px]" title={filePath}>
            {filePath.split(/[/\\]/).pop()}
          </span>
        )}
        
        <div className="flex gap-1 ml-auto shrink-0" data-tour-id="tour-source-load">
          <Button 
            onClick={onLoadFile} 
            disabled={loading} 
            variant={isSheetLoaded ? "outline" : "default"} 
            className={!isSheetLoaded ? "bg-indigo-600 hover:bg-indigo-700 text-white h-7 px-2 text-xs" : "h-7 px-2 text-xs"}
            size="sm"
          >
            {isSheetLoaded ? "刷新" : "加载"}
          </Button>
          
          {sheets.length > 1 && (
            <Select 
              disabled={loading}
              value={currentSheetIndex.toString()} 
              onValueChange={(v) => onSheetChange(Number(v))}
            >
              <SelectTrigger className="w-[85px] h-7 text-[10px]">
                <SelectValue placeholder="子表" />
              </SelectTrigger>
              <SelectContent>
                {sheets.map((s, i) => (
                  <SelectItem key={i} value={i.toString()}>{s.SheetName}</SelectItem>
                ))}
              </SelectContent>
            </Select>
          )}
        </div>
      </div>

      {/* Data Preview & Header Config */}
      {rows.length > 0 && (
        <>
          <ExcelPreview
            rows={rows}
            title="源文件"
            headerRange={{ start: headerRowStart, end: headerRowEnd }}
            dataRowStart={dataRowStart}
            rowRoles={rowRoles}
            merges={merges}
            colWidths={colWidths}
            onRowClick={handlePreviewRowClick}
            activeSelectionLabel={selectionLabel}
            hintText={
              activeAdjustMode
                ? "请直接点击上方预览中的目标行，系统会立即更新推荐结果。"
                : "系统已先推荐表头与数据范围；如果不准，再点下面按钮后直接点预览里的行微调。"
            }
          />
          
          <div className="pt-1.5 flex justify-between items-center bg-gray-50/40 p-3 rounded-lg gap-3" data-tour-id="tour-source-header">
            <div className="flex items-start gap-2 min-w-0">
              <div className={`w-5 h-5 rounded-full flex items-center justify-center text-[10px] font-black shrink-0 ${isHeaderConfirmed ? "bg-green-500 text-white" : "bg-blue-500 text-white"}`}>
                {isHeaderConfirmed ? <Check size={12} /> : "2"}
              </div>
              <div className="space-y-2 min-w-0">
                <div className="flex items-center gap-2 flex-wrap">
                  <span className="text-xs text-gray-400 font-bold uppercase tracking-tighter">识别结果</span>
                  <span className="text-xs rounded-full bg-blue-50 px-2 py-0.5 font-black text-blue-700">
                    表头：{headerSummary}
                  </span>
                  <span className="text-xs rounded-full bg-emerald-50 px-2 py-0.5 font-black text-emerald-700">
                    数据：{dataSummary}
                  </span>
                  {recommendationConfidence === "low" && (
                    <span className="text-xs rounded-full bg-amber-50 px-2 py-0.5 font-black text-amber-700">
                      低置信度
                    </span>
                  )}
                </div>

                {recommendationHints.length > 0 && (
                  <div className="space-y-1">
                    {recommendationHints.slice(0, 3).map((hint) => (
                      <p key={hint} className="text-xs text-gray-500 leading-relaxed">
                        {hint}
                      </p>
                    ))}
                    {recommendationHints.length > 3 && (
                      <p className="text-xs text-gray-400 italic">
                        还有 {recommendationHints.length - 3} 条提示，请使用"高级调整"查看
                      </p>
                    )}
                  </div>
                )}

                <Collapsible open={showAdvancedAdjust} onOpenChange={setShowAdvancedAdjust}>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <CollapsibleTrigger asChild>
                      <Button
                        type="button"
                        variant={showAdvancedAdjust ? "default" : "outline"}
                        size="sm"
                        className="h-7 text-xs px-2"
                      >
                        <Settings2 size={12} className="mr-1" />
                        {showAdvancedAdjust ? "收起高级调整" : "高级调整"}
                      </Button>
                    </CollapsibleTrigger>
                    {activeAdjustMode && (
                      <Button
                        type="button"
                        variant="ghost"
                        size="sm"
                        className="h-7 text-xs px-2 text-gray-500"
                        onClick={() => setAdjustMode(null)}
                      >
                        结束微调
                      </Button>
                    )}
                  </div>
                  <CollapsibleContent>
                    <div className="flex flex-wrap gap-1.5 pt-1.5">
                      <Button
                        type="button"
                        variant={activeAdjustMode === "header-start" ? "default" : "outline"}
                        size="sm"
                        className="h-7 text-xs px-2"
                        onClick={() => setAdjustMode(activeAdjustMode === "header-start" ? null : "header-start")}
                      >
                        调整表头起点
                      </Button>
                      <Button
                        type="button"
                        variant={activeAdjustMode === "header-end" ? "default" : "outline"}
                        size="sm"
                        className="h-7 text-xs px-2"
                        onClick={() => setAdjustMode(activeAdjustMode === "header-end" ? null : "header-end")}
                      >
                        调整表头终点
                      </Button>
                      <Button
                        type="button"
                        variant={activeAdjustMode === "data-start" ? "default" : "outline"}
                        size="sm"
                        className="h-7 text-xs px-2"
                        onClick={() => setAdjustMode(activeAdjustMode === "data-start" ? null : "data-start")}
                      >
                        调整数据起始
                      </Button>
                    </div>
                  </CollapsibleContent>
                </Collapsible>
              </div>
            </div>
            
            <div className="flex gap-1 ml-2">
              <Button 
                onClick={onConfirmHeader} 
                className="bg-emerald-600 hover:bg-emerald-700 text-white h-7 text-xs px-2 shadow-sm" 
                size="sm"
              >
                使用当前结果
              </Button>
              <Button 
                onClick={onSkipHeader} 
                variant="ghost" 
                size="sm" 
                className="h-7 text-xs text-gray-400 px-1 hover:text-gray-600"
              >
                按首行处理
              </Button>
            </div>
          </div>
        </>
      )}
    </section>
  );
};
