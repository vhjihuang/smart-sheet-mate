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
import type { ColWidths, ExcelRow, MergeRange, RowRole, SheetOption } from "@/types";

interface TemplateConfigBoxProps {
  templateSheets: SheetOption[];
  currentTemplateSheetIndex: number;
  templateRows: ExcelRow[];
  rowRoles: RowRole[];
  loading: boolean;
  templatePath: string | null;
  isTemplateHeaderConfirmed: boolean;
  recommendationHints: string[];
  recommendationConfidence: "high" | "medium" | "low";
  merges?: MergeRange[];
  colWidths?: ColWidths;
  templateHeaderRowStart: number;
  templateHeaderRowEnd: number;
  onUploadTemplate: () => void;
  onTemplateSheetChange: (index: number) => void;
  onSetTemplateHeaderRowStart: (row: number) => void;
  onSetTemplateHeaderRowEnd: (row: number) => void;
  onConfirmTemplateHeader: () => void;
}

type TemplateAdjustMode = "header-start" | "header-end" | null;

export const TemplateConfigBox = ({
  templateSheets,
  currentTemplateSheetIndex,
  templateRows,
  rowRoles,
  loading,
  templatePath,
  isTemplateHeaderConfirmed,
  recommendationHints,
  recommendationConfidence,
  merges,
  colWidths,
  templateHeaderRowStart,
  templateHeaderRowEnd,
  onUploadTemplate,
  onTemplateSheetChange,
  onSetTemplateHeaderRowStart,
  onSetTemplateHeaderRowEnd,
  onConfirmTemplateHeader
}: TemplateConfigBoxProps) => {
  const [adjustMode, setAdjustMode] = useState<TemplateAdjustMode>(null);
  // 高级调整默认折叠，避免初始挂载时 confidence 仍是 "low" 导致误展开
  const [showAdvancedAdjust, setShowAdvancedAdjust] = useState(false);
  const currentTemplateSheet = templateSheets[currentTemplateSheetIndex];
  const activeAdjustMode = isTemplateHeaderConfirmed || templateRows.length === 0 ? null : adjustMode;

  const selectionLabel = useMemo(() => {
    switch (activeAdjustMode) {
      case "header-start":
        return "正在微调：模板表头起始行";
      case "header-end":
        return "正在微调：模板表头结束行";
      default:
        return null;
    }
  }, [activeAdjustMode]);

  const handlePreviewRowClick = (rowIndex: number) => {
    if (!activeAdjustMode) return;

    if (activeAdjustMode === "header-start") {
      onSetTemplateHeaderRowStart(rowIndex);
      if (rowIndex > templateHeaderRowEnd) {
        onSetTemplateHeaderRowEnd(rowIndex);
      }
      return;
    }

    onSetTemplateHeaderRowEnd(rowIndex < templateHeaderRowStart ? templateHeaderRowStart : rowIndex);
  };

  const headerSummary = templateHeaderRowStart === templateHeaderRowEnd
    ? `第 ${templateHeaderRowStart + 1} 行`
    : `第 ${templateHeaderRowStart + 1} - ${templateHeaderRowEnd + 1} 行`;

  return (
    <section className="flex-1 bg-white border border-gray-200 rounded-xl p-4 shadow-sm min-w-0 flex flex-col gap-2">
      <div className="flex items-center gap-2.5 flex-wrap pb-3 border-b border-gray-100" data-tour-id="tour-template-upload">
        <div className={`w-6 h-6 rounded-full flex items-center justify-center text-xs font-bold shrink-0 ${templatePath ? "bg-green-500 text-white" : "bg-blue-500 text-white"}`}>
          {templatePath ? <Check size={14} /> : "3"}
        </div>
        <h2 className="text-sm font-bold text-gray-800 shrink-0">目标模板</h2>

        <Button
          onClick={onUploadTemplate}
          disabled={loading}
          size="sm"
          className="bg-indigo-600 hover:bg-indigo-700 text-white shadow-sm h-7 px-2.5 text-[11px]"
        >
          <Upload size={12} className="mr-1" /> 上传模板
        </Button>

        {templatePath && (
          <span className="text-[10px] text-gray-400 font-mono bg-gray-50 px-1.5 py-0.5 rounded truncate max-w-[80px]" title={templatePath}>
            {templatePath.split(/[/\\]/).pop()}
          </span>
        )}

        {templateSheets.length > 1 && (
          <Select
            disabled={loading}
            value={currentTemplateSheetIndex.toString()}
            onValueChange={(v) => onTemplateSheetChange(Number(v))}
          >
            <SelectTrigger className="w-[120px] h-7 text-[10px] ml-auto">
              <SelectValue placeholder="模板工作表" />
            </SelectTrigger>
            <SelectContent>
              {templateSheets.map((sheet, index) => (
                <SelectItem key={`${sheet.SheetName}-${index}`} value={index.toString()}>
                  {sheet.SheetName}
                </SelectItem>
              ))}
            </SelectContent>
          </Select>
        )}
      </div>

      {templatePath && (
        <>
          <div className="flex items-center justify-between rounded-lg bg-indigo-50/40 px-3 py-2 text-[10px] text-indigo-700">
            <span className="font-bold">
              {currentTemplateSheet ? `当前工作表：${currentTemplateSheet.SheetName}` : "请选择模板工作表"}
            </span>
            <span className="font-medium">
              {isTemplateHeaderConfirmed ? "表头已确认" : "请确认模板表头"}
            </span>
          </div>

          {templateRows.length > 0 ? (
            <ExcelPreview
              rows={templateRows}
              title="模板"
              headerRange={{ start: templateHeaderRowStart, end: templateHeaderRowEnd }}
              rowRoles={rowRoles}
              merges={merges}
              colWidths={colWidths}
              onRowClick={handlePreviewRowClick}
              activeSelectionLabel={selectionLabel}
              hintText={
                activeAdjustMode
                  ? "请直接点击上方预览中的目标行，系统会立即更新模板表头范围。"
                  : "系统已先推荐模板表头；如果不准，再点下面按钮后直接点预览里的行微调。"
              }
            />
          ) : (
            <div className="flex min-h-[160px] items-center justify-center rounded-lg border border-dashed border-amber-200 bg-amber-50/60 px-4 text-center text-[11px] text-amber-700">
              当前模板工作表暂无可用数据，请切换到其他工作表。
            </div>
          )}

          {templateRows.length > 0 && (
            <div className="pt-1.5 flex justify-between items-center bg-gray-50/40 p-3 rounded-lg gap-3" data-tour-id="tour-template-header">
              <div className="flex items-start gap-2 min-0">
                <div className={`w-5 h-5 rounded-full flex items-center justify-center text-[10px] font-black shrink-0 ${isTemplateHeaderConfirmed ? "bg-green-500 text-white" : "bg-indigo-500 text-white"}`}>
                  {isTemplateHeaderConfirmed ? <Check size={12} /> : "4"}
                </div>
                <div className="space-y-2 min-w-0">
                  <div className="flex items-center gap-2 flex-wrap">
                  <span className="text-xs text-gray-400 font-bold uppercase tracking-tighter">识别结果</span>
                  <span className="text-xs rounded-full bg-indigo-50 px-2 py-0.5 font-black text-indigo-700">
                    表头：{headerSummary}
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
                    </div>
                  </CollapsibleContent>
                </Collapsible>
                </div>
              </div>

              <Button
                onClick={onConfirmTemplateHeader}
                className="bg-indigo-600 hover:bg-indigo-700 text-white h-7 text-xs px-2 ml-2 shadow-sm"
                size="sm"
              >
                使用当前结果
              </Button>
            </div>
          )}
        </>
      )}
    </section>
  );
};
