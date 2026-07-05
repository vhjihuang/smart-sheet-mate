import {
  LayoutGrid,
  ChevronUp,
  ChevronDown,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { SourceConfigBox } from "@/components/SourceConfigBox";
import { TemplateConfigBox } from "@/components/TemplateConfigBox";
import {
  Collapsible,
  CollapsibleTrigger,
  CollapsibleContent,
} from "@/components/ui/collapsible";
import type { ColWidths, ExcelRow, MergeRange, RowRole } from "@/types";

interface ConfigPanelProps {
  isConfigCollapsed: boolean;
  onToggleCollapse: () => void;
  // SourceConfigBox 相关
  filePath: string | null;
  sheets: { SheetName: string }[];
  currentSheetIndex: number;
  rows: ExcelRow[];
  headerRowStart: number;
  headerRowEnd: number;
  dataRowStart: number;
  isHeaderConfirmed: boolean;
  isSheetLoaded: boolean;
  loading: boolean;
  sourceRecommendationHints: string[];
  sourceRecommendationConfidence: "high" | "medium" | "low";
  sourceRowRoles: RowRole[];
  sourceMerges: MergeRange[];
  sourceColWidths: ColWidths;
  onImport: () => void;
  onLoadFile: () => void;
  onSheetChange: (index: number) => void;
  onSetHeaderRowStart: (row: number) => void;
  onSetHeaderRowEnd: (row: number) => void;
  onSetDataRowStart: (row: number) => void;
  onConfirmHeader: () => void;
  onSkipHeader: () => void;
  // TemplateConfigBox 相关
  templatePath: string | null;
  templateSheets: { SheetName: string }[];
  currentTemplateSheetIndex: number;
  templateRows: ExcelRow[];
  templateRowRoles: RowRole[];
  templateMerges: MergeRange[];
  templateColWidths: ColWidths;
  isTemplateHeaderConfirmed: boolean;
  templateRecommendationHints: string[];
  templateRecommendationConfidence: "high" | "medium" | "low";
  templateHeaderRowStart: number;
  templateHeaderRowEnd: number;
  onUploadTemplate: () => void;
  onTemplateSheetChange: (index: number) => void;
  onSetTemplateHeaderRowStart: (row: number) => void;
  onSetTemplateHeaderRowEnd: (row: number) => void;
  onConfirmTemplateHeader: () => void;
  onSearchReset: () => void;
}

export const ConfigPanel = ({
  isConfigCollapsed,
  onToggleCollapse,
  filePath,
  sheets,
  currentSheetIndex,
  rows,
  headerRowStart,
  headerRowEnd,
  dataRowStart,
  isHeaderConfirmed,
  isSheetLoaded,
  loading,
  sourceRecommendationHints,
  sourceRecommendationConfidence,
  sourceRowRoles,
  sourceMerges,
  sourceColWidths,
  onImport,
  onLoadFile,
  onSheetChange,
  onSetHeaderRowStart,
  onSetHeaderRowEnd,
  onSetDataRowStart,
  onConfirmHeader,
  onSkipHeader,
  templatePath,
  templateSheets,
  currentTemplateSheetIndex,
  templateRows,
  templateRowRoles,
  templateMerges,
  templateColWidths,
  isTemplateHeaderConfirmed,
  templateRecommendationHints,
  templateRecommendationConfidence,
  templateHeaderRowStart,
  templateHeaderRowEnd,
  onUploadTemplate,
  onTemplateSheetChange,
  onSetTemplateHeaderRowStart,
  onSetTemplateHeaderRowEnd,
  onConfirmTemplateHeader,
  onSearchReset,
}: ConfigPanelProps) => {
  return (
    <section className="shrink-0" data-tour-id="tour-config-center">
      <Collapsible open={!isConfigCollapsed} onOpenChange={(open) => { if (open !== !isConfigCollapsed) onToggleCollapse(); }}>
        <div
          className={`
            bg-white border border-gray-200 shadow-sm transition-all duration-300 ease-in-out
            ${isConfigCollapsed ? "rounded-xl border-blue-100 cursor-pointer hover:border-blue-300" : "rounded-xl"}
            p-4
          `}
        >
          <div className={`flex items-center justify-between ${!isConfigCollapsed ? "mb-4" : ""} h-9 transition-all duration-300`}>
            <CollapsibleTrigger asChild>
              <div className="flex items-center gap-3 cursor-pointer group">
                <div className="flex items-center justify-center transition-all duration-300 w-9 h-9 bg-indigo-600 rounded-xl shrink-0">
                  <LayoutGrid className="text-white transition-transform duration-300 group-hover:scale-110" size={18} />
                </div>
                <div className="flex flex-col justify-center h-9 font-sans overflow-hidden">
                  <h1 className={`font-extrabold text-gray-900 tracking-tight uppercase leading-none transition-all duration-300 ${isConfigCollapsed ? "text-sm text-gray-800" : "text-base"}`}>
                    {isConfigCollapsed ? "配置工作台" : "配置中心"}
                    {isConfigCollapsed && (
                      <span className="ml-1.5 text-[10px] bg-blue-100/50 text-blue-600 px-1.5 py-0.5 rounded uppercase font-black tracking-tight opacity-0 group-hover:opacity-100 transition-opacity">Collapsed</span>
                    )}
                  </h1>
                </div>
              </div>
            </CollapsibleTrigger>

            <CollapsibleTrigger asChild>
              <Button
                variant={isConfigCollapsed ? "ghost" : "outline"}
                size="sm"
                className={`
                  shadow-blue-500/5 gap-2 h-9 px-4 justify-start rounded-xl font-black transition-all duration-300 text-xs
                  ${isConfigCollapsed ? "bg-blue-50 text-blue-600 hover:bg-blue-600 hover:text-white" : "bg-white/80 backdrop-blur-md border-blue-100 text-blue-600 hover:bg-blue-600 hover:text-white shadow-xl"}
                `}
              >
                <div className="flex items-center gap-2 min-w-0 pointer-events-none">
                  <div className="w-4 flex items-center justify-center shrink-0">
                    {isConfigCollapsed ? (
                      <ChevronDown size={14} className="stroke-[3px]" />
                    ) : (
                      <ChevronUp size={14} className="stroke-[3px]" />
                    )}
                  </div>
                  <span className="truncate">
                    {isConfigCollapsed ? "修改配置" : "收起配置"}
                  </span>
                </div>
              </Button>
            </CollapsibleTrigger>
          </div>

          <CollapsibleContent forceMount className="collapsible-content">
            <div className="flex flex-row gap-4 pt-2 pb-1">
              <SourceConfigBox
                key={`${filePath ?? "source"}-${currentSheetIndex}`}
                isSheetLoaded={isSheetLoaded}
                loading={loading}
                filePath={filePath}
                sheets={sheets}
                currentSheetIndex={currentSheetIndex}
                rows={rows}
                headerRowStart={headerRowStart}
                headerRowEnd={headerRowEnd}
                isHeaderConfirmed={isHeaderConfirmed}
                recommendationHints={sourceRecommendationHints}
                recommendationConfidence={sourceRecommendationConfidence}
                rowRoles={sourceRowRoles}
                merges={sourceMerges}
                colWidths={sourceColWidths}
                onImport={onImport}
                onLoadFile={onLoadFile}
                onSheetChange={onSheetChange}
                onSetHeaderRowStart={onSetHeaderRowStart}
                onSetHeaderRowEnd={onSetHeaderRowEnd}
                dataRowStart={dataRowStart}
                onSetDataRowStart={onSetDataRowStart}
                onConfirmHeader={() => {
                  onConfirmHeader();
                  onSearchReset();
                }}
                onSkipHeader={() => {
                  onSkipHeader();
                  onSearchReset();
                }}
              />

              <TemplateConfigBox
                key={`${templatePath ?? "template"}-${currentTemplateSheetIndex}`}
                templateSheets={templateSheets}
                currentTemplateSheetIndex={currentTemplateSheetIndex}
                templateRows={templateRows}
                loading={loading}
                templatePath={templatePath}
                isTemplateHeaderConfirmed={isTemplateHeaderConfirmed}
                recommendationHints={templateRecommendationHints}
                recommendationConfidence={templateRecommendationConfidence}
                rowRoles={templateRowRoles}
                merges={templateMerges}
                colWidths={templateColWidths}
                templateHeaderRowStart={templateHeaderRowStart}
                templateHeaderRowEnd={templateHeaderRowEnd}
                onUploadTemplate={onUploadTemplate}
                onTemplateSheetChange={onTemplateSheetChange}
                onSetTemplateHeaderRowStart={onSetTemplateHeaderRowStart}
                onSetTemplateHeaderRowEnd={onSetTemplateHeaderRowEnd}
                onConfirmTemplateHeader={onConfirmTemplateHeader}
              />
            </div>
          </CollapsibleContent>
        </div>
      </Collapsible>
    </section>
  );
};
