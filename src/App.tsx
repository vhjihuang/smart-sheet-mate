import { useState, useMemo, useRef } from "react";
import {
  Download,
  Layers,
  AlertTriangle,
  ShieldCheck,
  Columns,
  Search,
  HelpCircle
} from "lucide-react";
import { DndContext, DragOverlay, closestCenter, type CollisionDetection, type DragStartEvent } from "@dnd-kit/core";
import { Toaster } from "sonner";
import { useExcelMapping } from "@/hooks/useExcelMapping";
import { useTour } from "@/hooks/useTour";
import { TourGuide } from "@/components/TourGuide";
import { ValidationDialog } from "@/components/ValidationDialog";
import { MultiLevelTable } from "@/components/MultiLevelTable";
import { DraggableItem } from "@/components/DraggableItem";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { ConfigPanel } from "@/components/ConfigPanel";
import "@/styles/tour.css";
import type { SourceColumn } from "@/types";
import { getFirstEffectiveDataRowIndex } from "@/utils/excel";

const columnClass = "px-3 py-2 bg-white border border-gray-200 rounded-lg text-sm font-medium shadow-sm flex items-center gap-2 cursor-grab active:cursor-grabbing hover:border-blue-300 hover:bg-blue-50/30 transition-all";

function App() {
  const [isConfigCollapsed, setIsConfigCollapsed] = useState(false);
  const { tourActive, markTourCompleted, resetTour } = useTour();
  const {
    mappings,
    slotConfigs,
    previewData,
    sourceColumns,
    targetColumns,
    error,
    activeId,
    loading,
    filePath,
    sheets,
    currentSheetIndex,
    rows,
    sourceRowRoles,
    sourceMerges,
    sourceColWidths,
    headerRowStart, setHeaderRowStart,
    headerRowEnd, setHeaderRowEnd,
    dataRowStart, setDataRowStart,
    sourceRecommendationHints,
    sourceRecommendationConfidence,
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
    templateHeaderRowStart, setTemplateHeaderRowStart,
    templateHeaderRowEnd, setTemplateHeaderRowEnd,
    handleDragStart,
    handleDragEnd,
    handleRemove,
    handleUpdate,
    handleUpdateSlotConfig,
    handleImport,
    handleSheetChange,
    handleUploadTemplate,
    handleTemplateSheetChange,
    handleDownload,
    handleLoadFile,
    confirmHeader,
    skipHeader,
    confirmTemplateHeader,
    activeData,
    isSourceMapped,
    isSheetLoaded,
    isHeaderConfirmed,
    // 验证对话框相关
    validationDialogOpen,
    setValidationDialogOpen,
    validationErrors,
    validationWarnings,
    performExport,
    autoMap
  } = useExcelMapping();

  const [searchTerm, setSearchTerm] = useState("");

  const filteredSourceColumns = useMemo(() => {
    return sourceColumns.filter((col: SourceColumn) =>
      col.label.toLowerCase().includes(searchTerm.toLowerCase())
    );
  }, [sourceColumns, searchTerm]);

  const previewSampleRow = useMemo(() => {
    const effectiveDataRowStart = getFirstEffectiveDataRowIndex(
      rows,
      dataRowStart,
      { start: headerRowStart, end: headerRowEnd },
    );
    return (
      rows
        .slice(Math.max(0, effectiveDataRowStart))
        .find((row) => row.DataList.some((cell) => cell?.trim()))
        ?.DataList || []
    );
  }, [dataRowStart, headerRowEnd, headerRowStart, rows]);



  const mappingContainerRect = useRef<DOMRect | null>(null);

  const onDragStartWrapper = (event: DragStartEvent) => {
    const mappingContainer = document.querySelector('[data-mapping-container="true"]');
    if (mappingContainer) {
      mappingContainerRect.current = mappingContainer.getBoundingClientRect();
    }
    handleDragStart(event);
  };

  const customCollisionDetection: CollisionDetection = (args) => {
    const collisions = closestCenter(args);
    const rect = mappingContainerRect.current;
    if (rect) {
      const { pointerCoordinates } = args;
      if (pointerCoordinates && (
        pointerCoordinates.x < rect.left ||
        pointerCoordinates.x > rect.right ||
        pointerCoordinates.y < rect.top ||
        pointerCoordinates.y > rect.bottom
      )) {
        return [];
      }
    }
    return collisions;
  };

  return (
    <div className="w-full h-screen flex flex-col bg-gray-50 font-sans antialiased overflow-hidden select-none">
      <Toaster position="top-right" richColors />
      <TourGuide active={tourActive} onComplete={markTourCompleted} onSkip={markTourCompleted} />

      {error && (
        <div className="mx-6 mt-4 p-3 bg-red-50 border border-red-200 rounded-lg text-red-600 text-xs shadow-sm flex items-center gap-2">
          <AlertTriangle size={14} />
          {error}
        </div>
      )}

      <DndContext onDragStart={onDragStartWrapper} onDragEnd={handleDragEnd} collisionDetection={customCollisionDetection}>
        <DragOverlay zIndex={1000}>
          {activeId && activeData && (
            <div className={`${columnClass} bg-blue-600 text-white border-blue-700 shadow-xl scale-105 rotate-1 transition-transform`}>
              {activeData.label}
            </div>
          )}
        </DragOverlay>

        <div className="flex-1 flex flex-col pt-12 px-6 pb-12 gap-6 min-h-0 overflow-hidden">
          <ConfigPanel
            isConfigCollapsed={isConfigCollapsed}
            onToggleCollapse={() => setIsConfigCollapsed((v) => !v)}
            filePath={filePath}
            sheets={sheets}
            currentSheetIndex={currentSheetIndex}
            rows={rows}
            headerRowStart={headerRowStart}
            headerRowEnd={headerRowEnd}
            dataRowStart={dataRowStart}
            isHeaderConfirmed={isHeaderConfirmed}
            isSheetLoaded={isSheetLoaded}
            loading={loading}
            sourceRecommendationHints={sourceRecommendationHints}
            sourceRecommendationConfidence={sourceRecommendationConfidence}
            sourceRowRoles={sourceRowRoles}
            sourceMerges={sourceMerges}
            sourceColWidths={sourceColWidths}
            onImport={handleImport}
            onLoadFile={handleLoadFile}
            onSheetChange={handleSheetChange}
            onSetHeaderRowStart={setHeaderRowStart}
            onSetHeaderRowEnd={setHeaderRowEnd}
            onSetDataRowStart={setDataRowStart}
            onConfirmHeader={confirmHeader}
            onSkipHeader={skipHeader}
            templatePath={templatePath}
            templateSheets={templateSheets}
            currentTemplateSheetIndex={currentTemplateSheetIndex}
            templateRows={templateRows}
            templateRowRoles={templateRowRoles}
            templateMerges={templateMerges}
            templateColWidths={templateColWidths}
            isTemplateHeaderConfirmed={isTemplateHeaderConfirmed}
            templateRecommendationHints={templateRecommendationHints}
            templateRecommendationConfidence={templateRecommendationConfidence}
            templateHeaderRowStart={templateHeaderRowStart}
            templateHeaderRowEnd={templateHeaderRowEnd}
            onUploadTemplate={handleUploadTemplate}
            onTemplateSheetChange={handleTemplateSheetChange}
            onSetTemplateHeaderRowStart={setTemplateHeaderRowStart}
            onSetTemplateHeaderRowEnd={setTemplateHeaderRowEnd}
            onConfirmTemplateHeader={confirmTemplateHeader}
            onSearchReset={() => setSearchTerm("")}
          />

          {/* 2. Workspace Area */}
          <div className="flex-1 flex flex-row gap-6 min-h-0 overflow-hidden">
            <aside className="w-64 min-w-48 resize-x shrink-0 flex flex-col bg-white border border-gray-200 rounded-2xl shadow-sm overflow-hidden" data-tour-id="tour-source-fields">
              <div className="p-4 border-b border-gray-100 flex items-center justify-between bg-white relative z-10 shadow-sm">
                <div className="flex items-center gap-2">
                  <div className="p-1.5 bg-blue-50 rounded-lg">
                    <Layers size={14} className="text-blue-500" />
                  </div>
                  <h2 className="text-xs font-black text-gray-800 uppercase tracking-widest">源文件字段</h2>
                </div>
                <span className="text-[10px] bg-blue-50 text-blue-600 px-2 py-0.5 rounded-full font-black ring-1 ring-blue-100">{sourceColumns.length}</span>
              </div>
              <div className="px-4 pb-2">
                <div className="relative group">
                  <Search size={12} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-gray-400 group-focus-within:text-blue-500 transition-colors" />
                  <Input
                    placeholder="搜索字段..."
                    className="pl-8 h-8 text-[11px] bg-gray-50/50 border-none rounded-lg focus-visible:ring-1 focus-visible:ring-blue-100 placeholder:text-gray-300"
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                  />
                </div>
                {!isHeaderConfirmed && rows.length > 0 && (
                  <p className="mt-2 text-[10px] font-medium text-amber-600">
                    先确认源表头，再开始拖拽字段，避免把错误表头带进映射。
                  </p>
                )}
              </div>
              <div className="flex-1 overflow-y-auto p-4 pt-0 flex flex-col gap-2 scrollbar-thin scrollbar-thumb-gray-200">
                {filteredSourceColumns.length === 0 ? (
                  <div className="py-20 text-center flex flex-col items-center gap-3">
                    <div className="w-10 h-10 border-2 border-dashed border-gray-200 rounded-full flex items-center justify-center">
                      <Search size={14} className="text-gray-200" />
                    </div>
                    <p className="text-[10px] text-gray-300 font-bold uppercase italic tracking-widest">
                      {searchTerm ? "无匹配字段" : "等待上传"}
                    </p>
                  </div>
                ) : (
                  filteredSourceColumns.map((col: SourceColumn) => (
                    <DraggableItem
                      key={col.id}
                      id={col.id}
                      name={col.label}
                      isDisabled={!isHeaderConfirmed || isSourceMapped(col.id)}
                    />
                  ))
                )}
              </div>
            </aside>

            <main className="flex-1 bg-white border border-gray-200 rounded-2xl shadow-sm overflow-hidden flex flex-col min-w-0" data-tour-id="tour-mapping-area">
              <div className="p-4 border-b border-gray-100 flex items-center justify-between bg-white relative z-10">
                <div className="flex items-center gap-3">
                  <div className="p-2 bg-emerald-50 rounded-xl">
                    <Columns size={16} className="text-emerald-600" />
                  </div>
                  <div>
                    <h2 className="text-sm font-black text-gray-800 tracking-tight flex items-center gap-2">
                      字段映射工坊
                      <span className="text-[10px] bg-emerald-50 text-emerald-600 px-1.5 py-0.5 rounded-full ring-1 ring-emerald-100 tracking-widest">LIVE</span>
                    </h2>
                    <p className="text-[10px] text-gray-400 font-bold uppercase tracking-tight">多维转换流水线 &middot; 实时预览产出</p>
                  </div>
                </div>

                <div className="flex items-center gap-2">
                  <Button
                    variant="outline"
                    size="sm"
                    onClick={autoMap}
                    disabled={!isHeaderConfirmed || !isTemplateHeaderConfirmed || sourceColumns.length === 0 || targetColumns.length === 0}
                    className="h-8 border-emerald-100 bg-emerald-50/30 text-emerald-700 hover:bg-emerald-100 hover:border-emerald-200 text-xs font-black rounded-lg transition-all active:scale-95 flex items-center gap-1.5 uppercase tracking-wider"
                  >
                    <ShieldCheck size={12} />
                    智能匹配
                  </Button>
                </div>
              </div>
              <div data-mapping-container="true" className="flex-1 overflow-auto p-4 scrollbar-thin scrollbar-thumb-gray-200">
                {targetColumns.length === 0 ? (
                  <div className="h-full flex flex-col items-center justify-center gap-4 text-gray-400">
                    <div className="w-16 h-16 rounded-full bg-gray-50 border-2 border-dashed border-gray-200 flex items-center justify-center">
                      <Columns size={24} className="text-gray-300" />
                    </div>
                    <div className="text-center max-w-xs">
                      <p className="text-sm font-bold text-gray-500 mb-1">
                        {filePath && !templatePath ? "请上传目标模板文件" : "等待模板数据"}
                      </p>
                      <p className="text-xs">
                        {filePath && !templatePath
                          ? "源文件已就绪，接下来请在上方【目标模板】区域上传模板并确认表头"
                          : "请在上方区域配置并确认【目标模板表头】"}
                      </p>
                    </div>
                  </div>
                ) : (
                  <MultiLevelTable
                    columns={targetColumns}
                    mappings={mappings}
                    previewData={previewData}
                    slotConfigs={slotConfigs}
                    firstRow={previewSampleRow}
                    sourceColumns={sourceColumns}
                    onRemove={handleRemove}
                    onUpdate={handleUpdate}
                    onUpdateSlotConfig={handleUpdateSlotConfig}
                  />
                )}
              </div>
            </main>
          </div>

          {/* 3. Footer Area */}
          <footer className="shrink-0 flex items-center justify-between py-1 px-1 mt-auto">
            <div className="flex items-center gap-4 text-[10px] text-gray-400 font-bold uppercase">
              {targetColumns.length > 0 && (
                <>
                  <span>
                    已映射 <span className="text-gray-700">{Object.values(mappings).filter((m) => m.length > 0).length}</span>
                    / {targetColumns.length} 列
                  </span>
                  {sourceColumns.length > 0 && (
                    <span>
                      源字段 {sourceColumns.length} 个
                    </span>
                  )}
                </>
              )}
            </div>
            <Button onClick={handleDownload} disabled={loading} className="bg-emerald-600 hover:bg-emerald-700 text-white px-8 h-10 text-xs font-black shadow-lg shadow-emerald-500/10 transition-all hover:scale-[1.02] active:scale-95 rounded-xl flex items-center gap-2 uppercase tracking-widest disabled:opacity-50 disabled:pointer-events-none" data-tour-id="tour-export-btn">
              <Download size={14} />
              生成并导出结果
            </Button>
          </footer>
        </div>

        <Button
          variant="ghost"
          size="sm"
          onClick={resetTour}
          className="fixed bottom-14 left-5 h-10 w-10 p-0 rounded-full bg-white/90 backdrop-blur-sm border border-gray-200 shadow-lg text-gray-400 hover:text-indigo-600 hover:bg-indigo-50 hover:shadow-xl transition-all duration-200 z-50"
          title="使用帮助"
        >
          <HelpCircle size={18} />
        </Button>
      </DndContext>

      {/* 验证对话框 */}
      <ValidationDialog
        open={validationDialogOpen}
        onOpenChange={setValidationDialogOpen}
        validationErrors={validationErrors}
        validationWarnings={validationWarnings}
        onExport={performExport}
      />
    </div>
  );
}

export default App;
