import { useState, useMemo } from "react";
import type { ColWidths, ExcelRow, MergeRange, RowRole, SheetOption, TargetColumn, TemplateResponse, TemplateSheet } from "@/types";
import { safeCallParse } from "@/utils/bridge";
import { showToast } from "@/utils/toast";
import {
  analyzeSourceLayout,
  analyzeTemplateHeaderRange,
  parseSourceColumns,
  parseTargetColumnsFromRows,
  getRowRolesForRange,
} from "@/utils/excel";

interface SourceLoadResponse {
  LoadStatus: number;
  Message?: string;
  Data?: {
    Sheets?: SheetOption[];
    Rows?: ExcelRow[];
    Merges?: MergeRange[];
    ColWidths?: ColWidths;
    Last?: number;
  };
}

interface SimpleStatusResponse {
  Status: number;
  Message?: string;
}

interface UseWorkbookStateOptions {
  onMappingsReset: () => void;
  onSlotConfigsReset: () => void;
  onPreviewReset: () => void;
  onErrorReset: () => void;
  hasMappings: () => boolean;
}

export const useWorkbookState = ({
  onMappingsReset,
  onSlotConfigsReset,
  onPreviewReset,
  onErrorReset,
  hasMappings,
}: UseWorkbookStateOptions) => {
  const [loading, setLoading] = useState(false);
  const [filePath, setFilePath] = useState<string | null>(null);
  const [sheets, setSheets] = useState<SheetOption[]>([]);
  const [currentSheetIndex, setCurrentSheetIndex] = useState(0);
  const [last, setLast] = useState(0);
  const [rows, setRows] = useState<ExcelRow[]>([]);
  const [confirmedRange, setConfirmedRange] = useState<{ start: number; end: number } | null>(null);
  
  const [isSheetLoaded, setIsSheetLoaded] = useState(false);
  const [headerRowStart, setHeaderRowStart] = useState(0);
  const [headerRowEnd, setHeaderRowEnd] = useState(0);
  const [dataRowStart, setDataRowStart] = useState(1);
  const [isHeaderConfirmed, setIsHeaderConfirmed] = useState(false);
  const [sourceRecommendationHints, setSourceRecommendationHints] = useState<string[]>([]);
  const [sourceRecommendationConfidence, setSourceRecommendationConfidence] = useState<"high" | "medium" | "low">("low");
  const [sourceRepeatHeaderRows, setSourceRepeatHeaderRows] = useState<number[]>([]);
  const [sourceMerges, setSourceMerges] = useState<MergeRange[]>([]);
  const [sourceColWidths, setSourceColWidths] = useState<ColWidths>([]);

  const sourceColumns = useMemo(() => {
    if (!rows || rows.length === 0) return [];

    return parseSourceColumns(rows, headerRowStart, headerRowEnd);
  }, [headerRowEnd, headerRowStart, rows]);
  const sourceRowRoles = useMemo<RowRole[]>(
    () => getRowRolesForRange(rows, { start: headerRowStart, end: headerRowEnd }),
    [headerRowEnd, headerRowStart, rows],
  );

  const [templatePath, setTemplatePath] = useState<string | null>(null);
  const [templateSheets, setTemplateSheets] = useState<TemplateSheet[]>([]);
  const [currentTemplateSheetIndex, setCurrentTemplateSheetIndex] = useState(0);
  const [targetColumns, setTargetColumns] = useState<TargetColumn[]>([]);
  const [templateHeaderRowStart, setTemplateHeaderRowStart] = useState(0);
  const [templateHeaderRowEnd, setTemplateHeaderRowEnd] = useState(0);
  const [isTemplateHeaderConfirmed, setIsTemplateHeaderConfirmed] = useState(false);
  const [templateRecommendationHints, setTemplateRecommendationHints] = useState<string[]>([]);
  const [templateRecommendationConfidence, setTemplateRecommendationConfidence] = useState<"high" | "medium" | "low">("low");
  const [templateRepeatHeaderRows, setTemplateRepeatHeaderRows] = useState<number[]>([]);
  const [templateMerges, setTemplateMerges] = useState<MergeRange[]>([]);
  const [templateColWidths, setTemplateColWidths] = useState<ColWidths>([]);

  const templateRows = useMemo<ExcelRow[]>(() => {
    const currentSheet = templateSheets[currentTemplateSheetIndex];
    if (!currentSheet) {
      return [];
    }

    return currentSheet.Rows.map((row) => ({
      Index: row.I,
      DataList: row.R.map((cell) => cell.D),
    }));
  }, [currentTemplateSheetIndex, templateSheets]);
  const templateRowRoles = useMemo<RowRole[]>(
    () => getRowRolesForRange(templateRows, { start: templateHeaderRowStart, end: templateHeaderRowEnd }),
    [templateHeaderRowEnd, templateHeaderRowStart, templateRows],
  );

  const loadExcelData = async (selectedFilePath: string, page: number, lastValue = last) => {
    return safeCallParse<SourceLoadResponse>("Excel_Original_Load", {
      FilePath: selectedFilePath,
      Page: page,
      Last: lastValue,
    });
  };

  const resetSourceHeaderState = () => {
    setConfirmedRange(null);
    setHeaderRowStart(0);
    setHeaderRowEnd(0);
    setDataRowStart(1);
    setIsSheetLoaded(false);
    setIsHeaderConfirmed(false);
    setSourceRecommendationHints([]);
    setSourceRecommendationConfidence("low");
    setSourceRepeatHeaderRows([]);
    setSourceMerges([]);
    setSourceColWidths([]);
  };

  const invalidateConfirmedHeader = () => {
    setConfirmedRange(null);
    setIsHeaderConfirmed(false);
    onMappingsReset();
    onPreviewReset();
    onErrorReset();
  };

  const resetSourceDependents = () => {
    onMappingsReset();
    onSlotConfigsReset();
    onPreviewReset();
    onErrorReset();
  };

  const resetTemplateHeaderState = () => {
    setTemplateHeaderRowStart(0);
    setTemplateHeaderRowEnd(0);
    setIsTemplateHeaderConfirmed(false);
    setTargetColumns([]);
    setTemplateRecommendationHints([]);
    setTemplateRecommendationConfidence("low");
    setTemplateRepeatHeaderRows([]);
    setTemplateMerges([]);
    setTemplateColWidths([]);
  };

  const invalidateTemplateHeader = () => {
    setIsTemplateHeaderConfirmed(false);
    setTargetColumns([]);
    onMappingsReset();
    onSlotConfigsReset();
    onPreviewReset();
    onErrorReset();
  };

  const applyRows = (
    loadedRows: ExcelRow[],
    loadedMerges: MergeRange[] = [],
    loadedColWidths: ColWidths = [],
  ) => {
    setConfirmedRange(null);
    setIsHeaderConfirmed(false);

    if (loadedRows.length === 0) {
      setHeaderRowStart(0);
      setHeaderRowEnd(0);
      setDataRowStart(1);
      setRows([]);
      setSourceMerges([]);
      setSourceColWidths([]);
      return;
    }

    const nextRows = loadedRows.slice(0, 100);
    const recommendation = analyzeSourceLayout(nextRows);

    setRows(nextRows);
    setHeaderRowStart(recommendation.headerStart);
    setHeaderRowEnd(recommendation.headerEnd);
    setDataRowStart(recommendation.dataStart);
    setSourceRecommendationHints(recommendation.metadata.hints);
    setSourceRecommendationConfidence(recommendation.metadata.confidence);
    setSourceRepeatHeaderRows(recommendation.metadata.repeatHeaderRows);
    setSourceMerges(loadedMerges);
    setSourceColWidths(loadedColWidths);
  };

  const applyTemplateHeaderRecommendation = (sheet?: TemplateSheet) => {
    const currentRows = (sheet?.Rows || []).map((row) => ({
      Index: row.I,
      DataList: row.R.map((cell) => cell.D),
    }));
    const recommendation = analyzeTemplateHeaderRange(currentRows);

    setTemplateHeaderRowStart(recommendation.headerStart);
    setTemplateHeaderRowEnd(recommendation.headerEnd);
    setTemplateRecommendationHints(recommendation.metadata.hints);
    setTemplateRecommendationConfidence(recommendation.metadata.confidence);
    setTemplateRepeatHeaderRows(recommendation.metadata.repeatHeaderRows);
  };

  const resetSourceFlow = () => {
    setSheets([]);
    setRows([]);
    setCurrentSheetIndex(0);
    setLast(0);
    resetSourceHeaderState();
    resetSourceDependents();
  };

  const loadSheetData = async (selectedFilePath: string, sheetIndex = 0, lastValue = last) => {
    setLoading(true);
    try {
      // Step 1: 请求 page=0 获取 Sheet 列表
      const sheetListData = await loadExcelData(selectedFilePath, 0, lastValue);
      if (sheetListData.LoadStatus !== 1) {
        showToast("error", sheetListData.Message || "加载失败");
        return;
      }

      if (sheetListData.Data?.Sheets) {
        setSheets(sheetListData.Data.Sheets);
      }

      // Step 2: 加载指定 Sheet 的数据
      const page = sheetIndex + 1;
      const data = await loadExcelData(selectedFilePath, page, lastValue);
      if (data.LoadStatus !== 1) {
        showToast("error", data.Message || "加载失败");
        return;
      }

      setCurrentSheetIndex(sheetIndex);
      resetSourceDependents();

      applyRows(data.Data?.Rows || [], data.Data?.Merges || [], data.Data?.ColWidths || []);
      if (data.Data?.Last !== undefined) {
        setLast(data.Data.Last);
      }

      setIsSheetLoaded(true);
      showToast("success", data.Message || "加载成功");
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : "通信失败";
      showToast("error", message);
    } finally {
      setLoading(false);
    }
  };

  const handleImport = async () => {
    try {
      const response = await safeCallParse<{ SelectStatus: number; FilePath?: string; Message?: string }>(
        "Excel_Original_Select",
      );
      if (response.SelectStatus !== 1 || !response.FilePath) {
        showToast("error", response.Message || "选择失败");
        return;
      }

      setFilePath(response.FilePath);
      resetSourceFlow();
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : "导入失败";
      showToast("error", message);
    }
  };

  const handleLoadFile = async () => {
    if (!filePath) {
      showToast("error", "请先选择源文件");
      return;
    }

    if (isSheetLoaded && (isHeaderConfirmed || hasMappings())) {
      const confirmed = window.confirm(
        "重新加载源文件将重新识别表头，并清空当前映射与预览结果，是否继续？",
      );
      if (!confirmed) {
        return;
      }
    }

    await loadSheetData(filePath, currentSheetIndex, last);
  };

  const handleSheetChange = async (value: number | null, hasMappings: boolean) => {
    if (value === null) return;

    if (hasMappings) {
      const confirmed = window.confirm(
        "切换工作表将清空当前的映射配置，是否继续？\n\n提示：建议先导出当前配置，避免数据丢失。",
      );
      if (!confirmed) {
        return;
      }
    }

    const page = value + 1;

    if (!filePath) return;

    setLoading(true);
    try {
      const data = await loadExcelData(filePath, page, last);
      if (data.LoadStatus !== 1) {
        showToast("error", data.Message || "加载失败");
        return;
      }

      setCurrentSheetIndex(value);
      setRows([]);
      resetSourceHeaderState();
      onMappingsReset();
      onSlotConfigsReset();
      onPreviewReset();
      onErrorReset();

      if (data.Data?.Rows) {
        applyRows(data.Data.Rows, data.Data?.Merges || [], data.Data?.ColWidths || []);
      }
      if (data.Data?.Last !== undefined) {
        setLast(data.Data.Last);
      }

      setIsSheetLoaded(true);
      showToast("success", data.Message || "加载成功");
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : "通信失败";
      showToast("error", message);
    } finally {
      setLoading(false);
    }
  };

  const confirmHeader = async () => {
    if (!filePath) {
      showToast("error", "请先选择源文件");
      return;
    }
    if (headerRowStart > headerRowEnd) {
      showToast("error", "起始行不能大于结束行");
      return;
    }
    
    try {
      const response = await safeCallParse<SimpleStatusResponse>("Excel_SetHeaderRows", {
        FilePath: filePath,
        HeaderRowStart: headerRowStart,
        HeaderRowEnd: headerRowEnd,
      });

      if (response.Status === 1) {
        setConfirmedRange({ start: headerRowStart, end: headerRowEnd });
        if (dataRowStart < headerRowEnd + 1) {
          setDataRowStart(headerRowEnd + 1);
        }
        onMappingsReset();
        onPreviewReset();
        onErrorReset();
        setIsHeaderConfirmed(true);
        showToast("success", "表头已确认");
        return;
      }

      showToast("error", response.Message || "表头设置失败");
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : "表头确认失败";
      showToast("error", message);
    }
  };

  const skipHeader = () => {
    setHeaderRowStart(0);
    setHeaderRowEnd(0);
    setDataRowStart(1);
    setConfirmedRange({ start: 0, end: 0 });
    setIsHeaderConfirmed(true);
    onMappingsReset();
    onPreviewReset();
    onErrorReset();
    showToast("success", "已跳过");
  };

  const handleUploadTemplate = async () => {
    setLoading(true);
    try {
      const response = await safeCallParse<TemplateResponse>("Excel_Template_Load");
      if (response.LoadStatus !== 1) {
        showToast("error", response.Message || "模板加载失败");
        return;
      }

      if (!response.Template) {
        showToast("error", "模板数据为空");
        return;
      }

      const nextTemplateSheets = response.Template.Sheets || [];
      if (nextTemplateSheets.length === 0) {
        showToast("error", "模板数据为空");
        return;
      }

      setTemplatePath(response.FilePath || null);
      setTemplateSheets(nextTemplateSheets);
      setCurrentTemplateSheetIndex(0);
      resetTemplateHeaderState();
      applyTemplateHeaderRecommendation(nextTemplateSheets[0]);
      setTemplateMerges(nextTemplateSheets[0]?.Merges || []);
      setTemplateColWidths(nextTemplateSheets[0]?.ColWidths || []);
      onMappingsReset();
      onSlotConfigsReset();
      onPreviewReset();
      onErrorReset();

      const message = nextTemplateSheets.length > 1
        ? "模板加载成功，请选择目标工作表并确认模板表头"
        : "模板加载成功，请确认模板表头";
      showToast("success", message);
    } catch {
      showToast("error", "模板加载失败");
    } finally {
      setLoading(false);
    }
  };

  const handleTemplateSheetChange = (value: number | null) => {
    if (value === null || value === currentTemplateSheetIndex) {
      return;
    }

    const nextSheet = templateSheets[value];
    if (!nextSheet) {
      return;
    }

    if (isTemplateHeaderConfirmed || targetColumns.length > 0 || hasMappings()) {
      const confirmed = window.confirm(
        `切换模板工作表将清空当前已确认的模板表头、目标列和映射配置，是否继续？\n\n将切换到：${nextSheet.SheetName}`,
      );
      if (!confirmed) {
        return;
      }
    }

    setCurrentTemplateSheetIndex(value);
    resetTemplateHeaderState();
    applyTemplateHeaderRecommendation(nextSheet);
    setTemplateMerges(nextSheet?.Merges || []);
    setTemplateColWidths(nextSheet?.ColWidths || []);
    onMappingsReset();
    onSlotConfigsReset();
    onPreviewReset();
    onErrorReset();

    if (nextSheet.Rows.length === 0) {
      showToast("info", `已切换到模板工作表“${nextSheet.SheetName}”，该工作表暂无可用数据`);
      return;
    }

    showToast("info", `已切换到模板工作表“${nextSheet.SheetName}”，请重新确认模板表头`);
  };

  const confirmTemplateHeader = async () => {
    if (!templatePath) {
      showToast("error", "请先上传模板文件");
      return;
    }
    if (templateRows.length === 0) {
      showToast("error", "当前模板工作表没有可用数据，请先切换到有内容的工作表");
      return;
    }
    if (templateHeaderRowStart > templateHeaderRowEnd) {
      showToast("error", "模板表头起始行不能大于结束行");
      return;
    }

    if (hasMappings()) {
      const confirmed = window.confirm(
        "重新确认模板表头将清空当前的映射配置，是否继续？",
      );
      if (!confirmed) return;
    }

    const nextTargetColumns = parseTargetColumnsFromRows(
      templateRows,
      templateHeaderRowStart,
      templateHeaderRowEnd,
    );

    try {
      const response = await safeCallParse<SimpleStatusResponse>("Excel_SetTemplateHeaderRows", {
        FilePath: templatePath,
        SheetIndex: currentTemplateSheetIndex,
        HeaderRowStart: templateHeaderRowStart,
        HeaderRowEnd: templateHeaderRowEnd,
      });

      if (response.Status === 1) {
        setTargetColumns(nextTargetColumns);
        onMappingsReset();
        onSlotConfigsReset();
        onPreviewReset();
        onErrorReset();
        setIsTemplateHeaderConfirmed(true);
        showToast("success", "模板表头已确认，目标列已更新");
      } else {
        showToast("error", response.Message || "模板表头设置失败");
      }
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : "模板表头确认失败";
      showToast("error", message);
    }
  };

  const onHeaderRowStartChange = (value: number) => {
    setHeaderRowStart(value);
    if (confirmedRange || isHeaderConfirmed) {
      invalidateConfirmedHeader();
    }
  };

  const onHeaderRowEndChange = (value: number) => {
    setHeaderRowEnd(value);
    if (confirmedRange || isHeaderConfirmed) {
      invalidateConfirmedHeader();
    }
  };

  const onTemplateHeaderRowStartChange = (value: number) => {
    setTemplateHeaderRowStart(value);
    if (isTemplateHeaderConfirmed || targetColumns.length > 0) {
      invalidateTemplateHeader();
    }
  };

  const onTemplateHeaderRowEndChange = (value: number) => {
    setTemplateHeaderRowEnd(value);
    if (isTemplateHeaderConfirmed || targetColumns.length > 0) {
      invalidateTemplateHeader();
    }
  };

  return {
    loading,
    setLoading,
    filePath,
    setFilePath,
    sheets,
    currentSheetIndex,
    last,
    rows,
    sourceColumns,
    sourceRowRoles,
    sourceRecommendationHints,
    sourceRecommendationConfidence,
    sourceRepeatHeaderRows,
    sourceMerges,
    sourceColWidths,
    targetColumns,
    isSheetLoaded,
    headerRowStart,
    setHeaderRowStart: onHeaderRowStartChange,
    headerRowEnd,
    setHeaderRowEnd: onHeaderRowEndChange,
    dataRowStart,
    setDataRowStart,
    isHeaderConfirmed,
    templatePath,
    templateSheets,
    currentTemplateSheetIndex,
    templateRows,
    templateRowRoles,
    isTemplateHeaderConfirmed,
    templateRecommendationHints,
    templateRecommendationConfidence,
    templateRepeatHeaderRows,
    templateMerges,
    templateColWidths,
    templateHeaderRowStart,
    setTemplateHeaderRowStart: onTemplateHeaderRowStartChange,
    templateHeaderRowEnd,
    setTemplateHeaderRowEnd: onTemplateHeaderRowEndChange,
    handleImport,
    handleLoadFile,
    handleSheetChange,
    handleUploadTemplate,
    handleTemplateSheetChange,
    loadSheetData,
    confirmHeader,
    skipHeader,
    confirmTemplateHeader,
  };
};
