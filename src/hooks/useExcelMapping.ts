import { useState, useCallback, useMemo } from "react";
import type { DragEndEvent, DragStartEvent } from "@dnd-kit/core";
import { arrayMove } from "@dnd-kit/sortable";
import type { MappingNode, SlotConfig, TransformStep } from "@/types";
import { generateId, getLeafColumns } from "@/utils/excel";
import { showToast } from "@/utils/toast";
import { usePreviewExport } from "./usePreviewExport";
import { useWorkbookState } from "./useWorkbookState";

export const useExcelMapping = () => {
  const [mappings, setMappings] = useState<Record<string, MappingNode[]>>({});
  const [slotConfigs, setSlotConfigs] = useState<Record<string, SlotConfig>>({});
  const [error, setError] = useState<string | null>(null);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [activeType, setActiveType] = useState<"source" | "sortable" | null>(null);

  const workbookState = useWorkbookState({
    onMappingsReset: () => setMappings({}),
    onSlotConfigsReset: () => setSlotConfigs({}),
    onPreviewReset: () => previewExport.setPreviewData({}),
    onErrorReset: () => setError(null),
    hasMappings: () => Object.values(mappings).some((nodes) => nodes.length > 0),
  });

  const previewExport = usePreviewExport({
    mappings,
    slotConfigs,
    rows: workbookState.rows,
    sourceColumns: workbookState.sourceColumns,
    sourceRowRoles: workbookState.sourceRowRoles,
    targetColumns: workbookState.targetColumns,
    filePath: workbookState.filePath,
    templatePath: workbookState.templatePath,
    headerRowStart: workbookState.headerRowStart,
    headerRowEnd: workbookState.headerRowEnd,
    templateHeaderRowStart: workbookState.templateHeaderRowStart,
    templateHeaderRowEnd: workbookState.templateHeaderRowEnd,
    currentSheetIndex: workbookState.currentSheetIndex,
    currentTemplateSheetIndex: workbookState.currentTemplateSheetIndex,
    templateRows: workbookState.templateRows,
    dataRowStart: workbookState.dataRowStart,
    isHeaderConfirmed: workbookState.isHeaderConfirmed,
    isTemplateHeaderConfirmed: workbookState.isTemplateHeaderConfirmed,
    setLoading: workbookState.setLoading,
  });

  const isSourceMapped = (sourceId: string): boolean => {
    for (const nodes of Object.values(mappings)) {
      for (const node of nodes) {
        if (node.sourceId === sourceId) {
          return true;
        }
      }
    }
    return false;
  };

  const findSourceTargetIdInMappings = (
    mappingState: Record<string, MappingNode[]>,
    nodeId: string,
  ): string | null => {
    for (const [targetId, nodes] of Object.entries(mappingState)) {
      if (nodes.some((node) => node.id === nodeId)) {
        return targetId;
      }
    }
    return null;
  };

  const findSourceTargetId = (nodeId: string): string | null => {
    return findSourceTargetIdInMappings(mappings, nodeId);
  };

  const resolveTargetIdFromOverId = (
    overId: string,
    mappingState: Record<string, MappingNode[]>,
  ): string | null => {
    if (overId.startsWith("slot-")) {
      return overId.replace("slot-", "");
    }

    const directTargetId = findSourceTargetIdInMappings(mappingState, overId);
    if (directTargetId) {
      return directTargetId;
    }

    if (overId.startsWith("mapping-")) {
      return findSourceTargetIdInMappings(mappingState, overId.replace("mapping-", ""));
    }

    return null;
  };

  const resolveNodeIdFromOverId = (
    overId: string,
    targetId: string,
    mappingState: Record<string, MappingNode[]>,
  ): string | null => {
    const targetNodes = mappingState[targetId] || [];
    if (targetNodes.some((node) => node.id === overId)) {
      return overId;
    }

    if (overId.startsWith("mapping-")) {
      const nestedNodeId = overId.replace("mapping-", "");
      if (targetNodes.some((node) => node.id === nestedNodeId)) {
        return nestedNodeId;
      }
    }

    return null;
  };

  const handleDragStart = (event: DragStartEvent) => {
    const nextActiveId = event.active.id as string;
    setActiveId(nextActiveId);
    setError(null);

    if (nextActiveId.startsWith("src-")) {
      setActiveType("source");
    } else if (event.active.data?.current?.node) {
      setActiveType("sortable");
    }
  };

  const handleDragEnd = (event: DragEndEvent) => {
    const { over, active } = event;
    setActiveId(null);
    setActiveType(null);

    const draggedId = active.id as string;
    const overId = over?.id as string | undefined;
    const draggedNode = active.data?.current?.node as MappingNode | undefined;

    if (draggedNode) {
      const sourceTargetId = findSourceTargetId(draggedNode.id);
      if (!sourceTargetId) {
        return;
      }

      if (!overId) {
        return;
      }

      const targetId = resolveTargetIdFromOverId(overId, mappings);
      if (!targetId) {
        return;
      }

      setMappings((prev) => {
        const sourceNodes = prev[sourceTargetId] || [];
        const sourceIndex = sourceNodes.findIndex((node) => node.id === draggedNode.id);
        if (sourceIndex === -1) {
          return prev;
        }

        const targetNodes = prev[targetId] || [];
        const overNodeId = resolveNodeIdFromOverId(overId, targetId, prev);

        if (sourceTargetId === targetId) {
          if (!overNodeId || overNodeId === draggedNode.id) {
            return prev;
          }

          const targetIndex = targetNodes.findIndex((node) => node.id === overNodeId);
          if (targetIndex === -1 || targetIndex === sourceIndex) {
            return prev;
          }

          return {
            ...prev,
            [sourceTargetId]: arrayMove(sourceNodes, sourceIndex, targetIndex),
          };
        }

        const nextSourceNodes = sourceNodes.filter((node) => node.id !== draggedNode.id);
        const insertIndex = overNodeId
          ? targetNodes.findIndex((node) => node.id === overNodeId)
          : targetNodes.length;
        const nextTargetNodes = [...targetNodes];

        if (insertIndex < 0) {
          nextTargetNodes.push(draggedNode);
        } else {
          nextTargetNodes.splice(insertIndex, 0, draggedNode);
        }

        return {
          ...prev,
          [sourceTargetId]: nextSourceNodes,
          [targetId]: nextTargetNodes,
        };
      });
      return;
    }

    if (!draggedId.startsWith("src-")) {
      return;
    }

    const sourceLabel =
      workbookState.sourceColumns.find((column) => column.id === draggedId)?.label || draggedId;

    if (isSourceMapped(draggedId)) {
      setError("该字段已被映射");
      return;
    }

    if (!overId) {
      return;
    }

    const targetId = resolveTargetIdFromOverId(overId, mappings);

    if (!targetId) {
      return;
    }

    const nextNode: MappingNode = {
      id: generateId(),
      sourceId: draggedId,
      sourceLabel,
      steps: [],
      forceText: false,
    };

    setMappings((prev) => ({
      ...prev,
      [targetId]: [...(prev[targetId] || []), nextNode],
    }));
  };

  const handleRemove = useCallback((id: string) => {
    setMappings((prev) => {
      const nextMappings: Record<string, MappingNode[]> = {};
      for (const [targetId, nodes] of Object.entries(prev)) {
        nextMappings[targetId] = nodes.filter((node) => node.id !== id);
      }
      return nextMappings;
    });
    setError(null);
  }, [setError]);

  const handleUpdate = useCallback((id: string, steps: TransformStep[], forceText?: boolean) => {
    setMappings((prev) => {
      const nextMappings: Record<string, MappingNode[]> = {};
      for (const [targetId, nodes] of Object.entries(prev)) {
        const targetNode = nodes.find((n) => n.id === id);
        if (targetNode) {
          nextMappings[targetId] = nodes.map((node) =>
            node.id === id
              ? {
                  ...node,
                  steps,
                  forceText: forceText !== undefined ? forceText : node.forceText,
                }
              : node,
          );
          break;
        }
        nextMappings[targetId] = nodes;
      }
      return nextMappings;
    });
  }, []);

  const handleUpdateSlotConfig = useCallback((columnId: string, config: SlotConfig) => {
    setSlotConfigs((prev) => ({
      ...prev,
      [columnId]: config,
    }));
  }, [setSlotConfigs]);

  const autoMap = () => {
    if (workbookState.sourceColumns.length === 0 || workbookState.targetColumns.length === 0) {
      showToast("info", "请先上传源文件和模板");
      return;
    }

    const nextMappings: Record<string, MappingNode[]> = {};
    for (const [key, nodes] of Object.entries(mappings)) {
      nextMappings[key] = [...nodes];
    }
    let matchCount = 0;
    const leafColumns = getLeafColumns(workbookState.targetColumns);
    const usedSourceIds = new Set<string>();

    for (const nodes of Object.values(mappings)) {
      for (const node of nodes) {
        usedSourceIds.add(node.sourceId);
      }
    }

    leafColumns.forEach((target) => {
      if ((nextMappings[target.id] || []).length > 0) {
        return;
      }

      const targetName = target.label.trim().toLowerCase();
      const match = workbookState.sourceColumns.find((source) => {
        if (usedSourceIds.has(source.id)) return false;
        const sourceName = source.label.trim().toLowerCase();
        if (sourceName === targetName) return true;
        const shorter = sourceName.length < targetName.length ? sourceName : targetName;
        if (shorter.length < 2) return false;
        return sourceName.includes(targetName) || targetName.includes(sourceName);
      });

      if (match) {
        nextMappings[target.id] = [
          {
            id: generateId(),
            sourceId: match.id,
            sourceLabel: match.label,
            steps: [],
            forceText: false,
          },
        ];
        usedSourceIds.add(match.id);
        matchCount += 1;
      }
    });

    if (matchCount > 0) {
      setMappings(nextMappings);
      showToast("success", `智能匹配完成，已自动关联 ${matchCount} 个字段`);
      return;
    }

    showToast("info", "未找到名称匹配的字段，请手动拖拽");
  };

  const activeData = useMemo(
    () =>
      activeId?.startsWith("src-")
        ? { label: workbookState.sourceColumns.find((column) => column.id === activeId)?.label }
        : activeType === "sortable"
          ? { label: "已映射项" }
          : null,
    [activeId, activeType, workbookState.sourceColumns],
  );

  return {
    mappings,
    setMappings,
    slotConfigs,
    setSlotConfigs,
    previewData: previewExport.previewData,
    setPreviewData: previewExport.setPreviewData,
    sourceColumns: workbookState.sourceColumns,
    targetColumns: workbookState.targetColumns,
    error,
    setError,
    activeId,
    setActiveId,
    activeType,
    setActiveType,
    loading: workbookState.loading,
    setLoading: workbookState.setLoading,
    filePath: workbookState.filePath,
    setFilePath: workbookState.setFilePath,
    sheets: workbookState.sheets,
    currentSheetIndex: workbookState.currentSheetIndex,
    last: workbookState.last,
    rows: workbookState.rows,
    sourceRowRoles: workbookState.sourceRowRoles,
    templatePath: workbookState.templatePath,
    templateSheets: workbookState.templateSheets,
    currentTemplateSheetIndex: workbookState.currentTemplateSheetIndex,
    templateRows: workbookState.templateRows,
    templateRowRoles: workbookState.templateRowRoles,
    isTemplateHeaderConfirmed: workbookState.isTemplateHeaderConfirmed,
    sourceRecommendationHints: workbookState.sourceRecommendationHints,
    sourceRecommendationConfidence: workbookState.sourceRecommendationConfidence,
    sourceRepeatHeaderRows: workbookState.sourceRepeatHeaderRows,
    sourceMerges: workbookState.sourceMerges,
    sourceColWidths: workbookState.sourceColWidths,
    templateMerges: workbookState.templateMerges,
    templateColWidths: workbookState.templateColWidths,
    templateRecommendationHints: workbookState.templateRecommendationHints,
    templateRecommendationConfidence: workbookState.templateRecommendationConfidence,
    templateRepeatHeaderRows: workbookState.templateRepeatHeaderRows,
    templateHeaderRowStart: workbookState.templateHeaderRowStart,
    setTemplateHeaderRowStart: workbookState.setTemplateHeaderRowStart,
    templateHeaderRowEnd: workbookState.templateHeaderRowEnd,
    setTemplateHeaderRowEnd: workbookState.setTemplateHeaderRowEnd,
    handleDragStart,
    handleDragEnd,
    handleRemove,
    handleUpdate,
    handleUpdateSlotConfig,
    handleImport: workbookState.handleImport,
    handleSheetChange: (value: number | null) =>
      workbookState.handleSheetChange(value, Object.values(mappings).some((nodes) => nodes.length > 0)),
    handleUploadTemplate: workbookState.handleUploadTemplate,
    handleTemplateSheetChange: workbookState.handleTemplateSheetChange,
    handleDownload: previewExport.handleDownload,
    handleLoadFile: workbookState.handleLoadFile,
    confirmHeader: workbookState.confirmHeader,
    skipHeader: workbookState.skipHeader,
    confirmTemplateHeader: workbookState.confirmTemplateHeader,
    activeData,
    isSourceMapped,
    isSheetLoaded: workbookState.isSheetLoaded,
    headerRowStart: workbookState.headerRowStart,
    setHeaderRowStart: workbookState.setHeaderRowStart,
    headerRowEnd: workbookState.headerRowEnd,
    setHeaderRowEnd: workbookState.setHeaderRowEnd,
    dataRowStart: workbookState.dataRowStart,
    setDataRowStart: workbookState.setDataRowStart,
    isHeaderConfirmed: workbookState.isHeaderConfirmed,
    validationDialogOpen: previewExport.validationDialogOpen,
    setValidationDialogOpen: previewExport.setValidationDialogOpen,
    validationErrors: previewExport.validationErrors,
    validationWarnings: previewExport.validationWarnings,
    performExport: previewExport.performExport,
    autoMap,
  };
};
