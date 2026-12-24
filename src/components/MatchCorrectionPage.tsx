import { useCallback, useEffect, useMemo, useState } from "react";
import { AlertTriangle, ArrowLeft, Check, Download, Eye, Loader2, Pencil, RotateCcw, Users, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import { ConfirmDialog } from "@/components/ConfirmDialog";
import { SheetPreviewDialog } from "@/components/SheetPreviewDialog";
import { baseName, formatBackup } from "@/utils/format";
import type { SheetPreviewSnapshot } from "../../shared/sheetPreview";
import type {
  MatchApplyResult,
  MatchContext,
  MatchPreviewDetail,
  MatchResolutionAction,
  MatchResolutionMap,
  MatchRowDetail,
  MatchWorkbenchRequest,
  WorkingCopyBackup,
  WorkingCopyExportResult,
  WorkingCopyRestoreResult,
} from "@/types";

interface MatchCorrectionPageProps {
  open?: boolean;
  mode?: "dialog" | "page";
  taskId: string | null;
  request: MatchWorkbenchRequest | null;
  onClose: () => void;
  onTaskChanged?: () => void;
}

type FilterKey = "pending" | "all" | "conflict" | "ambiguous" | "missing" | "done";

const FILTERS: Array<{ key: FilterKey; label: string }> = [
  { key: "pending", label: "待处理" },
  { key: "conflict", label: "冲突" },
  { key: "ambiguous", label: "歧义" },
  { key: "missing", label: "未匹配" },
  { key: "done", label: "已处理" },
  { key: "all", label: "全部" },
];

const STATUS_LABELS: Record<string, string> = {
  matched: "自动匹配",
  ambiguous: "需要确认",
  missing: "未匹配",
  conflict: "值冲突",
};

const STATUS_STYLES: Record<string, string> = {
  matched: "bg-success-muted text-success",
  ambiguous: "bg-warning-muted text-warning",
  missing: "bg-gray-100 text-gray-600",
  conflict: "bg-danger-muted text-danger",
};

const ACTION_LABELS: Record<MatchResolutionAction, string> = {
  confirm: "确认使用源值",
  choose: "已选择目标学生",
  new: "标记为新学生",
  ignore: "已忽略",
  keep_target: "保留目标值",
};

const REASON_LABELS: Record<string, string> = {
  SOURCE_KEY_EMPTY: "源数据匹配键为空",
  NO_TARGET_MATCH: "目标表中没有匹配学生",
  DUPLICATE_TARGET_KEY: "目标表存在重复匹配键",
  DUPLICATE_SOURCE_KEY: "源表存在重复匹配键",
  KEY_HAS_NO_UNIQUE_IDENTIFIER: "匹配键不含唯一标识，不能自动合并",
  TARGET_VALUE_CONFLICT: "目标已有值与源值不同",
};

const reasonLabel = (reason: string): string => {
  const [code, , ...rest] = reason.split(":");
  const base = REASON_LABELS[code] ?? code;
  const column = rest.join(":").trim();
  return code === "TARGET_VALUE_CONFLICT" && column ? `${base}（${column}）` : base;
};

const statusPriority: Record<string, number> = {
  conflict: 0,
  ambiguous: 1,
  missing: 2,
  matched: 3,
};

interface ConflictDiffItem {
  label: string;
  targetValue: string;
  sourceValue: string;
}

interface ConflictColumnRef {
  targetColId: string;
  label: string;
}

const extractConflictColumns = (reasons: string[]): ConflictColumnRef[] => reasons
  .filter((reason) => reason.startsWith("TARGET_VALUE_CONFLICT:"))
  .map((reason) => {
    const parts = reason.split(":");
    return {
      targetColId: (parts[1] ?? "").trim(),
      label: parts.slice(2).join(":").trim(),
    };
  })
  .filter((item) => item.label || item.targetColId);

const extractConflictDiffs = (
  row: MatchRowDetail,
  candidate?: MatchRowDetail["candidates"][number],
  mappings?: MatchPreviewDetail["mappings"],
): ConflictDiffItem[] => {
  if (!candidate) return [];
  const conflictRefs = extractConflictColumns(row.reasons);
  const sourceByLabel = new Map(row.sourceValues.map((cell) => [cell.label, cell.value]));
  const targetByLabel = new Map(candidate.values.map((cell) => [cell.label, cell.value]));
  const mappingByTargetCol = new Map((mappings ?? []).map((mapping) => [mapping.targetColId, mapping]));
  const items: ConflictDiffItem[] = [];
  for (const ref of conflictRefs) {
    const mapping = ref.targetColId ? mappingByTargetCol.get(ref.targetColId) : undefined;
    const label = ref.label || mapping?.targetName || ref.targetColId;
    const targetValue = (ref.targetColId ? candidate.valuesByColId?.[ref.targetColId] : undefined)
      ?? targetByLabel.get(label)
      ?? "";
    const mappedSourceLabel = mapping?.sourceLabel;
    const sourceIndexMatch = mapping?.sourceId?.match(/^src-(\d+)$/);
    const indexedSourceValue = sourceIndexMatch ? row.sourceValues[Number(sourceIndexMatch[1])]?.value : undefined;
    const sourceValue = (mappedSourceLabel ? sourceByLabel.get(mappedSourceLabel) : undefined)
      ?? indexedSourceValue
      ?? sourceByLabel.get(label)
      ?? mapping?.value
      ?? "";
    if (sourceValue || targetValue) {
      items.push({ label, targetValue, sourceValue });
    }
  }
  if (items.length > 0) return items;
  if (row.status !== "conflict") return [];
  for (const cell of candidate.values) {
    const sourceValue = sourceByLabel.get(cell.label);
    if (sourceValue !== undefined && sourceValue.trim() !== "" && cell.value.trim() !== "" && sourceValue.trim() !== cell.value.trim()) {
      items.push({ label: cell.label, targetValue: cell.value, sourceValue });
    }
  }
  return items;
};

const extractDistinguishingLabels = (row: MatchRowDetail): Set<string> => {
  const labels = new Set<string>();
  if (row.candidates.length < 2) return labels;
  const allLabels = new Set(row.candidates.flatMap((candidate) => candidate.values.map((cell) => cell.label)));
  for (const label of allLabels) {
    const distinctValues = new Set(
      row.candidates.map((candidate) => (
        candidate.values.find((cell) => cell.label === label)?.value.trim() ?? ""
      )),
    );
    if (distinctValues.size > 1) labels.add(label);
  }
  return labels;
};

const summarizeStudentIdentity = (values: MatchRowDetail["sourceValues"]): string => (
  values
    .filter((cell) => cell.value.trim() !== "")
    .slice(0, 3)
    .map((cell) => `${cell.label} ${cell.value}`)
    .join(" · ")
);

const ValueGrid = ({
  values,
  highlightLabels,
}: {
  values: MatchRowDetail["sourceValues"];
  highlightLabels?: Set<string>;
}) => {
  const primaryItems = values.filter((cell, index) => (
    index < 4 || Boolean(highlightLabels?.has(cell.label))
  ));
  const extraItems = values.filter((cell, index) => (
    index >= 4 && !highlightLabels?.has(cell.label)
  ));
  const renderItems = (list: MatchRowDetail["sourceValues"]) => (
    <dl className="grid min-w-0 grid-cols-2 gap-x-3 gap-y-1 text-xs">
      {list.map((cell, index) => {
        const highlighted = Boolean(highlightLabels?.has(cell.label));
        return (
          <div
            key={`${cell.label}-${index}`}
            className={`flex min-w-0 gap-1 rounded px-1 ${highlighted ? "bg-warning-muted font-medium text-warning" : ""}`}
          >
            <dt className={`shrink-0 ${highlighted ? "text-warning" : "text-gray-400"}`}>{cell.label}</dt>
            <dd className={`truncate ${highlighted ? "text-warning" : "text-gray-700"}`} title={cell.value}>
              {cell.value || "—"}
            </dd>
          </div>
        );
      })}
    </dl>
  );

  return (
    <div>
      {renderItems(primaryItems)}
      {extraItems.length > 0 && (
        <details className="mt-1.5">
          <summary className="cursor-pointer text-[11px] text-gray-400 hover:text-gray-600">
            展开其余 {extraItems.length} 项字段
          </summary>
          <div className="mt-1">{renderItems(extraItems)}</div>
        </details>
      )}
    </div>
  );
};

export const MatchCorrectionPage = ({
  open = true,
  mode = "dialog",
  taskId,
  request,
  onClose,
  onTaskChanged,
}: MatchCorrectionPageProps) => {
  const pageMode = mode === "page";
  const [loadedRequest, setLoadedRequest] = useState<MatchWorkbenchRequest | null>(null);
  const [contextLoading, setContextLoading] = useState(false);
  const [preview, setPreview] = useState<MatchPreviewDetail | null>(null);
  const [resolutions, setResolutions] = useState<MatchResolutionMap>({});
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [filter, setFilter] = useState<FilterKey>("pending");
  const [selectedTargets, setSelectedTargets] = useState<Record<number, number>>({});
  const [savingRow, setSavingRow] = useState<number | null>(null);
  const [batchBusy, setBatchBusy] = useState(false);
  const [applying, setApplying] = useState(false);
  const [applyResult, setApplyResult] = useState<MatchApplyResult | null>(null);
  const [exporting, setExporting] = useState(false);
  const [restoring, setRestoring] = useState(false);
  const [appliedOnce, setAppliedOnce] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);
  const [backups, setBackups] = useState<WorkingCopyBackup[]>([]);
  const [selectedBackup, setSelectedBackup] = useState("");
  const [restoreOpen, setRestoreOpen] = useState(false);
  const [restoreTarget, setRestoreTarget] = useState<string | null>(null);
  const [previewOpen, setPreviewOpen] = useState(false);
  const [previewLoading, setPreviewLoading] = useState(false);
  const [previewSnapshot, setPreviewSnapshot] = useState<SheetPreviewSnapshot | null>(null);
  const [previewMessage, setPreviewMessage] = useState<string | undefined>(undefined);
  const [previewError, setPreviewError] = useState<string | undefined>(undefined);
  const [editingRow, setEditingRow] = useState<number | null>(null);
  const [overrideDraft, setOverrideDraft] = useState<Record<string, string>>({});
  const [overrideSaving, setOverrideSaving] = useState(false);

  const loadBackups = useCallback(async () => {
    if (!taskId) {
      setBackups([]);
      setSelectedBackup("");
      return;
    }
    try {
      const list = (await window.electronAPI?.Task_ListWorkingCopyBackups?.({ taskId })) as WorkingCopyBackup[] | undefined;
      const next = Array.isArray(list) ? list : [];
      setBackups(next);
      setSelectedBackup((previous) => (
        next.some((backup) => backup.path === previous) ? previous : (next[0]?.path ?? "")
      ));
    } catch {
      setBackups([]);
    }
  }, [taskId]);

  useEffect(() => {
    if (open && taskId) void loadBackups();
  }, [open, taskId, loadBackups]);

  const effectiveRequest = request ?? loadedRequest;

  useEffect(() => {
    if (!open || !taskId || request) {
      setLoadedRequest(null);
      setContextLoading(false);
      return;
    }
    let cancelled = false;
    setContextLoading(true);
    const loadContext = async () => {
      try {
        const value = (await window.electronAPI?.Task_GetMatchContext?.({ taskId })) as MatchContext | null;
        if (cancelled) return;
        if (value?.input && Array.isArray(value.keys) && value.keys.length > 0) {
          setLoadedRequest({
            input: value.input,
            keys: value.keys,
            mappings: value.mappings,
          });
        } else {
          setLoadedRequest(null);
        }
      } catch {
        if (!cancelled) setLoadedRequest(null);
      } finally {
        if (!cancelled) setContextLoading(false);
      }
    };
    void loadContext();
    return () => {
      cancelled = true;
    };
  }, [open, taskId, request]);

  useEffect(() => {
    setPreview(null);
    setResolutions({});
    setSelectedTargets({});
    setEditingRow(null);
    setOverrideDraft({});
    setAppliedOnce(false);
    setApplyResult(null);
    setNotice(null);
    setError(null);
    setPreviewSnapshot(null);
  }, [taskId]);

  useEffect(() => {
    if (!open || !taskId || !effectiveRequest) {
      if (!effectiveRequest) {
        setPreview(null);
        setResolutions({});
      }
      return;
    }
    let cancelled = false;
    setLoading(true);
    setError(null);
    setApplyResult(null);
    setNotice(null);
    Promise.all([
      window.electronAPI?.Student_PreviewMatchDetail?.({ taskId, ...effectiveRequest }),
      window.electronAPI?.Student_GetMatchResolutions?.({ taskId }),
    ])
      .then(([detail, saved]) => {
        if (cancelled) return;
        if (!detail) {
          setError("无法加载匹配结果");
          return;
        }
        setPreview(detail as MatchPreviewDetail);
        setResolutions((saved as MatchResolutionMap | undefined) ?? {});
      })
      .catch((loadError: unknown) => {
        if (!cancelled) setError(loadError instanceof Error ? loadError.message : String(loadError));
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [open, taskId, effectiveRequest]);

  useEffect(() => {
    if (!open || !taskId) return;
    const api = window.electronAPI;
    if (!api?.Student_OnResolutionsChanged) return;
    let cancelled = false;
    const unsubscribe = api.Student_OnResolutionsChanged((payload: unknown) => {
      const changedTaskId = (payload as { taskId?: string } | null)?.taskId;
      if (changedTaskId && changedTaskId !== taskId) return;
      void Promise.resolve(window.electronAPI?.Student_GetMatchResolutions?.({ taskId }))
        .then((saved) => {
          if (!cancelled) setResolutions((saved as MatchResolutionMap | undefined) ?? {});
        })
        .catch(() => undefined);
    }) as () => void;
    return () => {
      cancelled = true;
      unsubscribe?.();
    };
  }, [open, taskId]);

  useEffect(() => {
    if (!open || pageMode || previewOpen || restoreOpen) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [open, pageMode, previewOpen, restoreOpen, onClose]);

  const resolve = useCallback(async (
    row: MatchRowDetail,
    action: MatchResolutionAction,
    targetRow?: number,
  ): Promise<boolean> => {
    if (!taskId) return false;
    setSavingRow(row.sourceRow);
    setError(null);
    try {
      const result = (await window.electronAPI?.Student_SaveMatchResolution?.({
        taskId,
        resolution: { sourceRow: row.sourceRow, action, targetRow },
      })) as { ok?: boolean; error?: string; resolutions?: MatchResolutionMap } | undefined;
      if (!result?.ok) {
        setError(result?.error ?? "保存失败");
        return false;
      }
      if (result.resolutions) setResolutions(result.resolutions);
      return true;
    } catch (saveError) {
      setError(saveError instanceof Error ? saveError.message : String(saveError));
      return false;
    } finally {
      setSavingRow(null);
    }
  }, [taskId]);

  const openOverrideEditor = (row: MatchRowDetail) => {
    const existing = resolutions[String(row.sourceRow)]?.cellOverrides ?? {};
    setOverrideDraft({ ...existing });
    setEditingRow(row.sourceRow);
  };

  const saveOverrides = async (row: MatchRowDetail) => {
    if (!taskId) return;
    const existing = resolutions[String(row.sourceRow)];
    const targetRow = existing?.targetRow
      ?? selectedTargets[row.sourceRow]
      ?? row.candidates[0]?.targetRow;
    const action: MatchResolutionAction = existing?.action
      ?? (row.status === "missing" ? "new" : row.status === "conflict" ? "keep_target" : "choose");
    if (
      row.status === "ambiguous"
      && existing?.targetRow == null
      && selectedTargets[row.sourceRow] == null
    ) {
      setError(row.candidates.length === 0
        ? "这一行没有可用的目标候选，无法保存人工改值"
        : row.candidates.length > 1
          ? "这一行有多个候选，请先选定目标行，再保存人工改值"
          : "请先选定目标行，再保存人工改值");
      return;
    }
    if (action === "choose" && !targetRow) {
      setError("请先选择目标行，再保存人工改值");
      return;
    }
    setOverrideSaving(true);
    setError(null);
    try {
      const result = (await window.electronAPI?.Student_SaveMatchResolution?.({
        taskId,
        resolution: {
          sourceRow: row.sourceRow,
          action,
          targetRow: action === "new" ? undefined : targetRow,
          cellOverrides: overrideDraft,
        },
      })) as { ok?: boolean; error?: string; resolutions?: MatchResolutionMap } | undefined;
      if (!result?.ok) {
        setError(result?.error ?? "保存人工改值失败");
        return;
      }
      if (result.resolutions) setResolutions(result.resolutions);
      setEditingRow(null);
      setOverrideDraft({});
    } catch (saveError) {
      setError(saveError instanceof Error ? saveError.message : String(saveError));
    } finally {
      setOverrideSaving(false);
    }
  };

  const rows = useMemo(() => preview?.rows ?? [], [preview]);
  const pendingRows = rows.filter((row) => row.status !== "matched" && !resolutions[String(row.sourceRow)]);
  const doneCount = rows.filter((row) => row.status === "matched" || resolutions[String(row.sourceRow)]).length;
  const missingRows = rows.filter((row) => row.status === "missing" && !resolutions[String(row.sourceRow)]);
  const conflictRows = rows.filter((row) => row.status === "conflict" && row.candidates.length > 0 && !resolutions[String(row.sourceRow)]);
  const hasApplied = appliedOnce || Object.values(resolutions).some((item) => Boolean(item.appliedAt));

  const visibleRows = useMemo(() => {
    const filtered = rows.filter((row) => {
      const resolved = Boolean(resolutions[String(row.sourceRow)]);
      if (filter === "pending") return row.status !== "matched" && !resolved;
      if (filter === "done") return row.status === "matched" || resolved;
      if (filter === "all") return true;
      return row.status === filter;
    });
    return filtered.sort((a, b) => {
      const priority = (statusPriority[a.status] ?? 9) - (statusPriority[b.status] ?? 9);
      return priority !== 0 ? priority : a.sourceRow - b.sourceRow;
    });
  }, [rows, resolutions, filter]);

  const handleBatchNewMissing = async () => {
    setBatchBusy(true);
    try {
      for (const row of missingRows) {
        const ok = await resolve(row, "new");
        if (!ok) break;
      }
    } finally {
      setBatchBusy(false);
    }
  };

  const handleBatchResolveConflicts = async (action: "confirm" | "keep_target") => {
    setBatchBusy(true);
    try {
      for (const row of conflictRows) {
        const targetRow = action === "confirm" ? row.candidates[0]?.targetRow : undefined;
        const ok = await resolve(row, action, targetRow);
        if (!ok) break;
      }
    } finally {
      setBatchBusy(false);
    }
  };

  const handlePreview = async () => {
    if (!taskId) return;
    setPreviewOpen(true);
    setPreviewLoading(true);
    setPreviewError(undefined);
    setPreviewMessage(undefined);
    try {
      const result = (await window.electronAPI?.Student_PreviewWorkingCopy?.({ taskId })) as
        | { ok?: boolean; error?: string; snapshot?: SheetPreviewSnapshot; message?: string }
        | undefined;
      if (!result?.ok) {
        setPreviewSnapshot(null);
        setPreviewError(result?.error ?? "预览失败");
        return;
      }
      setPreviewSnapshot(result.snapshot ?? null);
      setPreviewMessage(result.message);
    } catch (cause) {
      setPreviewSnapshot(null);
      setPreviewError(cause instanceof Error ? cause.message : "预览失败");
    } finally {
      setPreviewLoading(false);
    }
  };

  const handleApply = async (): Promise<boolean> => {
    if (!taskId) return false;
    setApplying(true);
    setError(null);
    try {
      const result = (await window.electronAPI?.Student_ApplyResolutions?.({ taskId })) as MatchApplyResult | undefined;
      if (!result) {
        setError("写入失败：没有返回结果");
        return false;
      }
      setApplyResult(result);
      if (!result.ok) {
        setError(result.error ?? "写入失败");
        return false;
      }
      if (result.resolutions) setResolutions(result.resolutions);
      setAppliedOnce(true);
      void loadBackups();
      if (effectiveRequest) {
        const refreshed = (await window.electronAPI?.Student_PreviewMatchDetail?.({
          taskId,
          ...effectiveRequest,
        })) as MatchPreviewDetail | undefined;
        if (refreshed) setPreview(refreshed);
      }
      if (previewSnapshot) {
        const snapshotResult = (await window.electronAPI?.Student_PreviewWorkingCopy?.({ taskId })) as
          | { ok?: boolean; error?: string; snapshot?: SheetPreviewSnapshot; message?: string }
          | undefined;
        if (snapshotResult?.ok) {
          setPreviewSnapshot(snapshotResult.snapshot ?? null);
          setPreviewMessage(snapshotResult.message);
          setPreviewError(undefined);
        }
      }
      onTaskChanged?.();
      return true;
    } catch (applyError) {
      setError(applyError instanceof Error ? applyError.message : String(applyError));
      return false;
    } finally {
      setApplying(false);
    }
  };

  const handleApplyAndExport = async () => {
    const applied = await handleApply();
    if (applied) {
      await handleExportWorkingCopy();
    }
  };

  const handleExportWorkingCopy = async () => {
    if (!taskId) return;
    setExporting(true);
    setError(null);
    setNotice(null);
    try {
      const result = (await window.electronAPI?.Task_ExportWorkingCopy?.({ taskId })) as WorkingCopyExportResult | undefined;
      if (result?.canceled) return;
      if (!result?.ok) {
        setError(result?.error ?? "导出失败");
        return;
      }
      setNotice(result.message ?? `已导出到 ${result.outputPath}`);
      onTaskChanged?.();
    } catch (exportError) {
      setError(exportError instanceof Error ? exportError.message : String(exportError));
    } finally {
      setExporting(false);
    }
  };

  const handleRestore = async (backupPath?: string) => {
    if (!taskId) return;
    if (!backupPath && backups.length === 0) {
      setError("没有可恢复的备份");
      return;
    }
    setRestoring(true);
    setError(null);
    setNotice(null);
    try {
      const result = (await window.electronAPI?.Task_RestoreWorkingCopy?.({
        taskId,
        backupPath,
      })) as WorkingCopyRestoreResult | undefined;
      if (!result?.ok) {
        setError(result?.error ?? "恢复失败");
        return;
      }
      if (result.resolutions) setResolutions(result.resolutions);
      setAppliedOnce(false);
      setApplyResult(null);
      setPreviewSnapshot(null);
      setNotice(result.message ?? "已恢复备份");
      if (effectiveRequest) {
        const refreshed = (await window.electronAPI?.Student_PreviewMatchDetail?.({
          taskId,
          ...effectiveRequest,
        })) as MatchPreviewDetail | undefined;
        if (refreshed) setPreview(refreshed);
      }
      void loadBackups();
      onTaskChanged?.();
    } catch (restoreError) {
      setError(restoreError instanceof Error ? restoreError.message : String(restoreError));
    } finally {
      setRestoring(false);
    }
  };

  if (!open) return null;

  return (
    <div
      className={pageMode ? "flex h-full flex-col bg-white" : "fixed inset-0 z-50 flex flex-col bg-black/30"}
      role={pageMode ? undefined : "dialog"}
      aria-modal={pageMode ? undefined : true}
      aria-label="核对学生匹配"
    >
      <div className={pageMode
        ? "flex h-full w-full flex-col overflow-hidden bg-white"
        : "mx-auto mt-6 flex h-[calc(100vh-3rem)] w-[min(1100px,calc(100vw-3rem))] flex-col overflow-hidden rounded-2xl bg-white shadow-2xl"}
      >
        <header className="flex items-center gap-3 border-b border-gray-200 px-6 py-4">
          {pageMode && (
            <Button size="icon-sm" variant="ghost" onClick={onClose} aria-label="返回">
              <ArrowLeft className="h-4 w-4" />
            </Button>
          )}
          <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-warning-muted text-warning">
            <Users className="h-4 w-4" />
          </div>
          <div className="min-w-0 flex-1">
            <h2 className="truncate text-base font-semibold text-gray-900">核对学生匹配</h2>
            <p className="truncate text-xs text-gray-500">
              {effectiveRequest?.input.targetPath
                ? baseName(effectiveRequest.input.targetPath)
                : taskId
                  ? `任务 ${taskId.slice(0, 8)}`
                  : "未创建"} · 待处理 {pendingRows.length} 行 · 已处理 {doneCount} 行
            </p>
          </div>
          {!pageMode && (
            <Button size="icon-sm" variant="ghost" onClick={onClose} aria-label="关闭">
              <X className="h-4 w-4" />
            </Button>
          )}
        </header>

        <div className="flex flex-wrap items-center gap-2 border-b px-5 py-3">
          {FILTERS.map((item) => (
            <Button
              key={item.key}
              size="xs"
              variant={filter === item.key ? "default" : "outline"}
              onClick={() => setFilter(item.key)}
            >
              {item.label}
            </Button>
          ))}
          <div className="ml-auto flex flex-wrap items-center gap-2">
            {conflictRows.length > 0 && (
              <>
                <Button
                  size="xs"
                  variant="outline"
                  disabled={batchBusy}
                  onClick={() => void handleBatchResolveConflicts("confirm")}
                >
                  {batchBusy ? <Loader2 className="h-3 w-3 animate-spin" /> : <Check className="h-3 w-3" />}
                  冲突行全部用新名单覆盖
                </Button>
                <Button
                  size="xs"
                  variant="outline"
                  disabled={batchBusy}
                  onClick={() => void handleBatchResolveConflicts("keep_target")}
                >
                  冲突行全部保留原表
                </Button>
              </>
            )}
            {missingRows.length > 0 && (
              <Button size="xs" variant="outline" disabled={batchBusy} onClick={() => void handleBatchNewMissing()}>
                {batchBusy ? <Loader2 className="h-3 w-3 animate-spin" /> : <Check className="h-3 w-3" />}
                未匹配行全部标为新学生
              </Button>
            )}
          </div>
        </div>

        {backups.length > 0 && (
          <div className="flex flex-wrap items-center gap-2 border-b bg-white px-5 py-2 text-xs text-gray-600">
            <span>可恢复备份</span>
            <select
              className="max-w-[340px] rounded-md border border-gray-200 bg-white px-2 py-1 text-xs"
              value={selectedBackup}
              onChange={(event) => setSelectedBackup(event.target.value)}
            >
              {backups.map((backup) => (
                <option key={backup.path} value={backup.path}>
                  {formatBackup(backup)}
                </option>
              ))}
            </select>
            <Button
              size="xs"
              variant="ghost"
              disabled={!selectedBackup || restoring}
              onClick={() => {
                setRestoreTarget(selectedBackup);
                setRestoreOpen(true);
              }}
            >
              {restoring ? <Loader2 className="h-3 w-3 animate-spin" /> : <RotateCcw className="h-3 w-3" />}
              恢复所选
            </Button>
          </div>
        )}

        {error && (
          <div className="flex items-center gap-2 border-b border-danger/30 bg-danger-muted px-5 py-2 text-xs text-danger">
            <AlertTriangle className="h-3.5 w-3.5" />
            {error}
          </div>
        )}

        {applyResult?.ok && (
          <div className="flex flex-wrap items-center gap-2 border-b border-success/30 bg-success-muted px-5 py-2 text-xs text-success">
            <Check className="h-3.5 w-3.5" />
            <span>{applyResult.message ?? "已写入工作副本"}</span>
            {applyResult.backupPath && (
              <span className="text-success">已保留备份</span>
            )}
            {applyResult.issues && applyResult.issues.length > 0 && (
              <span className="text-success">跳过 {applyResult.issues.length} 个已有值单元格</span>
            )}
          </div>
        )}

        {preview?.warnings && preview.warnings.length > 0 && (
          <details className="shrink-0 border-b border-warning/30 bg-warning-muted px-5 py-2 text-xs text-warning">
            <summary className="flex cursor-pointer items-center gap-2 font-medium">
              <AlertTriangle className="h-3.5 w-3.5" />
              <span>{preview.warnings.length} 处源数据需要核对</span>
              <span className="ml-auto text-[11px] font-normal text-warning/80">点击展开</span>
            </summary>
            <ul className="mt-1 max-h-32 list-inside list-disc space-y-0.5 overflow-auto pl-5">
              {preview.warnings.map((warning) => (
                <li key={warning}>{warning}</li>
              ))}
            </ul>
          </details>
        )}

        {notice && (
          <div className="flex items-center gap-2 border-b border-success/30 bg-success-muted px-5 py-2 text-xs text-success">
            <Check className="h-3.5 w-3.5" />
            {notice}
          </div>
        )}

        <div className="flex-1 overflow-auto bg-gray-50 px-5 py-4">
          {loading && (
            <div className="flex h-full items-center justify-center text-sm text-gray-500">
              <Loader2 className="mr-2 h-4 w-4 animate-spin" />
              正在计算匹配结果
            </div>
          )}

          {!loading && !effectiveRequest && (
            <div className="flex h-full flex-col items-center justify-center gap-2 text-sm text-gray-500">
              {contextLoading ? (
                <>
                  <Loader2 className="h-5 w-5 animate-spin" />
                  正在加载匹配上下文
                </>
              ) : (
                <>
                  <Users className="h-6 w-6 text-gray-400" />
                  该任务还没有匹配结果，请先在工作台运行学生匹配
                </>
              )}
            </div>
          )}

          {!loading && effectiveRequest && visibleRows.length === 0 && (
            <div className="flex h-full flex-col items-center justify-center gap-2 text-sm text-gray-500">
              <Check className="h-6 w-6 text-success" />
              {filter === "pending" ? "没有需要处理的行" : "当前筛选下没有记录"}
            </div>
          )}

          {!loading && visibleRows.map((row) => {
            const resolution = resolutions[String(row.sourceRow)];
            const selectedTarget = selectedTargets[row.sourceRow] ?? row.candidates[0]?.targetRow;
            const saving = savingRow === row.sourceRow || batchBusy || overrideSaving;
            const selectedCandidate = row.candidates.find((candidate) => candidate.targetRow === selectedTarget)
              ?? row.candidates[0];
            const conflictDiffs = extractConflictDiffs(row, selectedCandidate, preview?.mappings);
            const distinguishingLabels = extractDistinguishingLabels(row);
            const highlightLabels = new Set([
              ...conflictDiffs.map((item) => item.label),
              ...distinguishingLabels,
            ]);
            const compactConflict = row.status === "conflict" && conflictDiffs.length > 0;
            const identitySummary = summarizeStudentIdentity(row.sourceValues);
            const detailGrid = (
              <div className="mt-3 grid gap-4 md:grid-cols-2">
                <section className="rounded-lg border border-gray-100 bg-gray-50 p-3">
                  <h3 className="mb-2 text-xs font-semibold text-gray-600">源学生</h3>
                  <ValueGrid values={row.sourceValues} highlightLabels={highlightLabels} />
                </section>

                <section className="rounded-lg border border-gray-100 bg-gray-50 p-3">
                  <h3 className="mb-2 text-xs font-semibold text-gray-600">
                    目标候选 {row.candidates.length > 0 ? `(${row.candidates.length})` : ""}
                  </h3>
                  {row.candidates.length === 0 && (
                    <p className="text-xs text-gray-400">目标表中没有匹配到学生</p>
                  )}
                  <div className="space-y-2">
                    {row.candidates.map((candidate) => (
                      <label
                        key={candidate.targetRow}
                        className={`flex cursor-pointer gap-2 rounded-lg border p-2 ${
                          selectedTarget === candidate.targetRow
                            ? "border-success/40 bg-success-muted/50"
                            : "border-gray-200 bg-white"
                        }`}
                      >
                        <input
                          type="radio"
                          className="mt-1"
                          name={`match-${row.sourceRow}`}
                          checked={selectedTarget === candidate.targetRow}
                          onClick={() => setSelectedTargets((prev) => ({
                            ...prev,
                            [row.sourceRow]: candidate.targetRow,
                          }))}
                          onChange={() => setSelectedTargets((prev) => ({
                            ...prev,
                            [row.sourceRow]: candidate.targetRow,
                          }))}
                        />
                        <div className="min-w-0 flex-1">
                          <p className="mb-1 text-xs font-medium text-gray-500">目标第 {candidate.targetRow} 行</p>
                          <ValueGrid values={candidate.values} highlightLabels={highlightLabels} />
                        </div>
                      </label>
                    ))}
                  </div>
                </section>
              </div>
            );
            return (
              <article key={row.sourceRow} className={`mb-2.5 rounded-xl border bg-white ${compactConflict ? "p-3" : "p-4"}`}>
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-xs font-medium text-gray-500">源第 {row.sourceRow} 行</span>
                  {compactConflict && identitySummary && (
                    <span className="truncate text-xs font-medium text-gray-800">{identitySummary}</span>
                  )}
                  <span className={`rounded px-2 py-0.5 text-xs ${STATUS_STYLES[row.status] ?? "bg-gray-100 text-gray-600"}`}>
                    {STATUS_LABELS[row.status] ?? row.status}
                  </span>
                  {row.reasons.map((reason) => (
                    <span key={reason} className="rounded bg-gray-100 px-2 py-0.5 text-xs text-gray-600">
                      {reasonLabel(reason)}
                    </span>
                  ))}
                  {resolution && (
                    <span className="ml-auto rounded bg-success-muted px-2 py-0.5 text-xs text-success">
                      {ACTION_LABELS[resolution.action]}
                      {resolution.targetRow ? ` · 目标第 ${resolution.targetRow} 行` : ""}
                      {Object.keys(resolution.cellOverrides ?? {}).length > 0
                        ? ` · 人工改值 ${Object.keys(resolution.cellOverrides ?? {}).length} 处`
                        : ""}
                      {resolution.appliedAt ? " · 已写入" : ""}
                    </span>
                  )}
                </div>

                {conflictDiffs.length > 0 && (
                  <div className="mt-2 rounded-lg border border-warning/30 bg-warning-muted/60 px-3 py-2 text-xs">
                    <div className="font-semibold text-warning">差异对照</div>
                    <ul className="mt-1 space-y-1">
                      {conflictDiffs.map((diff) => (
                        <li key={diff.label} className="flex flex-wrap items-center gap-1.5 text-gray-700">
                          <span className="font-medium text-gray-900">{diff.label}：</span>
                          <span className="rounded bg-white px-1.5 py-0.5 text-gray-500 line-through">
                            原表「{diff.targetValue || "空"}」
                          </span>
                          <span className="text-gray-400">→</span>
                          <span className="rounded bg-white px-1.5 py-0.5 font-medium text-warning">
                            新名单「{diff.sourceValue || "空"}」
                          </span>
                        </li>
                      ))}
                    </ul>
                  </div>
                )}

                {compactConflict ? (
                  <details className="mt-2">
                    <summary className="cursor-pointer text-xs text-gray-400 hover:text-gray-600">
                      查看完整字段信息
                    </summary>
                    {detailGrid}
                  </details>
                ) : detailGrid}

                <div className="mt-3 flex flex-wrap items-center gap-2">
                  {row.status === "ambiguous" && row.candidates.length > 0 && (
                    <Button
                      size="sm"
                      disabled={saving || !selectedTarget}
                      onClick={() => void resolve(row, "choose", selectedTarget)}
                    >
                      {saving ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Check className="h-3.5 w-3.5" />}
                      确认匹配
                    </Button>
                  )}
                  {row.status === "conflict" && row.candidates.length > 0 && (
                    <Button
                      size="sm"
                      disabled={saving}
                      onClick={() => void resolve(row, "confirm", row.candidates[0].targetRow)}
                    >
                      {saving ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Check className="h-3.5 w-3.5" />}
                      使用源值更新
                    </Button>
                  )}
                  {row.status === "missing" && (
                    <Button size="sm" disabled={saving} onClick={() => void resolve(row, "new")}>
                      {saving ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Check className="h-3.5 w-3.5" />}
                      标记为新学生
                    </Button>
                  )}
                  {row.status === "conflict" && (
                    <Button size="sm" variant="outline" disabled={saving} onClick={() => void resolve(row, "keep_target")}>
                      保留目标值
                    </Button>
                  )}
                  <Button size="sm" variant="ghost" disabled={saving} onClick={() => void resolve(row, "ignore")}>
                    忽略
                  </Button>
                  <Button
                    size="sm"
                    variant="outline"
                    disabled={saving}
                    onClick={() => (editingRow === row.sourceRow
                      ? (setEditingRow(null), setOverrideDraft({}))
                      : openOverrideEditor(row))}
                  >
                    <Pencil className="h-3.5 w-3.5" />
                    人工改值
                  </Button>
                </div>

                {editingRow === row.sourceRow && (() => {
                  const currentValues = row.candidates
                    .find((candidate) => candidate.targetRow === selectedTarget)?.valuesByColId ?? {};
                  const columns = (preview?.mappings ?? []).map((mapping) => ({
                    colId: mapping.targetColId,
                    label: mapping.targetName || mapping.targetColId,
                    current: currentValues[mapping.targetColId] ?? "",
                  }));
                  return (
                    <div className="mt-3 rounded-lg border border-warning/30 bg-warning-muted/60 p-3">
                      <p className="text-xs font-semibold text-warning">
                        人工改值：留空表示沿用原值；保存后点「应用处理结果」才会写入工作副本
                      </p>
                      <div className="mt-2 grid gap-2 md:grid-cols-2">
                        {columns.map((column) => (
                          <label key={column.colId} className="text-xs text-gray-600">
                            <span className="block font-medium">{column.label}</span>
                            <input
                              className="mt-1 w-full rounded border border-warning/30 bg-white px-2 py-1 text-xs text-gray-700"
                              value={overrideDraft[column.colId] ?? ""}
                              placeholder={column.current ? `当前：${column.current}` : "当前为空"}
                              onChange={(event) => setOverrideDraft((previous) => ({
                                ...previous,
                                [column.colId]: event.target.value,
                              }))}
                            />
                          </label>
                        ))}
                      </div>
                      <div className="mt-2 flex gap-2">
                        <Button size="sm" disabled={overrideSaving} onClick={() => void saveOverrides(row)}>
                          {overrideSaving ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : null}
                          保存改值
                        </Button>
                        <Button
                          size="sm"
                          variant="ghost"
                          onClick={() => { setEditingRow(null); setOverrideDraft({}); }}
                        >
                          取消
                        </Button>
                      </div>
                    </div>
                  );
                })()}
              </article>
            );
          })}
        </div>

        <footer className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-t bg-white px-5 py-3 text-xs text-gray-500">
          <span>
            {pendingRows.length > 0
              ? `还有 ${pendingRows.length} 位学生待核对，原表只读不受影响`
              : "全部学生已核对完成，可直接保存为新表格"}
          </span>
          <div className="flex flex-wrap items-center gap-2">
            <Button
              size="sm"
              variant="outline"
              disabled={previewLoading || rows.length === 0}
              onClick={() => void handlePreview()}
            >
              {previewLoading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Eye className="h-3.5 w-3.5" />}
              预览表格
            </Button>
            <Button
              size="sm"
              disabled={applying || exporting || batchBusy || savingRow !== null || overrideSaving || pendingRows.length > 0 || rows.length === 0}
              title={pendingRows.length > 0 ? "请先处理所有待确认行" : undefined}
              onClick={() => void handleApplyAndExport()}
            >
              {(applying || exporting) ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Download className="h-3.5 w-3.5" />}
              保存为新表格
            </Button>
            <span className="mx-0.5 hidden h-4 w-px bg-gray-200 sm:inline-block" />
            <Button
              size="xs"
              variant="ghost"
              className="text-gray-500"
              disabled={applying || batchBusy || savingRow !== null || overrideSaving || pendingRows.length > 0 || rows.length === 0}
              title={pendingRows.length > 0 ? "请先处理所有待确认行" : undefined}
              onClick={() => void handleApply()}
            >
              {applying ? <Loader2 className="h-3 w-3 animate-spin" /> : <Check className="h-3 w-3" />}
              应用处理结果
            </Button>
            <Button
              size="xs"
              variant="ghost"
              className="text-gray-500"
              disabled={!hasApplied || exporting || pendingRows.length > 0}
              title={!hasApplied ? "请先应用处理结果" : undefined}
              onClick={() => void handleExportWorkingCopy()}
            >
              {exporting ? <Loader2 className="h-3 w-3 animate-spin" /> : <Download className="h-3 w-3" />}
              导出工作副本
            </Button>
            {!pageMode && (
              <Button size="sm" variant="outline" onClick={onClose}>
                关闭
              </Button>
            )}
          </div>
        </footer>

        <SheetPreviewDialog
          open={previewOpen}
          loading={previewLoading}
          error={previewError}
          message={previewMessage}
          snapshot={previewSnapshot}
          onOpenChange={setPreviewOpen}
        />

        <ConfirmDialog
          open={restoreOpen}
          title="恢复这个备份？"
          description={(() => {
            const backup = backups.find((item) => item.path === restoreTarget);
            return backup ? `当前工作副本会被「${formatBackup(backup)}」覆盖。` : undefined;
          })()}
          confirmText="恢复"
          destructive
          busy={restoring}
          onConfirm={() => {
            setRestoreOpen(false);
            void handleRestore(restoreTarget ?? undefined);
          }}
          onClose={() => setRestoreOpen(false)}
        />
      </div>
    </div>
  );
};
