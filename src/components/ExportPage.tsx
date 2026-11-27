import { useCallback, useEffect, useState } from "react";
import { AlertTriangle, ArrowLeft, Check, Download, Loader2, RefreshCw, RotateCcw, Users } from "lucide-react";
import { Button } from "@/components/ui/button";
import type {
  TaskDetailView,
  WorkingCopyBackup,
  WorkingCopyExportResult,
  WorkingCopyRestoreResult,
  WorkspaceInfoView,
} from "@/types";

interface ExportPageProps {
  taskId: string | null;
  onBack: () => void;
  onOpenMatch: () => void;
  onTaskChanged?: () => void;
}

const baseName = (filePath: string | null): string => {
  if (!filePath) return "未生成";
  const parts = filePath.split(/[\\/]/);
  return parts[parts.length - 1] || filePath;
};

const formatTime = (value: string): string => {
  if (!value) return "-";
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? value : date.toLocaleString("zh-CN", {
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  });
};

const formatBackup = (backup: WorkingCopyBackup): string => (
  `${formatTime(backup.createdAt)} · ${backup.kind === "apply" ? "应用前" : "恢复前"}`
);

export const ExportPage = ({ taskId, onBack, onOpenMatch, onTaskChanged }: ExportPageProps) => {
  const [detail, setDetail] = useState<TaskDetailView | null>(null);
  const [workspace, setWorkspace] = useState<WorkspaceInfoView | null>(null);
  const [backups, setBackups] = useState<WorkingCopyBackup[]>([]);
  const [selectedBackup, setSelectedBackup] = useState("");
  const [loading, setLoading] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [restoring, setRestoring] = useState(false);
  const [resolvingIssueId, setResolvingIssueId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  const load = useCallback(async () => {
    if (!taskId) {
      setDetail(null);
      setWorkspace(null);
      setBackups([]);
      return;
    }
    setLoading(true);
    setError(null);
    try {
      const [taskDetail, taskWorkspace, backupList] = await Promise.all([
        window.electronAPI?.Task_Detail?.({ taskId }),
        window.electronAPI?.Task_Workspace?.({ taskId }),
        window.electronAPI?.Task_ListWorkingCopyBackups?.({ taskId }),
      ]);
      setDetail((taskDetail as TaskDetailView | undefined) ?? null);
      setWorkspace((taskWorkspace as WorkspaceInfoView | undefined) ?? null);
      const nextBackups = Array.isArray(backupList) ? backupList as WorkingCopyBackup[] : [];
      setBackups(nextBackups);
      setSelectedBackup((previous) => (
        nextBackups.some((backup) => backup.path === previous) ? previous : (nextBackups[0]?.path ?? "")
      ));
    } catch (loadError) {
      setError(loadError instanceof Error ? loadError.message : String(loadError));
    } finally {
      setLoading(false);
    }
  }, [taskId]);

  useEffect(() => {
    void load();
  }, [load]);

  const handleExport = async () => {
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
      setNotice(result.message ?? "已导出工作副本");
      onTaskChanged?.();
      void load();
    } catch (exportError) {
      setError(exportError instanceof Error ? exportError.message : String(exportError));
    } finally {
      setExporting(false);
    }
  };

  const handleRestore = async () => {
    if (!taskId || !selectedBackup) return;
    if (!window.confirm("恢复备份会覆盖当前工作副本。继续？")) return;
    setRestoring(true);
    setError(null);
    setNotice(null);
    try {
      const result = (await window.electronAPI?.Task_RestoreWorkingCopy?.({
        taskId,
        backupPath: selectedBackup,
      })) as WorkingCopyRestoreResult | undefined;
      if (!result?.ok) {
        setError(result?.error ?? "恢复失败");
        return;
      }
      setNotice(result.message ?? "已恢复备份");
      onTaskChanged?.();
      void load();
    } catch (restoreError) {
      setError(restoreError instanceof Error ? restoreError.message : String(restoreError));
    } finally {
      setRestoring(false);
    }
  };

  const handleResolveIssue = async (issueId: string) => {
    if (!taskId) return;
    setResolvingIssueId(issueId);
    setError(null);
    setNotice(null);
    try {
      const result = (await window.electronAPI?.Task_ResolveIssue?.({
        taskId,
        issueId,
      })) as { ok?: boolean; error?: string } | undefined;
      if (!result?.ok) {
        setError(result?.error ?? "标记失败");
        return;
      }
      setNotice("已标记为处理完成");
      void load();
    } catch (resolveError) {
      setError(resolveError instanceof Error ? resolveError.message : String(resolveError));
    } finally {
      setResolvingIssueId(null);
    }
  };

  if (!taskId) {
    return (
      <div className="flex h-full flex-col items-center justify-center gap-3 bg-gray-50 text-sm text-gray-500">
        <Download className="h-8 w-8 text-gray-300" />
        请先从任务列表打开一个任务
      </div>
    );
  }

  const task = detail?.task;
  const audit = detail?.audit ?? [];
  const issues = detail?.issues ?? [];

  return (
    <div className="flex h-full flex-col bg-gray-50">
      <header className="flex flex-wrap items-center justify-between gap-3 border-b border-gray-200 bg-white px-6 py-4">
        <div className="flex items-center gap-3">
          <Button size="icon-sm" variant="ghost" onClick={onBack} aria-label="返回工作台">
            <ArrowLeft className="h-4 w-4" />
          </Button>
          <div>
            <h1 className="text-base font-semibold text-gray-900">导出与备份</h1>
            <p className="mt-0.5 text-xs text-gray-500">
              任务 {taskId.slice(0, 8)} · {task?.status ?? "加载中"}
            </p>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <Button variant="outline" size="sm" onClick={onOpenMatch}>
            <Users className="h-3.5 w-3.5" />
            匹配纠正
          </Button>
          <Button variant="outline" size="sm" onClick={() => void load()} disabled={loading}>
            {loading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <RefreshCw className="h-3.5 w-3.5" />}
            刷新
          </Button>
          <Button size="sm" onClick={() => void handleExport()} disabled={exporting}>
            {exporting ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Download className="h-3.5 w-3.5" />}
            导出工作副本
          </Button>
        </div>
      </header>

      {error && (
        <div className="flex items-center gap-2 border-b border-red-200 bg-red-50 px-6 py-2 text-xs text-red-700">
          <AlertTriangle className="h-3.5 w-3.5" />
          {error}
        </div>
      )}
      {notice && (
        <div className="flex items-center gap-2 border-b border-emerald-200 bg-emerald-50 px-6 py-2 text-xs text-emerald-700">
          <Check className="h-3.5 w-3.5" />
          {notice}
        </div>
      )}

      <div className="flex-1 overflow-auto p-6">
        <div className="grid gap-4 lg:grid-cols-[1.4fr_1fr]">
          <section className="space-y-4">
            <div className="rounded-xl border border-gray-200 bg-white p-4">
              <h2 className="text-sm font-semibold text-gray-900">文件</h2>
              <dl className="mt-3 space-y-2 text-xs">
                <div className="flex gap-3">
                  <dt className="w-24 shrink-0 text-gray-400">源文件</dt>
                  <dd className="min-w-0 break-all text-gray-700">{workspace?.sourcePath ?? task?.sourcePath ?? "未选择"}</dd>
                </div>
                <div className="flex gap-3">
                  <dt className="w-24 shrink-0 text-gray-400">目标原表</dt>
                  <dd className="min-w-0 break-all text-gray-700">{workspace?.targetOriginalPath ?? task?.targetPath ?? "未选择"}</dd>
                </div>
                <div className="flex gap-3">
                  <dt className="w-24 shrink-0 text-gray-400">工作副本</dt>
                  <dd className="min-w-0 break-all text-gray-700">{workspace?.workingCopyPath ?? "未生成"}</dd>
                </div>
                <div className="flex gap-3">
                  <dt className="w-24 shrink-0 text-gray-400">最近导出</dt>
                  <dd className="min-w-0 break-all text-gray-700">{task?.outputPath ?? "未导出"}</dd>
                </div>
              </dl>
            </div>

            <div className="rounded-xl border border-gray-200 bg-white p-4">
              <h2 className="text-sm font-semibold text-gray-900">备份</h2>
              {backups.length === 0 ? (
                <p className="mt-2 text-xs text-gray-500">还没有备份。应用处理结果后会自动生成。</p>
              ) : (
                <div className="mt-3 flex flex-wrap items-center gap-2">
                  <select
                    value={selectedBackup}
                    onChange={(event) => setSelectedBackup(event.target.value)}
                    className="min-w-[240px] rounded-md border border-gray-200 bg-white px-2 py-1.5 text-xs"
                  >
                    {backups.map((backup) => (
                      <option key={backup.path} value={backup.path}>{formatBackup(backup)}</option>
                    ))}
                  </select>
                  <Button
                    size="sm"
                    variant="outline"
                    disabled={!selectedBackup || restoring}
                    onClick={() => void handleRestore()}
                  >
                    {restoring ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <RotateCcw className="h-3.5 w-3.5" />}
                    恢复所选
                  </Button>
                </div>
              )}
            </div>

            {issues.some((issue) => issue.status === "open") && (
              <div className="rounded-xl border border-amber-200 bg-amber-50 p-4">
                <h2 className="text-sm font-semibold text-amber-800">待处理问题</h2>
                <ul className="mt-2 space-y-2 text-xs text-amber-800">
                  {issues.filter((issue) => issue.status === "open").slice(0, 8).map((issue) => (
                    <li key={issue.id} className="flex items-start justify-between gap-2">
                      <span className="min-w-0">
                        <span className="font-medium">[{issue.severity}]</span> {issue.description}
                      </span>
                      <Button
                        size="sm"
                        variant="outline"
                        className="shrink-0"
                        disabled={resolvingIssueId === issue.id}
                        onClick={() => void handleResolveIssue(issue.id)}
                      >
                        {resolvingIssueId === issue.id
                          ? <Loader2 className="h-3 w-3 animate-spin" />
                          : <Check className="h-3 w-3" />}
                        标记已处理
                      </Button>
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </section>

          <section className="rounded-xl border border-gray-200 bg-white p-4">
            <h2 className="text-sm font-semibold text-gray-900">最近操作</h2>
            <ul className="mt-3 space-y-2 text-xs">
              {audit.slice(0, 12).map((entry) => (
                <li key={entry.id} className="flex items-start gap-2">
                  <span className="mt-1 h-1.5 w-1.5 shrink-0 rounded-full bg-gray-300" />
                  <div className="min-w-0">
                    <div className="text-gray-700">{entry.action}</div>
                    <div className="text-[11px] text-gray-400">{formatTime(entry.createdAt)} · {entry.actor}</div>
                  </div>
                </li>
              ))}
              {audit.length === 0 && <li className="text-gray-500">还没有操作记录</li>}
            </ul>
            <div className="mt-4 border-t pt-3 text-[11px] text-gray-400">
              导出文件：{baseName(task?.outputPath ?? null)}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
};
