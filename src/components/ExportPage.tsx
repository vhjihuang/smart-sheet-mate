import { useCallback, useEffect, useRef, useState } from "react";
import { AlertTriangle, ArrowLeft, Check, Download, FolderOpen, Loader2, RefreshCw, RotateCcw, Users } from "lucide-react";
import { Button } from "@/components/ui/button";
import { ConfirmDialog } from "@/components/ConfirmDialog";
import { PageHeader } from "@/components/PageHeader";
import { baseName, formatBackup, formatTime } from "@/utils/format";
import { taskStatusMeta } from "@/utils/taskStatus";
import type {
  TaskDetailView,
  WorkingCopyBackup,
  WorkingCopyExportResult,
  WorkingCopyRestoreResult,
  WorkspaceInfoView,
} from "@/types";

const AUDIT_ACTION_LABELS: Record<string, string> = {
  "task.created": "已创建任务",
  "task.files_updated": "已更新表格文件",
  "task.issues_updated": "已更新检查提示",
  "task.interrupted_on_startup": "上次异常退出已恢复",
  "tool.started": "开始分析表格",
  "tool.finished": "完成分析步骤",
  "tool.failed": "分析步骤失败",
  "issue.resolved": "已标记问题处理完成",
  "match.resolved": "已保存单行匹配处理",
  "match.applied": "已应用匹配结果",
  "match.apply_failed": "应用匹配失败",
  "working_copy.exported": "已导出新表格",
  "working_copy.export_failed": "导出表格失败",
  "working_copy.restored": "已恢复历史备份",
  "working_copy.restore_failed": "恢复备份失败",
  "working_copy.recovered": "已自动恢复上次中断的写入",
};

const ACTOR_LABELS: Record<string, string> = {
  user: "您",
  system: "系统",
  agent: "智能助手",
};

const SEVERITY_LABELS: Record<string, string> = {
  error: "需处理",
  warning: "提示",
  info: "说明",
};

const auditActionLabel = (action: string): string => AUDIT_ACTION_LABELS[action] ?? action;
const actorLabel = (actor: string): string => ACTOR_LABELS[actor] ?? actor;
const severityLabel = (severity: string): string => SEVERITY_LABELS[severity] ?? severity;

interface ExportPageProps {
  taskId: string | null;
  onBack: () => void;
  onOpenMatch: () => void;
  onTaskChanged?: () => void;
}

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
  const [lastOutputPath, setLastOutputPath] = useState<string | null>(null);
  const [restoreOpen, setRestoreOpen] = useState(false);
  const loadRequestIdRef = useRef(0);

  const load = useCallback(async () => {
    const requestId = ++loadRequestIdRef.current;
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
      if (loadRequestIdRef.current !== requestId) return;
      setDetail((taskDetail as TaskDetailView | undefined) ?? null);
      setWorkspace((taskWorkspace as WorkspaceInfoView | undefined) ?? null);
      const nextBackups = Array.isArray(backupList) ? backupList as WorkingCopyBackup[] : [];
      setBackups(nextBackups);
      setSelectedBackup((previous) => (
        nextBackups.some((backup) => backup.path === previous) ? previous : (nextBackups[0]?.path ?? "")
      ));
    } catch (loadError) {
      if (loadRequestIdRef.current !== requestId) return;
      setError(loadError instanceof Error ? loadError.message : String(loadError));
    } finally {
      if (loadRequestIdRef.current === requestId) {
        setLoading(false);
      }
    }
  }, [taskId]);

  useEffect(() => {
    setLastOutputPath(null);
    setNotice(null);
    setError(null);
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
      setLastOutputPath(result.outputPath ?? null);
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
    setRestoreOpen(false);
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
      setLastOutputPath(null);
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
      setLastOutputPath(null);
      setNotice("已标记为处理完成");
      void load();
    } catch (resolveError) {
      setError(resolveError instanceof Error ? resolveError.message : String(resolveError));
    } finally {
      setResolvingIssueId(null);
    }
  };

  const openOutput = async (reveal: boolean) => {
    if (!lastOutputPath) return;
    try {
      const result = (await window.electronAPI?.Task_OpenOutput?.({
        filePath: lastOutputPath,
        reveal,
      })) as { ok?: boolean; error?: string } | undefined;
      if (!result?.ok) setError(result?.error ?? "打开失败");
    } catch (openError) {
      setError(openError instanceof Error ? openError.message : String(openError));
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
      <PageHeader
        leading={(
          <Button size="icon-sm" variant="ghost" onClick={onBack} aria-label="返回工作台">
            <ArrowLeft className="h-4 w-4" />
          </Button>
        )}
        title="导出与备份"
        description={
          <>
            {task?.targetPath ? baseName(task.targetPath) : `任务 ${taskId.slice(0, 8)}`} · {task ? taskStatusMeta(task.status).label : "加载中"}
          </>
        }
        actions={(
          <>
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
          </>
        )}
      />

      {error && (
        <div className="flex items-center gap-2 border-b border-danger/30 bg-danger-muted px-6 py-2 text-xs text-danger">
          <AlertTriangle className="h-3.5 w-3.5" />
          {error}
        </div>
      )}
      {notice && (
        <div className="flex flex-wrap items-center gap-2 border-b border-success/30 bg-success-muted px-6 py-2 text-xs text-success">
          <Check className="h-3.5 w-3.5 shrink-0" />
          <span className="min-w-0 flex-1">{notice}</span>
          {lastOutputPath && (
            <>
              <Button size="xs" variant="outline" onClick={() => void openOutput(false)}>
                <Download className="h-3 w-3" />
                打开文件
              </Button>
              <Button size="xs" variant="ghost" onClick={() => void openOutput(true)}>
                <FolderOpen className="h-3 w-3" />
                打开所在文件夹
              </Button>
            </>
          )}
        </div>
      )}

      <div className="flex-1 overflow-auto p-6">
        <div className="grid gap-4 xl:grid-cols-[1.4fr_1fr]">
          <section className="space-y-4">
            <div className="rounded-xl border border-gray-200 bg-white p-4">
              <h2 className="text-sm font-semibold text-gray-900">文件</h2>
              <p className="mt-2 truncate text-xs text-gray-700" title={task?.outputPath ?? undefined}>
                导出文件：{baseName(task?.outputPath ?? null, "未生成")}
              </p>
              <details className="mt-3 border-t border-gray-100 pt-3">
                <summary className="cursor-pointer text-xs text-gray-500 hover:text-gray-700">
                  查看文件完整路径
                </summary>
                <dl className="mt-2.5 space-y-2 text-xs">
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
              </details>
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
                    className="min-w-0 flex-1 rounded-md border border-gray-200 bg-white px-2 py-1.5 text-xs"
                  >
                    {backups.map((backup) => (
                      <option key={backup.path} value={backup.path}>{formatBackup(backup)}</option>
                    ))}
                  </select>
                  <Button
                    size="sm"
                    variant="outline"
                    disabled={!selectedBackup || restoring}
                    onClick={() => setRestoreOpen(true)}
                  >
                    {restoring ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <RotateCcw className="h-3.5 w-3.5" />}
                    恢复所选
                  </Button>
                </div>
              )}
            </div>

            {issues.some((issue) => issue.status === "open") && (
              <div className="rounded-xl border border-warning/30 bg-warning-muted p-4">
                <h2 className="text-sm font-semibold text-warning">待处理问题</h2>
                <ul className="mt-2 space-y-2 text-xs text-gray-700">
                  {issues.filter((issue) => issue.status === "open").slice(0, 8).map((issue) => (
                    <li key={issue.id} className="flex items-start justify-between gap-2">
                      <span className="min-w-0">
                        <span className="font-medium">[{severityLabel(issue.severity)}]</span> {issue.description}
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

          <section className="self-start rounded-xl border border-gray-200 bg-white p-4">
            <details>
              <summary className="flex cursor-pointer list-none items-center justify-between text-sm font-semibold text-gray-900">
                <span>最近操作</span>
                <span className="text-xs font-normal text-gray-500">
                  {audit.length > 12
                    ? `最近 12 / 共 ${audit.length} 条`
                    : audit.length > 0
                      ? `共 ${audit.length} 条`
                      : "暂无记录"}
                </span>
              </summary>
              <ul className="mt-3 space-y-2 border-t border-gray-100 pt-3 text-xs">
                {audit.slice(0, 12).map((entry) => (
                  <li key={entry.id} className="flex items-start gap-2">
                    <span className="mt-1 h-1.5 w-1.5 shrink-0 rounded-full bg-gray-300" />
                    <div className="min-w-0">
                      <div className="text-gray-700">{auditActionLabel(entry.action)}</div>
                      <div className="text-xs text-gray-400">{formatTime(entry.createdAt)} · {actorLabel(entry.actor)}</div>
                    </div>
                  </li>
                ))}
                {audit.length === 0 && <li className="text-gray-500">还没有操作记录</li>}
              </ul>
            </details>
          </section>
        </div>
      </div>

      <ConfirmDialog
        open={restoreOpen}
        title="恢复这个备份？"
        description={(() => {
          const backup = backups.find((item) => item.path === selectedBackup);
          return backup ? `当前工作副本会被「${formatBackup(backup)}」覆盖。` : undefined;
        })()}
        confirmText="恢复"
        destructive
        busy={restoring}
        onConfirm={() => void handleRestore()}
        onClose={() => setRestoreOpen(false)}
      />
    </div>
  );
};
