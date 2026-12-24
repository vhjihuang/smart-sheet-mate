import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Download, Loader2, MessageSquare, MoreHorizontal, Plus, RefreshCw, Search, Trash2, Users, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import { ConfirmDialog } from "@/components/ConfirmDialog";
import { PageHeader } from "@/components/PageHeader";
import { baseName, formatTime } from "@/utils/format";
import { taskStatusMeta } from "@/utils/taskStatus";
import { showToast } from "@/utils/toast";
import type { TaskView } from "@/types";

interface TaskListPageProps {
  refreshKey: number;
  onNewTask: () => void;
  onOpenTask: (taskId: string) => void;
  onOpenMatch: (taskId: string) => void;
  onOpenExport: (taskId: string) => void;
  onTaskDeleted?: (taskId: string) => void;
}


const matchesStatusFilter = (status: string, filter: string): boolean => {
  if (filter === "all") return true;
  if (filter === "active") return !["EXPORTED", "CANCELLED", "FAILED", "INTERRUPTED"].includes(status);
  if (filter === "exported") return status === "EXPORTED";
  if (filter === "attention") return ["WAITING_FOR_USER", "READY_FOR_REVIEW", "FAILED", "INTERRUPTED"].includes(status);
  return true;
};

export const TaskListPage = ({
  refreshKey,
  onNewTask,
  onOpenTask,
  onOpenMatch,
  onOpenExport,
  onTaskDeleted,
}: TaskListPageProps) => {
  const [tasks, setTasks] = useState<TaskView[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [keyword, setKeyword] = useState("");
  const [statusFilter, setStatusFilter] = useState("all");
  const [deletingId, setDeletingId] = useState<string | null>(null);
  const [deleteTarget, setDeleteTarget] = useState<TaskView | null>(null);
  const searchRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "k") {
        event.preventDefault();
        searchRef.current?.focus();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, []);

  const loadRequestIdRef = useRef(0);

  const load = useCallback(async () => {
    const requestId = ++loadRequestIdRef.current;
    setLoading(true);
    setError(null);
    try {
      const result = (await window.electronAPI?.Task_List?.({ limit: 200 })) as TaskView[] | undefined;
      if (loadRequestIdRef.current !== requestId) return;
      setTasks(Array.isArray(result) ? result : []);
    } catch (loadError) {
      if (loadRequestIdRef.current !== requestId) return;
      setError(loadError instanceof Error ? loadError.message : String(loadError));
    } finally {
      if (loadRequestIdRef.current === requestId) {
        setLoading(false);
      }
    }
  }, []);

  useEffect(() => {
    void load();
  }, [load, refreshKey]);

  const handleDelete = async (task: TaskView) => {
    setDeletingId(task.id);
    setError(null);
    try {
      const result = (await window.electronAPI?.Task_Delete?.({ taskId: task.id })) as
        | { ok?: boolean; error?: string; warning?: string }
        | undefined;
      if (!result?.ok) {
        setError(result?.error ?? "删除失败");
        return;
      }
      setTasks((prev) => prev.filter((item) => item.id !== task.id));
      if (result.warning) {
        showToast("info", result.warning);
      }
      onTaskDeleted?.(task.id);
    } catch (deleteError) {
      setError(deleteError instanceof Error ? deleteError.message : String(deleteError));
    } finally {
      setDeletingId(null);
      setDeleteTarget(null);
    }
  };

  const filtered = useMemo(() => tasks.filter((task) => {
    if (!matchesStatusFilter(task.status, statusFilter)) return false;
    const text = keyword.trim().toLowerCase();
    if (!text) return true;
    return [task.id, task.sourcePath, task.targetPath, task.status, taskStatusMeta(task.status).label]
      .join(" ")
      .toLowerCase()
      .includes(text);
  }), [tasks, keyword, statusFilter]);

  const counts = useMemo(() => ({
    all: tasks.length,
    active: tasks.filter((task) => matchesStatusFilter(task.status, "active")).length,
    attention: tasks.filter((task) => matchesStatusFilter(task.status, "attention")).length,
    exported: tasks.filter((task) => matchesStatusFilter(task.status, "exported")).length,
  }), [tasks]);

  return (
    <div className="flex h-full flex-col bg-gray-50">
      <PageHeader
        title="任务列表"
        description="所有填写任务都保存在本机；打开任务可以继续匹配、写入和导出。"
        actions={(
          <>
            <Button variant="outline" size="sm" onClick={() => void load()} disabled={loading}>
              {loading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <RefreshCw className="h-3.5 w-3.5" />}
              刷新
            </Button>
            <Button size="sm" onClick={onNewTask}>
              <Plus className="h-3.5 w-3.5" />
              新建任务
            </Button>
          </>
        )}
      />

      <div className="flex flex-wrap items-center gap-2 border-b border-gray-200 bg-white px-6 py-3">
        <div className="relative min-w-[220px] flex-1">
          <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-gray-400" />
          <input
            ref={searchRef}
            value={keyword}
            aria-label="搜索任务"
            onChange={(event) => setKeyword(event.target.value)}
            placeholder="搜索任务、源文件或目标文件（⌘K）"
            className="w-full rounded-md border border-gray-200 bg-white py-1.5 pl-8 pr-8 text-xs outline-none focus:border-action"
          />
          {keyword && (
            <button
              type="button"
              aria-label="清除搜索"
              onClick={() => {
                setKeyword("");
                searchRef.current?.focus();
              }}
              className="absolute right-2 top-1/2 -translate-y-1/2 rounded p-0.5 text-gray-400 hover:bg-gray-100 hover:text-gray-600"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          )}
        </div>
        <select
          value={statusFilter}
          aria-label="按状态筛选"
          onChange={(event) => setStatusFilter(event.target.value)}
          className="rounded-md border border-gray-200 bg-white px-2 py-1.5 text-xs"
        >
          <option value="all">全部状态（{counts.all}）</option>
          <option value="active">进行中（{counts.active}）</option>
          <option value="attention">需要处理（{counts.attention}）</option>
          <option value="exported">已导出（{counts.exported}）</option>
        </select>
        <span className="text-xs text-gray-400">共 {filtered.length} 个任务</span>
      </div>

      {error && (
        <div className="border-b border-danger/30 bg-danger-muted px-6 py-2 text-xs text-danger">{error}</div>
      )}

      <div className="flex-1 overflow-auto p-6">
        {loading && tasks.length === 0 ? (
          <div className="flex h-full items-center justify-center gap-2 text-sm text-gray-500">
            <Loader2 className="h-4 w-4 animate-spin" />
            正在加载任务
          </div>
        ) : filtered.length === 0 ? (
          <div className="flex h-full flex-col items-center justify-center gap-3 text-sm text-gray-500">
            <MessageSquare className="h-8 w-8 text-gray-300" />
            <p>{tasks.length === 0 ? "还没有任务，先新建一个吧" : "没有符合筛选条件的任务"}</p>
            {tasks.length === 0 && (
              <Button size="sm" onClick={onNewTask}>
                <Plus className="h-3.5 w-3.5" />
                新建任务
              </Button>
            )}
          </div>
        ) : (
          <div className="overflow-visible rounded-xl border border-gray-200 bg-white">
            <table className="w-full border-collapse text-left text-xs">
              <thead className="bg-gray-50 text-gray-500">
                <tr>
                  <th className="rounded-tl-xl px-4 py-2.5 font-medium">任务</th>
                  <th className="px-4 py-2.5 font-medium">状态</th>
                  <th className="px-4 py-2.5 font-medium">更新时间</th>
                  <th className="rounded-tr-xl px-4 py-2.5 text-right font-medium">操作</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((task) => {
                  const meta = taskStatusMeta(task.status);
                  const needsResume = task.status === "FAILED" || task.status === "INTERRUPTED";
                  return (
                    <tr key={task.id} className="border-t border-gray-100 hover:bg-gray-50">
                      <td className="px-4 py-3">
                        <div className="max-w-[260px] xl:max-w-[420px]">
                          <div className="truncate font-medium text-gray-800" title={task.sourcePath}>
                            {baseName(task.sourcePath)}
                          </div>
                          <div className="mt-0.5 truncate text-[11px] text-gray-500" title={task.targetPath}>
                            → {baseName(task.targetPath)}
                          </div>
                          <div className="mt-0.5 text-[11px] text-gray-400">
                            #{task.id.slice(0, 8)} · {task.outputPath ? "已导出" : "未导出"}
                          </div>
                        </div>
                      </td>
                      <td className="whitespace-nowrap px-4 py-3">
                        <span className={`rounded-full px-2 py-0.5 text-[11px] ${meta.className}`}>{meta.label}</span>
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-gray-500">{formatTime(task.updatedAt)}</td>
                      <td className="px-4 py-3">
                        <div className="flex items-center justify-end gap-1">
                          <Button size="xs" variant="ghost" onClick={() => onOpenTask(task.id)}>
                            {needsResume ? <RefreshCw className="h-3 w-3" /> : <MessageSquare className="h-3 w-3" />}
                            {needsResume ? "继续处理" : "工作台"}
                          </Button>
                          <Button size="xs" variant="ghost" onClick={() => onOpenMatch(task.id)}>
                            <Users className="h-3 w-3" />
                            匹配
                          </Button>
                          <Button size="xs" variant="ghost" onClick={() => onOpenExport(task.id)}>
                            <Download className="h-3 w-3" />
                            导出
                          </Button>
                          {deletingId === task.id ? (
                            <span className="flex h-6 w-6 items-center justify-center text-gray-400">
                              <Loader2 className="h-3 w-3 animate-spin" />
                            </span>
                          ) : (
                            <details className="relative">
                              <summary
                                aria-label="更多操作"
                                className="flex h-6 w-6 cursor-pointer list-none items-center justify-center rounded-md text-gray-400 hover:bg-gray-100 hover:text-gray-600 [&::-webkit-details-marker]:hidden"
                              >
                                <MoreHorizontal className="h-3.5 w-3.5" />
                              </summary>
                              <div className="absolute right-0 z-20 mt-1 w-28 rounded-lg border border-gray-200 bg-white p-1 shadow-lg">
                                <button
                                  type="button"
                                  className="flex w-full items-center gap-1.5 rounded px-2 py-1.5 text-left text-xs text-danger hover:bg-danger-muted"
                                  onClick={(event) => {
                                    event.currentTarget.closest("details")?.removeAttribute("open");
                                    setDeleteTarget(task);
                                  }}
                                >
                                  <Trash2 className="h-3 w-3" />
                                  删除任务
                                </button>
                              </div>
                            </details>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      <ConfirmDialog
        open={Boolean(deleteTarget)}
        title="删除任务？"
        description={deleteTarget
          ? `将删除「${baseName(deleteTarget.sourcePath)}」的对话记录、匹配结果、备份和导出文件，且无法恢复。`
          : undefined}
        confirmText="删除"
        destructive
        busy={Boolean(deletingId)}
        onConfirm={() => {
          if (deleteTarget) void handleDelete(deleteTarget);
        }}
        onClose={() => setDeleteTarget(null)}
      />
    </div>
  );
};
