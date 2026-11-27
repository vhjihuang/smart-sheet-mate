import { useCallback, useEffect, useMemo, useState } from "react";
import { Download, Loader2, MessageSquare, Plus, RefreshCw, Search, Trash2, Users } from "lucide-react";
import { Button } from "@/components/ui/button";
import type { TaskView } from "@/types";

interface TaskListPageProps {
  refreshKey: number;
  onNewTask: () => void;
  onOpenTask: (taskId: string) => void;
  onOpenMatch: (taskId: string) => void;
  onOpenExport: (taskId: string) => void;
  onTaskDeleted?: (taskId: string) => void;
}

const STATUS_META: Record<string, { label: string; className: string }> = {
  CREATED: { label: "已创建", className: "bg-gray-100 text-gray-600" },
  FILES_SELECTED: { label: "已选文件", className: "bg-gray-100 text-gray-600" },
  ANALYZING: { label: "分析中", className: "bg-blue-50 text-blue-700" },
  PLANNING: { label: "生成计划", className: "bg-blue-50 text-blue-700" },
  EXECUTING: { label: "执行中", className: "bg-amber-50 text-amber-700" },
  VERIFYING: { label: "校验中", className: "bg-amber-50 text-amber-700" },
  WAITING_FOR_USER: { label: "等待人工", className: "bg-amber-50 text-amber-700" },
  READY_FOR_REVIEW: { label: "待确认", className: "bg-indigo-50 text-indigo-700" },
  WAITING_FOR_EXPORT: { label: "待导出", className: "bg-indigo-50 text-indigo-700" },
  EXPORTED: { label: "已导出", className: "bg-emerald-50 text-emerald-700" },
  FAILED: { label: "失败", className: "bg-red-50 text-red-700" },
  CANCELLED: { label: "已取消", className: "bg-gray-100 text-gray-500" },
  INTERRUPTED: { label: "已中断", className: "bg-orange-50 text-orange-700" },
};

const baseName = (filePath: string): string => {
  if (!filePath) return "未选择";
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

  const load = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const result = (await window.electronAPI?.Task_List?.({ limit: 200 })) as TaskView[] | undefined;
      setTasks(Array.isArray(result) ? result : []);
    } catch (loadError) {
      setError(loadError instanceof Error ? loadError.message : String(loadError));
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void load();
  }, [load, refreshKey]);

  const handleDelete = async (task: TaskView) => {
    if (!window.confirm(`删除任务 #${task.id.slice(0, 8)}？\n\n工作副本和备份会一起删除；源文件、模板和已导出的文件不受影响。`)) {
      return;
    }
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
      onTaskDeleted?.(task.id);
    } catch (deleteError) {
      setError(deleteError instanceof Error ? deleteError.message : String(deleteError));
    } finally {
      setDeletingId(null);
    }
  };

  const filtered = useMemo(() => tasks.filter((task) => {
    if (!matchesStatusFilter(task.status, statusFilter)) return false;
    const text = keyword.trim().toLowerCase();
    if (!text) return true;
    return [task.id, task.sourcePath, task.targetPath, task.status]
      .join(" ")
      .toLowerCase()
      .includes(text);
  }), [tasks, keyword, statusFilter]);

  return (
    <div className="flex h-full flex-col bg-gray-50">
      <header className="flex flex-wrap items-center justify-between gap-3 border-b border-gray-200 bg-white px-6 py-4">
        <div>
          <h1 className="text-base font-semibold text-gray-900">任务列表</h1>
          <p className="mt-0.5 text-xs text-gray-500">所有填写任务都保存在本机；打开任务可以继续匹配、写入和导出。</p>
        </div>
        <div className="flex items-center gap-2">
          <Button variant="outline" size="sm" onClick={() => void load()} disabled={loading}>
            {loading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <RefreshCw className="h-3.5 w-3.5" />}
            刷新
          </Button>
          <Button size="sm" onClick={onNewTask}>
            <Plus className="h-3.5 w-3.5" />
            新建任务
          </Button>
        </div>
      </header>

      <div className="flex flex-wrap items-center gap-2 border-b border-gray-200 bg-white px-6 py-3">
        <div className="relative min-w-[220px] flex-1">
          <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-gray-400" />
          <input
            value={keyword}
            onChange={(event) => setKeyword(event.target.value)}
            placeholder="搜索任务、源文件或目标文件"
            className="w-full rounded-md border border-gray-200 bg-white py-1.5 pl-8 pr-3 text-xs outline-none focus:border-blue-400"
          />
        </div>
        <select
          value={statusFilter}
          onChange={(event) => setStatusFilter(event.target.value)}
          className="rounded-md border border-gray-200 bg-white px-2 py-1.5 text-xs"
        >
          <option value="all">全部状态</option>
          <option value="active">进行中</option>
          <option value="attention">需要处理</option>
          <option value="exported">已导出</option>
        </select>
        <span className="text-xs text-gray-400">共 {filtered.length} 个任务</span>
      </div>

      {error && (
        <div className="border-b border-red-200 bg-red-50 px-6 py-2 text-xs text-red-700">{error}</div>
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
          <div className="overflow-hidden rounded-xl border border-gray-200 bg-white">
            <table className="w-full border-collapse text-left text-xs">
              <thead className="bg-gray-50 text-gray-500">
                <tr>
                  <th className="px-4 py-2.5 font-medium">任务</th>
                  <th className="px-4 py-2.5 font-medium">状态</th>
                  <th className="px-4 py-2.5 font-medium">源文件</th>
                  <th className="px-4 py-2.5 font-medium">目标文件</th>
                  <th className="px-4 py-2.5 font-medium">更新时间</th>
                  <th className="px-4 py-2.5 text-right font-medium">操作</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map((task) => {
                  const meta = STATUS_META[task.status] ?? { label: task.status, className: "bg-gray-100 text-gray-600" };
                  return (
                    <tr key={task.id} className="border-t border-gray-100 hover:bg-gray-50">
                      <td className="px-4 py-3">
                        <div className="font-medium text-gray-800">{task.id.slice(0, 8)}</div>
                        <div className="mt-0.5 text-[11px] text-gray-400">{task.outputPath ? "已有导出文件" : "未导出"}</div>
                      </td>
                      <td className="px-4 py-3">
                        <span className={`rounded-full px-2 py-0.5 text-[11px] ${meta.className}`}>{meta.label}</span>
                      </td>
                      <td className="max-w-[180px] truncate px-4 py-3 text-gray-600" title={task.sourcePath}>{baseName(task.sourcePath)}</td>
                      <td className="max-w-[180px] truncate px-4 py-3 text-gray-600" title={task.targetPath}>{baseName(task.targetPath)}</td>
                      <td className="px-4 py-3 text-gray-500">{formatTime(task.updatedAt)}</td>
                      <td className="px-4 py-3">
                        <div className="flex justify-end gap-1">
                          <Button size="xs" variant="ghost" onClick={() => onOpenTask(task.id)}>
                            <MessageSquare className="h-3 w-3" />
                            工作台
                          </Button>
                          <Button size="xs" variant="ghost" onClick={() => onOpenMatch(task.id)}>
                            <Users className="h-3 w-3" />
                            匹配
                          </Button>
                          <Button size="xs" variant="ghost" onClick={() => onOpenExport(task.id)}>
                            <Download className="h-3 w-3" />
                            导出
                          </Button>
                          <Button
                            size="xs"
                            variant="ghost"
                            className="text-red-600 hover:bg-red-50 hover:text-red-700"
                            disabled={deletingId === task.id}
                            onClick={() => void handleDelete(task)}
                          >
                            {deletingId === task.id ? (
                              <Loader2 className="h-3 w-3 animate-spin" />
                            ) : (
                              <Trash2 className="h-3 w-3" />
                            )}
                            删除
                          </Button>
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
    </div>
  );
};
