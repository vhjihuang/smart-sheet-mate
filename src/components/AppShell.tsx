import { useCallback, useEffect, useState } from "react";
import { Download, ListChecks, MessageSquare, Plus, Users } from "lucide-react";
import { Button } from "@/components/ui/button";
import { ChatPanel } from "@/components/ChatPanel";
import { ExportPage } from "@/components/ExportPage";
import { MatchCorrectionPage } from "@/components/MatchCorrectionPage";
import { TaskListPage } from "@/components/TaskListPage";
import { baseName } from "@/utils/format";
import { taskStatusMeta } from "@/utils/taskStatus";
import type { MatchWorkbenchRequest, TaskView } from "@/types";

type Page = "tasks" | "workspace" | "match" | "export";

interface StoredMatchRequest {
  taskId: string | null;
  request: MatchWorkbenchRequest;
}

const NAV_ITEMS: Array<{ id: Page; label: string; icon: typeof ListChecks }> = [
  { id: "tasks", label: "任务列表", icon: ListChecks },
  { id: "workspace", label: "工作台", icon: MessageSquare },
  { id: "match", label: "匹配纠正", icon: Users },
  { id: "export", label: "导出与备份", icon: Download },
];

export const AppShell = () => {
  const [page, setPage] = useState<Page>("tasks");
  const [activeTaskId, setActiveTaskId] = useState<string | null>(null);
  const [activeTask, setActiveTask] = useState<TaskView | null>(null);
  const [workspaceKey, setWorkspaceKey] = useState(0);
  const [tasksRefreshKey, setTasksRefreshKey] = useState(0);
  const [matchRequest, setMatchRequest] = useState<StoredMatchRequest | null>(null);

  const refreshActiveTask = useCallback(() => {
    setTasksRefreshKey((value) => value + 1);
  }, []);

  useEffect(() => {
    let cancelled = false;
    const loadActiveTask = async () => {
      if (!activeTaskId) {
        if (!cancelled) setActiveTask(null);
        return;
      }
      try {
        const task = (await window.electronAPI?.Task_Get?.({ taskId: activeTaskId })) as TaskView | undefined;
        if (!cancelled) setActiveTask(task ?? null);
      } catch {
        if (!cancelled) setActiveTask(null);
      }
    };
    void loadActiveTask();
    return () => {
      cancelled = true;
    };
  }, [activeTaskId, tasksRefreshKey]);

  const startNewTask = () => {
    setActiveTaskId(null);
    setActiveTask(null);
    setMatchRequest(null);
    setWorkspaceKey((value) => value + 1);
    setPage("workspace");
  };

  const openTask = (taskId: string) => {
    setActiveTaskId(taskId);
    setMatchRequest(null);
    setWorkspaceKey((value) => value + 1);
    setPage("workspace");
  };

  const openMatch = (taskId?: string) => {
    if (taskId) {
      if (taskId !== activeTaskId) {
        setWorkspaceKey((value) => value + 1);
      }
      setActiveTaskId(taskId);
      setMatchRequest(null);
    }
    setPage("match");
  };

  const openExport = (taskId?: string) => {
    if (taskId) {
      if (taskId !== activeTaskId) {
        setMatchRequest(null);
        setWorkspaceKey((value) => value + 1);
      }
      setActiveTaskId(taskId);
    }
    setPage("export");
  };

  const handleTaskReady = (taskId: string) => {
    if (taskId !== activeTaskId) setMatchRequest(null);
    setActiveTaskId(taskId);
    setTasksRefreshKey((value) => value + 1);
  };

  const handleTaskCleared = () => {
    setActiveTaskId(null);
    setActiveTask(null);
    setMatchRequest(null);
  };

  const handleTaskDeleted = (taskId: string) => {
    setMatchRequest((current) => (current?.taskId === taskId ? null : current));
    if (taskId === activeTaskId) {
      if (page === "match" || page === "export") setPage("tasks");
      setActiveTaskId(null);
      setActiveTask(null);
      setMatchRequest(null);
      setWorkspaceKey((value) => value + 1);
    }
    setTasksRefreshKey((value) => value + 1);
  };

  const navDisabled = (id: Page): boolean => (
    (id === "match" || id === "export") && !activeTaskId
  );

  return (
    <div className="flex h-screen w-screen overflow-hidden bg-gray-50 text-gray-900">
      <aside className="flex w-60 shrink-0 flex-col border-r border-gray-200 bg-white">
        <div className="flex items-center gap-2 px-5 py-5">
          <div className="flex h-8 w-8 items-center justify-center rounded-xl bg-action text-sm font-semibold text-white">S</div>
          <div>
            <div className="text-sm font-semibold">Smart Sheet Mate</div>
            <div className="text-[11px] text-gray-400">学生表格智能填写</div>
          </div>
        </div>

        <div className="px-3">
          <Button className="w-full" size="sm" onClick={startNewTask}>
            <Plus className="h-3.5 w-3.5" />
            新建任务
          </Button>
        </div>

        <nav className="mt-4 flex-1 space-y-1 px-3">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const disabled = navDisabled(item.id);
            return (
              <button
                key={item.id}
                type="button"
                disabled={disabled}
                onClick={() => setPage(item.id)}
                className={`flex w-full items-center gap-2 rounded-lg px-3 py-2 text-left text-xs transition ${
                  page === item.id
                    ? "bg-action-muted font-medium text-action"
                    : "text-gray-600 hover:bg-gray-50 disabled:cursor-not-allowed disabled:text-gray-300"
                }`}
              >
                <Icon className="h-4 w-4" />
                {item.label}
              </button>
            );
          })}
        </nav>

        <div className="border-t border-gray-100 p-4 text-xs text-gray-500">
          <div className="font-medium text-gray-700">当前任务</div>
          {activeTaskId ? (
            <>
              <div className="mt-1 truncate font-medium text-gray-600" title={activeTask?.targetPath}>
                {activeTask?.targetPath ? baseName(activeTask.targetPath) : "未选择目标文件"}
              </div>
              <div className="mt-1 inline-flex rounded-full bg-gray-100 px-2 py-0.5 text-[11px] text-gray-600">
                {taskStatusMeta(activeTask?.status).label}
              </div>
            </>
          ) : (
            <div className="mt-1 text-gray-400">尚未选择任务</div>
          )}
        </div>
      </aside>

      <main className="min-w-0 flex-1 overflow-hidden">
        {page === "tasks" && (
          <TaskListPage
            refreshKey={tasksRefreshKey}
            onNewTask={startNewTask}
            onOpenTask={openTask}
            onOpenMatch={(taskId) => openMatch(taskId)}
            onOpenExport={(taskId) => openExport(taskId)}
            onTaskDeleted={handleTaskDeleted}
          />
        )}


        <div className={page === "workspace" ? "h-full" : "hidden"}>
          <ChatPanel
            key={workspaceKey}
            initialTaskId={activeTaskId}
            refreshKey={tasksRefreshKey}
            onTaskReady={handleTaskReady}
            onTaskCleared={handleTaskCleared}
            onTaskChanged={refreshActiveTask}
            onOpenMatch={(request, taskId) => {
              setMatchRequest({ taskId: taskId ?? activeTaskId, request });
              setPage("match");
            }}
          />
        </div>

        {page === "match" && (
          <MatchCorrectionPage
            mode="page"
            open
            taskId={activeTaskId}
            request={matchRequest?.taskId === activeTaskId ? matchRequest.request : null}
            onClose={() => setPage("workspace")}
            onTaskChanged={refreshActiveTask}
          />
        )}

        {page === "export" && (
          <ExportPage
            taskId={activeTaskId}
            onBack={() => setPage("workspace")}
            onOpenMatch={() => openMatch()}
            onTaskChanged={() => setTasksRefreshKey((value) => value + 1)}
          />
        )}
      </main>
    </div>
  );
};
