import { useCallback, useEffect, useState } from "react";
import { Download, FileSpreadsheet, ListChecks, MessageSquare, Plus, Users } from "lucide-react";
import { Button } from "@/components/ui/button";
import { ChatPanel } from "@/components/ChatPanel";
import { ExportPage } from "@/components/ExportPage";
import { MatchCorrectionPage } from "@/components/MatchCorrectionPage";
import { TaskListPage } from "@/components/TaskListPage";
import { baseName } from "@/utils/format";
import { taskStatusMeta } from "@/utils/taskStatus";
import type { MatchContext, MatchWorkbenchRequest, TaskView } from "@/types";

type Page = "tasks" | "workspace" | "match" | "export";

interface StoredMatchRequest {
  taskId: string | null;
  request: MatchWorkbenchRequest;
}

interface WorkflowStepItem {
  id: Exclude<Page, "tasks">;
  label: string;
  ariaLabel: string;
  icon: typeof MessageSquare;
}

const ALL_WORKFLOW_STEPS: WorkflowStepItem[] = [
  { id: "workspace", label: "选表与分析", ariaLabel: "工作台", icon: MessageSquare },
  { id: "match", label: "核对学生差异", ariaLabel: "匹配纠正", icon: Users },
  { id: "export", label: "保存与历史版本", ariaLabel: "导出与备份", icon: Download },
];

export const AppShell = () => {
  const [page, setPage] = useState<Page>("tasks");
  const [hasUserNavigated, setHasUserNavigated] = useState(false);
  const [activeTaskId, setActiveTaskId] = useState<string | null>(null);
  const [recentTasks, setRecentTasks] = useState<TaskView[]>([]);
  const [workspaceKey, setWorkspaceKey] = useState(0);
  const [tasksRefreshKey, setTasksRefreshKey] = useState(0);
  const [matchRequest, setMatchRequest] = useState<StoredMatchRequest | null>(null);
  const [taskHasMatchContext, setTaskHasMatchContext] = useState(false);

  const refreshActiveTask = useCallback(() => {
    setTasksRefreshKey((value) => value + 1);
  }, []);

  useEffect(() => {
    const preventFileNavigation = (event: DragEvent) => {
      event.preventDefault();
    };
    window.addEventListener("dragover", preventFileNavigation);
    window.addEventListener("drop", preventFileNavigation);
    return () => {
      window.removeEventListener("dragover", preventFileNavigation);
      window.removeEventListener("drop", preventFileNavigation);
    };
  }, []);

  useEffect(() => {
    let cancelled = false;
    const loadRecent = async () => {
      try {
        const list = (await window.electronAPI?.Task_List?.({ limit: 8 })) as TaskView[] | undefined;
        if (cancelled) return;
        const normalized = Array.isArray(list) ? list : [];
        setRecentTasks(normalized);
        if (!hasUserNavigated && normalized.length === 0) {
          setPage("workspace");
        }
      } catch {
      }
    };
    void loadRecent();
    return () => {
      cancelled = true;
    };
  }, [hasUserNavigated, tasksRefreshKey]);

  useEffect(() => {
    let cancelled = false;
    const checkMatchContext = async () => {
      if (!activeTaskId) {
        if (!cancelled) setTaskHasMatchContext(false);
        return;
      }
      try {
        const context = (await window.electronAPI?.Task_GetMatchContext?.({
          taskId: activeTaskId,
        })) as MatchContext | null | undefined;
        if (!cancelled) {
          setTaskHasMatchContext(Boolean(context?.input && Array.isArray(context.keys) && context.keys.length > 0));
        }
      } catch {
        if (!cancelled) setTaskHasMatchContext(false);
      }
    };
    void checkMatchContext();
    return () => {
      cancelled = true;
    };
  }, [activeTaskId, tasksRefreshKey]);

  const startNewTask = () => {
    setHasUserNavigated(true);
    setActiveTaskId(null);
    setMatchRequest(null);
    setTaskHasMatchContext(false);
    setWorkspaceKey((value) => value + 1);
    setPage("workspace");
  };

  const openTask = (taskId: string) => {
    setHasUserNavigated(true);
    setActiveTaskId(taskId);
    setMatchRequest(null);
    setWorkspaceKey((value) => value + 1);
    setPage("workspace");
  };

  const openMatch = (taskId?: string) => {
    setHasUserNavigated(true);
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
    setHasUserNavigated(true);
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
    setMatchRequest(null);
    setTaskHasMatchContext(false);
  };

  const handleTaskDeleted = (taskId: string) => {
    setMatchRequest((current) => (current?.taskId === taskId ? null : current));
    if (taskId === activeTaskId) {
      if (page === "match" || page === "export") setPage("tasks");
      setActiveTaskId(null);
      setMatchRequest(null);
      setTaskHasMatchContext(false);
      setWorkspaceKey((value) => value + 1);
    }
    setTasksRefreshKey((value) => value + 1);
  };

  const stepDisabled = (id: Exclude<Page, "tasks">): boolean => (
    (id === "match" || id === "export") && !activeTaskId
  );

  const showMatchStep = page === "match"
    || page === "export"
    || taskHasMatchContext
    || (matchRequest?.taskId === activeTaskId && Boolean(matchRequest));

  const visibleSteps = showMatchStep
    ? ALL_WORKFLOW_STEPS
    : ALL_WORKFLOW_STEPS.filter((step) => step.id !== "match");

  const renderStepNav = (inline = false) => (
    <nav
      aria-label="填表步骤"
      className={inline
        ? "flex min-w-0 flex-wrap items-center gap-1.5"
        : "flex shrink-0 flex-wrap items-center gap-1.5 border-b border-gray-200 bg-white px-6 py-2"}
    >
      {visibleSteps.map((item, index) => {
        const Icon = item.icon;
        const disabled = stepDisabled(item.id);
        const active = page === item.id;
        return (
          <div key={item.id} className="flex items-center gap-1.5">
            {index > 0 && <span className="text-xs text-gray-300">/</span>}
            <button
              type="button"
              disabled={disabled}
              aria-label={item.ariaLabel}
              onClick={() => {
                setHasUserNavigated(true);
                setPage(item.id);
              }}
              className={`flex items-center gap-1.5 whitespace-nowrap rounded-full px-2.5 py-1 text-xs transition ${
                active
                  ? "bg-action font-medium text-white"
                  : "text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
              }`}
            >
              <span className={`flex h-4 w-4 items-center justify-center rounded-full text-[10px] font-semibold ${
                active ? "bg-white/20 text-white" : "bg-gray-100 text-gray-500"
              }`}>
                {index + 1}
              </span>
              <Icon className="h-3.5 w-3.5" />
              {item.label}
            </button>
          </div>
        );
      })}
    </nav>
  );

  return (
    <div className="flex h-screen w-screen overflow-hidden bg-gray-50 text-gray-900">
      <aside className="flex w-60 shrink-0 flex-col border-r border-gray-200 bg-white">
        <div className="flex items-center gap-2 px-5 py-5">
          <div className="flex h-8 w-8 items-center justify-center rounded-xl bg-action text-sm font-semibold text-white">S</div>
          <div>
            <div className="text-sm font-semibold">智能表格助手</div>
            <div className="text-[11px] text-gray-400">学生表格智能填写</div>
          </div>
        </div>

        <div className="px-3">
          <Button className="w-full" size="sm" onClick={startNewTask}>
            <Plus className="h-3.5 w-3.5" />
            新建填表
          </Button>
        </div>

        <div className="mt-4 flex min-h-0 flex-1 flex-col px-3">
          <div className="px-2 text-[11px] font-medium text-gray-400">最近填表</div>
          <div className="mt-1.5 flex-1 space-y-1 overflow-y-auto pr-0.5">
            {recentTasks.length === 0 ? (
              <p className="px-2 py-2 text-xs text-gray-400">暂无记录，点击上方开始填表</p>
            ) : (
              recentTasks.map((task) => {
                const isSelected = task.id === activeTaskId && page !== "tasks";
                const meta = taskStatusMeta(task.status);
                return (
                  <button
                    key={task.id}
                    type="button"
                    onClick={() => openTask(task.id)}
                    className={`flex w-full items-start gap-2 rounded-lg px-2.5 py-2 text-left transition ${
                      isSelected
                        ? "bg-action-muted text-action"
                        : "text-gray-700 hover:bg-gray-50"
                    }`}
                  >
                    <FileSpreadsheet className="mt-0.5 h-3.5 w-3.5 shrink-0 opacity-70" />
                    <div className="min-w-0 flex-1">
                      <div className="truncate text-xs font-medium" title={task.targetPath || task.sourcePath}>
                        {baseName(task.targetPath || task.sourcePath)}
                      </div>
                      <span className={`mt-1 inline-flex rounded-full px-1.5 py-0.5 text-[10px] ${meta.className}`}>
                        {meta.label}
                      </span>
                    </div>
                  </button>
                );
              })
            )}
          </div>
        </div>

        <div className="border-t border-gray-100 p-3">
          <button
            type="button"
            onClick={() => {
              setHasUserNavigated(true);
              setPage("tasks");
            }}
            className={`flex w-full items-center gap-2 rounded-lg px-3 py-2 text-left text-xs transition ${
              page === "tasks"
                ? "bg-action-muted font-medium text-action"
                : "text-gray-600 hover:bg-gray-50"
            }`}
          >
            <ListChecks className="h-4 w-4" />
            任务列表
          </button>
        </div>
      </aside>

      <main className="flex min-w-0 flex-1 flex-col overflow-hidden">
        {(page === "match" || page === "export") && renderStepNav(false)}

        <div className="min-h-0 flex-1 overflow-hidden">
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
              headerLeading={page === "workspace" ? renderStepNav(true) : undefined}
              onTaskReady={handleTaskReady}
              onTaskCleared={handleTaskCleared}
              onTaskChanged={refreshActiveTask}
              onOpenMatch={(request, taskId) => {
                setMatchRequest({ taskId: taskId ?? activeTaskId, request });
                setTaskHasMatchContext(true);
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
        </div>
      </main>
    </div>
  );
};
