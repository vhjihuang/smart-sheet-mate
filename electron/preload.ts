import { contextBridge, ipcRenderer } from 'electron';

type IpcPayload = Record<string, unknown>;

/**
 * Preload 安全桥接层
 * 通过 contextBridge 将 IPC 方法安全暴露给渲染进程
 * 渲染进程通过 window.electronAPI.xxx() 调用
 */
contextBridge.exposeInMainWorld('electronAPI', {
  // ── 文件选择 ──
  Excel_Original_Select: () =>
    ipcRenderer.invoke('excel:selectSource'),

  Excel_Template_Load: () =>
    ipcRenderer.invoke('excel:loadTemplate'),

  // ── 用户确认后导出 ──
  Excel_Export: (params: IpcPayload) =>
    ipcRenderer.invoke('excel:export', params),

  // ── 对话（AI 生成计划）──
  Chat_Config: () =>
    ipcRenderer.invoke('chat:config'),

  Chat_SaveConfig: (params: IpcPayload) =>
    ipcRenderer.invoke('chat:saveConfig', params),

  Chat_Send: (params: IpcPayload) =>
    ipcRenderer.invoke('chat:send', params),

  Chat_Reset: (params: IpcPayload) =>
    ipcRenderer.invoke('chat:reset', params),

  Chat_Cancel: (params: IpcPayload) =>
    ipcRenderer.invoke('chat:cancel', params),

  // ── 任务状态 ──
  Task_Get: (params: IpcPayload) =>
    ipcRenderer.invoke('task:get', params),

  Task_List: (params: IpcPayload) =>
    ipcRenderer.invoke('task:list', params),

  Task_Delete: (params: IpcPayload) =>
    ipcRenderer.invoke('task:delete', params),

  Task_Detail: (params: IpcPayload) =>
    ipcRenderer.invoke('task:detail', params),

  Task_Workspace: (params: IpcPayload) =>
    ipcRenderer.invoke('task:workspace', params),

  Task_OpenOutput: (params: IpcPayload) =>
    ipcRenderer.invoke('task:openOutput', params),

  Task_GetMatchContext: (params: IpcPayload) =>
    ipcRenderer.invoke('task:getMatchContext', params),

  Task_ListMessages: (params: IpcPayload) =>
    ipcRenderer.invoke('task:listMessages', params),

  Task_ResolveIssue: (params: IpcPayload) =>
    ipcRenderer.invoke('task:resolveIssue', params),

  // ── 学生匹配（本地完整结果，不经过模型）──
  Student_InspectMatchKeys: (params: IpcPayload) =>
    ipcRenderer.invoke('student:inspectMatchKeys', params),

  Student_PreviewMatch: (params: IpcPayload) =>
    ipcRenderer.invoke('student:previewMatch', params),

  Student_PreviewMatchDetail: (params: IpcPayload) =>
    ipcRenderer.invoke('student:previewMatchDetail', params),

  Student_GetMatchResolutions: (params: IpcPayload) =>
    ipcRenderer.invoke('student:getMatchResolutions', params),

  Student_SaveMatchResolution: (params: IpcPayload) =>
    ipcRenderer.invoke('student:saveMatchResolution', params),

  Student_ApplyResolutions: (params: IpcPayload) =>
    ipcRenderer.invoke('student:applyResolutions', params),

  Student_PreviewWorkingCopy: (params: IpcPayload) =>
    ipcRenderer.invoke('student:previewWorkingCopy', params),

  Task_ExportWorkingCopy: (params: IpcPayload) =>
    ipcRenderer.invoke('task:exportWorkingCopy', params),

  Task_RestoreWorkingCopy: (params: IpcPayload) =>
    ipcRenderer.invoke('task:restoreWorkingCopy', params),

  Task_ListWorkingCopyBackups: (params: IpcPayload) =>
    ipcRenderer.invoke('task:listWorkingCopyBackups', params),

  /** 订阅匹配处理结果变更（对话里标记的人工改值落盘后通知页面刷新） */
  Student_OnResolutionsChanged: (callback: (payload: unknown) => void) => {
    const listener = (_event: unknown, payload: unknown) => callback(payload);
    ipcRenderer.on('student:resolutionsChanged', listener);
    return () => {
      ipcRenderer.removeListener('student:resolutionsChanged', listener);
    };
  },

  /** 订阅对话流事件，返回取消订阅函数 */
  Chat_OnEvent: (callback: (payload: unknown) => void) => {
    const listener = (_event: unknown, payload: unknown) => callback(payload);
    ipcRenderer.on('chat:event', listener);
    return () => {
      ipcRenderer.removeListener('chat:event', listener);
    };
  },
});
