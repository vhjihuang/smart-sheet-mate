import { contextBridge, ipcRenderer, webUtils } from 'electron';

type IpcPayload = Record<string, unknown>;

contextBridge.exposeInMainWorld('electronAPI', {
  Get_File_Path: (file: File) => webUtils.getPathForFile(file),

  Excel_Original_Select: () =>
    ipcRenderer.invoke('excel:selectSource'),

  Excel_Template_Load: () =>
    ipcRenderer.invoke('excel:loadTemplate'),

  Excel_Export: (params: IpcPayload) =>
    ipcRenderer.invoke('excel:export', params),

  Excel_AuthorizeOverwrite: (params: IpcPayload) =>
    ipcRenderer.invoke('excel:authorizeOverwrite', params),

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

  Student_OnResolutionsChanged: (callback: (payload: unknown) => void) => {
    const listener = (_event: unknown, payload: unknown) => callback(payload);
    ipcRenderer.on('student:resolutionsChanged', listener);
    return () => {
      ipcRenderer.removeListener('student:resolutionsChanged', listener);
    };
  },

  Chat_OnEvent: (callback: (payload: unknown) => void) => {
    const listener = (_event: unknown, payload: unknown) => callback(payload);
    ipcRenderer.on('chat:event', listener);
    return () => {
      ipcRenderer.removeListener('chat:event', listener);
    };
  },
});
