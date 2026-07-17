import { contextBridge, ipcRenderer } from "electron";
import type { AppPreferences, CurrentUser, ExtractionOptions, ExtractionProgress, ImportProgress, MessageFilters, MessagePageRequest, TeamsArchiveApi } from "../shared/types";

const api: TeamsArchiveApi = {
  getSnapshot: () => ipcRenderer.invoke("archive:getSnapshot"),
  getMessages: (conversationId: string, filters?: MessageFilters) => ipcRenderer.invoke("archive:getMessages", conversationId, filters),
  getMessagePage: (conversationId: string, request?: MessagePageRequest) => ipcRenderer.invoke("archive:getMessagePage", conversationId, request),
  getConversationSenders: (conversationId: string) => ipcRenderer.invoke("archive:getConversationSenders", conversationId),
  getConversationParticipants: (conversationId: string) => ipcRenderer.invoke("archive:getConversationParticipants", conversationId),
  getConversationAttachments: (conversationId: string) => ipcRenderer.invoke("archive:getConversationAttachments", conversationId),
  setCurrentUser: (user: CurrentUser | null) => ipcRenderer.invoke("archive:setCurrentUser", user),
  setPreferences: (preferences: AppPreferences) => ipcRenderer.invoke("archive:setPreferences", preferences),
  search: (query: string) => ipcRenderer.invoke("archive:search", query),
  findInConversation: (conversationId: string, query: string, filters?: MessageFilters) => ipcRenderer.invoke("archive:findInConversation", conversationId, query, filters),
  startExtraction: (options: ExtractionOptions) => ipcRenderer.invoke("extraction:start", options),
  importJsonlDirectory: () => ipcRenderer.invoke("archive:importJsonlDirectory"),
  importHtmlDirectory: () => ipcRenderer.invoke("archive:importHtmlDirectory"),
  seedDemoData: () => ipcRenderer.invoke("archive:seedDemoData"),
  resetArchive: () => ipcRenderer.invoke("archive:reset"),
  openExternal: (url: string) => ipcRenderer.invoke("archive:openExternal", url),
  openArchiveFile: (source: string) => ipcRenderer.invoke("archive:openArchiveFile", source),
  saveImage: (source: string, suggestedName?: string) => ipcRenderer.invoke("archive:saveImage", source, suggestedName),
  onExtractionProgress: (callback: (progress: ExtractionProgress) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, progress: ExtractionProgress) => callback(progress);
    ipcRenderer.on("extraction:progress", listener);
    return () => ipcRenderer.removeListener("extraction:progress", listener);
  },
  onImportProgress: (callback: (progress: ImportProgress) => void) => {
    const listener = (_event: Electron.IpcRendererEvent, progress: ImportProgress) => callback(progress);
    ipcRenderer.on("import:progress", listener);
    return () => ipcRenderer.removeListener("import:progress", listener);
  }
};

contextBridge.exposeInMainWorld("teamsArchive", api);
