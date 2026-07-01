import { app, BrowserWindow, dialog, ipcMain, nativeImage, shell } from "electron";
import path from "node:path";
import { ArchiveStore } from "./archiveStore";
import { GraphExtractor } from "./graphExtractor";
import type { ExtractionOptions } from "../shared/types";

let mainWindow: BrowserWindow | null = null;
let store: ArchiveStore;

function getAppIconPath(): string {
  return path.join(app.getAppPath(), "resources", "app-icon.png");
}

function createWindow(): void {
  const appIconPath = getAppIconPath();
  const appIcon = nativeImage.createFromPath(appIconPath);

  mainWindow = new BrowserWindow({
    width: 1320,
    height: 860,
    minWidth: 980,
    minHeight: 640,
    backgroundColor: "#f5f5f7",
    title: "Teams Archive Viewer",
    icon: appIconPath,
    webPreferences: {
      preload: path.join(__dirname, "../preload/index.mjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false
    }
  });

  if (process.platform === "darwin" && !appIcon.isEmpty()) {
    app.dock?.setIcon(appIcon);
  }

  if (process.env.ELECTRON_RENDERER_URL) {
    mainWindow.loadURL(process.env.ELECTRON_RENDERER_URL);
  } else {
    mainWindow.loadFile(path.join(__dirname, "../renderer/index.html"));
  }

  mainWindow.webContents.on("console-message", (details) => {
    console.log(`[renderer:${details.level}] ${details.message} (${details.sourceId}:${details.lineNumber})`);
  });
  mainWindow.webContents.on("did-fail-load", (_event, errorCode, errorDescription, validatedURL) => {
    console.error(`[renderer:load-failed] ${errorCode} ${errorDescription} ${validatedURL}`);
  });
  mainWindow.webContents.on("render-process-gone", (_event, details) => {
    console.error(`[renderer:gone] ${details.reason}`);
  });
}

function registerIpc(): void {
  ipcMain.handle("archive:getSnapshot", () => ({
    stats: store.getStats(),
    conversations: store.listConversations()
  }));

  ipcMain.handle("archive:getMessages", (_event, conversationId: string, filters = {}) => store.getMessages(conversationId, filters));
  ipcMain.handle("archive:search", (_event, query: string) => store.search(query));
  ipcMain.handle("archive:seedDemoData", () => store.seedDemoData());
  ipcMain.handle("archive:reset", () => store.resetArchive());

  ipcMain.handle("archive:importJsonlDirectory", async () => {
    const result = await dialog.showOpenDialog({ properties: ["openDirectory"], title: "Select JSONL backup folder" });
    if (result.canceled || result.filePaths.length === 0) return null;
    return store.importJsonlDirectory(result.filePaths[0]);
  });

  ipcMain.handle("archive:importHtmlDirectory", async () => {
    const result = await dialog.showOpenDialog({ properties: ["openDirectory"], title: "Select HTML export folder" });
    if (result.canceled || result.filePaths.length === 0) return null;
    return store.importHtmlDirectory(result.filePaths[0]);
  });

  ipcMain.handle("archive:openExternal", async (_event, url: string) => {
    if (/^https?:\/\//i.test(url)) await shell.openExternal(url);
  });

  ipcMain.handle("extraction:start", async (event, options: ExtractionOptions) => {
    const extractor = new GraphExtractor(store);
    try {
      return await extractor.run(options, (progress) => event.sender.send("extraction:progress", progress));
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      event.sender.send("extraction:progress", { phase: "error", message, error: message });
      throw error;
    }
  });
}

app.whenReady().then(() => {
  store = new ArchiveStore(app.getPath("userData"));
  registerIpc();
  createWindow();
  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});

app.on("before-quit", () => {
  store?.close();
});
