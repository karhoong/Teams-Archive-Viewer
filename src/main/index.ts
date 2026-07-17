import { app, BrowserWindow, dialog, ipcMain, Menu, nativeImage, nativeTheme, protocol, shell } from "electron";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { ArchiveStore } from "./archiveStore";
import { GraphExtractor } from "./graphExtractor";
import type { ExtractionOptions } from "../shared/types";
import type { MenuItemConstructorOptions } from "electron";

let mainWindow: BrowserWindow | null = null;
let store: ArchiveStore;

const APP_NAME = "Teams Archive Viewer";
const APP_ID = "com.personal-lab.teams-archive-viewer";
const imageExtensions = new Set([".avif", ".bmp", ".gif", ".jpg", ".jpeg", ".png", ".svg", ".webp"]);

app.setName(APP_NAME);
app.setAppUserModelId(APP_ID);
protocol.registerSchemesAsPrivileged([
  { scheme: "archive-file", privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true } }
]);

function getAppIconPath(): string {
  return app.isPackaged
    ? path.join(process.resourcesPath, "resources", "app-icon.png")
    : path.join(app.getAppPath(), "resources", "app-icon.png");
}

function isTrustedRendererUrl(url: string): boolean {
  if (url.startsWith("file://")) return true;
  return Boolean(process.env.ELECTRON_RENDERER_URL && url.startsWith(process.env.ELECTRON_RENDERER_URL));
}

function openExternalUrl(url: string): void {
  if (/^https?:\/\//i.test(url)) void shell.openExternal(url);
}

function installAppMenu(): void {
  const viewSubmenu: MenuItemConstructorOptions[] = [
    { role: "reload", visible: !app.isPackaged },
    { role: "forceReload", visible: !app.isPackaged },
    { role: "toggleDevTools", visible: !app.isPackaged },
    { type: "separator", visible: !app.isPackaged },
    { role: "resetZoom" },
    { role: "zoomIn" },
    { role: "zoomOut" },
    { type: "separator" },
    { role: "togglefullscreen" }
  ];

  const template: MenuItemConstructorOptions[] = process.platform === "darwin"
    ? [
        {
          label: APP_NAME,
          submenu: [
            { role: "about" },
            { type: "separator" },
            { role: "services" },
            { type: "separator" },
            { role: "hide" },
            { role: "hideOthers" },
            { role: "unhide" },
            { type: "separator" },
            { role: "quit" }
          ]
        },
        { label: "Edit", submenu: [{ role: "undo" }, { role: "redo" }, { type: "separator" }, { role: "cut" }, { role: "copy" }, { role: "paste" }, { role: "selectAll" }] },
        { label: "View", submenu: viewSubmenu },
        { label: "Window", submenu: [{ role: "minimize" }, { role: "zoom" }, { type: "separator" }, { role: "front" }] }
      ]
    : [
        { label: "File", submenu: [{ role: "quit" }] },
        { label: "Edit", submenu: [{ role: "undo" }, { role: "redo" }, { type: "separator" }, { role: "cut" }, { role: "copy" }, { role: "paste" }, { role: "selectAll" }] },
        { label: "View", submenu: viewSubmenu }
      ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function registerArchiveFileProtocol(): void {
  protocol.handle("archive-file", (request) => {
    try {
      const url = new URL(request.url);
      if (url.hostname !== "local") return new Response("Not found", { status: 404 });

      const encoded = url.pathname.replace(/^\/+/, "");
      const file = Buffer.from(encoded, "base64url").toString("utf8");
      if (!store.isAllowedArchiveFile(file)) return new Response("Not found", { status: 404 });

      const data = fs.readFileSync(file);
      return new Response(new Uint8Array(data), {
        headers: {
          "access-control-allow-credentials": "true",
          "access-control-allow-origin": request.headers.get("origin") ?? "*",
          "cache-control": "no-store",
          "content-length": String(data.byteLength),
          "content-type": mimeTypeForFile(file)
        }
      });
    } catch {
      return new Response("Not found", { status: 404 });
    }
  });
}

function decodeArchiveFileUrl(source: string): string | null {
  try {
    const url = new URL(source);
    if (url.protocol !== "archive-file:" || url.hostname !== "local") return null;
    const encoded = url.pathname.replace(/^\/+/, "");
    return Buffer.from(encoded, "base64url").toString("utf8");
  } catch {
    return null;
  }
}

function mimeTypeForFile(file: string): string {
  switch (path.extname(file).toLowerCase()) {
    case ".avif": return "image/avif";
    case ".bmp": return "image/bmp";
    case ".gif": return "image/gif";
    case ".jpg":
    case ".jpeg": return "image/jpeg";
    case ".png": return "image/png";
    case ".svg": return "image/svg+xml";
    case ".webp": return "image/webp";
    default: return "application/octet-stream";
  }
}

function extensionForMimeType(mimeType: string): string {
  switch (mimeType.toLowerCase()) {
    case "image/avif": return ".avif";
    case "image/bmp": return ".bmp";
    case "image/gif": return ".gif";
    case "image/jpeg": return ".jpg";
    case "image/png": return ".png";
    case "image/svg+xml": return ".svg";
    case "image/webp": return ".webp";
    default: return ".png";
  }
}

function safeImageFilename(name: string | undefined, fallbackExtension: string): string {
  const cleaned = (name ?? "image").replace(/[<>:"/\\|?*\u0000-\u001f]/g, " ").replace(/\s+/g, " ").trim() || "image";
  const extension = path.extname(cleaned);
  return imageExtensions.has(extension.toLowerCase()) ? cleaned : `${cleaned}${fallbackExtension}`;
}

function imageDataFromSource(source: string, suggestedName?: string): { data: Buffer; defaultName: string; mimeType: string } {
  const archiveFile = decodeArchiveFileUrl(source);
  if (archiveFile) {
    if (!store.isAllowedArchiveFile(archiveFile)) throw new Error("Image is outside the archive folder.");
    const mimeType = mimeTypeForFile(archiveFile);
    return {
      data: fs.readFileSync(archiveFile),
      defaultName: safeImageFilename(suggestedName ?? path.basename(archiveFile), extensionForMimeType(mimeType)),
      mimeType
    };
  }

  if (source.startsWith("file://")) {
    const file = fileURLToPath(source);
    if (!store.isAllowedArchiveFile(file)) throw new Error("Image is outside the archive folder.");
    const mimeType = mimeTypeForFile(file);
    return {
      data: fs.readFileSync(file),
      defaultName: safeImageFilename(suggestedName ?? path.basename(file), extensionForMimeType(mimeType)),
      mimeType
    };
  }

  const dataMatch = source.match(/^data:([^;,]+)?(;base64)?,(.*)$/s);
  if (dataMatch) {
    const mimeType = dataMatch[1] || "image/png";
    const data = dataMatch[2] ? Buffer.from(dataMatch[3], "base64") : Buffer.from(decodeURIComponent(dataMatch[3]), "utf8");
    return {
      data,
      defaultName: safeImageFilename(suggestedName, extensionForMimeType(mimeType)),
      mimeType
    };
  }

  throw new Error("Only local archive images can be saved.");
}

function createWindow(): void {
  const appIconPath = getAppIconPath();
  const appIcon = nativeImage.createFromPath(appIconPath);

  mainWindow = new BrowserWindow({
    width: 1320,
    height: 860,
    minWidth: 980,
    minHeight: 640,
    backgroundColor: nativeTheme.shouldUseDarkColors ? "#202124" : "#f5f5f7",
    title: `${APP_NAME} v${app.getVersion()}`,
    icon: appIconPath,
    webPreferences: {
      preload: path.join(__dirname, "../preload/index.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      webSecurity: true,
      allowRunningInsecureContent: false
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

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    openExternalUrl(url);
    return { action: "deny" };
  });

  mainWindow.webContents.on("will-navigate", (event, url) => {
    if (isTrustedRendererUrl(url)) return;
    event.preventDefault();
    openExternalUrl(url);
  });

  if (!app.isPackaged) {
    mainWindow.webContents.on("console-message", (details) => {
      console.log(`[renderer:${details.level}] ${details.message} (${details.sourceId}:${details.lineNumber})`);
    });
  }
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
    conversations: store.listConversations(),
    currentUser: store.getCurrentUser(),
    preferences: store.getPreferences(),
    appVersion: app.getVersion()
  }));

  ipcMain.handle("archive:getMessages", (_event, conversationId: string, filters = {}) => store.getMessages(conversationId, filters));
  ipcMain.handle("archive:getMessagePage", (_event, conversationId: string, request = {}) => store.getMessagePage(conversationId, request));
  ipcMain.handle("archive:getConversationSenders", (_event, conversationId: string) => store.getConversationSenders(conversationId));
  ipcMain.handle("archive:getConversationParticipants", (_event, conversationId: string) => store.getConversationParticipants(conversationId));
  ipcMain.handle("archive:getConversationAttachments", (_event, conversationId: string) => store.getConversationAttachments(conversationId));
  ipcMain.handle("archive:setCurrentUser", (_event, user) => store.setCurrentUser(user));
  ipcMain.handle("archive:setPreferences", (_event, preferences) => {
    const saved = store.setPreferences(preferences);
    nativeTheme.themeSource = saved.theme;
    return saved;
  });
  ipcMain.handle("archive:search", (_event, query: string) => store.search(query));
  ipcMain.handle("archive:findInConversation", (_event, conversationId: string, query: string, filters = {}) => store.findInConversation(conversationId, query, filters));
  ipcMain.handle("archive:seedDemoData", () => store.seedDemoData());
  ipcMain.handle("archive:reset", () => store.resetArchive());

  ipcMain.handle("archive:importJsonlDirectory", async (event) => {
    const result = await dialog.showOpenDialog({ properties: ["openDirectory"], title: "Select JSONL backup folder" });
    if (result.canceled || result.filePaths.length === 0) return null;
    try {
      return await store.importJsonlDirectoryAsync(result.filePaths[0], (progress) => event.sender.send("import:progress", progress));
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      event.sender.send("import:progress", { phase: "error", message });
      throw error;
    }
  });

  ipcMain.handle("archive:importHtmlDirectory", async (event) => {
    const result = await dialog.showOpenDialog({ properties: ["openDirectory"], title: "Select HTML export folder" });
    if (result.canceled || result.filePaths.length === 0) return null;
    try {
      event.sender.send("import:progress", { phase: "messages", message: "Importing HTML files..." });
      const imported = store.importHtmlDirectory(result.filePaths[0]);
      event.sender.send("import:progress", { phase: "done", message: `Imported ${imported.messages} messages.`, current: imported.messages, total: imported.messages });
      return imported;
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      event.sender.send("import:progress", { phase: "error", message });
      throw error;
    }
  });

  ipcMain.handle("archive:openExternal", async (_event, url: string) => {
    if (/^https?:\/\//i.test(url)) await shell.openExternal(url);
  });

  ipcMain.handle("archive:openArchiveFile", async (_event, source: string) => {
    const archiveFile = decodeArchiveFileUrl(source) ?? (source.startsWith("file://") ? fileURLToPath(source) : null);
    if (!archiveFile || !store.isAllowedArchiveFile(archiveFile)) return false;
    const error = await shell.openPath(archiveFile);
    if (error) throw new Error(error);
    return true;
  });

  ipcMain.handle("archive:saveImage", async (_event, source: string, suggestedName?: string) => {
    const image = imageDataFromSource(source, suggestedName);
    const result = await dialog.showSaveDialog({
      title: "Save image",
      defaultPath: image.defaultName,
      filters: [
        { name: "Images", extensions: ["avif", "bmp", "gif", "jpg", "jpeg", "png", "svg", "webp"] },
        { name: "All files", extensions: ["*"] }
      ]
    });
    if (result.canceled || !result.filePath) return { saved: false };

    fs.writeFileSync(result.filePath, image.data);
    return { saved: true, path: result.filePath };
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
  installAppMenu();
  app.setAboutPanelOptions({
    applicationName: APP_NAME,
    applicationVersion: app.getVersion(),
    iconPath: getAppIconPath()
  });
  store = new ArchiveStore(app.getPath("userData"));
  nativeTheme.themeSource = store.getPreferences().theme;
  registerArchiveFileProtocol();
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
