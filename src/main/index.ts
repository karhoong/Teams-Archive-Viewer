import { app, BrowserWindow, dialog, ipcMain, Menu, nativeImage, protocol, shell } from "electron";
import fs from "node:fs";
import path from "node:path";
import { ArchiveStore } from "./archiveStore";
import { GraphExtractor } from "./graphExtractor";
import type { ExtractionOptions } from "../shared/types";
import type { MenuItemConstructorOptions } from "electron";

let mainWindow: BrowserWindow | null = null;
let store: ArchiveStore;

const APP_NAME = "Teams Archive Viewer";
const APP_ID = "com.personal-lab.teams-archive-viewer";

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

function createWindow(): void {
  const appIconPath = getAppIconPath();
  const appIcon = nativeImage.createFromPath(appIconPath);

  mainWindow = new BrowserWindow({
    width: 1320,
    height: 860,
    minWidth: 980,
    minHeight: 640,
    backgroundColor: "#f5f5f7",
    title: APP_NAME,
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
    conversations: store.listConversations()
  }));

  ipcMain.handle("archive:getMessages", (_event, conversationId: string, filters = {}) => store.getMessages(conversationId, filters));
  ipcMain.handle("archive:getMessagePage", (_event, conversationId: string, request = {}) => store.getMessagePage(conversationId, request));
  ipcMain.handle("archive:getConversationSenders", (_event, conversationId: string) => store.getConversationSenders(conversationId));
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
  installAppMenu();
  app.setAboutPanelOptions({
    applicationName: APP_NAME,
    applicationVersion: app.getVersion(),
    iconPath: getAppIconPath()
  });
  store = new ArchiveStore(app.getPath("userData"));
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
