import DOMPurify from "dompurify";
import {
  Archive,
  CalendarDays,
  Download,
  FileJson,
  FileText,
  Filter,
  HardDrive,
  Import,
  Link,
  Loader2,
  MessageSquare,
  Paperclip,
  RotateCcw,
  Search,
  ShieldCheck,
  Sparkles,
  Users,
  X,
  ZoomIn,
  ZoomOut
} from "lucide-react";
import { useEffect, useState } from "react";
import type { MouseEvent, ReactElement } from "react";
import type {
  ArchiveMessage,
  AppSnapshot,
  ConversationSummary,
  ExtractionOptions,
  ExtractionProgress,
  MessageFilters,
  SearchResult
} from "../shared/types";

const defaultExtraction: ExtractionOptions = {
  clientId: "7f586887-37d3-4d1f-89cf-153c7d1bbe54",
  tenantId: "organizations",
  scopes: "Chat.Read User.ReadBasic.All offline_access",
  includeInlineImages: true
};

const messagePageSize = 80;

type ActiveView = "chats" | "search" | "storage";
type ImageViewerState = { source: string; name: string };

export default function App(): ReactElement {
  const [snapshot, setSnapshot] = useState<AppSnapshot | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [activeView, setActiveView] = useState<ActiveView>("chats");
  const [messages, setMessages] = useState<ArchiveMessage[]>([]);
  const [messageCursor, setMessageCursor] = useState<string | null>(null);
  const [hasOlderMessages, setHasOlderMessages] = useState(false);
  const [messageTotal, setMessageTotal] = useState(0);
  const [loadingMessages, setLoadingMessages] = useState(false);
  const [query, setQuery] = useState("");
  const [searchResults, setSearchResults] = useState<SearchResult[]>([]);
  const [senders, setSenders] = useState<string[]>([]);
  const [filters, setFilters] = useState<MessageFilters>({});
  const [progress, setProgress] = useState<ExtractionProgress | null>(null);
  const [extracting, setExtracting] = useState(false);
  const [showExtract, setShowExtract] = useState(false);
  const [extractionOptions, setExtractionOptions] = useState(defaultExtraction);
  const [notice, setNotice] = useState<string | null>(null);
  const [imageViewer, setImageViewer] = useState<ImageViewerState | null>(null);

  async function refresh(preferredConversationId = selectedId): Promise<void> {
    const next = await window.teamsArchive.getSnapshot();
    setSnapshot(next);
    const preferredExists = next.conversations.some((conversation) => conversation.id === preferredConversationId);
    setSelectedId(preferredExists ? preferredConversationId : next.conversations[0]?.id ?? null);
  }

  useEffect(() => {
    refresh();
    return window.teamsArchive.onExtractionProgress(setProgress);
  }, []);

  useEffect(() => {
    if (!selectedId) {
      setMessages([]);
      setMessageCursor(null);
      setHasOlderMessages(false);
      setMessageTotal(0);
      setSenders([]);
      return;
    }
    let cancelled = false;
    setLoadingMessages(true);
    window.teamsArchive.getMessagePage(selectedId, { filters, limit: messagePageSize }).then((page) => {
      if (cancelled) return;
      setMessages(page.messages);
      setMessageCursor(page.nextCursor);
      setHasOlderMessages(page.hasMore);
      setMessageTotal(page.total);
    }).finally(() => {
      if (!cancelled) setLoadingMessages(false);
    });

    window.teamsArchive.getConversationSenders(selectedId).then((nextSenders) => {
      if (!cancelled) setSenders(nextSenders);
    });

    return () => { cancelled = true; };
  }, [selectedId, filters]);

  useEffect(() => {
    const handle = window.setTimeout(() => {
      if (query.trim()) window.teamsArchive.search(query.trim()).then(setSearchResults);
      else setSearchResults([]);
    }, 180);
    return () => window.clearTimeout(handle);
  }, [query]);

  const conversations = snapshot?.conversations ?? [];
  const selected = conversations.find((conversation) => conversation.id === selectedId) ?? null;
  const hasData = (snapshot?.stats.messages ?? 0) > 0;
  const loadedMessageCount = messages.length;

  async function loadOlderMessages(): Promise<void> {
    if (!selectedId || !messageCursor || loadingMessages) return;
    setLoadingMessages(true);
    try {
      const page = await window.teamsArchive.getMessagePage(selectedId, { filters, limit: messagePageSize, before: messageCursor });
      setMessages((current) => [...page.messages, ...current]);
      setMessageCursor(page.nextCursor);
      setHasOlderMessages(page.hasMore);
      setMessageTotal(page.total);
    } finally {
      setLoadingMessages(false);
    }
  }

  async function runImport(kind: "jsonl" | "html"): Promise<void> {
    const result = kind === "jsonl" ? await window.teamsArchive.importJsonlDirectory() : await window.teamsArchive.importHtmlDirectory();
    if (result) {
      setNotice(`Imported ${result.messages} messages from ${result.conversations} conversations.`);
      await refresh();
    }
  }

  async function runSeed(): Promise<void> {
    const result = await window.teamsArchive.seedDemoData();
    setNotice(`Loaded demo archive with ${result.messages} messages.`);
    await refresh();
  }

  async function resetArchive(): Promise<void> {
    const confirmed = window.confirm("Clear all indexed chats and local backups? This cannot be undone.");
    if (!confirmed) return;
    await window.teamsArchive.resetArchive();
    setSelectedId(null);
    setMessages([]);
    setSenders([]);
    setMessageCursor(null);
    setHasOlderMessages(false);
    setMessageTotal(0);
    setQuery("");
    setSearchResults([]);
    setFilters({});
    setProgress(null);
    setActiveView("chats");
    await refresh(null);
    setNotice("Archive reset. Ready for a new extraction or import.");
  }

  async function startExtraction(): Promise<void> {
    setExtracting(true);
    setProgress({ phase: "auth", message: "Preparing Microsoft sign-in..." });
    try {
      const result = await window.teamsArchive.startExtraction(extractionOptions);
      setNotice(`Extraction complete: ${result.messages} messages imported.`);
      setShowExtract(false);
      await refresh();
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    } finally {
      setExtracting(false);
    }
  }

  async function saveImage(source: string, name: string): Promise<void> {
    try {
      const result = await window.teamsArchive.saveImage(source, name);
      if (result.saved) setNotice(`Saved image to ${result.path}`);
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    }
  }

  return (
    <div className="app-shell">
      <nav className="rail">
        <div className="rail-mark"><Archive size={23} /></div>
        <button className={`rail-button ${activeView === "chats" ? "active" : ""}`} onClick={() => setActiveView("chats")} title="Chats"><MessageSquare size={21} /></button>
        <button className={`rail-button ${activeView === "search" ? "active" : ""}`} onClick={() => setActiveView("search")} title="Search"><Search size={21} /></button>
        <button className={`rail-button ${activeView === "storage" ? "active" : ""}`} onClick={() => setActiveView("storage")} title="Storage"><HardDrive size={21} /></button>
      </nav>

      <aside className="sidebar">
        <div className="sidebar-header">
          <div>
            <p className="eyebrow">Read-only backup</p>
            <h1>{activeView === "search" ? "Search" : activeView === "storage" ? "Storage" : "Chats"}</h1>
            {activeView === "chats" && <span className="sidebar-subtitle">{conversations.length} chats · {snapshot?.stats.messages ?? 0} messages</span>}
          </div>
          <button className="icon-button" onClick={() => setShowExtract(true)} title="Extract from Microsoft">
            <Download size={18} />
          </button>
        </div>

        {activeView === "storage" ? (
          <StoragePanel
            snapshot={snapshot}
            onExtract={() => setShowExtract(true)}
            onJsonl={() => runImport("jsonl")}
            onHtml={() => runImport("html")}
            onDemo={runSeed}
            onReset={resetArchive}
          />
        ) : (
          <>
            <div className="search-box">
              <Search size={17} />
              <input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Search archive" />
            </div>

            {activeView === "search" ? (
              <SearchPanel
                query={query}
                searchResults={searchResults}
                onSelect={(conversationId) => {
                  setSelectedId(conversationId);
                  setActiveView("chats");
                }}
              />
            ) : (
              <ConversationList conversations={conversations} selectedId={selectedId} onSelect={setSelectedId} />
            )}

            <div className="storage-card">
              <ShieldCheck size={18} />
              <span>{snapshot?.stats.messages ?? 0} messages stored locally</span>
            </div>
          </>
        )}
      </aside>

      <main className="content">
        {!hasData ? (
          <EmptyState onExtract={() => setShowExtract(true)} onJsonl={() => runImport("jsonl")} onHtml={() => runImport("html")} onDemo={runSeed} />
        ) : (
          <>
            <header className="chat-header">
              <div className="chat-title-block">
                <div className="large-avatar">{initials(selected?.title ?? "Archive")}</div>
                <div>
                  <h2>{selected?.title ?? "Select a chat"}</h2>
                  <p><Users size={15} /> {selected ? conversationTypeLabel(selected.type) : "Archive"} · {selected?.participantCount ?? 0} participants · {selected?.messageCount ?? 0} messages</p>
                </div>
              </div>
              <div className="header-actions">
                <button onClick={() => runImport("jsonl")}><FileJson size={16} /> Import JSONL</button>
                <button onClick={() => runImport("html")}><FileText size={16} /> Import HTML</button>
              </div>
            </header>

            <section className="filters">
              <label>
                <Filter size={15} />
                <select value={filters.sender ?? ""} onChange={(event) => setFilters({ ...filters, sender: event.target.value || undefined })}>
                  <option value="">All senders</option>
                  {senders.map((sender) => <option key={sender} value={sender}>{sender}</option>)}
                </select>
              </label>
              <label><CalendarDays size={15} /><input type="date" onChange={(event) => setFilters({ ...filters, dateFrom: event.target.value || undefined })} /></label>
              <label><CalendarDays size={15} /><input type="date" onChange={(event) => setFilters({ ...filters, dateTo: event.target.value || undefined })} /></label>
              <label className="check"><input type="checkbox" onChange={(event) => setFilters({ ...filters, hasAttachments: event.target.checked || undefined })} /> Attachments</label>
              <label className="check"><input type="checkbox" onChange={(event) => setFilters({ ...filters, showEdited: event.target.checked || undefined })} /> Edited</label>
              <label className="check"><input type="checkbox" onChange={(event) => setFilters({ ...filters, showDeleted: event.target.checked || undefined })} /> Deleted</label>
            </section>

            <MessageTimeline
              messages={messages}
              hasOlderMessages={hasOlderMessages}
              loadingMessages={loadingMessages}
              loadedCount={loadedMessageCount}
              totalCount={messageTotal}
              onLoadOlder={loadOlderMessages}
              onOpenExternal={(url) => window.teamsArchive.openExternal(url)}
              onOpenImage={setImageViewer}
            />

            <footer className="composer-readonly">
              <span>Archive is read-only</span>
              <p>Messages and attachments are preserved for viewing. Sending is disabled.</p>
            </footer>
          </>
        )}
      </main>

      {showExtract && (
        <ExtractionPanel
          options={extractionOptions}
          setOptions={setExtractionOptions}
          progress={progress}
          extracting={extracting}
          onClose={() => setShowExtract(false)}
          onStart={startExtraction}
        />
      )}

      {imageViewer && (
        <ImageViewer
          image={imageViewer}
          onClose={() => setImageViewer(null)}
          onSave={() => saveImage(imageViewer.source, imageViewer.name)}
        />
      )}

      {notice && <button className="toast" onClick={() => setNotice(null)}>{notice}</button>}
    </div>
  );
}

function SearchPanel(props: { query: string; searchResults: SearchResult[]; onSelect(conversationId: string): void }): ReactElement {
  if (!props.query.trim()) {
    return (
      <div className="sidebar-body">
        <p className="empty-list">Type in the search box to find messages, senders, chat names, and attachments.</p>
      </div>
    );
  }

  return (
    <div className="sidebar-body">
      <div className="search-results expanded">
        <p className="section-label">{props.searchResults.length} results</p>
        {props.searchResults.map((result) => (
          <button key={`${result.conversationId}:${result.messageId}`} onClick={() => props.onSelect(result.conversationId)}>
            <span>{result.conversationTitle}</span>
            <small>{result.senderName} · {formatShortDate(result.createdAt)}</small>
            <small dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(result.snippet) }} />
          </button>
        ))}
        {props.searchResults.length === 0 && <p className="empty-list compact">No matches found.</p>}
      </div>
    </div>
  );
}

function ConversationList(props: { conversations: ConversationSummary[]; selectedId: string | null; onSelect(conversationId: string): void }): ReactElement {
  return (
    <div className="conversation-list">
      {props.conversations.map((conversation) => (
        <button
          key={conversation.id}
          className={`conversation-card ${conversation.id === props.selectedId ? "selected" : ""}`}
          onClick={() => props.onSelect(conversation.id)}
        >
          <div className="avatar-stack">{initials(conversation.title)}</div>
          <div className="conversation-copy">
            <div className="conversation-title-row">
              <strong>{conversation.title}</strong>
              <time>{formatShortDate(conversation.lastMessageAt)}</time>
            </div>
            <div className="conversation-meta-row">
              <small>{conversationTypeLabel(conversation.type)}</small>
              <small>{conversation.messageCount} messages</small>
            </div>
            <span>{conversation.lastMessagePreview || `${conversation.messageCount} archived messages`}</span>
          </div>
        </button>
      ))}
      {props.conversations.length === 0 && <p className="empty-list">No chats loaded yet.</p>}
    </div>
  );
}

function StoragePanel(props: {
  snapshot: AppSnapshot | null;
  onExtract(): void;
  onJsonl(): void;
  onHtml(): void;
  onDemo(): void;
  onReset(): void;
}): ReactElement {
  const stats = props.snapshot?.stats;
  return (
    <div className="storage-panel">
      <div className="storage-stat">
        <ShieldCheck size={18} />
        <div>
          <strong>{stats?.messages ?? 0}</strong>
          <span>messages stored locally</span>
        </div>
      </div>
      <div className="storage-stat">
        <Users size={18} />
        <div>
          <strong>{stats?.conversations ?? 0}</strong>
          <span>conversations indexed</span>
        </div>
      </div>
      <div className="storage-stat">
        <Paperclip size={18} />
        <div>
          <strong>{stats?.attachments ?? 0}</strong>
          <span>attachments referenced</span>
        </div>
      </div>

      <div className="storage-paths">
        <p className="section-label">Local storage</p>
        <span>{stats?.backupRoot ?? "Backup folder not created yet"}</span>
        <span>{stats?.databasePath ?? "Database not created yet"}</span>
      </div>

      <div className="sidebar-actions">
        <button className="primary" onClick={props.onExtract}><Download size={17} /> Extract from Microsoft</button>
        <button onClick={props.onJsonl}><FileJson size={17} /> Import JSONL</button>
        <button onClick={props.onHtml}><FileText size={17} /> Import HTML</button>
        <button onClick={props.onDemo}><Sparkles size={17} /> Load Demo</button>
        <button className="danger" onClick={props.onReset}><RotateCcw size={17} /> Reset Archive</button>
      </div>
    </div>
  );
}

function EmptyState(props: { onExtract: () => void; onJsonl: () => void; onHtml: () => void; onDemo: () => void }): ReactElement {
  return (
    <section className="empty-state">
      <div className="empty-icon"><Sparkles size={32} /></div>
      <p className="eyebrow">No archive loaded</p>
      <h2>Start with a Teams backup or import an existing export.</h2>
      <p className="empty-copy">Everything stays on this machine. The viewer is read-only and keeps raw data beside a searchable local index.</p>
      <div className="empty-actions">
        <button className="primary" onClick={props.onExtract}><Download size={18} /> Extract from Microsoft Teams</button>
        <button onClick={props.onJsonl}><Import size={18} /> Import JSONL Backup</button>
        <button onClick={props.onHtml}><FileText size={18} /> Import HTML Export</button>
        <button onClick={props.onDemo}><Sparkles size={18} /> Load Demo Data</button>
      </div>
    </section>
  );
}

function MessageTimeline(props: {
  messages: ArchiveMessage[];
  hasOlderMessages: boolean;
  loadingMessages: boolean;
  loadedCount: number;
  totalCount: number;
  onLoadOlder(): void;
  onOpenExternal(url: string): void;
  onOpenImage(image: ImageViewerState): void;
}): ReactElement {
  let lastDay = "";
  function handleMessageContentClick(event: MouseEvent<HTMLDivElement>): void {
    const image = (event.target as HTMLElement).closest("img");
    if (!image) return;
    const source = image.getAttribute("src");
    if (!source) return;
    const name = image.getAttribute("title") || image.getAttribute("alt") || "image";
    props.onOpenImage({ source, name });
  }

  return (
    <section className="timeline">
      <div className="timeline-pager">
        {props.hasOlderMessages ? (
          <button onClick={props.onLoadOlder} disabled={props.loadingMessages}>
            {props.loadingMessages ? "Loading..." : `Load older messages (${props.loadedCount} of ${props.totalCount})`}
          </button>
        ) : (
          <span>{props.totalCount === 0 ? "No messages match these filters" : `Showing ${props.loadedCount} of ${props.totalCount} messages`}</span>
        )}
      </div>
      {props.messages.map((message) => {
        const day = formatDay(message.createdAt);
        const showDay = day !== lastDay;
        lastDay = day;
        return (
          <div key={`${message.conversationId}:${message.id}`}>
            {showDay && <div className="date-separator"><span>{day}</span></div>}
            <article className={`message ${message.importance === "high" || message.importance === "urgent" ? "important" : ""} ${message.deletedAt ? "deleted" : ""}`}>
              <div className="message-avatar">{initials(message.senderName)}</div>
              <div className="message-body">
                <div className="message-meta">
                  <strong>{message.senderName}</strong>
                  <time>{formatTime(message.createdAt)}</time>
                  {message.editedAt && <span>Edited</span>}
                  {message.deletedAt && <span>Deleted</span>}
                  {message.importance && message.importance !== "normal" && <em>{message.importance}</em>}
                </div>
                <div
                  className="message-content"
                  onClick={handleMessageContentClick}
                  dangerouslySetInnerHTML={{ __html: sanitizeMessageHtml(message.deletedAt ? "<i>Message deleted</i>" : message.bodyHtml || message.bodyText) }}
                />
                {message.attachments.length > 0 && (
                  <div className="attachments">
                    {message.attachments.map((attachment) => (
                      <button
                        key={attachment.id}
                        onClick={() => {
                          if (!attachment.url) return;
                          if (isImageAttachment(attachment)) props.onOpenImage({ source: attachment.url, name: attachment.name });
                          else props.onOpenExternal(attachment.url);
                        }}
                      >
                        <Paperclip size={15} />
                        {attachment.name}
                        {attachment.url && <Link size={13} />}
                      </button>
                    ))}
                  </div>
                )}
              </div>
            </article>
          </div>
        );
      })}
    </section>
  );
}

function ImageViewer(props: { image: ImageViewerState; onClose(): void; onSave(): void }): ReactElement {
  const [zoom, setZoom] = useState(1);

  useEffect(() => {
    setZoom(1);
  }, [props.image.source]);

  useEffect(() => {
    function handleKeyDown(event: KeyboardEvent): void {
      if (event.key === "Escape") props.onClose();
      if ((event.metaKey || event.ctrlKey) && event.key === "=") {
        event.preventDefault();
        setZoom((value) => Math.min(4, value + 0.25));
      }
      if ((event.metaKey || event.ctrlKey) && event.key === "-") {
        event.preventDefault();
        setZoom((value) => Math.max(0.25, value - 0.25));
      }
    }
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [props.onClose]);

  return (
    <div className="modal-backdrop image-viewer-backdrop" onMouseDown={props.onClose}>
      <section className="image-viewer" onMouseDown={(event) => event.stopPropagation()}>
        <header>
          <strong>{props.image.name}</strong>
          <div className="image-viewer-actions">
            <button className="icon-button" onClick={() => setZoom((value) => Math.max(0.25, value - 0.25))} title="Zoom out"><ZoomOut size={17} /></button>
            <button onClick={() => setZoom(1)} title="Reset zoom">{Math.round(zoom * 100)}%</button>
            <button className="icon-button" onClick={() => setZoom((value) => Math.min(4, value + 0.25))} title="Zoom in"><ZoomIn size={17} /></button>
            <button onClick={props.onSave} title="Save image"><Download size={16} /> Download</button>
            <button className="icon-button" onClick={props.onClose} title="Close"><X size={18} /></button>
          </div>
        </header>
        <div className="image-viewer-stage">
          <img src={props.image.source} alt={props.image.name} style={{ width: `${zoom * 100}%` }} />
        </div>
      </section>
    </div>
  );
}

function ExtractionPanel(props: {
  options: ExtractionOptions;
  setOptions(options: ExtractionOptions): void;
  progress: ExtractionProgress | null;
  extracting: boolean;
  onClose(): void;
  onStart(): void;
}): ReactElement {
  return (
    <div className="modal-backdrop">
      <section className="extract-panel">
        <header>
          <div>
            <p className="eyebrow">Microsoft Graph</p>
            <h2>Extract chats</h2>
          </div>
          <button className="icon-button" onClick={props.onClose}>x</button>
        </header>
        <label>Client ID<input value={props.options.clientId} onChange={(event) => props.setOptions({ ...props.options, clientId: event.target.value })} /></label>
        <label>Tenant<input value={props.options.tenantId} onChange={(event) => props.setOptions({ ...props.options, tenantId: event.target.value })} /></label>
        <label>Scopes<input value={props.options.scopes} onChange={(event) => props.setOptions({ ...props.options, scopes: event.target.value })} /></label>
        {props.progress?.deviceCode && (
          <div className="device-code">
            <strong>{props.progress.deviceCode.userCode}</strong>
            <span>{props.progress.deviceCode.verificationUri}</span>
            <p>{props.progress.deviceCode.message}</p>
          </div>
        )}
        {props.progress && (
          <div className="progress-card">
            <span>{props.progress.phase}</span>
            <p>{props.progress.message}</p>
            {props.progress.total && <progress value={props.progress.current ?? 0} max={props.progress.total} />}
          </div>
        )}
        <button className="primary wide" disabled={props.extracting} onClick={props.onStart}>
          {props.extracting ? <Loader2 className="spin" size={18} /> : <Download size={18} />}
          Start extraction
        </button>
      </section>
    </div>
  );
}

function initials(value: string): string {
  return value.split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part[0]?.toUpperCase()).join("") || "A";
}

function isImageAttachment(attachment: ArchiveMessage["attachments"][number]): boolean {
  if (attachment.contentType?.toLowerCase().startsWith("image/")) return true;
  return /\.(avif|bmp|gif|jpe?g|png|svg|webp)$/i.test(attachment.name);
}

function sanitizeMessageHtml(value: string): string {
  const sanitized = DOMPurify.sanitize(value, {
    ALLOWED_URI_REGEXP: /^(?:(?:https?|mailto|tel|file|data|blob|archive-file):|[^a-z]|[a-z+.-]+(?:[^a-z+.-:]|$))/i
  });
  const document = new DOMParser().parseFromString(`<div>${sanitized}</div>`, "text/html");
  for (const image of Array.from(document.querySelectorAll("img"))) {
    const src = image.getAttribute("src") ?? "";
    if (!/^(data:|blob:|file:|archive-file:)/i.test(src)) image.remove();
    else image.removeAttribute("crossorigin");
  }
  return document.body.firstElementChild?.innerHTML ?? "";
}

function conversationTypeLabel(value: ConversationSummary["type"]): string {
  if (value === "oneOnOne") return "Direct chat";
  if (value === "group") return "Group chat";
  if (value === "meeting") return "Meeting chat";
  return "Chat";
}

function formatShortDate(value: string | null): string {
  if (!value) return "";
  return new Intl.DateTimeFormat(undefined, { month: "short", day: "numeric" }).format(new Date(value));
}

function formatDay(value: string | null): string {
  if (!value) return "Undated";
  return new Intl.DateTimeFormat(undefined, { weekday: "long", month: "long", day: "numeric", year: "numeric" }).format(new Date(value));
}

function formatTime(value: string | null): string {
  if (!value) return "";
  return new Intl.DateTimeFormat(undefined, { hour: "numeric", minute: "2-digit" }).format(new Date(value));
}
