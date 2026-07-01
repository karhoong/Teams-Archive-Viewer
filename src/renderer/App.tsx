import DOMPurify from "dompurify";
import {
  Archive,
  ArrowDown,
  ArrowUp,
  CalendarDays,
  Download,
  FileWarning,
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
import { useEffect, useRef, useState } from "react";
import type { MouseEvent, ReactElement } from "react";
import type {
  ArchiveMessage,
  AppSnapshot,
  AttachmentRecord,
  ConversationSummary,
  CurrentUser,
  ExtractionOptions,
  ExtractionProgress,
  ImportProgress,
  MessageFilters,
  ParticipantRecord,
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
type ChatTab = "chat" | "shared";
type ImageViewerState = { source: string; name: string };

export default function App(): ReactElement {
  const [snapshot, setSnapshot] = useState<AppSnapshot | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [activeView, setActiveView] = useState<ActiveView>("chats");
  const [chatTab, setChatTab] = useState<ChatTab>("chat");
  const [showChatSearch, setShowChatSearch] = useState(false);
  const [messages, setMessages] = useState<ArchiveMessage[]>([]);
  const [sharedAttachments, setSharedAttachments] = useState<AttachmentRecord[]>([]);
  const [messageCursor, setMessageCursor] = useState<string | null>(null);
  const [hasOlderMessages, setHasOlderMessages] = useState(false);
  const [messageTotal, setMessageTotal] = useState(0);
  const [loadingMessages, setLoadingMessages] = useState(false);
  const [query, setQuery] = useState("");
  const [chatFindQuery, setChatFindQuery] = useState("");
  const [chatFindCommittedQuery, setChatFindCommittedQuery] = useState("");
  const [chatFindMatches, setChatFindMatches] = useState<string[]>([]);
  const [chatFindLoading, setChatFindLoading] = useState(false);
  const [activeFindIndex, setActiveFindIndex] = useState(0);
  const [focusedMessageId, setFocusedMessageId] = useState<string | null>(null);
  const [searchResults, setSearchResults] = useState<SearchResult[]>([]);
  const [senders, setSenders] = useState<string[]>([]);
  const [filters, setFilters] = useState<MessageFilters>({});
  const [progress, setProgress] = useState<ExtractionProgress | null>(null);
  const [importProgress, setImportProgress] = useState<ImportProgress | null>(null);
  const [importing, setImporting] = useState(false);
  const [extracting, setExtracting] = useState(false);
  const [showExtract, setShowExtract] = useState(false);
  const [showParticipants, setShowParticipants] = useState(false);
  const [showCurrentUser, setShowCurrentUser] = useState(false);
  const [extractionOptions, setExtractionOptions] = useState(defaultExtraction);
  const [notice, setNotice] = useState<string | null>(null);
  const [imageViewer, setImageViewer] = useState<ImageViewerState | null>(null);
  const [participants, setParticipants] = useState<ParticipantRecord[]>([]);
  const findRequestRef = useRef(0);

  async function refresh(preferredConversationId = selectedId): Promise<void> {
    const next = await window.teamsArchive.getSnapshot();
    setSnapshot(next);
    const preferredExists = next.conversations.some((conversation) => conversation.id === preferredConversationId);
    setSelectedId(preferredExists ? preferredConversationId : next.conversations[0]?.id ?? null);
  }

  useEffect(() => {
    refresh();
    const removeExtraction = window.teamsArchive.onExtractionProgress(setProgress);
    const removeImport = window.teamsArchive.onImportProgress(setImportProgress);
    return () => {
      removeExtraction();
      removeImport();
    };
  }, []);

  useEffect(() => {
    if (!selectedId) {
      setMessages([]);
      setMessageCursor(null);
      setHasOlderMessages(false);
      setMessageTotal(0);
      setSharedAttachments([]);
      setSenders([]);
      setParticipants([]);
      resetChatFind();
      return;
    }
    let cancelled = false;
    setLoadingMessages(true);
    window.teamsArchive.getMessagePage(selectedId, { filters, limit: messagePageSize, aroundMessageId: focusedMessageId }).then((page) => {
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
    window.teamsArchive.getConversationParticipants(selectedId).then((nextParticipants) => {
      if (!cancelled) setParticipants(nextParticipants);
    });
    window.teamsArchive.getConversationAttachments(selectedId).then((nextAttachments) => {
      if (!cancelled) setSharedAttachments(nextAttachments);
    });

    return () => { cancelled = true; };
  }, [selectedId, filters, focusedMessageId]);

  useEffect(() => {
    const handle = window.setTimeout(() => {
      if (query.trim()) window.teamsArchive.search(query.trim()).then(setSearchResults);
      else setSearchResults([]);
    }, 180);
    return () => window.clearTimeout(handle);
  }, [query]);

  const conversations = snapshot?.conversations ?? [];
  const selected = conversations.find((conversation) => conversation.id === selectedId) ?? null;
  const currentUser = snapshot?.currentUser ?? null;
  const hasData = (snapshot?.stats.messages ?? 0) > 0;
  const loadedMessageCount = messages.length;
  const chatFindDirty = chatFindQuery.trim() !== chatFindCommittedQuery;
  const activeFindMessageId = chatFindMatches[activeFindIndex] ?? focusedMessageId;
  const chatFindCounter = chatFindLoading
    ? "Finding..."
    : !chatFindQuery.trim()
      ? "0/0"
      : chatFindDirty
        ? "Press Enter"
        : `${chatFindMatches.length ? activeFindIndex + 1 : 0}/${chatFindMatches.length}`;

  useEffect(() => {
    if (chatFindMatches.length === 0) {
      setActiveFindIndex(0);
      return;
    }
    const focusedIndex = focusedMessageId ? chatFindMatches.indexOf(focusedMessageId) : -1;
    if (focusedIndex >= 0) {
      setActiveFindIndex(focusedIndex);
      return;
    }
    setActiveFindIndex((index) => Math.min(index, chatFindMatches.length - 1));
  }, [chatFindMatches, focusedMessageId]);

  function resetChatFind(): void {
    findRequestRef.current += 1;
    setChatFindQuery("");
    setChatFindCommittedQuery("");
    setChatFindMatches([]);
    setChatFindLoading(false);
    setActiveFindIndex(0);
  }

  async function runChatFind(): Promise<void> {
    const conversationId = selectedId;
    const needle = chatFindQuery.trim();
    if (!conversationId || !needle) {
      resetChatFind();
      setFocusedMessageId(null);
      return;
    }

    const requestId = findRequestRef.current + 1;
    findRequestRef.current = requestId;
    setChatFindLoading(true);
    try {
      const result = await window.teamsArchive.findInConversation(conversationId, needle, filters);
      if (findRequestRef.current !== requestId) return;
      setChatFindCommittedQuery(needle);
      setChatFindMatches(result.messageIds);
      setActiveFindIndex(0);
      setFocusedMessageId(result.messageIds[0] ?? null);
    } finally {
      if (findRequestRef.current === requestId) setChatFindLoading(false);
    }
  }

  function moveFindMatch(delta: number): void {
    if (chatFindMatches.length === 0 || chatFindDirty || chatFindLoading) return;
    const nextIndex = (activeFindIndex + delta + chatFindMatches.length) % chatFindMatches.length;
    setActiveFindIndex(nextIndex);
    setFocusedMessageId(chatFindMatches[nextIndex]);
  }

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
    setImporting(true);
    setImportProgress({ phase: "selecting", message: "Choose a backup folder..." });
    try {
      const result = kind === "jsonl" ? await window.teamsArchive.importJsonlDirectory() : await window.teamsArchive.importHtmlDirectory();
      if (result) {
        setNotice(`Imported ${result.messages} messages from ${result.conversations} conversations.`);
        await refresh();
      }
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    } finally {
      setImporting(false);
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
    setImportProgress(null);
    setParticipants([]);
    setActiveView("chats");
    await refresh(null);
    setNotice("Archive reset. Ready for a new extraction or import.");
  }

  async function saveCurrentUser(user: CurrentUser | null): Promise<void> {
    const saved = await window.teamsArchive.setCurrentUser(user);
    setShowCurrentUser(false);
    await refresh();
    setNotice(saved ? `Current user set to ${saved.displayName}.` : "Current user cleared.");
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

  async function openArchiveFile(source: string): Promise<void> {
    try {
      const opened = await window.teamsArchive.openArchiveFile(source);
      if (!opened) setNotice("File is not available in the local backup.");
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
              <input
                value={query}
                onFocus={() => setActiveView("search")}
                onChange={(event) => {
                  setQuery(event.target.value);
                  setActiveView("search");
                }}
                placeholder="Search archive"
              />
            </div>

            {activeView === "search" ? (
              <SearchPanel
                query={query}
                searchResults={searchResults}
                onSelect={(result) => {
                  setSelectedId(result.conversationId);
                  setFocusedMessageId(result.messageId);
                  setChatFindQuery(query.trim());
                  setChatFindCommittedQuery(query.trim());
                  setChatFindMatches([result.messageId]);
                  setChatTab("chat");
                  setActiveView("chats");
                }}
              />
            ) : (
              <ConversationList
                conversations={conversations}
                selectedId={selectedId}
                onSelect={(conversationId) => {
                  setSelectedId(conversationId);
                  setChatTab("chat");
                  setFocusedMessageId(null);
                  resetChatFind();
                }}
              />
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
              <div className="chat-profile-row">
                <button className="current-user-button" onClick={() => setShowCurrentUser(true)} title={currentUser?.displayName ?? "Set current user"}>
                  <Avatar className="current-user-avatar" name={currentUser?.displayName ?? "Me"} url={currentUser?.avatarUrl ?? null} />
                </button>
              </div>
              <div className="teams-chat-bar">
                <div className="chat-title-block">
                  <Avatar className="large-avatar" name={selected?.title ?? "Archive"} url={selected?.avatarUrl ?? null} />
                  <div className="chat-heading">
                    <button className="chat-name-button" disabled={!selected} onClick={() => setShowParticipants(true)} title="View participants">
                      <h2>{selected?.title ?? "Select a chat"}</h2>
                      <Users size={15} />
                      <span>{selected?.participantCount ?? 0}</span>
                    </button>
                    <nav className="chat-tabs" aria-label="Chat sections">
                      <button className={chatTab === "chat" ? "active" : ""} onClick={() => setChatTab("chat")}>Chat</button>
                      <button className={chatTab === "shared" ? "active" : ""} onClick={() => setChatTab("shared")}>Shared</button>
                    </nav>
                  </div>
                </div>
                <div className="chat-header-tools">
                  <button className={`chat-search-toggle ${showChatSearch ? "active" : ""}`} onClick={() => setShowChatSearch((value) => !value)} title="Find in chat">
                    <Search size={18} />
                  </button>
                </div>
              </div>
            </header>

            <div className={`chat-stage ${showChatSearch ? "with-search" : ""}`}>
              <section className="chat-primary">
                {chatTab === "chat" ? (
                  <>
                    <MessageTimeline
                      messages={messages}
                      hasOlderMessages={hasOlderMessages}
                      loadingMessages={loadingMessages}
                      loadedCount={loadedMessageCount}
                      totalCount={messageTotal}
                      currentUser={currentUser}
                      findQuery={chatFindCommittedQuery}
                      activeMessageId={activeFindMessageId}
                      onLoadOlder={loadOlderMessages}
                      onOpenFile={openArchiveFile}
                      onOpenImage={setImageViewer}
                    />

                    <footer className="composer-readonly">
                      <span>Archive is read-only</span>
                      <p>Messages and attachments are preserved for viewing. Sending is disabled.</p>
                    </footer>
                  </>
                ) : (
                  <SharedPanel
                    attachments={sharedAttachments}
                    onOpenFile={openArchiveFile}
                    onOpenImage={setImageViewer}
                  />
                )}
              </section>

              {showChatSearch && (
                <aside className="chat-search-panel">
                  <header>
                    <strong>Find in chat</strong>
                    <button className="icon-button" onClick={() => setShowChatSearch(false)} title="Close search"><X size={18} /></button>
                  </header>
                  <div className="chat-find panel-find">
                    <Search size={15} />
                    <input
                      value={chatFindQuery}
                      onChange={(event) => {
                        const nextQuery = event.target.value;
                        setChatFindQuery(nextQuery);
                        if (!nextQuery.trim()) {
                          setChatFindCommittedQuery("");
                          setChatFindMatches([]);
                          setActiveFindIndex(0);
                          setFocusedMessageId(null);
                        }
                      }}
                      onBlur={() => {
                        if (chatFindQuery.trim() && chatFindQuery.trim() !== chatFindCommittedQuery) void runChatFind();
                      }}
                      onKeyDown={(event) => {
                        if (event.key !== "Enter") return;
                        event.preventDefault();
                        void runChatFind();
                      }}
                      placeholder="Enter a search keyword..."
                    />
                    <span>{chatFindCounter}</span>
                    <button disabled={chatFindMatches.length === 0 || chatFindDirty || chatFindLoading} onClick={() => moveFindMatch(-1)} title="Previous match"><ArrowUp size={15} /></button>
                    <button disabled={chatFindMatches.length === 0 || chatFindDirty || chatFindLoading} onClick={() => moveFindMatch(1)} title="Next match"><ArrowDown size={15} /></button>
                  </div>
                  <div className="search-filter-grid">
                    <label>
                      <Filter size={15} />
                      <select value={filters.sender ?? ""} onChange={(event) => setFilters({ ...filters, sender: event.target.value || undefined })}>
                        <option value="">All senders</option>
                        {senders.map((sender) => <option key={sender} value={sender}>{sender}</option>)}
                      </select>
                    </label>
                    <label><CalendarDays size={15} /><input type="date" value={filters.dateFrom ?? ""} onChange={(event) => setFilters({ ...filters, dateFrom: event.target.value || undefined })} /></label>
                    <label><CalendarDays size={15} /><input type="date" value={filters.dateTo ?? ""} onChange={(event) => setFilters({ ...filters, dateTo: event.target.value || undefined })} /></label>
                    <label className="check"><input type="checkbox" checked={Boolean(filters.hasAttachments)} onChange={(event) => setFilters({ ...filters, hasAttachments: event.target.checked || undefined })} /> Attachments</label>
                    <button className="clear-filters" onClick={() => setFilters({})}>Clear filters</button>
                  </div>
                </aside>
              )}
            </div>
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

      {showParticipants && selected && (
        <ParticipantsModal
          conversation={selected}
          participants={participants}
          onClose={() => setShowParticipants(false)}
          onSetCurrentUser={(participant) => {
            setShowParticipants(false);
            saveCurrentUser({
              userId: participant.userId,
              displayName: participant.displayName,
              email: participant.email,
              avatarUrl: participant.avatarUrl
            });
          }}
        />
      )}

      {showCurrentUser && (
        <CurrentUserModal
          currentUser={currentUser}
          participants={participants}
          onClose={() => setShowCurrentUser(false)}
          onSave={saveCurrentUser}
        />
      )}

      {importing && importProgress && <ImportProgressPanel progress={importProgress} />}

      {notice && <button className="toast" onClick={() => setNotice(null)}>{notice}</button>}
    </div>
  );
}

function SearchPanel(props: { query: string; searchResults: SearchResult[]; onSelect(result: SearchResult): void }): ReactElement {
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
          <button key={`${result.conversationId}:${result.messageId}`} onClick={() => props.onSelect(result)}>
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
          <Avatar className="avatar-stack" name={conversation.title} url={conversation.avatarUrl} />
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

function ImportProgressPanel(props: { progress: ImportProgress }): ReactElement {
  return (
    <div className="import-progress">
      <div>
        <strong>{props.progress.message}</strong>
        {typeof props.progress.current === "number" && typeof props.progress.total === "number" && (
          <span>{props.progress.current.toLocaleString()} / {props.progress.total.toLocaleString()}</span>
        )}
      </div>
      {props.progress.total ? <progress value={props.progress.current ?? 0} max={props.progress.total} /> : <Loader2 className="spin" size={18} />}
    </div>
  );
}

function ParticipantsModal(props: {
  conversation: ConversationSummary;
  participants: ParticipantRecord[];
  onClose(): void;
  onSetCurrentUser(participant: ParticipantRecord): void;
}): ReactElement {
  return (
    <div className="modal-backdrop">
      <section className="participants-panel">
        <header>
          <div>
            <p className="eyebrow">Participants</p>
            <h2>{props.conversation.title}</h2>
          </div>
          <button className="icon-button" onClick={props.onClose} title="Close"><X size={18} /></button>
        </header>
        <div className="participant-list">
          {props.participants.map((participant) => (
            <button key={participant.id} onClick={() => props.onSetCurrentUser(participant)}>
              <Avatar className="participant-avatar" name={participant.displayName} url={participant.avatarUrl} />
              <span>
                <strong>{participant.displayName}</strong>
                <small>{participant.email ?? participant.userId ?? "No email captured"}</small>
              </span>
            </button>
          ))}
          {props.participants.length === 0 && <p className="empty-list">No participants captured for this chat.</p>}
        </div>
      </section>
    </div>
  );
}

function CurrentUserModal(props: {
  currentUser: CurrentUser | null;
  participants: ParticipantRecord[];
  onClose(): void;
  onSave(user: CurrentUser | null): void;
}): ReactElement {
  const [displayName, setDisplayName] = useState(props.currentUser?.displayName ?? "");
  const [email, setEmail] = useState(props.currentUser?.email ?? "");
  const [userId, setUserId] = useState(props.currentUser?.userId ?? "");
  const [avatarUrl, setAvatarUrl] = useState(props.currentUser?.avatarUrl ?? "");

  function applyParticipant(value: string): void {
    const participant = props.participants.find((item) => String(item.id) === value);
    if (!participant) return;
    setDisplayName(participant.displayName);
    setEmail(participant.email ?? "");
    setUserId(participant.userId ?? "");
    setAvatarUrl(participant.avatarUrl ?? "");
  }

  return (
    <div className="modal-backdrop">
      <section className="current-user-panel">
        <header>
          <div>
            <p className="eyebrow">Current User</p>
            <h2>Message identity</h2>
          </div>
          <button className="icon-button" onClick={props.onClose} title="Close"><X size={18} /></button>
        </header>
        <label>
          Pick from this chat
          <select defaultValue="" onChange={(event) => applyParticipant(event.target.value)}>
            <option value="">Choose participant</option>
            {props.participants.map((participant) => <option key={participant.id} value={participant.id}>{participant.displayName}</option>)}
          </select>
        </label>
        <label>Display name<input value={displayName} onChange={(event) => setDisplayName(event.target.value)} /></label>
        <label>Email<input value={email} onChange={(event) => setEmail(event.target.value)} /></label>
        <label>User ID<input value={userId} onChange={(event) => setUserId(event.target.value)} /></label>
        <div className="modal-actions">
          <button onClick={() => props.onSave(null)}>Clear</button>
          <button className="primary" onClick={() => props.onSave({ displayName, email: email || null, userId: userId || null, avatarUrl: avatarUrl || null })} disabled={!displayName.trim()}>Save</button>
        </div>
      </section>
    </div>
  );
}

function MessageTimeline(props: {
  messages: ArchiveMessage[];
  hasOlderMessages: boolean;
  loadingMessages: boolean;
  loadedCount: number;
  totalCount: number;
  currentUser: CurrentUser | null;
  findQuery: string;
  activeMessageId: string | null;
  onLoadOlder(): void;
  onOpenFile(source: string): void;
  onOpenImage(image: ImageViewerState): void;
}): ReactElement {
  let lastDay = "";
  useEffect(() => {
    if (!props.activeMessageId) return;
    const element = document.getElementById(messageDomId(props.activeMessageId));
    element?.scrollIntoView({ block: "center", behavior: "smooth" });
  }, [props.activeMessageId, props.messages]);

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
        const ownMessage = isOwnMessage(message, props.currentUser);
        lastDay = day;
        return (
          <div key={`${message.conversationId}:${message.id}`} id={messageDomId(message.id)}>
            {showDay && <div className="date-separator"><span>{day}</span></div>}
            <article className={`message ${message.id === props.activeMessageId ? "active-find" : ""} ${ownMessage ? "own" : ""} ${message.importance === "high" || message.importance === "urgent" ? "important" : ""} ${message.deletedAt ? "deleted" : ""}`}>
              <Avatar className="message-avatar" name={message.senderName} url={message.senderAvatarUrl} />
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
                  dangerouslySetInnerHTML={{ __html: highlightMessageHtml(sanitizeMessageHtml(messageContentHtml(message)), props.findQuery) }}
                />
                {message.attachments.length > 0 && (
                  <div className="attachments">
                    {message.attachments.map((attachment) => {
                      const available = attachment.available && Boolean(attachment.url);
                      return (
                        <button
                          key={attachment.id}
                          className={available ? "" : "unavailable"}
                          disabled={!available}
                          title={available ? attachment.name : `${attachment.name} is not available in this backup`}
                          onClick={() => {
                            if (!attachment.url || !available) return;
                            if (isImageAttachment(attachment)) props.onOpenImage({ source: attachment.url, name: attachment.name });
                            else props.onOpenFile(attachment.url);
                          }}
                        >
                          {available ? <Paperclip size={15} /> : <FileWarning size={15} />}
                          {attachment.name}
                          {available ? <Link size={13} /> : <span className="attachment-status">{attachment.status ?? "not available"}</span>}
                        </button>
                      );
                    })}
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

function SharedPanel(props: {
  attachments: AttachmentRecord[];
  onOpenFile(source: string): void;
  onOpenImage(image: ImageViewerState): void;
}): ReactElement {
  return (
    <section className="shared-panel">
      <header>
        <div>
          <p className="eyebrow">Shared</p>
          <h3>{props.attachments.length} files</h3>
        </div>
      </header>
      <div className="shared-list">
        {props.attachments.map((attachment) => {
          const available = attachment.available && Boolean(attachment.url);
          return (
            <button
              key={attachment.id}
              className={available ? "" : "unavailable"}
              disabled={!available}
              onClick={() => {
                if (!attachment.url || !available) return;
                if (isImageAttachment(attachment)) props.onOpenImage({ source: attachment.url, name: attachment.name });
                else props.onOpenFile(attachment.url);
              }}
            >
              {available ? <Paperclip size={17} /> : <FileWarning size={17} />}
              <span>
                <strong>{attachment.name}</strong>
                <small>{available ? "Available in local backup" : attachment.status ?? "Not available"}</small>
              </span>
            </button>
          );
        })}
        {props.attachments.length === 0 && <p className="empty-list">No shared files captured for this chat.</p>}
      </div>
    </section>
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

function Avatar(props: { className: string; name: string; url?: string | null }): ReactElement {
  const [failed, setFailed] = useState(false);
  const showImage = Boolean(props.url && !failed);
  return (
    <span className={props.className} title={props.name}>
      {showImage ? <img src={props.url ?? ""} alt="" onError={() => setFailed(true)} /> : initials(props.name)}
    </span>
  );
}

function initials(value: string): string {
  return value.split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part[0]?.toUpperCase()).join("") || "A";
}

function isImageAttachment(attachment: ArchiveMessage["attachments"][number]): boolean {
  if (attachment.contentType?.toLowerCase().startsWith("image/")) return true;
  return /\.(avif|bmp|gif|jpe?g|png|svg|webp)$/i.test(attachment.name);
}

function isOwnMessage(message: ArchiveMessage, currentUser: CurrentUser | null): boolean {
  if (!currentUser) return false;
  const currentUserId = currentUser.userId?.trim().toLowerCase();
  const currentEmail = currentUser.email?.trim().toLowerCase();
  const currentName = currentUser.displayName.trim().toLowerCase();
  const senderId = message.senderId?.trim().toLowerCase();
  const senderName = message.senderName.trim().toLowerCase();
  return Boolean(
    (currentUserId && senderId && currentUserId === senderId) ||
    (currentName && currentName === senderName) ||
    (currentEmail && currentEmail === senderName)
  );
}

function messageDomId(messageId: string): string {
  try {
    return `message-${btoa(unescape(encodeURIComponent(messageId))).replace(/=+$/g, "").replace(/\+/g, "-").replace(/\//g, "_")}`;
  } catch {
    return `message-${messageId.replace(/[^a-z0-9_-]/gi, "-")}`;
  }
}

function highlightMessageHtml(html: string, query: string): string {
  const needle = query.trim();
  if (!needle) return html;
  const document = new DOMParser().parseFromString(`<div>${html}</div>`, "text/html");
  const root = document.body.firstElementChild;
  if (!root) return html;
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  while (walker.nextNode()) nodes.push(walker.currentNode as Text);
  const lowerNeedle = needle.toLowerCase();

  for (const node of nodes) {
    const value = node.nodeValue ?? "";
    const lowerValue = value.toLowerCase();
    if (!lowerValue.includes(lowerNeedle)) continue;
    const fragment = document.createDocumentFragment();
    let index = 0;
    while (index < value.length) {
      const matchIndex = lowerValue.indexOf(lowerNeedle, index);
      if (matchIndex < 0) {
        fragment.append(document.createTextNode(value.slice(index)));
        break;
      }
      if (matchIndex > index) fragment.append(document.createTextNode(value.slice(index, matchIndex)));
      const mark = document.createElement("mark");
      mark.className = "find-hit";
      mark.textContent = value.slice(matchIndex, matchIndex + needle.length);
      fragment.append(mark);
      index = matchIndex + needle.length;
    }
    node.replaceWith(fragment);
  }

  return root.innerHTML;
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
  normalizeTeamsQuotedReplies(document.body.firstElementChild, document);
  return document.body.firstElementChild?.innerHTML ?? "";
}

function normalizeTeamsQuotedReplies(root: Element | null, document: Document): void {
  if (!root) return;
  const quoteCards = Array.from(root.querySelectorAll('[data-tid="quoted-reply-card"]'));
  for (const card of quoteCards) {
    const wrapper = card.closest('[data-track-module-name="messageQuotedReply"], [data-track-action-scenario="messageQuotedReplyDeeplink"], [aria-label^="Begin quote"]') ?? card;
    const label = wrapper.getAttribute("aria-label") ?? "";
    const parsed = parseTeamsQuoteLabel(label);
    const timeElement = card.querySelector('[data-tid="quoted-reply-timestamp"]');
    const previewElement = card.querySelector('[data-tid="quoted-reply-preview-content"]');
    const timestamp = cleanText(timeElement?.textContent) || parsed.timestamp;
    const preview = cleanText(previewElement?.textContent) || parsed.preview || cleanText(card.textContent);
    const author = parsed.author || findQuotedReplyAuthor(card, timeElement, previewElement) || "Quoted message";

    const quote = document.createElement("blockquote");
    quote.className = "teams-quote-card";
    if (label) quote.setAttribute("aria-label", label);

    const header = document.createElement("div");
    header.className = "teams-quote-header";
    const authorElement = document.createElement("span");
    authorElement.className = "teams-quote-author";
    authorElement.textContent = author;
    header.append(authorElement);
    if (timestamp) {
      const timestampElement = document.createElement("span");
      timestampElement.className = "teams-quote-time";
      timestampElement.textContent = timestamp;
      header.append(timestampElement);
    }

    const previewBlock = document.createElement("div");
    previewBlock.className = "teams-quote-preview";
    previewBlock.textContent = preview;
    quote.append(header, previewBlock);
    wrapper.replaceWith(quote);
  }
}

function parseTeamsQuoteLabel(label: string): { author: string; timestamp: string; preview: string } {
  const content = label.replace(/^Begin quote,\s*/i, "").replace(/,\s*End quote$/i, "").trim();
  const [author = "", timestamp = "", ...preview] = content.split(/\s*,\s*/);
  return {
    author: cleanText(author),
    timestamp: cleanText(timestamp),
    preview: cleanText(preview.join(", "))
  };
}

function findQuotedReplyAuthor(card: Element, timeElement: Element | null, previewElement: Element | null): string {
  const spans = Array.from(card.querySelectorAll("span"));
  const skipped = new Set([timeElement, previewElement].filter(Boolean));
  return cleanText(spans.find((span) => !skipped.has(span) && cleanText(span.textContent))?.textContent);
}

function cleanText(value: string | null | undefined): string {
  return (value ?? "").replace(/\s+/g, " ").trim();
}

function messageContentHtml(message: ArchiveMessage): string {
  if (message.deletedAt) return "<i>Message deleted</i>";
  if (message.bodyHtml) return message.bodyHtml;
  return escapeHtml(message.bodyText).replace(/\n/g, "<br>");
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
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
