import Database from "better-sqlite3";
import fs from "node:fs";
import path from "node:path";
import readline from "node:readline";
import { setImmediate as delayImmediate } from "node:timers/promises";
import { DomUtils, parseDocument } from "htmlparser2";
import type {
  ArchiveMessage,
  AppPreferences,
  ArchiveStats,
  AttachmentRecord,
  ConversationFindResult,
  ConversationSummary,
  CurrentUser,
  ImportProgress,
  ImportResult,
  MessagePage,
  MessagePageRequest,
  MessageFilters,
  ParticipantRecord,
  SearchResult
} from "../shared/types";
import { decodeHtmlEntities, safeText, stripHtml } from "../shared/text";

interface GraphChat {
  id: string;
  topic?: string | null;
  chatType?: string | null;
  createdDateTime?: string | null;
  lastUpdatedDateTime?: string | null;
}

interface GraphMemberEntry {
  chatId?: string;
  member?: {
    id?: string;
    userId?: string;
    displayName?: string;
    email?: string;
    mail?: string;
    userPrincipalName?: string;
    avatarUrl?: string | null;
    photoUrl?: string | null;
  };
}

interface GraphMessageEnvelope {
  chatId: string;
  chatTopic?: string | null;
  chatType?: string | null;
  message: GraphMessage;
}

interface GraphMessage {
  id: string;
  createdDateTime?: string | null;
  lastModifiedDateTime?: string | null;
  lastEditedDateTime?: string | null;
  deletedDateTime?: string | null;
  messageType?: string | null;
  importance?: string | null;
  body?: {
    content?: string | null;
  };
  from?: {
    user?: {
      id?: string | null;
      displayName?: string | null;
    };
    application?: {
      displayName?: string | null;
    };
  } | null;
  attachments?: Array<{
    id?: string;
    name?: string;
    contentType?: string;
    contentUrl?: string;
    localPath?: string;
    status?: string;
  }>;
}

interface WebBackupFileRecord {
  fileId: string;
  status?: string;
  messageId?: string;
  name: string;
  kind?: string;
  contentType: string | null;
  contentUrl: string;
  localPath: string;
  absolutePath?: string;
}

interface LocalAssetRecord {
  name: string;
  messageId?: string;
  kind?: string;
  contentType: string | null;
  contentUrl: string;
  localPath: string;
  assetUrl: string;
}

function mimeTypeFromImagePath(file: string): string {
  switch (path.extname(file).toLowerCase()) {
    case ".avif": return "image/avif";
    case ".bmp": return "image/bmp";
    case ".gif": return "image/gif";
    case ".jpg":
    case ".jpeg": return "image/jpeg";
    case ".png": return "image/png";
    case ".svg": return "image/svg+xml";
    case ".webp": return "image/webp";
    default: return "image/*";
  }
}

export class ArchiveStore {
  private db: Database.Database;
  readonly backupRoot: string;
  readonly databasePath: string;

  constructor(userDataPath: string) {
    this.backupRoot = path.join(userDataPath, "backups");
    this.databasePath = path.join(userDataPath, "archive.sqlite");
    fs.mkdirSync(this.backupRoot, { recursive: true });
    this.db = new Database(this.databasePath);
    this.db.pragma("journal_mode = WAL");
    this.db.pragma("foreign_keys = ON");
    this.migrate();
    this.normalizeStoredMessageText();
    this.backfillParticipantsFromMessages();
    this.applyStoredAvatarFiles();
  }

  close(): void {
    this.db.close();
  }

  isAllowedArchiveFile(file: string): boolean {
    if (!fs.existsSync(file)) return false;
    const backupRoot = fs.realpathSync(this.backupRoot);
    const candidate = fs.realpathSync(file);
    return candidate === backupRoot || candidate.startsWith(`${backupRoot}${path.sep}`);
  }

  private migrate(): void {
    this.db.exec(`
      CREATE TABLE IF NOT EXISTS conversations (
        id TEXT PRIMARY KEY,
        title TEXT NOT NULL,
        type TEXT NOT NULL,
        source TEXT NOT NULL,
        created_at TEXT,
        updated_at TEXT,
        last_message_at TEXT,
        raw_json TEXT
      );

      CREATE TABLE IF NOT EXISTS participants (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        conversation_id TEXT NOT NULL,
        user_id TEXT,
        display_name TEXT NOT NULL,
        email TEXT,
        avatar_url TEXT,
        UNIQUE(conversation_id, user_id, display_name),
        FOREIGN KEY(conversation_id) REFERENCES conversations(id) ON DELETE CASCADE
      );

      CREATE TABLE IF NOT EXISTS messages (
        id TEXT NOT NULL,
        conversation_id TEXT NOT NULL,
        sender_id TEXT,
        sender_name TEXT NOT NULL,
        created_at TEXT,
        edited_at TEXT,
        deleted_at TEXT,
        message_type TEXT NOT NULL,
        importance TEXT,
        body_html TEXT NOT NULL,
        body_text TEXT NOT NULL,
        has_attachments INTEGER NOT NULL DEFAULT 0,
        raw_json TEXT,
        PRIMARY KEY(id, conversation_id),
        FOREIGN KEY(conversation_id) REFERENCES conversations(id) ON DELETE CASCADE
      );

      CREATE TABLE IF NOT EXISTS attachments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        message_id TEXT NOT NULL,
        conversation_id TEXT NOT NULL,
        name TEXT NOT NULL,
        url TEXT,
        content_type TEXT,
        local_path TEXT,
        status TEXT,
        raw_json TEXT,
        UNIQUE(message_id, conversation_id, name, url),
        FOREIGN KEY(message_id, conversation_id) REFERENCES messages(id, conversation_id) ON DELETE CASCADE
      );

      CREATE VIRTUAL TABLE IF NOT EXISTS message_fts USING fts5(
        conversation_id UNINDEXED,
        message_id UNINDEXED,
        chat_title,
        sender_name,
        body_text,
        attachment_text
      );

      CREATE TABLE IF NOT EXISTS settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
      );
    `);
    this.ensureColumn("attachments", "local_path", "TEXT");
    this.ensureColumn("attachments", "status", "TEXT");
  }

  private ensureColumn(table: string, column: string, definition: string): void {
    const columns = this.db.prepare(`PRAGMA table_info(${table})`).all() as Array<{ name: string }>;
    if (!columns.some((entry) => entry.name === column)) {
      this.db.exec(`ALTER TABLE ${table} ADD COLUMN ${column} ${definition}`);
    }
  }

  private normalizeStoredMessageText(): void {
    const rows = this.db.prepare(`
      SELECT id, conversation_id AS conversationId, body_text AS bodyText
      FROM messages
      WHERE body_text LIKE '%&%'
    `).all() as Array<{ id: string; conversationId: string; bodyText: string }>;
    if (rows.length === 0) return;

    const update = this.db.prepare("UPDATE messages SET body_text = ? WHERE id = ? AND conversation_id = ?");
    let changed = 0;
    this.db.transaction(() => {
      for (const row of rows) {
        const decoded = decodeHtmlEntities(row.bodyText).replace(/\s+/g, " ").trim();
        if (decoded === row.bodyText) continue;
        update.run(decoded, row.id, row.conversationId);
        changed += 1;
      }
    })();

    if (changed > 0) this.rebuildFts();
  }

  getStats(): ArchiveStats {
    const conversations = this.db.prepare("SELECT COUNT(*) AS count FROM conversations").get() as { count: number };
    const messages = this.db.prepare("SELECT COUNT(*) AS count FROM messages").get() as { count: number };
    const attachments = this.db.prepare("SELECT COUNT(*) AS count FROM attachments").get() as { count: number };
    return { conversations: conversations.count, messages: messages.count, attachments: attachments.count, backupRoot: this.backupRoot, databasePath: this.databasePath };
  }

  listConversations(): ConversationSummary[] {
    return this.db.prepare(`
      SELECT
        c.id,
        c.title,
        c.type,
        c.source,
        c.last_message_at AS lastMessageAt,
        (SELECT m.body_text FROM messages m WHERE m.conversation_id = c.id ORDER BY COALESCE(m.created_at, '') DESC LIMIT 1) AS lastMessagePreview,
        (SELECT COUNT(*) FROM messages m WHERE m.conversation_id = c.id) AS messageCount,
        (SELECT COUNT(*) FROM participants p WHERE p.conversation_id = c.id) AS participantCount,
        (SELECT p.avatar_url FROM participants p WHERE p.conversation_id = c.id AND p.avatar_url IS NOT NULL ORDER BY p.display_name COLLATE NOCASE ASC LIMIT 1) AS avatarUrl
      FROM conversations c
      ORDER BY COALESCE(c.last_message_at, c.updated_at, c.created_at, '') DESC, c.title ASC
    `).all() as ConversationSummary[];
  }

  getMessages(conversationId: string, filters: MessageFilters = {}): ArchiveMessage[] {
    return this.queryMessages(conversationId, filters, "ASC");
  }

  findInConversation(conversationId: string, query: string, filters: MessageFilters = {}): ConversationFindResult {
    const needle = safeText(query);
    if (!needle) return { messageIds: [], total: 0 };
    const scopedFilters = { ...filters };
    delete scopedFilters.query;
    const filterClauses = this.messageFilterClauses(scopedFilters);
    const rows = this.db.prepare(`
      SELECT m.id
      FROM messages m
      WHERE ${["m.conversation_id = @conversationId", "m.body_text LIKE @query ESCAPE '\\'", ...filterClauses.clauses].join(" AND ")}
      ORDER BY COALESCE(m.created_at, '') ASC, m.id ASC
    `).all({
      ...filterClauses.params,
      conversationId,
      query: `%${this.escapeLike(needle)}%`
    }) as Array<{ id: string }>;
    const messageIds = rows.map((row) => row.id);
    return { messageIds, total: messageIds.length };
  }

  getMessagePage(conversationId: string, request: MessagePageRequest = {}): MessagePage {
    const filters = request.filters ?? {};
    const limit = Math.min(Math.max(request.limit ?? 80, 1), 200);
    const filterClauses = this.messageFilterClauses(filters);
    const clauses = ["m.conversation_id = @conversationId", ...filterClauses.clauses];
    const params: Record<string, unknown> = { ...filterClauses.params, conversationId };

    if (request.aroundMessageId) {
      const target = this.db.prepare(`
        SELECT COALESCE(created_at, '') AS createdAt, id
        FROM messages
        WHERE conversation_id = ? AND id = ?
      `).get(conversationId, request.aroundMessageId) as { createdAt: string; id: string } | undefined;
      if (target) {
        clauses.push("(COALESCE(m.created_at, '') < @targetCreatedAt OR (COALESCE(m.created_at, '') = @targetCreatedAt AND m.id <= @targetId))");
        params.targetCreatedAt = target.createdAt;
        params.targetId = target.id;
      }
    } else if (request.before) {
      const cursor = this.decodeMessageCursor(request.before);
      clauses.push("(COALESCE(m.created_at, '') < @cursorCreatedAt OR (COALESCE(m.created_at, '') = @cursorCreatedAt AND m.id < @cursorId))");
      params.cursorCreatedAt = cursor.createdAt;
      params.cursorId = cursor.id;
    }

    const totalRow = this.db.prepare(`
      SELECT COUNT(*) AS count
      FROM messages m
      WHERE ${["m.conversation_id = @conversationId", ...filterClauses.clauses].join(" AND ")}
    `).get({ ...filterClauses.params, conversationId }) as { count: number };

    const rows = this.db.prepare(`
      SELECT
        m.id,
        m.conversation_id AS conversationId,
        m.sender_id AS senderId,
        m.sender_name AS senderName,
        m.created_at AS createdAt,
        m.edited_at AS editedAt,
        m.deleted_at AS deletedAt,
        m.message_type AS messageType,
        m.importance,
        (
          SELECT p.avatar_url
          FROM participants p
          WHERE p.conversation_id = m.conversation_id
            AND p.avatar_url IS NOT NULL
            AND (p.user_id = m.sender_id OR p.display_name = m.sender_name)
          ORDER BY CASE WHEN p.user_id = m.sender_id THEN 0 ELSE 1 END
          LIMIT 1
        ) AS senderAvatarUrl,
        m.body_html AS bodyHtml,
        m.body_text AS bodyText,
        m.has_attachments AS hasAttachments
      FROM messages m
      WHERE ${clauses.join(" AND ")}
      ORDER BY COALESCE(m.created_at, '') DESC, m.id DESC
      LIMIT @limit
    `).all({ ...params, limit: limit + 1 }) as Array<Omit<ArchiveMessage, "attachments" | "hasAttachments"> & { hasAttachments: 0 | 1 }>;

    const hasMore = rows.length > limit;
    const pageRows = rows.slice(0, limit).reverse();
    const messages = this.attachMessageRecords(conversationId, pageRows);
    const first = messages[0];

    return {
      messages,
      hasMore,
      nextCursor: hasMore && first ? this.encodeMessageCursor(first.createdAt, first.id) : null,
      total: totalRow.count
    };
  }

  getConversationSenders(conversationId: string): string[] {
    const rows = this.db.prepare(`
      SELECT DISTINCT sender_name AS senderName
      FROM messages
      WHERE conversation_id = ? AND sender_name <> ''
      ORDER BY sender_name COLLATE NOCASE ASC
    `).all(conversationId) as Array<{ senderName: string }>;
    return rows.map((row) => row.senderName);
  }

  getConversationParticipants(conversationId: string): ParticipantRecord[] {
    return this.db.prepare(`
      SELECT
        id,
        conversation_id AS conversationId,
        user_id AS userId,
        display_name AS displayName,
        email,
        avatar_url AS avatarUrl
      FROM participants
      WHERE conversation_id = ?
      ORDER BY display_name COLLATE NOCASE ASC
    `).all(conversationId) as ParticipantRecord[];
  }

  getConversationAttachments(conversationId: string): AttachmentRecord[] {
    const rows = this.db.prepare(`
      SELECT id, message_id AS messageId, name, url, content_type AS contentType, local_path AS localPath, status
      FROM attachments
      WHERE conversation_id = ?
      ORDER BY name COLLATE NOCASE ASC
    `).all(conversationId) as Array<Omit<AttachmentRecord, "available">>;
    return rows.map((attachment) => ({
      ...attachment,
      available: Boolean(attachment.localPath && fs.existsSync(attachment.localPath))
    }));
  }

  getCurrentUser(): CurrentUser | null {
    const row = this.db.prepare("SELECT value FROM settings WHERE key = 'currentUser'").get() as { value: string } | undefined;
    if (!row) return null;
    try {
      const parsed = JSON.parse(row.value) as CurrentUser;
      if (parsed && typeof parsed.displayName === "string") return parsed;
    } catch {
      return null;
    }
    return null;
  }

  setCurrentUser(user: CurrentUser | null): CurrentUser | null {
    if (!user || !safeText(user.displayName)) {
      this.db.prepare("DELETE FROM settings WHERE key = 'currentUser'").run();
      return null;
    }

    const currentUser: CurrentUser = {
      userId: safeText(user.userId) || null,
      displayName: safeText(user.displayName),
      email: safeText(user.email) || null,
      avatarUrl: safeText(user.avatarUrl) || null
    };
    this.db.prepare(`
      INSERT INTO settings (key, value)
      VALUES ('currentUser', ?)
      ON CONFLICT(key) DO UPDATE SET value = excluded.value
    `).run(JSON.stringify(currentUser));
    return currentUser;
  }

  getPreferences(): AppPreferences {
    const defaults: AppPreferences = { theme: "system", language: "en" };
    const row = this.db.prepare("SELECT value FROM settings WHERE key = 'preferences'").get() as { value: string } | undefined;
    if (!row) return defaults;
    try {
      return this.normalizePreferences(JSON.parse(row.value) as Partial<AppPreferences>);
    } catch {
      return defaults;
    }
  }

  setPreferences(preferences: AppPreferences): AppPreferences {
    const normalized = this.normalizePreferences(preferences ?? {});
    this.db.prepare(`
      INSERT INTO settings (key, value)
      VALUES ('preferences', ?)
      ON CONFLICT(key) DO UPDATE SET value = excluded.value
    `).run(JSON.stringify(normalized));
    return normalized;
  }

  private normalizePreferences(preferences: Partial<AppPreferences>): AppPreferences {
    const themes: AppPreferences["theme"][] = ["system", "light", "dark"];
    const languages: AppPreferences["language"][] = ["en", "zh-CN", "zh-TW", "ja", "es", "fr", "de", "pt", "ko", "ms"];
    return {
      theme: themes.includes(preferences.theme as AppPreferences["theme"]) ? preferences.theme as AppPreferences["theme"] : "system",
      language: languages.includes(preferences.language as AppPreferences["language"]) ? preferences.language as AppPreferences["language"] : "en"
    };
  }

  private queryMessages(conversationId: string, filters: MessageFilters = {}, direction: "ASC" | "DESC"): ArchiveMessage[] {
    const clauses = ["m.conversation_id = @conversationId"];
    const filterClauses = this.messageFilterClauses(filters);
    clauses.push(...filterClauses.clauses);
    const params: Record<string, unknown> = { ...filterClauses.params, conversationId };

    const rows = this.db.prepare(`
      SELECT
        m.id,
        m.conversation_id AS conversationId,
        m.sender_id AS senderId,
        m.sender_name AS senderName,
        m.created_at AS createdAt,
        m.edited_at AS editedAt,
        m.deleted_at AS deletedAt,
        m.message_type AS messageType,
        m.importance,
        (
          SELECT p.avatar_url
          FROM participants p
          WHERE p.conversation_id = m.conversation_id
            AND p.avatar_url IS NOT NULL
            AND (p.user_id = m.sender_id OR p.display_name = m.sender_name)
          ORDER BY CASE WHEN p.user_id = m.sender_id THEN 0 ELSE 1 END
          LIMIT 1
        ) AS senderAvatarUrl,
        m.body_html AS bodyHtml,
        m.body_text AS bodyText,
        m.has_attachments AS hasAttachments
      FROM messages m
      WHERE ${clauses.join(" AND ")}
      ORDER BY COALESCE(m.created_at, '') ${direction}, m.id ${direction}
    `).all(params) as Array<Omit<ArchiveMessage, "attachments" | "hasAttachments"> & { hasAttachments: 0 | 1 }>;

    return this.attachMessageRecords(conversationId, rows);
  }

  private attachMessageRecords(conversationId: string, rows: Array<Omit<ArchiveMessage, "attachments" | "hasAttachments"> & { hasAttachments: 0 | 1 }>): ArchiveMessage[] {
    const attachments = this.db.prepare(`
      SELECT id, message_id AS messageId, name, url, content_type AS contentType, local_path AS localPath, status
      FROM attachments
      WHERE conversation_id = ? AND message_id = ?
      ORDER BY name ASC
    `);

    return rows.map((row) => ({
      ...row,
      hasAttachments: row.hasAttachments === 1,
      attachments: (attachments.all(conversationId, row.id) as Array<Omit<AttachmentRecord, "available">>).map((attachment) => ({
        ...attachment,
        available: Boolean(attachment.localPath && fs.existsSync(attachment.localPath))
      }))
    }));
  }

  private messageFilterClauses(filters: MessageFilters): { clauses: string[]; params: Record<string, unknown> } {
    const clauses: string[] = [];
    const params: Record<string, unknown> = {};
    if (filters.sender) { clauses.push("m.sender_name = @sender"); params.sender = filters.sender; }
    if (filters.dateFrom) { clauses.push("m.created_at >= @dateFrom"); params.dateFrom = filters.dateFrom; }
    if (filters.dateTo) { clauses.push("m.created_at <= @dateTo"); params.dateTo = filters.dateTo; }
    if (filters.hasAttachments) clauses.push("m.has_attachments = 1");
    if (filters.showDeleted) clauses.push("m.deleted_at IS NOT NULL");
    if (filters.showEdited) clauses.push("m.edited_at IS NOT NULL");
    if (filters.query) { clauses.push("m.body_text LIKE @query"); params.query = `%${filters.query}%`; }
    return { clauses, params };
  }

  private escapeLike(value: string): string {
    return value.replace(/[\\%_]/g, (match) => `\\${match}`);
  }

  private toFtsQuery(query: string): string {
    return query
      .split(/\s+/)
      .map((token) => token.trim())
      .filter(Boolean)
      .map((token) => `"${token.replace(/"/g, "\"\"")}"`)
      .join(" ");
  }

  search(query: string): SearchResult[] {
    const trimmed = query.trim();
    if (!trimmed) return [];
    const ftsQuery = this.toFtsQuery(trimmed);
    if (ftsQuery) {
      try {
        const results = this.db.prepare(`
          SELECT
            f.conversation_id AS conversationId,
            c.title AS conversationTitle,
            f.message_id AS messageId,
            f.sender_name AS senderName,
            m.created_at AS createdAt,
            snippet(message_fts, 4, '<mark>', '</mark>', '...', 18) AS snippet
          FROM message_fts f
          JOIN conversations c ON c.id = f.conversation_id
          JOIN messages m ON m.id = f.message_id AND m.conversation_id = f.conversation_id
          WHERE message_fts MATCH @query
          ORDER BY COALESCE(m.created_at, '') DESC
          LIMIT 100
        `).all({ query: ftsQuery }) as SearchResult[];
        if (results.length > 0) return results;
      } catch {
        // Fall back to LIKE below for punctuation-heavy or tokenizer-hostile queries.
      }
    }

    const like = `%${trimmed}%`;
    return this.db.prepare(`
      SELECT
        m.conversation_id AS conversationId,
        c.title AS conversationTitle,
        m.id AS messageId,
        m.sender_name AS senderName,
        m.created_at AS createdAt,
        substr(m.body_text, 1, 180) AS snippet
      FROM messages m
      JOIN conversations c ON c.id = m.conversation_id
      WHERE m.body_text LIKE @like
        OR m.sender_name LIKE @like
        OR c.title LIKE @like
        OR EXISTS (
          SELECT 1 FROM attachments a
          WHERE a.message_id = m.id
            AND a.conversation_id = m.conversation_id
            AND a.name LIKE @like
        )
      ORDER BY COALESCE(m.created_at, '') DESC
      LIMIT 100
    `).all({ like }) as SearchResult[];
  }

  importJsonlDirectory(directory: string): ImportResult {
    const errors: string[] = [];
    const chats = this.readJsonl<GraphChat>(path.join(directory, "chats.jsonl"), errors);
    const members = this.readJsonl<GraphMemberEntry>(path.join(directory, "chat_members.jsonl"), errors);
    const messages = this.readJsonl<GraphMessageEnvelope>(path.join(directory, "chat_messages.jsonl"), errors);
    const webFiles = this.readJsonl<WebBackupFileRecord>(path.join(directory, "files.jsonl"), errors);
    const localAssets = this.importWebBackupAssets(directory, webFiles, errors);
    const webFileMap = this.webBackupFileMap(webFiles);
    const chatMap = new Map(chats.map((chat) => [chat.id, chat]));
    const memberMap = new Map<string, NonNullable<GraphMemberEntry["member"]>[]>();
    for (const entry of members) {
      if (!entry.chatId || !entry.member) continue;
      const list = memberMap.get(entry.chatId) ?? [];
      list.push(entry.member);
      memberMap.set(entry.chatId, list);
    }

    this.db.transaction(() => {
      for (const chat of chats) this.upsertConversationFromGraph(chat, memberMap.get(chat.id) ?? []);
      for (const envelope of messages) {
        const chat = chatMap.get(envelope.chatId) ?? { id: envelope.chatId, topic: envelope.chatTopic, chatType: envelope.chatType };
        this.upsertConversationFromGraph(chat, memberMap.get(envelope.chatId) ?? []);
        this.upsertMessageFromGraph(envelope.chatId, this.withLocalWebBackupAssets(envelope.message, localAssets, webFileMap));
      }
      this.refreshConversationDates();
      this.backfillParticipantsFromMessages();
      this.applyAvatarAssets(localAssets);
      this.rebuildFts();
    })();

    return { conversations: chats.length || new Set(messages.map((item) => item.chatId)).size, messages: messages.length, attachments: this.getStats().attachments, errors };
  }

  async importJsonlDirectoryAsync(directory: string, onProgress: (progress: ImportProgress) => void): Promise<ImportResult> {
    const errors: string[] = [];
    const messagesFile = path.join(directory, "chat_messages.jsonl");
    onProgress({ phase: "counting", message: "Counting messages..." });
    const totalMessages = await this.countJsonlLines(messagesFile);

    onProgress({ phase: "chats", message: "Loading chats and participants...", current: 0, total: totalMessages });
    const chats = this.readJsonl<GraphChat>(path.join(directory, "chats.jsonl"), errors);
    const members = this.readJsonl<GraphMemberEntry>(path.join(directory, "chat_members.jsonl"), errors);
    const webFiles = this.readJsonl<WebBackupFileRecord>(path.join(directory, "files.jsonl"), errors);

    onProgress({ phase: "assets", message: "Preparing local image assets...", current: 0, total: totalMessages });
    const localAssets = this.importWebBackupAssets(directory, webFiles, errors);
    const webFileMap = this.webBackupFileMap(webFiles);
    const chatMap = new Map(chats.map((chat) => [chat.id, chat]));
    const knownConversationIds = new Set<string>();
    const memberMap = new Map<string, NonNullable<GraphMemberEntry["member"]>[]>();
    for (const entry of members) {
      if (!entry.chatId || !entry.member) continue;
      const list = memberMap.get(entry.chatId) ?? [];
      list.push(entry.member);
      memberMap.set(entry.chatId, list);
    }

    this.db.transaction(() => {
      for (const chat of chats) {
        this.upsertConversationFromGraph(chat, memberMap.get(chat.id) ?? []);
        knownConversationIds.add(chat.id);
      }
    })();

    const importBatch = this.db.transaction((batch: GraphMessageEnvelope[]) => {
      for (const envelope of batch) {
        if (!knownConversationIds.has(envelope.chatId)) {
          const chat = chatMap.get(envelope.chatId) ?? { id: envelope.chatId, topic: envelope.chatTopic, chatType: envelope.chatType };
          this.upsertConversationFromGraph(chat, memberMap.get(envelope.chatId) ?? []);
          knownConversationIds.add(envelope.chatId);
        }
        this.upsertMessageFromGraph(envelope.chatId, this.withLocalWebBackupAssets(envelope.message, localAssets, webFileMap));
      }
    });

    let imported = 0;
    let batch: GraphMessageEnvelope[] = [];
    onProgress({ phase: "messages", message: "Importing messages...", current: 0, total: totalMessages });
    for await (const envelope of this.readJsonlStream<GraphMessageEnvelope>(messagesFile, errors)) {
      batch.push(envelope);
      if (batch.length >= 500) {
        importBatch(batch);
        imported += batch.length;
        batch = [];
        onProgress({ phase: "messages", message: "Importing messages...", current: imported, total: totalMessages });
        await delayImmediate();
      }
    }
    if (batch.length > 0) {
      importBatch(batch);
      imported += batch.length;
      onProgress({ phase: "messages", message: "Importing messages...", current: imported, total: totalMessages });
      await delayImmediate();
    }

    onProgress({ phase: "finalizing", message: "Finalizing search index...", current: imported, total: totalMessages });
    await delayImmediate();
    this.db.transaction(() => {
      this.refreshConversationDates();
      this.backfillParticipantsFromMessages();
      this.applyAvatarAssets(localAssets);
      this.rebuildFts();
    })();

    const result = { conversations: chats.length || knownConversationIds.size, messages: imported, attachments: this.getStats().attachments, errors };
    onProgress({ phase: "done", message: `Imported ${imported} messages.`, current: imported, total: totalMessages });
    return result;
  }

  importHtmlDirectory(directory: string): ImportResult {
    const errors: string[] = [];
    const files = fs.readdirSync(directory).filter((file) => file.toLowerCase().endsWith(".html")).map((file) => path.join(directory, file));
    this.db.transaction(() => {
      for (const file of files) {
        try {
          this.importHtmlFile(file);
        } catch (error) {
          errors.push(`${path.basename(file)}: ${error instanceof Error ? error.message : String(error)}`);
        }
      }
      this.refreshConversationDates();
      this.backfillParticipantsFromMessages();
      this.rebuildFts();
    })();
    return { conversations: files.length, messages: this.getStats().messages, attachments: this.getStats().attachments, errors };
  }

  resetArchive(): ImportResult {
    this.db.transaction(() => {
      this.db.exec(`
        DELETE FROM message_fts;
        DELETE FROM attachments;
        DELETE FROM messages;
        DELETE FROM participants;
        DELETE FROM conversations;
      `);
    })();

    fs.rmSync(this.backupRoot, { recursive: true, force: true });
    fs.mkdirSync(this.backupRoot, { recursive: true });

    return { conversations: 0, messages: 0, attachments: 0, errors: [] };
  }

  seedDemoData(): ImportResult {
    const now = new Date();
    const chat: GraphChat = { id: "demo-chat", topic: "Project Handover", chatType: "group", createdDateTime: new Date(now.getTime() - 86400000).toISOString(), lastUpdatedDateTime: now.toISOString() };
    const messages: GraphMessage[] = [
      {
        id: "demo-1",
        createdDateTime: new Date(now.getTime() - 7200000).toISOString(),
        messageType: "message",
        importance: "normal",
        body: { content: "<p>I imported the backup viewer shell. Search and read-only archive mode are wired.</p>" },
        from: { user: { id: "u1", displayName: "Kar Hoong" } },
        attachments: []
      },
      {
        id: "demo-2",
        createdDateTime: new Date(now.getTime() - 3600000).toISOString(),
        lastEditedDateTime: new Date(now.getTime() - 3300000).toISOString(),
        messageType: "message",
        importance: "high",
        body: { content: "<p>Please keep raw JSON alongside SQLite so we can reprocess later.</p>" },
        from: { user: { id: "u2", displayName: "Archive Bot" } },
        attachments: [{ name: "migration-notes.md", contentType: "reference", contentUrl: "https://example.invalid/migration-notes.md" }]
      }
    ];
    this.db.transaction(() => {
      this.upsertConversationFromGraph(chat, [
        { userId: "u1", displayName: "Kar Hoong", email: "karhoong@example.invalid" },
        { userId: "u2", displayName: "Archive Bot", email: "archive@example.invalid" }
      ]);
      for (const message of messages) this.upsertMessageFromGraph(chat.id, message);
      this.refreshConversationDates();
      this.backfillParticipantsFromMessages();
      this.rebuildFts();
    })();
    return { conversations: 1, messages: messages.length, attachments: 1, errors: [] };
  }

  private readJsonl<T>(file: string, errors: string[]): T[] {
    if (!fs.existsSync(file)) return [];
    return fs.readFileSync(file, "utf8").split(/\r?\n/).filter(Boolean).flatMap((line, index) => {
      try {
        return [JSON.parse(line) as T];
      } catch (error) {
        errors.push(`${path.basename(file)}:${index + 1}: ${error instanceof Error ? error.message : String(error)}`);
        return [];
      }
    });
  }

  private async countJsonlLines(file: string): Promise<number> {
    if (!fs.existsSync(file)) return 0;
    let count = 0;
    const reader = readline.createInterface({ input: fs.createReadStream(file), crlfDelay: Infinity });
    for await (const line of reader) {
      if (line.trim()) count += 1;
    }
    return count;
  }

  private async *readJsonlStream<T>(file: string, errors: string[]): AsyncGenerator<T> {
    if (!fs.existsSync(file)) return;
    const reader = readline.createInterface({ input: fs.createReadStream(file), crlfDelay: Infinity });
    let index = 0;
    for await (const line of reader) {
      index += 1;
      if (!line.trim()) continue;
      try {
        yield JSON.parse(line) as T;
      } catch (error) {
        errors.push(`${path.basename(file)}:${index}: ${error instanceof Error ? error.message : String(error)}`);
      }
    }
  }

  private importWebBackupAssets(directory: string, files: WebBackupFileRecord[], errors: string[]): Map<string, LocalAssetRecord> {
    const assets = new Map<string, LocalAssetRecord>();
    if (files.length === 0) return assets;

    const assetRoot = path.join(this.backupRoot, "web-backup-assets", new Date().toISOString().replace(/[:.]/g, "-"));
    const uniqueNameKeys = this.uniqueAttachmentNameKeys(files);
    fs.mkdirSync(assetRoot, { recursive: true });

    for (const file of files) {
      if (!file.fileId || !file.localPath) continue;
      const source = this.resolveWebBackupSourceFile(directory, file);
      if (!source) continue;

      try {
        const destination = this.safeJoin(assetRoot, file.localPath);
        fs.mkdirSync(path.dirname(destination), { recursive: true });
        fs.copyFileSync(source, destination);
        const asset: LocalAssetRecord = {
          name: file.name,
          messageId: file.messageId,
          kind: file.kind,
          contentType: file.contentType,
          contentUrl: file.contentUrl,
          localPath: destination,
          assetUrl: this.archiveFileUrl(destination)
        };
        assets.set(file.fileId, asset);
        assets.set(file.contentUrl, asset);
        this.setAttachmentNameLookup(assets, file.messageId, file.name, asset, uniqueNameKeys);
      } catch (error) {
        errors.push(`${file.localPath}: ${error instanceof Error ? error.message : String(error)}`);
      }
    }

    return assets;
  }

  private webBackupFileMap(files: WebBackupFileRecord[]): Map<string, WebBackupFileRecord> {
    const records = new Map<string, WebBackupFileRecord>();
    const uniqueNameKeys = this.uniqueAttachmentNameKeys(files);
    for (const file of files) {
      if (file.fileId) records.set(file.fileId, file);
      if (file.contentUrl) records.set(file.contentUrl, file);
      this.setAttachmentNameLookup(records, file.messageId, file.name, file, uniqueNameKeys);
    }
    return records;
  }

  private setAttachmentNameLookup<T extends { name: string }>(records: Map<string, T>, messageId: string | null | undefined, name: string | null | undefined, value: T, uniqueNameKeys: Set<string>): void {
    const messageNameKey = this.messageAttachmentNameKey(messageId, name);
    if (messageNameKey) records.set(messageNameKey, value);

    const nameKey = this.attachmentNameKey(name);
    if (nameKey && uniqueNameKeys.has(nameKey)) records.set(nameKey, value);
  }

  private uniqueAttachmentNameKeys(files: WebBackupFileRecord[]): Set<string> {
    const counts = new Map<string, number>();
    for (const file of files) {
      const nameKey = this.attachmentNameKey(file.name);
      if (nameKey) counts.set(nameKey, (counts.get(nameKey) ?? 0) + 1);
    }
    return new Set(Array.from(counts.entries()).filter(([, count]) => count === 1).map(([key]) => key));
  }

  private resolveWebBackupSourceFile(directory: string, file: WebBackupFileRecord): string | null {
    const candidates = [file.absolutePath, path.join(directory, file.localPath)].filter((value): value is string => Boolean(value));
    const importRoot = fs.realpathSync(directory);
    return candidates.find((candidate) => {
      if (!fs.existsSync(candidate) || !fs.statSync(candidate).isFile()) return false;
      const realCandidate = fs.realpathSync(candidate);
      return realCandidate === importRoot || realCandidate.startsWith(`${importRoot}${path.sep}`);
    }) ?? null;
  }

  private withLocalWebBackupAssets(message: GraphMessage, assets: Map<string, LocalAssetRecord>, fileRecords: Map<string, WebBackupFileRecord> = new Map()): GraphMessage {
    if (assets.size === 0 && fileRecords.size === 0) return message;
    const rewrittenAttachments = (message.attachments ?? []).map((attachment) => {
      const asset = this.lookupAttachmentRecord(assets, message, attachment);
      if (asset) {
        return { ...attachment, localPath: asset.localPath, contentUrl: asset.assetUrl, contentType: attachment.contentType ?? asset.contentType ?? undefined, name: attachment.name ?? asset.name, status: "downloaded" };
      }
      const webFile = this.lookupAttachmentRecord(fileRecords, message, attachment);
      return webFile
        ? { ...attachment, contentUrl: attachment.contentUrl ?? webFile.contentUrl, contentType: attachment.contentType ?? webFile.contentType ?? undefined, name: attachment.name ?? webFile.name, status: webFile.status ?? "unavailable" }
        : attachment;
    });

    const rewrittenBody = message.body?.content ? this.rewriteHtmlImageSources(message.body.content, assets) : message.body?.content;
    return {
      ...message,
      body: { ...message.body, content: rewrittenBody },
      attachments: rewrittenAttachments
    };
  }

  private lookupAttachmentRecord<T>(records: Map<string, T>, message: GraphMessage, attachment: NonNullable<GraphMessage["attachments"]>[number]): T | undefined {
    const idMatch = attachment.id ? records.get(attachment.id) : undefined;
    if (idMatch) return idMatch;
    const urlMatch = attachment.contentUrl ? records.get(attachment.contentUrl) : undefined;
    if (urlMatch) return urlMatch;
    const messageNameKey = this.messageAttachmentNameKey(message.id, attachment.name);
    const messageNameMatch = messageNameKey ? records.get(messageNameKey) : undefined;
    if (messageNameMatch) return messageNameMatch;
    const nameKey = this.attachmentNameKey(attachment.name);
    return nameKey ? records.get(nameKey) : undefined;
  }

  private messageAttachmentNameKey(messageId: string | null | undefined, name: string | null | undefined): string | null {
    const normalized = this.normalizeAttachmentName(name);
    return messageId && normalized ? `message-name:${messageId}:${normalized}` : null;
  }

  private attachmentNameKey(name: string | null | undefined): string | null {
    const normalized = this.normalizeAttachmentName(name);
    return normalized ? `name:${normalized}` : null;
  }

  private normalizeAttachmentName(name: string | null | undefined): string {
    return safeText(name).replace(/\s+/g, " ").toLowerCase();
  }

  private rewriteHtmlImageSources(html: string, assets: Map<string, LocalAssetRecord>): string {
    const document = parseDocument(html);
    const images = DomUtils.findAll((node) => node.type === "tag" && node.name === "img", document.children);
    for (const image of images) {
      const src = image.attribs?.src;
      if (!src) continue;
      const asset = assets.get(src);
      if (!asset) continue;
      image.attribs.src = asset.assetUrl;
      delete image.attribs.crossorigin;
    }
    return document.children.map((child) => DomUtils.getOuterHTML(child)).join("");
  }

  private archiveFileUrl(file: string): string {
    return `archive-file://local/${Buffer.from(file, "utf8").toString("base64url")}`;
  }

  private safeJoin(root: string, relativePath: string): string {
    const absoluteRoot = path.resolve(root);
    const target = path.resolve(absoluteRoot, relativePath);
    if (target !== absoluteRoot && !target.startsWith(`${absoluteRoot}${path.sep}`)) {
      throw new Error("Asset path escapes export folder");
    }
    return target;
  }

  private upsertConversationFromGraph(chat: GraphChat, members: NonNullable<GraphMemberEntry["member"]>[]): void {
    const title = safeText(chat.topic, members.map((member) => member.displayName).filter(Boolean).join(", ") || "Untitled chat");
    this.db.prepare(`
      INSERT INTO conversations (id, title, type, source, created_at, updated_at, raw_json)
      VALUES (@id, @title, @type, 'graph', @createdAt, @updatedAt, @rawJson)
      ON CONFLICT(id) DO UPDATE SET title = excluded.title, type = excluded.type, updated_at = excluded.updated_at, raw_json = excluded.raw_json
    `).run({
      id: chat.id,
      title,
      type: this.normalizeChatType(chat.chatType),
      createdAt: chat.createdDateTime ?? null,
      updatedAt: chat.lastUpdatedDateTime ?? null,
      rawJson: JSON.stringify(chat)
    });

    for (const member of members) {
      const displayName = safeText(member.displayName, member.email ?? member.mail ?? member.userPrincipalName ?? "Unknown");
      const email = member.email ?? member.mail ?? member.userPrincipalName ?? null;
      const userId = member.userId ?? member.id ?? email;
      const avatarUrl = member.avatarUrl ?? member.photoUrl ?? null;
      this.db.prepare(`
        INSERT INTO participants (conversation_id, user_id, display_name, email, avatar_url)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(conversation_id, user_id, display_name) DO UPDATE SET
          email = COALESCE(excluded.email, participants.email),
          avatar_url = COALESCE(excluded.avatar_url, participants.avatar_url)
      `).run(chat.id, userId ?? null, displayName, email, avatarUrl);
    }
  }

  private upsertMessageFromGraph(conversationId: string, message: GraphMessage): void {
    const sender = message.from?.user?.displayName ?? message.from?.application?.displayName ?? "Unknown";
    const senderId = message.from?.user?.id ?? null;
    const bodyHtml = message.body?.content ?? "";
    const bodyText = stripHtml(bodyHtml);
    const attachments = message.attachments ?? [];
    this.db.prepare(`
      INSERT INTO messages (id, conversation_id, sender_id, sender_name, created_at, edited_at, deleted_at, message_type, importance, body_html, body_text, has_attachments, raw_json)
      VALUES (@id, @conversationId, @senderId, @senderName, @createdAt, @editedAt, @deletedAt, @messageType, @importance, @bodyHtml, @bodyText, @hasAttachments, @rawJson)
      ON CONFLICT(id, conversation_id) DO UPDATE SET
        sender_id = excluded.sender_id, sender_name = excluded.sender_name, created_at = excluded.created_at,
        edited_at = excluded.edited_at, deleted_at = excluded.deleted_at, message_type = excluded.message_type,
        importance = excluded.importance, body_html = excluded.body_html, body_text = excluded.body_text,
        has_attachments = excluded.has_attachments, raw_json = excluded.raw_json
    `).run({
      id: message.id,
      conversationId,
      senderId,
      senderName: sender,
      createdAt: message.createdDateTime ?? null,
      editedAt: message.lastEditedDateTime ?? message.lastModifiedDateTime ?? null,
      deletedAt: message.deletedDateTime ?? null,
      messageType: message.messageType ?? "message",
      importance: message.importance ?? null,
      bodyHtml,
      bodyText,
      hasAttachments: attachments.length > 0 ? 1 : 0,
      rawJson: JSON.stringify(message)
    });

    this.db.prepare("DELETE FROM attachments WHERE message_id = ? AND conversation_id = ?").run(message.id, conversationId);
    for (const attachment of attachments) {
      this.db.prepare("INSERT OR IGNORE INTO attachments (message_id, conversation_id, name, url, content_type, local_path, status, raw_json) VALUES (?, ?, ?, ?, ?, ?, ?, ?)")
        .run(message.id, conversationId, safeText(attachment.name, "Attachment"), attachment.contentUrl ?? null, attachment.contentType ?? null, attachment.localPath ?? null, attachment.status ?? null, JSON.stringify(attachment));
    }
  }

  private importHtmlFile(file: string): void {
    const html = fs.readFileSync(file, "utf8");
    const document = parseDocument(html);
    const h1 = DomUtils.findOne((node) => node.type === "tag" && node.name === "h1", document.children, true);
    const title = safeText(h1 ? DomUtils.textContent(h1) : "", path.basename(file, ".html"));
    const conversationId = `html:${path.basename(file)}`;
    this.db.prepare(`
      INSERT INTO conversations (id, title, type, source, updated_at, raw_json)
      VALUES (?, ?, 'unknown', 'html', ?, ?)
      ON CONFLICT(id) DO UPDATE SET title = excluded.title, updated_at = excluded.updated_at, raw_json = excluded.raw_json
    `).run(conversationId, title, new Date().toISOString(), JSON.stringify({ file }));

    const blocks = DomUtils.findAll((node) => node.type === "tag" && (node.attribs?.class ?? "").includes("group/message"), document.children);
    if (blocks.length === 0) {
      this.upsertHtmlMessage(conversationId, `html:${path.basename(file)}:summary`, "Imported HTML", stripHtml(html), html, false, false);
      return;
    }
    blocks.forEach((block, index) => {
      const text = DomUtils.textContent(block).replace(/\s+/g, " ").trim();
      const sender = safeText(text.split(/\d{1,2} \w+ \d{4}/)[0], "Imported HTML");
      this.upsertHtmlMessage(conversationId, `html:${path.basename(file)}:${index}`, sender, text, DomUtils.getOuterHTML(block), block.attribs?.["data-deleted"] === "true", block.attribs?.["data-edited"] === "true");
    });
  }

  private upsertHtmlMessage(conversationId: string, id: string, senderName: string, bodyText: string, bodyHtml: string, deleted: boolean, edited: boolean): void {
    this.db.prepare(`
      INSERT INTO messages (id, conversation_id, sender_name, edited_at, deleted_at, message_type, body_html, body_text, has_attachments, raw_json)
      VALUES (?, ?, ?, ?, ?, 'message', ?, ?, 0, ?)
      ON CONFLICT(id, conversation_id) DO UPDATE SET sender_name = excluded.sender_name, body_html = excluded.body_html, body_text = excluded.body_text, edited_at = excluded.edited_at, deleted_at = excluded.deleted_at
    `).run(id, conversationId, senderName, edited ? new Date().toISOString() : null, deleted ? new Date().toISOString() : null, bodyHtml, bodyText, JSON.stringify({ source: "html" }));
  }

  private refreshConversationDates(): void {
    this.db.exec("UPDATE conversations SET last_message_at = (SELECT MAX(created_at) FROM messages WHERE messages.conversation_id = conversations.id)");
  }

  private backfillParticipantsFromMessages(): void {
    this.db.exec(`
      INSERT OR IGNORE INTO participants (conversation_id, user_id, display_name, email)
      SELECT DISTINCT m.conversation_id, COALESCE(m.sender_id, m.sender_name), m.sender_name, NULL
      FROM messages m
      WHERE m.sender_name IS NOT NULL
        AND m.sender_name <> ''
        AND NOT EXISTS (
          SELECT 1
          FROM participants p
          WHERE p.conversation_id = m.conversation_id
            AND p.display_name = m.sender_name
        )
    `);
  }

  private applyAvatarAssets(assets: Map<string, LocalAssetRecord>): void {
    const avatars = Array.from(new Map(
      Array.from(assets.values())
        .filter((asset) => asset.kind === "avatar")
        .map((asset) => [asset.localPath, asset])
    ).values());
    if (avatars.length === 0) return;

    const participants = this.db.prepare(`
      SELECT id, display_name AS displayName
      FROM participants
      WHERE avatar_url IS NULL
    `).all() as Array<{ id: number; displayName: string }>;
    if (participants.length === 0) return;

    const update = this.db.prepare("UPDATE participants SET avatar_url = ? WHERE id = ?");
    for (const participant of participants) {
      const participantName = this.normalizeAvatarName(participant.displayName);
      const avatar = avatars.find((asset) => {
        const assetName = this.normalizeAvatarName(path.basename(asset.name, path.extname(asset.name)));
        return assetName === participantName || assetName.startsWith(`${participantName} `) || participantName.startsWith(`${assetName} `);
      });
      if (avatar) update.run(avatar.assetUrl, participant.id);
    }
  }

  private applyStoredAvatarFiles(): void {
    const profileFiles = this.findProfileImageFiles(this.backupRoot);
    if (profileFiles.length === 0) return;
    const assets = new Map<string, LocalAssetRecord>();
    for (const file of profileFiles) {
      assets.set(file, {
        name: path.basename(file),
        kind: "avatar",
        contentType: mimeTypeFromImagePath(file),
        contentUrl: "",
        localPath: file,
        assetUrl: this.archiveFileUrl(file)
      });
    }
    this.applyAvatarAssets(assets);
  }

  private findProfileImageFiles(root: string): string[] {
    if (!fs.existsSync(root)) return [];
    const found: string[] = [];
    const stack = [root];
    while (stack.length > 0) {
      const current = stack.pop();
      if (!current) continue;
      for (const entry of fs.readdirSync(current, { withFileTypes: true })) {
        const next = path.join(current, entry.name);
        if (entry.isDirectory()) {
          stack.push(next);
          continue;
        }
        if (current.includes(`${path.sep}_profiles`) && /\.(avif|bmp|gif|jpe?g|png|svg|webp)$/i.test(entry.name)) {
          found.push(next);
        }
      }
    }
    return found;
  }

  private normalizeAvatarName(value: string): string {
    return value
      .replace(/\.[a-z0-9]{2,8}$/i, "")
      .replace(/-[a-z0-9]{6,12}$/i, "")
      .replace(/[-_]+/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  private rebuildFts(): void {
    this.db.exec("DELETE FROM message_fts");
    this.db.exec(`
      INSERT INTO message_fts (conversation_id, message_id, chat_title, sender_name, body_text, attachment_text)
      SELECT m.conversation_id, m.id, c.title, m.sender_name, m.body_text,
        COALESCE((SELECT GROUP_CONCAT(a.name, ' ') FROM attachments a WHERE a.message_id = m.id AND a.conversation_id = m.conversation_id), '')
      FROM messages m
      JOIN conversations c ON c.id = m.conversation_id
    `);
  }

  private normalizeChatType(chatType: string | null | undefined): string {
    if (chatType === "oneOnOne" || chatType === "group" || chatType === "meeting") return chatType;
    return "unknown";
  }

  private encodeMessageCursor(createdAt: string | null, id: string): string {
    return Buffer.from(JSON.stringify({ createdAt: createdAt ?? "", id }), "utf8").toString("base64url");
  }

  private decodeMessageCursor(value: string): { createdAt: string; id: string } {
    try {
      const parsed = JSON.parse(Buffer.from(value, "base64url").toString("utf8")) as { createdAt?: unknown; id?: unknown };
      if (typeof parsed.id === "string") return { createdAt: typeof parsed.createdAt === "string" ? parsed.createdAt : "", id: parsed.id };
    } catch {
      // Fall through to an empty cursor so a malformed renderer request cannot crash the main process.
    }
    return { createdAt: "", id: "" };
  }
}
