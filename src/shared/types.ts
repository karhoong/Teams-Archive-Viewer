export type ConversationType = "oneOnOne" | "group" | "meeting" | "unknown";

export interface ConversationSummary {
  id: string;
  title: string;
  type: ConversationType;
  source: string;
  lastMessageAt: string | null;
  lastMessagePreview: string | null;
  messageCount: number;
  participantCount: number;
  avatarUrl: string | null;
}

export interface AttachmentRecord {
  id: number;
  messageId: string;
  name: string;
  url: string | null;
  contentType: string | null;
  localPath: string | null;
  status: string | null;
  available: boolean;
}

export interface ParticipantRecord {
  id: number;
  conversationId: string;
  userId: string | null;
  displayName: string;
  email: string | null;
  avatarUrl: string | null;
}

export interface ArchiveMessage {
  id: string;
  conversationId: string;
  senderId: string | null;
  senderName: string;
  createdAt: string | null;
  editedAt: string | null;
  deletedAt: string | null;
  messageType: string;
  importance: string | null;
  senderAvatarUrl: string | null;
  bodyHtml: string;
  bodyText: string;
  hasAttachments: boolean;
  attachments: AttachmentRecord[];
}

export interface ArchiveStats {
  conversations: number;
  messages: number;
  attachments: number;
  backupRoot: string;
  databasePath: string;
}

export interface SearchResult {
  conversationId: string;
  conversationTitle: string;
  messageId: string;
  senderName: string;
  createdAt: string | null;
  snippet: string;
}

export interface ConversationFindResult {
  messageIds: string[];
  total: number;
}

export interface MessageFilters {
  query?: string;
  sender?: string;
  dateFrom?: string;
  dateTo?: string;
  hasAttachments?: boolean;
  showDeleted?: boolean;
  showEdited?: boolean;
}

export interface MessagePageRequest {
  filters?: MessageFilters;
  limit?: number;
  before?: string | null;
  aroundMessageId?: string | null;
}

export interface MessagePage {
  messages: ArchiveMessage[];
  hasMore: boolean;
  nextCursor: string | null;
  total: number;
}

export interface DeviceCodeInfo {
  message: string;
  userCode: string;
  verificationUri: string;
  expiresIn: number;
}

export interface ExtractionProgress {
  phase: "auth" | "account" | "chats" | "members" | "messages" | "assets" | "import" | "done" | "error";
  message: string;
  current?: number;
  total?: number;
  chatTitle?: string;
  error?: string;
  deviceCode?: DeviceCodeInfo;
}

export interface ImportProgress {
  phase: "selecting" | "counting" | "assets" | "chats" | "messages" | "finalizing" | "done" | "error";
  message: string;
  current?: number;
  total?: number;
}

export interface ExtractionOptions {
  clientId: string;
  tenantId: string;
  scopes: string;
  includeInlineImages: boolean;
}

export interface ImportResult {
  conversations: number;
  messages: number;
  attachments: number;
  errors: string[];
}

export interface SaveImageResult {
  saved: boolean;
  path?: string;
}

export interface CurrentUser {
  userId: string | null;
  displayName: string;
  email: string | null;
  avatarUrl?: string | null;
}

export type ThemePreference = "system" | "light" | "dark";

export type AppLanguage = "en" | "zh-CN" | "zh-TW" | "ja" | "es" | "fr" | "de" | "pt" | "ko" | "ms";

export interface AppPreferences {
  theme: ThemePreference;
  language: AppLanguage;
}

export interface AppSnapshot {
  stats: ArchiveStats;
  conversations: ConversationSummary[];
  currentUser: CurrentUser | null;
  preferences: AppPreferences;
  appVersion: string;
}

export interface TeamsArchiveApi {
  getSnapshot(): Promise<AppSnapshot>;
  getMessages(conversationId: string, filters?: MessageFilters): Promise<ArchiveMessage[]>;
  getMessagePage(conversationId: string, request?: MessagePageRequest): Promise<MessagePage>;
  getConversationSenders(conversationId: string): Promise<string[]>;
  getConversationParticipants(conversationId: string): Promise<ParticipantRecord[]>;
  getConversationAttachments(conversationId: string): Promise<AttachmentRecord[]>;
  setCurrentUser(user: CurrentUser | null): Promise<CurrentUser | null>;
  setPreferences(preferences: AppPreferences): Promise<AppPreferences>;
  search(query: string): Promise<SearchResult[]>;
  findInConversation(conversationId: string, query: string, filters?: MessageFilters): Promise<ConversationFindResult>;
  startExtraction(options: ExtractionOptions): Promise<ImportResult>;
  importJsonlDirectory(): Promise<ImportResult | null>;
  importHtmlDirectory(): Promise<ImportResult | null>;
  seedDemoData(): Promise<ImportResult>;
  resetArchive(): Promise<ImportResult>;
  openExternal(url: string): Promise<void>;
  openArchiveFile(source: string): Promise<boolean>;
  saveImage(source: string, suggestedName?: string): Promise<SaveImageResult>;
  onExtractionProgress(callback: (progress: ExtractionProgress) => void): () => void;
  onImportProgress(callback: (progress: ImportProgress) => void): () => void;
}
