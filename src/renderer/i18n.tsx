import { createContext, useContext } from "react";
import type { ReactNode } from "react";
import type { AppLanguage } from "../shared/types";

const en = {
  chats: "Chats",
  search: "Search",
  storage: "Storage",
  settings: "Settings",
  readOnlyBackup: "Read-only backup",
  searchArchive: "Search archive",
  extractFromMicrosoft: "Extract from Microsoft",
  messagesStoredLocally: "{count} messages stored locally",
  conversationsIndexed: "conversations indexed",
  attachmentsReferenced: "attachments referenced",
  localStorage: "Local storage",
  backupNotCreated: "Backup folder not created yet",
  databaseNotCreated: "Database not created yet",
  importJsonl: "Import JSONL",
  importHtml: "Import HTML",
  loadDemo: "Load Demo",
  resetArchive: "Reset Archive",
  noArchiveLoaded: "No archive loaded",
  emptyTitle: "Start with a Teams backup or import an existing export.",
  emptyCopy: "Everything stays on this machine. The viewer is read-only and keeps raw data beside a searchable local index.",
  extractTeams: "Extract from Microsoft Teams",
  importJsonlBackup: "Import JSONL Backup",
  importHtmlExport: "Import HTML Export",
  loadDemoData: "Load Demo Data",
  typeToSearch: "Type in the search box to find messages, senders, chat names, and attachments.",
  results: "{count} results",
  noMatches: "No matches found.",
  noChats: "No chats loaded yet.",
  messages: "messages",
  archivedMessages: "archived messages",
  oneOnOne: "Direct chat",
  groupChat: "Group chat",
  meetingChat: "Meeting chat",
  chat: "Chat",
  shared: "Shared",
  selectChat: "Select a chat",
  participants: "Participants",
  viewParticipants: "View participants",
  findInChat: "Find in chat",
  closeSearch: "Close search",
  enterKeyword: "Enter a search keyword...",
  allSenders: "All senders",
  attachments: "Attachments",
  clearFilters: "Clear filters",
  archiveReadOnly: "Archive is read-only",
  sendingDisabled: "Messages and attachments are preserved for viewing. Sending is disabled.",
  files: "{count} files",
  availableLocal: "Available in local backup",
  notAvailable: "Not available",
  noSharedFiles: "No shared files captured for this chat.",
  loading: "Loading...",
  loadOlder: "Load older messages ({loaded} of {total})",
  noFilterMatches: "No messages match these filters",
  showingMessages: "Showing {loaded} of {total} messages",
  edited: "Edited",
  deleted: "Deleted",
  currentUser: "Current User",
  messageIdentity: "Message identity",
  pickFromChat: "Pick from this chat",
  chooseParticipant: "Choose participant",
  displayName: "Display name",
  email: "Email",
  userId: "User ID",
  clear: "Clear",
  save: "Save",
  close: "Close",
  noEmail: "No email captured",
  noParticipants: "No participants captured for this chat.",
  setCurrentUser: "Set current user",
  download: "Download",
  zoomOut: "Zoom out",
  zoomIn: "Zoom in",
  resetZoom: "Reset zoom",
  saveImage: "Save image",
  microsoftGraph: "Microsoft Graph",
  extractChats: "Extract chats",
  clientId: "Client ID",
  tenant: "Tenant",
  scopes: "Scopes",
  startExtraction: "Start extraction",
  preferences: "Preferences",
  appearanceAndLanguage: "Appearance and language",
  theme: "Theme",
  themeHelp: "Choose how the archive viewer looks.",
  followSystem: "Follow system",
  light: "Light",
  dark: "Dark",
  language: "Language",
  languageHelp: "Changes the viewer interface. Archived message content is never translated.",
  version: "Version",
  appInformation: "App information",
  appName: "Teams Archive Viewer",
  preferencesSaved: "Preferences saved.",
  archiveResetConfirm: "Clear all indexed chats and local backups? This cannot be undone.",
  archiveReset: "Archive reset. Ready for a new extraction or import.",
  pressEnter: "Press Enter",
  finding: "Finding...",
  chooseBackupFolder: "Choose a backup folder..."
} as const;

type TranslationKey = keyof typeof en;
type TranslationValues = Partial<Record<string, string | number>>;
type Catalog = Partial<Record<TranslationKey, string>>;

const catalogs: Record<AppLanguage, Catalog> = {
  en,
  "zh-CN": {
    chats: "聊天", search: "搜索", storage: "存储", settings: "设置", readOnlyBackup: "只读备份",
    searchArchive: "搜索存档", extractFromMicrosoft: "从 Microsoft 提取", messagesStoredLocally: "本地存储了 {count} 条消息",
    conversationsIndexed: "个已索引会话", attachmentsReferenced: "个附件引用", localStorage: "本地存储",
    importJsonl: "导入 JSONL", importHtml: "导入 HTML", loadDemo: "加载演示", resetArchive: "重置存档",
    noArchiveLoaded: "尚未加载存档", emptyTitle: "从 Teams 备份开始，或导入现有导出文件。",
    emptyCopy: "所有数据都保留在此设备上。查看器为只读，并在原始数据旁维护可搜索的本地索引。",
    extractTeams: "从 Microsoft Teams 提取", importJsonlBackup: "导入 JSONL 备份", importHtmlExport: "导入 HTML 导出", loadDemoData: "加载演示数据",
    typeToSearch: "在搜索框中输入内容，以查找消息、发件人、聊天名称和附件。", results: "{count} 个结果", noMatches: "未找到匹配项。", noChats: "尚未加载聊天。",
    messages: "条消息", archivedMessages: "条已存档消息", oneOnOne: "一对一聊天", groupChat: "群聊", meetingChat: "会议聊天",
    chat: "聊天", shared: "共享", selectChat: "选择聊天", participants: "参与者", viewParticipants: "查看参与者", findInChat: "在聊天中查找",
    closeSearch: "关闭搜索", enterKeyword: "输入搜索关键词...", allSenders: "所有发件人", attachments: "附件", clearFilters: "清除筛选",
    archiveReadOnly: "存档为只读", sendingDisabled: "消息和附件仅供查看，发送功能已禁用。", files: "{count} 个文件", availableLocal: "本地备份中可用", notAvailable: "不可用", noSharedFiles: "此聊天没有已保存的共享文件。",
    loading: "正在加载...", loadOlder: "加载更早的消息（{loaded}/{total}）", noFilterMatches: "没有符合筛选条件的消息", showingMessages: "正在显示 {loaded}/{total} 条消息",
    edited: "已编辑", deleted: "已删除", currentUser: "当前用户", messageIdentity: "消息身份", pickFromChat: "从此聊天中选择", chooseParticipant: "选择参与者",
    displayName: "显示名称", email: "电子邮件", userId: "用户 ID", clear: "清除", save: "保存", close: "关闭", noEmail: "未保存电子邮件", noParticipants: "此聊天未保存参与者。", setCurrentUser: "设置当前用户",
    download: "下载", zoomOut: "缩小", zoomIn: "放大", resetZoom: "重置缩放", saveImage: "保存图片", microsoftGraph: "Microsoft Graph", extractChats: "提取聊天",
    clientId: "客户端 ID", tenant: "租户", scopes: "权限范围", startExtraction: "开始提取", preferences: "偏好设置", appearanceAndLanguage: "外观和语言",
    theme: "主题", themeHelp: "选择存档查看器的外观。", followSystem: "跟随系统", light: "浅色", dark: "深色", language: "语言",
    languageHelp: "更改查看器界面。存档消息内容不会被翻译。", version: "版本", appInformation: "应用信息", preferencesSaved: "偏好设置已保存。",
    archiveResetConfirm: "清除所有已索引聊天和本地备份？此操作无法撤销。", archiveReset: "存档已重置，可以开始新的提取或导入。", pressEnter: "按 Enter", finding: "正在查找...", chooseBackupFolder: "选择备份文件夹..."
  },
  "zh-TW": {
    chats: "聊天", search: "搜尋", storage: "儲存空間", settings: "設定", readOnlyBackup: "唯讀備份", searchArchive: "搜尋封存",
    extractFromMicrosoft: "從 Microsoft 擷取", messagesStoredLocally: "本機已儲存 {count} 則訊息", conversationsIndexed: "個已建立索引的交談", attachmentsReferenced: "個附件參照",
    localStorage: "本機儲存空間", importJsonl: "匯入 JSONL", importHtml: "匯入 HTML", loadDemo: "載入示範", resetArchive: "重設封存",
    noArchiveLoaded: "尚未載入封存", emptyTitle: "從 Teams 備份開始，或匯入現有匯出檔。", emptyCopy: "所有資料都保留在此裝置上。檢視器為唯讀，並在原始資料旁保留可搜尋的本機索引。",
    extractTeams: "從 Microsoft Teams 擷取", importJsonlBackup: "匯入 JSONL 備份", importHtmlExport: "匯入 HTML 匯出", loadDemoData: "載入示範資料",
    typeToSearch: "在搜尋框中輸入內容，以尋找訊息、寄件者、聊天名稱和附件。", results: "{count} 個結果", noMatches: "找不到相符項目。", noChats: "尚未載入聊天。",
    messages: "則訊息", archivedMessages: "則已封存訊息", oneOnOne: "一對一聊天", groupChat: "群組聊天", meetingChat: "會議聊天", chat: "聊天", shared: "共用",
    selectChat: "選擇聊天", participants: "參與者", viewParticipants: "檢視參與者", findInChat: "在聊天中尋找", closeSearch: "關閉搜尋", enterKeyword: "輸入搜尋關鍵字...",
    allSenders: "所有寄件者", attachments: "附件", clearFilters: "清除篩選", archiveReadOnly: "封存為唯讀", sendingDisabled: "訊息和附件僅供檢視，傳送功能已停用。",
    files: "{count} 個檔案", availableLocal: "本機備份中可用", notAvailable: "無法使用", noSharedFiles: "此聊天沒有已儲存的共用檔案。", loading: "載入中...",
    loadOlder: "載入較早訊息（{loaded}/{total}）", noFilterMatches: "沒有符合篩選條件的訊息", showingMessages: "顯示 {loaded}/{total} 則訊息", edited: "已編輯", deleted: "已刪除",
    currentUser: "目前使用者", messageIdentity: "訊息身分", pickFromChat: "從此聊天選擇", chooseParticipant: "選擇參與者", displayName: "顯示名稱", email: "電子郵件", userId: "使用者 ID",
    clear: "清除", save: "儲存", close: "關閉", noEmail: "未儲存電子郵件", noParticipants: "此聊天未儲存參與者。", setCurrentUser: "設定目前使用者", download: "下載",
    zoomOut: "縮小", zoomIn: "放大", resetZoom: "重設縮放", saveImage: "儲存圖片", extractChats: "擷取聊天", clientId: "用戶端 ID", tenant: "租用戶", scopes: "權限範圍",
    startExtraction: "開始擷取", preferences: "偏好設定", appearanceAndLanguage: "外觀與語言", theme: "主題", themeHelp: "選擇封存檢視器的外觀。", followSystem: "跟隨系統", light: "淺色", dark: "深色",
    language: "語言", languageHelp: "變更檢視器介面。封存訊息內容不會翻譯。", version: "版本", appInformation: "應用程式資訊", preferencesSaved: "偏好設定已儲存。",
    archiveResetConfirm: "清除所有已建立索引的聊天和本機備份？此操作無法復原。", archiveReset: "封存已重設，可以開始新的擷取或匯入。", pressEnter: "按 Enter", finding: "尋找中...", chooseBackupFolder: "選擇備份資料夾..."
  },
  ja: {
    chats: "チャット", search: "検索", storage: "ストレージ", settings: "設定", readOnlyBackup: "読み取り専用バックアップ", searchArchive: "アーカイブを検索",
    extractFromMicrosoft: "Microsoft から抽出", messagesStoredLocally: "{count} 件のメッセージをローカルに保存", conversationsIndexed: "件の会話をインデックス化", attachmentsReferenced: "件の添付ファイル",
    localStorage: "ローカルストレージ", importJsonl: "JSONL をインポート", importHtml: "HTML をインポート", loadDemo: "デモを読み込む", resetArchive: "アーカイブをリセット",
    noArchiveLoaded: "アーカイブがありません", emptyTitle: "Teams バックアップまたは既存のエクスポートを読み込んでください。", extractTeams: "Microsoft Teams から抽出",
    importJsonlBackup: "JSONL バックアップをインポート", importHtmlExport: "HTML エクスポートをインポート", loadDemoData: "デモデータを読み込む", results: "{count} 件", noMatches: "一致する項目がありません。",
    noChats: "チャットが読み込まれていません。", messages: "件のメッセージ", archivedMessages: "件のアーカイブメッセージ", oneOnOne: "個人チャット", groupChat: "グループチャット", meetingChat: "会議チャット",
    chat: "チャット", shared: "共有", selectChat: "チャットを選択", participants: "参加者", viewParticipants: "参加者を表示", findInChat: "チャット内を検索", closeSearch: "検索を閉じる",
    enterKeyword: "検索キーワードを入力...", allSenders: "すべての送信者", attachments: "添付ファイル", clearFilters: "フィルターをクリア", archiveReadOnly: "アーカイブは読み取り専用です",
    sendingDisabled: "メッセージと添付ファイルは閲覧専用です。送信は無効です。", files: "{count} ファイル", availableLocal: "ローカルバックアップで利用可能", notAvailable: "利用不可", noSharedFiles: "共有ファイルはありません。",
    loading: "読み込み中...", loadOlder: "以前のメッセージを読み込む（{loaded}/{total}）", noFilterMatches: "条件に一致するメッセージはありません", showingMessages: "{total} 件中 {loaded} 件を表示",
    currentUser: "現在のユーザー", messageIdentity: "メッセージの本人設定", pickFromChat: "このチャットから選択", chooseParticipant: "参加者を選択", displayName: "表示名", email: "メール", userId: "ユーザー ID",
    clear: "クリア", save: "保存", close: "閉じる", noParticipants: "このチャットの参加者情報はありません。", setCurrentUser: "現在のユーザーを設定", download: "ダウンロード", zoomOut: "縮小", zoomIn: "拡大",
    resetZoom: "ズームをリセット", saveImage: "画像を保存", extractChats: "チャットを抽出", tenant: "テナント", scopes: "スコープ", startExtraction: "抽出を開始", preferences: "環境設定",
    appearanceAndLanguage: "外観と言語", theme: "テーマ", themeHelp: "アーカイブビューアーの外観を選択します。", followSystem: "システムに合わせる", light: "ライト", dark: "ダーク", language: "言語",
    languageHelp: "ビューアーの表示言語を変更します。アーカイブされたメッセージ本文は翻訳されません。", version: "バージョン", appInformation: "アプリ情報", preferencesSaved: "設定を保存しました。", pressEnter: "Enter を押す", finding: "検索中..."
  },
  es: {
    chats: "Chats", search: "Buscar", storage: "Almacenamiento", settings: "Configuración", readOnlyBackup: "Copia de solo lectura", searchArchive: "Buscar en el archivo",
    extractFromMicrosoft: "Extraer de Microsoft", messagesStoredLocally: "{count} mensajes guardados localmente", conversationsIndexed: "conversaciones indexadas", attachmentsReferenced: "archivos adjuntos referenciados",
    localStorage: "Almacenamiento local", importJsonl: "Importar JSONL", importHtml: "Importar HTML", loadDemo: "Cargar demo", resetArchive: "Restablecer archivo", noArchiveLoaded: "No hay archivo cargado",
    emptyTitle: "Comienza con una copia de Teams o importa una exportación existente.", extractTeams: "Extraer de Microsoft Teams", importJsonlBackup: "Importar copia JSONL", importHtmlExport: "Importar exportación HTML",
    loadDemoData: "Cargar datos de demo", typeToSearch: "Escribe para buscar mensajes, remitentes, chats y adjuntos.", results: "{count} resultados", noMatches: "No se encontraron coincidencias.", noChats: "No hay chats cargados.",
    messages: "mensajes", archivedMessages: "mensajes archivados", oneOnOne: "Chat directo", groupChat: "Chat grupal", meetingChat: "Chat de reunión", chat: "Chat", shared: "Compartido", selectChat: "Selecciona un chat",
    participants: "Participantes", viewParticipants: "Ver participantes", findInChat: "Buscar en el chat", closeSearch: "Cerrar búsqueda", enterKeyword: "Introduce una palabra clave...", allSenders: "Todos los remitentes",
    attachments: "Adjuntos", clearFilters: "Limpiar filtros", archiveReadOnly: "El archivo es de solo lectura", sendingDisabled: "Los mensajes y adjuntos se conservan para consulta. El envío está desactivado.", files: "{count} archivos",
    availableLocal: "Disponible en la copia local", notAvailable: "No disponible", noSharedFiles: "No hay archivos compartidos guardados.", loading: "Cargando...", loadOlder: "Cargar mensajes anteriores ({loaded} de {total})",
    noFilterMatches: "Ningún mensaje coincide con los filtros", showingMessages: "Mostrando {loaded} de {total} mensajes", edited: "Editado", deleted: "Eliminado", currentUser: "Usuario actual", messageIdentity: "Identidad de mensajes",
    pickFromChat: "Elegir de este chat", chooseParticipant: "Elegir participante", displayName: "Nombre visible", email: "Correo", userId: "ID de usuario", clear: "Limpiar", save: "Guardar", close: "Cerrar",
    noParticipants: "No se guardaron participantes para este chat.", setCurrentUser: "Definir usuario actual", download: "Descargar", zoomOut: "Alejar", zoomIn: "Acercar", resetZoom: "Restablecer zoom", saveImage: "Guardar imagen",
    extractChats: "Extraer chats", tenant: "Inquilino", scopes: "Permisos", startExtraction: "Iniciar extracción", preferences: "Preferencias", appearanceAndLanguage: "Apariencia e idioma", theme: "Tema",
    themeHelp: "Elige el aspecto del visor.", followSystem: "Seguir el sistema", light: "Claro", dark: "Oscuro", language: "Idioma", languageHelp: "Cambia la interfaz. El contenido archivado no se traduce.",
    version: "Versión", appInformation: "Información de la aplicación", preferencesSaved: "Preferencias guardadas.", pressEnter: "Pulsa Enter", finding: "Buscando..."
  },
  fr: {
    chats: "Conversations", search: "Rechercher", storage: "Stockage", settings: "Paramètres", readOnlyBackup: "Sauvegarde en lecture seule", searchArchive: "Rechercher dans l'archive",
    extractFromMicrosoft: "Extraire depuis Microsoft", messagesStoredLocally: "{count} messages stockés localement", localStorage: "Stockage local", importJsonl: "Importer JSONL", importHtml: "Importer HTML",
    loadDemo: "Charger la démo", resetArchive: "Réinitialiser l'archive", noArchiveLoaded: "Aucune archive chargée", extractTeams: "Extraire depuis Microsoft Teams", results: "{count} résultats",
    noMatches: "Aucun résultat.", noChats: "Aucune conversation chargée.", messages: "messages", oneOnOne: "Conversation directe", groupChat: "Conversation de groupe", meetingChat: "Conversation de réunion",
    chat: "Conversation", shared: "Partagé", selectChat: "Sélectionner une conversation", participants: "Participants", findInChat: "Rechercher dans la conversation", closeSearch: "Fermer la recherche",
    enterKeyword: "Saisir un mot-clé...", allSenders: "Tous les expéditeurs", attachments: "Pièces jointes", clearFilters: "Effacer les filtres", archiveReadOnly: "L'archive est en lecture seule",
    files: "{count} fichiers", availableLocal: "Disponible dans la sauvegarde locale", notAvailable: "Indisponible", loading: "Chargement...", currentUser: "Utilisateur actuel", messageIdentity: "Identité des messages",
    displayName: "Nom affiché", email: "E-mail", userId: "ID utilisateur", clear: "Effacer", save: "Enregistrer", close: "Fermer", download: "Télécharger", zoomOut: "Réduire", zoomIn: "Agrandir",
    startExtraction: "Démarrer l'extraction", preferences: "Préférences", appearanceAndLanguage: "Apparence et langue", theme: "Thème", followSystem: "Suivre le système", light: "Clair", dark: "Sombre",
    language: "Langue", languageHelp: "Modifie l'interface. Le contenu des messages archivés n'est jamais traduit.", version: "Version", appInformation: "Informations sur l'application", preferencesSaved: "Préférences enregistrées.", pressEnter: "Appuyez sur Entrée", finding: "Recherche..."
  },
  de: {
    chats: "Chats", search: "Suchen", storage: "Speicher", settings: "Einstellungen", readOnlyBackup: "Schreibgeschützte Sicherung", searchArchive: "Archiv durchsuchen",
    extractFromMicrosoft: "Von Microsoft extrahieren", messagesStoredLocally: "{count} Nachrichten lokal gespeichert", localStorage: "Lokaler Speicher", importJsonl: "JSONL importieren", importHtml: "HTML importieren",
    loadDemo: "Demo laden", resetArchive: "Archiv zurücksetzen", noArchiveLoaded: "Kein Archiv geladen", extractTeams: "Aus Microsoft Teams extrahieren", results: "{count} Ergebnisse", noMatches: "Keine Treffer gefunden.",
    noChats: "Noch keine Chats geladen.", messages: "Nachrichten", oneOnOne: "Direktchat", groupChat: "Gruppenchat", meetingChat: "Besprechungschat", chat: "Chat", shared: "Geteilt", selectChat: "Chat auswählen",
    participants: "Teilnehmer", findInChat: "Im Chat suchen", closeSearch: "Suche schließen", enterKeyword: "Suchbegriff eingeben...", allSenders: "Alle Absender", attachments: "Anhänge", clearFilters: "Filter löschen",
    archiveReadOnly: "Archiv ist schreibgeschützt", files: "{count} Dateien", availableLocal: "In lokaler Sicherung verfügbar", notAvailable: "Nicht verfügbar", loading: "Laden...", currentUser: "Aktueller Benutzer",
    messageIdentity: "Nachrichtenidentität", displayName: "Anzeigename", email: "E-Mail", userId: "Benutzer-ID", clear: "Löschen", save: "Speichern", close: "Schließen", download: "Herunterladen",
    zoomOut: "Verkleinern", zoomIn: "Vergrößern", startExtraction: "Extraktion starten", preferences: "Einstellungen", appearanceAndLanguage: "Darstellung und Sprache", theme: "Design",
    followSystem: "Systemeinstellung", light: "Hell", dark: "Dunkel", language: "Sprache", languageHelp: "Ändert die Oberfläche. Archivierte Nachrichten werden nicht übersetzt.", version: "Version",
    appInformation: "App-Informationen", preferencesSaved: "Einstellungen gespeichert.", pressEnter: "Enter drücken", finding: "Suche..."
  },
  pt: {
    chats: "Conversas", search: "Pesquisar", storage: "Armazenamento", settings: "Definições", readOnlyBackup: "Cópia só de leitura", searchArchive: "Pesquisar arquivo",
    extractFromMicrosoft: "Extrair da Microsoft", messagesStoredLocally: "{count} mensagens guardadas localmente", localStorage: "Armazenamento local", importJsonl: "Importar JSONL", importHtml: "Importar HTML",
    loadDemo: "Carregar demonstração", resetArchive: "Repor arquivo", noArchiveLoaded: "Nenhum arquivo carregado", extractTeams: "Extrair do Microsoft Teams", results: "{count} resultados", noMatches: "Nenhum resultado encontrado.",
    noChats: "Nenhuma conversa carregada.", messages: "mensagens", oneOnOne: "Conversa direta", groupChat: "Conversa de grupo", meetingChat: "Conversa de reunião", chat: "Conversa", shared: "Partilhado",
    selectChat: "Selecionar conversa", participants: "Participantes", findInChat: "Pesquisar na conversa", closeSearch: "Fechar pesquisa", enterKeyword: "Introduza uma palavra-chave...", allSenders: "Todos os remetentes",
    attachments: "Anexos", clearFilters: "Limpar filtros", archiveReadOnly: "O arquivo é só de leitura", files: "{count} ficheiros", availableLocal: "Disponível na cópia local", notAvailable: "Indisponível",
    loading: "A carregar...", currentUser: "Utilizador atual", messageIdentity: "Identidade das mensagens", displayName: "Nome de apresentação", email: "E-mail", userId: "ID de utilizador", clear: "Limpar",
    save: "Guardar", close: "Fechar", download: "Transferir", zoomOut: "Diminuir", zoomIn: "Aumentar", startExtraction: "Iniciar extração", preferences: "Preferências", appearanceAndLanguage: "Aspeto e idioma",
    theme: "Tema", followSystem: "Seguir sistema", light: "Claro", dark: "Escuro", language: "Idioma", languageHelp: "Altera a interface. As mensagens arquivadas não são traduzidas.", version: "Versão",
    appInformation: "Informações da aplicação", preferencesSaved: "Preferências guardadas.", pressEnter: "Prima Enter", finding: "A pesquisar..."
  },
  ko: {
    chats: "채팅", search: "검색", storage: "저장소", settings: "설정", readOnlyBackup: "읽기 전용 백업", searchArchive: "보관함 검색", extractFromMicrosoft: "Microsoft에서 추출",
    messagesStoredLocally: "메시지 {count}개 로컬 저장", localStorage: "로컬 저장소", importJsonl: "JSONL 가져오기", importHtml: "HTML 가져오기", loadDemo: "데모 불러오기", resetArchive: "보관함 초기화",
    noArchiveLoaded: "불러온 보관함 없음", extractTeams: "Microsoft Teams에서 추출", results: "결과 {count}개", noMatches: "일치하는 항목이 없습니다.", noChats: "불러온 채팅이 없습니다.", messages: "개 메시지",
    oneOnOne: "일대일 채팅", groupChat: "그룹 채팅", meetingChat: "회의 채팅", chat: "채팅", shared: "공유", selectChat: "채팅 선택", participants: "참가자", findInChat: "채팅에서 찾기",
    closeSearch: "검색 닫기", enterKeyword: "검색어 입력...", allSenders: "모든 보낸 사람", attachments: "첨부 파일", clearFilters: "필터 지우기", archiveReadOnly: "보관함은 읽기 전용입니다",
    files: "파일 {count}개", availableLocal: "로컬 백업에서 사용 가능", notAvailable: "사용할 수 없음", loading: "불러오는 중...", currentUser: "현재 사용자", messageIdentity: "메시지 사용자 설정",
    displayName: "표시 이름", email: "이메일", userId: "사용자 ID", clear: "지우기", save: "저장", close: "닫기", download: "다운로드", zoomOut: "축소", zoomIn: "확대",
    startExtraction: "추출 시작", preferences: "환경설정", appearanceAndLanguage: "모양 및 언어", theme: "테마", followSystem: "시스템 설정 사용", light: "라이트", dark: "다크", language: "언어",
    languageHelp: "뷰어 인터페이스를 변경합니다. 보관된 메시지 내용은 번역되지 않습니다.", version: "버전", appInformation: "앱 정보", preferencesSaved: "환경설정을 저장했습니다.", pressEnter: "Enter 누르기", finding: "찾는 중..."
  },
  ms: {
    chats: "Sembang", search: "Cari", storage: "Storan", settings: "Tetapan", readOnlyBackup: "Sandaran baca sahaja", searchArchive: "Cari arkib", extractFromMicrosoft: "Ekstrak daripada Microsoft",
    messagesStoredLocally: "{count} mesej disimpan secara setempat", conversationsIndexed: "perbualan diindeks", attachmentsReferenced: "lampiran dirujuk", localStorage: "Storan setempat",
    importJsonl: "Import JSONL", importHtml: "Import HTML", loadDemo: "Muat Demo", resetArchive: "Tetapkan Semula Arkib", noArchiveLoaded: "Tiada arkib dimuatkan",
    emptyTitle: "Mulakan dengan sandaran Teams atau import eksport sedia ada.", extractTeams: "Ekstrak daripada Microsoft Teams", importJsonlBackup: "Import Sandaran JSONL", importHtmlExport: "Import Eksport HTML",
    loadDemoData: "Muat Data Demo", typeToSearch: "Taip untuk mencari mesej, pengirim, nama sembang dan lampiran.", results: "{count} hasil", noMatches: "Tiada padanan ditemui.", noChats: "Tiada sembang dimuatkan.",
    messages: "mesej", archivedMessages: "mesej diarkibkan", oneOnOne: "Sembang terus", groupChat: "Sembang kumpulan", meetingChat: "Sembang mesyuarat", chat: "Sembang", shared: "Dikongsi",
    selectChat: "Pilih sembang", participants: "Peserta", viewParticipants: "Lihat peserta", findInChat: "Cari dalam sembang", closeSearch: "Tutup carian", enterKeyword: "Masukkan kata kunci...",
    allSenders: "Semua pengirim", attachments: "Lampiran", clearFilters: "Kosongkan penapis", archiveReadOnly: "Arkib adalah baca sahaja", sendingDisabled: "Mesej dan lampiran disimpan untuk dilihat. Penghantaran dilumpuhkan.",
    files: "{count} fail", availableLocal: "Tersedia dalam sandaran setempat", notAvailable: "Tidak tersedia", noSharedFiles: "Tiada fail dikongsi disimpan untuk sembang ini.", loading: "Memuatkan...",
    loadOlder: "Muat mesej terdahulu ({loaded} daripada {total})", noFilterMatches: "Tiada mesej sepadan dengan penapis", showingMessages: "Menunjukkan {loaded} daripada {total} mesej", edited: "Diedit", deleted: "Dipadam",
    currentUser: "Pengguna Semasa", messageIdentity: "Identiti mesej", pickFromChat: "Pilih daripada sembang ini", chooseParticipant: "Pilih peserta", displayName: "Nama paparan", email: "E-mel", userId: "ID Pengguna",
    clear: "Kosongkan", save: "Simpan", close: "Tutup", noEmail: "Tiada e-mel dirakam", noParticipants: "Tiada peserta dirakam untuk sembang ini.", setCurrentUser: "Tetapkan pengguna semasa",
    download: "Muat turun", zoomOut: "Zum keluar", zoomIn: "Zum masuk", resetZoom: "Tetapkan semula zum", saveImage: "Simpan imej", extractChats: "Ekstrak sembang", tenant: "Penyewa", scopes: "Skop",
    startExtraction: "Mulakan pengekstrakan", preferences: "Keutamaan", appearanceAndLanguage: "Penampilan dan bahasa", theme: "Tema", themeHelp: "Pilih rupa pemapar arkib.", followSystem: "Ikut sistem",
    light: "Cerah", dark: "Gelap", language: "Bahasa", languageHelp: "Menukar antara muka pemapar. Kandungan mesej yang diarkibkan tidak diterjemahkan.", version: "Versi", appInformation: "Maklumat aplikasi",
    preferencesSaved: "Keutamaan disimpan.", archiveResetConfirm: "Kosongkan semua sembang berindeks dan sandaran setempat? Ini tidak boleh dibuat asal.", archiveReset: "Arkib ditetapkan semula.", pressEnter: "Tekan Enter", finding: "Mencari..."
  }
};

export const languageOptions: Array<{ value: AppLanguage; label: string }> = [
  { value: "en", label: "English" },
  { value: "zh-CN", label: "简体中文" },
  { value: "zh-TW", label: "繁體中文" },
  { value: "ja", label: "日本語" },
  { value: "es", label: "Español" },
  { value: "fr", label: "Français" },
  { value: "de", label: "Deutsch" },
  { value: "pt", label: "Português" },
  { value: "ko", label: "한국어" },
  { value: "ms", label: "Bahasa Melayu" }
];

export const languageLocales: Record<AppLanguage, string> = {
  en: "en", "zh-CN": "zh-CN", "zh-TW": "zh-TW", ja: "ja", es: "es", fr: "fr", de: "de", pt: "pt", ko: "ko", ms: "ms"
};

export type Translate = (key: TranslationKey, values?: TranslationValues) => string;

export function createTranslator(language: AppLanguage): Translate {
  return (key, values = {}) => {
    let value = catalogs[language][key] ?? en[key];
    for (const [name, replacement] of Object.entries(values)) {
      value = value.replaceAll(`{${name}}`, String(replacement));
    }
    return value;
  };
}

const I18nContext = createContext({ t: createTranslator("en"), locale: "en" });

export function I18nProvider(props: { language: AppLanguage; children: ReactNode }): ReactNode {
  return <I18nContext.Provider value={{ t: createTranslator(props.language), locale: languageLocales[props.language] }}>{props.children}</I18nContext.Provider>;
}

export function useI18n(): { t: Translate; locale: string } {
  return useContext(I18nContext);
}
