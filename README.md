# Teams Archive Viewer

Teams Archive Viewer is a local, read-only desktop application for browsing Microsoft Teams chat backups. It recreates the familiar conversation experience without connecting the archive to a live Teams session or allowing messages to be sent, edited, or deleted.

Current version: **1.0.1**

## Highlights

- Browse one-to-one, group, and meeting chats in a Teams-style timeline.
- Import large JSONL backups asynchronously with message-level progress.
- Import legacy HTML exports as a lower-fidelity fallback.
- Extract chats through Microsoft Graph device-code sign-in when tenant policy permits it.
- Search the complete archive or find every match inside the selected chat.
- Filter in-chat results by sender, date, and attachment presence.
- View participants and choose the current user so message alignment is correct.
- Display formatted messages, quoted replies, code blocks, tables, mentions, and system events.
- Open locally backed-up attachments and clearly identify unavailable files.
- Open images in a zoomable viewer and save a copy to another location.
- Browse files from the per-chat **Shared** tab.
- Choose light mode, dark mode, or the system appearance.
- Use the interface in English, Simplified Chinese, Traditional Chinese, Japanese, Spanish, French, German, Portuguese, Korean, or Malay.
- Keep the raw backup and searchable SQLite index on the local computer.

## Read-Only By Design

The application does not:

- send or modify Teams messages;
- upload files to Microsoft 365;
- synchronize live presence, calls, notifications, or reactions;
- bypass tenant consent or administrator-approval policies;
- persist Microsoft access or refresh tokens.

The disabled composer is a visual reminder that the archive is for viewing only.

## Getting Started

### Packaged Application

Choose the artifact that matches the destination computer:

| Platform | Artifact | Usage |
| --- | --- | --- |
| macOS Apple silicon | `Teams Archive Viewer-1.0.1-arm64-mac.dmg` | Open the DMG and drag the app into Applications. |
| macOS Intel | `Teams Archive Viewer-1.0.1-x64-mac.dmg` | Open the DMG and drag the app into Applications. |
| Windows x64 installer | `Teams Archive Viewer-1.0.1-x64-win.exe` | Run the installer. |
| Windows x64 portable | `Teams Archive Viewer-1.0.1-x64-win.zip` | Extract the ZIP and run the application executable. |
| Windows ARM64 portable | `Teams Archive Viewer-1.0.1-arm64-win.zip` | Extract the ZIP and run the application executable. |

Folders such as `mac-arm64/` and `win-unpacked/`, plus `.blockmap` and builder YAML files, are packaging output and are not required by end users.

Development builds are currently unsigned. Only run a build obtained from a source you trust.

On macOS, try **Control-click > Open** if Gatekeeper blocks the first launch. If macOS still quarantines a trusted local build:

```bash
xattr -dr com.apple.quarantine "/Applications/Teams Archive Viewer.app"
```

On Windows, an unsigned build may trigger Microsoft Defender SmartScreen. Use **More info > Run anyway** only after verifying the source of the file.

### First Launch

An empty archive presents two primary choices:

1. **Extract from Microsoft Teams** signs in with a browser code and downloads chats through Microsoft Graph.
2. **Import Backup** loads an existing JSONL or HTML backup from disk.

The Storage view also contains the import actions, demo data, archive locations, indexed totals, and the reset command.

After loading data:

1. Select a chat from the left sidebar.
2. Click the profile picture in the upper-right corner and choose your identity.
3. Use **Chat** for the message timeline or **Shared** for available attachments.
4. Use archive search from the left rail, or the search button in a chat for conversation-specific results.

## Importing Backups

### JSONL Backup

JSONL is the preferred, highest-fidelity import format. Select the folder containing the backup rather than an individual file.

Expected files are:

```text
backup-folder/
├── chats.jsonl
├── chat_members.jsonl
├── chat_messages.jsonl
├── files.jsonl             # optional web-backup file manifest
└── ...local files and profile images
```

Each line must contain one JSON record. `chat_messages.jsonl` uses a chat envelope containing `chatId`, chat metadata, and the original Graph-style `message` object.

For compatible web backups, the importer reads `files.jsonl`, copies available assets into application storage, and links attachments by file ID, URL, or a unique matching filename. Missing files remain visible in the message with an unavailable state.

Large message files are counted first, imported in batches, and reported through a progress dialog so the renderer remains responsive.

### HTML Export

Select the folder containing the exported HTML files. HTML import recovers conversations and visible message content, but it may not preserve every Teams-specific field, participant identifier, edit state, or attachment relationship.

Use JSONL whenever both formats are available.

## Microsoft Graph Extraction

Extraction uses OAuth 2.0 device-code authentication. The default values are editable in the extraction dialog:

```text
Client ID: 7f586887-37d3-4d1f-89cf-153c7d1bbe54
Tenant: organizations
Scopes: Chat.Read User.ReadBasic.All offline_access
```

The flow requests a device code, displays the Microsoft verification URL and code, and then reads:

```text
GET /me
GET /me/chats
GET /chats/{chat-id}/members
GET /chats/{chat-id}/messages
```

Pagination follows every `@odata.nextLink`. Temporary throttling and server errors are retried using `Retry-After` when supplied, with exponential backoff otherwise. Successful extraction writes timestamped raw JSONL files under the local backup directory and indexes them into SQLite.

### Tenant Approval

Some organizations prohibit user consent for `Chat.Read` or restrict unverified applications. When Microsoft displays **Approval required**, the application cannot bypass that policy.

Available options are:

- use an application registration approved by the tenant and enter its client ID;
- ask the tenant administrator to approve the delegated scopes; or
- import an offline backup instead.

For a custom Entra application registration, enable public client/device-code authentication and configure the delegated permissions shown above.

## Search And Message Loading

The archive is indexed with SQLite full-text search. Global search scans all indexed chats and opens the selected message in context.

The chat timeline loads messages in pages rather than rendering the whole conversation at once. **Find in chat** searches the database for the complete selected conversation, including messages that have not yet been loaded into the visible timeline. Submit the query with Enter; navigation controls jump between matches.

## Local Data And Privacy

Application data is stored under Electron's platform-specific user-data directory:

| Platform | Typical location |
| --- | --- |
| macOS | `~/Library/Application Support/Teams Archive Viewer/` |
| Windows | `%APPDATA%\Teams Archive Viewer\` |
| Linux | `~/.config/Teams Archive Viewer/` |

The Storage view shows the exact paths in use. The main local items are:

```text
archive.sqlite    Normalized conversations, messages, participants, attachments, preferences, and FTS index
backups/          Raw Graph extractions and copied assets from imported web backups
```

Security measures include:

- DOMPurify sanitization before archived HTML is rendered;
- removal of non-local image sources from message HTML;
- context isolation, renderer sandboxing, and disabled Node.js integration;
- a restricted local-file protocol for assets inside the backup directory;
- explicit user action before opening links, attachments, or save dialogs;
- in-memory-only Microsoft access tokens.

**Reset Archive** deletes indexed chats and the local `backups/` directory. It does not delete the original folder that you selected for import.

## Development

### Requirements

- Node.js 22 LTS and npm are recommended.
- Native build tools are required for `better-sqlite3`.
- macOS packaging requires Xcode Command Line Tools.
- Windows native builds require Visual Studio Build Tools with the Desktop development with C++ workload.

Install dependencies:

```bash
npm ci
```

Start the Electron development app:

```bash
npm run dev
```

### Commands

| Command | Purpose |
| --- | --- |
| `npm run dev` | Rebuild SQLite for Electron and start the development app. |
| `npm run build` | Type-check and build main, preload, and renderer output. |
| `npm test` | Rebuild SQLite for Node, run tests, then restore the Electron build. |
| `npm run rebuild:native` | Rebuild `better-sqlite3` for the installed Electron version. |
| `npm run rebuild:node` | Rebuild `better-sqlite3` for the current Node.js version. |
| `npm run dist` | Build release artifacts for the current host platform and architecture. |

The separate rebuild commands are important because Node.js and Electron use different native module ABIs.

### Packaging

Release output is written to `release/`.

```bash
npm run dist
```

`npm run dist` is the reliable default:

- macOS builds DMG and ZIP files for the current Mac architecture;
- Windows x64 builds ZIP and NSIS installer files;
- Windows ARM64 builds a portable ZIP;
- Linux builds for the current Linux architecture.

Explicit targets are also available:

```bash
# macOS
npm run dist:mac:arm64
npm run dist:mac:x64

# Windows
npm run dist:win:x64
npm run dist:win:arm64
npm run dist:win:installer
```

Because SQLite is a native dependency, build Windows releases on Windows and build each macOS architecture on a compatible Mac or correctly configured CI runner. `npm run dist:all` is intended for a build environment capable of compiling every requested native target.

The package contains only runtime modules and supported Electron language resources. Renderer dependencies are bundled by Vite and are not duplicated in the installer.

## Project Structure

```text
src/main/                 Electron lifecycle, IPC, Graph extraction, imports, and SQLite storage
src/preload/              Typed context-isolated renderer bridge
src/renderer/             React interface, localization, message rendering, and styles
src/shared/               Shared contracts and text utilities
resources/                Cross-platform application icons
scripts/dist.mjs          Host-aware release packaging
scripts/test-and-restore-native.mjs
                          Test runner with native ABI restoration
```

## Troubleshooting

### `NODE_MODULE_VERSION` mismatch

The SQLite module was built for Node.js instead of Electron, or the reverse.

For development:

```bash
npm run rebuild:native
npm run dev
```

For tests:

```bash
npm test
```

### Extraction shows `401` or `Approval required`

Confirm the tenant, client ID, and delegated scopes. A tenant administrator must approve access when organizational policy blocks user consent. Offline import remains available without Microsoft authentication.

### Attachment is marked unavailable

Confirm that `files.jsonl` and the referenced local files remain together in the selected backup folder. The importer can match by attachment ID, URL, or unique filename, but it cannot restore a file that was never downloaded.

### Search does not include newly imported messages

Wait for the import progress dialog to finish. If the import reported errors, inspect the selected backup for malformed JSONL records. Reset and re-import only after keeping a copy of the original backup.

### Packaging fails on another operating system

Run the platform-specific build on the target operating system. Electron itself can often be cross-packaged, but `better-sqlite3` must be compiled for the target OS and architecture.

## Known Limitations

- Version 1 focuses on chats; Teams channel posts are not extracted.
- Graph extraction is subject to Microsoft Graph availability, throttling, retention, and tenant policy.
- HTML imports cannot reproduce metadata that was absent from the exported page.
- Remote SharePoint or Teams attachment URLs may no longer be accessible; local backup files are preferred.
- Packaged builds are not yet code-signed or notarized.
