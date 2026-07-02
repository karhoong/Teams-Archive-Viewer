# Teams Archive Viewer

Read-only desktop viewer for Microsoft Teams chat backups.

This app is built for browsing your own archived Teams data locally. It looks and behaves like a Teams-style chat viewer, but it does not send messages, sync live state, or modify Microsoft Teams data.

## Features

- View 1:1 chats, group chats, and meeting chats from a local archive.
- Import JSONL backups produced by this app or compatible Teams web backup exports.
- Import older HTML exports as a lower-fidelity fallback.
- Browse chats with Teams-style navigation, message timeline, date separators, avatars, attachments, quoted replies, code blocks, tables, and inline images.
- Search across the full archive and find text inside a selected chat.
- Open available local attachments from the backup.
- Click images to open a zoomable image viewer and download them elsewhere.
- Choose the current user so sent/received message alignment is correct.
- Reset the local archive back to the first-run state.
- Store all indexed data locally in SQLite.

## What It Does Not Do

- It does not send messages.
- It does not edit, delete, or upload Teams content.
- It does not keep access tokens or refresh tokens after extraction.
- It does not bypass Microsoft tenant policies or admin approval requirements.
- It does not guarantee access to chats if your organization blocks the required Microsoft Graph permissions.

## Data Sources

### JSONL Backup

Preferred import format.

The app can import a backup folder containing files such as:

- `chats.jsonl`
- `chat_members.jsonl`
- `chat_messages.jsonl`
- `files.jsonl`

For web backup exports, local files and profile images are also imported when the paths in `files.jsonl` can be matched to the message attachments.

### HTML Export

HTML import is available as a fallback for older exports. It is lower fidelity because not every Teams-specific field can be recovered from HTML.

### Microsoft Graph Extraction

The app includes an extraction flow using Microsoft OAuth device-code sign-in.

Default scopes:

```text
Chat.Read User.ReadBasic.All offline_access
```

The extraction flow fetches:

- `/me`
- `/me/chats`
- `/chats/{id}/members`
- `/chats/{id}/messages`

If your Microsoft tenant requires admin approval for `Chat.Read`, extraction will stop at the Microsoft approval prompt. In that case, use offline import from an existing backup.

## Local Storage

Runtime data is stored in the Electron user data directory for the app.

The Storage view in the app shows:

- SQLite database path
- Backup folder path
- Conversation/message/attachment counts

The app keeps:

- Raw backup data in a local backup folder
- Normalized searchable data in SQLite
- Imported web backup assets copied into local app storage

## Security Notes

- Message HTML is sanitized before rendering.
- Scripts from imported exports are not executed.
- Attachments and external links are opened only after user action.
- Access and refresh tokens are not persisted.
- Backups stay local unless you manually copy or upload them.

## Development

Requirements:

- Node.js
- npm
- Platform build tools for native modules

Install dependencies:

```bash
npm ci
```

Run in development:

```bash
npm run dev
```

Build TypeScript and Vite output:

```bash
npm run build
```

Run tests:

```bash
npm test
```

## Packaging

Packaged artifacts are written to:

```text
release/
```

Default packaging:

```bash
npm run dist
```

`npm run dist` is host-aware because the app uses `better-sqlite3`, a native dependency.

- On macOS ARM64, it builds macOS ARM64 artifacts.
- On Windows x64, it builds Windows x64 ZIP and installer artifacts.
- On Windows ARM64, it builds Windows ARM64 ZIP artifacts.
- On Linux, it builds Linux artifacts for the current architecture.

The script rebuilds native modules after packaging so local development remains usable.

### Explicit Packaging Commands

macOS:

```bash
npm run dist:mac:arm64
npm run dist:mac:x64
```

Windows:

```bash
npm run dist:win:x64
npm run dist:win:arm64
npm run dist:win:installer
```

All-target packaging:

```bash
npm run dist:all
```

Use `dist:all` only in an environment that can build the requested native targets. For reliable Windows x64 output, run on a Windows x64 machine or CI runner:

```powershell
npm ci
npm run dist:win:x64
```

## Artifact Names

Artifacts include the target architecture in the filename.

Examples:

```text
Teams Archive Viewer-1.0.0-arm64-mac.dmg
Teams Archive Viewer-1.0.0-x64-win.zip
Teams Archive Viewer-1.0.0-x64-win.exe
Teams Archive Viewer-1.0.0-arm64-win.zip
```

Files such as `.blockmap`, unpacked app folders, and builder debug files are packaging metadata and are not usually distributed to users.

## Troubleshooting

### Admin Approval Required During Extraction

Your Microsoft tenant is blocking one or more Graph permissions. This app cannot bypass that. Use offline import, or ask the tenant admin to approve the required scopes.

### Windows Build Fails From macOS

Build Windows packages on Windows when possible. Native modules such as `better-sqlite3` must match the target platform and architecture.

### Dev Fails After Packaging

Rebuild the Electron native module:

```bash
npm run rebuild:native
```

### Search Does Not Find Newly Imported Data

Try restarting the app first. If the data is still wrong, use Reset Archive and import the backup again.

## Repository Hygiene

Ignored local output includes:

- `node_modules/`
- `out/`
- `dist/`
- `release/`
- environment files
- logs
- packaged installers and archives

