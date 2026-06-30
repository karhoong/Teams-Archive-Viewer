import fs from "node:fs";
import path from "node:path";
import type { DeviceCodeInfo, ExtractionOptions, ExtractionProgress, ImportResult } from "../shared/types";
import { graphFetchArray, graphFetchJson } from "./lib/retry";
import type { ArchiveStore } from "./archiveStore";

const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";

interface TokenResponse {
  access_token: string;
}

interface DeviceCodeResponse {
  device_code: string;
  user_code: string;
  verification_uri: string;
  expires_in: number;
  interval: number;
  message: string;
}

interface GraphChat {
  id: string;
  topic?: string | null;
  chatType?: string | null;
}

export class GraphExtractor {
  constructor(private store: ArchiveStore) {}

  async run(options: ExtractionOptions, progress: (event: ExtractionProgress) => void): Promise<ImportResult> {
    const backupDir = path.join(this.store.backupRoot, new Date().toISOString().replace(/[:.]/g, "-"));
    fs.mkdirSync(backupDir, { recursive: true });

    const token = await this.authenticate(options, progress);

    progress({ phase: "account", message: "Checking signed-in account..." });
    await this.writeJsonl(path.join(backupDir, "account.jsonl"), [await graphFetchJson(`${GRAPH_ROOT}/me`, token)]);

    progress({ phase: "chats", message: "Listing chats..." });
    const chats = await graphFetchArray<GraphChat>(`${GRAPH_ROOT}/me/chats?$top=50`, token);
    await this.writeJsonl(path.join(backupDir, "chats.jsonl"), chats);

    let current = 0;
    for (const chat of chats) {
      current += 1;
      const chatTitle = chat.topic || chat.id;
      progress({ phase: "members", message: "Fetching chat members...", current, total: chats.length, chatTitle });
      const members = await graphFetchArray(`${GRAPH_ROOT}/chats/${encodeURIComponent(chat.id)}/members`, token);
      await this.appendJsonl(path.join(backupDir, "chat_members.jsonl"), members.map((member) => ({ chatId: chat.id, member })));

      progress({ phase: "messages", message: "Fetching chat messages...", current, total: chats.length, chatTitle });
      const messages = await graphFetchArray(`${GRAPH_ROOT}/chats/${encodeURIComponent(chat.id)}/messages?$top=50`, token);
      await this.appendJsonl(path.join(backupDir, "chat_messages.jsonl"), messages.map((message) => ({
        sourceType: "chat",
        chatId: chat.id,
        chatTopic: chat.topic ?? null,
        chatType: chat.chatType ?? null,
        message
      })));
    }

    progress({ phase: "import", message: "Indexing backup into local archive..." });
    const result = this.store.importJsonlDirectory(backupDir);
    progress({ phase: "done", message: `Imported ${result.messages} messages from ${result.conversations} chats.` });
    return result;
  }

  private async authenticate(options: ExtractionOptions, progress: (event: ExtractionProgress) => void): Promise<string> {
    const authority = `https://login.microsoftonline.com/${options.tenantId}/oauth2/v2.0`;
    const device = await this.postForm<DeviceCodeResponse>(`${authority}/devicecode`, {
      client_id: options.clientId,
      scope: options.scopes
    });

    const deviceCode: DeviceCodeInfo = {
      message: device.message,
      userCode: device.user_code,
      verificationUri: device.verification_uri,
      expiresIn: device.expires_in
    };
    progress({ phase: "auth", message: device.message, deviceCode });

    const deadline = Date.now() + device.expires_in * 1000;
    const interval = Math.max(device.interval * 1000, 1000);

    while (Date.now() < deadline) {
      await new Promise((resolve) => setTimeout(resolve, interval));
      const response = await fetch(`${authority}/token`, {
        method: "POST",
        headers: { "content-type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({
          grant_type: "urn:ietf:params:oauth:grant-type:device_code",
          client_id: options.clientId,
          device_code: device.device_code
        })
      });
      const body = await response.json().catch(() => ({}));
      if (response.ok) return (body as TokenResponse).access_token;
      if (body.error === "authorization_pending") continue;
      if (body.error === "slow_down") {
        await new Promise((resolve) => setTimeout(resolve, interval));
        continue;
      }
      throw new Error(body.error_description || body.error || "Microsoft sign-in failed.");
    }

    throw new Error("Microsoft sign-in timed out before approval completed.");
  }

  private async postForm<T>(url: string, params: Record<string, string>): Promise<T> {
    const response = await fetch(url, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams(params)
    });
    const body = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(body.error_description || body.error || response.statusText);
    return body as T;
  }

  private async writeJsonl(file: string, records: unknown[]): Promise<void> {
    await fs.promises.writeFile(file, records.map((record) => JSON.stringify(record)).join("\n") + "\n");
  }

  private async appendJsonl(file: string, records: unknown[]): Promise<void> {
    if (records.length === 0) return;
    await fs.promises.appendFile(file, records.map((record) => JSON.stringify(record)).join("\n") + "\n");
  }
}
