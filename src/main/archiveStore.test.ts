import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ArchiveStore } from "./archiveStore";

let dir: string;
let store: ArchiveStore;

beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "teams-archive-test-"));
  store = new ArchiveStore(dir);
});

afterEach(() => {
  store.close();
  fs.rmSync(dir, { recursive: true, force: true });
});

describe("ArchiveStore", () => {
  it("dedupes demo messages and indexes search", () => {
    store.seedDemoData();
    store.seedDemoData();

    expect(store.getStats().messages).toBe(2);
    expect(store.search("backup").length).toBeGreaterThan(0);
  });

  it("resets indexed archive data and local backups", () => {
    store.seedDemoData();
    fs.writeFileSync(path.join(store.backupRoot, "sample.jsonl"), "{}\n");

    const result = store.resetArchive();

    expect(result.errors).toEqual([]);
    expect(store.getStats().conversations).toBe(0);
    expect(store.getStats().messages).toBe(0);
    expect(store.search("backup")).toEqual([]);
    expect(fs.existsSync(store.backupRoot)).toBe(true);
    expect(fs.existsSync(path.join(store.backupRoot, "sample.jsonl"))).toBe(false);
  });

  it("imports jsonl graph exports", () => {
    const backup = path.join(dir, "jsonl");
    fs.mkdirSync(backup);
    fs.writeFileSync(path.join(backup, "chats.jsonl"), `${JSON.stringify({ id: "c1", topic: "Ops", chatType: "group" })}\n`);
    fs.writeFileSync(path.join(backup, "chat_members.jsonl"), `${JSON.stringify({ chatId: "c1", member: { userId: "u1", displayName: "Ava" } })}\n`);
    fs.writeFileSync(path.join(backup, "chat_messages.jsonl"), `${JSON.stringify({
      chatId: "c1",
      message: {
        id: "m1",
        createdDateTime: "2026-01-01T00:00:00Z",
        body: { content: "<p>Hello archive</p>" },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: []
      }
    })}\n`);

    const result = store.importJsonlDirectory(backup);
    expect(result.messages).toBe(1);
    expect(store.listConversations()[0].title).toBe("Ops");
    expect(store.getMessages("c1")[0].bodyText).toBe("Hello archive");
  });
});
