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
    expect(store.listConversations()[0].participantCount).toBe(1);
    expect(store.getMessages("c1")[0].bodyText).toBe("Hello archive");
  });

  it("searches punctuation-heavy text without failing", () => {
    const backup = path.join(dir, "search-jsonl");
    fs.mkdirSync(backup);
    fs.writeFileSync(path.join(backup, "chats.jsonl"), `${JSON.stringify({ id: "search-chat", topic: "Search", chatType: "group" })}\n`);
    fs.writeFileSync(path.join(backup, "chat_messages.jsonl"), `${JSON.stringify({
      chatId: "search-chat",
      message: {
        id: "m-search",
        createdDateTime: "2026-01-01T00:00:00Z",
        body: { content: "<p>Check (alpha): done</p>" },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: []
      }
    })}\n`);

    store.importJsonlDirectory(backup);

    expect(store.search("(alpha):")[0].messageId).toBe("m-search");
  });

  it("imports jsonl graph exports asynchronously with progress", async () => {
    const backup = path.join(dir, "async-jsonl");
    fs.mkdirSync(backup);
    fs.writeFileSync(path.join(backup, "chats.jsonl"), `${JSON.stringify({ id: "c-async", topic: "Async Ops", chatType: "group" })}\n`);
    fs.writeFileSync(path.join(backup, "chat_members.jsonl"), `${JSON.stringify({ chatId: "c-async", member: { userId: "u1", displayName: "Ava", email: "ava@example.invalid" } })}\n`);
    const messages = Array.from({ length: 3 }, (_item, index) => JSON.stringify({
      chatId: "c-async",
      message: {
        id: `m${index}`,
        createdDateTime: new Date(Date.UTC(2026, 0, 1, 0, index)).toISOString(),
        body: { content: `<p>Async ${index}</p>` },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: []
      }
    })).join("\n");
    fs.writeFileSync(path.join(backup, "chat_messages.jsonl"), `${messages}\n`);
    const progress: string[] = [];

    const result = await store.importJsonlDirectoryAsync(backup, (update) => progress.push(`${update.phase}:${update.current ?? 0}/${update.total ?? 0}`));

    expect(result.messages).toBe(3);
    expect(progress.some((entry) => entry.startsWith("counting:"))).toBe(true);
    expect(progress).toContain("messages:3/3");
    expect(progress.at(-1)).toBe("done:3/3");
    expect(store.getConversationParticipants("c-async")[0].displayName).toBe("Ava");
    expect(store.getMessages("c-async")).toHaveLength(3);
  });

  it("persists the configured current user", () => {
    expect(store.getCurrentUser()).toBeNull();
    store.setCurrentUser({ userId: "u1", displayName: "Ava", email: "ava@example.invalid", avatarUrl: "archive-file://local/avatar" });
    expect(store.getCurrentUser()).toEqual({ userId: "u1", displayName: "Ava", email: "ava@example.invalid", avatarUrl: "archive-file://local/avatar" });

    store.close();
    store = new ArchiveStore(dir);

    expect(store.getCurrentUser()).toEqual({ userId: "u1", displayName: "Ava", email: "ava@example.invalid", avatarUrl: "archive-file://local/avatar" });
    store.setCurrentUser(null);
    expect(store.getCurrentUser()).toBeNull();
  });

  it("persists and validates appearance and language preferences", () => {
    expect(store.getPreferences()).toEqual({ theme: "system", language: "en" });
    expect(store.setPreferences({ theme: "dark", language: "zh-TW" })).toEqual({ theme: "dark", language: "zh-TW" });

    store.close();
    store = new ArchiveStore(dir);

    expect(store.getPreferences()).toEqual({ theme: "dark", language: "zh-TW" });
    expect(store.setPreferences({ theme: "invalid", language: "invalid" } as never)).toEqual({ theme: "system", language: "en" });
  });

  it("imports web-backup local image assets and rewrites message image sources", () => {
    const backup = path.join(dir, "web-backup");
    const imageDir = path.join(backup, "files", "Web Backup");
    fs.mkdirSync(imageDir, { recursive: true });
    const profileDir = path.join(backup, "files", "_profiles");
    fs.mkdirSync(profileDir, { recursive: true });
    fs.writeFileSync(path.join(backup, "chats.jsonl"), `${JSON.stringify({ id: "web-chat", topic: "Web Backup", chatType: "group" })}\n`);
    fs.writeFileSync(path.join(backup, "chat_members.jsonl"), `${JSON.stringify({ chatId: "web-chat", member: { userId: "u1", displayName: "Ava" } })}\n`);
    fs.writeFileSync(path.join(imageDir, "m1-image.jpg"), "fake image");
    fs.writeFileSync(path.join(profileDir, "Ava-abc123def0.jpg"), "fake avatar");

    const teamsImageUrl = "https://as-prod.asyncgw.teams.microsoft.com/image.jpg";
    const profileImageUrl = "https://teams.cloud.microsoft/profilepicturev2/?displayname=Ava";
    const queuedPdfUrl = "https://example.invalid/feedback.pdf?download=1";
    fs.writeFileSync(path.join(backup, "files.jsonl"), `${JSON.stringify({
      fileId: "f1",
      chatId: "web-chat",
      chatTopic: "Web Backup",
      messageId: "m1",
      name: "image.jpg",
      kind: "image",
      status: "downloaded",
      contentType: "image/jpeg",
      contentUrl: teamsImageUrl,
      localPath: "files/Web Backup/m1-image.jpg",
      source: "teams-web-dom"
    })}\n${JSON.stringify({
      fileId: "f-profile",
      chatId: "web-chat",
      chatTopic: "Web Backup",
      messageId: "profile-images",
      name: "Ava-abc123def0.jpg",
      kind: "avatar",
      status: "downloaded",
      contentType: "image/jpeg",
      contentUrl: profileImageUrl,
      localPath: "files/_profiles/Ava-abc123def0.jpg",
      source: "teams-web-dom"
    })}\n${JSON.stringify({
      fileId: "pdf1",
      chatId: "web-chat",
      chatTopic: "Web Backup",
      messageId: "m2",
      name: "Feedback.pdf",
      kind: "file",
      status: "queued",
      contentType: "application/pdf",
      contentUrl: queuedPdfUrl,
      localPath: "files/Web Backup/m2-Feedback.pdf",
      source: "teams-web-dom"
    })}\n`);
    fs.writeFileSync(path.join(backup, "chat_messages.jsonl"), `${JSON.stringify({
      chatId: "web-chat",
      message: {
        id: "m1",
        createdDateTime: "2026-01-01T00:00:00Z",
        body: { content: `<p>Saved image</p><img crossorigin="use-credentials" src="${teamsImageUrl}">` },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: [{ id: "different-image-id", name: "image.jpg", contentType: "image/jpeg" }]
      }
    })}\n${JSON.stringify({
      chatId: "web-chat",
      message: {
        id: "m2",
        createdDateTime: "2026-01-01T00:01:00Z",
        body: { content: "<p>Queued file</p>" },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: [{ id: "different-pdf-id", name: "Feedback.pdf", contentType: "application/pdf" }]
      }
    })}\n`);

    const result = store.importJsonlDirectory(backup);
    const messages = store.getMessages("web-chat");
    const message = messages.find((item) => item.id === "m1");
    const queuedMessage = messages.find((item) => item.id === "m2");

    expect(result.errors).toEqual([]);
    expect(message?.bodyHtml).toContain("archive-file://local/");
    expect(message?.bodyHtml).not.toContain(`src="${teamsImageUrl}"`);
    expect(message?.bodyHtml).not.toContain("crossorigin");
    expect(message?.attachments[0].url).toMatch(/^archive-file:\/\/local\//);
    expect(message?.attachments[0].localPath).toContain(path.join("web-backup-assets"));
    expect(message?.attachments[0].available).toBe(true);
    expect(fs.existsSync(message?.attachments[0].localPath ?? "")).toBe(true);
    expect(queuedMessage?.attachments[0]).toMatchObject({
      name: "Feedback.pdf",
      url: queuedPdfUrl,
      localPath: null,
      status: "queued",
      available: false
    });
    expect(store.getConversationParticipants("web-chat")[0].avatarUrl).toMatch(/^archive-file:\/\/local\//);
    expect(message?.senderAvatarUrl).toMatch(/^archive-file:\/\/local\//);
  });

  it("backfills participant counts from message senders when members are missing", () => {
    const backup = path.join(dir, "sender-only");
    fs.mkdirSync(backup);
    fs.writeFileSync(path.join(backup, "chats.jsonl"), `${JSON.stringify({ id: "c2", topic: "No Members", chatType: "group" })}\n`);
    fs.writeFileSync(path.join(backup, "chat_messages.jsonl"), `${JSON.stringify({
      chatId: "c2",
      message: {
        id: "m1",
        createdDateTime: "2026-01-01T00:00:00Z",
        body: { content: "<p>Hello</p>" },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: []
      }
    })}\n${JSON.stringify({
      chatId: "c2",
      message: {
        id: "m2",
        createdDateTime: "2026-01-01T00:01:00Z",
        body: { content: "<p>Again</p>" },
        from: { user: { id: "u1", displayName: "Ava" } },
        attachments: []
      }
    })}\n`);

    store.importJsonlDirectory(backup);

    expect(store.listConversations()[0].participantCount).toBe(1);
    expect(store.getConversationSenders("c2")).toEqual(["Ava"]);
  });

  it("returns message pages instead of loading a whole conversation", () => {
    const backup = path.join(dir, "paged");
    fs.mkdirSync(backup);
    fs.writeFileSync(path.join(backup, "chats.jsonl"), `${JSON.stringify({ id: "c3", topic: "Big Group", chatType: "group" })}\n`);
    const messages = Array.from({ length: 105 }, (_item, index) => JSON.stringify({
      chatId: "c3",
      message: {
        id: `m${String(index).padStart(3, "0")}`,
        createdDateTime: new Date(Date.UTC(2026, 0, 1, 0, index)).toISOString(),
        body: { content: `<p>Message ${index}</p>` },
        from: { user: { id: `u${index % 3}`, displayName: `Sender ${index % 3}` } },
        attachments: []
      }
    })).join("\n");
    fs.writeFileSync(path.join(backup, "chat_messages.jsonl"), `${messages}\n`);

    store.importJsonlDirectory(backup);
    const firstPage = store.getMessagePage("c3", { limit: 50 });
    const secondPage = store.getMessagePage("c3", { limit: 50, before: firstPage.nextCursor });

    expect(firstPage.messages).toHaveLength(50);
    expect(firstPage.total).toBe(105);
    expect(firstPage.hasMore).toBe(true);
    expect(firstPage.messages[0].bodyText).toBe("Message 55");
    expect(firstPage.messages.at(-1)?.bodyText).toBe("Message 104");
    expect(secondPage.messages).toHaveLength(50);
    expect(secondPage.messages[0].bodyText).toBe("Message 5");
    expect(secondPage.messages.at(-1)?.bodyText).toBe("Message 54");

    const aroundPage = store.getMessagePage("c3", { limit: 10, aroundMessageId: "m050" });
    expect(aroundPage.messages.map((message) => message.id)).toContain("m050");
    expect(aroundPage.messages.at(-1)?.bodyText).toBe("Message 50");

    const findResult = store.findInConversation("c3", "Message 50");
    expect(findResult).toEqual({ messageIds: ["m050"], total: 1 });
  });
});
