/**
 * Unit tests for the incremental message watcher (src/message-watcher.ts).
 *
 * Uses a mocked TeamsClient.getMessages to verify polling, deduplication,
 * the `since` floor, text filtering, backoff, and stop conditions.
 */

import { describe, it, expect, vi } from "vitest";
import { watchMessages } from "../../src/message-watcher.js";
import type { WatchStopReason } from "../../src/message-watcher.js";
import type { TeamsClient } from "../../src/teams-client.js";
import type { Message } from "../../src/types.js";

function makeClient(getMessages: ReturnType<typeof vi.fn>): TeamsClient {
  return { getMessages } as unknown as TeamsClient;
}

function makeMessage(overrides: Partial<Message> = {}): Message {
  return {
    id: "1773000000000",
    messageType: "RichText/Html",
    senderMri: "8:orgid:user-1",
    senderDisplayName: "Test User",
    content: "<p>Hello</p>",
    originalArrivalTime: "2026-03-16T10:00:00.000Z",
    composeTime: "2026-03-16T10:00:00.000Z",
    editTime: null,
    subject: null,
    isDeleted: false,
    reactions: [],
    followers: [],
    mentions: [],
    quotedMessageId: null,
    images: [],
    files: [],
    ...overrides,
  };
}

async function collect(
  client: TeamsClient,
  conversationId: string,
  options: Parameters<typeof watchMessages>[2] = {},
) {
  const batches = [];
  let stopReason: WatchStopReason | undefined;
  for await (const batch of watchMessages(client, conversationId, {
    intervalMs: 1,
    ...options,
    onDone: (reason) => {
      stopReason = reason;
      options.onDone?.(reason);
    },
  })) {
    batches.push(batch);
  }
  return { batches, stopReason };
}

describe("watchMessages", () => {
  it("emits new messages once and deduplicates across polls", async () => {
    const message = makeMessage({ id: "m1" });
    const getMessages = vi.fn().mockResolvedValue([message]);
    const client = makeClient(getMessages);

    const { batches, stopReason } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 30,
      maxEvents: 1,
    });

    expect(batches).toHaveLength(1);
    expect(batches[0].messages.map((m) => m.id)).toEqual(["m1"]);
    expect(batches[0].cursor).toBe("2026-03-16T10:00:00.000Z");
    expect(stopReason).toBe("max-events");
    expect(getMessages.mock.calls.length).toBeGreaterThanOrEqual(1);
  });

  it("does not re-emit messages already handled in later polls", async () => {
    const m1 = makeMessage({ id: "m1" });
    const m2 = makeMessage({
      id: "m2",
      originalArrivalTime: "2026-03-16T10:01:00.000Z",
    });
    const getMessages = vi
      .fn()
      .mockResolvedValueOnce([m1])
      .mockResolvedValue([m1, m2]);
    const client = makeClient(getMessages);

    const { batches } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 30,
      maxEvents: 2,
    });

    const emitted = batches.flatMap((b) => b.messages.map((m) => m.id));
    expect(emitted).toEqual(["m1", "m2"]);
  });

  it("skips messages at or before the since floor", async () => {
    const old = makeMessage({
      id: "old",
      originalArrivalTime: "2026-03-16T08:00:00.000Z",
    });
    const fresh = makeMessage({
      id: "fresh",
      originalArrivalTime: "2026-03-16T10:00:00.000Z",
    });
    const getMessages = vi.fn().mockResolvedValue([old, fresh]);
    const client = makeClient(getMessages);

    const { batches } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 20,
    });

    const emitted = batches.flatMap((b) => b.messages.map((m) => m.id));
    expect(emitted).toEqual(["fresh"]);
  });

  it("filters system and deleted messages when textOnly is set", async () => {
    const system = makeMessage({
      id: "sys",
      messageType: "ThreadActivity/AddMember",
    });
    const deleted = makeMessage({ id: "del", isDeleted: true });
    const text = makeMessage({ id: "txt" });
    const getMessages = vi.fn().mockResolvedValue([system, deleted, text]);
    const client = makeClient(getMessages);

    const { batches } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 20,
      textOnly: true,
    });

    const emitted = batches.flatMap((b) => b.messages.map((m) => m.id));
    expect(emitted).toEqual(["txt"]);
  });

  it("emits system messages when textOnly is false", async () => {
    const system = makeMessage({
      id: "sys",
      messageType: "ThreadActivity/AddMember",
    });
    const getMessages = vi.fn().mockResolvedValue([system]);
    const client = makeClient(getMessages);

    const { batches } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 20,
      textOnly: false,
    });

    const emitted = batches.flatMap((b) => b.messages.map((m) => m.id));
    expect(emitted).toEqual(["sys"]);
  });

  it("sorts messages oldest-first within a batch", async () => {
    const newer = makeMessage({
      id: "newer",
      originalArrivalTime: "2026-03-16T10:02:00.000Z",
    });
    const older = makeMessage({
      id: "older",
      originalArrivalTime: "2026-03-16T10:01:00.000Z",
    });
    const getMessages = vi.fn().mockResolvedValue([newer, older]);
    const client = makeClient(getMessages);

    const { batches } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 20,
      maxEvents: 2,
    });

    expect(batches[0].messages.map((m) => m.id)).toEqual(["older", "newer"]);
  });

  it("passes the overlap window as the fetch cursor", async () => {
    const getMessages = vi.fn().mockResolvedValue([]);
    const client = makeClient(getMessages);

    await collect(client, "conv-1", {
      since: "2026-03-16T10:00:00.000Z",
      overlapMs: 5000,
      timeoutMs: 10,
    });

    expect(getMessages).toHaveBeenCalledWith(
      "conv-1",
      expect.objectContaining({
        since: "2026-03-16T09:59:55.000Z",
      }),
    );
  });

  it("retries after poll errors with backoff and reports onError", async () => {
    const getMessages = vi
      .fn()
      .mockRejectedValueOnce(new Error("boom"))
      .mockResolvedValue([]);
    const client = makeClient(getMessages);
    const onError = vi.fn();

    const { stopReason } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 30,
      intervalMs: 1,
      maxBackoffMs: 5,
      onError,
    });

    expect(onError).toHaveBeenCalledTimes(1);
    expect(getMessages.mock.calls.length).toBeGreaterThanOrEqual(2);
    expect(stopReason).toBe("timeout");
  });

  it("stops on timeout when no messages arrive", async () => {
    const getMessages = vi.fn().mockResolvedValue([]);
    const client = makeClient(getMessages);

    const { batches, stopReason } = await collect(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      timeoutMs: 20,
    });

    expect(batches).toHaveLength(0);
    expect(stopReason).toBe("timeout");
  });

  it("stops when the abort signal fires", async () => {
    const controller = new AbortController();
    const getMessages = vi.fn().mockResolvedValue([]);
    const client = makeClient(getMessages);

    const batches = [];
    let stopReason: WatchStopReason | undefined;
    const iterator = watchMessages(client, "conv-1", {
      since: "2026-03-16T09:00:00.000Z",
      intervalMs: 5,
      signal: controller.signal,
      onDone: (reason) => {
        stopReason = reason;
      },
    });

    setTimeout(() => controller.abort(), 15);
    for await (const batch of iterator) {
      batches.push(batch);
    }

    expect(stopReason).toBe("aborted");
  });

  it("throws on an invalid since cursor", async () => {
    const client = makeClient(vi.fn());
    await expect(
      collect(client, "conv-1", { since: "not-a-date", timeoutMs: 10 }),
    ).rejects.toThrow('Invalid "since" cursor');
  });
});
