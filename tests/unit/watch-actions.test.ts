/**
 * Unit tests for the watch-messages action (src/actions/watch-actions.ts).
 */

import { describe, it, expect, vi, beforeEach } from "vitest";
import { actions } from "../../src/actions/definitions.js";
import type { ActionDefinition } from "../../src/actions/formatters.js";
import type { TeamsClient } from "../../src/teams-client.js";
import type { Message } from "../../src/types.js";

function createMockClient(
  overrides: Partial<Record<keyof TeamsClient, unknown>> = {},
): TeamsClient {
  return {
    getMessages: vi.fn().mockResolvedValue([]),
    findConversation: vi.fn(),
    findOneOnOneConversation: vi.fn(),
    ...overrides,
  } as unknown as TeamsClient;
}

function makeMessage(overrides: Partial<Message> = {}): Message {
  return {
    id: "1773000000000",
    messageType: "RichText/Html",
    senderMri: "8:orgid:user-1",
    senderDisplayName: "Test User",
    content: "<p>Hello world</p>",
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

function getAction(name: string): ActionDefinition {
  const action = actions.find((action) => action.name === name);
  if (!action) throw new Error(`Action "${name}" not found`);
  return action;
}

const action = getAction("watch-messages");

beforeEach(() => {
  vi.resetAllMocks();
});

describe("watch-messages action", () => {
  it("collects new messages and returns a resume cursor", async () => {
    const message = makeMessage({ id: "m1" });
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([message]),
    });

    const result = (await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      since: "2026-03-16T09:00:00.000Z",
      timeoutSeconds: 0.05,
      intervalMs: 1,
      maxEvents: 1,
    })) as {
      messages: Message[];
      cursor: string | null;
      stopReason: string;
      conversationId: string;
    };

    expect(client.getMessages).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      expect.objectContaining({ pageSize: 100, maxPages: 3 }),
    );
    expect(result.messages.map((m) => m.id)).toEqual(["m1"]);
    expect(result.cursor).toBe("2026-03-16T10:00:00.000Z");
    expect(result.stopReason).toBe("max-events");
    expect(result.conversationId).toBe("19:direct@thread.v2");
  });

  it("resolves conversation by chat name", async () => {
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue({
        id: "19:resolved@thread.v2",
        topic: "Design Review",
      }),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      timeoutSeconds: 0.05,
      intervalMs: 1,
    })) as { conversationId: string; conversation: string };

    expect(result.conversationId).toBe("19:resolved@thread.v2");
    expect(result.conversation).toBe("Design Review");
  });

  it("appends ;messageid= for channel thread watches", async () => {
    const client = createMockClient();

    const result = (await action.execute(client, {
      conversationId: "19:channel@thread.tacv2",
      messageId: "12345",
      timeoutSeconds: 0.05,
      intervalMs: 1,
    })) as { conversationId: string };

    expect(result.conversationId).toBe(
      "19:channel@thread.tacv2;messageid=12345",
    );
    expect(client.getMessages).toHaveBeenCalledWith(
      "19:channel@thread.tacv2;messageid=12345",
      expect.anything(),
    );
  });

  it("returns empty result with timeout stopReason when nothing arrives", async () => {
    const client = createMockClient();

    const result = (await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      since: "2026-03-16T09:00:00.000Z",
      timeoutSeconds: 0.05,
      intervalMs: 1,
    })) as { messages: Message[]; stopReason: string; cursor: string | null };

    expect(result.messages).toHaveLength(0);
    expect(result.stopReason).toBe("timeout");
    expect(result.cursor).toBeNull();
  });

  it("rejects non-positive timeoutSeconds", async () => {
    const client = createMockClient();
    await expect(
      action.execute(client, {
        conversationId: "19:direct@thread.v2",
        timeoutSeconds: 0,
      }),
    ).rejects.toThrow("timeoutSeconds must be greater than 0");
  });

  it("formats results with cursor and message details", () => {
    const output = action.formatConcise({
      conversation: "Design Review",
      conversationId: "19:resolved@thread.v2",
      messages: [makeMessage({ id: "m1" })],
      cursor: "2026-03-16T10:00:00.000Z",
      stopReason: "max-events",
      polls: 3,
      errors: 0,
    });

    expect(output).toContain("## Watch Results");
    expect(output).toContain("Design Review");
    expect(output).toContain("max-events");
    expect(output).toContain("2026-03-16T10:00:00.000Z");
    expect(output).toContain("Test User");
    expect(output).toContain("[ID: m1]");
  });

  it("formats empty results", () => {
    const output = action.formatConcise({
      conversation: "Design Review",
      conversationId: "19:resolved@thread.v2",
      messages: [],
      cursor: null,
      stopReason: "timeout",
      polls: 6,
      errors: 1,
    });

    expect(output).toContain("No new messages.");
    expect(output).not.toContain("**Cursor:**");
  });
});
