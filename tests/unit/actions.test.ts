/**
 * Unit tests for the unified action definitions (src/actions.ts).
 *
 * These tests verify that:
 *   - Execute functions call correct TeamsClient methods with correct params
 *   - Conversation resolution (conversationId, chat, to) works
 *   - Text-only filtering is applied correctly
 *   - Format functions produce expected human-readable output
 *   - Parameter definitions are complete and consistent
 */

import { describe, it, expect, vi, beforeEach, afterEach } from "vitest";
import { actions } from "../../src/actions/definitions.js";
import { formatOutput } from "../../src/actions/formatters.js";
import type {
  ActionDefinition,
  OutputFormat,
} from "../../src/actions/formatters.js";
import type { DescribeImageResult } from "../../src/actions/image-description-actions.js";
import type { TeamsClient } from "../../src/teams-client.js";
import type {
  Conversation,
  Message,
  Member,
  OneOnOneSearchResult,
  SentMessage,
  EditedMessage,
  DeletedMessage,
  ReactionResult,
  ScheduledMessage,
  DeleteMode,
} from "../../src/types.js";

// ── Mock client factory ──────────────────────────────────────────────

function createMockClient(
  overrides: Partial<Record<keyof TeamsClient, unknown>> = {},
): TeamsClient {
  return {
    listConversations: vi.fn(),
    findConversation: vi.fn(),
    findOneOnOneConversation: vi.fn(),
    getProfiles: vi.fn(),
    findPeople: vi.fn(),
    findChats: vi.fn(),
    searchMessages: vi.fn(),
    getMessages: vi.fn(),
    getMessagesPage: vi.fn(),
    sendMessage: vi.fn(),
    sendMessageWithImages: vi.fn(),
    sendMessageWithFiles: vi.fn(),
    editMessage: vi.fn(),
    checkForReplies: vi
      .fn()
      .mockResolvedValue({ hasReplies: false, replyCount: 0 }),
    deleteMessage: vi.fn(),
    addReaction: vi.fn(),
    removeReaction: vi.fn(),
    scheduleMessage: vi.fn(),
    getMembers: vi.fn(),
    getCurrentUserDisplayName: vi.fn(),
    getToken: vi.fn(() => ({ skypeToken: "test-token", region: "apac" })),
    downloadFile: vi.fn(),
    downloadImage: vi.fn(),
    setEmail: vi.fn(),
    ...overrides,
  } as unknown as TeamsClient;
}

function makeConversation(overrides: Partial<Conversation> = {}): Conversation {
  return {
    id: "19:test@thread.space",
    topic: "Test Chat",
    threadType: "chat",
    version: 1,
    lastMessageTime: "2026-03-16T10:00:00.000Z",
    memberCount: 5,
    ...overrides,
  };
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

function makeMember(overrides: Partial<Member> = {}): Member {
  return {
    id: "8:orgid:user-1",
    displayName: "Alice Smith",
    role: "Admin",
    memberType: "person",
    ...overrides,
  };
}

function getAction(name: string): ActionDefinition {
  const action = actions.find((action) => action.name === name);
  if (!action) throw new Error(`Action "${name}" not found`);
  return action;
}

beforeEach(() => {
  vi.resetAllMocks();
});

// ── Registry tests ───────────────────────────────────────────────────

describe("action registry", () => {
  it("should contain all 19 actions", () => {
    expect(actions).toHaveLength(19);
  });

  it("should have unique names", () => {
    const names = actions.map((action) => action.name);
    expect(new Set(names).size).toBe(names.length);
  });

  it("should have descriptions for all actions", () => {
    for (const action of actions) {
      expect(action.description.length).toBeGreaterThan(10);
      expect(action.title.length).toBeGreaterThan(3);
    }
  });

  it("should have descriptions for all parameters", () => {
    for (const action of actions) {
      for (const parameter of action.parameters) {
        expect(parameter.description.length).toBeGreaterThan(5);
        expect(parameter.name.length).toBeGreaterThan(0);
        expect(["string", "number", "boolean", "string[]"]).toContain(
          parameter.type,
        );
      }
    }
  });

  it("should have expected action names", () => {
    const names = actions.map((action) => action.name);
    expect(names).toContain("list-conversations");
    expect(names).toContain("find-conversation");
    expect(names).toContain("find-one-on-one");
    expect(names).toContain("get-profiles");
    expect(names).toContain("find-people");
    expect(names).toContain("find-chats");
    expect(names).toContain("search-messages");
    expect(names).toContain("get-messages");
    expect(names).toContain("watch-messages");
    expect(names).toContain("send-message");
    expect(names).toContain("edit-message");
    expect(names).toContain("delete-message");
    expect(names).toContain("get-members");
    expect(names).toContain("whoami");
    expect(names).toContain("get-transcript");
    expect(names).toContain("describe-image");
  });
});

describe("search-messages", () => {
  const action = getAction("search-messages");

  it("forwards structured filters and pagination to the client", async () => {
    const page = { messages: [], total: 0, hasMore: false };
    const client = createMockClient({
      searchMessages: vi.fn().mockResolvedValue(page),
    });
    const parameters = {
      query: "release",
      from: "alice@contoso.com",
      messageType: "channel",
      conversationId: "19:channel@thread.tacv2",
      sentAfter: "2026-10-01",
      sentBefore: "2026-10-26",
      offset: 10,
      pageSize: 5,
    };
    expect(await action.execute(client, parameters)).toBe(page);
    expect(client.searchMessages).toHaveBeenCalledWith(parameters);
    expect(formatOutput(action, page, "detailed")).toBe(
      JSON.stringify(page, null, 2),
    );
  });

  it("applies declared defaults when called without optional parameters", async () => {
    const client = createMockClient({
      searchMessages: vi
        .fn()
        .mockResolvedValue({ messages: [], total: 0, hasMore: false }),
    });
    await action.execute(client, { query: "release" });
    expect(client.searchMessages).toHaveBeenCalledWith(
      expect.objectContaining({
        query: "release",
        messageType: "all",
        offset: 0,
        pageSize: 25,
      }),
    );
  });

  it("formats actionable IDs, plain-text previews, permalinks, and next offset", () => {
    const output = action.formatConcise({
      messages: [
        {
          senderDisplayName: "Alice Smith",
          senderEmail: "alice@contoso.com",
          sentAt: "2026-10-01T09:00:00Z",
          conversationName: "General",
          conversationId: "19:channel",
          messageId: "123",
          parentMessageId: "122",
          subject: "List<string> release &amp; notes",
          preview:
            "Use List<string> when value < 10 and limit > 5; preserve &amp; literally",
          webUrl: "https://teams.microsoft.com/l/message/channel/123",
        },
      ],
      total: 10,
      hasMore: true,
      nextOffset: 1,
    });
    expect(output).toContain("Alice Smith");
    expect(output).toContain("**Message ID:** 123");
    expect(output).toContain("**Parent message ID:** 122");
    expect(output).toContain("**Subject:** List<string> release &amp; notes");
    expect(output).toContain(
      "Use List<string> when value < 10 and limit > 5; preserve &amp; literally",
    );
    expect(output).toContain("[Open in Teams]");
    expect(output).toContain("**nextOffset:** 1");
  });

  it("formats sparse results without undefined metadata or fabricated identifiers", () => {
    const output = action.formatConcise({
      messages: [{ id: "result-1" }],
      total: 1,
      hasMore: false,
    });
    expect(output).toContain("### (unknown)");
    expect(output).not.toContain("undefined");
    expect(output).not.toContain("**Conversation ID:**");
    expect(output).not.toContain("**Message ID:**");
    expect(output).not.toContain("[Open in Teams]");
  });

  it("formats empty search results", () => {
    expect(
      action.formatConcise({ messages: [], total: 0, hasMore: false }),
    ).toContain("No matching messages found.");
  });
});

// ── list-conversations ───────────────────────────────────────────────

describe("list-conversations", () => {
  const action = getAction("list-conversations");

  it("should call client.listConversations with limit", async () => {
    const conversations = [makeConversation()];
    const client = createMockClient({
      listConversations: vi.fn().mockResolvedValue(conversations),
    });

    const result = await action.execute(client, { limit: 25 });

    expect(client.listConversations).toHaveBeenCalledWith({ pageSize: 25 });
    expect(result).toEqual(conversations);
  });

  it("should use default limit of 50", async () => {
    const client = createMockClient({
      listConversations: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {});

    expect(client.listConversations).toHaveBeenCalledWith({ pageSize: 50 });
  });

  it("should format results correctly", () => {
    const conversations = [
      makeConversation({ topic: "Design Review", threadType: "chat" }),
      makeConversation({
        topic: "",
        threadType: "chat",
        lastMessageTime: null,
        memberCount: null,
      }),
    ];

    const output = action.formatConcise(conversations);

    expect(output).toContain("## Conversations (2)");
    expect(output).toContain("Design Review");
    expect(output).toContain("(untitled)");
  });
});

// ── find-conversation ────────────────────────────────────────────────

describe("find-conversation", () => {
  const action = getAction("find-conversation");

  it("should call client.findConversation with query", async () => {
    const conversation = makeConversation({ topic: "Engineering" });
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
    });

    const result = await action.execute(client, { query: "engineering" });

    expect(client.findConversation).toHaveBeenCalledWith("engineering");
    expect(result).toEqual(conversation);
  });

  it("should return null when not found", async () => {
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(null),
    });

    const result = await action.execute(client, { query: "nonexistent" });

    expect(result).toBeNull();
  });

  it("should format found conversation", () => {
    const conversation = makeConversation({
      id: "19:abc@thread.v2",
      topic: "Engineering",
      threadType: "chat",
    });

    const output = action.formatConcise(conversation);

    expect(output).toContain('Found: "Engineering"');
    expect(output).toContain("19:abc@thread.v2");
    expect(output).toContain("chat");
  });

  it("should format null result", () => {
    const output = action.formatConcise(null);
    expect(output).toBe("No conversation found.");
  });
});

// ── find-one-on-one ──────────────────────────────────────────────────

describe("find-one-on-one", () => {
  const action = getAction("find-one-on-one");

  it("should call client.findOneOnOneConversation", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:abc@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
    });

    const result = await action.execute(client, { personName: "Luke" });

    expect(client.findOneOnOneConversation).toHaveBeenCalledWith("Luke");
    expect(result).toEqual(searchResult);
  });

  it("should return null when not found", async () => {
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(null),
    });

    const result = await action.execute(client, {
      personName: "Nonexistent",
    });

    expect(result).toBeNull();
  });

  it("should format found result", () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:abc@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };

    const output = action.formatConcise(searchResult);

    expect(output).toContain("Found 1:1 with Luke Prior");
    expect(output).toContain("19:abc@unq.gbl.spaces");
  });

  it("should format null result", () => {
    const output = action.formatConcise(null);
    expect(output).toBe("No 1:1 conversation found.");
  });
});

// ── get-profiles ─────────────────────────────────────────────────────

describe("get-profiles", () => {
  const action = getAction("get-profiles");

  it("should call client.getProfiles with user identifiers", async () => {
    const profiles = [
      {
        mri: "8:orgid:alice-uuid",
        displayName: "Alice Smith",
        email: "alice@example.com",
        jobTitle: "Engineer",
        userLocation: "Sydney, Australia",
        userType: "Member",
      },
    ];
    const client = createMockClient({
      getProfiles: vi.fn().mockResolvedValue(profiles),
    });

    const result = await action.execute(client, {
      userIdentifiers: ["8:orgid:alice-uuid"],
    });

    expect(client.getProfiles).toHaveBeenCalledWith(["8:orgid:alice-uuid"]);
    expect(result).toEqual(profiles);
  });

  it("should require at least one user identifier", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, { userIdentifiers: ["", " "] }),
    ).rejects.toThrow("At least one user identifier is required");
  });

  it("should normalize user identifiers", async () => {
    const client = createMockClient({
      getProfiles: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {
      userIdentifiers: [" 8:orgid:alice-uuid ", " "],
    });

    expect(client.getProfiles).toHaveBeenCalledWith(["8:orgid:alice-uuid"]);
  });

  it("should format office location", () => {
    const output = action.formatConcise([
      {
        mri: "8:orgid:alice-uuid",
        displayName: "Alice Smith",
        email: "alice@example.com",
        jobTitle: "Engineer",
        userLocation: "Sydney, Australia",
        userType: "Member",
      },
    ]);

    expect(output).toContain("**Office location:**");
    expect(output).toContain("Sydney, Australia");
  });
});

// ── find-people ──────────────────────────────────────────────────────

describe("find-people", () => {
  const action = getAction("find-people");

  it("should call client.findPeople with query and maxResults", async () => {
    const people = [
      {
        displayName: "Alice Smith",
        mri: "8:orgid:alice-uuid",
        email: "alice@example.com",
        jobTitle: "Engineer",
        department: "Dev",
        userLocation: "Sydney, Australia",
        objectId: "alice-uuid",
      },
    ];
    const client = createMockClient({
      findPeople: vi.fn().mockResolvedValue(people),
    });

    const result = await action.execute(client, { query: "Alice" });

    expect(client.findPeople).toHaveBeenCalledWith("Alice", 10);
    expect(result).toEqual(people);
  });

  it("should pass custom maxResults", async () => {
    const client = createMockClient({
      findPeople: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, { query: "Alice", maxResults: 5 });

    expect(client.findPeople).toHaveBeenCalledWith("Alice", 5);
  });

  it("should format found people", () => {
    const people = [
      {
        displayName: "Alice Smith",
        mri: "8:orgid:alice-uuid",
        email: "alice@example.com",
        jobTitle: "Engineer",
        department: "Dev",
        userLocation: "Sydney, Australia",
        objectId: "alice-uuid",
      },
    ];

    const output = action.formatConcise(people);

    expect(output).toContain("Alice Smith");
    expect(output).toContain("alice@example.com");
    expect(output).toContain("Engineer");
    expect(output).toContain("Sydney, Australia");
  });

  it("should format empty result", () => {
    const output = action.formatConcise([]);
    expect(output).toBe("No people found.");
  });
});

// ── find-chats ───────────────────────────────────────────────────────

describe("find-chats", () => {
  const action = getAction("find-chats");

  it("should call client.findChats with query and maxResults", async () => {
    const chats = [
      {
        name: "Design Team",
        threadId: "19:design@thread.v2",
        threadType: "Chat",
        matchingMembers: [
          { displayName: "Alice Smith", mri: "8:orgid:alice-uuid" },
        ],
        chatMembers: [],
        totalMemberCount: 4,
      },
    ];
    const client = createMockClient({
      findChats: vi.fn().mockResolvedValue(chats),
    });

    const result = await action.execute(client, { query: "Design" });

    expect(client.findChats).toHaveBeenCalledWith("Design", 10);
    expect(result).toEqual(chats);
  });

  it("should pass custom maxResults", async () => {
    const client = createMockClient({
      findChats: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, { query: "Design", maxResults: 3 });

    expect(client.findChats).toHaveBeenCalledWith("Design", 3);
  });

  it("should format found chats", () => {
    const chats = [
      {
        name: "Design Team",
        threadId: "19:design@thread.v2",
        threadType: "Chat",
        matchingMembers: [
          { displayName: "Alice Smith", mri: "8:orgid:alice-uuid" },
        ],
        chatMembers: [],
        totalMemberCount: 4,
      },
    ];

    const output = action.formatConcise(chats);

    expect(output).toContain("Design Team");
    expect(output).toContain("19:design@thread.v2");
    expect(output).toContain("Alice Smith");
  });

  it("should format empty result", () => {
    const output = action.formatConcise([]);
    expect(output).toBe("No chats found.");
  });
});

// ── get-messages ─────────────────────────────────────────────────────

describe("get-messages", () => {
  const action = getAction("get-messages");

  it("should resolve conversation by direct ID", async () => {
    const messages = [makeMessage()];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = await action.execute(client, {
      conversationId: "19:direct@thread.v2",
    });

    expect(client.getMessages).toHaveBeenCalledWith("19:direct@thread.v2", {
      limit: undefined,
      since: undefined,
      onProgress: undefined,
    });
    expect(result).toEqual(messages);
  });

  it("should resolve conversation by chat name", async () => {
    const conversation = makeConversation({ id: "19:resolved@thread.v2" });
    const messages = [makeMessage()];
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    await action.execute(client, { chat: "Design Review" });

    expect(client.findConversation).toHaveBeenCalledWith("Design Review");
    expect(client.getMessages).toHaveBeenCalledWith(
      "19:resolved@thread.v2",
      expect.objectContaining({ limit: undefined }),
    );
  });

  it("should resolve conversation by person name", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const messages = [makeMessage()];
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    await action.execute(client, { to: "Luke" });

    expect(client.findOneOnOneConversation).toHaveBeenCalledWith("Luke");
    expect(client.getMessages).toHaveBeenCalledWith(
      "19:one-on-one@unq.gbl.spaces",
      expect.objectContaining({ limit: undefined }),
    );
  });

  it("should error when no identification provided", async () => {
    const client = createMockClient();

    await expect(action.execute(client, {})).rejects.toThrow(
      "One of --conversation-id, --chat, or --to is required.",
    );
  });

  it("should error when chat name not found", async () => {
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(null),
      findOneOnOneConversation: vi.fn().mockResolvedValue(null),
    });

    await expect(
      action.execute(client, { chat: "Nonexistent" }),
    ).rejects.toThrow('No conversation matching "Nonexistent" found.');
  });

  it("should fall back to 1:1 resolution when chat topic not found", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Witold Drozdzowski",
    };
    const messages = [makeMessage()];
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(null),
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    await action.execute(client, { chat: "Witold" });

    expect(client.findConversation).toHaveBeenCalledWith("Witold");
    expect(client.findOneOnOneConversation).toHaveBeenCalledWith("Witold");
    expect(client.getMessages).toHaveBeenCalledWith(
      "19:one-on-one@unq.gbl.spaces",
      expect.objectContaining({ limit: undefined }),
    );
  });

  it("should use chat value directly when it looks like a conversation ID", async () => {
    const conversationId =
      "19:1f04fe0e-a51a-4b6e-bfb4-749201b73344_478aef7c-7ac6-41cb-8ba9-46acd0b4a8f3@unq.gbl.spaces";
    const messages = [makeMessage()];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    await action.execute(client, { chat: conversationId });

    expect(client.findConversation).not.toHaveBeenCalled();
    expect(client.findOneOnOneConversation).not.toHaveBeenCalled();
    expect(client.getMessages).toHaveBeenCalledWith(
      conversationId,
      expect.objectContaining({ limit: undefined }),
    );
  });

  it("should error when person name not found", async () => {
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(null),
    });

    await expect(action.execute(client, { to: "Nobody" })).rejects.toThrow(
      'No 1:1 conversation found with "Nobody".',
    );
  });

  it("should filter text-only by default", async () => {
    const messages = [
      makeMessage({ messageType: "RichText/Html", content: "Hello" }),
      makeMessage({
        messageType: "ThreadActivity/AddMember",
        content: "system",
      }),
      makeMessage({ messageType: "Text", content: "Plain text" }),
      makeMessage({
        messageType: "RichText/Html",
        content: "Deleted",
        isDeleted: true,
      }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = (await action.execute(client, {
      conversationId: "19:test@thread.v2",
    })) as Message[];

    expect(result).toHaveLength(2);
    expect(result[0].content).toBe("Plain text");
    expect(result[1].content).toBe("Hello");
  });

  it("should include system messages when textOnly is false", async () => {
    const messages = [
      makeMessage({ messageType: "RichText/Html" }),
      makeMessage({ messageType: "ThreadActivity/AddMember" }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = (await action.execute(client, {
      conversationId: "19:test@thread.v2",
      textOnly: false,
    })) as Message[];

    expect(result).toHaveLength(2);
  });

  it("should pass custom limit", async () => {
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {
      conversationId: "19:test@thread.v2",
      limit: 50,
    });

    expect(client.getMessages).toHaveBeenCalledWith("19:test@thread.v2", {
      limit: 50,
      since: undefined,
      onProgress: undefined,
    });
  });

  it("should pass onProgress callback to client", async () => {
    const onProgress = vi.fn();
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {
      conversationId: "19:test@thread.v2",
      onProgress,
    });

    expect(client.getMessages).toHaveBeenCalledWith("19:test@thread.v2", {
      limit: undefined,
      since: undefined,
      onProgress,
    });
  });

  it("should pass since option to client", async () => {
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {
      conversationId: "19:test@thread.v2",
      since: "2026-03-26T00:00:00Z",
    });

    expect(client.getMessages).toHaveBeenCalledWith("19:test@thread.v2", {
      limit: undefined,
      since: "2026-03-26T00:00:00Z",
      onProgress: undefined,
    });
  });

  it("should reverse to oldest-first by default", async () => {
    const messages = [
      makeMessage({ id: "3", content: "Third" }),
      makeMessage({ id: "2", content: "Second" }),
      makeMessage({ id: "1", content: "First" }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = (await action.execute(client, {
      conversationId: "19:test@thread.v2",
    })) as Message[];

    expect(result[0].content).toBe("First");
    expect(result[1].content).toBe("Second");
    expect(result[2].content).toBe("Third");
  });

  it("should keep newest-first order when explicit", async () => {
    const messages = [
      makeMessage({ id: "3", content: "Third" }),
      makeMessage({ id: "1", content: "First" }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = (await action.execute(client, {
      conversationId: "19:test@thread.v2",
      order: "newest-first",
    })) as Message[];

    expect(result[0].content).toBe("Third");
    expect(result[1].content).toBe("First");
  });

  it("should append ;messageid= to conversation ID when messageId is provided", async () => {
    const messages = [makeMessage()];
    const client = createMockClient({
      findConversation: vi
        .fn()
        .mockResolvedValue(makeConversation({ id: "19:channel@thread.tacv2" })),
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    await action.execute(client, {
      chat: "My Channel",
      messageId: "1774510153041",
    });

    expect(client.getMessages).toHaveBeenCalledWith(
      "19:channel@thread.tacv2;messageid=1774510153041",
      expect.objectContaining({ limit: undefined }),
    );
  });

  it("should format messages correctly", () => {
    const messages = [
      makeMessage({
        originalArrivalTime: "2026-03-16T10:00:00.000Z",
        senderDisplayName: "Alice",
        content: "<p>Hello world</p>",
      }),
    ];

    const output = action.formatConcise(messages);

    expect(output).toContain("## Messages (1)");
    expect(output).toContain("### Alice — 2026-03-16 10:00:00");
    expect(output).toContain("Hello world");
  });

  it("should decode HTML entities in concise format", () => {
    const messages = [
      makeMessage({
        senderDisplayName: "Alice",
        content: "<p>Hello&nbsp;world&amp;friends&quot;hi&quot;</p>",
      }),
    ];

    const output = action.formatConcise(messages);

    expect(output).toContain('Hello world&friends"hi"');
    expect(output).not.toContain("&nbsp;");
    expect(output).not.toContain("&quot;");
  });

  it("should show reply markers in concise format", () => {
    const quotedMessage = makeMessage({
      id: "msg-100",
      senderDisplayName: "Bob",
      content: "<p>Original message</p>",
    });
    const replyMessage = makeMessage({
      id: "msg-200",
      senderDisplayName: "Alice",
      content: "<blockquote>Original message</blockquote><p>My reply here</p>",
      quotedMessageId: "msg-100",
    });
    const messages = [quotedMessage, replyMessage];

    const output = action.formatConcise(messages);

    expect(output).toContain("[replying to Bob");
    expect(output).toContain("My reply here");
  });

  it("should compress repeated authors in concise format", () => {
    const messages = [
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:00:00.000Z",
        content: "<p>First message</p>",
      }),
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:01:00.000Z",
        content: "<p>Second message</p>",
      }),
      makeMessage({
        senderDisplayName: "Bob",
        originalArrivalTime: "2026-03-16T10:02:00.000Z",
        content: "<p>Different person</p>",
      }),
    ];

    const output = action.formatConcise(messages);

    // First Alice message gets full header
    expect(output).toContain("### Alice");
    // Second Alice message gets compressed (just timestamp)
    expect(output).toContain("*2026-03-16 10:01:00*");
    // Bob gets full header
    expect(output).toContain("### Bob");
  });
});

// ── send-message ─────────────────────────────────────────────────────

describe("send-message", () => {
  const action = getAction("send-message");

  it("should resolve conversation and send message", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const sentMessage: SentMessage = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      sendMessage: vi.fn().mockResolvedValue(sentMessage),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      content: "Hello!",
    })) as SentMessage & { conversation: string };

    expect(client.sendMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "Hello!",
      "markdown",
      [],
      undefined,
      undefined,
    );
    expect(result.messageId).toBe("1773000000000");
    expect(result.conversation).toBe("Design Review");
  });

  it("should pass explicit messageFormat to sendMessage", async () => {
    const sentMessage: SentMessage = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
    };
    const client = createMockClient({
      sendMessage: vi.fn().mockResolvedValue(sentMessage),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      content: "plain text",
      messageFormat: "text",
    });

    expect(client.sendMessage).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      "plain text",
      "text",
      [],
      undefined,
      undefined,
    );
  });

  it("should pass html messageFormat to sendMessage", async () => {
    const sentMessage: SentMessage = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
    };
    const client = createMockClient({
      sendMessage: vi.fn().mockResolvedValue(sentMessage),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      content: "<b>Bold</b>",
      messageFormat: "html",
    });

    expect(client.sendMessage).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      "<b>Bold</b>",
      "html",
      [],
      undefined,
      undefined,
    );
  });

  it("should forward --subject to sendMessage", async () => {
    const sentMessage: SentMessage = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
    };
    const client = createMockClient({
      sendMessage: vi.fn().mockResolvedValue(sentMessage),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      content: "Hello!",
      subject: "My Post Title",
    });

    expect(client.sendMessage).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      "Hello!",
      "markdown",
      [],
      "My Post Title",
      undefined,
    );
  });

  it("should forward --subject to scheduleMessage", async () => {
    const futureDate = new Date(
      Date.now() + 24 * 60 * 60 * 1_000,
    ).toISOString();
    const scheduledMessage: ScheduledMessage = {
      messageId: "1753021800000",
      arrivalTime: 1753021800000,
      scheduledTime: futureDate,
    };
    const client = createMockClient({
      scheduleMessage: vi.fn().mockResolvedValue(scheduledMessage),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      content: "Future hello!",
      scheduleAt: futureDate,
      subject: "Scheduled Title",
    });

    expect(client.scheduleMessage).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      "Future hello!",
      expect.any(Date),
      "markdown",
      [],
      "Scheduled Title",
    );
  });

  it("should resolve 1:1 conversation via --to", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const sentMessage: SentMessage = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
    };
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      sendMessage: vi.fn().mockResolvedValue(sentMessage),
    });

    const result = (await action.execute(client, {
      to: "Luke",
      content: "Hey!",
    })) as SentMessage & { conversation: string };

    expect(result.conversation).toBe("Luke Prior");
  });

  it("should append ;messageid= to conversation ID when messageId is provided", async () => {
    const sentMessage: SentMessage = {
      messageId: "1774999999999",
      arrivalTime: 1774999999999,
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(
        makeConversation({
          id: "19:channel@thread.tacv2",
          topic: "Dev Channel",
        }),
      ),
      sendMessage: vi.fn().mockResolvedValue(sentMessage),
    });

    await action.execute(client, {
      chat: "Dev Channel",
      messageId: "1774510153041",
      content: "Thread reply!",
    });

    expect(client.sendMessage).toHaveBeenCalledWith(
      "19:channel@thread.tacv2;messageid=1774510153041",
      "Thread reply!",
      "markdown",
      [],
      undefined,
      undefined,
    );
  });

  it("should error when no content provided", async () => {
    const client = createMockClient();

    // Missing content won't cause an action-level error, but sendMessage
    // will be called with undefined — the validation is at the CLI/MCP level.
    // Here we test that conversation resolution still requires an identifier.
    await expect(action.execute(client, { content: "Hello" })).rejects.toThrow(
      "One of --conversation-id, --chat, or --to is required.",
    );
  });

  it("should format result correctly", () => {
    const result = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
      conversation: "Design Review",
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Message Sent");
    expect(output).toContain("**To:** Design Review");
    expect(output).toContain("**Message ID:** 1773000000000");
    expect(output).toContain("**Arrival time:** 1773000000000");
  });

  it("should schedule message when scheduleAt is provided", async () => {
    const futureDate = new Date(
      Date.now() + 24 * 60 * 60 * 1_000,
    ).toISOString();
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const scheduledMessage: ScheduledMessage = {
      messageId: "1753021800000",
      arrivalTime: 1753021800000,
      scheduledTime: futureDate,
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      scheduleMessage: vi.fn().mockResolvedValue(scheduledMessage),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      content: "Future hello!",
      scheduleAt: futureDate,
    })) as ScheduledMessage & { conversation: string; scheduled: boolean };

    expect(client.scheduleMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "Future hello!",
      expect.any(Date),
      "markdown",
      [],
      undefined,
    );
    expect(result.messageId).toBe("1753021800000");
    expect(result.scheduledTime).toBe(futureDate);
    expect(result.scheduled).toBe(true);
    expect(result.conversation).toBe("Design Review");
  });

  it("should reject scheduleAt with image attachments", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, {
        conversationId: "19:chat@thread.v2",
        content: "Hello",
        scheduleAt: "2025-07-20T14:30:00.000Z",
        image: ["/path/to/image.png"],
      }),
    ).rejects.toThrow(
      "Scheduled messages cannot include --image or --file attachments",
    );
  });

  it("should reject invalid scheduleAt value", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, {
        conversationId: "19:chat@thread.v2",
        content: "Hello",
        scheduleAt: "not-a-date",
      }),
    ).rejects.toThrow('Ambiguous --scheduleAt value: "not-a-date"');
  });

  it("should reject bare datetime without timezone", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, {
        conversationId: "19:chat@thread.v2",
        content: "Hello",
        scheduleAt: "2030-07-20T09:00:00",
      }),
    ).rejects.toThrow("no timezone designator");
  });

  it("should accept scheduleAt with positive UTC offset", async () => {
    const futureDate = new Date();
    futureDate.setFullYear(futureDate.getFullYear() + 1);
    const year = futureDate.getFullYear();

    const client = createMockClient({
      scheduleMessage: vi.fn().mockResolvedValue({
        arrivalTime: futureDate.getTime(),
      }),
    });

    const result = (await action.execute(client, {
      conversationId: "19:chat@thread.v2",
      content: "Hello",
      scheduleAt: `${year}-07-20T09:00:00+05:30`,
    })) as ScheduledMessage & { scheduled: boolean };

    expect(result.scheduled).toBe(true);
    expect(client.scheduleMessage).toHaveBeenCalled();
  });

  it("should accept scheduleAt with negative UTC offset", async () => {
    const futureDate = new Date();
    futureDate.setFullYear(futureDate.getFullYear() + 1);
    const year = futureDate.getFullYear();

    const client = createMockClient({
      scheduleMessage: vi.fn().mockResolvedValue({
        arrivalTime: futureDate.getTime(),
      }),
    });

    const result = (await action.execute(client, {
      conversationId: "19:chat@thread.v2",
      content: "Hello",
      scheduleAt: `${year}-07-20T09:00:00-08:00`,
    })) as ScheduledMessage & { scheduled: boolean };

    expect(result.scheduled).toBe(true);
    expect(client.scheduleMessage).toHaveBeenCalled();
  });

  it("should reject scheduleAt in the past", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, {
        conversationId: "19:chat@thread.v2",
        content: "Hello",
        scheduleAt: "2020-01-01T00:00:00.000Z",
      }),
    ).rejects.toThrow("Scheduled time must be in the future");
  });

  it("should format scheduled result correctly", () => {
    const result = {
      messageId: "1753021800000",
      arrivalTime: 1753021800000,
      scheduledTime: "2025-07-20T14:30:00.000Z",
      conversation: "Design Review",
      scheduled: true,
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Message Scheduled");
    expect(output).toContain(
      "**Scheduled for (UTC):** 2025-07-20T14:30:00.000Z",
    );
    expect(output).toContain("**Scheduled for (local):**");
    expect(output).toMatch(
      /Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday/,
    ); // includes day of week
  });

  describe("agent marker", () => {
    const sentMessage: SentMessage = {
      messageId: "1773000000000",
      arrivalTime: 1773000000000,
    };

    it("should prepend agentMarker to content when parameter is provided", async () => {
      const client = createMockClient({
        sendMessage: vi.fn().mockResolvedValue(sentMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        content: "Hello world",
        agentMarker: "Ⓜ",
      });

      expect(client.sendMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "Ⓜ Hello world",
        "markdown",
        [],
        undefined,
        undefined,
      );
    });

    it("should not prepend marker when agentMarker is empty", async () => {
      const client = createMockClient({
        sendMessage: vi.fn().mockResolvedValue(sentMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        content: "Hello world",
        agentMarker: "",
      });

      expect(client.sendMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "Hello world",
        "markdown",
        [],
        undefined,
        undefined,
      );
    });

    it("should fall back to TEAMS_AGENT_MARKER env var", async () => {
      const original = process.env.TEAMS_AGENT_MARKER;
      process.env.TEAMS_AGENT_MARKER = "🤖";
      try {
        const client = createMockClient({
          sendMessage: vi.fn().mockResolvedValue(sentMessage),
        });

        await action.execute(client, {
          conversationId: "19:chat@thread.v2",
          content: "Hello world",
        });

        expect(client.sendMessage).toHaveBeenCalledWith(
          "19:chat@thread.v2",
          "🤖 Hello world",
          "markdown",
          [],
          undefined,
          undefined,
        );
      } finally {
        if (original === undefined) {
          delete process.env.TEAMS_AGENT_MARKER;
        } else {
          process.env.TEAMS_AGENT_MARKER = original;
        }
      }
    });

    it("should prefer parameter over env var", async () => {
      const original = process.env.TEAMS_AGENT_MARKER;
      process.env.TEAMS_AGENT_MARKER = "🤖";
      try {
        const client = createMockClient({
          sendMessage: vi.fn().mockResolvedValue(sentMessage),
        });

        await action.execute(client, {
          conversationId: "19:chat@thread.v2",
          content: "Hello world",
          agentMarker: "[Bot]",
        });

        expect(client.sendMessage).toHaveBeenCalledWith(
          "19:chat@thread.v2",
          "[Bot] Hello world",
          "markdown",
          [],
          undefined,
          undefined,
        );
      } finally {
        if (original === undefined) {
          delete process.env.TEAMS_AGENT_MARKER;
        } else {
          process.env.TEAMS_AGENT_MARKER = original;
        }
      }
    });

    it("should not prepend marker when content is empty", async () => {
      const client = createMockClient({
        sendMessage: vi.fn().mockResolvedValue(sentMessage),
      });

      // Empty content stays empty — marker is not prepended to nothing.
      // This also means the "at least one of" validation still triggers.
      await expect(
        action.execute(client, {
          conversationId: "19:chat@thread.v2",
          content: "",
          agentMarker: "Ⓜ",
        }),
      ).rejects.toThrow(
        "At least one of --content, --image, or --file must be provided",
      );
    });
  });
});

// ── edit-message ─────────────────────────────────────────────────────

describe("edit-message", () => {
  const action = getAction("edit-message");

  it("should resolve conversation and edit message", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-03-24T10:00:00.000Z",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
      content: "Updated content",
    })) as EditedMessage & { conversation: string };

    expect(client.editMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
      "Updated content",
      "markdown",
      undefined,
    );
    expect(result.messageId).toBe("msg-123");
    expect(result.conversation).toBe("Design Review");
  });

  it("should pass explicit messageFormat to editMessage", async () => {
    const editedMessage: EditedMessage = {
      messageId: "msg-text",
      editTime: "2026-03-24T10:00:00.000Z",
    };
    const client = createMockClient({
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      messageId: "msg-text",
      content: "plain text update",
      messageFormat: "text",
    });

    expect(client.editMessage).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      "msg-text",
      "plain text update",
      "text",
      undefined,
    );
  });

  it("should pass html messageFormat to editMessage", async () => {
    const editedMessage: EditedMessage = {
      messageId: "msg-html",
      editTime: "2026-03-24T10:00:00.000Z",
    };
    const client = createMockClient({
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      messageId: "msg-html",
      content: "<b>Bold edit</b>",
      messageFormat: "html",
    });

    expect(client.editMessage).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      "msg-html",
      "<b>Bold edit</b>",
      "html",
      undefined,
    );
  });

  it("should resolve 1:1 conversation via --to", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const editedMessage: EditedMessage = {
      messageId: "msg-456",
      editTime: "2026-03-24T10:00:00.000Z",
    };
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    const result = (await action.execute(client, {
      to: "Luke",
      messageId: "msg-456",
      content: "Updated!",
    })) as EditedMessage & { conversation: string };

    expect(result.conversation).toBe("Luke Prior");
  });

  it("should error when no conversation identifier provided", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, { messageId: "msg-1", content: "Hello" }),
    ).rejects.toThrow("One of --conversation-id, --chat, or --to is required.");
  });

  it("should format result correctly", () => {
    const result = {
      messageId: "msg-123",
      editTime: "2026-03-24T10:00:00.000Z",
      conversation: "Design Review",
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Message Edited");
    expect(output).toContain("**In:** Design Review");
    expect(output).toContain("**Message ID:** msg-123");
    expect(output).toContain("**Edit time:** 2026-03-24T10:00:00.000Z");
  });

  describe("reply guard", () => {
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-03-24T10:00:00.000Z",
    };

    it("should allow edit by default when message has replies", async () => {
      const client = createMockClient({
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
      });

      expect(client.checkForReplies).not.toHaveBeenCalled();
      expect(client.editMessage).toHaveBeenCalled();
    });

    it("should block edit when replyGuard is 'block' and message has replies", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: true, replyCount: 3 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await expect(
        action.execute(client, {
          conversationId: "19:chat@thread.v2",
          messageId: "msg-123",
          content: "Updated content",
          replyGuard: "block",
        }),
      ).rejects.toThrow(
        'Cannot edit message msg-123: it has 3 replies. The reply guard is set to "block".',
      );

      expect(client.checkForReplies).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
      );
      expect(client.editMessage).not.toHaveBeenCalled();
    });

    it("should allow edit when replyGuard is 'block' but message has no replies", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: false, replyCount: 0 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        replyGuard: "block",
      });

      expect(client.checkForReplies).toHaveBeenCalled();
      expect(client.editMessage).toHaveBeenCalled();
    });

    it("should append annotation when replyGuard is 'warn' and message has replies", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: true, replyCount: 2 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        replyGuard: "warn",
      });

      expect(client.editMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
        "Updated content\n\n⚠️ _This message was edited after receiving 2 replies._",
        "markdown",
        undefined,
      );
    });

    it("should use singular 'reply' for count of 1 in warn annotation", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: true, replyCount: 1 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        replyGuard: "warn",
      });

      expect(client.editMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
        "Updated content\n\n⚠️ _This message was edited after receiving 1 reply._",
        "markdown",
        undefined,
      );
    });

    it("should not append annotation when replyGuard is 'warn' but no replies", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: false, replyCount: 0 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        replyGuard: "warn",
      });

      expect(client.editMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
        "Updated content",
        "markdown",
        undefined,
      );
    });

    it("should use singular 'reply' for count of 1 in block error", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: true, replyCount: 1 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await expect(
        action.execute(client, {
          conversationId: "19:chat@thread.v2",
          messageId: "msg-123",
          content: "Updated",
          replyGuard: "block",
        }),
      ).rejects.toThrow("it has 1 reply");
    });

    it("should fall back to TEAMS_EDIT_REPLY_GUARD env var", async () => {
      const original = process.env.TEAMS_EDIT_REPLY_GUARD;
      process.env.TEAMS_EDIT_REPLY_GUARD = "block";
      try {
        const client = createMockClient({
          checkForReplies: vi
            .fn()
            .mockResolvedValue({ hasReplies: true, replyCount: 1 }),
          editMessage: vi.fn().mockResolvedValue(editedMessage),
        });

        await expect(
          action.execute(client, {
            conversationId: "19:chat@thread.v2",
            messageId: "msg-123",
            content: "Updated",
          }),
        ).rejects.toThrow('The reply guard is set to "block"');
      } finally {
        if (original === undefined) {
          delete process.env.TEAMS_EDIT_REPLY_GUARD;
        } else {
          process.env.TEAMS_EDIT_REPLY_GUARD = original;
        }
      }
    });

    it("should prefer parameter over env var", async () => {
      const original = process.env.TEAMS_EDIT_REPLY_GUARD;
      process.env.TEAMS_EDIT_REPLY_GUARD = "block";
      try {
        const client = createMockClient({
          checkForReplies: vi
            .fn()
            .mockResolvedValue({ hasReplies: true, replyCount: 1 }),
          editMessage: vi.fn().mockResolvedValue(editedMessage),
        });

        await action.execute(client, {
          conversationId: "19:chat@thread.v2",
          messageId: "msg-123",
          content: "Updated content",
          replyGuard: "allow",
        });

        expect(client.checkForReplies).not.toHaveBeenCalled();
        expect(client.editMessage).toHaveBeenCalled();
      } finally {
        if (original === undefined) {
          delete process.env.TEAMS_EDIT_REPLY_GUARD;
        } else {
          process.env.TEAMS_EDIT_REPLY_GUARD = original;
        }
      }
    });
  });

  describe("agent marker", () => {
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-03-24T10:00:00.000Z",
    };

    it("should prepend agentMarker to content when parameter is provided", async () => {
      const client = createMockClient({
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        agentMarker: "Ⓜ",
      });

      expect(client.editMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
        "Ⓜ Updated content",
        "markdown",
        undefined,
      );
    });

    it("should not prepend marker when agentMarker is empty", async () => {
      const client = createMockClient({
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        agentMarker: "",
      });

      expect(client.editMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
        "Updated content",
        "markdown",
        undefined,
      );
    });

    it("should fall back to TEAMS_AGENT_MARKER env var", async () => {
      const original = process.env.TEAMS_AGENT_MARKER;
      process.env.TEAMS_AGENT_MARKER = "[Agent]";
      try {
        const client = createMockClient({
          editMessage: vi.fn().mockResolvedValue(editedMessage),
        });

        await action.execute(client, {
          conversationId: "19:chat@thread.v2",
          messageId: "msg-123",
          content: "Updated content",
        });

        expect(client.editMessage).toHaveBeenCalledWith(
          "19:chat@thread.v2",
          "msg-123",
          "[Agent] Updated content",
          "markdown",
          undefined,
        );
      } finally {
        if (original === undefined) {
          delete process.env.TEAMS_AGENT_MARKER;
        } else {
          process.env.TEAMS_AGENT_MARKER = original;
        }
      }
    });

    it("should apply marker before reply guard annotation", async () => {
      const client = createMockClient({
        checkForReplies: vi
          .fn()
          .mockResolvedValue({ hasReplies: true, replyCount: 2 }),
        editMessage: vi.fn().mockResolvedValue(editedMessage),
      });

      await action.execute(client, {
        conversationId: "19:chat@thread.v2",
        messageId: "msg-123",
        content: "Updated content",
        agentMarker: "Ⓜ",
        replyGuard: "warn",
      });

      expect(client.editMessage).toHaveBeenCalledWith(
        "19:chat@thread.v2",
        "msg-123",
        "Ⓜ Updated content\n\n⚠️ _This message was edited after receiving 2 replies._",
        "markdown",
        undefined,
      );
    });
  });
});

// ── delete-message ───────────────────────────────────────────────────

describe("delete-message", () => {
  const action = getAction("delete-message");

  it("should resolve conversation and delete message (hard mode by default)", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const deletedMessage: DeletedMessage = { messageId: "msg-123" };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      deleteMessage: vi.fn().mockResolvedValue(deletedMessage),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
    })) as DeletedMessage & { conversation: string };

    expect(client.deleteMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
    );
    expect(result.messageId).toBe("msg-123");
    expect(result.conversation).toBe("Design Review");
  });

  it("should resolve 1:1 conversation via --to", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const deletedMessage: DeletedMessage = { messageId: "msg-456" };
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      deleteMessage: vi.fn().mockResolvedValue(deletedMessage),
    });

    const result = (await action.execute(client, {
      to: "Luke",
      messageId: "msg-456",
    })) as DeletedMessage & { conversation: string };

    expect(result.conversation).toBe("Luke Prior");
  });

  it("should error when no conversation identifier provided", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, { messageId: "msg-1" }),
    ).rejects.toThrow("One of --conversation-id, --chat, or --to is required.");
  });

  it("should format hard-delete result correctly", () => {
    const result = {
      messageId: "msg-123",
      conversation: "Design Review",
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Message Deleted");
    expect(output).toContain("**From:** Design Review");
    expect(output).toContain("**Message ID:** msg-123");
  });

  // ── soft-delete mode ──

  it("should replace content with default tombstone when deleteMode is 'soft'", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-04-12T09:00:00Z",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
      deleteMode: "soft",
    })) as { messageId: string; softDeleted: boolean; editTime: string };

    expect(client.editMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
      "~~This message was removed by an agent~~",
      "markdown",
    );
    expect(client.deleteMessage).not.toHaveBeenCalled();
    expect(result.softDeleted).toBe(true);
    expect(result.editTime).toBe("2026-04-12T09:00:00Z");
  });

  it("should use custom tombstone from parameter", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-04-12T09:00:00Z",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
      deleteMode: "soft",
      deleteTombstone: "[REDACTED]",
    })) as { messageId: string; softDeleted: boolean };

    expect(client.editMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
      "[REDACTED]",
      "markdown",
    );
    expect(result.softDeleted).toBe(true);
  });

  it("should fall back to TEAMS_DELETE_MODE env var", async () => {
    process.env.TEAMS_DELETE_MODE = "soft";
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-04-12T09:00:00Z",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
    });

    expect(client.editMessage).toHaveBeenCalled();
    expect(client.deleteMessage).not.toHaveBeenCalled();
    delete process.env.TEAMS_DELETE_MODE;
  });

  it("should fall back to TEAMS_DELETE_TOMBSTONE env var for tombstone text", async () => {
    process.env.TEAMS_DELETE_MODE = "soft";
    process.env.TEAMS_DELETE_TOMBSTONE = "🗑️ removed";
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const editedMessage: EditedMessage = {
      messageId: "msg-123",
      editTime: "2026-04-12T09:00:00Z",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      editMessage: vi.fn().mockResolvedValue(editedMessage),
    });

    await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
    });

    expect(client.editMessage).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
      "🗑️ removed",
      "markdown",
    );
    delete process.env.TEAMS_DELETE_MODE;
    delete process.env.TEAMS_DELETE_TOMBSTONE;
  });

  it("should prefer parameter over env var for deleteMode", async () => {
    process.env.TEAMS_DELETE_MODE = "soft";
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const deletedMessage: DeletedMessage = { messageId: "msg-123" };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      deleteMessage: vi.fn().mockResolvedValue(deletedMessage),
    });

    await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
      deleteMode: "hard",
    });

    expect(client.deleteMessage).toHaveBeenCalled();
    expect(client.editMessage).not.toHaveBeenCalled();
    delete process.env.TEAMS_DELETE_MODE;
  });

  // ── block mode ──

  it("should refuse deletion when deleteMode is 'block'", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
    });

    await expect(
      action.execute(client, {
        chat: "Design Review",
        messageId: "msg-123",
        deleteMode: "block",
      }),
    ).rejects.toThrow(
      'Cannot delete message msg-123: delete mode is set to "block"',
    );
    expect(client.deleteMessage).not.toHaveBeenCalled();
    expect(client.editMessage).not.toHaveBeenCalled();
  });

  it("should refuse deletion when TEAMS_DELETE_MODE is 'block'", async () => {
    process.env.TEAMS_DELETE_MODE = "block";
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
    });

    await expect(
      action.execute(client, {
        chat: "Design Review",
        messageId: "msg-123",
      }),
    ).rejects.toThrow('delete mode is set to "block"');
    delete process.env.TEAMS_DELETE_MODE;
  });

  // ── soft-delete formatting ──

  it("should format soft-delete result correctly", () => {
    const result = {
      messageId: "msg-123",
      conversation: "Design Review",
      softDeleted: true,
      editTime: "2026-04-12T09:00:00Z",
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Message Soft-Deleted");
    expect(output).toContain("**In:** Design Review");
    expect(output).toContain("**Message ID:** msg-123");
    expect(output).toContain("**Edit time:** 2026-04-12T09:00:00Z");
    expect(output).toContain("tombstone marker");
  });
});

// ── add-reaction ─────────────────────────────────────────────────────

describe("add-reaction", () => {
  const action = getAction("add-reaction");

  it("should resolve conversation and add reaction", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const reactionResult: ReactionResult = {
      messageId: "msg-123",
      reactionKey: "like",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      addReaction: vi.fn().mockResolvedValue(reactionResult),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
      reactionKey: "like",
    })) as ReactionResult & { conversation: string };

    expect(client.addReaction).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
      "like",
    );
    expect(result.messageId).toBe("msg-123");
    expect(result.reactionKey).toBe("like");
    expect(result.conversation).toBe("Design Review");
  });

  it("should resolve 1:1 conversation via --to", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const reactionResult: ReactionResult = {
      messageId: "msg-456",
      reactionKey: "heart",
    };
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      addReaction: vi.fn().mockResolvedValue(reactionResult),
    });

    const result = (await action.execute(client, {
      to: "Luke",
      messageId: "msg-456",
      reactionKey: "heart",
    })) as ReactionResult & { conversation: string };

    expect(result.conversation).toBe("Luke Prior");
  });

  it("should error when no conversation identifier provided", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, { messageId: "msg-1", reactionKey: "like" }),
    ).rejects.toThrow("One of --conversation-id, --chat, or --to is required.");
  });

  it("should format result correctly", () => {
    const result = {
      messageId: "msg-123",
      reactionKey: "like",
      conversation: "Design Review",
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Reaction Added");
    expect(output).toContain("**In:** Design Review");
    expect(output).toContain("**Reaction:** like");
    expect(output).toContain("**Message ID:** msg-123");
  });
});

// ── remove-reaction ──────────────────────────────────────────────────

describe("remove-reaction", () => {
  const action = getAction("remove-reaction");

  it("should resolve conversation and remove reaction", async () => {
    const conversation = makeConversation({
      id: "19:chat@thread.v2",
      topic: "Design Review",
    });
    const reactionResult: ReactionResult = {
      messageId: "msg-123",
      reactionKey: "like",
    };
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      removeReaction: vi.fn().mockResolvedValue(reactionResult),
    });

    const result = (await action.execute(client, {
      chat: "Design Review",
      messageId: "msg-123",
      reactionKey: "like",
    })) as ReactionResult & { conversation: string };

    expect(client.removeReaction).toHaveBeenCalledWith(
      "19:chat@thread.v2",
      "msg-123",
      "like",
    );
    expect(result.messageId).toBe("msg-123");
    expect(result.reactionKey).toBe("like");
    expect(result.conversation).toBe("Design Review");
  });

  it("should resolve 1:1 conversation via --to", async () => {
    const searchResult: OneOnOneSearchResult = {
      conversationId: "19:one-on-one@unq.gbl.spaces",
      memberDisplayName: "Luke Prior",
    };
    const reactionResult: ReactionResult = {
      messageId: "msg-456",
      reactionKey: "heart",
    };
    const client = createMockClient({
      findOneOnOneConversation: vi.fn().mockResolvedValue(searchResult),
      removeReaction: vi.fn().mockResolvedValue(reactionResult),
    });

    const result = (await action.execute(client, {
      to: "Luke",
      messageId: "msg-456",
      reactionKey: "heart",
    })) as ReactionResult & { conversation: string };

    expect(result.conversation).toBe("Luke Prior");
  });

  it("should error when no conversation identifier provided", async () => {
    const client = createMockClient();

    await expect(
      action.execute(client, { messageId: "msg-1", reactionKey: "like" }),
    ).rejects.toThrow("One of --conversation-id, --chat, or --to is required.");
  });

  it("should format result correctly", () => {
    const result = {
      messageId: "msg-123",
      reactionKey: "like",
      conversation: "Design Review",
    };

    const output = action.formatConcise(result);

    expect(output).toContain("## Reaction Removed");
    expect(output).toContain("**From:** Design Review");
    expect(output).toContain("**Reaction:** like");
    expect(output).toContain("**Message ID:** msg-123");
  });
});

// ── get-members ──────────────────────────────────────────────────────

describe("get-members", () => {
  const action = getAction("get-members");

  it("should resolve conversation by chat name and get members", async () => {
    const conversation = makeConversation({ id: "19:chat@thread.v2" });
    const members = [
      makeMember({ displayName: "Alice Smith", role: "Admin" }),
      makeMember({ displayName: "Bob Jones", role: "User" }),
    ];
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      getMembers: vi.fn().mockResolvedValue(members),
    });

    const result = await action.execute(client, { chat: "Design Review" });

    expect(client.getMembers).toHaveBeenCalledWith("19:chat@thread.v2");
    expect(result).toEqual(members);
  });

  it("should resolve by direct conversation ID", async () => {
    const members = [makeMember()];
    const client = createMockClient({
      getMembers: vi.fn().mockResolvedValue(members),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
    });

    expect(client.getMembers).toHaveBeenCalledWith("19:direct@thread.v2");
  });

  it("should format members correctly", () => {
    const members = [
      makeMember({
        displayName: "Alice Smith",
        role: "Admin",
        id: "8:orgid:alice",
      }),
      makeMember({ displayName: "", role: "User", id: "8:orgid:unknown" }),
    ];

    const output = action.formatConcise(members);

    expect(output).toContain("2 people, 0 bots");
    expect(output).toContain("Alice Smith");
    expect(output).toContain("Admin");
    expect(output).toContain("8:orgid:alice");
    expect(output).toContain("(unknown)");
  });
});

// ── whoami ───────────────────────────────────────────────────────────

describe("whoami", () => {
  const action = getAction("whoami");

  it("should return display name and region", async () => {
    const client = createMockClient({
      getCurrentUserDisplayName: vi.fn().mockResolvedValue("Alice Smith"),
      getToken: vi.fn(() => ({
        skypeToken: "test-token",
        region: "apac",
      })),
    });

    const result = (await action.execute(client, {})) as {
      displayName: string;
      region: string;
    };

    expect(result.displayName).toBe("Alice Smith");
    expect(result.region).toBe("apac");
  });

  it("should format correctly", () => {
    const result = { displayName: "Alice Smith", region: "apac" };

    const output = action.formatConcise(result);

    expect(output).toContain("## Alice Smith");
    expect(output).toContain("**Region:** apac");
  });
});

// ── Conversation resolution shared behavior ──────────────────────────

describe("conversation resolution (shared across actions)", () => {
  it("should prefer conversationId over chat and to", async () => {
    const action = getAction("get-messages");
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {
      conversationId: "19:direct@thread.v2",
      chat: "Some Chat",
      to: "Some Person",
    });

    // conversationId is used directly, no find calls made
    expect(client.findConversation).not.toHaveBeenCalled();
    expect(client.findOneOnOneConversation).not.toHaveBeenCalled();
    expect(client.getMessages).toHaveBeenCalledWith(
      "19:direct@thread.v2",
      expect.anything(),
    );
  });

  it("should prefer chat over to when conversationId is absent", async () => {
    const action = getAction("get-members");
    const conversation = makeConversation({ id: "19:found@thread.v2" });
    const client = createMockClient({
      findConversation: vi.fn().mockResolvedValue(conversation),
      getMembers: vi.fn().mockResolvedValue([]),
    });

    await action.execute(client, {
      chat: "Some Chat",
      to: "Some Person",
    });

    // chat takes priority over to
    expect(client.findConversation).toHaveBeenCalledWith("Some Chat");
    expect(client.findOneOnOneConversation).not.toHaveBeenCalled();
  });
});

// ── formatOutput dispatch ────────────────────────────────────────────

describe("formatOutput", () => {
  const action = getAction("whoami");

  const sampleResult = { displayName: "Alice Smith", region: "apac" };

  it("should return JSON for detailed format", () => {
    const output = formatOutput(action, sampleResult, "detailed");
    expect(JSON.parse(output)).toEqual(sampleResult);
  });

  it("should return concise markdown for concise format", () => {
    const output = formatOutput(action, sampleResult, "concise");
    expect(output).toContain("## Alice Smith");
    expect(output).toContain("**Region:** apac");
  });

  it("should default to concise when no format specified", () => {
    const output = formatOutput(action, sampleResult);
    expect(output).toContain("## Alice Smith");
  });

  it("should handle null result in detailed format", () => {
    const output = formatOutput(
      getAction("find-conversation"),
      null,
      "detailed",
    );
    expect(output).toBe("null");
  });
});

// ── find-conversation format tests ───────────────────────────────────

// ── find-one-on-one format tests ─────────────────────────────────────

// ── get-messages format tests ────────────────────────────────────────

// ── send-message format tests ────────────────────────────────────────

// ── get-members format tests ─────────────────────────────────────────

// ── whoami format tests ──────────────────────────────────────────────

// ── All actions have formatConcise ───────────────────────────────────

describe("all actions have formatConcise", () => {
  for (const action of actions) {
    it(`${action.name} should have formatConcise`, () => {
      expect(typeof action.formatConcise).toBe("function");
    });
  }
});

// ── HTML entity decoding (tested through formatters) ─────────────────

describe("HTML entity decoding in message formats", () => {
  const action = getAction("get-messages");

  it("should decode &amp; correctly (after other entities)", () => {
    const messages = [makeMessage({ content: "<p>A &amp; B</p>" })];
    const output = action.formatConcise(messages);
    expect(output).toContain("A & B");
  });

  it("should decode &lt; and &gt;", () => {
    const messages = [
      makeMessage({ content: "<p>if (a &lt; b &amp;&amp; c &gt; d)</p>" }),
    ];
    const output = action.formatConcise(messages);
    expect(output).toContain("if (a < b && c > d)");
  });

  it("should remove zero-width spaces (&#8203;)", () => {
    const messages = [makeMessage({ content: "<p>hello&#8203;world</p>" })];
    const output = action.formatConcise(messages);
    expect(output).toContain("helloworld");
  });

  it("should decode numeric character references", () => {
    const messages = [makeMessage({ content: "<p>&#65;&#66;&#67;</p>" })];
    const output = action.formatConcise(messages);
    expect(output).toContain("ABC");
  });

  it("should handle content with no HTML at all", () => {
    const messages = [
      makeMessage({
        messageType: "Text",
        content: "plain text message",
      }),
    ];
    const output = action.formatConcise(messages);
    expect(output).toContain("plain text message");
  });

  it("should strip nested HTML tags", () => {
    const messages = [
      makeMessage({
        content: "<p><b>bold</b> and <i>italic</i> text</p>",
      }),
    ];
    const output = action.formatConcise(messages);
    expect(output).toContain("bold and italic text");
  });
});

// ── Quote extraction (tested through formatters) ─────────────────────

describe("quote extraction in message formats", () => {
  const action = getAction("get-messages");

  it("should handle blockquote with attributes", () => {
    const messages = [
      makeMessage({
        id: "msg-reply",
        content:
          '<blockquote itemtype="cite">Quoted text</blockquote><p>Reply</p>',
        quotedMessageId: "msg-original",
      }),
      makeMessage({
        id: "msg-original",
        senderDisplayName: "Original Author",
        content: "<p>Original message</p>",
      }),
    ];
    const output = action.formatConcise(messages);
    expect(output).toContain("[replying to Original Author");
    expect(output).toContain("Reply");
  });

  it("should not show reply marker when quotedMessageId is null", () => {
    const messages = [
      makeMessage({
        content: "<blockquote>Some quote</blockquote><p>Reply</p>",
        quotedMessageId: null,
      }),
    ];
    const output = action.formatConcise(messages);
    expect(output).not.toContain("[replying to");
  });

  it("should show unknown sender for replies to messages not in result set", () => {
    const messages = [
      makeMessage({
        content: "<blockquote>Old message</blockquote><p>My reply</p>",
        quotedMessageId: "msg-not-in-set",
      }),
    ];
    const output = action.formatConcise(messages);
    expect(output).toContain("[replying to unknown");
  });

  it("should handle messages with no blockquote", () => {
    const messages = [makeMessage({ content: "<p>Normal message</p>" })];
    const output = action.formatConcise(messages);
    expect(output).not.toContain("[replying to");
    expect(output).toContain("Normal message");
  });
});

// ── Author compression (tested through formatters) ───────────────────

describe("author compression in formatConcise", () => {
  const action = getAction("get-messages");

  it("should not compress when different senders alternate", () => {
    const messages = [
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:00:00.000Z",
        content: "<p>Hello</p>",
      }),
      makeMessage({
        senderDisplayName: "Bob",
        originalArrivalTime: "2026-03-16T10:01:00.000Z",
        content: "<p>Hi</p>",
      }),
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:02:00.000Z",
        content: "<p>How are you?</p>",
      }),
    ];

    const output = action.formatConcise(messages);

    // All three should have full headers
    expect(output.match(/### Alice/g)).toHaveLength(2);
    expect(output.match(/### Bob/g)).toHaveLength(1);
  });

  it("should compress three consecutive messages from same sender", () => {
    const messages = [
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:00:00.000Z",
        content: "<p>First</p>",
      }),
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:01:00.000Z",
        content: "<p>Second</p>",
      }),
      makeMessage({
        senderDisplayName: "Alice",
        originalArrivalTime: "2026-03-16T10:02:00.000Z",
        content: "<p>Third</p>",
      }),
    ];

    const output = action.formatConcise(messages);

    // Only one full header, two compressed timestamps
    expect(output.match(/### Alice/g)).toHaveLength(1);
    expect(output).toContain("*2026-03-16 10:01:00*");
    expect(output).toContain("*2026-03-16 10:02:00*");
  });
});

// ── Message order parameter ──────────────────────────────────────────

describe("message order parameter", () => {
  const action = getAction("get-messages");

  it("should have order in parameter definitions", () => {
    const orderParameter = action.parameters.find(
      (parameter) => parameter.name === "order",
    );
    expect(orderParameter).toBeDefined();
    expect(orderParameter!.type).toBe("string");
    expect(orderParameter!.required).toBe(false);
    expect(orderParameter!.default).toBe("oldest-first");
  });

  it("should not mutate original array when reversing", async () => {
    const originalMessages = [
      makeMessage({ id: "1", content: "First" }),
      makeMessage({ id: "2", content: "Second" }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(originalMessages),
    });

    await action.execute(client, {
      conversationId: "19:test@thread.v2",
      order: "oldest-first",
    });

    // Original array should be untouched
    expect(originalMessages[0].id).toBe("1");
    expect(originalMessages[1].id).toBe("2");
  });

  it("should keep original API order when newest-first is explicit", async () => {
    const messages = [
      makeMessage({ id: "3", content: "Third" }),
      makeMessage({ id: "2", content: "Second" }),
      makeMessage({ id: "1", content: "First" }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = (await action.execute(client, {
      conversationId: "19:test@thread.v2",
      order: "newest-first",
    })) as Message[];

    expect(result[0].content).toBe("Third");
    expect(result[2].content).toBe("First");
  });

  it("should apply order after textOnly filtering", async () => {
    const messages = [
      makeMessage({ id: "3", messageType: "RichText/Html", content: "C" }),
      makeMessage({
        id: "2",
        messageType: "ThreadActivity/AddMember",
        content: "system",
      }),
      makeMessage({ id: "1", messageType: "RichText/Html", content: "A" }),
    ];
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue(messages),
    });

    const result = (await action.execute(client, {
      conversationId: "19:test@thread.v2",
      order: "oldest-first",
    })) as Message[];

    // System message filtered out, remaining reversed
    expect(result).toHaveLength(2);
    expect(result[0].content).toBe("A");
    expect(result[1].content).toBe("C");
  });
});

// ── Download file ────────────────────────────────────────────────────

describe("download-file", () => {
  const downloadFileAction = getAction("download-file");

  it("should download SharePoint file and save to temp directory", async () => {
    const fileData = Buffer.from("# Hello World");
    const mockClient = createMockClient({
      getMessages: vi.fn().mockResolvedValue([
        makeMessage({
          id: "msg-1",
          files: [
            {
              itemId: "item-1",
              fileName: "readme.md",
              fileType: "md",
              fileUrl:
                "https://contoso-my.sharepoint.com/personal/alice_contoso_com/Documents/readme.md",
              shareUrl: "https://contoso.sharepoint.com/share/abc",
            },
          ],
        }),
      ]),
      downloadFile: vi.fn().mockResolvedValue({
        data: fileData,
        contentType: "text/markdown",
        size: fileData.length,
        fileName: "readme.md",
      }),
    });

    const result = (await downloadFileAction.execute(mockClient, {
      conversationId: "19:test@thread.space",
      messageId: "msg-1",
    })) as import("../../src/actions/file-actions.js").DownloadResult[];

    expect(result).toHaveLength(1);
    expect(result[0].fileName).toBe("readme.md");
    expect(result[0].fileType).toBe("md");
    expect(result[0].size).toBe(fileData.length);
    expect(result[0].contentType).toBe("text/markdown");
    expect(result[0].data).toEqual(fileData);
    // savedTo should always be populated (temp directory)
    expect(result[0].savedTo).toMatch(/readme\.md$/);
    expect(result[0].savedTo).toContain("teams-download-");
  });

  it("should save to specified output directory", async () => {
    const { mkdtempSync } = await import("node:fs");
    const { tmpdir } = await import("node:os");
    const { join } = await import("node:path");
    const testDirectory = mkdtempSync(join(tmpdir(), "teams-test-"));

    const fileData = Buffer.from("test content");
    const mockClient = createMockClient({
      getMessages: vi.fn().mockResolvedValue([
        makeMessage({
          id: "msg-1",
          files: [
            {
              itemId: "item-1",
              fileName: "test.txt",
              fileType: "txt",
              fileUrl:
                "https://contoso-my.sharepoint.com/personal/alice_contoso_com/Documents/test.txt",
              shareUrl: "",
            },
          ],
        }),
      ]),
      downloadFile: vi.fn().mockResolvedValue({
        data: fileData,
        contentType: "text/plain",
        size: fileData.length,
        fileName: "test.txt",
      }),
    });

    const result = (await downloadFileAction.execute(mockClient, {
      conversationId: "19:test@thread.space",
      messageId: "msg-1",
      outputDirectory: testDirectory,
    })) as import("../../src/actions/file-actions.js").DownloadResult[];

    expect(result[0].savedTo).toBe(join(testDirectory, "test.txt"));

    // Verify the file was actually written
    const { readFileSync } = await import("node:fs");
    expect(readFileSync(result[0].savedTo, "utf-8")).toBe("test content");

    // Cleanup
    const { rmSync } = await import("node:fs");
    rmSync(testDirectory, { recursive: true });
  });

  it("should download AMS images with correct extension for JPEG", async () => {
    const imageData = Buffer.from("fake-image-data");
    const mockClient = createMockClient({
      getMessages: vi.fn().mockResolvedValue([
        makeMessage({
          id: "msg-1",
          images: [
            {
              amsObjectId: "ams-123",
              url: "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-123/views/imgo",
              fullSizeUrl:
                "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-123/views/imgpsh_fullsize_anim",
              width: 800,
              height: 600,
              contentPosition: 0,
            },
          ],
        }),
      ]),
      downloadImage: vi.fn().mockResolvedValue({
        data: imageData,
        contentType: "image/jpeg",
        size: imageData.length,
      }),
    });

    const result = (await downloadFileAction.execute(mockClient, {
      conversationId: "19:test@thread.space",
      messageId: "msg-1",
    })) as import("../../src/actions/file-actions.js").DownloadResult[];

    expect(result).toHaveLength(1);
    expect(result[0].fileName).toBe("ams-123.jpg");
    expect(result[0].fileType).toBe("image");
    expect(result[0].contentType).toBe("image/jpeg");
    expect(result[0].data).toEqual(imageData);
    expect(result[0].savedTo).toBeTruthy();
  });

  it("should use .png extension when image content type is image/png", async () => {
    const imageData = Buffer.from("fake-png-data");
    const mockClient = createMockClient({
      getMessages: vi.fn().mockResolvedValue([
        makeMessage({
          id: "msg-1",
          images: [
            {
              amsObjectId: "ams-456",
              url: "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-456/views/imgo",
              fullSizeUrl:
                "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-456/views/imgpsh_fullsize_anim",
              width: 1024,
              height: 768,
              contentPosition: 0,
            },
          ],
        }),
      ]),
      downloadImage: vi.fn().mockResolvedValue({
        data: imageData,
        contentType: "image/png",
        size: imageData.length,
      }),
    });

    const result = (await downloadFileAction.execute(mockClient, {
      conversationId: "19:test@thread.space",
      messageId: "msg-1",
    })) as import("../../src/actions/file-actions.js").DownloadResult[];

    expect(result).toHaveLength(1);
    expect(result[0].fileName).toBe("ams-456.png");
    expect(result[0].contentType).toBe("image/png");
  });

  it("should throw when message not found", async () => {
    const mockClient = createMockClient({
      getMessages: vi.fn().mockResolvedValue([makeMessage({ id: "other" })]),
    });

    await expect(
      downloadFileAction.execute(mockClient, {
        conversationId: "19:test@thread.space",
        messageId: "missing",
      }),
    ).rejects.toThrow("Message missing not found");
  });

  it("should throw when message has no attachments", async () => {
    const mockClient = createMockClient({
      getMessages: vi.fn().mockResolvedValue([makeMessage({ id: "msg-1" })]),
    });

    await expect(
      downloadFileAction.execute(mockClient, {
        conversationId: "19:test@thread.space",
        messageId: "msg-1",
      }),
    ).rejects.toThrow("has no file attachments or images");
  });

  it("formatConcise should include saved path", () => {
    const result = [
      {
        fileName: "test.md",
        fileType: "md",
        size: 100,
        contentType: "text/markdown",
        savedTo: "/tmp/teams-download-abc/test.md",
        data: Buffer.from("test"),
      },
    ];
    const output = downloadFileAction.formatConcise(result);
    expect(output).toContain("test.md");
    expect(output).toContain("100 bytes");
    expect(output).toContain("/tmp/teams-download-abc/test.md");
  });
});

// ── Describe image ───────────────────────────────────────────────────

describe("describe-image", () => {
  const describeImageAction = getAction("describe-image");
  const originalFetch = globalThis.fetch;

  afterEach(() => {
    globalThis.fetch = originalFetch;
    vi.unstubAllEnvs();
  });

  function mockVisionResponse(description: string): ReturnType<typeof vi.fn> {
    const fetchFunction = vi.fn().mockResolvedValue({
      ok: true,
      status: 200,
      statusText: "OK",
      json: () =>
        Promise.resolve({
          choices: [{ message: { content: description } }],
        }),
      text: () => Promise.resolve(""),
    });
    globalThis.fetch = fetchFunction;
    return fetchFunction;
  }

  it("should describe an inline image from a message", async () => {
    vi.stubEnv("TEAMS_IMAGE_DESCRIPTION_API_KEY", "test-api-key");
    vi.stubEnv("TEAMS_IMAGE_DESCRIPTION_MODEL", "vision-test-model");
    const fetchFunction = mockVisionResponse(
      "A dialog showing a validation warning.",
    );
    const imageData = Buffer.from("fake-image-data");
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([
        makeMessage({
          id: "msg-1",
          images: [
            {
              amsObjectId: "ams-1",
              url: "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-1/views/imgo",
              fullSizeUrl:
                "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-1/views/imgpsh_fullsize_anim",
              width: 400,
              height: 300,
              contentPosition: 0,
            },
            {
              amsObjectId: "ams-2",
              url: "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-2/views/imgo",
              fullSizeUrl:
                "https://as-prod.asyncgw.teams.microsoft.com/v1/objects/ams-2/views/imgpsh_fullsize_anim",
              width: 800,
              height: 600,
              contentPosition: 50,
            },
          ],
        }),
      ]),
      downloadImage: vi.fn().mockResolvedValue({
        data: imageData,
        contentType: "image/png",
        size: imageData.length,
      }),
    });

    const result = (await describeImageAction.execute(client, {
      conversationId: "19:test@thread.space",
      messageId: "msg-1",
      imageIndex: 1,
    })) as DescribeImageResult;

    expect(client.getMessages).toHaveBeenCalledWith("19:test@thread.space");
    expect(client.downloadImage).toHaveBeenCalledWith("ams-2", true);
    expect(fetchFunction).toHaveBeenCalledWith(
      "https://api.openai.com/v1/chat/completions",
      expect.objectContaining({
        method: "POST",
        headers: expect.objectContaining({
          Authorization: "Bearer test-api-key",
        }),
      }),
    );
    const requestBody = JSON.parse(
      fetchFunction.mock.calls[0][1].body as string,
    ) as {
      model: string;
      messages: Array<{
        content: Array<{ type: string; image_url?: { url: string } }>;
      }>;
    };
    expect(requestBody.model).toBe("vision-test-model");
    expect(requestBody.messages[0].content[1].image_url?.url).toBe(
      `data:image/png;base64,${imageData.toString("base64")}`,
    );
    expect(result.description).toBe("A dialog showing a validation warning.");
    expect(result.image).toMatchObject({
      sourceType: "message",
      amsObjectId: "ams-2",
      messageId: "msg-1",
      imageIndex: 1,
      width: 800,
      height: 600,
      contentType: "image/png",
      size: imageData.length,
    });
  });

  it("should describe a direct AMS object without fetching messages", async () => {
    vi.stubEnv("TEAMS_IMAGE_DESCRIPTION_API_KEY", "test-api-key");
    mockVisionResponse("A screenshot of a table.");
    const client = createMockClient({
      getMessages: vi.fn(),
      downloadImage: vi.fn().mockResolvedValue({
        data: Buffer.from("image"),
        contentType: "image/jpeg",
        size: 5,
      }),
    });

    const result = (await describeImageAction.execute(client, {
      amsObjectId: "ams-direct",
      fullSize: false,
    })) as DescribeImageResult;

    expect(client.getMessages).not.toHaveBeenCalled();
    expect(client.downloadImage).toHaveBeenCalledWith("ams-direct", false);
    expect(result.image.sourceType).toBe("ams-object");
  });

  it("should require image description credentials", async () => {
    const client = createMockClient({
      downloadImage: vi.fn().mockResolvedValue({
        data: Buffer.from("image"),
        contentType: "image/png",
        size: 5,
      }),
    });

    await expect(
      describeImageAction.execute(client, { amsObjectId: "ams-direct" }),
    ).rejects.toThrow("TEAMS_IMAGE_DESCRIPTION_API_KEY or OPENAI_API_KEY");
  });

  it("should throw when a message has no inline images", async () => {
    vi.stubEnv("TEAMS_IMAGE_DESCRIPTION_API_KEY", "test-api-key");
    const client = createMockClient({
      getMessages: vi.fn().mockResolvedValue([makeMessage({ id: "msg-1" })]),
    });

    await expect(
      describeImageAction.execute(client, {
        conversationId: "19:test@thread.space",
        messageId: "msg-1",
      }),
    ).rejects.toThrow("Message msg-1 has no inline images.");
  });

  it("formatConcise should include description and source metadata", () => {
    const output = describeImageAction.formatConcise({
      description: "A screenshot of a chart.",
      provider: "openai-compatible",
      model: "vision-test-model",
      image: {
        sourceType: "message",
        amsObjectId: "ams-1",
        contentType: "image/png",
        size: 42,
        messageId: "msg-1",
        imageIndex: 0,
        width: 640,
        height: 480,
      },
    } satisfies DescribeImageResult);

    expect(output).toContain("A screenshot of a chart.");
    expect(output).toContain("AMS object ID: ams-1");
    expect(output).toContain("Message ID: msg-1");
    expect(output).toContain("Dimensions: 640 x 480");
  });
});

// ── Parametrized structural validation across all actions ────────────

describe("action registry (parametrized)", () => {
  const expectedActionNames = [
    "list-conversations",
    "find-conversation",
    "find-one-on-one",
    "get-profiles",
    "find-people",
    "find-chats",
    "search-messages",
    "get-messages",
    "watch-messages",
    "send-message",
    "edit-message",
    "delete-message",
    "add-reaction",
    "remove-reaction",
    "get-members",
    "whoami",
    "get-transcript",
    "download-file",
    "describe-image",
  ];

  it("should contain exactly the expected actions", () => {
    const actualNames = actions.map((action) => action.name);
    expect(actualNames).toEqual(expectedActionNames);
  });

  it("should have no duplicate action names", () => {
    const names = actions.map((action) => action.name);
    expect(new Set(names).size).toBe(names.length);
  });

  describe.each(actions)("$name", (action) => {
    it("should have non-empty title and description", () => {
      expect(action.title.length).toBeGreaterThan(0);
      expect(action.description.length).toBeGreaterThan(0);
    });

    it("should have an execute function", () => {
      expect(typeof action.execute).toBe("function");
    });

    it("should have formatConcise function", () => {
      expect(typeof action.formatConcise).toBe("function");
    });

    it("should have well-formed parameter definitions", () => {
      for (const parameter of action.parameters) {
        expect(parameter.name.length).toBeGreaterThan(0);
        expect(["string", "number", "boolean", "string[]"]).toContain(
          parameter.type,
        );
        expect(parameter.description.length).toBeGreaterThan(0);
        expect(typeof parameter.required).toBe("boolean");
      }
    });

    it("should not have duplicate parameter names", () => {
      const names = action.parameters.map((parameter) => parameter.name);
      expect(new Set(names).size).toBe(names.length);
    });
  });

  describe("formatOutput", () => {
    const formats: OutputFormat[] = ["concise", "detailed"];

    it.each(formats)("should produce string output for %s format", (format) => {
      const sampleData = { test: true };
      const output = formatOutput(actions[0], sampleData, format);
      expect(typeof output).toBe("string");
      expect(output.length).toBeGreaterThan(0);
    });

    it("should return valid JSON for detailed format", () => {
      const sampleData = { key: "value" };
      const output = formatOutput(actions[0], sampleData, "detailed");
      expect(() => JSON.parse(output)).not.toThrow();
    });
  });
});
