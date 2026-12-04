/**
 * Server-level instructions for the Teams API MCP server.
 *
 * This is the single source of truth for workflow guidance, authentication
 * notes, and general tips that help AI agents use the tools effectively.
 * It is served via the MCP `instructions` field on server initialization
 * and also printed by the CLI `guide` command.
 *
 * Per-tool documentation (descriptions, parameters) lives in the action
 * definitions — this file only covers cross-cutting concerns.
 */

export const serverInstructions = `
teams-api: AI-native Microsoft Teams integration.

All tools share a unified interface. Every tool accepts an optional "format" parameter ("concise" or "detailed"). Default format is "concise".

- **concise** (default): Light Markdown with actionable IDs and key decision fields. Use this for most operations — it's human-readable and keeps follow-up actions possible (message IDs for reply/react/edit/delete, conversation IDs for subsequent calls). Nested collections may be summarized.
- **detailed**: Full JSON output. Use when you need exact field values, programmatic processing, or want to inspect the complete data structure.

## Typical workflows

### Read and summarize a conversation

Call teams_get_messages with chat: "Chat Name" for group chats, or to: "Person Name" for 1:1 chats. Conversation resolution happens automatically — no need to look up the ID first.

### Reply to someone

Call teams_send_message with to: "Person Name" and content: "Your reply" for 1:1 chats, or chat: "Chat Name" and content: "Your message" for group chats.

### Read or reply in a channel thread

Channel posts have threads. To read replies under a specific post, call teams_get_messages with chat: "Channel Name" and messageId: "<root message ID>". To reply in a thread, call teams_send_message with the same chat and messageId parameters.

### Monitor a conversation for new messages

Call teams_watch_messages with chat: "Chat Name". It blocks until new messages arrive or timeoutSeconds elapses (default 30), then returns them with a cursor. Call again with since: "<cursor>" to continue watching — this is a long-poll, so do not add your own delay between calls. For a one-shot check of recent activity instead, call teams_get_messages with order: "newest-first" and limit: 10.

### Find out who is in a chat

Call teams_get_members with chat: "Chat Name" or to: "Person Name".

### Look up a conversation ID

Call teams_find_conversation with the topic name. For 1:1 chats (which have no topic), use teams_find_one_on_one with the person's name.

### Search for people or chats

Call teams_find_people to search the organization directory by name. Call teams_find_chats to search chats by name or member.

### Search message content

Call teams_search_messages with query: "release" to search accessible chats and channel posts/replies. Use messageType: "channel" or "chat", from: "alice@contoso.com", conversationId, and inclusive YYYY-MM-DD sentAfter/sentBefore filters. Use query: "*" for filter-only searches. Each call returns one page; pass nextOffset as offset with the same filters to continue. Results contain previews, sender details, conversation/message IDs, parent message IDs, and Teams links. This is read-only and does not open conversations or mark messages read. A Substrate search token is required; refresh older cached credentials through interactive login if missing. Search indexing, access, and retention limit coverage; zero matches are not proof that messages do not exist.

### Get office locations

Call teams_find_people to search by name and receive office location when profile enrichment is available. For known MRIs, call teams_get_profiles with userIdentifiers to get profiles including userLocation.

### Get a meeting transcript

Call teams_get_transcript with chat: "Meeting Name" to retrieve the parsed transcript, or pass rawVtt: true for the original VTT file.

### Describe an inline image

Call teams_describe_image with chat/to/conversationId plus messageId to describe an inline Teams image, or pass amsObjectId directly if you already have it. The tool requires TEAMS_IMAGE_DESCRIPTION_API_KEY or OPENAI_API_KEY for an OpenAI-compatible vision endpoint.

## Important notes

- Most tools accept chat, to, or conversationId to identify a conversation. You only need one — the server resolves the rest automatically.
- Conversation IDs look like "19:abc123@thread.v2" for group chats or "48:notes" for self-chat.
- 1:1 chats have no topic name — use teams_find_one_on_one or the "to" parameter to find them by person name.
- Messages include reactions, mentions, followers (thread subscribers), and quoted message references.
- Content for teams_send_message and teams_edit_message is interpreted as Markdown by default and converted to rich HTML. Use messageFormat: "html" for raw HTML or "text" for plain text.
- Token lifetime is ~24 hours. The server re-authenticates automatically when using auto-login (TEAMS_AUTO=true).
- All tools share the same parameters and behavior as the CLI commands and programmatic API.
`.trim();
