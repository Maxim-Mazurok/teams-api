/**
 * Watch-related action definitions.
 *
 * Actions: watch-messages — a bounded long-poll that collects new messages
 * for up to `timeoutSeconds`, returning them with a resume cursor.
 */

import type { Message } from "../types.js";
import {
  type ActionDefinition,
  type ActionParameter,
  extractQuote,
} from "./formatters.js";
import {
  resolveConversationId,
  conversationParameters,
} from "./conversation-resolution.js";
import { watchMessages } from "../message-watcher.js";
import type { WatchStopReason } from "../message-watcher.js";
import type { TeamsClient } from "../teams-client.js";

/** Result returned by the watch-messages action. */
export interface WatchMessagesResult {
  /** Human-readable conversation label. */
  conversation: string;
  /** Resolved conversation thread ID (includes ;messageid= for threads). */
  conversationId: string;
  /** New messages collected during the watch window, oldest-first. */
  messages: Message[];
  /** Resume cursor — pass as `since` to continue where the watch ended. */
  cursor: string | null;
  /** Why the watch stopped. */
  stopReason: WatchStopReason;
  /** Number of poll requests made. */
  polls: number;
  /** Number of poll failures that were retried. */
  errors: number;
}

/**
 * Resolve the watch target conversation, including the optional
 * `;messageid=` suffix for channel thread replies.
 */
export async function resolveWatchConversationId(
  client: TeamsClient,
  parameters: Record<string, unknown>,
): Promise<{ conversationId: string; label: string }> {
  const { conversationId, label } = await resolveConversationId(
    client,
    parameters,
  );
  const messageId = parameters.messageId as string | undefined;
  return {
    conversationId: messageId
      ? `${conversationId};messageid=${messageId}`
      : conversationId,
    label,
  };
}

const watchParameters: ActionParameter[] = [
  {
    name: "since",
    type: "string",
    description:
      "ISO-8601 timestamp cursor — only messages created strictly after it are reported. " +
      "Defaults to the time the watch starts. Pass the cursor from a previous " +
      "watch-messages result to resume without duplicates.",
    required: false,
  },
  {
    name: "timeoutSeconds",
    type: "number",
    description:
      "How long to watch for new messages before returning (default: 30, minimum: 1). " +
      "The call blocks until a message arrives, the timeout elapses, or maxEvents is reached.",
    required: false,
    default: 30,
  },
  {
    name: "intervalMs",
    type: "number",
    description: "Delay between polls in milliseconds (default: 5000)",
    required: false,
    default: 5000,
  },
  {
    name: "maxEvents",
    type: "number",
    description:
      "Stop early after collecting this many new messages (default: 100)",
    required: false,
    default: 100,
  },
  {
    name: "textOnly",
    type: "boolean",
    description:
      "Only report user-authored text messages, excluding system events (default: true)",
    required: false,
    default: true,
  },
  {
    name: "messageId",
    type: "string",
    description:
      "Root message ID to watch replies under a specific channel thread post.",
    required: false,
  },
];

export const watchMessagesAction: ActionDefinition = {
  name: "watch-messages",
  title: "Watch Messages",
  description:
    "Watch a conversation for new messages without polling yourself. " +
    "Blocks until new messages arrive, the timeout elapses, or maxEvents is reached, " +
    "then returns them with a cursor — call again with since=<cursor> to continue. " +
    "On the CLI, pass --follow to stream new messages as newline-delimited JSON until interrupted. " +
    "Identify the conversation by topic name (--chat), person name (--to), " +
    "or direct ID (--conversation-id). For channel threads, provide --message-id.",
  parameters: [...conversationParameters, ...watchParameters],
  execute: async (client, parameters) => {
    const { conversationId, label } = await resolveWatchConversationId(
      client,
      parameters,
    );

    const timeoutSeconds =
      (parameters.timeoutSeconds as number | undefined) ?? 30;
    if (timeoutSeconds <= 0) {
      throw new Error("timeoutSeconds must be greater than 0");
    }
    const intervalMs = (parameters.intervalMs as number | undefined) ?? 5000;
    const maxEvents = (parameters.maxEvents as number | undefined) ?? 100;
    const since = parameters.since as string | undefined;
    const textOnly = (parameters.textOnly as boolean | undefined) ?? true;

    const messages: Message[] = [];
    let cursor: string | null = null;
    let stopReason: WatchStopReason = "timeout";
    let polls = 0;
    let errors = 0;

    for await (const batch of watchMessages(client, conversationId, {
      since,
      timeoutMs: timeoutSeconds * 1000,
      intervalMs,
      maxEvents,
      textOnly,
      onError: () => {
        errors++;
      },
      onPoll: () => {
        polls++;
      },
      onDone: (reason) => {
        stopReason = reason;
      },
    })) {
      messages.push(...batch.messages);
      cursor = batch.cursor ?? cursor;
    }

    return {
      conversation: label,
      conversationId,
      messages,
      cursor,
      stopReason,
      polls,
      errors,
    };
  },
  formatConcise: (result) => {
    const watch = result as WatchMessagesResult;
    const lines = [
      "## Watch Results",
      "",
      `- **Conversation:** ${watch.conversation}`,
      `- **New messages:** ${watch.messages.length}`,
      `- **Stopped:** ${watch.stopReason}`,
      `- **Polls:** ${watch.polls} (${watch.errors} errors)`,
    ];
    if (watch.cursor) {
      lines.push(`- **Cursor:** ${watch.cursor} — pass as \`since\` to resume`);
    }
    lines.push("");

    if (watch.messages.length === 0) {
      lines.push("No new messages.");
      return lines.join("\n");
    }

    for (const message of watch.messages) {
      const time = message.originalArrivalTime.slice(0, 19).replace("T", " ");
      const sender = message.senderDisplayName || "(system)";
      const { quote, body } = extractQuote(message.content);
      lines.push(`### ${sender} — ${time} [ID: ${message.id}]`, "");
      if (quote && message.quotedMessageId) {
        lines.push(
          `> **[replying to ${message.quotedMessageId}]:** ${quote}`,
          "",
        );
      }
      lines.push(body, "");
    }
    return lines.join("\n");
  },
};
