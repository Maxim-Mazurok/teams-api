/**
 * Incremental message watcher.
 *
 * Polls a conversation for new messages and yields batches as they arrive.
 * A `since` cursor plus a small overlap window and per-session dedup give
 * callers each message exactly once without hand-rolled polling loops.
 * This is a client-side long-poll: it reduces API churn versus naive
 * fixed-interval `get-messages` polling but is not a server push channel.
 */

import type { TeamsClient } from "./teams-client.js";
import type { Message } from "./types.js";
import { isTextMessageType } from "./constants.js";

/** Why the watch loop stopped. */
export type WatchStopReason = "timeout" | "max-events" | "aborted";

/** Options for {@link watchMessages}. */
export interface WatchMessagesOptions {
  /** Base delay between polls in ms (default: 5000). */
  intervalMs?: number;
  /** Maximum backoff after consecutive poll errors in ms (default: 60000). */
  maxBackoffMs?: number;
  /** Stop after this many ms; 0 means run until aborted (default: 0). */
  timeoutMs?: number;
  /** Stop after this many emitted messages (default: unlimited). */
  maxEvents?: number;
  /**
   * ISO-8601 cursor — messages at or before it are never emitted.
   * Defaults to the time the watch starts, so only new messages are reported.
   * Pass the `cursor` from a previous batch to resume.
   */
  since?: string;
  /** Messages fetched per poll page (default: 100). */
  pageSize?: number;
  /** Max pages fetched per poll for burst catch-up (default: 3). */
  maxPages?: number;
  /**
   * Re-fetch overlap window in ms. Messages arriving within this window
   * before the cursor are refetched and deduplicated, covering messages
   * that share a timestamp with the cursor (default: 2000).
   */
  overlapMs?: number;
  /** Only emit user-authored text messages (default: true). */
  textOnly?: boolean;
  /** Called when a poll fails, before backoff. */
  onError?: (error: unknown) => void;
  /** Called at the start of each poll attempt. */
  onPoll?: () => void;
  /** Called once when the watch loop exits. */
  onDone?: (reason: WatchStopReason) => void;
  /** Abort signal to stop watching. */
  signal?: AbortSignal;
}

/** A batch of new messages from one watch iteration. */
export interface WatchBatch {
  /** New messages, sorted oldest-first. */
  messages: Message[];
  /** Resume cursor — newest fetched timestamp; pass as `since` to continue. */
  cursor: string | null;
}

function sleep(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve) => {
    const finish = () => {
      clearTimeout(timer);
      signal?.removeEventListener("abort", finish);
      resolve();
    };
    const timer = setTimeout(finish, ms);
    signal?.addEventListener("abort", finish, { once: true });
    if (signal?.aborted) finish();
  });
}

/**
 * Watch a conversation for new messages.
 *
 * Yields a {@link WatchBatch} whenever one or more previously unseen
 * messages arrive. Poll failures are retried with exponential backoff
 * (reported via `onError`) until the timeout or abort signal stops the loop.
 */
export async function* watchMessages(
  client: TeamsClient,
  conversationId: string,
  options: WatchMessagesOptions = {},
): AsyncGenerator<WatchBatch, void, undefined> {
  const intervalMs = options.intervalMs ?? 5_000;
  const maxBackoffMs = options.maxBackoffMs ?? 60_000;
  const timeoutMs = options.timeoutMs ?? 0;
  const pageSize = options.pageSize ?? 100;
  const maxPages = options.maxPages ?? 3;
  const overlapMs = options.overlapMs ?? 2_000;
  const textOnly = options.textOnly ?? true;

  if (options.since !== undefined && Number.isNaN(Date.parse(options.since))) {
    throw new Error(
      `Invalid "since" cursor: "${options.since}". Use an ISO-8601 timestamp.`,
    );
  }

  const floor = options.since ?? new Date().toISOString();
  const floorTime = Date.parse(floor);
  const fetchSince = new Date(Math.max(0, floorTime - overlapMs)).toISOString();

  const deadline =
    timeoutMs > 0 ? Date.now() + timeoutMs : Number.POSITIVE_INFINITY;
  const handledIds = new Set<string>();
  let emitted = 0;
  let backoff = intervalMs;
  let stopReason: WatchStopReason = "timeout";

  const isEmittable = (message: Message): boolean =>
    message.originalArrivalTime > floor &&
    (!textOnly ||
      (isTextMessageType(message.messageType) && !message.isDeleted));

  try {
    while (!options.signal?.aborted && Date.now() < deadline) {
      options.onPoll?.();
      let fetched: Message[];
      try {
        fetched = await client.getMessages(conversationId, {
          since: fetchSince,
          pageSize,
          maxPages,
        });
        backoff = intervalMs;
      } catch (error) {
        options.onError?.(error);
        const remaining = deadline - Date.now();
        if (remaining <= 0) break;
        await sleep(Math.min(backoff, remaining), options.signal);
        backoff = Math.min(backoff * 2, maxBackoffMs);
        continue;
      }

      const fresh = fetched.filter(
        (message) => isEmittable(message) && !handledIds.has(message.id),
      );
      fresh.sort((a, b) =>
        a.originalArrivalTime.localeCompare(b.originalArrivalTime),
      );

      handledIds.clear();
      for (const message of fetched) handledIds.add(message.id);

      if (fresh.length > 0) {
        emitted += fresh.length;
        const cursor = fetched.reduce(
          (max, message) =>
            message.originalArrivalTime > max
              ? message.originalArrivalTime
              : max,
          "",
        );
        yield { messages: fresh, cursor: cursor || null };
        if (options.maxEvents !== undefined && emitted >= options.maxEvents) {
          break;
        }
      }

      const remaining = deadline - Date.now();
      if (remaining <= 0) break;
      await sleep(Math.min(backoff, remaining), options.signal);
    }

    if (options.signal?.aborted) {
      stopReason = "aborted";
    } else if (
      options.maxEvents !== undefined &&
      emitted >= options.maxEvents
    ) {
      stopReason = "max-events";
    } else {
      stopReason = "timeout";
    }
  } finally {
    options.onDone?.(stopReason);
  }
}
