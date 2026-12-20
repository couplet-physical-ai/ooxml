/**
 * A minimal, framework-free chat controller built on the SDK's `AbstractChat`.
 * Used by the Vanilla binding (which has no reactive runtime of its own) and by
 * unit tests. It adapts `AbstractChat` to a plain subscribe / snapshot model and
 * wires client-side tool execution through the session's executor.
 *
 * The `AbstractChat` subclass is defined at runtime from the dynamically-loaded
 * SDK, so this module has no static runtime dependency on `ai`.
 */
import type { ChatStatus } from 'ai';
import type { PptxAiBridge } from './bridge.js';
import type { AiChangeAnimator } from './change-animator.js';
import type { PptxAiConfig, PptxAiUIMessage } from './config.js';
import type { ProposalStore } from './proposals.js';
import type { PptxAiRunFinish } from './run-limits.js';
/** Immutable view of the chat at a point in time. */
export interface VanillaChatSnapshot {
    messages: PptxAiUIMessage[];
    status: ChatStatus;
    error?: Error;
}
/** Public controller returned by {@link createVanillaChat}. */
export interface VanillaChatController {
    /** Send a user text message and start the assistant response. */
    sendMessage(text: string): Promise<void>;
    /** Regenerate the last assistant message. */
    regenerate(): Promise<void>;
    /** Abort the in-flight request, keeping any generated tokens. */
    stop(): Promise<void>;
    /** Clear an error and return to the ready state. */
    clearError(): void;
    /**
     * Replace the whole transcript (chat-history resume / new chat) and notify
     * subscribers. Does not touch the in-flight request; callers should `stop()`
     * first when a response is streaming.
     */
    setMessages(messages: PptxAiUIMessage[]): void;
    /** Current snapshot. */
    getSnapshot(): VanillaChatSnapshot;
    /** Subscribe to snapshot changes; returns an unsubscribe function. */
    subscribe(listener: (snapshot: VanillaChatSnapshot) => void): () => void;
    /** The staged-write store for the review UI. */
    readonly proposals: ProposalStore;
    /**
     * Canvas change animator: publishes "these elements just changed" batches on
     * every applied AI edit. The binding subscribes to reveal the slide and play
     * the motion + glow (see the shared change-animation helpers).
     */
    readonly changeAnimator: AiChangeAnimator;
    /** How the latest model request ended; `reason: 'limit'` when a run limit stopped it. */
    getLastFinish(): PptxAiRunFinish | undefined;
}
/**
 * Create a Vanilla chat controller for the given bridge + config.
 *
 * @throws Error when the optional `ai` SDK is not installed.
 */
export declare function createVanillaChat(options: {
    bridge: PptxAiBridge;
    config: PptxAiConfig;
}): Promise<VanillaChatController>;
//# sourceMappingURL=vanilla-chat.d.ts.map