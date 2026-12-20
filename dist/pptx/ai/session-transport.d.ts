/**
 * The transport every binding talks to. It wraps whatever the connection
 * resolved to and adds what must hold for all of them: a fresh deck and focus
 * context on each request, the run limits, and one normalized finish reason.
 *
 * Only the copy of the messages sent to the model carries the context, so the
 * visible transcript stays clean and context never accumulates across turns.
 */
import type { ChatTransport } from 'ai';
import type { PptxAiBridge } from './bridge.js';
import type { PptxAiContextStrategy, PptxAiUIMessage } from './config.js';
import type { PptxAiRunFinish, RunLimiter } from './run-limits.js';
/** Prepend `context` to the last user message of a copy of `messages`. */
export declare function injectDeckContext(messages: PptxAiUIMessage[], context: string): PptxAiUIMessage[];
export interface SessionTransportOptions {
    bridge: PptxAiBridge;
    contextStrategy: PptxAiContextStrategy;
    limiter: RunLimiter;
    /** The connection runs the tool loop itself, so ending on a tool call means it hit its step limit. */
    agentLoop?: boolean;
    onFinish(finish: PptxAiRunFinish): void;
}
export declare function createSessionTransport(inner: ChatTransport<PptxAiUIMessage>, options: SessionTransportOptions): ChatTransport<PptxAiUIMessage>;
//# sourceMappingURL=session-transport.d.ts.map