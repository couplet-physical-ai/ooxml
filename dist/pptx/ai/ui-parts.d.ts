/**
 * Framework-agnostic helpers that flatten an AI SDK `UIMessage` into the small
 * set of parts a chat panel actually renders: assistant/user text and tool-call
 * cards. Every binding's panel (React, Vue, Angular, Svelte, Vanilla) consumes
 * these so the transcript model stays identical across bindings.
 *
 * The part-kind checks are pure structural facts of the AI SDK UI message
 * protocol (a text part has `type === 'text'`; a tool part's `type` is
 * `tool-<name>`; a dynamic tool part has `type === 'dynamic-tool'`), so this
 * module needs only a type-only import of `UIMessage` and NEVER pulls the `ai`
 * runtime. It is therefore safe to expose from the main `pptx-viewer-shared/ai`
 * barrel without forcing the optional peer to load.
 */
import type { UIMessage } from 'ai';
/** The message shape exchanged with the assistant. */
export type AiUiMessage = UIMessage;
/** A run of assistant/user prose. */
export interface RenderableTextPart {
    kind: 'text';
    text: string;
}
/** One tool invocation, in any of its streaming states. */
export interface RenderableToolPart {
    kind: 'tool';
    toolName: string;
    toolCallId: string;
    state: 'input-streaming' | 'input-available' | 'output-available' | 'output-error' | string;
    input: unknown;
    output: unknown;
    errorText?: string;
}
export type RenderablePart = RenderableTextPart | RenderableToolPart;
/** A tool call whose input is finalized (ready to act on), in stream order. */
export interface ReadyToolCall {
    toolName: string;
    toolCallId: string;
    input: unknown;
}
/** Collect finalized tool calls across messages in stream order. */
export declare function extractReadyToolCalls(messages: AiUiMessage[]): ReadyToolCall[];
/** Flatten a message's parts into the renderable subset, dropping empty text. */
export declare function toRenderableParts(message: AiUiMessage): RenderablePart[];
//# sourceMappingURL=ui-parts.d.ts.map