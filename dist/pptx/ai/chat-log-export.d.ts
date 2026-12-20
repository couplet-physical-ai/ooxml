import type { PptxAiChatStore, PptxAiStoredChat } from './chat-history-store.js';
/** One tool invocation captured with its full technical detail. */
export interface AiLogToolCall {
    toolName: string;
    toolCallId: string;
    state: string;
    input: unknown;
    output: unknown;
    errorText?: string;
}
/** One message: its role, concatenated prose, and any tool calls it made. */
export interface AiLogMessage {
    role: string;
    text: string;
    toolCalls: AiLogToolCall[];
}
/** One chat conversation in export form. */
export interface AiLogChat {
    id: string;
    title: string;
    deckId?: string;
    createdAt: number;
    updatedAt: number;
    createdAtIso: string;
    updatedAtIso: string;
    messageCount: number;
    messages: AiLogMessage[];
}
/** Top-level detailed export document. */
export interface AiLogExport {
    format: 'pptx-ai-chat-log';
    version: 1;
    exportedAt: string;
    /** Whether tool inputs/outputs are included (see `detailed` option). */
    detailed: boolean;
    chatCount: number;
    chats: AiLogChat[];
}
/** Options controlling how the export document is built. */
export interface BuildChatLogOptions {
    /** Include tool-call inputs/outputs. Default `true`. When false, tool calls
     * still list name + state but omit the (potentially large) payloads. */
    detailed?: boolean;
    /** Epoch ms stamped as `exportedAt`. Default `Date.now()`. */
    now?: number;
}
/** Convert one stored chat into its detailed export form. */
export declare function toLogChat(chat: PptxAiStoredChat, detailed: boolean): AiLogChat;
/** Build the detailed export document from already-loaded chats (pure). */
export declare function buildChatLogExport(chats: readonly PptxAiStoredChat[], options?: BuildChatLogOptions): AiLogExport;
/** Render one tool call as a Markdown bullet (+ fenced JSON when `detailed`). */
export declare function toolCallLine(call: AiLogToolCall, detailed: boolean): string;
/** Render the same detailed export as a human-readable Markdown transcript. */
export declare function buildChatLogMarkdown(doc: AiLogExport): string;
/** Load every stored chat (newest first) in full detail from a store. */
export declare function collectStoredChats(store?: PptxAiChatStore): Promise<PptxAiStoredChat[]>;
/** File format to export. */
export type AiLogFormat = 'json' | 'markdown';
/** Metadata controlling {@link exportAiChatLogs}'s output. */
export interface ExportAiChatLogsMeta {
    /** `'json'` (default) or `'markdown'`. */
    format?: AiLogFormat;
    /** Include tool inputs/outputs. Default `true`. */
    detailed?: boolean;
    /** Epoch ms for the filename + `exportedAt`. Default `Date.now()`. */
    now?: number;
}
/**
 * The DOM-touching part of a chat-log export, injected by the caller so this
 * module never constructs a `Blob` or references `document`. `content` is the
 * already-serialized file body (JSON or Markdown text); the binding decides how
 * to turn it into a download (e.g. wrap in a `Blob` and trigger an anchor click).
 */
export type SaveChatLogFile = (filename: string, content: string, mime: string) => void;
/**
 * Build the detailed export document from already-loaded chats and hand its
 * serialized body to `save`. Pure aside from that one injected callback: no
 * store access, no Blob construction, no DOM.
 *
 * @returns the number of chats exported. When `0`, `save` is not called so the
 *   caller can surface an empty-state message instead.
 */
export declare function exportAiChatLogs(chats: readonly PptxAiStoredChat[], meta: ExportAiChatLogsMeta | undefined, save: SaveChatLogFile): number;
//# sourceMappingURL=chat-log-export.d.ts.map