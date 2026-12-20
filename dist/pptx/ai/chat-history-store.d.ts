/**
 * Persistent chat-history store for the AI assistant panel.
 *
 * The store is IndexedDB-first: {@link createChatHistoryStore} opens IndexedDB
 * on first use and, when that global is missing or fails to open (private mode,
 * blocked, or a non-DOM environment), transparently falls back to localStorage.
 * Both backends expose the identical {@link PptxAiChatStore} surface so callers
 * never branch on which one is live.
 *
 * All browser globals are read lazily from inside methods, so importing this
 * module in Node (SSR / tests) never throws.
 */
import type { PptxAiUIMessage } from './config.js';
/** A chat conversation persisted for later resumption. */
export interface PptxAiStoredChat {
    /** Stable id (also the storage key). */
    id: string;
    /** Human-readable title (usually derived from the first user message). */
    title: string;
    /** Deck this chat is scoped to, when known. Enables per-deck listing. */
    deckId?: string;
    /** Full UI-message transcript. */
    messages: PptxAiUIMessage[];
    /** Epoch ms when first saved. */
    createdAt: number;
    /** Epoch ms of the most recent save. */
    updatedAt: number;
}
/** Lightweight listing entry (no message bodies) for the history sidebar. */
export interface PptxAiChatSummary {
    id: string;
    title: string;
    deckId?: string;
    createdAt: number;
    updatedAt: number;
    messageCount: number;
}
/** Storage-agnostic chat history API. */
export interface PptxAiChatStore {
    /** List chat summaries newest-first, optionally filtered by deck. */
    listChats(opts?: {
        deckId?: string;
    }): Promise<PptxAiChatSummary[]>;
    /** Load one full chat, or null when it does not exist. */
    loadChat(id: string): Promise<PptxAiStoredChat | null>;
    /** Upsert a chat. Always refreshes `updatedAt` (and `createdAt` if unset). */
    saveChat(chat: PptxAiStoredChat): Promise<void>;
    /** Delete one chat by id (no-op when absent). */
    deleteChat(id: string): Promise<void>;
    /** Delete every chat, or every chat for one deck when `deckId` is given. */
    clearChats(opts?: {
        deckId?: string;
    }): Promise<void>;
}
/**
 * Internal backend contract shared by the IndexedDB and localStorage
 * implementations. The public store wraps this with opts unwrapping + timestamp
 * normalisation so both backends behave identically.
 */
export interface ChatBackend {
    list(deckId: string | undefined): Promise<PptxAiChatSummary[]>;
    load(id: string): Promise<PptxAiStoredChat | null>;
    save(chat: PptxAiStoredChat): Promise<void>;
    remove(id: string): Promise<void>;
    clear(deckId: string | undefined): Promise<void>;
}
/** Derive a summary (no message bodies) from a full stored chat. */
export declare function toChatSummary(chat: PptxAiStoredChat): PptxAiChatSummary;
/** Create a localStorage-backed {@link ChatBackend} under a key namespace. */
export declare function createLocalStorageBackend(namespace: string): ChatBackend;
/**
 * Create a persistent chat store. IndexedDB is preferred; localStorage is the
 * transparent fallback. The backend is chosen once, lazily, on the first call.
 *
 * @param options.dbName - IndexedDB database name (default `pptx-ai-chats`).
 * @param options.namespace - localStorage key prefix (default: `dbName`).
 */
export declare function createChatHistoryStore(options?: {
    dbName?: string;
    namespace?: string;
}): PptxAiChatStore;
//# sourceMappingURL=chat-history-store.d.ts.map