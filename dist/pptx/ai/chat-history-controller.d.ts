/**
 * Framework-free chat-history controller for the AI panel, mirroring the React
 * binding's `useAiHistory` semantics for the other bindings (Vue / Angular /
 * Svelte / Vanilla). It debounce-saves the running transcript under a per-deck
 * id via the shared {@link createChatHistoryStore}, lists prior chats, and
 * swaps the active transcript when the user resumes / starts / clears a chat.
 *
 * The transcript itself is owned by the binding's chat engine; this controller
 * only reads it through `getMessages` and drives `setMessages`, so switching
 * chats stays clean. Bindings call {@link AiChatHistoryController.notifyMessagesChanged}
 * whenever the transcript changes (a watcher / effect / subscribe callback).
 */
import type { PptxAiBridge } from './bridge.js';
import type { PptxAiChatStore, PptxAiChatSummary } from './chat-history-store.js';
import type { PptxAiUIMessage } from './config.js';
/** Fresh chat id (matches the React binding's format). */
export declare function newChatId(): string;
/** First user message text -> a short chat title (empty when none yet). */
export declare function deriveChatTitle(messages: readonly PptxAiUIMessage[]): string;
/**
 * Derive a stable-ish per-deck id for scoping saved chats. There is no true
 * document id available to the viewer, so we combine the deck title (file name /
 * first-slide title) with the slide count; good enough to keep one deck's chats
 * grouped without colliding across obviously-different decks.
 */
export declare function deckIdFromBridge(bridge: PptxAiBridge): string;
export interface AiChatHistoryControllerDeps {
    /** Deck the chats are scoped to (see {@link deckIdFromBridge}). */
    deckId: string;
    /** Injectable for tests; defaults to the shared IndexedDB-first store. */
    store?: PptxAiChatStore;
    /** Read the live transcript from the binding's chat engine. */
    getMessages(): PptxAiUIMessage[];
    /** Replace the transcript in the binding's chat engine. */
    setMessages(messages: PptxAiUIMessage[]): void;
    /** Notified whenever the saved-chat list changes (initial load included). */
    onChatsChanged?(chats: PptxAiChatSummary[]): void;
    /** Title used when the transcript has no user text yet. */
    untitledLabel?: string;
}
export interface AiChatHistoryController {
    /** The saved chats for this deck, newest first (latest known snapshot). */
    chats(): PptxAiChatSummary[];
    /** Id the running transcript is (or will be) saved under. */
    activeChatId(): string;
    /** Re-list the saved chats from the store. */
    refresh(): Promise<void>;
    /** Debounced (800ms) save of the current transcript; empty transcripts are skipped. */
    notifyMessagesChanged(): void;
    /** Start a fresh chat: new id, cleared transcript. */
    newChat(): void;
    /** Load a stored chat and swap it in as the active transcript. */
    resumeChat(id: string): Promise<void>;
    /** Delete a stored chat (clearing the transcript when it is the active one). */
    deleteChat(id: string): Promise<void>;
    /** Clear the running transcript, keeping the active chat id. */
    clearCurrent(): void;
    /** Cancel any pending debounced save and stop notifying. */
    dispose(): void;
}
/** Create a chat-history controller. Lists the deck's chats immediately. */
export declare function createAiChatHistoryController(deps: AiChatHistoryControllerDeps): AiChatHistoryController;
//# sourceMappingURL=chat-history-controller.d.ts.map