/**
 * IndexedDB backend for {@link createChatHistoryStore}. Kept in its own module
 * so the localStorage fallback and the public factory stay within the per-file
 * size budget. Uses the raw IndexedDB API with tiny promise wrappers so no new
 * runtime dependency is pulled in.
 *
 * Every browser global is touched lazily from inside a function, never at module
 * load, so importing this file in a non-DOM environment (Node, SSR) never throws.
 */
import type { ChatBackend } from './chat-history-store.js';
/** Object store holding one record per chat, keyed by `id`. */
export declare const CHAT_STORE = "chats";
/**
 * Open (and if needed create/upgrade) the chat database. Throws when there is no
 * `indexedDB` global so the caller can transparently fall back to localStorage.
 */
export declare function openChatDb(dbName: string): Promise<IDBDatabase>;
/** Create an IndexedDB-backed {@link ChatBackend}. */
export declare function createIdbBackend(db: IDBDatabase): ChatBackend;
//# sourceMappingURL=chat-history-idb.d.ts.map