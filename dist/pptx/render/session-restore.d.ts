/**
 * session-restore: keep the deck a host app has open across a page refresh.
 *
 * A host (the demo apps, or any embedder) owns the bytes it hands to the
 * viewer, so a plain reload drops them and the user lands back on the file
 * dropzone with their presentation gone. This store remembers the open deck in
 * IndexedDB and hands it back on the next load.
 *
 * Scope is deliberately per-tab: the record is keyed by an id kept in
 * `sessionStorage`, which survives a reload but NOT a new tab. Refreshing
 * restores the deck this tab had open, while a second tab opened on the same
 * origin still starts on the landing page, and two tabs holding different decks
 * never steal each other's content.
 *
 * `restoreSessionDeck` additionally prefers a NEWER autosave snapshot for the
 * same file (see `./autosave-store`), so a refresh mid-edit comes back with the
 * edited deck rather than the pristine bytes that were first opened.
 *
 * Every operation is best-effort: a blocked IndexedDB, a partitioned
 * `sessionStorage`, or an exhausted quota degrades to "no restore", never to a
 * thrown error in the host.
 */
import type { DocumentStorage } from 'ooxml-core/embedding';
export { getSessionTabId } from './session-tab.js';
/** A deck remembered for the current tab. */
export interface SessionDeck {
    /** File name the deck was opened under, used as the autosave key. */
    fileName: string;
    /** The presentation bytes. */
    data: Uint8Array;
    /** When these bytes were remembered (epoch ms). */
    timestamp: number;
}
/**
 * Remember `data` as the deck this tab has open, so the next load can restore
 * it. Resolves `false` when the browser refused to store it; callers treat that
 * as "no restore available later", never as an error.
 */
export declare function rememberSessionDeck(fileName: string, data: Uint8Array): Promise<boolean>;
/** The deck remembered for this tab, or `null` when there is nothing to restore. */
export declare function loadSessionDeck(): Promise<SessionDeck | null>;
/** Forget this tab's deck (the host closed it, or handed the tab to another flow). */
export declare function forgetSessionDeck(): Promise<void>;
/**
 * The deck to reopen on load: this tab's remembered bytes, upgraded to a newer
 * autosave snapshot of the same file when the viewer wrote one after they were
 * remembered. Without that upgrade a refresh mid-edit would silently roll the
 * presentation back to the state it was opened in. Pass the viewer's `storage`
 * when the host keeps the recovery copies.
 */
export declare function restoreSessionDeck(storage?: DocumentStorage | null): Promise<SessionDeck | null>;
//# sourceMappingURL=session-restore.d.ts.map