/**
 * Autosave recovery copies kept by the host instead of the library's IndexedDB database.
 *
 * When the viewer's `storage` prop provides the recovery methods of `ooxml-core/embedding`
 * (`readRecovery`, `writeRecovery`, `clearRecovery`, optionally `listRecovery`), the autosave
 * store functions of `autosave-store.ts` route here. The records keep the store's own
 * {@link AutosaveRecord} shape, so every caller (recovery prompt, version history, session
 * restore) reads them the same way. Keys are the host-supplied `filePath`, as before.
 */
import { type DocumentRecoveryStore, type DocumentStorage } from 'ooxml-core/embedding';
/** A stored recovery snapshot (the IndexedDB record shape). */
export interface AutosaveRecord {
    key: string;
    /** Local session that made the snapshot, when known. Never sent to host storage. */
    tabId?: string;
    data: Uint8Array;
    timestamp: number;
    size: number;
}
/** The host's recovery store, when `storage` has one; undefined keeps IndexedDB. */
export declare const hostRecoveryStore: (storage: DocumentStorage | null | undefined) => DocumentRecoveryStore | undefined;
export declare function writeHostSnapshot(store: DocumentRecoveryStore, key: string, data: Uint8Array, timestamp: number): Promise<void>;
export declare function readHostSnapshot(store: DocumentRecoveryStore, key: string): Promise<AutosaveRecord | undefined>;
/** Every kept copy, without bytes; empty when the host does not list its copies. */
export declare function listHostSnapshots(store: DocumentRecoveryStore): Promise<Array<{
    key: string;
    timestamp: number;
    size: number;
}>>;
//# sourceMappingURL=autosave-host-store.d.ts.map