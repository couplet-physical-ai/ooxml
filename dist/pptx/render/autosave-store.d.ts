/**
 * IndexedDB-backed autosave recovery store, shared by every binding.
 *
 * Extracted from the React `useAutosave` hook so Vue/Angular reuse the same
 * database (`pptx-viewer-autosave` / `recoveryVersions`) instead of each
 * binding growing its own copy. Records are keyed by the host-supplied file
 * path; on quota exhaustion the oldest expired record is evicted and the write is
 * retried once.
 */
import type { DocumentStorage } from 'ooxml-core/embedding';
import { type AutosaveRecord } from './autosave-host-store.js';
export type { AutosaveRecord } from './autosave-host-store.js';
export declare const AUTOSAVE_DB_NAME = "pptx-viewer-autosave";
export declare const AUTOSAVE_DB_VERSION = 1;
export declare const AUTOSAVE_STORE_NAME = "recoveryVersions";
export declare const RECOVERY_FRESH_MS: number;
/** Default autosave interval in seconds. */
export declare const AUTOSAVE_DEFAULT_INTERVAL_SECONDS = 120;
/** Minimum allowed autosave interval in seconds. */
export declare const AUTOSAVE_MIN_INTERVAL_SECONDS = 10;
/** Clamp a user-supplied interval (seconds) and convert to milliseconds. */
export declare function autosaveIntervalMs(intervalSeconds: number): number;
export declare function openAutosaveDb(): Promise<IDBDatabase>;
/** Delete the oldest entry in the autosave store. Returns true if one was removed. */
export declare function deleteOldestAutosaveEntry(before?: number): Promise<boolean>;
/** True when this page itself wrote the snapshot for `key` stamped `timestamp`. */
export declare function wasWrittenByThisPage(key: string, timestamp: number, storage?: DocumentStorage | null): boolean;
type ExpectedVersion = 'owned' | (Pick<AutosaveRecord, 'timestamp'> & Partial<Pick<AutosaveRecord, 'data' | 'size'>>);
/**
 * Retrieve a single autosave snapshot by file path.
 * Returns undefined when no snapshot exists.
 */
export declare function getAutosaveSnapshot(filePath: string, storage?: DocumentStorage | null): Promise<AutosaveRecord | undefined>;
/**
 * List all autosave snapshots (without the heavy `data` blob).
 * Useful for showing a recovery picker on app start.
 */
export declare function listAutosaveSnapshots(storage?: DocumentStorage | null): Promise<Array<{
    key: string;
    timestamp: number;
    size: number;
}>>;
/** Lifecycle cleanup is limited to the closing deck's own last write. Never
 * sweep unrelated files or delete an offered recovery copy on unmount. */
export declare function clearClosedAutosaveSnapshot(filePath: string | undefined, storage?: DocumentStorage | null): void;
/** Delete a snapshot, rejecting when IndexedDB cannot commit the transaction. */
export declare function deleteAutosaveSnapshot(filePath: string, storage?: DocumentStorage | null, expected?: ExpectedVersion): Promise<boolean>;
/**
 * Persist a recovery snapshot. On QuotaExceededError the oldest expired record is
 * dropped and the write retried once. With a host recovery store (`storage`),
 * the host keeps it instead and its own retention applies.
 */
export declare function saveAutosaveSnapshot(filePath: string, data: Uint8Array, storage?: DocumentStorage | null): Promise<boolean>;
//# sourceMappingURL=autosave-store.d.ts.map