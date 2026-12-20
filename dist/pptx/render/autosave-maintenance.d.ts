/**
 * Recovery-snapshot housekeeping every binding runs: Options > Save > "Delete cached files",
 * "clear cache on close" and "cache retention" (days).
 *
 * Written once against the viewer's `storage`: with a host recovery store
 * (`ooxml-core/embedding`) the sweep lists and clears the host's copies, but only when the host
 * also provides `listRecovery`; without it nothing is swept and retention is the host's job.
 * Without a host store the library's own IndexedDB database is swept, as before.
 */
import type { DocumentStorage } from 'ooxml-core/embedding';
import type { ViewerOptions } from './options/viewer-options.js';
/** True when the active recovery store can enumerate its copies (IndexedDB, or a host with `listRecovery`). */
export declare function canSweepAutosaveSnapshots(storage?: DocumentStorage | null): boolean;
/** Delete every recovery snapshot of the active store; resolves with how many were deleted. */
export declare function clearAutosaveSnapshots(storage?: DocumentStorage | null): Promise<number>;
/** Delete the snapshots older than Options > Save > "cache retention"; resolves with their keys. */
export declare function pruneExpiredAutosaveSnapshots(options: ViewerOptions, storage?: DocumentStorage | null, now?: number): Promise<string[]>;
//# sourceMappingURL=autosave-maintenance.d.ts.map