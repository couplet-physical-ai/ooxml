import { type CollaborationWriteBackState } from 'ooxml-core/collab/light';
import type { ViewerController } from './controller.js';
import type { VisioWriteBackOptions } from './collaboration-types.js';
/** Default quiet time before a write-back (the same as PowerPoint's collaboration config). */
export declare const WRITE_BACK_DEBOUNCE_MS = 5000;
/**
 * Elected-writer write-back of one shared drawing: only the room's owner persists, so concurrent
 * collaborators do not race. The scheduling policy (trailing debounce, one write in flight,
 * acknowledgement by a returned promise, bounded retries) is `createWriteBackScheduler` of
 * `ooxml-core/collab`, shared with PowerPoint. Leaving, `pagehide` and the page turning hidden
 * flush a pending save; the browser does not wait for an asynchronous write then (see the
 * collaboration docs for `sendBeacon` and `keepalive`).
 */
export declare class ViewerWriteBack {
    #private;
    private readonly controller;
    /** True while this window is the owner and may write. */
    private readonly eligible;
    constructor(controller: ViewerController, options: VisioWriteBackOptions, 
    /** True while this window is the owner and may write. */
    eligible: () => boolean, 
    /** Called whenever {@link state} changed. */
    onStatus?: () => void);
    /** Whether a save is waiting for its quiet time or being written. */
    get pending(): boolean;
    /** The write-back status for the collaboration state; undefined without `onWriteBack`. */
    get state(): CollaborationWriteBackState | undefined;
    /** Writes a pending change now; resolves when the host acknowledged it. */
    flush(): Promise<void>;
    /** Flushes a pending write-back and stops listening. */
    dispose(): void;
}
