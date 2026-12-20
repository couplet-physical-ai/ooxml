import type { RemoteCursor, SanitizedPresence } from './collaboration-presence.js';
export interface PresenceProjection {
    /** Remote collaborators, stale entries already dropped. */
    list: SanitizedPresence[];
    /** Cursors for the peers on the local user's slide. */
    cursors: RemoteCursor[];
    /**
     * False when this projection is identical to the previous one, in which case
     * `list` and `cursors` are the SAME references that were returned last time.
     * Bindings should skip their state write (and any repaint) entirely.
     */
    changed: boolean;
}
export interface PresenceProjector {
    project(states: Map<number, Record<string, unknown>>, localClientId: number, canvasWidth: number, canvasHeight: number, localActiveSlideIndex?: number, now?: number): PresenceProjection;
    /** Drop the memo, so the next projection is treated as a change. */
    reset(): void;
}
export declare function createPresenceProjector(): PresenceProjector;
//# sourceMappingURL=collaboration-presence-projector.d.ts.map