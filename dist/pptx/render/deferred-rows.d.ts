import type { VirtualWindow } from './virtualized-list.js';
/** Which rows of a virtual window have their deferred content. */
export interface DeferredRows {
    /**
     * Match the rows now in the window: rows new to it wait for a deferred
     * fill, and rows that left forget theirs, so a row scrolled back into view
     * waits again rather than building during the scroll.
     */
    sync(keys: readonly string[]): void;
    /** Drop every pending fill. */
    destroy(): void;
}
/**
 * Track deferred row content for a binding whose rows render declaratively:
 * `onChange` receives the new set of ready row keys after each fill, which the
 * binding stores in its reactive state and checks per row.
 */
export declare function createDeferredRows(view: VirtualWindow, onChange: (ready: ReadonlySet<string>) => void): DeferredRows;
//# sourceMappingURL=deferred-rows.d.ts.map