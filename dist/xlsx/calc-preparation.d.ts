/**
 * Builds the open workbook's formula dependency graph while the editor is idle. Opening a large
 * workbook paints without it, and without this the first edit would wait for every formula to be
 * parsed and indexed (half a second on a 66,000-formula workbook). After the first paint the work
 * runs in `requestIdleCallback` slices of at most 8 ms (a `setTimeout` fallback elsewhere),
 * pauses while the user types, scrolls or edits a cell, and stops when another workbook loads.
 * An edit made before it finishes is still correct: the core completes what is left first.
 */
import type { EditSession } from 'ooxml-core/xlsx';
/** The longest slice of work, so a frame is never held up noticeably. */
export declare const SLICE_MS = 8;
/** How long after the last key, wheel or pointer event the work stays paused. */
export declare const QUIET_MS = 250;
/** What a slice is told about the time it has (the part of `IdleDeadline` used here). */
export interface IdleTime {
    timeRemaining(): number;
}
/** The timers the preparation runs on (the window's, replaced in tests). */
export interface IdleScheduler {
    now(): number;
    idle(run: (deadline: IdleTime) => void): () => void;
    later(run: () => void, ms: number): () => void;
    /** Runs `run` once the next frame has been painted. */
    afterPaint(run: () => void): () => void;
}
export declare function windowScheduler(view: (Window & typeof globalThis) | null): IdleScheduler;
export declare class CalcPreparation {
    /** True while a cell is being edited: no slice runs then. */
    private readonly busy;
    private readonly scheduler;
    private session;
    private cancel;
    private lastActivity;
    constructor(host: HTMLElement, 
    /** True while a cell is being edited: no slice runs then. */
    busy: () => boolean, scheduler?: IdleScheduler);
    /** Prepares `session` (the workbook just opened) after the next paint; stops earlier work. */
    start(session: EditSession | undefined): void;
    stop(): void;
    /** Whether work is still waiting (tests and diagnostics). */
    get pending(): boolean;
    private next;
    private slice;
}
