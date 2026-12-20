/**
 * Rehearse Timings (Slide Show > Rehearse Timings) as a headless controller: the per-slide and
 * total clocks, pause and resume, the recorded time of each slide and the summary that offers
 * to keep them.
 *
 * Every binding used to keep its own copy of this state machine, and they had drifted:
 * one floored each slide at one second, one at 250 ms; one
 * counted paused time into the total, one subtracted a pause twice; one also switched "On mouse
 * click" on when saving. The one behaviour is now:
 *
 *  - a slide's time is the time it was shown, less the time the clock was paused while it was,
 *    rounded to whole milliseconds (no floor);
 *  - the total clock also stops while paused;
 *  - saving writes `advanceAfterMs` through {@link applyRehearsalTimings} and leaves
 *    "On mouse click" as the slide had it.
 *
 * The controller owns its display tick (every 250 ms while recording and not paused), so a
 * template reads `slideElapsedMs` and `totalElapsedMs` from the snapshot and keeps no timer.
 *
 * @module render/controller/presentation-rehearsal-controller
 */
import type { PptxController } from './controller.js';
/** The rehearsal's state; replaced (never mutated) on every change. */
export interface PresentationRehearsalState {
    /** A rehearsal is recording. */
    readonly active: boolean;
    /** The clocks are paused. */
    readonly paused: boolean;
    /** The "keep the new timings?" summary is open. */
    readonly summaryOpen: boolean;
    /** The slide being timed (a deck index). */
    readonly slideIndex: number;
    /** Recorded time per slide index, in milliseconds. */
    readonly timings: Readonly<Record<number, number>>;
    /** Time on the current slide, paused time excluded, as of the last tick. */
    readonly slideElapsedMs: number;
    /** Time since the rehearsal started, paused time excluded, as of the last tick. */
    readonly totalElapsedMs: number;
    /** Sum of {@link timings}. */
    readonly recordedTotalMs: number;
}
/** Interval seam; defaults to the global `setInterval` / `clearInterval`. */
export interface RehearsalTimers {
    setInterval(handler: () => void, ms: number): unknown;
    clearInterval(id: unknown): void;
}
export interface PresentationRehearsalControllerOptions {
    /** Clock in milliseconds; defaults to `Date.now`. */
    now?(): number;
    timers?: RehearsalTimers;
    /** Display tick period; defaults to 250 ms. */
    tickMs?: number;
}
export interface PresentationRehearsalController extends PptxController<PresentationRehearsalState> {
    /** Begin recording on `slideIndex`, discarding any earlier timings. */
    start(slideIndex: number): void;
    /** The show moved to `slideIndex`: record the slide being left and time the new one. */
    moveTo(slideIndex: number): void;
    togglePause(): void;
    /** The show ended: record the current slide and open the summary. No-op when idle. */
    finish(): void;
    /** Close the summary and return the timings to save (apply with `applyRehearsalTimings`). */
    save(): Readonly<Record<number, number>>;
    /** Close the summary and drop the timings. */
    discard(): void;
    /** Stop the tick; the controller can still be read. */
    dispose(): void;
}
/** Create the Rehearse Timings controller (idle until {@link PresentationRehearsalController.start}). */
export declare function createPresentationRehearsalController(options?: PresentationRehearsalControllerOptions): PresentationRehearsalController;
//# sourceMappingURL=presentation-rehearsal-controller.d.ts.map