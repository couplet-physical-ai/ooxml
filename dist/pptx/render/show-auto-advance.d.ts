/**
 * The timed advance of a running slide show, and pausing it.
 *
 * PowerPoint's `S` key, and Pause on the show's right-click menu, hold a show
 * that advances on its slide timings; the same command resumes it (issue
 * #1146). Every binding resolves the delay itself (`resolveAutoAdvanceDelayMs`)
 * and keeps the paused flag in its own reactive state; the clock and the rules
 * live here.
 *
 * @module render/show-auto-advance
 */
import type { PptxSlide } from 'ooxml-core/pptx';
/** Whether the timed advance is counting down or held by the presenter. */
export type ShowAutoAdvanceState = 'running' | 'paused';
/** What decides whether the slide on screen advances by itself. */
export interface ShowAutoAdvanceContext {
    slide: PptxSlide | undefined;
    /** False when the show is set to advance manually. */
    useTimings: boolean | undefined;
    /** The black end screen is up. */
    endOfShow: boolean;
    /** The presenter paused the timed advance. */
    paused: boolean;
}
/**
 * The state the Pause / Resume command shows, or `undefined` when the slide on
 * screen has no timing to pause and the command is not offered.
 */
export declare function showAutoAdvanceState(context: ShowAutoAdvanceContext): ShowAutoAdvanceState | undefined;
/**
 * The paused flag after the Pause / Resume command. A show is paused only on a
 * slide with a timing, so a stray `S` elsewhere cannot hold a later slide
 * without anything on screen saying so. A paused show always resumes.
 */
export declare function toggleShowAutoAdvance(context: ShowAutoAdvanceContext): boolean;
/** i18n key naming what the Pause / Resume command does next. */
export declare function showAutoAdvanceLabelKey(state: ShowAutoAdvanceState): string;
/** Injectable timers, so tests need no real time. */
export interface ShowAutoAdvanceTimers {
    setTimer?: ((handler: () => void, delayMs: number) => number) | undefined;
    clearTimer?: ((handle: number) => void) | undefined;
    now?: (() => number) | undefined;
}
/**
 * The one pending tick of a timed show. Pausing keeps what is left of the
 * slide's delay and resuming continues from there. A slide entered while paused
 * waits with its whole delay. An audience display never ticks: the presenter's
 * slide changes reach it, and a clock of its own would run on while the
 * presenter is paused.
 */
export declare class ShowAutoAdvanceTimer {
    private handle;
    private deadline;
    /** Milliseconds left while the clock is held. */
    private remaining;
    private held;
    private readonly setTimer;
    private readonly clearTimer;
    private readonly now;
    private readonly advance;
    constructor(advance: () => void, timers?: ShowAutoAdvanceTimers);
    /**
     * Adopt the delay of the slide now on screen, replacing any pending tick: a
     * manual advance must never leave the outgoing slide's timer running, or it
     * skips the slide the presenter just moved to. `undefined` waits for input.
     */
    schedule(delayMs: number | undefined): void;
    /** Stop the pending tick (the tab was hidden). A paused show keeps its place. */
    cancel(): void;
    /** Start the slide's delay over after {@link cancel}, unless the show is paused. */
    rearm(delayMs: number | undefined): void;
    /** Hold or release the clock. */
    setPaused(paused: boolean): void;
    private stop;
}
//# sourceMappingURL=show-auto-advance.d.ts.map