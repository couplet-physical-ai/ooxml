/**
 * `animation-behavior-timing` - the local clock of one behaviour inside a
 * composed PowerPoint effect (see `animation-behavior-player`).
 *
 * Each behaviour in an effect's `p:childTnLst` has its own `p:cTn`: a start
 * delay and duration relative to the effect, optional `accel`/`decel`
 * (PowerPoint's half-cosine ramps, `animation-easing`), `autoRev` (play
 * forward then back, doubling the active time), `repeatCount` and a
 * `tmFilter` (a piecewise-linear remap of the simple time). This module turns
 * an effect-relative time into that behaviour's progress.
 *
 * @module render/animation-behavior-timing
 */
import type { PptxAnimationBehaviorTiming } from 'ooxml-core/pptx';
/** A behaviour's resolved clock, in ms relative to the effect start. */
export interface BehaviorClock {
    startMs: number;
    /** One forward pass (`p:cTn/@dur`). */
    simpleMs: number;
    /** Whole active time: simple x (autoRev ? 2 : 1) x repeatCount. */
    activeMs: number;
    accel?: number;
    decel?: number;
    autoReverse: boolean;
    filter?: ReadonlyArray<readonly [number, number]>;
}
/** Where a behaviour is at an effect-relative time. */
export type BehaviorPhase = {
    state: 'before';
} | {
    state: 'active';
    progress: number;
};
/**
 * Parse a `tmFilter` (`"0,0; .5, 1; 1, 1"`) into ascending (time, value)
 * pairs, or `undefined` when it is malformed.
 */
export declare function parseTmFilter(raw: string | undefined): Array<[number, number]> | undefined;
/**
 * Resolve a behaviour's clock. A behaviour with no `dur` spans the effect
 * (`effectMs`); a 1 ms toggle keeps its 1 ms. `inherited` is the effect's
 * own accel/decel, used when the behaviour sets neither.
 */
export declare function behaviorClock(timing: PptxAnimationBehaviorTiming, effectMs: number, inherited?: {
    accel?: number;
    decel?: number;
}): BehaviorClock;
/**
 * The behaviour's eased progress (0..1) at `timeMs` after the effect start.
 * Before its start it has no effect; after its active time it holds the
 * final value (`fill="hold"`, what PowerPoint writes on every preset).
 */
export declare function behaviorPhaseAt(clock: BehaviorClock, timeMs: number): BehaviorPhase;
//# sourceMappingURL=animation-behavior-timing.d.ts.map