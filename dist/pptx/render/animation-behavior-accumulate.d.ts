/**
 * `animation-behavior-accumulate` - fold a composed effect's behaviours into
 * one element state at an instant (see `animation-behavior-player`).
 *
 * Behaviours arrive sorted by start time (document order breaks ties); each
 * one that has started overrides or adds to what the earlier ones left, as
 * in SMIL, and holds its end value once finished. A formula's bare `ppt_x`
 * reads the attribute as it stood when that behaviour started, so every
 * behaviour gets a snapshot of the state accumulated up to its own start.
 *
 * @module render/animation-behavior-accumulate
 */
import type { PptxAnimationBehavior } from 'ooxml-core/pptx';
import type { BehaviorClock } from './animation-behavior-timing.js';
import type { BehaviorValue } from './animation-behavior-values.js';
import type { RevealEdge } from './animation-mask-reveal.js';
import type { PptFormulaVars } from './animation-ppt-formula.js';
export interface BehaviorEntry {
    behavior: PptxAnimationBehavior;
    clock: BehaviorClock;
    index: number;
}
/** Geometry the formulas read: the authored centre/size, slide fractions. */
export interface BehaviorBase {
    ppt_x: number;
    ppt_y: number;
    ppt_w: number;
    ppt_h: number;
}
/** The accumulated state after applying some behaviours. */
export interface BehaviorAccum {
    values: Record<string, BehaviorValue>;
    scaleX: number;
    scaleY: number;
    spin: number;
    motionX: number;
    motionY: number;
    opacity: number;
    /** An element-local `wipe` reveal, when one is running or has run. */
    wipe?: {
        edge: RevealEdge;
        revealed: number;
    };
}
/** Formula variables: authored geometry under `orig_`, current geometry bare. */
export declare function formulaVars(base: BehaviorBase, current: BehaviorAccum['values']): PptFormulaVars;
/**
 * Accumulates `entries` at an effect-relative time, caching each entry's
 * start snapshot (it depends only on the entries before it).
 */
export declare function createAccumulator(entries: readonly BehaviorEntry[], base: BehaviorBase, aspect?: number): (timeMs: number) => BehaviorAccum;
//# sourceMappingURL=animation-behavior-accumulate.d.ts.map