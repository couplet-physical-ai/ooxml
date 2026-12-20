/**
 * `animation-motion-path-chain` - chained (`p:animMotion` sequence) motion
 * paths: merging same-target path segments and playing them as ONE continuous
 * choreography.
 *
 * PowerPoint decks frequently express one continuous journey (a crane picking
 * an object up, carrying it across, and setting it down) as SEVERAL
 * `presetClass: "path"` effects on the SAME shape, timed back-to-back inside
 * one sequence (each with its own effect-wrapper offset via
 * `parGroupDelayMs`). All segments share ONE reference frame: slide-fraction
 * offsets from the shape's own layout position (`pathEditMode="relative"`,
 * `origin="layout"`), which is exactly the frame a CSS `translate()` applied
 * to that shape speaks.
 *
 * Played naively as separate per-segment CSS animations the journey breaks in
 * two ways:
 * 1. The playback engine keeps one CSS animation per element (later steps
 *    replace earlier ones in its element-state map), so only the LAST
 *    segment's keyframes ever attach.
 * 2. With `animation-fill-mode: both` (the `path` default) that last
 *    segment's 0% frame shows during its whole `animation-delay`, so the
 *    shape teleports to that segment's start offset the moment the click
 *    fires and sits there frozen.
 *
 * The fix here merges each run of same-target path segments into a single
 * synthetic animation whose keyframes cover the whole journey: waypoints land
 * at their AUTHORED time positions (each segment keeps its own duration and
 * accel/decel easing), and the 0% frame is the first segment's own start
 * offset - which deck authors place at the shape's resting spot, so the
 * pre-delay freeze shows the shape standing still, as authored, instead of
 * teleporting.
 *
 * @module render/animation-motion-path-chain
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { MotionPoint } from './animation-motion-path.js';
export { buildChainedMotionKeyframes } from './animation-motion-chain-keyframes.js';
/** One authored path segment inside a merged chain, in authored time. */
export interface ChainedMotionSegment {
    /** Parsed waypoints, in the shared slide-fraction offset frame. */
    points: MotionPoint[];
    /** Authored start offset (ms) from the chain window's start. */
    startMs: number;
    /** Authored active duration (ms) of this segment. */
    durationMs: number;
    /** CSS timing function for this segment (from its authored accel/decel). */
    easing: string;
}
/** A synthetic path animation carrying its merged segment breakdown. */
export interface ChainedMotionAnimation extends PptxNativeAnimation {
    /** Segment breakdown consumed by `buildChainedMotionKeyframes`. Render-only. */
    motionChain?: ChainedMotionSegment[];
    /** True for the members a merge consumed into a chain head. */
    motionChainSwallowed?: boolean;
    /**
     * True when the same sequence holds an authored EXIT for this element at
     * (or before) the chain start: the element is hidden by that exit and must
     * stay hidden (via the chain keyframes' leading `opacity: 0`) until the
     * journey's own start, then pop in exactly as the first segment begins.
     */
    motionChainHideUntilStart?: boolean;
}
export declare function isChainedMotionAnimation(anim: PptxNativeAnimation): anim is ChainedMotionAnimation;
export declare function isChainedMotionSwallowed(anim: PptxNativeAnimation): boolean;
/**
 * Merge same-target path animations into chained synthetic animations,
 * preserving array order and leaving swallowed members in place (flagged) so
 * callers can skip them without disturbing their own prevStep bookkeeping.
 *
 * A run qualifies when every member:
 *
 * - is `presetClass: "path"` with an actual `motionPath`,
 * - resolves to the same element id,
 * - carries an absolute effect-wrapper offset (`parGroupDelayMs`), so removal
 *   cannot disturb the prevStep delay chaining other animations rely on,
 * - carries none of the extras the chain keyframes cannot reproduce,
 * - and (except for the run's head) is NOT `onClick`-triggered, so a chain
 *   can never collapse two click groups into one.
 *
 * Segments carrying animation SOUNDS still merge: their motion is consumed
 * into the chain, and the builder emits each swallowed member's sound as a
 * sound-only timeline step timed at the segment's own start, so the crane's
 * move / drop cues keep firing at the authored moments.
 *
 * Runs need not be adjacent in the array (decks interleave other shapes'
 * effects between one shape's segments); members are ordered by their
 * authored wrapper offsets inside the run. Gaps between segments are fine -
 * the keyframes hold the last reached position across them.
 */
export declare function mergeChainedMotionPathAnims(anims: readonly PptxNativeAnimation[]): PptxNativeAnimation[];
//# sourceMappingURL=animation-motion-path-chain.d.ts.map