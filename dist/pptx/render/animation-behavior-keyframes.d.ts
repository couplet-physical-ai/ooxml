/**
 * `animation-behavior-keyframes` - bake a {@link BehaviorPlayer} into one CSS
 * `@keyframes` block for the click-group timeline.
 *
 * A purely linear tree (Fly, Crawl) needs only its breakpoints. Anything
 * curved (formula stops, accel/decel, `tmFilter`, motion paths) is sampled
 * densely. The effect's own accel/decel is baked into the samples too (it
 * applies per behaviour, see `animation-behavior-timing`), and the step is
 * then played linearly: a CSS timing function applies per keyframe
 * interval, so it could not express that ramp over many stops anyway.
 *
 * @module render/animation-behavior-keyframes
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationElementBox } from './animation-render-context.js';
export interface BehaviorKeyframes {
    keyframeName: string;
    css: string;
    /** Set when the effect's accel/decel was baked into the samples: play the step linearly. */
    easing?: 'linear';
}
/** Naming and units for {@link buildBehaviorKeyframes}. */
export interface BehaviorKeyframesOptions {
    /** Keyframe name prefix (`pptx-tl-bhvr` for the slide-show timeline). */
    prefix?: string;
    /**
     * Slide size in px: translations are then written in px instead of against
     * the `--pptx-slide-w`/`--pptx-slide-h` stage variables (the editor canvas
     * preview measures its own stage).
     */
    slidePx?: {
        width: number;
        height: number;
    };
    themeColorMap?: Readonly<Record<string, string>> | undefined;
}
/**
 * Keyframes that play `anim`'s own behaviour tree, or `undefined` when the
 * player cannot represent it (see {@link createBehaviorPlayer}).
 */
export declare function buildBehaviorKeyframes(anim: Pick<PptxNativeAnimation, 'behaviors' | 'durationMs' | 'presetClass' | 'accel' | 'decel'>, uid: number, box: AnimationElementBox | undefined, options?: BehaviorKeyframesOptions): BehaviorKeyframes | undefined;
//# sourceMappingURL=animation-behavior-keyframes.d.ts.map