/**
 * Compose authored motion, rotation, and scale behaviours into one CSS
 * keyframe block. OOXML permits those behaviours to share one effect wrapper,
 * while CSS animations that each write `transform` would overwrite each other.
 *
 * @module render/animation-transform-keyframes
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationElementBox } from './animation-render-context.js';
export interface TransformKeyframePrefixes {
    motion: string;
    rotationAbsolute: string;
    rotationRelative: string;
    scaleAbsolute: string;
    scaleRelative: string;
    transform: string;
}
/**
 * `p:animMotion/@_origin` (ST_TLAnimateMotionBehaviorOrigin, ECMA-376
 * S19.5.7): `layout` (the default) scales the path's percentage coordinates
 * against the SLIDE; `parent` scales them against the immediate PARENT
 * GROUP's box when the animated shape sits inside a group. A binding that
 * renders a grouped shape sets `--pptx-parent-w`/`--pptx-parent-h` (in px) on
 * that shape (or an ancestor it inherits from) to the group's own rendered
 * size; until a binding sets it, this falls back to the same default canvas
 * size `--pptx-slide-w`/`-h` uses, matching this module's existing
 * unset-custom-property behaviour rather than silently using the wrong box.
 */
export declare function slideOffset(percent: number, axis: 'w' | 'h', origin: string | undefined): string;
/**
 * True when the parsed animation contains an authored transform behaviour.
 * `box` is the animated shape's real rendered geometry (slide-fraction
 * units), when the caller has it; see `animation-render-context.ts`.
 */
export declare function hasAuthoredTransform(anim: PptxNativeAnimation, box?: AnimationElementBox): boolean;
export declare function formatNumber(value: number, fractionDigits?: number): string;
/**
 * Build one keyframe block so simultaneous transform behaviours remain
 * simultaneous instead of competing for the CSS `transform` property. `box`
 * is the animated shape's real rendered geometry (slide-fraction units),
 * when the caller has it; see `animation-render-context.ts`.
 */
export declare function buildTransformKeyframes(anim: PptxNativeAnimation, uid: number, prefixes: TransformKeyframePrefixes, box?: AnimationElementBox): {
    keyframeName: string;
    css: string;
} | undefined;
//# sourceMappingURL=animation-transform-keyframes.d.ts.map