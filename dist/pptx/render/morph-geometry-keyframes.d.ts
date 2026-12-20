/**
 * CSS keyframe generation for shape-geometry morphing.
 *
 * Produces a `clip-path` keyframe animation that interpolates between two
 * elements' resolved outlines across the transition. Because CSS cannot tween
 * arbitrary `path()` shapes on its own, the animation is baked: it samples the
 * interpolated outline at a series of percentage stops and emits each as an
 * explicit `clip-path: path('...')` keyframe.
 *
 * @module render/morph-geometry-keyframes
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphAnimationStyle, MorphPair } from './morph-types.js';
/** Number of intermediate keyframe stops baked into a geometry morph. */
export declare const GEOMETRY_MORPH_STEPS = 8;
/**
 * An element's shape adjustments as a stable string, key order and all.
 *
 * Sorted rather than serialised in insertion order, because two decks can write
 * the same handles in a different order and every question asked of this string
 * ("did the outline change?") is only meaningful when equal outlines produce
 * equal strings.
 *
 * Exported because the same question decides whether a pair is INERT: an
 * adjustment handle that moved repaints the outline just as surely as a
 * different preset does, so `appearanceSignature` reads it too.
 */
export declare function serializeShapeAdjustments(element: PptxElement): string;
/**
 * Decide whether a matched pair warrants geometry morphing rather than a plain
 * crossfade. True when both elements carry a shape type and those types differ
 * (or their adjustment outlines differ), since same-type same-adjustment shapes
 * already morph correctly via the transform/scale animation.
 *
 * @param pair The matched element pair.
 * @returns True when geometry interpolation should be applied.
 */
export declare function shouldGeometryMorph(pair: MorphPair): boolean;
/**
 * Generate a `clip-path` geometry-morph animation for a matched pair whose
 * shape outline changes. Returns null when the pair does not need geometry
 * morphing or its outlines cannot be resolved.
 *
 * The emitted animation targets the incoming element id and is intended to run
 * alongside the pair's transform/opacity animation, replacing the crossfade for
 * shape-type changes with a true outline tween.
 *
 * @param pair       The matched element pair.
 * @param durationMs Animation duration in milliseconds.
 * @param pairIndex  Index of the pair for unique keyframe naming.
 * @param steps      Number of baked stops (defaults to {@link GEOMETRY_MORPH_STEPS}).
 * @returns A geometry-morph animation style, or null.
 */
export declare function generateGeometryMorphAnimation(pair: MorphPair, durationMs: number, pairIndex: number, steps?: number): MorphAnimationStyle | null;
//# sourceMappingURL=morph-geometry-keyframes.d.ts.map