/**
 * `animation-preview`  -  pure preview-descriptor construction for the editor's
 * animation panel: map an editor preset (+ direction / timing) to a CSS
 * keyframe name, definition and shorthand. The DOM player that injects the
 * `<style>` and toggles the element animation stays in each binding.
 *
 * @module render/animation-preview
 */
import type { PptxAnimationPreset, PptxAnimationDirection, PptxAnimationTimingCurve } from 'ooxml-core/pptx';
import type { PreviewGeometry } from './animation-preview-behavior.js';
/**
 * Map a timing curve name to a CSS easing string.
 * Supports the standard OOXML timing curves plus cubic-bezier extraction. An
 * unset curve plays `linear`, like the `accel=0 decel=0` the writer saves.
 */
export declare function timingCurveToCss(curve?: PptxAnimationTimingCurve, cubicBezierValues?: string): string;
export interface AnimationPreviewDescriptor {
    /** CSS @keyframes name. */
    keyframeName: string;
    /** Full CSS @keyframes definition block. */
    keyframesCss: string;
    /** CSS animation shorthand value to apply. */
    cssAnimation: string;
    /** Duration in ms. */
    durationMs: number;
}
/**
 * Build a preview animation descriptor for a given preset.
 *
 * With `geometry` (the element's measured box on its stage, see
 * `measurePreviewGeometry`), an entrance or exit plays PowerPoint's own
 * behaviour tree for the preset and direction, exactly what the saved file
 * does in PowerPoint; otherwise, or for a preset without one, the preset
 * keyframe plays. Returns `undefined` if the preset doesn't have a known
 * effect.
 */
export declare function buildPreviewAnimation(preset: PptxAnimationPreset, options?: {
    direction?: PptxAnimationDirection;
    durationMs?: number;
    timingCurve?: PptxAnimationTimingCurve;
    cubicBezier?: string;
    geometry?: PreviewGeometry;
}): AnimationPreviewDescriptor | undefined;
/**
 * Parse OOXML timing curve bezier values from `a:cTn/a:timing/a:curve`.
 *
 * OOXML stores bezier control points as attributes:
 * - `x1`, `y1`  -  first control point (0..100000 range)
 * - `x2`, `y2`  -  second control point (0..100000 range)
 *
 * Returns a CSS `cubic-bezier()` string, or undefined if not parseable.
 */
export declare function parseOoxmlBezierCurve(x1: number | undefined, y1: number | undefined, x2: number | undefined, y2: number | undefined): string | undefined;
//# sourceMappingURL=animation-preview.d.ts.map