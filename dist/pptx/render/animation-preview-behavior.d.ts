/**
 * `animation-preview-behavior` - the editor's canvas preview of an entrance
 * or exit, played from PowerPoint's own behaviour tree for the preset and
 * direction (the one core's writer saves, see `capturedPresetNativeAnimation`)
 * through the same player the slide show uses.
 *
 * The preset keyframes the preview used before only knew a handful of
 * presets and moved a Fly In one element width with a fade; PowerPoint's
 * starts it just off the slide edge with no fade. Playing the saved tree
 * makes the preview show what the saved file will do in PowerPoint.
 *
 * @module render/animation-preview-behavior
 */
import type { PptxAnimationDirection, PptxAnimationPreset, PptxAnimationTimingCurve } from 'ooxml-core/pptx';
import type { AnimationElementBox } from './animation-render-context.js';
/** An element's box on its stage plus the stage size, both in px. */
export interface PreviewGeometry {
    box: AnimationElementBox;
    slidePx: {
        width: number;
        height: number;
    };
}
/** The descriptor shape `buildPreviewAnimation` returns. */
export interface BehaviorPreviewDescriptor {
    keyframeName: string;
    keyframesCss: string;
    cssAnimation: string;
    durationMs: number;
}
/**
 * Measure `element`'s box against its stage (its offset parent, laid out in
 * unscaled slide px), or `undefined` when it is not laid out.
 */
export declare function measurePreviewGeometry(element: HTMLElement): PreviewGeometry | undefined;
/**
 * A preview descriptor playing PowerPoint's tree for `preset` at `direction`,
 * or `undefined` when the preset is not an entrance/exit with a captured tree
 * or the player cannot represent it (the caller keeps its preset keyframe).
 */
export declare function buildBehaviorPreview(preset: PptxAnimationPreset, options: {
    direction?: PptxAnimationDirection;
    durationMs?: number;
    timingCurve?: PptxAnimationTimingCurve;
}, geometry: PreviewGeometry): BehaviorPreviewDescriptor | undefined;
//# sourceMappingURL=animation-preview-behavior.d.ts.map