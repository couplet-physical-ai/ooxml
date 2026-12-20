import { type PptxElementAnimation } from 'ooxml-core/pptx';
import type { AnimationEditingSlide } from './ribbon-animation-editing.js';
export declare function editableAnimation(animations: readonly PptxElementAnimation[], elementId: string | undefined): PptxElementAnimation | undefined;
export interface AnimationPaint {
    source: {
        slideId: string | undefined;
        elementId: string;
    };
    effect: Omit<PptxElementAnimation, 'elementId' | 'order'>;
}
export declare function canCaptureAnimationPaint(slide: AnimationEditingSlide, elementId: string | undefined, nodeId: number | undefined): boolean;
/** Capture a value snapshot and discard source-bound interactive trigger data. */
export declare function captureAnimationPaint(slide: AnimationEditingSlide, elementId: string | undefined, nodeId?: number): AnimationPaint | undefined;
/** Replace the target's editor effects in place, or append after the full timeline. */
export declare function applyAnimationPaint(paint: AnimationPaint, slide: AnimationEditingSlide, elementId: string): PptxElementAnimation[] | undefined;
//# sourceMappingURL=animation-painter.d.ts.map