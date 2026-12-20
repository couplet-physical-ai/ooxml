/**
 * The copies `morph-text-body` paints a shape's body and text with, and the
 * keyframes each copy travels on.
 *
 * @module render/morph-text-body-copies
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphTextTransform } from './morph-text-transform.js';
/**
 * Whether `element` carries an effect its body and text copies could not
 * share out. An outer shadow under an opaque fill is the body's alone (the
 * shape casts it, and the fill hides any the text would cast); measured on a
 * shadowed rounded rectangle whose text changes Calibri 28 pt -> Arial 40 pt,
 * PowerPoint 16 keeps the shadow under the body on every frame and carries
 * the text glyph over glyph with no shadow of its own. Every other effect
 * keeps the pair whole.
 */
export declare function morphCopiesCannotSplitEffects(element: PptxElement): boolean;
/** `element` under `id` with its text taken out. */
export declare function morphBodyCopy(element: PptxElement, id: string): PptxElement;
/**
 * `element` with its flips taken out and a vertical flip turned into a half
 * turn, when its text paints the same that way, else `undefined` (see
 * `morph-text-flip`).
 */
export declare function morphUprightText(element: PptxElement): PptxElement | undefined;
/**
 * `element` under `id` with its fill, outline and body effects taken out,
 * painted unflipped. Pass the upright element ({@link morphUprightText}).
 */
export declare function morphTextCopy(element: PptxElement, id: string): PptxElement;
/**
 * One frame of a copy's journey: the transform, then its rotation, scale,
 * flips (stated only when the pair has any, so both frames share one
 * function list) and, for a turning text copy, the pivot.
 */
export declare function morphCopyTransform(t: MorphTextTransform, rotation: number, flips?: Pick<PptxElement, 'flipHorizontal' | 'flipVertical'>): string;
/** The box interpolation's incoming start: the incoming box laid over the outgoing one. */
export declare function morphBoxStart(from: PptxElement, to: PptxElement): MorphTextTransform;
/** The box interpolation's ghost end: the outgoing box laid over the incoming one. */
export declare function morphBoxEnd(from: PptxElement, to: PptxElement): MorphTextTransform;
/** Whether two transforms place the same box within a fraction of a pixel. */
export declare function sameMorphTransform(a: MorphTextTransform, b: MorphTextTransform): boolean;
export declare function morphCopyKeyframes(name: string, from: {
    transform: string;
    opacity: number;
}, to: {
    transform: string;
    opacity: number;
}): string;
//# sourceMappingURL=morph-text-body-copies.d.ts.map