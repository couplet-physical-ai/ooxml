/**
 * Element-patch helpers shared by the style galleries: replacing a shape's
 * whole fill/outline/effect set (a gallery pick is a REPLACEMENT in
 * PowerPoint, not an overlay) and recolouring text that still inherits its
 * colour.
 *
 * @module render/ribbon-galleries/gallery-element-patch
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
/**
 * The element's shape style with every fill, outline, effect and style-matrix
 * key removed, so a gallery preset replaces them wholesale. Connector
 * arrowheads and connection sites survive.
 */
export declare function shapeStyleWithoutFormatting(element: PptxElement): ShapeStyle;
/**
 * Recolour every run whose colour is inherited (not authored on the run) to
 * `color`, updating its inheritance baseline too, so the writer still leaves
 * the run colour to `<a:fontRef>` exactly as PowerPoint does. Returns the
 * `textSegments` / `textStyle` part of a patch, or `{}` when the element has
 * no text.
 */
export declare function recolorInheritedText(element: PptxElement, color: string | undefined): Partial<PptxElement>;
/**
 * Replace the element with `elementId` in `elements` with `replacements` in
 * place, preserving paint order. Returns `null` when `elementId` is absent.
 */
export declare function replaceElementInList(elements: readonly PptxElement[], elementId: string, replacements: readonly PptxElement[]): PptxElement[] | null;
//# sourceMappingURL=gallery-element-patch.d.ts.map