/**
 * A Picture Styles pick as an element patch. The style REPLACES the
 * picture's geometry, fill, outline, effects and 3-D wholesale (PowerPoint
 * clears the previous style's effects), and the `ShapeStyle` built here is
 * field-for-field what core's load path produces for the XML PowerPoint
 * writes, so the save path writes that XML back.
 *
 * @module render/ribbon-galleries/picture-styles-patch
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import type { PictureStyleSpec } from 'ooxml-core/drawingml';
/** The picture's `ShapeStyle` after picking `spec` (connector keys aside, everything is replaced). */
export declare function pictureStyleShapeStyle(spec: PictureStyleSpec, element: PptxElement): ShapeStyle;
/**
 * The whole element patch: geometry (preset, guides, crop shape) plus the
 * style. A style's preset replaces any custom geometry, as in PowerPoint.
 */
export declare function pictureStylePatch(spec: PictureStyleSpec, element: PptxElement): Partial<PptxElement>;
//# sourceMappingURL=picture-styles-patch.d.ts.map