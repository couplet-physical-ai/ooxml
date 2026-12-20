/**
 * The inspector's Quick Styles picker: every `SHAPE_QUICK_STYLES` preset (solid fills, outlines,
 * fills with a shadow) as one tile drawn by `shapeTileSvg`, in rows of six. A pick merges the
 * preset over the shape's style (`shapeQuickStylePatch`), so a style the preset does not set is
 * kept. No tile is marked: a preset is an overlay, so a shape's style cannot tell which one, if
 * any, was applied last.
 *
 * @module render/ribbon-galleries/quick-styles-gallery
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryDescriptor } from './gallery-types.js';
/** The Quick Styles gallery; `disabled` when the selection takes no shape style. */
export declare function buildQuickStylesGallery(disabled?: boolean): RibbonGalleryDescriptor;
/** The shape style a Quick Styles tile sets, for hosts that merge it themselves. */
export declare function quickStyleShapeStyle(itemId: string): Partial<ShapeStyle> | undefined;
export declare const QUICK_STYLES_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=quick-styles-gallery.d.ts.map