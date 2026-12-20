/**
 * Picture Format > Picture Styles: PowerPoint's 28 built-in picture styles
 * (catalogue: `picture-styles-catalog.ts`, captured from PowerPoint). A pick
 * replaces the picture's geometry, frame, effects and 3-D wholesale; see
 * `picture-styles-patch.ts`.
 *
 * @module render/ribbon-galleries/picture-styles-gallery
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
import type { PictureStyleSpec } from 'ooxml-core/drawingml';
/** True when `element` carries exactly what picking `spec` writes (geometry, frame and effects). */
export declare function pictureStyleMatches(spec: PictureStyleSpec, element: PptxElement): boolean;
export declare const PICTURE_STYLES_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=picture-styles-gallery.d.ts.map