import type { OfficeGalleryState, OfficeUiGallery } from '../ribbon/gallery.js';
/** A master of the drawing a stencil shape can change to; `preview` is its drawn SVG markup. */
export interface ChangeShapeMaster {
    id: string;
    name: string;
    preview?: string;
}
/**
 * Gallery state: the Basic Shapes for a shape drawn here; for a stencil shape the other masters
 * of the Document Stencil (`masters`) and, when `builtIn` allows, the Basic Shapes too (the shape
 * then becomes an instance of that built-in master). `reason` disables every tile and names why.
 */
export declare function changeShapeState(reason: string | undefined, masters?: readonly ChangeShapeMaster[], builtIn?: boolean): OfficeGalleryState;
/**
 * Home > Editing > Change Shape: the shared `office-ui-gallery`. A pick raises
 * `{ type: 'change-shape', shape }`, where `shape` is a Basic Shapes outline or `document:<id>`
 * for a master of the drawing; the viewer keeps the tiles, `disabled` and the trigger's tooltip
 * in step with the selection (`syncChangeShape`).
 */
export declare function changeShapeGallery(doc: Document): OfficeUiGallery;
/** Enable the gallery, or disable it with the reason as its tooltip (as unsupported commands do). */
export declare function syncChangeShape(gallery: OfficeUiGallery, reason: string | undefined, masters?: readonly ChangeShapeMaster[], builtIn?: boolean): void;
