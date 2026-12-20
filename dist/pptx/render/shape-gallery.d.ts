export { SHAPE_THUMB_VIEW_BOX, shapeThumbnailPath } from '../../ribbon/shape-thumbnail.js';
import type { FreeformToolKind } from './edit-points/freeform-tool-geometry.js';
/** What picking an item does. */
export type ShapeGalleryAction = {
    kind: 'shape';
    value: string;
} | {
    kind: 'actionButton';
    value: string;
} | {
    kind: 'freeform';
    value: FreeformToolKind;
}
/** Listed, but the editor cannot draw it yet. */
 | {
    kind: 'unsupported';
};
export interface ShapeGalleryItem {
    /** Stable id: the preset name, or `freeform:<tool>`. Also what the recent row stores. */
    id: string;
    labelKey: string;
    /** English name. */
    fallback: string;
    /** SVG path data on the {@link SHAPE_THUMB_VIEW_BOX} grid, outline only. */
    path: string;
    action: ShapeGalleryAction;
}
export interface ShapeGallerySection {
    id: string;
    headingKey: string;
    heading: string;
    items: readonly ShapeGalleryItem[];
}
export declare const RECENT_SHAPES_KEY = "pptx-ui.shapes.recent";
export declare const RECENT_SHAPES_MAX = 8;
export declare const RECENT_SHAPES_HEADING_KEY = "pptx.shapes.category.recent";
/** Every item of the gallery, in category order. */
export declare const SHAPE_GALLERY_ITEMS: readonly ShapeGalleryItem[];
export declare function shapeGalleryItem(id: string): ShapeGalleryItem | undefined;
/** The item a picked value stands for: an id, or the token a host got from a pick. */
export declare function shapeGalleryItemForValue(value: string): ShapeGalleryItem | undefined;
/** The recently used ids, newest first; unknown or malformed storage reads as empty. */
export declare function readRecentShapes(): string[];
/** Remember a pick (an item id or the token the host received) at the front of the row. */
export declare function pushRecentShape(idOrValue: string): void;
/** The sections in order: Recently Used Shapes when there are any, then the categories. */
export declare function shapeGallerySections(recent?: readonly string[]): readonly ShapeGallerySection[];
//# sourceMappingURL=shape-gallery.d.ts.map