/**
 * Editable points back to an element: the patch that turns a shape into (or
 * keeps it as) an `a:custGeom` freeform.
 *
 * The patch re-anchors the box to the outline's tight bounds (as PowerPoint
 * does after every Edit Points gesture), keeps the outline where it is on the
 * slide even when the shape is rotated or flipped, and writes the geometry in
 * both forms every consumer reads: the structured `customGeometryPaths` the
 * save pipeline serialises, and the aggregate SVG `pathData` the renderers
 * paint. Path coordinates are EMU (9525 per pixel), the space PowerPoint
 * itself authors freeforms in, so the saved `a:path/@w`/`@h` equal the
 * shape's `a:ext`.
 *
 * Everything that described the OLD geometry is cleared: preset adjustments,
 * raw guide / handle / connection-site XML and the text rectangle. Left in
 * place, the save pipeline would re-derive the outline from that stale raw
 * XML instead of the edited points.
 *
 * @module render/edit-points/edit-points-export
 */
import type { CustomGeometryPath, ShapePptxElement } from 'ooxml-core/pptx';
import type { EditFrame, EditGeometry } from './edit-points-types.js';
/** Path coordinate units per local pixel (EMU per CSS pixel). */
export declare const EDIT_POINTS_PATH_SCALE = 9525;
/** The element fields an Edit Points commit writes. */
export type EditPointsElementPatch = Pick<ShapePptxElement, 'x' | 'y' | 'width' | 'height' | 'shapeType' | 'shapeAdjustments' | 'pathData' | 'pathWidth' | 'pathHeight' | 'customGeometryPaths' | 'customGeometryRawData' | 'customGeometryAdjustHandlesXY' | 'customGeometryAdjustHandlesPolar' | 'customGeometryConnectionSites' | 'customGeometryTextRect'>;
/** Tight local bounds of every sub-path (curves by their true extent). */
export declare function editGeometryBounds(geometry: EditGeometry): {
    minX: number;
    minY: number;
    maxX: number;
    maxY: number;
} | undefined;
/**
 * Serialise `geometry` as structured paths plus SVG, offset by `(ox, oy)` and
 * scaled by `scale`.
 */
export declare function editGeometryToPaths(geometry: EditGeometry, ox: number, oy: number, width: number, height: number, scale?: number): {
    paths: CustomGeometryPath[];
    svg: string;
};
/**
 * The element patch for `geometry` edited in `frame`, or `undefined` when the
 * geometry is empty (nothing left to draw).
 */
export declare function editGeometryToElementPatch(geometry: EditGeometry, frame: EditFrame): EditPointsElementPatch | undefined;
//# sourceMappingURL=edit-points-export.d.ts.map