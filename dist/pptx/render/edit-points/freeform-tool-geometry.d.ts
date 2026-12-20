/**
 * Geometry for PowerPoint's Insert > Shapes > Lines drawing tools that build
 * an `a:custGeom` freeform from clicks:
 *
 *  - **Freeform: Shape** (`freeformShape`): each click places a corner; a drag
 *    between clicks adds a freehand run (simplified, then drawn as short
 *    straight segments, as PowerPoint stores it);
 *  - **Curve** (`curve`): each click places a point the outline passes
 *    through smoothly (a Catmull-Rom spline, emitted as cubic Beziers).
 *
 * Both close when the user clicks back on the start point, and otherwise stay
 * open. The element box, EMU path space and serialisation are the same as an
 * Edit Points commit (`editGeometryToElementPatch`), so a drawn freeform is
 * byte-for-byte the kind of shape Edit Points produces.
 *
 * @module render/edit-points/freeform-tool-geometry
 */
import type { ShapePptxElement } from 'ooxml-core/pptx';
import type { EditGeometry, EditPoint } from './edit-points-types.js';
/** The two click-to-place drawing tools. */
export type FreeformToolKind = 'freeformShape' | 'curve';
/** Every drawing tool id (the customisation catalogue reads this). */
export declare const FREEFORM_TOOL_IDS: readonly FreeformToolKind[];
/** i18n keys for the tools' labels. */
export declare const FREEFORM_TOOL_LABEL_KEYS: Record<FreeformToolKind, string>;
/** One placed point: a clicked corner, or a sample from a freehand drag. */
export interface FreeformToolVertex extends EditPoint {
    freehand?: boolean;
}
/** Freehand samples closer than this to the simplified line are dropped (slide px). */
export declare const FREEFORM_FREEHAND_TOLERANCE_PX = 1;
/** Default look of a drawn freeform: PowerPoint's Office theme accent 1. */
export declare const FREEFORM_TOOL_STYLE: {
    readonly fillColor: '#4472c4';
    readonly strokeColor: '#2f528f';
    readonly strokeWidth: 1;
    readonly openStrokeColor: '#4472c4';
    readonly openStrokeWidth: 1.5;
};
/** Simplify each freehand run, keeping every clicked corner. */
export declare function simplifyFreeformVertices(points: readonly FreeformToolVertex[]): EditPoint[];
/**
 * The editable geometry for a finished drawing (slide-pixel coordinates), or
 * `undefined` when fewer than two distinct points were placed.
 */
export declare function buildFreeformToolGeometry(tool: FreeformToolKind, vertices: readonly FreeformToolVertex[], closed: boolean): EditGeometry | undefined;
/**
 * The `shape` element a finished drawing inserts, or `undefined` for a
 * drawing with fewer than two distinct points. A closed outline is filled; an
 * open one is a line (PowerPoint does the same).
 */
export declare function buildFreeformToolElement(tool: FreeformToolKind, vertices: readonly FreeformToolVertex[], closed: boolean, id?: string): ShapePptxElement | undefined;
//# sourceMappingURL=freeform-tool-geometry.d.ts.map