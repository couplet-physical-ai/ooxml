/**
 * Element to editable points: the "convert to freeform" step PowerPoint runs
 * the moment Edit Points is chosen.
 *
 * Three sources, in priority order:
 *
 *  1. structured `a:custGeom` paths (`customGeometryPaths`), re-evaluated
 *     against the current `shapeAdjustments` when raw guide XML survived parse;
 *  2. a freeform's aggregate SVG `pathData` when no structured paths exist;
 *  3. the preset geometry, evaluated by core's ECMA-376 engine
 *     (`evaluatePresetShape`) at the element's current size and adjustments.
 *
 * Every source is mapped from its own coordinate space onto the element's
 * local pixel box, so the model is always in `0..width x 0..height`.
 *
 * @module render/edit-points/edit-points-import
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { EditGeometry } from './edit-points-types.js';
/**
 * Whether `element` is a shape Edit Points can work on at all (lock state is a
 * separate question; see `canEditElementPoints`).
 */
export declare function isEditPointsCandidate(element: PptxElement | null | undefined): boolean;
/** The element's outline as editable points, or `undefined` when it has none. */
export declare function editGeometryFromElement(element: PptxElement): EditGeometry | undefined;
//# sourceMappingURL=edit-points-import.d.ts.map