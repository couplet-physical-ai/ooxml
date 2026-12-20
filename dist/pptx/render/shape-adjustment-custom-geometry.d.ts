import type { PptxElement } from 'ooxml-core/pptx';
import type { DerivedAdjustmentHandle } from './shape-adjustment-model.js';
/**
 * Every adjust handle a `a:custGeom` shape's own `a:ahLst` declares, derived
 * by evaluating each `a:ahXY`/`a:ahPolar` against the geometry's `a:avLst`/
 * `a:gdLst` (overridden by any in-progress `shapeAdjustments` patch, so a
 * drag repositions the handle live) and probing its drag scale.
 *
 * Empty for a shape with no `a:ahLst`, or one whose `customGeometryRawData`
 * did not survive parse (nothing to evaluate `a:gdLst` against).
 */
export declare function deriveCustomGeometryAdjustmentHandles(element: PptxElement): DerivedAdjustmentHandle[];
//# sourceMappingURL=shape-adjustment-custom-geometry.d.ts.map