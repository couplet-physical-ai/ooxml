/**
 * An element's filled outline as polygon loops in SLIDE coordinates, the input
 * the Merge Shapes boolean works on.
 *
 * The geometry is the same one the renderers paint: custom geometry through
 * `resolveLiveCustomGeometryPath` (or the structured `customGeometryPaths` a
 * freeform carries), presets through core's `evaluatePresetShape`, and a
 * plain rectangle for a text box. Curves are flattened, then the element's
 * flips and rotation are applied about its centre, the way `a:xfrm` applies
 * them, so a rotated shape merges where it is drawn rather than where its
 * unrotated box would be.
 *
 * @module render/merge-shapes/element-outline
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { PolygonLoop } from './polygon-types.js';
/** Samples per full curve when flattening; enough for a smooth merged ellipse. */
export declare const MERGE_CURVE_SEGMENTS = 24;
/**
 * The element's filled area as loops in slide pixels (even-odd), or an empty
 * list for a stroke-only geometry such as a line or an open arc.
 */
export declare function elementOutlineLoops(el: PptxElement, curveSegments?: number): PolygonLoop[];
//# sourceMappingURL=element-outline.d.ts.map