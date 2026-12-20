/**
 * SmartArt 3D - which 2D geometry the 3D model is built from.
 *
 * The SVG renderers prefer the cached `dsp:` drawing (`smartArtData.drawingShapes`,
 * PowerPoint's own layout output, with the deck's real theme fills) and only
 * run the layout engine when a deck carries no cache. The 3D scene used to
 * ALWAYS run the layout engine, so the same element rendered with different
 * geometry and different colours the moment the scene was switched on, and a
 * diagram that had been saved and reopened (which then carries both a cache
 * and a `layoutDefinition`) could change shape entirely. This module gives
 * the 3D path the same preference order: cached drawing first, engine second.
 */
import type { PptxSmartArtDrawingShape, PptxSmartArtNode, SmartArtStyle } from 'ooxml-core/pptx';
import type { SmartArtElementLayoutSource } from './smartart-layout.js';
import type { BoundingBox, SmartArtLayoutResult } from './smartart-layout-types.js';
/** The subset of `PptxSmartArtData` this module reads. */
export type SmartArt3DLayoutSource = SmartArtElementLayoutSource & {
    drawingShapes?: PptxSmartArtDrawingShape[];
};
/**
 * Layout geometry for the 3D model from the cached drawing, in element-box
 * coordinates (the drawing is fitted `xMidYMid meet`, exactly as the SVG
 * renderers place it), or `null` when the element carries no cache.
 */
export declare function drawingShapesLayoutResult(elementId: string, shapes: PptxSmartArtDrawingShape[] | undefined, box: BoundingBox, palette: string[], style: SmartArtStyle, family: SmartArtLayoutResult['family']): SmartArtLayoutResult | null;
/**
 * The geometry the 3D model should be built from: the cached drawing when
 * the element has one (same source, same colours as the SVG renderers),
 * otherwise the shared layout engine.
 */
export declare function resolveSmartArt3DLayout(smartArtData: SmartArt3DLayoutSource, nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
//# sourceMappingURL=smartart-3d-layout-source.d.ts.map