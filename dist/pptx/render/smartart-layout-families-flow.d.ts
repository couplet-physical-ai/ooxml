/**
 * SmartArt layout engine - flow-shaped family computers (gear, timeline,
 * bending/snake).
 *
 * These three arrangements were previously React-only (bespoke JSX in
 * `packages/react/.../smartart-renderer-*`), so the four bindings that call
 * `computeSmartArtLayout` silently degraded `interlockingGears` to a radial
 * burst and `basicTimeline` / `bendingProcess` to a chevron row. Ported here as
 * pure geometry so all five draw the same diagram.
 *
 * Everything uses the existing `RenderedNode` kinds (a gear is a polygon: its
 * teeth are straight segments) and emits exactly one rendered node per source
 * node, the contract `reflowToDrawingShapes` and every binding's node-id
 * alignment rely on.
 */
import type { PptxSmartArtNode, SmartArtStyle } from 'ooxml-core/pptx';
import type { BoundingBox, SmartArtLayoutResult } from './smartart-layout-types.js';
/**
 * Interlocking cogs for the first three nodes, with any further nodes listed
 * as a colour-keyed legend down the right-hand side.
 */
export declare function computeGearLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/**
 * A horizontal axis with a dot per node, captions alternating above and below
 * and joined to their dot by a stem in the node's own colour.
 */
export declare function computeTimelineLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/**
 * A multi-row grid where even rows flow left-to-right and odd rows flow
 * right-to-left, with an arrow between consecutive nodes.
 */
export declare function computeBendingLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
//# sourceMappingURL=smartart-layout-families-flow.d.ts.map