/**
 * SmartArt reflow: convert algorithmic layout results back to
 * PptxSmartArtDrawingShape[] so the drawing-shape renderer handles post-edit
 * display and shapes round-trip correctly through save.
 *
 * When structural edits (add/remove/reorder/text/style) clear `drawingShapes`,
 * `rebuildDrawingShapesIfCleared` calls the layout engine and converts the
 * geometry back to drawing shapes so the richer DrawingShapeRenderer path
 * stays active rather than falling back to the plain SVG family renderer.
 *
 * @module smartart-reflow-to-shapes
 */
import type { PptxSmartArtData, PptxSmartArtDrawingShape, PptxSmartArtNode, SmartArtLayout, SmartArtStyle } from 'ooxml-core/pptx';
import type { BoundingBox, SmartArtLayoutResult } from './smartart-layout-types.js';
/**
 * Convert a SmartArt layout result to an array of PptxSmartArtDrawingShape.
 *
 * Rendered nodes are matched to source nodes by flat index when the counts
 * align; otherwise the rendered node's key is used as the node-id suffix.
 * Connector paths are omitted: PptxSmartArtDrawingShape has no SVG path field,
 * and connectors carry no editable content anyway.
 */
export declare function reflowToDrawingShapes(layoutResult: SmartArtLayoutResult, nodes: readonly PptxSmartArtNode[]): PptxSmartArtDrawingShape[];
/**
 * Rebuild drawing shapes from the algorithmic layout engine when they have been
 * cleared by a structural edit (add/remove/reorder/text/style change on a node).
 *
 * Returns the original data unchanged when drawing shapes are already populated
 * or when there are no nodes to lay out.
 *
 * @param smartArtData  - The updated SmartArt data (with cleared drawingShapes).
 * @param layout        - Named layout preset from the element (may be undefined).
 * @param palette       - Resolved colour palette (hex strings).
 * @param style         - Resolved SmartArt style intensity.
 * @param elementId     - Element ID used for stable SVG key generation.
 * @param box           - Pixel bounding box of the element.
 */
export declare function rebuildDrawingShapesIfCleared(smartArtData: PptxSmartArtData, layout: SmartArtLayout | undefined, palette: string[], style: SmartArtStyle, elementId: string, box: BoundingBox): PptxSmartArtData;
//# sourceMappingURL=smartart-reflow-to-shapes.d.ts.map