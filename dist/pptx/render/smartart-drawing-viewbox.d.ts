import type { DiagramDrawingBounds } from 'ooxml-core/diagram';
import type { PptxSmartArtDrawingShape } from 'ooxml-core/pptx';
export type DrawingViewBox = DiagramDrawingBounds;
/** Preserve the per-field fallback of PowerPoint's independent text rectangle. */
export declare function computeDrawingViewBox(shapes: readonly PptxSmartArtDrawingShape[]): DrawingViewBox;
//# sourceMappingURL=smartart-drawing-viewbox.d.ts.map