import type { PptxActiveXControl } from 'ooxml-core/pptx';
import type { CanvasSize } from '../index.js';
/**
 * ActiveX controls (`p:controls > p:control`) cannot run inside a viewer.
 * Draw each one's static fallback picture when core resolved one, otherwise
 * a labelled placeholder badge, so the slide shows where the control lives
 * instead of a blank gap (React-only before this; the other bindings drew
 * nothing). Split out of `slide-stage.ts` to keep it inside the file-size
 * budget; see {@link getActiveXControlOverlayView} for the shared geometry
 * decision this maps onto DOM.
 */
export declare function buildActiveXControlsOverlay(doc: Document, controls: readonly PptxActiveXControl[], canvasSize: CanvasSize): HTMLElement;
//# sourceMappingURL=activex-controls-overlay.d.ts.map