import type { ViewerController } from './controller.js';
/**
 * The Shapes window (Search shapes, the drawing's own stencil and the built-in stencils), mounted
 * on its own. Dragging a master onto the mounted canvas, or pressing Enter on it, creates the shape
 * through the same flow as the full viewer, so it obeys the same edit permission.
 */
export declare function mountDiagramShapes(host: HTMLElement, controller: ViewerController, options?: {
    locale?: string | undefined;
}): () => void;
