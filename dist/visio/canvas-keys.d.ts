import { type ViewerController } from './controller.js';
import type { CanvasEditing } from './canvas-editing.js';
/** Delete the selection through the controller; false when there is nothing deletable. */
export declare function deleteDiagramSelection(controller: ViewerController, announce: (message: string) => void): Promise<void>;
/**
 * The few keys a bare drawing surface answers, gated like the full viewer's: Delete removes the
 * selection, Escape drops the draw tool, Ctrl+Z and Ctrl+Y walk the history.
 */
export declare function wireCanvasKeys(viewport: HTMLElement, controller: ViewerController, editing: CanvasEditing, announce: (message: string) => void): () => void;
