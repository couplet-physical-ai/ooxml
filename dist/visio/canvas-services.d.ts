import type { ViewerController } from './controller.js';
import type { ClipboardOperation } from './viewer-clipboard.js';
/**
 * What a mounted standalone canvas can do beyond the controller: the browser clipboard transport
 * and the drawing surface. Toolbar props and the shapes pane look these up by controller, so a
 * custom UI never reaches into the canvas element.
 */
export interface CanvasServices {
    readonly viewport: HTMLElement;
    /** Run a clipboard operation; rejects with the reason when it is unavailable. */
    clipboard(operation: ClipboardOperation): Promise<void>;
    announce(message: string): void;
}
export declare function registerCanvasServices(controller: ViewerController, services: CanvasServices): () => void;
/** Follow the canvas mounted on a controller: called now, and whenever one mounts or unmounts. */
export declare function watchCanvasServices(controller: ViewerController, watcher: (services: CanvasServices | undefined) => void): () => void;
/** The services of the canvas mounted on this controller, if any. */
export declare function canvasServices(controller: ViewerController): CanvasServices | undefined;
