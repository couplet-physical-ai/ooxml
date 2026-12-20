import type { ViewerController } from './controller.js';
import type { ViewerZoomGesture } from './viewer-zoom-gesture.js';
interface Controls {
    viewport: HTMLDivElement;
    zoomSlider: HTMLElement & {
        value: number;
    };
    /** The slider and the + and - keys preview through the canvas's interactive zoom. */
    zoom: ViewerZoomGesture;
}
/** Page inches an arrow key nudges the selection: the editor's 1/16-inch drawing snap. */
export declare const NUDGE_STEP: number;
/** Own every DOM listener and abort them together when the surface is disposed. */
export declare function wireViewerInputs(controls: Controls, controller: ViewerController, fit: (mode: 'page' | 'width') => void, announce?: (message: string) => void, 
/** Typing a character with one shape selected starts editing its text; true when it did. */
typeText?: (character: string) => boolean): () => void;
export {};
