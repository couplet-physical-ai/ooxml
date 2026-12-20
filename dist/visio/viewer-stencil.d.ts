import type { ViewerController } from './controller.js';
/**
 * Shapes window interaction: drag a master onto the page to drop it there, or activate it to add
 * it at the page centre. Either way the page gets an instance of a master, as in Visio: a master
 * of a built-in stencil is first copied into the drawing's own Document Stencil, and a master
 * that is already there is instanced directly. The window follows the open drawing: its Document
 * Stencil and the stencils it docks.
 */
export declare function wireStencil(pane: HTMLElement, viewport: HTMLElement, controller: ViewerController, announce: (message: string) => void): () => void;
/**
 * The Shapes window without a fixed page: `attach` makes a canvas the one masters are dropped on
 * (and placed by), so a pane mounted on its own can follow whichever canvas is mounted.
 */
export declare function wireStencilPane(pane: HTMLElement, controller: ViewerController, announce: (message: string) => void): {
    attach(viewport: HTMLElement): () => void;
    dispose(): void;
};
