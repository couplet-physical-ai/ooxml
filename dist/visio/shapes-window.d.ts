import type { ShapesDocument } from './shapes-document.js';
import type { ViewerController } from './controller.js';
export declare function bindShapesController(pane: HTMLElement, controller?: ViewerController): void;
/**
 * Show a drawing in a Shapes window: its Document Stencil, the stencils it docks, and its masters
 * in Search shapes. Cheap to call again for the same drawing. `opened` is false when the same
 * drawing was only edited, so the stencils the user unfolded stay as they are.
 */
export declare function setShapesDocument(pane: HTMLElement, next: ShapesDocument, opened?: boolean): void;
export declare function setShapesLocale(pane: HTMLElement, locale: string): void;
export { BASIC_SHAPES, findMaster, masterCreation, type Master, type MasterCreation, } from './stencil-catalog.js';
/** Drag payload type for a stencil master; the value is the master id. */
export declare const MASTER_MIME = "application/x-visio-viewer-master";
/**
 * Visio's Shapes window: the Search shapes box, More Shapes and Quick Shapes rows and the open
 * stencils (`shapes-sections.ts`). Masters are dragged onto the page; Enter adds one at the
 * page centre.
 */
export declare function createShapesWindow(doc: Document): HTMLElement;
/** Visio's minimised Shapes window: a narrow strip that reopens the window. */
export declare function createShapesStrip(doc: Document): HTMLButtonElement;
export declare function setShapesStripLocale(strip: HTMLButtonElement, locale: string): void;
