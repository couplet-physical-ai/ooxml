import { type Master } from './stencil-catalog.js';
/** Per-viewer Shapes window preferences: opened stencils and each stencil's Quick Shapes. */
export declare const SHAPES_STORAGE_KEY = "ooxml-ui.visio.shapes";
export interface SavedShapes {
    open: string[];
    quick: Record<string, string[]>;
}
export declare function loadShapes(doc: Document): SavedShapes;
export declare function saveShapes(doc: Document, saved: SavedShapes): void;
/**
 * The Quick Shapes of the current stencil, for the AutoConnect mini toolbar: the stencil the user
 * opened last, else the first one the drawing docks (`docked`), else Basic Shapes. Reads the
 * saved preferences, so it follows the Shapes window.
 */
export declare function currentQuickShapes(doc: Document, docked?: readonly string[], limit?: number): Master[];
