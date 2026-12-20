import { type ShapesDocument } from './shapes-document.js';
import type { ViewerController } from './controller.js';
export { SHAPES_STORAGE_KEY, currentQuickShapes } from './shapes-storage.js';
/** The Stencils view of one Shapes window. */
export interface StencilsView {
    /** The More Shapes and master menus; the caller puts them on the pane. */
    menus: HTMLElement[];
    refreshLocale(): void;
    /**
     * Show a drawing's document stencil and the stencils it docks; a no-op for the same content.
     * `opened` is false after an edit of the drawing that is showing: folded and unfolded stencils
     * stay as the user has them, and a Document Stencil that appears then starts folded.
     */
    setDocument(next: ShapesDocument, opened?: boolean): void;
}
/**
 * The Stencils view below the view tabs: More Shapes (a menu of the built-in stencils), Quick
 * Shapes (favourites across the open stencils) and one collapsible section per open stencil.
 * A drawing's own masters come first as its Document Stencil, then the stencils the drawing docks,
 * then Basic Shapes and the stencils the user opened. The first of the drawing's stencils is the
 * one showing, as in Visio; the others start folded. Opened stencils and Quick Shapes persist per
 * viewer in localStorage; what a drawing docks is not persisted.
 */
export declare function buildStencilsView(doc: Document, panel: HTMLElement, pane: HTMLElement, controller: () => ViewerController | undefined): StencilsView;
