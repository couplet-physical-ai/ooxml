import type { RibbonAction } from './ribbon-action.js';
export interface GalleryHandlers {
    choose(action: RibbonAction): void;
    /** Escape closed the gallery without a choice; true when it placed focus itself. */
    dismissed?(): boolean;
}
/**
 * Opens gallery `kind` (`builtIn`, `symbols` or a structure group) under `anchor`. An anchor on
 * the Insert tab (`data-equation-gallery="insert-builtIn"`) also offers the LaTeX dialog.
 */
export declare function openEquationGallery(anchor: HTMLElement, kind: string, handlers: GalleryHandlers): void;
