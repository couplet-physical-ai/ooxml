/**
 * Pure notes-page layout calculations  -  shared by every binding's print path.
 *
 * Each notes page displays one slide thumbnail in the top half and the slide's
 * speaker notes in the bottom half. All geometry is in A4 portrait mm; no
 * DOM/framework dependency.
 */
import type { PageDimensions } from './handout-layout.js';
/** Dimensions for the slide thumbnail area on a notes page. */
export interface NotesPageSlideArea {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** Dimensions for the notes text area on a notes page. */
export interface NotesPageTextArea {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** Layout data for a single notes page. */
export interface NotesPageData {
    pageIndex: number;
    slideIndex: number;
    slideArea: NotesPageSlideArea;
    textArea: NotesPageTextArea;
}
/**
 * Compute the layout for a single notes page.
 *
 * The slide thumbnail is centred horizontally in the top area, maintaining a
 * 16:9 aspect ratio. The notes text fills the bottom.
 */
export declare function computeNotesPageLayout(pageIndex: number, slideIndex: number, page?: PageDimensions): NotesPageData;
/**
 * Compute layouts for all notes pages from the given slide indices.
 * Each slide gets its own page (1 slide per page).
 */
export declare function computeAllNotesPages(slideIndices: number[]): NotesPageData[];
/** Get the printable area dimensions for the notes page (always portrait A4). */
export declare function getNotesPrintableArea(): {
    width: number;
    height: number;
};
//# sourceMappingURL=notes-page-layout.d.ts.map