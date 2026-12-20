/**
 * Pure handout layout calculations, shared by every binding's print path.
 *
 * Handles distributing slides across pages, computing grid dimensions, and
 * positioning cells within A4 page space. No DOM/framework dependency: callers
 * render the resulting rectangles however their view layer prefers.
 */
/** Supported slides-per-page values. */
export type HandoutSlidesPerPage = 1 | 2 | 3 | 4 | 6 | 9;
/** Grid dimensions for a handout layout. */
export interface HandoutGrid {
    rows: number;
    columns: number;
}
/** A4 page dimensions in mm. */
export interface PageDimensions {
    width: number;
    height: number;
    marginTop: number;
    marginRight: number;
    marginBottom: number;
    marginLeft: number;
}
/** Computed cell position within a handout page. */
export interface HandoutCellPosition {
    /** Zero-based index of the slide in the source array (or -1 for empty). */
    slideIndex: number;
    /** Row in the grid (0-based). */
    row: number;
    /** Column in the grid (0-based). */
    col: number;
    /** X offset in mm from the printable area left edge. */
    x: number;
    /** Y offset in mm from the printable area top edge. */
    y: number;
    /** Width of the cell in mm. */
    width: number;
    /** Height of the cell in mm. */
    height: number;
}
/** A single page of a handout layout. */
export interface HandoutPage {
    pageIndex: number;
    cells: HandoutCellPosition[];
    /** Whether this layout includes note lines (3-per-page). */
    hasNoteLines: boolean;
}
/** Page orientation for handout/notes layouts. */
export type HandoutOrientation = 'portrait' | 'landscape';
/** Standard A4 portrait dimensions in mm. */
export declare const A4_PORTRAIT: PageDimensions;
/** Standard A4 landscape dimensions in mm. */
export declare const A4_LANDSCAPE: PageDimensions;
/** Available slides-per-page choices. */
export declare const HANDOUT_OPTIONS: HandoutSlidesPerPage[];
/** Type guard: is the given number one of the supported slides-per-page values? */
export declare function isHandoutSlidesPerPage(value: number): value is HandoutSlidesPerPage;
/** Return grid dimensions for the given slides-per-page value. */
export declare function getHandoutGrid(slidesPerPage: number): HandoutGrid;
/** Calculate the number of pages needed for the given slide count and layout. */
export declare function computePageCount(slideCount: number, slidesPerPage: HandoutSlidesPerPage): number;
/**
 * Compute the cell positions for a single handout page.
 *
 * For 3-per-page layout, slides are placed in a left column with note lines on
 * the right.
 */
export declare function computePageCells(pageIndex: number, slidesPerPage: HandoutSlidesPerPage, totalSlides: number, startSlideIndex: number, page?: PageDimensions): HandoutPage;
/**
 * Compute the complete handout layout: all pages with positioned cells.
 *
 * @param slideIndices Array of slide indices to include in the handout.
 * @param slidesPerPage Number of slides per page.
 * @param orientation Page orientation.
 */
export declare function computeHandoutLayout(slideIndices: number[], slidesPerPage: HandoutSlidesPerPage, orientation?: HandoutOrientation): HandoutPage[];
/** Get the printable area dimensions for the given orientation. */
export declare function getPrintableArea(orientation?: HandoutOrientation): {
    width: number;
    height: number;
};
/**
 * Number of horizontal ruled lines to draw in the 3-per-page handout layout.
 */
export declare function generateNoteLineCount(): number;
//# sourceMappingURL=handout-layout.d.ts.map