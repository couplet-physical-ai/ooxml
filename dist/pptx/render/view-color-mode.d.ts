import { computeColorFilter } from '../export/print-document.js';
import type { PrintColorMode } from '../export/print-document.js';
/**
 * View > Color/Grayscale: how the editing canvas (and the thumbnails) are shown. A viewer
 * preference on the viewer root, like View Gridlines: never written to the deck, no undo step, and
 * the filter is the same one the print dialog applies ({@link computeColorFilter}). Exports and the
 * slide show render their own tree, or are excluded by `data-pptx-presenting`.
 *
 * @module render/view-color-mode
 */
/** Root attribute the editor stylesheet reads; absent while the view is in colour. */
export declare const VIEW_COLOR_MODE_ATTRIBUTE = "data-pptx-color-view";
/**
 * On the element around the slide of the editing canvas, in every binding; never while that stage
 * runs the slide show. The filter sits here, not on the slide: some viewers export the live slide,
 * and its own filter would colour the picture (and turn a PDF page into one).
 */
export declare const SLIDE_FRAME_ATTRIBUTE = "data-pptx-slide-frame";
export type ViewColorMode = PrintColorMode;
export declare const VIEW_COLOR_MODES: readonly ViewColorMode[];
/** The `filter:` declaration for a view mode (the print filter; empty for colour). */
export declare const viewColorFilter: typeof computeColorFilter;
/** The element of a viewer that holds the preference: the nearest ancestor of `from` with a canvas. */
export declare function findViewColorRoot(from: Element): Element | null;
export declare function getViewColorMode(root: Element | null): ViewColorMode;
export declare function setViewColorMode(root: Element, mode: ViewColorMode): void;
//# sourceMappingURL=view-color-mode.d.ts.map