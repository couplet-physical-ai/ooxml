/**
 * Pure handout-master "chrome" descriptor: resolves the handout master's
 * background, header/footer/date/page-number placeholder text, and (when the
 * master defines them) the slide-image placeholder rects, into a
 * framework-neutral shape every binding's print path can paint.
 *
 * PowerPoint's Print > Handouts output is not a bare N-per-page grid: it
 * honours the handout master's background, prints its header/footer/date/
 * page-number placeholders wherever the master's `<p:hf>` flags leave them
 * enabled, and (rare, but legal OOXML) can size the slide cells from the
 * master's own placeholder geometry instead of an app-computed grid. This
 * module resolves all of that; `print-document.ts`'s `buildHandoutsHtml`
 * paints the result into the printed page.
 *
 * Geometry convention: every rect is expressed as page-fraction coordinates
 * (`0..1`), matching `master-page-layout.ts`'s `NOTES_MASTER_PLACEHOLDER_RECTS`
 * / `computeHandoutSlotLayout` and the handout/notes master canvas editors
 * that already draw the same four corner boxes for editing. Reusing those
 * fractions keeps the printed chrome consistent with what the master view
 * shows while editing.
 */
import type { PptxHandoutMaster } from 'ooxml-core/pptx';
import type { MasterPageRect } from '../render/master-page-layout.js';
/** A resolved, positioned chrome box (header/footer/date/page-number text). */
export interface HandoutChromeBox {
    /** Resolved plain text (field placeholders already substituted). */
    text: string;
    /** Page-fraction rect (`0..1`). */
    rect: MasterPageRect;
}
/** Resolved background paint for the handout master. */
export interface HandoutChromeBackground {
    color?: string;
    imageDataUrl?: string;
}
/** Per-page inputs the chrome resolution needs. */
export interface HandoutMasterChromeOptions {
    /** Zero-based index of this handout page within the print job. */
    pageIndex: number;
    /** Total handout page count in the print job. */
    pageCount: number;
    /** Wall-clock time stamped onto an auto (`datetime`) date field. Defaults to `new Date()`. */
    printedAt?: Date;
    /** BCP-47 locale for formatting the auto date. Defaults to `en-US`. */
    locale?: string;
}
/** Framework-neutral handout master chrome for a single printed page. */
export interface HandoutMasterChrome {
    background?: HandoutChromeBackground;
    header?: HandoutChromeBox;
    footer?: HandoutChromeBox;
    date?: HandoutChromeBox;
    pageNumber?: HandoutChromeBox;
    /**
     * Slide-cell rects (page fractions), only when the master's own shape tree
     * defines fully-positioned slide-image placeholders. `undefined` when it
     * does not, so the caller keeps computing its own app grid
     * (`computeHandoutSlotLayout`).
     */
    slideRects?: MasterPageRect[];
}
/**
 * Resolve the handout master's chrome for a single printed page: background,
 * header/footer/date/page-number boxes, and slide-cell rects.
 *
 * A part is only emitted when BOTH the master's `<p:hf>` flag for it is not
 * `false` (spec default is "shown") AND its placeholder shape actually
 * exists in `handoutMaster.elements` (a deck can flip the flag on with no
 * placeholder shape to draw, in which case there is nothing to print).
 */
export declare function handoutMasterChrome(handoutMaster: PptxHandoutMaster | undefined, options: HandoutMasterChromeOptions): HandoutMasterChrome;
//# sourceMappingURL=handout-master-chrome.d.ts.map