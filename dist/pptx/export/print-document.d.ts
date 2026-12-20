/**
 * Pure print helpers shared by every binding's print path: settings validation,
 * slide-range / colour-filter resolution, page-count estimation, HTML markup
 * builders, escaping, and the full print-document assembler.
 *
 * No DOM side effects and no `window.print()`: everything is deterministic and
 * the binding writes the returned HTML string into a print window. The handout
 * grid geometry lives in `handout-layout`; this module reuses it. Handout
 * master "chrome" (background/header/footer/date/page-number/positioned slide
 * rects) is resolved by `handout-master-chrome.ts` and painted by
 * `handout-chrome-html.ts`; escaping helpers live in `html-escape.ts` (both
 * split out to keep this file under this repo's per-file LOC guideline and to
 * avoid a circular import between the two).
 */
import type { PptxHandoutMaster, PptxSlide } from 'ooxml-core/pptx';
import type { HandoutSlidesPerPage } from './handout-layout.js';
/** What to print. */
export type PrintWhat = 'slides' | 'handouts' | 'notes' | 'outline';
/** Page orientation for the printed output. */
export type PrintOrientation = 'portrait' | 'landscape';
/** Colour mode for the printed output. */
export type PrintColorMode = 'color' | 'grayscale' | 'blackAndWhite';
/** Slide range mode. */
export type PrintSlideRange = 'all' | 'current' | 'custom';
/** Resolved print settings emitted on confirm. */
export interface PrintSettings {
    printWhat: PrintWhat;
    orientation: PrintOrientation;
    colorMode: PrintColorMode;
    frameSlides: boolean;
    slidesPerPage: HandoutSlidesPerPage;
    slideRange: PrintSlideRange;
    customRangeFrom: number;
    customRangeTo: number;
    /**
     * PowerPoint's Print > "Scale to Fit Paper". `true` (the default, and the
     * only behavior this printed output ever had before this field existed)
     * shrinks/grows each slide image to fill its page/cell while preserving
     * aspect ratio. `false` prints at the slide's native pixel size instead,
     * which may overflow or under-fill the page, exactly like PowerPoint with
     * the option off. Optional so existing `Partial<PrintSettings>` literals
     * across every binding keep compiling; `validatePrintSettings` defaults it
     * to `true`.
     */
    scaleToFit?: boolean;
}
/** Default print settings used when the dialog opens. */
export declare const DEFAULT_PRINT_SETTINGS: PrintSettings;
/**
 * Coerce an arbitrary number to a supported {@link HandoutSlidesPerPage}.
 * Falls back to 6 (the PowerPoint default) when the value is unsupported.
 */
export declare function normalizeSlidesPerPage(value: number | undefined): HandoutSlidesPerPage;
/**
 * Validate and clamp partial print settings into a fully-resolved
 * {@link PrintSettings}. Custom-range bounds are clamped to `[1, slideCount]`
 * (with `from <= to`), and `notes`/`outline`/`handouts` force portrait
 * orientation.
 *
 * @param partial    - Caller-provided settings (any subset).
 * @param slideCount - Total number of slides in the presentation.
 */
export declare function validatePrintSettings(partial: Partial<PrintSettings>, slideCount: number): PrintSettings;
/**
 * The orientation actually used for a given print mode. Only full-page
 * `slides` honour the user-chosen orientation; everything else is portrait.
 */
export declare function effectiveOrientation(printWhat: PrintWhat, orientation: PrintOrientation): PrintOrientation;
/**
 * Compute the zero-based slide indices to print from a slide-range setting.
 * Custom ranges use 1-based, inclusive `from`/`to` and are clamped to bounds.
 */
export declare function computeSlideIndices(slideRange: PrintSlideRange, activeSlideIndex: number, slideCount: number, customRangeFrom: number, customRangeTo: number): number[];
/**
 * Filter hidden slides out of a resolved index list, unless `includeHidden` is
 * set. Mirrors PowerPoint: slides marked "hidden" (skipped during normal
 * presentation) are excluded from print output by default too (Options >
 * Advanced > "Print hidden slides" turns that off).
 *
 * A post-filter over {@link computeSlideIndices}'s output rather than a new
 * parameter on that function: `computeSlideIndices` is called from every
 * binding's print path already and only ever received a `slideCount`, so
 * threading the slides array (or a hidden-flags array) through its signature
 * would be a breaking change to a widely-called function for one option.
 */
export declare function filterHiddenSlideIndices(indices: number[], slides: readonly PptxSlide[], includeHidden: boolean): number[];
/**
 * Number of slides selected by the given range. Custom ranges use 1-based,
 * inclusive `from`/`to` clamped to `[1, slideCount]`; an inverted range
 * collapses to a single slide.
 */
export declare function computeSlideCount(slideRange: PrintSlideRange, slideCount: number, customRangeFrom: number, customRangeTo: number): number;
/** CSS `filter:` declaration for the chosen colour mode (empty for full colour). */
export declare function computeColorFilter(colorMode: PrintColorMode): string;
/** Number of pages needed for `slideCount` slides at `slidesPerPage`. */
export declare function computePrintPageCount(slideCount: number, slidesPerPage: HandoutSlidesPerPage): number;
/**
 * Estimate the printed page count for the full settings object: slides and
 * notes are one page each; outline is a single page; handouts paginate.
 */
export declare function estimatePageCount(printWhat: PrintWhat, slideCount: number, slidesPerPage: HandoutSlidesPerPage): number;
/**
 * Best-effort slide title: the first slide-owned element carrying non-empty
 * `text`, falling back to `Slide N` (1-based). Layout and master elements
 * merged into the slide (`buildSaveSlides`) come first and are skipped: a
 * logo caption or footer on the master is not the slide's title.
 */
export declare function slideTitle(slide: PptxSlide | undefined, index: number): string;
/** Build the outline body markup (`<h2>` title + optional `<p>` notes per slide). */
export declare function buildOutlineHtml(slideIndices: readonly number[], slides: readonly PptxSlide[]): string;
/** Build the body markup for full-page slide printing (one `<section>` each). */
export declare function buildSlidesHtml(slideImages: string[], slideIndices: number[]): string;
/** Build the body markup for notes-page printing (slide thumbnail + notes). */
export declare function buildNotesHtml(slideImages: string[], slideIndices: number[], slides: readonly PptxSlide[]): string;
/**
 * Build the body markup for handout printing. The grid is derived from
 * `slidesPerPage`; the 3-per-page layout adds ruled note lines on the right.
 *
 * `handoutMaster`, when supplied, paints its background, header/footer/date/
 * page-number placeholders (per `handoutMasterChrome`), and, when it defines
 * positioned slide-image placeholders, sizes the slide cells from them
 * instead of the app-computed grid (skipped for the 3-per-page layout, whose
 * note-line column has no equivalent in placeholder geometry). Omitting it
 * (existing callers) renders byte-identical output to before this parameter
 * existed.
 */
export declare function buildHandoutsHtml(slideImages: string[], slideIndices: number[], slidesPerPage: HandoutSlidesPerPage, handoutMaster?: PptxHandoutMaster): string;
/** Options for {@link buildPrintHtmlDocument}. */
export interface PrintHtmlDocumentOptions {
    title: string;
    bodyHtml: string;
    orientation: PrintOrientation;
    colorFilter: string;
    frameSlides: boolean;
    /**
     * PowerPoint's Print > "Scale to Fit Paper". Defaults to `true` (shrink/grow
     * each slide image to fill its page/cell, the only behavior this printed
     * output ever had before this option existed). `false` prints images at
     * their native size instead, which may overflow (clipped by the cell's
     * `overflow: hidden`) or under-fill the page/cell.
     */
    scaleToFit?: boolean;
}
/**
 * Assemble the complete printable HTML document string (doctype + head with
 * print CSS + body). Pure: the caller writes it into a print window.
 */
export declare function buildPrintHtmlDocument(options: PrintHtmlDocumentOptions): string;
//# sourceMappingURL=print-document.d.ts.map