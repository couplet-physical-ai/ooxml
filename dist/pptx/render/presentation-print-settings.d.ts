/**
 * Helpers for editing a presentation's default print/handout settings through
 * the typed `printProperties` (`p:prnPr`) surface.
 *
 * These replace the removed flat `PptxPresentationProperties.printSlidesPerPage`
 * / `.printFrameSlides` aliases: every binding's "Presentation Settings"
 * inspector reads and patches `printProperties` via these pure helpers so the
 * mapping between a handout slides-per-page count and the `printWhat`
 * enumeration lives in exactly one place.
 */
import type { PptxPresentationPrintProperties } from 'ooxml-core/pptx';
/**
 * Read the slides-per-page a handout `printWhat` encodes. Returns `1` when the
 * print target is not a handout layout (e.g. `slides`, `notes`, `outline`).
 */
export declare function printPropertiesSlidesPerPage(printProperties?: PptxPresentationPrintProperties | null): number;
/** Read the frame-slides flag from typed print properties. */
export declare function printPropertiesFrameSlides(printProperties?: PptxPresentationPrintProperties | null): boolean;
/**
 * Return a new print-properties object with `frameSlides` set, preserving every
 * other field.
 */
export declare function withFrameSlides(printProperties: PptxPresentationPrintProperties | null | undefined, value: boolean): PptxPresentationPrintProperties;
/**
 * Return a new print-properties object whose `printWhat` encodes the requested
 * slides-per-page as a handout layout (clamped to a supported count).
 */
export declare function withSlidesPerPage(printProperties: PptxPresentationPrintProperties | null | undefined, value: number): PptxPresentationPrintProperties;
//# sourceMappingURL=presentation-print-settings.d.ts.map