import { type DocumentModel, type HeaderFooterContent, type ReviewDisplayMode } from 'ooxml-core/docx';
import { type LayoutPageBox, type LayoutReviewOptions, type TextMeasurer } from 'ooxml-core/docx/layout';
import { type PictureUrl } from './print-layout.js';
import { type WatermarkPage } from './print-picture-watermark.js';
export { pageNumbers, headerFooterForPage, fieldDisplayText } from 'ooxml-core/docx/layout';
export declare function headerFooterElement(kind: 'header' | 'footer'): HTMLElement;
/**
 * The header's watermark as a layer behind the page text, or null: text centred and rotated as
 * Word sets it, or a picture centred on the margins.
 */
export declare function watermarkElement(content: HeaderFooterContent, page: WatermarkPage, reviewDisplayMode?: ReviewDisplayMode, pictureUrl?: PictureUrl): HTMLElement | null;
/** Creates a decorator for both eagerly rendered and virtualized pages. */
export declare function createPageDecorator(model: DocumentModel, pages: LayoutPageBox[], now: Date, pictureUrl: PictureUrl | undefined, reviewDisplayMode: ReviewDisplayMode, measurer: TextMeasurer, englishHyphenation?: LayoutReviewOptions['englishHyphenation']): (sheet: HTMLElement, index: number) => void;
export declare function decoratePages(model: DocumentModel, pages: LayoutPageBox[], sheets: HTMLElement[], now?: Date, pictureUrl?: PictureUrl, reviewDisplayMode?: ReviewDisplayMode): void;
