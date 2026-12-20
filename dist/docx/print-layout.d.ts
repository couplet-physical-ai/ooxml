import { type DocumentModel, type PageBorders } from 'ooxml-core/docx';
import { type LayoutBlockBox, type LayoutResult, type TextMeasurer } from 'ooxml-core/docx/layout';
import { type PrintLineNumbering } from './print-line-numbers.js';
import { pictureElement, type PictureUrl } from './print-picture.js';
import { type RevisedAnchors } from './print-revision-marks.js';
export type { PictureUrl } from './print-picture.js';
export type { PrintLineNumbering } from './print-line-numbers.js';
export interface PrintLayoutHandle {
    /** The scrollable element holding one sheet per page; mount this in the DOM. */
    element: HTMLElement;
    pageCount: number;
    update(result: LayoutResult, options: PrintLayoutOptions): void;
    dispose(): void;
    showPages(center: number, pinned?: number | readonly (number | undefined)[]): void;
    renderAll(): void;
    pageSnapshot(index: number): HTMLElement | undefined;
    /**
     * Best-effort click-to-cursor mapping: given the line element under a
     * click and its horizontal offset, measures the displayed text fragments
     * and maps to a source boundary. Falls back to proportional mapping for
     * older layout results. The editing bridge uses these source boundaries to
     * move the existing ProseMirror selection.
     */
    resolveClick(target: Element, clientX: number): {
        blockId: string;
        offset: number;
    } | null;
}
/** Renders a header/footer using the same line, paragraph and table painter as the body. */
export declare function renderStoryBlocks(blocks: readonly LayoutBlockBox[], media: PrintMedia, widthPx: number, originXPx?: number): HTMLElement[];
export interface PrintLayoutOptions {
    virtual?: boolean;
    onPageRender?: (sheet: HTMLElement, index: number) => void;
    /** Line numbering by section index; sections without an entry print no numbers. */
    lineNumbers?: ReadonlyArray<PrintLineNumbering | undefined>;
    /** Page borders by section index; drawn on each page they apply to. */
    pageBorders?: ReadonlyArray<PageBorders | undefined>;
    /** Paragraphs with effective `w:suppressLineNumbers`; omitted from the counter. */
    suppressedLineNumberParagraphs?: ReadonlySet<string>;
    /** The laid-out document, whose styles the paragraphs of shapes' text boxes are drawn with. */
    model?: DocumentModel;
    /** The measurer the layout used, so each fragment is drawn on the baseline it measured. */
    measurer?: TextMeasurer;
    /** Joined paragraphs whose displayed offsets are different from the source document. */
    readOnlyParagraphs?: ReadonlySet<string>;
    /** Skip initial `show(0)` when the caller immediately positions the visible page window. */
    deferInitialShow?: boolean;
    /** Page decorations are unchanged when an undecorated page box is reused. */
    reusePlainPages?: boolean;
}
/** What pictures and text on a page are drawn with. */
export interface PrintMedia {
    pictureUrl: PictureUrl | undefined;
    model: DocumentModel | undefined;
    measurer?: TextMeasurer | undefined;
    readOnlyParagraphs?: ReadonlySet<string> | undefined;
    /** The anchors of the page's revised floating drawings, whose lines get a change bar. */
    revisedAnchors?: RevisedAnchors | undefined;
}
/** A picture, chart or shape on a page, a text box's lines drawn as the engine laid them out. */
export declare function printPicture(object: Parameters<typeof pictureElement>[0], media: PrintMedia, 
/** Where the picture's left edge is on the page. */
originXPx?: number, 
/** Where the picture's top edge is on the page. */
originYPx?: number): HTMLElement;
/** Pure, framework-neutral renderer: turns a `LayoutResult` into a DOM tree of page sheets. */
export declare function renderPrintLayout(result: LayoutResult, pictureUrl?: PictureUrl, options?: PrintLayoutOptions): PrintLayoutHandle;
