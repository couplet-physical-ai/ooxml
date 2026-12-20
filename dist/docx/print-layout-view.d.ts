import type { DocumentModel } from 'ooxml-core/docx';
import { type ReviewDisplayMode } from 'ooxml-core/docx';
import { type LayoutResult, type LayoutReviewOptions } from 'ooxml-core/docx/layout';
import { type PictureUrl } from './print-layout.js';
type PrintDrawing = {
    blockId: string;
    kind: 'float';
    index: number;
} | {
    blockId: string;
    kind: 'inline';
    offset: number;
};
/** Paginated document projection, with native editing supplied by the ProseMirror input bridge. */
export interface PrintLayoutController {
    /** Mount this in the DOM alongside the continuous editing surface. */
    element: HTMLElement;
    setActive(active: boolean): void;
    resolveClick(target: Element, clientX: number): {
        blockId: string;
        offset: number;
    } | null;
    scheduleRelayout(model: DocumentModel): void;
    /** Clears the previous document and any pending layouts before a document swap. */
    reset(): void;
    /** Lays out now, dropping a pending debounced layout. */
    relayoutNow(model: DocumentModel): void;
    /** Measures again from scratch, as when a web font arrives (also after its stylesheet left). */
    remeasure(): void;
    /** Recomputes which page is most visible; call on the scroll container's `scroll` event. */
    refreshCurrentPage(force?: boolean): void;
    pageStatus(): {
        current: number;
        total: number;
    } | null;
    /** The laid-out page sheets currently in the DOM, in order. */
    pageElements(): HTMLElement[];
    pageSnapshot(index: number): HTMLElement | undefined;
    ensureBlock(id: string, offset: number): void;
    revealDrawing(drawing: PrintDrawing): void;
    /** Increments on every layout pass so dependants (the page navigator) know when to rebuild. */
    layoutVersion(): number;
    /** Scrolls the given 1-based page to the top of the scroll container. */
    scrollToPage(page: number): void;
    /** Approximations collected by the last layout pass (see `LayoutResult.approximations`). */
    approximations(): string[];
    /** Starts following print and font events; fonts that arrived while away are measured afresh. */
    connect(): void;
    /** Stops following them and drops any pending layout, so nothing global holds the editor. */
    disconnect(): void;
    /** Lays out immediately (no debounce) and opens the browser print dialog for the paginated render. */
    print(model: DocumentModel, note: (message: string) => void): void;
    /**
     * Holds layout while an in-page header, footer or note editor is open (a relayout would replace
     * the page it lives in); releasing lays out the latest model. `page` (a zero-based index) stays
     * mounted while held, so scrolling a long document does not tear the open editor down.
     */
    holdLayout(held: boolean, page?: number): void;
}
export declare function createPrintLayoutController(scrollContainer: HTMLElement, onRequestCursor: (blockId: string, offset: number) => void, pictureUrl?: PictureUrl, onLayout?: () => void, getReviewMode?: () => ReviewDisplayMode, isEditing?: () => boolean, getFieldOptions?: () => Pick<LayoutReviewOptions, 'fieldCodes' | 'pageReferenceLanguage'>): PrintLayoutController;
/** `@page`-sized print path: prints the current Print Layout render as-is. */
export declare function printLayoutResult(result: LayoutResult | null, note: (message: string) => void): void;
export {};
