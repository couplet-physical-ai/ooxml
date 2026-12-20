import type { EditorCore } from './editor-core.js';
import { type DocumentView } from './document-views.js';
/** Print Layout's current page and page count, or null outside Print Layout (no pages). */
export declare function wordPageStatus(core: EditorCore): {
    current: number;
    total: number;
} | null;
/** Scrolls Print Layout to `target` (clamped to the pages); false outside Print Layout. */
export declare function goToWordPage(core: EditorCore, target: number): boolean;
/** The zoom in percent. */
export declare function wordZoom(core: EditorCore): number;
/** Zooms to `percent`, clamped to the status bar's range; false for a value that is not a number. */
export declare function setWordZoom(core: EditorCore, percent: number): boolean;
/** One zoom step (10 percentage points) in or out. */
export declare function stepWordZoom(core: EditorCore, direction: 1 | -1): boolean;
/**
 * Page navigation state for custom controls. Pages exist only in Print Layout; in Draft the
 * document is one continuous page and `pagesAvailable` is false.
 */
export declare function wordNavigationProps(core: EditorCore): {
    labels: Record<string, string>;
    viewMode: "draft" | "focus" | "outline" | "print" | "read" | "web";
    /** False in Draft, where there are no pages to move between. */
    pagesAvailable: boolean;
    page: number;
    pageCount: number;
    pageText: string;
    canGoPrevious: boolean;
    canGoNext: boolean;
    onGoToPage: (target: number) => boolean;
    onPreviousPage: () => boolean;
    onNextPage: () => boolean;
    onViewModeChange: (mode: DocumentView) => boolean;
};
export type WordNavigationProps = ReturnType<typeof wordNavigationProps>;
/** Word count and zoom state for custom status controls. */
export declare function wordStatusProps(core: EditorCore): {
    labels: Record<string, string>;
    words: number;
    wordText: string;
    zoom: number;
    minZoom: number;
    maxZoom: number;
    onZoomChange: (percent: number) => boolean;
    onZoomIn: () => boolean;
    onZoomOut: () => boolean;
};
export type WordStatusProps = ReturnType<typeof wordStatusProps>;
