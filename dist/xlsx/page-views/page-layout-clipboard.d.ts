import { type CellRange, type GridMetrics, type PageViewLayout, type PageViewRect } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The part of `range` on each page, as one rectangle per page (pages split a range). */
export declare function pageRects(layout: PageViewLayout, metrics: GridMetrics, range: CellRange): PageViewRect[];
export interface PageLayoutClipboard {
    /** The grid's clipboard marquee on the active sheet, when one is shown. */
    marquee(): {
        range: CellRange;
    } | undefined;
    /** Finds the grid's clipboard (it may be mounted again) and routes the root's events to it. */
    bind(): void;
    /**
     * Escape ends the marquee; Ctrl+C and Ctrl+X copy and cut at the key press (a focused div that
     * holds no text selection does not always fire a native copy, in WebKit and Firefox).
     * Returns whether the key was handled.
     */
    handleKey(event: KeyboardEvent): boolean;
    destroy(): void;
}
export declare function createPageLayoutClipboard(options: {
    ctx: EditorContext;
    root: HTMLElement;
    /** True while a cell or header editor inside the root owns the keyboard and clipboard. */
    busy: () => boolean;
    /** Repaints the selection layer (the marquee changed). */
    repaint: () => void;
}): PageLayoutClipboard;
