import { type Workbook } from 'ooxml-core/xlsx';
/** Indices of the sheets that get a tab. */
export declare const visibleSheetIndices: (workbook: Workbook) => number[];
export interface TabRenderOptions {
    workbook: Workbook;
    active: number;
    /** Sheet index of the tab that takes part in the tab order (roving tabindex). */
    focusable: number;
}
/** Replaces the strip's tabs; the insertion marker and rename input are re-added by callers. */
export declare function renderTabs(doc: Document, strip: HTMLElement, options: TabRenderOptions): void;
/** The tab element of a sheet. */
export declare const tabFor: (strip: HTMLElement, sheet: number) => HTMLElement | null;
/** Sheet index of a tab element (or of the tab containing a node). */
export declare function sheetOf(node: EventTarget | null): number | undefined;
