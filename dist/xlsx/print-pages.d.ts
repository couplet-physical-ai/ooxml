import { type PrintPage, type Workbook } from 'ooxml-core/xlsx';
import { type PrintHeaderOptions } from './print-header.js';
export interface PageTableOptions {
    headings?: boolean;
    gridLines?: boolean;
    printErrors?: boolean;
}
/** The cells of one page as an HTML table (shared by printing and Page Layout view). */
export declare function pageTable(workbook: Workbook, sheetIndex: number, page: Pick<PrintPage, 'rows' | 'columns' | 'width'>, options?: PageTableOptions): string;
/** Browser preview and printing use the exact same core page plan. */
export declare function buildPrintHtml(workbook: Workbook, sheetIndex: number, title: string, options?: PrintHeaderOptions): string;
