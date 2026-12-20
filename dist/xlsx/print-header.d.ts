import { type PrintLayout, type Workbook } from 'ooxml-core/xlsx';
export interface PrintHeaderOptions {
    date?: Date;
    locale?: string;
    fileName?: string;
}
export declare function printPageHeaders(workbook: Workbook, sheetIndex: number, layout: PrintLayout, page: number, title: string, options: PrintHeaderOptions): string;
