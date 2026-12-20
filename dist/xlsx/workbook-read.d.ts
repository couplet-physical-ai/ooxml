import { type Workbook, type XlsxLoadLimits } from 'ooxml-core/xlsx';
import type { CsvImportOptions } from 'ooxml-core/xlsx/load';
export interface WorkbookReadOptions {
    fileName?: string;
    password?: string;
    limits?: XlsxLoadLimits;
    csv?: CsvImportOptions;
}
/** Whether `bytes` start as a zip archive (an OPC package). */
export declare const isZipPackage: (bytes: Uint8Array) => boolean;
/** The options of `loadWorkbook` (and the open worker's request) that `options` sets. */
export declare const loadOptions: (options: WorkbookReadOptions) => {
    fileName?: string;
    password?: string;
    limits?: XlsxLoadLimits;
    csv?: CsvImportOptions;
};
/** Reads any supported spreadsheet file, as `loadWorkbook` of `ooxml-core/xlsx/load` does. */
export declare function readWorkbook(input: Uint8Array | ArrayBuffer, options?: WorkbookReadOptions): Promise<Workbook>;
