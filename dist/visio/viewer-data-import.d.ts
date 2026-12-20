import type { Workbook } from 'ooxml-core/xlsx';
import { type VisioDataTable } from 'ooxml-core/visio/ui';
import { InsertDialog } from './viewer-insert-dialog.js';
/** Largest workbook or CSV read for import (the drawing package limit is 32 MiB too). */
export declare const DATA_IMPORT_MAX_BYTES: number;
/** A local File System Access handle, when the browser offers one. */
export interface DataFileHandle {
    getFile(): Promise<File>;
}
export interface PickedFile {
    file: File;
    handle?: DataFileHandle;
}
/** How a recordset was read, so Refresh All can read it the same way. */
export interface DataSourceOptions {
    sheet: number;
    range: string;
    header: boolean;
}
/** Read a workbook or CSV through the shared xlsx loader (loaded on first use). */
export declare function readWorkbook(file: File): Promise<Workbook>;
export declare function readTable(workbook: Workbook, options: DataSourceOptions): VisioDataTable;
/** Local file choice: the File System Access picker when present (Refresh can reuse it), else an input. */
export declare class DataFilePicker {
    #private;
    readonly input: HTMLInputElement;
    constructor(root: ShadowRoot);
    pick(): Promise<PickedFile | undefined>;
}
/** Custom Import: name, sheet, optional range and whether the first row holds headers. */
export declare function createImportDialog(root: ShadowRoot, press: (button: string) => void): InsertDialog;
