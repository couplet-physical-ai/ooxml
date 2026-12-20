import { xlsxSaveExtension, type SaveXlsxOptions, type Workbook } from 'ooxml-core/xlsx';
import { type FileCommand } from './events.js';
export declare const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export declare const ODS_TYPE = "application/vnd.oasis.opendocument.spreadsheet";
/** File types the Open picker accepts. */
export declare const OPEN_ACCEPT = ".xlsx,.xlsm,.xltx,.xltm,.xlam,.xlsb,.xls,.xla,.ods,.fods,.csv,.tsv,.txt";
/** Dispatches `file-command`; false when a host canceled it. */
export declare function announceFileCommand(host: HTMLElement, command: FileCommand, fileName?: string): boolean;
export declare const extensionOf: (fileName: string) => string;
/** Keep a BIFF8 add-in's suffix on copies of the original container. A file name
 * cannot promote a converted workbook to an add-in or establish VBA bindings. */
export declare function binaryCopyExtension(fileName: string, workbook: Workbook | undefined): "xla" | "xls" | "xlsb" | undefined;
/** Replaces the extension of `fileName` (or appends one). */
export declare function withExtension(fileName: string, extension: string): string;
/**
 * The extension a save writes. OpenDocument spreadsheets stay .ods (a flat .fods is saved as
 * .ods). An Excel package is named by its written package kind and whether it retains macros,
 * never by the name it was opened under. Excel refuses mismatched extensions and content types.
 */
export declare function saveExtension(fileName: string, workbook: Workbook | undefined, packageKind?: SaveXlsxOptions['packageKind']): ReturnType<typeof xlsxSaveExtension> | 'ods';
/** An OpenDocument name alone must never discard an add-in or macros. */
export declare function needsExcelPackage(workbook: Workbook | undefined): boolean;
export declare function rememberSaveFormat(workbook: Workbook, format: 'xlsx' | 'ods'): void;
export declare function currentExtension(fileName: string, workbook: Workbook | undefined): "ods" | "xlam" | "xlsm" | "xlsx" | "xltm" | "xltx";
/** The format of the file the workbook came from, whatever an edited copy of it was read from. */
export declare const openedFormat: (workbook: Workbook) => Workbook['format'];
/**
 * An edited copy of the open workbook is still saved as the file it came from is, and still lacks
 * what could not be read from that file.
 */
export declare function keepSaveFormat(from: Workbook, to: Workbook): void;
/** Save As made the workbook an Excel package of another kind (a template, an add-in). */
export declare function changePackageFormat(workbook: Workbook, format: Workbook['format']): void;
/** A converted binary file can already have an XML extension. Comparing names alone
 * would let a provider replace the original by id on the first Save. */
export declare function convertedSource(workbook: Workbook): boolean;
/** Hosts calling saveBytes('xlsx') must not replace an imported non-XML workbook
 * or an OpenDocument source with the converted Excel package. */
export declare function requiresConversionCopy(workbook: Workbook | undefined): boolean;
export declare const workbookMime: (fileName: string) => string;
export declare function blobFor(bytes: Uint8Array, fileName: string): Blob;
/** Starts a browser download of `bytes` named `fileName`. */
export declare function downloadBytes(doc: Document, bytes: Uint8Array, fileName: string, mime?: string): void;
/** Opens the browser file picker; resolves with the chosen file's bytes and name. */
export declare function pickFile(root: ShadowRoot | HTMLElement, accept?: string): Promise<{
    bytes: Uint8Array;
    name: string;
} | undefined>;
