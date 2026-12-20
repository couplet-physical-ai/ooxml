/**
 * File commands raised by the editor chrome (title bar, ribbon tab row and File backstage). Each
 * command is first announced as a cancelable `file-command` event so hosts can take over file
 * I/O; when no host cancels it, the editor performs a browser-only default (file picker, download,
 * print). `share` (the tab row's Share button) opens the shared Share dialog, which sets the
 * element's `collaboration`; a host with its own sharing cancels the event instead.
 */
import { type FileCommandDetail as SharedFileCommandDetail, type WordFileCommand } from 'ooxml-core/embedding';
/** The File commands this editor announces (the shared `ooxml-core/embedding` type). */
export type FileCommand = WordFileCommand;
/** The detail of `file-command`; the shared `ooxml-core/embedding` shape. */
export type FileCommandDetail = SharedFileCommandDetail<FileCommand> | {
    command: 'openMergedDocument';
    fileName: string;
    bytes: Uint8Array;
} | {
    command: 'openComparedDocument';
    fileName: string;
    bytes: Uint8Array;
};
/** A host can open the generated DOCX in a separate session by canceling the file event. */
export declare function openMergedDocument(host: HTMLElement, bytes: Uint8Array, fileName: string): void;
export declare function openGeneratedDocument(host: HTMLElement, bytes: Uint8Array, fileName: string, command: 'openMergedDocument' | 'openComparedDocument'): void;
export declare function announceFileCommand(host: HTMLElement, command: FileCommand, fileName?: string): boolean;
/** Wraps saved bytes in a Blob typed from the package's saved extension. */
export declare function wordBlob(bytes: Uint8Array, fileName: string): Blob;
/** Starts a browser download of `bytes` named `fileName`. */
export declare function downloadBytes(bytes: Uint8Array, fileName: string): void;
/** Starts a browser download of `text` as a UTF-8 plain-text file. */
export declare function downloadText(text: string, fileName: string): void;
/** Whether `bytes` are a PDF (`%PDF-` within the first kilobyte), which the editor converts. */
export declare function isPdfBytes(bytes: Uint8Array): boolean;
/** Replaces the extension of `fileName` (or appends one). */
export declare function withExtension(fileName: string, extension: string): string;
/** A template choice changes the package kind only. The VBA state chooses x or m. */
export declare function wordOutputExtension(template: boolean, macros: boolean): "docm" | "docx" | "dotm" | "dotx";
/**
 * The name a document is saved under. The editor converts imported formats to WordprocessingML.
 */
export declare function docxFileName(fileName: string): string;
export declare function wordCopyName(target: string, source: string): string;
/**
 * The name saved bytes go under: an imported format becomes .docx, and a package is named by the
 * main content type the save wrote (.docx, .docm, .dotx or .dotm), never by the name it was opened
 * under, since Word refuses a file whose extension does not match its content type. The check
 * (`ooxml-core/opc/vba`) loads on the first save; if it cannot read the bytes the name is kept.
 */
export declare function savedWordFileName(fileName: string, bytes: Uint8Array): Promise<string>;
