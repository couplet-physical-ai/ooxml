import { type DocumentSaveMeta, type DocumentStorage, type VisioFileCommand } from 'ooxml-core/embedding';
/**
 * Announces a File command as the cancelable `file-command` event, the same contract as Word and
 * Excel. Returns false when a host canceled it to handle the command itself.
 */
export declare function announceFileCommand(host: HTMLElement, command: VisioFileCommand): boolean;
/**
 * The extension a drawing is saved with: .vsdm for a macro-enabled drawing or template (its VBA
 * project is kept, never run), .vsdx for everything else (a template saves as a drawing).
 */
export declare function drawingExtension(fileName: string): 'vsdx' | 'vsdm';
/**
 * The extension saved drawing bytes need: the one of the main content type the save wrote (.vsdx,
 * .vsdm, .vstx or .vstm), never the name the drawing was opened under, since Visio refuses a file
 * whose extension does not match its content type. The check (`ooxml-core/opc/vba`) loads on the
 * first save; if it cannot read the bytes, the extension follows the name (`drawingExtension`).
 */
export declare function savedDrawingExtension(fileName: string, bytes: Uint8Array): Promise<string>;
/** The name a drawing is saved under in host storage: its own name with the saved extension. */
export declare function storageFileName(fileName: string, extension?: string): string;
/** Saves the drawing's bytes to the host's storage; resolves with the name it now has. */
export declare function saveDrawingToStorage(storage: DocumentStorage, bytes: Uint8Array, fileName: string, onProgress?: DocumentSaveMeta['onProgress']): Promise<string>;
/** A provider can deliver a separate file without switching the editor to that copy. */
export declare function saveDrawingResult(storage: DocumentStorage, bytes: Uint8Array, fileName: string, onProgress?: DocumentSaveMeta['onProgress'], keepOriginal?: boolean): Promise<Required<import("ooxml-core/embedding").DocumentSaveResult>>;
/** File > Open through the host's storage: the chosen drawing as a named File, or undefined. */
export declare function openFromStorage(storage: DocumentStorage, doc: Document): Promise<File | undefined>;
