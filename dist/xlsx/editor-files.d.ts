/**
 * Workbook I/O for the element: load (xlsx, xlsm, xlsb, xls, csv through the core's `loadWorkbook`),
 * new, save, download, and the default handlers of the File commands.
 */
import { type CloudOpenedFile } from 'ooxml-core/embedding';
import { requiresMacroCopy, type SaveXlsxOptions, type Workbook } from 'ooxml-core/xlsx';
import { type TemplateId } from './backstage/index.js';
import type { EditorCore } from './editor-core.js';
import type { RecoveryEntry } from '../files/recovery-store.js';
import { type FileCommand } from './events.js';
import type { SaveState } from './title-bar.js';
/** Chrome callbacks the file actions report to (title bar save state, backstage). */
export interface FileChrome {
    setSaveState(state: SaveState, detail?: string): void;
    fileNameChanged(): void;
}
export declare function reportError(core: EditorCore, cause: unknown): Error;
/**
 * Shows a new workbook model: fresh session, clean state, `workbook-change`. A workbook opened
 * from a file has had its calculation on open already (`calculate` false).
 */
export declare function showWorkbook(core: EditorCore, workbook: Workbook, fileName: string, chrome?: FileChrome, calculate?: boolean, openedEncrypted?: boolean): boolean;
export declare function loadInto(core: EditorCore, bytes: Uint8Array | ArrayBuffer, fileName: string | undefined, chrome?: FileChrome, cloud?: CloudOpenedFile, restored?: RecoveryEntry, 
/** Shows the workbook in place of `showWorkbook`, as a change of the open file. */
replace?: (workbook: Workbook, calculate: boolean) => boolean): Promise<void>;
/**
 * Shows `bytes`, an edited copy of the open workbook, as a change of it (see `ReplaceableContent`):
 * the file, the active sheet, the selection and the scroll position stay. The edit session is new,
 * so the undo history starts afresh.
 */
export declare function replaceInto(core: EditorCore, bytes: Uint8Array | ArrayBuffer, chrome?: FileChrome): Promise<void>;
/**
 * Opens a file the user picked in a cloud place: the usual discard confirmation, then the normal
 * load path. The workbook keeps `file.storage` for Save and Save As until another one is shown,
 * and is read-only when the file is (the host's own read-only switch still applies on top).
 */
export declare function openCloudFile(core: EditorCore, file: CloudOpenedFile, chrome?: FileChrome, confirmed?: () => void): Promise<boolean>;
export declare function newInto(core: EditorCore, chrome?: FileChrome): void;
export declare function templateInto(core: EditorCore, id: TemplateId, chrome?: FileChrome): void;
export declare function saveBytes(core: EditorCore, format?: 'xlsx' | 'csv' | 'ods', packageKind?: SaveXlsxOptions['packageKind'], onOdsLoss?: (messages: string[]) => void): Promise<Uint8Array>;
/** Sheet XML and the VBA storage must describe the same workbook, even for recovery
 * snapshots and when the user changes the sheet list during the async package write. */
export declare function excelPackage(core: EditorCore, workbook: Workbook, packageKind?: SaveXlsxOptions['packageKind'], recovery?: boolean): Promise<Uint8Array>;
/** The format a workbook named `fileName` is saved in: .ods stays OpenDocument, the rest is .xlsx. */
export declare const saveFormat: (fileName: string) => 'xlsx' | 'ods';
export declare function requiresExcelSave(core: EditorCore): boolean;
export { requiresMacroCopy };
/** A regenerated workbook loses its package signatures. An untouched VBA signature
 * survives a workbook edit and needs a copy only if the project itself changed. */
export declare function requiresSignatureCopy(core: EditorCore): boolean;
export declare function currentSaveFormat(core: EditorCore): 'xlsx' | 'ods';
export declare function saveBlob(core: EditorCore): Promise<Blob>;
export declare const savedExtension: (core: EditorCore, format: 'xlsx' | 'ods', packageKind?: SaveXlsxOptions['packageKind']) => string;
/** True while `core` has a save pending. */
export declare const isSaving: (core: EditorCore) => boolean;
/** The public download method bypasses host storage but observes the same loss policy. */
export declare function downloadWorkbook(core: EditorCore, chrome?: FileChrome, name?: string): Promise<void>;
export interface FileCommandOptions {
    chrome?: FileChrome;
    openBackstage?(page: 'saveAs'): void;
    /** Share's default: the Share dialog. */
    openShare?(): void;
}
/** Runs a File command unless a host cancels the `file-command` event to handle it itself. */
export declare function runFileCommand(core: EditorCore, command: FileCommand, fileName: string | undefined, options?: FileCommandOptions): Promise<void>;
