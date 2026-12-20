import type { CloudOpenedFile } from 'ooxml-core/embedding';
import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
import type { EditorPdfOptions } from './pdf/editor-pdf.js';
/** Element-level operations the chrome needs; they stay on the element because they are public API. */
export interface ShellApi {
    setReadOnly(readOnly: boolean): void;
    setDocumentModel(model: DocumentModel | null): void;
    load(bytes: Uint8Array | ArrayBuffer, fileName: string, cloud?: CloudOpenedFile): Promise<void>;
    saveBytes(kind?: 'document' | 'template' | 'doc'): Promise<Uint8Array>;
    exportPdf(options?: EditorPdfOptions): Promise<{
        bytes: Uint8Array;
    }>;
}
/** Builds the shadow-DOM shell (ribbon, canvas, panels, chrome) once; later calls are no-ops. */
export declare function buildShell(core: EditorCore, api: ShellApi): void;
/** Renders the host's add-in tabs (`ribbonAddIns`) after Word's own, once the ribbon exists. */
export declare function applyRibbonAddIns(core: EditorCore): void;
