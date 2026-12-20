export { snapshotEdits } from 'ooxml-core/visio/ui';
import type { VisioDocument, VisioEdit } from 'ooxml-core/visio';
import type { EditDiagnostic } from 'ooxml-core/visio/ui';
import type { HostFontsOption } from '../fonts/host-font-keys.js';
import type { FaceAdvances, WorkerFonts } from './worker-fonts.js';
export interface EditWorkerRequest {
    kind: 'edit';
    bytes: ArrayBuffer;
    edits: readonly VisioEdit[];
    /** The host's fonts, so the edit measures text with them (`worker-fonts.ts`). */
    fonts?: WorkerFonts;
}
/** The page's answer to the worker's `{ needs }`: advances for more characters (`worker-fonts.ts`). */
export interface EditWorkerAdvances {
    kind: 'font-advances';
    advances: readonly FaceAdvances[];
}
export interface EditTransactionResult {
    bytes: Uint8Array;
    document: VisioDocument;
    changedParts: readonly string[];
    diagnostics: readonly EditDiagnostic[];
}
export type CancellableEditor = ((bytes: Uint8Array, edits: readonly VisioEdit[]) => Promise<EditTransactionResult>) & {
    cancel?: () => void;
    /** A second editor with the same worker and fonts (a live preview's, so it never cancels this). */
    fork?: () => CancellableEditor;
};
export interface EditWorkerLike {
    onmessage: ((event: MessageEvent) => void) | null;
    onerror: ((event: ErrorEvent) => void) | null;
    postMessage(message: EditWorkerRequest | EditWorkerAdvances, transfer: Transferable[]): void;
    terminate(): void;
}
/**
 * An editor that keeps a successful worker briefly for another edit. Cancellation, failure,
 * host fonts, and metafile conversion all end the worker.
 */
export declare function createWorkerEditor(factory?: () => EditWorkerLike, timeoutMs?: number, fonts?: () => HostFontsOption): CancellableEditor;
