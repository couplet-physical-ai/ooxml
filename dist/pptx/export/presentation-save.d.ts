/**
 * Where a saved presentation goes: the host's storage when the viewer has one (`storage` prop,
 * see `ooxml-core/embedding`), else a browser download. Every binding's Save / Save As path calls
 * this once, so routing a save to the host is decided in one place.
 */
import { type DocumentSaveReason, type DocumentStorage } from 'ooxml-core/embedding';
import { type AutosaveSnapshotMark } from '../render/autosave-tick.js';
import type { CompatibilityWarningToast } from '../render/compatibility-warning-toasts.js';
import { type SavedPresentationFormat } from '../render/presentation-file-kinds.js';
export type { DocumentSaveMeta, DocumentSaveReason, DocumentStorage } from 'ooxml-core/embedding';
/** The formats a viewer saves (`SavedPresentationFormat` of the render layer). */
export type PresentationSaveFormat = SavedPresentationFormat;
/**
 * The MIME type a saved presentation is offered under, by format: legacy `.ppt` is an OLE2
 * compound file with its own type, and `.ppsx` / `.pptm` have theirs (`documentMimeType`).
 */
export declare function presentationSaveMimeType(format: PresentationSaveFormat): string;
export declare function presentationSavedFormat(bytes: Uint8Array, requested: PresentationSaveFormat): PresentationSaveFormat;
export interface DeliverSavedPresentationInput {
    /** The host's storage; undefined (or null) downloads the file. */
    storage?: DocumentStorage | null | undefined;
    bytes: Uint8Array;
    format: PresentationSaveFormat;
    /** The name to save under, normally `savedPresentationFileName(source, format)`. */
    fileName: string;
    /** Before conversion or normalization of the extension. */
    sourceName?: string | undefined;
    /** A binding with its own download service may supply it here. */
    download?: (name: string, format: PresentationSaveFormat) => void;
    /** The command that saved: File > Save (`save`) or a Save As entry (`saveAs`), whatever the format. */
    reason: DocumentSaveReason;
}
/**
 * Hands the saved bytes to `storage.save()` when the viewer has a storage, else starts a browser
 * download. Resolves with the name the document was saved under (the one the host reported, if
 * any). Rejects when the storage does; a download never rejects.
 */
export declare function deliverSavedPresentation(input: DeliverSavedPresentationInput): Promise<string>;
/** Only an adopted save may clear the open deck's dirty state and recovery snapshot. */
export declare function deliverPresentationResult(input: DeliverSavedPresentationInput): Promise<Required<import("ooxml-core/embedding").DocumentSaveResult>>;
/** Toast code of a failed Save / Save As (the host's storage rejected, or serialising failed). */
export declare const SAVE_FAILED_TOAST_CODE = "SAVE_FAILED";
/** The notice every binding shows when a Save / Save As fails, in its compatibility toast stack. */
export declare const SAVE_FAILED_TOAST: CompatibilityWarningToast;
/** The message a binding reports to the host's `error` event for a failed save. */
export declare function saveFailureMessage(error: unknown): string;
/** `toasts` with the save-failure notice first (once), for a binding's toast stack. */
export declare function withSaveFailureToast(toasts: readonly CompatibilityWarningToast[]): CompatibilityWarningToast[];
/**
 * The document a Save serialised, captured from the same values a binding's autosave watches (the
 * slides array, the template-element map and whatever else its serializer reads; each is
 * reassigned, never mutated, on an edit).
 */
export type SavedPresentationRevision = AutosaveSnapshotMark;
/** Capture the revision a Save is about to write. Call it right before serialising. */
export declare function savedPresentationRevision(sources: readonly unknown[]): SavedPresentationRevision;
/**
 * Whether a Save that has just landed (the host's storage resolved, or the download started)
 * leaves the editor clean: true only when nothing was edited while it was in flight. An edit made
 * during a slow upload stays unsaved, and a failed save never reaches this, so it stays unsaved too.
 */
export declare function isCleanAfterSave(revision: SavedPresentationRevision, sources: readonly unknown[]): boolean;
//# sourceMappingURL=presentation-save.d.ts.map