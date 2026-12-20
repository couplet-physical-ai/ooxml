import type { CloudOpenedFile, DocumentStorage } from 'ooxml-core/embedding';
/**
 * The public methods of `<xlsx-editor>` (load, newWorkbook, save, saveBytes, download, markClean,
 * select, getSelection, setActiveSheet, collaboration, share, undo, redo, canUndo, canRedo, zoom,
 * mode, focusGrid, runCommand, commandState, addSheet). The properties and lifecycle are
 * in component.ts; the state is the EditorCore.
 */
import { FileRecovery } from '../files/file-recovery.js';
import { EditorCore } from './editor-core.js';
import { type FileChrome } from './editor-files.js';
import type { XlsxCollaborationOptions, XlsxCollaborationState } from './collaboration-types.js';
import { type SpreadsheetToolbarProps } from './building-blocks.js';
import type { SurfaceHostActions } from './surface-actions.js';
import type { GoogleFontsOption } from 'ooxml-core/text';
import type { HostFontsOption } from '../fonts/host-fonts.js';
import { type XlsxLoadLimits } from 'ooxml-core/xlsx';
/** A command's state for a host's own toolbar (`commandState`). */
export interface XlsxCommandState {
    /** The command exists in this editor and the host has not hidden it. */
    available: boolean;
    /** It can run now: loaded, editable when it edits, and allowed by sheet protection. */
    enabled: boolean;
    /** Its toggle state (Merge & Center on a merged cell, Freeze Panes while frozen). */
    checked: boolean;
}
/** Server rendering has no HTMLElement; the class still has to be definable there. */
export declare const HTMLElementBase: typeof HTMLElement;
export declare class XlsxEditorApi extends HTMLElementBase {
    #private;
    /** Package limits for subsequent XLSX loads. Omitted fields use the core defaults. */
    get limits(): XlsxLoadLimits | undefined;
    set limits(value: XlsxLoadLimits | undefined);
    /** Choose before connecting. This mode mounts only the grid, without application UI. */
    get surfaceOnly(): boolean;
    set surfaceOnly(value: boolean);
    getToolbarProps(): SpreadsheetToolbarProps;
    /**
     * Host callbacks that stand in for dialogs when `surfaceOnly` is set. A workflow without a
     * callback is reported as not enabled in `getToolbarProps().enabled`.
     */
    get surfaceActions(): SurfaceHostActions;
    set surfaceActions(value: SurfaceHostActions | undefined);
    /**
     * Host-owned storage. When set, File > Save and Save As hand the saved workbook to
     * `storage.save()` instead of downloading it, and File > Open asks `storage.open()` (when it has
     * one) instead of showing the file picker. The cancelable `file-command` event still fires
     * first; a host that prevents it handles the command itself. Export and Save as CSV still
     * download.
     */
    get storage(): DocumentStorage | undefined;
    set storage(value: DocumentStorage | null | undefined);
    /**
     * Webfont fallback for workbook fonts the reader has neither installed nor embedded. Unset (the
     * default): the reader decides with File > Options > Trust Center > "Download fonts that are
     * not installed or embedded", which is off until they turn it on. Set, it is the host's
     * decision and that toggle is shown read-only: `false` is off (no request leaves the page;
     * text uses installed or substitute fonts), `{ baseUrl }` requests the fonts the workbook uses
     * that the bundled Google Fonts catalogue serves (or their metric-compatible clone, such as
     * Carlito for Calibri) from that CSS2 endpoint (`https://fonts.googleapis.com/css2` for Google,
     * or a self-hosted mirror) with one `<link>` in the document head, then the font files it
     * names. Only public catalogue family names are sent, never cell text; an invalid `baseUrl`
     * warns and stays off. Changing it applies to the open workbook.
     */
    get googleFonts(): GoogleFontsOption | undefined;
    set googleFonts(value: GoogleFontsOption | null | undefined);
    /**
     * Font files the host supplies, registered on the page before a loaded workbook is first
     * measured and drawn, so text in a licensed face the device lacks draws (and prints) in that
     * face: `{ family, data, bold?, italic? }` byte entries (the shape `exportDocxPdf` takes),
     * ready `FontFace` objects or `{ family, src }` URL sources the host serves. Changing it
     * removes the faces no longer listed, adds the new ones and lays text out again; the faces
     * leave the page when the editor is removed and return when it is connected again. Nothing is
     * fetched except a URL source the host names. A new array with the same entries is no change.
     */
    get fonts(): HostFontsOption;
    set fonts(value: HostFontsOption);
    get loading(): boolean;
    subscribeEditorState(listener: () => void): () => void;
    protected readonly core: EditorCore;
    protected readonly recovery: FileRecovery;
    /** Set by the shell once connected. */
    protected chrome: FileChrome | undefined;
    /** Set by the shell once connected: opens the Share dialog. */
    protected openShare: (() => void) | undefined;
    /** Set by the shell once connected: leaves the File backstage. */
    protected closeBackstage: (() => void) | undefined;
    /** Opens .xlsx, .xlsm, .xltx, .xls or .csv bytes; `fileName` helps detection and names the file. */
    load(bytes: Uint8Array | ArrayBuffer, fileName?: string): Promise<void>;
    /**
     * Shows `bytes`, an edited copy of the open workbook, as a change of it (see
     * `ReplaceableContent`): the file keeps its name, storage and recovery data, the active sheet,
     * selection and scroll position stay, and the workbook is left dirty. The undo history starts
     * afresh.
     */
    replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void>;
    /**
     * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
     * File > Open > OneDrive does: the discard confirmation when there are unsaved changes, the file's
     * name, read-only when `file.canEdit` is false, and Save and Save As routed to `file.storage`.
     * Resolves once open (or when the user declines to discard); rejects when the load fails.
     */
    openCloudFile(file: CloudOpenedFile): Promise<void>;
    /** Recalculates the workbook, for example after a host image provider finishes loading. */
    calculateNow(): void;
    /** Starts a blank workbook named Book1.xlsx. */
    newWorkbook(): void;
    /** The workbook as .xlsx bytes (or the active sheet as CSV). Does not clear `dirty`. */
    saveBytes(format?: 'xlsx' | 'csv' | 'ods'): Promise<Uint8Array>;
    /** Hosts must keep the original when the writer cannot carry its macros. */
    get requiresMacroCopy(): boolean;
    get requiresConversionCopy(): boolean;
    get requiresSignatureCopy(): boolean;
    get requiresRecoveryCopy(): boolean;
    get macroSaveExtension(): string | undefined;
    /** Hosts persisting raw bytes should not replace an encrypted original until a save password is set. */
    get requiresSavePassword(): boolean;
    /** The workbook as an .xlsx Blob. Does not clear `dirty`; call `markClean()` after persisting. */
    save(): Promise<Blob>;
    /** Download a separate copy. The active document and its recovery state stay open. */
    download(name?: string): Promise<void>;
    /** Clears the unsaved-changes flag (after the host persisted the bytes). */
    markClean(): void;
    /** Commits an in-progress cell edit before a host navigates or persists. False means validation blocked it. */
    commitEdit(): boolean;
    /** Selects `B2`, `B2:C5`, `A:A`, `B2:C5,E1` or `'Sheet 2'!A1` and scrolls it into view. */
    select(ref: string): void;
    /** The selection as A1 text (`B2:C5`, several ranges joined by commas). */
    getSelection(): string;
    setActiveSheet(index: number): void;
    /**
     * Shares the open workbook in a room (see `XlsxCollaborationOptions`). Resolves once joined;
     * the room's workbook replaces this one when the room already has one. Rejects when sharing is
     * already active or no workbook is open.
     */
    startCollaboration(options: XlsxCollaborationOptions): Promise<void>;
    /** Leaves the room (and clears `collaboration`). The workbook stays as it is. */
    stopCollaboration(): void;
    /** Restarts the connection, keeping the shared workbook and changes made offline. */
    reconnectCollaboration(): void;
    /** Who is in the room and how the connection is. */
    get collaborationState(): XlsxCollaborationState;
    /**
     * Opens the Share dialog, where the user starts, joins or stops sharing, copies the invitation
     * link and sees who is in the room. Without application UI (`surfaceOnly`) it calls the host's
     * `onOpenShareDialog` instead, and does nothing when there is none (`getToolbarProps().enabled.openShareDialog` tells which).
     */
    share(): void;
    /** Undo the last edit; while shared, only this window's edits are undone. */
    undo(): void;
    redo(): void;
    /** Whether `undo()` would undo something now (false while read-only, loading or with no history). */
    canUndo(): boolean;
    canRedo(): boolean;
    /**
     * The zoom of the shown sheet in percent (100 when no workbook is open). Setting it clamps to 10
     * to 400, as View > Zoom does, and is saved with the sheet; it is not an undo step. Each change
     * fires `zoom-change`.
     */
    get zoom(): number;
    set zoom(percent: number);
    focusGrid(): void;
    /**
     * Runs an editor command by its id (`home.merge-center`, `cells.insert-rows`,
     * `view.freeze-panes`, `sheet.rename`, ...), as the ribbon does, for hosts that draw their own
     * toolbar: the cell edit in progress is committed first, and a command that is unknown, hidden
     * or disabled now does nothing. Resolves true when the command ran.
     */
    runCommand(id: string, arg?: unknown): Promise<boolean>;
    /** Whether a command exists, can run now and is checked, read at the moment of the call. */
    commandState(id: string): XlsxCommandState;
    /**
     * Adds a sheet after the shown one and shows it, as the sheet tabs' + button does (Insert Sheet,
     * `sheet.insert`, puts it before). One undo step. Returns its index, or -1 when the workbook
     * cannot take a sheet now (read-only, loading, structure protected).
     */
    addSheet(): number;
}
