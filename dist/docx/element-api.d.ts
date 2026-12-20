import { type CloudFileProvider, type CloudOpenedFile, type DocumentStorage } from 'ooxml-core/embedding';
import type { RibbonAddInTab } from '../ribbon/add-in-tabs.js';
import type { CollabSession } from 'ooxml-core/collab/light';
import type { WordYjsOptions } from 'ooxml-core/docx/ui';
import type { DocxCollaborationState } from './collaboration-types.js';
import type { EditorCore } from './editor-core.js';
import type { EditorPdfOptions } from './pdf/editor-pdf.js';
import type { DocxPdfResult } from 'ooxml-core/docx/pdf-export';
import { type RibbonActionId, type RibbonActionInput } from 'ooxml-core/docx/ui';
import { type DocxTextRange } from './text-focus.js';
import type { DocxDecoration, DocxFieldShading, DocxRevealTarget, DocxSelectionRange } from 'ooxml-core/docx/ui';
import type { WordCustomization } from './customization.js';
import { type WordToolbarProps } from './building-blocks.js';
import { type WordNavigationProps, type WordStatusProps } from './building-blocks-status.js';
import type { SurfaceHostActions } from './building-blocks-actions.js';
import type { GoogleFontsOption } from 'ooxml-core/text';
import type { HostFontsOption } from '../fonts/host-fonts.js';
import type { DocxLoadLimits } from 'ooxml-core/docx';
import type { ReadAloudOptions } from './read-aloud-session.js';
import type { MailMergeDataSource } from 'ooxml-core/docx/mail-merge';
import type { MailMergeEmailProvider } from './mailings/email-provider.js';
declare const HTMLElementBase: typeof HTMLElement;
/**
 * Save, collaboration, dirty-tracking and UI-customisation surface of `<docx-editor>`.
 * the shared `EditorCore`, so the element class stays a thin lifecycle facade.
 */
export declare abstract class DocxEditorApi extends HTMLElementBase {
    /** Package limits for subsequent DOCX loads. Omitted fields use the core defaults. */
    limits: DocxLoadLimits | undefined;
    /** Optional recipient provider, called only when selected from Mailings. */
    get mailMergeDataSource(): MailMergeDataSource | undefined;
    set mailMergeDataSource(source: MailMergeDataSource | undefined);
    /** Delivers a confirmed email merge. Set false to disable both delivery and local drafts. */
    get emailProvider(): MailMergeEmailProvider | false | undefined;
    set emailProvider(provider: MailMergeEmailProvider | false | undefined);
    /** Choose before connecting. This mode mounts only the document and its editing surface. */
    get surfaceOnly(): boolean;
    set surfaceOnly(value: boolean);
    getToolbarProps(): WordToolbarProps;
    /** Page, view mode and navigation callbacks for custom page controls. */
    getNavigationProps(): WordNavigationProps;
    /** Word count and zoom for custom status controls. */
    getStatusProps(): WordStatusProps;
    /**
     * Host-owned dialogs for surface mode: `onOpenHyperlinkDialog`, `onOpenFindReplace` and
     * `onOpenImagePicker`. A workflow without its callback is reported as not enabled.
     */
    get surfaceActions(): SurfaceHostActions;
    set surfaceActions(value: SurfaceHostActions);
    /**
     * Host-owned storage. When set, File > Save and Save As hand the saved bytes to
     * `storage.save()` instead of downloading them, and File > Open asks `storage.open()` (when it
     * has one) instead of showing the file picker. The cancelable `file-command` event still fires
     * first; a host that prevents it handles the command itself.
     */
    get storage(): DocumentStorage | undefined;
    set storage(value: DocumentStorage | null | undefined);
    /**
     * Cloud places for File > Open (OneDrive and the like). When non-empty, Open lists "This
     * device" and one place per provider. A file opened from a place loads like any other, locks
     * the editor when the provider says it cannot be edited, and saves through the file's own
     * storage (not `storage`) until another document loads. Opening from a place does not fire
     * `file-command`: the host chose the providers.
     */
    get fileProviders(): readonly CloudFileProvider[];
    set fileProviders(value: readonly CloudFileProvider[] | null | undefined);
    /**
     * Webfonts for the document fonts the reader has neither installed nor embedded. Unset (the
     * default): the reader decides in File > Options > Trust Center (off until turned on; when on,
     * Google Fonts). `false`: off, nothing is requested. A set value locks that toggle, which then
     * shows it read-only. `{ baseUrl }`: such a family that the Google
     * Fonts catalogue serves, or its metric-compatible clone (Calibri as Carlito), is requested from
     * that CSS2 endpoint (`https://fonts.googleapis.com/css2`, or a self-hosted mirror) with only
     * the family names, and `load` waits briefly (150 ms) for the faces before showing the document. An
     * invalid `baseUrl` warns and stays off. Read when a document loads; changing it re-requests
     * for the document on screen.
     */
    get googleFonts(): GoogleFontsOption | undefined;
    set googleFonts(value: GoogleFontsOption | undefined);
    /**
     * Font files the host supplies, as `exportDocxPdf` takes them (`{ family, data, bold?, italic? }`
     * with TrueType, OpenType or WOFF bytes), ready `FontFace` objects, or `{ family, src }` URLs
     * the host serves. They are added to the page's fonts before a document loaded with `load` is
     * first laid out, every view measures and draws with them, and the PDF export embeds the
     * TrueType ones, so the editor and the export break lines the same way. Changing the list
     * removes the faces it no longer names and lays the document out again once the new ones have
     * loaded; a new array with the same entries changes nothing. Faces this editor added are
     * removed when it leaves the page. Nothing is fetched except a URL the host names.
     */
    get fonts(): HostFontsOption;
    set fonts(value: HostFontsOption);
    get loading(): boolean;
    /** Selection and formatting updates, including changes which do not dirty the document. */
    subscribeEditorState(listener: () => void): () => void;
    protected abstract readonly core: EditorCore;
    abstract fileName: string;
    abstract reviewAuthor: string;
    /** Join a synchronized Yjs room after loading its matching source package. */
    startYjsCollaboration(session: CollabSession, options: WordYjsOptions): void;
    /** Who is in the room, and whether it is synced; the off state when not sharing. */
    get collaborationState(): DocxCollaborationState;
    reconnectCollaboration(): void;
    resyncCollaboration(): boolean;
    publishPresence(profile: {
        name: string;
        color: string;
    }): import("./presence.js").PresenceMessage | null;
    receivePresence(message: unknown): "applied" | "duplicate" | "invalid" | "out-of-order" | "stale" | "wrong-session";
    leavePresence(): import("./presence.js").PresenceMessage | null;
    /**
     * Makes each body field one unit, as a field whose result must not change: a click in it selects
     * the whole field, typing never edits its result, and Backspace or Delete removes it whole (the
     * first press beside it selects it). Default false. `field-select` reports the field either way.
     */
    get atomicFields(): boolean;
    set atomicFields(value: boolean);
    /**
     * Lets character formatting be added or removed inside a `contentLocked` or `sdtContentLocked`
     * content control, on its text and on the fields, note references and pictures it holds: bold,
     * italic, underline, colour, highlight, font, size, character style and the other Font dialog
     * effects (small caps, double strikethrough), except hidden text, which stays refused so a locked
     * value cannot be made to disappear. Typing, deleting, splitting a paragraph and paragraph
     * properties stay refused. An opt-in departure from the lock, which otherwise refuses every change
     * to what the control holds. Default false.
     */
    get contentLockAllowsFormatting(): boolean;
    set contentLockAllowsFormatting(value: boolean);
    /**
     * Shades, in Print Layout, the text of every body content control the reader can type in: no
     * lock or `sdtLocked`, and not inside a `contentLocked` or `sdtContentLocked` control. Not shown
     * when the editor is read-only or Restrict Editing allows only reading or comments. The colour
     * is `--dve-editable-control`. Default false.
     */
    get highlightEditableControls(): boolean;
    set highlightEditableControls(value: boolean);
    /**
     * Word's Field shading option, for display only: in Print Layout, shades each body field from
     * its start to its end (a nested field with the field holding it), `'always'` or only for the
     * fields the selection touches (`'selected'`). Never printed, exported or saved. The colour is
     * `--dve-field-shading`. Default `'never'`.
     */
    get fieldShading(): DocxFieldShading;
    set fieldShading(value: DocxFieldShading);
    /**
     * Classes for a host's targets, for display only: in Print Layout, the text of each target (as
     * `reveal()` names it: a field, a content control, a paragraph) is covered by one box per line,
     * or with `box: 'block'` by one box over all its lines, edge to edge of the text area. The boxes
     * carry the class `className`, also exposed as a CSS part, so the page can style them with
     * `docx-editor::part(<className>)`. Follows the edits; a target the document no longer holds is
     * skipped. Never printed, exported or saved. Default none.
     */
    get decorations(): readonly DocxDecoration[];
    set decorations(value: readonly DocxDecoration[]);
    /** Shows the left rail of page thumbnails. Needs Print Layout; reflected to `show-thumbnails`. */
    get showThumbnails(): boolean;
    set showThumbnails(value: boolean);
    /**
     * Read Aloud options. `stopOnEdit` (default false) also stops playback when the document is
     * edited; replacing or reloading the document and unmounting always stop it.
     */
    get readAloud(): ReadAloudOptions | null;
    set readAloud(value: ReadAloudOptions | null | undefined);
    /**
     * Tabs a host adds after Word's own, as an Office add-in does. Each command runs its `run`
     * callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the editor.
     */
    get ribbonAddIns(): readonly RibbonAddInTab[];
    set ribbonAddIns(value: readonly RibbonAddInTab[]);
    /** Hides the ribbon (the title bar and status bar stay). Default true; `show-toolbar="false"`. */
    get showToolbar(): boolean;
    set showToolbar(value: boolean);
    /**
     * Ribbon controls to hide, by stable id (`RIBBON_ACTION_IDS`, e.g. `'bold'`). Unknown ids are
     * ignored. The old English labels (`'Bold'`) are still accepted for one release: they are mapped
     * to ids and reported through a `document-warning` event. Reading returns ids only.
     */
    get hiddenActions(): readonly RibbonActionId[];
    set hiddenActions(value: readonly RibbonActionInput[]);
    /**
     * The host customisation (`WordCustomization`): `capabilities` (removing every UI path to
     * what is switched off), `ribbon.hiddenTabs` (native tabs to remove, `file` taking the
     * backstage with it), `backstage.extraPages` (host File tab pages) and
     * `contextMenu.extraCommands` (host context-menu commands). The object is applied when its
     * identity changes, so keep it stable; `null` restores the defaults.
     */
    get customization(): WordCustomization | null;
    set customization(value: WordCustomization | null | undefined);
    /** True after an edit until the document is saved through File > Save, `download()`, loaded or `markClean()`. */
    get dirty(): boolean;
    /**
     * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
     * File > Open > OneDrive does: the file's name, read-only when `file.canEdit` is false, and Save
     * routed to `file.storage` until another document loads. A load failure is reported through
     * `document-error`. Does nothing when the host removed the Open command.
     */
    openCloudFile(file: CloudOpenedFile): Promise<void>;
    /** The body text selection, or null before a document is shown; `focusText` puts it back. */
    getTextSelection(): DocxTextRange | null;
    /**
     * The body selection as the automation tools address text (`splitDocxRun`, `insertDocxField`,
     * `wrapDocxContentControl`, `findDocxText`): paragraph ids and run indexes as loading the file
     * `saveBytes()` writes gives them, offsets in the run's text. Null before a document is shown or
     * when an end is not in a body paragraph (a selection of table cells); headers, footers and notes
     * are not reached, the body keeping its own selection while one of them is edited.
     */
    getSelectionRange(): DocxSelectionRange | null;
    /** Focuses the body text, with the selection at `range` (clamped to the document) when given. */
    focusText(range?: DocxTextRange | null): void;
    /**
     * Scrolls to a field (`{ fieldInstanceId }`, simple or complex), a content control
     * (`{ contentControlId }`, or `{ contentControlTag }` for the first with that tag) or a paragraph
     * (`{ paragraphId }`) in the body, and in Print Layout highlights it for a moment. Changes
     * neither the document nor the selection. False when the document has no such target.
     */
    reveal(target: DocxRevealTarget): boolean;
    /** Declares the current content saved, for hosts that persist the result of `save()` themselves. */
    markClean(): void;
    /** Serialized document bytes: the loaded package's own writer, else a fresh DOCX from the model. */
    saveBytes(): Promise<Uint8Array>;
    protected serializeDocument(recovery: boolean, kind?: 'document' | 'template' | 'doc'): Promise<Uint8Array>;
    /** Hosts must keep the original when the writer cannot carry its VBA project. */
    get requiresMacroCopy(): boolean;
    get requiresSignatureCopy(): boolean;
    get requiresConversionCopy(): boolean;
    get requiresRecoveryCopy(): boolean;
    get macroSaveExtension(): string | undefined;
    /** The saved document as a Blob. Does not change `dirty`; call `markClean()` after persisting it. */
    save(): Promise<Blob>;
    /**
     * The document as a PDF with real text and vector graphics, paginated as Print Layout shows it
     * (Word's Save As PDF), without a dialog. The report lists what was approximated or left out.
     */
    exportPdf(options?: EditorPdfOptions): Promise<DocxPdfResult>;
    /** Saves and starts a browser download, then marks the document clean. */
    download(fileName?: string): Promise<void>;
}
export {};
