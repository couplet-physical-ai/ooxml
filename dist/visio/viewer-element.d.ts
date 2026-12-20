import type { VisioDocument, VisioEdit, VisioPackageLimits } from 'ooxml-core/visio';
import type { VsdxSource, VisioShapeSelection } from 'ooxml-core/visio/ui';
import { ViewerController } from './controller.js';
import { type VisioThemeColors, type VisioThemeMode } from 'ooxml-core/visio/ui';
import { type RibbonAddInTab } from '../ribbon/add-in-tabs.js';
import { type BackstagePage } from './backstage.js';
import type { CreateVsdxOptions } from 'ooxml-core/visio';
import type { GoogleFontsOption } from 'ooxml-core/text';
import { type HostFontsOption } from '../fonts/host-fonts.js';
import type { VisioTemplateId } from 'ooxml-core/visio/ui';
import type { VisioCustomization } from 'ooxml-core/visio/ui';
import type { CloudFileProvider, CloudOpenedFile, DocumentStorage } from 'ooxml-core/embedding';
import { type StatusBarTheme } from './viewer-options.js';
import type { VisioCollaborationOptions, VisioCollaborationState } from './collaboration-types.js';
import { type SvgExportOptions, type SvgExportResult } from './export-svg.js';
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { type CurrentPagePrintSnapshotOptions, type PrintSnapshot } from './print-snapshot.js';
declare const BaseElement: typeof HTMLElement;
export declare class VisioViewerElement extends BaseElement {
    #private;
    /** False while the drawing cannot be edited: `canEdit`, `readOnly`, a `viewer` role or `capabilities.edit`. */
    get canEdit(): boolean;
    set canEdit(value: boolean);
    /**
     * The host customisation (`VisioCustomization`): `capabilities`, `ribbon.hiddenTabs`,
     * `backstage.extraPages` and `contextMenu.extraCommands`. Applied when the object identity changes; null restores the
     * defaults.
     */
    get customization(): VisioCustomization | null;
    set customization(value: VisioCustomization | null | undefined);
    /**
     * The inverse of `canEdit`: true makes the drawing read-only and wins over `canEdit`. A
     * collaboration `viewer` role also reads as read-only, and turning this off never lifts it.
     */
    get readOnly(): boolean;
    set readOnly(value: boolean);
    /**
     * Shares the open drawing in a room (the shared embedding contract of `ooxml-core/collab`):
     * while set, the drawing is shared and one loaded later rejoins; null leaves the room.
     */
    get collaboration(): VisioCollaborationOptions | null;
    set collaboration(value: VisioCollaborationOptions | null | undefined);
    /**
     * Host-owned storage (`ooxml-core/embedding`). When set, File > Save and the Quick Access Save
     * hand the drawing to `storage.save()` and mark it saved instead of downloading a copy, File >
     * Open asks `storage.open()` when it has one, and AutoRecover keeps its copies through the
     * storage's recovery methods (when it has all three) instead of IndexedDB. The cancelable
     * `file-command` event still fires first.
     */
    get storage(): DocumentStorage | null;
    set storage(value: DocumentStorage | null | undefined);
    /**
     * Cloud places for File > Open (`ooxml-core/embedding` `CloudFileProvider`, for example
     * OneDrive). When non-empty, Open shows This device and one place per provider that lists
     * `.vsdx` drawings. A drawing opened there loads like any other, is read-only when the file
     * is (or the host already made the viewer read-only), and saves through its own storage until
     * another drawing loads. An empty list restores the plain Open page.
     */
    get fileProviders(): readonly CloudFileProvider[];
    set fileProviders(value: readonly CloudFileProvider[] | null | undefined);
    /**
     * Font files the host supplies, the `fonts` option every product takes: `{ family, data,
     * bold?, italic? }` bytes, `{ family, src }` URLs the host serves, or ready `FontFace`s. They are
     * added to this viewer's document before a loaded drawing's text is first measured and painted
     * (a drawing given as a `document` model draws at once and redraws when they have loaded), the
     * page is laid out again when the option changes, File > Print registers them in its print
     * frame, and File > Export > PDF embeds the byte entries (and `data:`/`blob:` URL entries) as
     * subsets. The faces are removed when the option changes and while the viewer is disconnected.
     * Assigning the same files again (a new array of the same entries) changes nothing. Nothing is
     * fetched except a URL the host names, and nothing is stored.
     */
    get fonts(): HostFontsOption;
    set fonts(value: HostFontsOption);
    /**
     * @deprecated Use `fonts`, which also draws and prints with the faces. TrueType fonts File >
     * Export > PDF embeds (as subsets) so text outside the standard fonts' character set, or in a
     * particular typeface, stays real text; `fonts` entries win over these for the same family and
     * style. The host supplies the bytes (nothing is bundled); a font whose licence forbids
     * embedding is reported and skipped.
     */
    pdfFonts: readonly PdfFontFile[];
    /**
     * Webfont fallback for fonts the drawing uses that the reader has not installed (Calibri,
     * Cambria, Aptos and other Office fonts load as their metric-compatible clones Carlito,
     * Caladea and so on; other catalogue families load as themselves), so text wraps as saved.
     * This is the host's decision: unset leaves it to the reader's File > Options > Trust Center
     * toggle (off until the reader turns it on, then Google Fonts); a value set here shows that
     * toggle read-only. `false`: off, no request is made. `{ baseUrl }`: CSS2 requests go to that
     * mirror (an absolute http(s) URL without credentials, query or fragment; anything else warns
     * and stays off), for example `{ baseUrl: 'https://fonts.googleapis.com/css2' }` for Google
     * itself. Only public catalogue family names are sent, never text. Read when a drawing loads:
     * the first show waits briefly (150 ms, with the loading state up) for the faces, and a face that
     * arrives later redraws the page. Setting it applies to the open drawing at once.
     */
    get googleFonts(): GoogleFontsOption | undefined;
    set googleFonts(value: GoogleFontsOption | undefined);
    /** What `collaboration-change` last reported. */
    get collaborationState(): VisioCollaborationState;
    /** Leaves the room and clears `collaboration`. A host-owned session stays alive. */
    stopCollaboration(): void;
    /** Restarts the connection, keeping the shared drawing and queued offline changes. */
    reconnectCollaboration(): void;
    static observedAttributes: string[];
    /**
     * `light` or `dark` scope the shared Office theme to this viewer (its own `data-office-theme`);
     * `auto`, the default, inherits the page's. Reflects the `theme` attribute.
     */
    get theme(): VisioThemeMode;
    set theme(value: VisioThemeMode | null | undefined);
    /** `--vv-*` colour overrides applied inline (`{ accent: '#0f6cbd' }`); null removes them. */
    get themeColors(): VisioThemeColors | null;
    set themeColors(value: VisioThemeColors | null | undefined);
    readonly controller: ViewerController;
    constructor();
    get document(): VisioDocument | null;
    set document(value: VisioDocument | null);
    get pageIndex(): number;
    set pageIndex(value: number);
    get zoom(): number;
    set zoom(value: number);
    /**
     * The status bar's look: `'neutral'` (the suite's bar, the default) or `'colorful'` (Visio's
     * product colour). Reflects the `status-bar` attribute; `--vv-status-background` and
     * `--vv-status-ink` recolour either.
     */
    /**
     * The interface language (the `locale` attribute). Empty when the host has not chosen one: the
     * ribbon then follows File > Options, `lang`, the page and the browser, in that order.
     */
    get locale(): string;
    set locale(value: string | null | undefined);
    get statusBar(): StatusBarTheme;
    set statusBar(value: StatusBarTheme);
    /**
     * Tabs a host adds after Help, as an Office add-in does (Visio's ACROBAT tab). Each command
     * runs its `run` callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the
     * viewer. Assign a new array to change them; a tab cannot take a built-in tab's id.
     */
    get ribbonAddIns(): readonly RibbonAddInTab[];
    set ribbonAddIns(value: readonly RibbonAddInTab[]);
    get showToolbar(): boolean;
    set showToolbar(value: boolean);
    get renderWarnings(): readonly string[];
    /** Package limits for subsequent drawing loads. Omitted fields use the core defaults. */
    get limits(): Partial<VisioPackageLimits> | undefined;
    set limits(value: Partial<VisioPackageLimits> | undefined);
    /**
     * Open a drawing. `fileName` names bytes or a blob in the title bar, as a File's own name does
     * (a host such as the Office suite opens stored bytes); without either the drawing is Drawing1.
     */
    load(source: VsdxSource, fileName?: string): Promise<void>;
    /**
     * Shows `bytes`, an edited copy of the open drawing, as a change of it (see
     * `ReplaceableContent`): the file keeps its name, storage and recovery data, the page, layer
     * visibility and zoom stay, and the drawing is left dirty. It is one undo step, except in a
     * drawing with macros, whose history starts afresh. A shared room merges it.
     */
    replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void>;
    /**
     * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
     * File > Open > OneDrive does: the drawing loads, is read-only when `file.canEdit` is false, and
     * Save routes to `file.storage` until another drawing loads. Rejects when the load fails.
     */
    openCloudFile(file: CloudOpenedFile): Promise<void>;
    /** Create a source-backed drawing and name only the accepted request. */
    createBlankDrawing(options?: CreateVsdxOptions): Promise<void>;
    /** Create a drawing from a File > New template (Blank Drawing, flowcharts, org chart). */
    createFromTemplate(template: VisioTemplateId): Promise<void>;
    /** Leave Visio's File backstage and return to the drawing. */
    closeBackstage(): void;
    /** Open Visio's File backstage at a page (Info by default); nothing while File is hidden. */
    openBackstage(page?: BackstagePage): void;
    /** Name of the last opened local file, or empty for bytes, models and closed drawings. */
    get fileName(): string;
    applyEdits(edits: readonly VisioEdit[]): Promise<void>;
    selectShapes(shapes: readonly VisioShapeSelection[]): void;
    selectAll(): void;
    clearSelection(): void;
    duplicateSelection(): Promise<void>;
    copySelection(): Promise<void>;
    cutSelection(): Promise<void>;
    pasteSelection(): Promise<void>;
    replacePlainText(pageId: string, shapeId: string, text: string): Promise<void>;
    undo(): Promise<void>;
    redo(): Promise<void>;
    cancelEdit(): void;
    exportVsdx(): ReturnType<ViewerController['exportVsdx']>;
    /** Saves the drawing with any edits from the VBA editor. */
    saveDrawing(): Promise<ReturnType<ViewerController['exportVsdx']>>;
    get macroSaveExtension(): string | undefined;
    get requiresSignatureCopy(): boolean;
    get requiresMacroCopy(): boolean;
    get requiresRecoveryCopy(): boolean;
    /** Acknowledge a save performed by the host. */
    markClean(): void;
    /** Start Visio's Presentation Mode on the current foreground page (F5). */
    startPresentation(): void;
    /** Leave Presentation Mode; the drawing window's page, zoom and selection are unchanged. */
    exitPresentation(): void;
    get presenting(): boolean;
    fit(): void;
    setLayerVisibility(pageId: string, layerId: string, visible: boolean | null): void;
    resetLayerVisibility(pageId?: string): void;
    /** Return a portable saved-display current-page snapshot without changing selection or downloading a file. */
    exportSvg(options?: SvgExportOptions): SvgExportResult;
    /** Prepare only the captured current drawing with saved display visibility. No frame, download, print dialog or state change. */
    createPrintSnapshot(options?: CurrentPagePrintSnapshotOptions): PrintSnapshot;
    destroy(): void;
    attributeChangedCallback(name?: string, _old?: string | null, value?: string | null): void;
    connectedCallback(): void;
    disconnectedCallback(): void;
}
export declare function registerVisioViewer(): void;
declare global {
    interface HTMLElementTagNameMap {
        'visio-viewer': VisioViewerElement;
    }
}
export {};
