import type { FileRecovery } from '../files/file-recovery.js';
import { type ReviewMarkup } from './review-balloons.js';
import { ProductVba } from '../vba/product.js';
import type { OnlineVideoSearchProvider } from './online-video-search.js';
import { SharedBuildingBlocks } from './building-blocks-shared.js';
import type { signature } from 'ooxml-core/opc';
import type { DocxDecoration, DocxFieldShading } from 'ooxml-core/docx/ui';
type PackageSigner = signature.PackageSigner;
import { type WordDesignPreferences } from './design-preferences.js';
import type { ContextMenu } from './context-menu.js';
import { type CloudFileProvider, type DocumentStorage } from 'ooxml-core/embedding';
import type { SurfaceHostActions } from './building-blocks-actions.js';
import type { RibbonAddInTab } from '../ribbon/add-in-tabs.js';
import { FormatDialogs } from './format-dialogs.js';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocumentModel } from 'ooxml-core/docx';
import type { loadDocument } from 'ooxml-core/docx/load';
import type { SearchPanelHandle } from './search-panel.js';
import { CollaborationSession } from './collaboration-session.js';
import { type DocxRoom } from './collaboration-room.js';
import type { EditorTheme, EditorThemeMode } from 'ooxml-core/docx/ui';
import type { EditorLocale } from './localization.js';
import type { PrintEditingBridge } from './print-editing.js';
import type { PrintFloats } from './print-float-selection.js';
import type { PrintLayoutController } from './print-layout-view.js';
import type { ReviewDisplayMode } from './review-display.js';
import type { ReviewController } from './review-controller.js';
import { ImageMediaCache } from './image-media.js';
import type { EditorChrome } from './editor-chrome.js';
import { type EditorHost } from './editor-host.js';
import { PartsController } from './parts-controller.js';
import { PageController } from './page-controller.js';
import { InsertController } from './insert-controller.js';
import { DirtyState } from 'ooxml-core/docx/ui';
import { PageTracker } from './page-sync.js';
import type { PageNavigator } from './page-navigator.js';
import type { HeadingNavigator } from './heading-navigator.js';
import type { DocxChartFormatPane } from './chart-format-pane.js';
import { ViewOptions } from './view-options.js';
import { ReadAloudSession } from './read-aloud-session.js';
import { DocxWebfonts } from './docx-webfonts.js';
import { type HostFontsOption } from '../fonts/host-fonts.js';
import type { MailingsController } from './mailings/controller.js';
import type { MailMergeEmailProvider } from './mailings/email-provider.js';
import type { MailMergeDataSource } from 'ooxml-core/docx/mail-merge';
export type LoadedDocument = Awaited<ReturnType<typeof loadDocument>>;
/** DOM pieces created by the shell once the element connects. */
export interface ShellParts {
    vbaNotices?: HTMLElement;
    toolbar?: HTMLElement;
    canvas?: HTMLElement;
    paper?: HTMLElement;
    searchPanel?: SearchPanelHandle;
    review?: ReviewController;
    chrome?: EditorChrome;
    printLayout?: PrintLayoutController;
    printEditing?: PrintEditingBridge;
    /** Detaches in-page header and footer editing. */
    printStoryEditing?: () => void;
    /** Detaches in-page footnote and endnote editing. */
    printNoteEditing?: () => void;
    /** Selection frame and gestures for floating pictures on the pages. */
    printFloats?: PrintFloats;
    /** Detaches read-only selection and keyboard navigation of the surface. */
    surfaceNavigation?: () => void;
    navigator?: PageNavigator;
    headings?: HeadingNavigator;
    /** The docked Format pane of the selected chart. */
    chartFormat?: DocxChartFormatPane;
    contextMenu?: ContextMenu;
}
/**
 * Mutable editor state and the controllers that share it. `<docx-editor>` is a thin facade over
 * this object; the shell, render, ribbon and chrome modules take it instead of reaching into the
 * element's private fields.
 */
export declare class EditorCore {
    readonly element: HTMLElement;
    readonly vba: ProductVba;
    recovery?: FileRecovery;
    model: DocumentModel;
    /** Tabs the host added after Word's own (`ribbonAddIns` of the element). */
    ribbonAddIns: readonly RibbonAddInTab[];
    view?: EditorView | undefined;
    loaded?: LoadedDocument | undefined;
    get requiresMacroCopy(): boolean;
    get requiresSignatureCopy(): boolean;
    /** Predict the format for Save As. The serialized package determines the final name. */
    get wordExtension(): NonNullable<LoadedDocument['packageExtension']>;
    loadGeneration: number;
    /**
     * Counts the documents shown: another file's, or a room's. An edited copy of the open one
     * (`replaceContent`) is the same file, and one still being read is not shown yet.
     */
    fileGeneration: number;
    /** Counts the edits, so content read meanwhile is never shown over one (`replaceContent`). */
    revision: number;
    loading: boolean;
    mailings?: MailingsController;
    mailMergeDataSource?: MailMergeDataSource | undefined;
    emailProvider?: MailMergeEmailProvider | false | undefined;
    /** The host's `readOnly` switch. A collaboration `viewer` role locks the editor on top of it. */
    hostReadOnly: boolean;
    /** True while `applyReadOnly` writes the `read-only` attribute. */
    reflectingReadOnly: boolean;
    private shownReadOnly;
    private shownHostReadOnly;
    /**
     * Effective: the host's switch, a `viewer` role, or `capabilities.edit` off. Assigning sets
     * the host's switch only, so nothing that assigns it can lift the other two.
     */
    get readOnly(): boolean;
    set readOnly(value: boolean);
    /** Applies the effective value to the view, controls and attribute. */
    applyReadOnly(): void;
    /** True while a collaboration `viewer` role holds the editor read-only. */
    get roleLocked(): boolean;
    /** Applies the effective value, then reports it when it or the host's switch changed. */
    reportReadOnly(change?: () => void): void;
    /** Joining or leaving a room can change the role lock: apply it and report a change. */
    roleChanged(): void;
    /** Set before mounting to render only the document surface. */
    surfaceOnly: boolean;
    /** Host-owned workflows for surface mode (link, find and replace, picture picker). */
    surfaceActions: SurfaceHostActions;
    /** Where File > Save and Open go instead of a download and the file picker (`storage`). */
    storage: DocumentStorage | undefined;
    wordDesignPreferences: WordDesignPreferences | undefined;
    onlineVideoHosts: readonly string[];
    /** The host's video search for Insert > Online Video (bring your own; none by default). */
    onlineVideoSearch: OnlineVideoSearchProvider | undefined;
    /** Building blocks shared by every document, kept in the host's `buildingBlocksStore`. */
    readonly buildingBlocks: SharedBuildingBlocks;
    /** The host's signing key for Sign (bring your own: a certificate and a sign function). */
    documentSigner: PackageSigner | undefined;
    /**
     * A document whose signatures verify opens read-only, as Word opens a signed document; Edit
     * Anyway lifts it after warning that editing removes the signatures.
     */
    signatureLocked: boolean;
    /** The tracking settings of the document as opened, which `forceTrackChanges.restoreOnSave` saves. */
    trackingAtOpen: Pick<DocumentModel, 'trackChanges' | 'trackFormatting'>;
    pendingWordDesign: Promise<void> | undefined;
    /** Cloud places File > Open offers next to this device (`fileProviders`). */
    fileProviders: readonly CloudFileProvider[];
    /**
     * The file opened from a cloud place: its storage replaces `storage` for this document and
     * `canEdit: false` locks the editor on top of the host's switch. Any other load clears it.
     */
    cloudFile: {
        storage: DocumentStorage;
        canEdit: boolean;
    } | undefined;
    /** Ends the cloud file (a new document loaded), lifting the lock it held. */
    endCloudFile(): void;
    locale: EditorLocale;
    reviewAuthor: string;
    theme: EditorThemeMode;
    themeColors?: Partial<EditorTheme> | undefined;
    appliedThemeVars: string[];
    reviewDisplayMode: ReviewDisplayMode;
    /** Review > Show Markup: whether formatting is marked and whose changes are. */
    reviewMarkup: ReviewMarkup;
    detachedState?: EditorState | undefined;
    pendingFileName?: string;
    readonly shell: ShellParts;
    readonly collab: CollaborationSession;
    /** The declarative `collaboration` property and the Yjs state reporting. */
    readonly room: DocxRoom;
    readonly inserts: InsertController;
    readonly formatDialogs: FormatDialogs;
    readonly imageMedia: ImageMediaCache;
    readonly host: EditorHost;
    readonly parts: PartsController;
    readonly pages: PageController;
    readonly viewOptions: ViewOptions;
    /** This editor's Read Aloud playback; the browser's one voice is shared with other editors. */
    readonly readAloud: ReadAloudSession;
    /** The `googleFonts` option and this editor's webfont `<link>`. */
    readonly webfonts: DocxWebfonts;
    /** The host's `fonts` option, and the faces it registered in this editor's document. */
    fontsOption: HostFontsOption;
    readonly hostFonts: import("../fonts/host-fonts.js").HostFonts;
    readonly dirtyState: DirtyState;
    readonly pageTracker: PageTracker;
    private wordText;
    constructor(element: HTMLElement);
    /**
     * Whether edits are recorded as tracked changes: the document's setting, tracked-changes
     * protection or `customization.forceTrackChanges`. The last holds whatever the document or a
     * collaboration room says, so a peer turning the room's setting off does not stop this editor.
     */
    recordsChanges(): boolean;
    /** File > Options > Display, Update fields before printing: run before printing and PDF export. */
    updateFieldsBeforePrint(): Promise<void>;
    contentWidth(): number;
    setReviewDisplay(value: ReviewDisplayMode): void;
    /** Toggles a Show Markup item (`formatting`, `all-reviewers` or `author:<name>`). */
    setReviewMarkup(value: string): void;
    /** The chart painter loaded after a chart was drawn as its frame: draw the charts again. */
    repaintCharts(): void;
    /** Review > Restrict Editing > Highlight the regions I can edit. */
    highlightEditableRegions: boolean;
    /** Each body field is one unit whose result cannot be edited (`atomicFields`). */
    atomicFields: boolean;
    /** Run formatting may change inside content-locked controls (`contentLockAllowsFormatting`). */
    contentLockAllowsFormatting: boolean;
    /** Print Layout shades the controls the reader can type in (`highlightEditableControls`). */
    highlightEditableControls: boolean;
    /** Print Layout shades fields: never, those the selection touches, or all (`fieldShading`). */
    fieldShading: DocxFieldShading;
    /** Classes Print Layout draws over a host's targets (`decorations`). */
    decorations: readonly DocxDecoration[];
    /** Starts or stops Review > Restrict Editing; saving writes it to settings.xml. */
    applyProtection(protection: DocumentModel['protection']): void;
    canEditBody(): boolean;
    /** The ribbon acts on an open header/footer/note editor, otherwise on the main text. */
    targetView(): EditorView | undefined;
    notifyChange(): void;
    markEditedOutsideBody(): void;
    scheduleCollaborationSend(): void;
    pendingCollaboration(): import("ooxml-core/docx/ui").StepBatch | null;
    applyTransaction(transaction: Transaction, remote?: boolean): void;
    private reportedSelection;
    /** `selection-change` when the body selection's automation positions or text changed. */
    private reportSelection;
    private reportedMode;
    /**
     * `mode-change` when the editing mode or the document view changed. The first state is only
     * recorded once a document is shown: the event reports changes, not the editor's start.
     */
    private reportMode;
    refreshControls(): void;
    /** Scrolling only changes page state, never formatting controls or document statistics. */
    refreshPageStatus(): void;
}
export {};
