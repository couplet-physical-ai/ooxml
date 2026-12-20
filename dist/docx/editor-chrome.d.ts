import type { DocumentView } from './document-views.js';
import type { DocumentModel } from 'ooxml-core/docx';
import { type CloudFileProvider, type CloudOpenedFile, type DocumentStorage } from 'ooxml-core/embedding';
import { type Backstage } from './backstage.js';
import type { BackstageHandlers } from './backstage-pages.js';
import type { BackstageOptions, BackstageOptionKey } from './backstage-options.js';
import { type FileCommand } from './file-commands.js';
import { type EditorLocale } from './localization.js';
import { type RibbonActions } from './ribbon-actions.js';
import { type StatusBar } from './status-bar.js';
import type { ResolvedWordCustomization, WordRegionContext } from './customization.js';
import { type ShareDialogHost } from '../dialog/share-controller.js';
import { type SignatureChrome } from '../notices/signature-chrome.js';
import { type SaveState, type TitleBar } from './title-bar.js';
import type { EditorPdfOptions } from './pdf/editor-pdf.js';
import type { PdfOptionsContext } from './pdf/pdf-options-form.js';
/** What the chrome needs from the editor element; keeps component.ts free of chrome details. */
export interface ChromeHost {
    element: HTMLElement;
    model(): DocumentModel;
    /** Changes when another file opens, not when the open one is edited or replaced in place. */
    fileGeneration?(): number;
    /** The serializer must remove an untrusted project. Leave the source and recovery data intact. */
    saveCopyOnly?(): boolean;
    wordExtension?(): 'docx' | 'docm' | 'dotx' | 'dotm';
    binaryCopyAvailable?(): boolean;
    ribbon(): HTMLElement | undefined;
    wordCount(): number;
    showWordCount(anchor: HTMLElement): void;
    locale(): EditorLocale;
    readOnly(): boolean;
    setReadOnly(readOnly: boolean): void;
    newDocument(): void;
    load(bytes: Uint8Array, fileName: string, cloud?: CloudOpenedFile): Promise<void>;
    save(kind?: 'document' | 'template' | 'doc'): Promise<Uint8Array>;
    /** The document as a PDF (File > Export > Create a PDF), with the Options step's choices. */
    exportPdf(options?: EditorPdfOptions): Promise<{
        bytes: Uint8Array;
    }>;
    /** What the PDF Options step can offer (current page, selection). */
    pdfContext?(): PdfOptionsContext;
    /** Host-owned storage for Save and Open, when the host set one. */
    storage?(): DocumentStorage | undefined;
    /** Cloud places File > Open offers next to this device. */
    fileProviders?(): readonly CloudFileProvider[];
    recovery?: BackstageHandlers['recovery'];
    print(): void;
    history(key: 'undo' | 'redo'): void;
    toggleComments(): void;
    /** Whether a collaboration session is live (Share then reads pressed). */
    collaborating(): boolean;
    /** The session the Share dialog starts, joins and stops (the element's `collaboration`). */
    share(): ShareDialogHost;
    /** The name the Share dialog suggests (the review author). */
    userName(): string;
    setViewMode(mode: DocumentView): void;
    setZoom(percent: number): void;
    reportError(error: Error): void;
    /** Mirrors the title bar's save state into `element.dirty`. */
    saveStateChanged?(state: SaveState): void;
    /** Editor options shown on File > Options. */
    options(): BackstageOptions;
    manageAddIns(): void;
    setOption(key: BackstageOptionKey, value: string): void;
    hiddenActions(): readonly string[];
    setHiddenActions(ids: string[]): void;
    /** The resolved host customisation (`customization` property). */
    customization(): ResolvedWordCustomization;
    /** The context of a host region (a File tab page). */
    regionContext(region: string): WordRegionContext;
    /** File > Info > Check for Issues: opens the Document Inspector. */
    inspectDocument?(): void;
}
export declare const DEFAULT_FILE_NAME = "Document1.docx";
/**
 * Title bar, ribbon tab-row actions (editing mode, Comments, Share), File tab/backstage, status
 * bar and the default browser file workflow.
 */
export declare class EditorChrome {
    private readonly host;
    readonly titleBar: TitleBar;
    readonly ribbonActions: RibbonActions;
    readonly backstage: Backstage;
    readonly statusBar: StatusBar;
    /** The signature badge (status bar) and load notice (under the ribbon). */
    readonly signatures: SignatureChrome;
    readonly fileInput: HTMLInputElement;
    /** File > Export > Create a PDF's Options step, loaded and added on first use. */
    private pdfOptions;
    private ribbon;
    private shareDialog;
    private _fileName;
    private sourceName;
    private state;
    constructor(host: ChromeHost);
    /** Adds the chrome around an existing frame: title bar first, status bar and backstage last. */
    mount(frame: HTMLElement, ribbon: HTMLElement): void;
    get fileName(): string;
    set fileName(value: string);
    get isDirty(): boolean;
    setSaveState(state: SaveState): void;
    setLocale(locale: EditorLocale): void;
    refresh(pageText: string, wordText: string): void;
    /** Re-applies the host customisation to the File tab, title bar and ribbon actions. */
    applyCustomization(): void;
    closeBackstage(): void;
    /** Runs a file command unless a host cancels the `file-command` event to handle it itself. */
    run(command: FileCommand, fileName?: string): Promise<void>;
    /** Asks for the PDF options, then downloads the PDF; Cancel exports nothing. */
    private exportPdf;
    private pdfOptionsDialog;
    /** True while a save is pending. */
    saving: boolean;
    /**
     * Saves to the host's storage when there is one, else downloads a copy. An edit made while the
     * save runs keeps the document dirty: the saved bytes do not contain it.
     */
    private saveDocument;
    /** Opens from the host's storage when it can open, else shows the file picker. */
    private open;
    /**
     * Loads a file chosen in a cloud place. It does not announce `file-command`: the host chose to
     * offer the place. A failed load keeps the File view open and reports the error.
     */
    openCloudFile(file: CloudOpenedFile): Promise<void>;
    private newDocument;
    private openSelectedFile;
}
