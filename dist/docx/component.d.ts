import type { DocumentModel, ReviewDisplayMode } from 'ooxml-core/docx';
import type { OnlineVideoSearchProvider } from './online-video-search.js';
import type { WordBuildingBlocksStore } from './building-blocks-shared.js';
import type { signature } from 'ooxml-core/opc';
type PackageSigner = signature.PackageSigner;
import { type WordDesignPreferences } from './design-preferences.js';
import type { CollaborationConfig, ClientReceiveResult, StepBatch } from 'ooxml-core/docx/ui';
import { type EditorTheme, type EditorThemeMode } from 'ooxml-core/docx/ui';
import type { DocxCollaborationOptions } from './collaboration-types.js';
import { EditorCore, type LoadedDocument } from './editor-core.js';
import { DocxEditorLifecycle } from './element-lifecycle.js';
import { type DocxEditorEventMap } from './events.js';
/**
 * Typed event overloads. Redeclaring the methods hides the inherited ones, so the standard DOM
 * event map and the string fallback are repeated here.
 */
export interface DocxEditorElement {
    addEventListener<K extends keyof DocxEditorEventMap>(type: K, listener: (this: DocxEditorElement, event: DocxEditorEventMap[K]) => unknown, options?: boolean | AddEventListenerOptions): void;
    addEventListener<K extends keyof HTMLElementEventMap>(type: K, listener: (this: DocxEditorElement, event: HTMLElementEventMap[K]) => unknown, options?: boolean | AddEventListenerOptions): void;
    addEventListener(type: string, listener: EventListenerOrEventListenerObject, options?: boolean | AddEventListenerOptions): void;
    removeEventListener<K extends keyof DocxEditorEventMap>(type: K, listener: (this: DocxEditorElement, event: DocxEditorEventMap[K]) => unknown, options?: boolean | EventListenerOptions): void;
    removeEventListener<K extends keyof HTMLElementEventMap>(type: K, listener: (this: DocxEditorElement, event: HTMLElementEventMap[K]) => unknown, options?: boolean | EventListenerOptions): void;
    removeEventListener(type: string, listener: EventListenerOrEventListenerObject, options?: boolean | EventListenerOptions): void;
}
export declare class DocxEditorElement extends DocxEditorLifecycle {
    get wordDesignPreferences(): WordDesignPreferences | undefined;
    set wordDesignPreferences(value: WordDesignPreferences | undefined);
    /** Host names of the video sites Insert > Online Video may embed; the command is hidden without any. */
    get onlineVideoHosts(): readonly string[];
    set onlineVideoHosts(value: readonly string[]);
    /**
     * The host's video search for Insert > Online Video (bring your own, none by default). Only the
     * words the user searches for are sent to it; `onlineVideoHosts` still decides what may embed.
     */
    get onlineVideoSearch(): OnlineVideoSearchProvider | undefined;
    set onlineVideoSearch(value: OnlineVideoSearchProvider | null | undefined);
    /**
     * The host's store for building blocks shared by every document (Word's Building Blocks.dotx).
     * Without one, Quick Parts are saved only in the document's glossary.
     */
    get buildingBlocksStore(): WordBuildingBlocksStore | undefined;
    set buildingBlocksStore(value: WordBuildingBlocksStore | null | undefined);
    /**
     * The host's signing key for Insert > Signature Line > Sign and double-clicking a signature
     * line: the signer's certificate and a function that signs bytes (Web Crypto, a token, a
     * server). The editor never reads a certificate store. Without one, signing is unavailable.
     */
    get documentSigner(): PackageSigner | undefined;
    set documentSigner(value: PackageSigner | null | undefined);
    /** Attributes mirrored to the editor's public properties. */
    static get observedAttributes(): string[];
    protected readonly core: EditorCore;
    private passwordPrompt;
    private readonly recovery;
    private readonly shellApi;
    /** Internal seams that in-repo tests reach for; not public API. */
    private get view();
    private get inserts();
    /**
     * Applies the attribute as it is now: a change made inside another element reaction is reported
     * late, after newer writes, and its own value would undo them.
     */
    attributeChangedCallback(name: string): void;
    get reviewAuthor(): string;
    set reviewAuthor(value: string);
    /** How tracked changes are displayed. Defaults to All Markup (`all`). */
    get reviewDisplay(): ReviewDisplayMode;
    set reviewDisplay(value: ReviewDisplayMode);
    /** File name shown in the title bar and used for downloads from the built-in File commands. */
    get fileName(): string;
    set fileName(value: string);
    /** `light`, `dark`, or `auto` (default, inherits the Office theme, then follows the OS). Reflected to the `theme` attribute. */
    get theme(): EditorThemeMode;
    set theme(value: EditorThemeMode);
    /** Token overrides applied as inline `--dve-*` custom properties on the host. */
    get themeColors(): Partial<EditorTheme> | undefined;
    set themeColors(value: Partial<EditorTheme> | undefined);
    get locale(): string;
    set locale(value: string);
    get documentModel(): DocumentModel | null;
    set documentModel(value: DocumentModel | null);
    /**
     * Applies `model` to the document shown as one change, where assigning `documentModel`
     * replaces the document: only the blocks that differ change (one transaction), the selection
     * is mapped through it, nothing scrolls, the user's own edits stay in the undo history (the
     * change itself is not in it), `document-change` and `dirty-change` follow as for an edit, and
     * the print layout keeps its page and zoom. The parts the body does not hold (styles,
     * numbering, sections, headers and footers, notes, settings) are the new model's. Content
     * control locks do not apply: the host fills locked controls. Before a document is shown,
     * while one loads, or when another guard refuses the change (Restrict Editing, a table whose
     * structure is locked), it does what assigning `documentModel` does. Throws while
     * collaborating.
     */
    applyDocumentModel(model: DocumentModel): void;
    get readOnly(): boolean;
    /** True when the document cannot be edited: this switch, a `viewer` role or `capabilities.edit` off. */
    set readOnly(value: boolean);
    /**
     * Shares the loaded document in a room while set; `null` leaves (see
     * `DocxCollaborationOptions`). A document loaded later is shared too: the editor leaves
     * before it is replaced and rejoins after. With `intent: 'join'` an empty room is never seeded.
     * Race: with the default `create`, two windows that open one empty room at the same moment both
     * seed it and the room holds both bodies, so give exactly one window `create` and the others
     * `join`. A room name is also the Word `documentId`: nothing verifies that every window
     * loaded the same source package. A viewer `user.role` blocks local edits (advisory).
     * Leaving keeps the content; a session the editor opened is destroyed, a host `session` is not.
     */
    get collaboration(): DocxCollaborationOptions | null;
    set collaboration(value: DocxCollaborationOptions | null | undefined);
    private stopAddIns;
    private stopChartPainter;
    private stopDiagramPreview;
    private leaving;
    private releasingFonts;
    connectedCallback(): void;
    disconnectedCallback(): void;
    load(input: Uint8Array | ArrayBuffer, fileName?: string): Promise<void>;
    /**
     * Shows `bytes`, an edited copy of the open document, as a change of it (see
     * `ReplaceableContent`): the file keeps its name, storage and recovery data, the selection and
     * scroll position stay, and the document is left dirty. The undo history starts afresh.
     */
    replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void>;
    private openBytes;
    setLoadedDocument(session: LoadedDocument): void;
    /** Join only after loading the authority's matching document snapshot and version. */
    startCollaboration(config: CollaborationConfig): void;
    getPendingCollaboration(): StepBatch | null;
    receiveCollaboration(batch: unknown): ClientReceiveResult['status'];
    /** Stopping with pending edits requires an explicit discard of the transport queue. */
    stopCollaboration(discardPending?: boolean): void;
    /** `document-load`: the document now shown is ready for the host. */
    private reportLoaded;
    private assertDocumentReplaceable;
    /** Swaps in a new model (and the session that produced it) and invalidates in-flight loads. */
    private replaceDocument;
}
declare global {
    interface HTMLElementTagNameMap {
        'docx-editor': DocxEditorElement;
    }
}
export declare function registerDocxEditor(): void;
export {};
