import { type ViewerEditState, type VsdxExportResult, type VisioGeometryExpectation } from 'ooxml-core/visio/ui';
import { type CancellableEditor } from './worker-editor.js';
import type { VisioCalloutStyle, VisioContainerStyle } from 'ooxml-core/visio';
import type { LegacyVsdEdit } from 'ooxml-core/visio/load';
import { type CreateVsdxOptions, type VisioDocument, type VisioEdit, type VisioPackageLimits } from 'ooxml-core/visio';
import { type ViewerClipboardState, type ViewerClipboardToken } from './clipboard-capture.js';
import { type CancellableClipboardCapture } from './worker-clipboard.js';
import { type ViewerCreationToken } from './creation-token.js';
import { type LayerVisibilityOverride } from './viewer-layers.js';
import { type VisioTemplateId } from 'ooxml-core/visio/ui';
import { type CancellableParser } from './worker-parser.js';
import type { DiagramTool } from './diagram-tool.js';
import type { ViewerEvents, VisioShapeSelection } from 'ooxml-core/visio/ui';
import { type TextSearchState } from 'ooxml-core/visio/ui';
import { type ViewerTextReplaceToken, type ViewerTextReplaceScope, type ViewerTextReplacementInput } from './replacement-token.js';
import { type VisioTextOccurrence, type VisioTextReplacePlan } from 'ooxml-core/visio/ui';
import type { TextEditCommitter, TextEditOutcome } from './text-edit-outcome.js';
export interface ViewerState {
    /** Host permission, independent of source-format editing support. */
    readonly canEdit: boolean;
    readonly document: VisioDocument | null;
    readonly edit: ViewerEditState;
    readonly pageIndex: number;
    readonly zoom: number;
    readonly loading: boolean;
    readonly error: Error | null;
    readonly search: TextSearchState;
    /** Viewer-only display overrides, independent of saved model and print policy. */
    readonly layerVisibilityOverrides: readonly LayerVisibilityOverride[];
    /** Backward-compatible primary selection, the first entry of selectedShapes. */
    readonly selectedShape: VisioShapeSelection | null;
    readonly selectedShapes: readonly VisioShapeSelection[];
    /** Prepared source selection availability for native clipboard gestures. Payload stays private. */
    readonly clipboard: ViewerClipboardState;
    /** The standalone canvas's active tool; it falls back to the pointer whenever editing stops. */
    readonly tool: DiagramTool;
}
/** Effective mutation availability shared by every diagram UI tool. */
export declare function canEditDiagram(state: Pick<ViewerState, 'canEdit' | 'edit'>): boolean;
type Parser = CancellableParser;
type EventListener = <K extends keyof ViewerEvents>(name: K, detail: ViewerEvents[K]) => void;
/** What differs between the open drawing and a shared package, when only page content does. */
export interface RemoteSourceChange {
    /** Ids of the pages whose content changed. */
    readonly pages: readonly string[];
}
/** Undo and redo of a shared drawing: they act on the local user's edits only. */
export interface SharedHistory {
    undo(): Promise<boolean>;
    redo(): Promise<boolean>;
    canUndo(): boolean;
    canRedo(): boolean;
}
export declare class ViewerController {
    #private;
    private readonly parser;
    private readonly listenerError;
    private readonly editor;
    constructor(parser?: Parser, listenerError?: (error: unknown) => void, editor?: CancellableEditor, clipboardCapture?: CancellableClipboardCapture);
    get state(): ViewerState;
    /** True once `destroy()` ran; most members then throw. */
    get destroyed(): boolean;
    /** Accepted document replacements, including the same object, invalidate captured artifacts. */
    get documentGeneration(): number;
    /** Accepted source/model replacements invalidate drafts; edit/undo/redo keep this source epoch. */
    get sourceGeneration(): number;
    subscribe(listener: (state: ViewerState) => void): () => void;
    /**
     * Whether editing is allowed: the host's `canEdit` and `readOnly` switches, a collaboration
     * `viewer` role and `capabilities.edit` all have to permit it, so none of them can undo another.
     */
    get canEdit(): boolean;
    set canEdit(value: boolean);
    /** The inverse of `canEdit`. True wins over `canEdit`; false only lifts its own restriction. */
    get readOnly(): boolean;
    set readOnly(value: boolean);
    /** Set by sharing while the collaboration role is `viewer`; independent of the host switches. */
    setRoleReadOnly(locked: boolean): void;
    /** Set by the `customization` property while `capabilities.edit` is off. */
    setCapabilityReadOnly(locked: boolean): void;
    /** Set while a drawing opened from a cloud place is read-only (the service or host policy). */
    setFileReadOnly(locked: boolean): void;
    /** Pick the canvas tool. A drawing tool needs edit permission and a source-backed drawing. */
    setTool(tool: DiagramTool): void;
    onEvent(listener: EventListener): () => void;
    /**
     * Run `hook` between parsing a drawing and showing it, while `loading` is still true (the
     * viewer waits there, bounded, for the webfonts the drawing draws). A hook that returns
     * nothing adds no wait; one that rejects is ignored. A newer load or `cancelLoad` wins.
     */
    setBeforeShow(hook: ((document: VisioDocument) => Promise<unknown> | undefined) | undefined): void;
    /**
     * Run `hook` with a file's bytes just before they are parsed (the viewer starts the drawing's
     * webfonts there, so they download during the parse). It must not keep the bytes; one that
     * throws is ignored.
     */
    setBeforeParse(hook: ((bytes: Uint8Array) => void) | undefined): void;
    setDocument(document: VisioDocument | null): void;
    setPage(index: number): void;
    setZoom(zoom: number): void;
    selectShape(shape: ViewerState['selectedShape']): void;
    /** Replace the ordered selection; hidden/missing targets and group descendants are omitted. */
    selectShapes(shapes: readonly VisioShapeSelection[]): void;
    toggleShapeSelection(shape: VisioShapeSelection): void;
    /** Select the current page's visible top-level shapes, excluding background-page content. */
    selectAll(): void;
    clearSelection(): void;
    /** Override one source-page layer for viewing. null restores its saved display flag. */
    setLayerVisibility(pageId: string, layerId: string, visible: boolean | null): void;
    /** Reset a source page, or all pages when omitted. Does not modify the document. */
    resetLayerVisibility(pageId?: string): void;
    /** Search does not change the page or selection until explicit result navigation. */
    setSearchQuery(query: string): void;
    selectSearchResult(index: number): void;
    nextSearchResult(): void;
    previousSearchResult(): void;
    /** Package limits for subsequently opened drawings. */
    limits: Partial<VisioPackageLimits> | undefined;
    load(bytes: Uint8Array | ArrayBuffer): Promise<void>;
    /** A fresh source-backed drawing shares load replacement and cancellation behavior. */
    createBlankDrawing(options?: CreateVsdxOptions): Promise<void>;
    /** A starter drawing from File > New shares the blank drawing's load path. */
    createFromTemplate(template: VisioTemplateId): Promise<void>;
    /** Reading bytes shares the same request epoch and error state as parsing them. */
    loadSource(read: () => Uint8Array | ArrayBuffer | Promise<Uint8Array | ArrayBuffer>): Promise<void>;
    cancelLoad(): void;
    destroy(): void;
    /** Replace one source-backed local plain-text target. Core decides target support. */
    replacePlainText(pageId: string, shapeId: string, text: string, mayCommit?: () => boolean): Promise<void>;
    /** Atomic source-backed edits. Core owns protection, dependency and target validation. */
    applyEdits(edits: readonly VisioEdit[], mayCommit?: () => boolean): Promise<void>;
    /** The mounted canvas registers how its inline text draft is committed; see `commitTextEdit`. */
    registerTextCommitter(committer: TextEditCommitter): () => void;
    /**
     * Commit the text being typed into a shape on the mounted canvas, so a host Save sees it. Resolves
     * after the edit completed (also one already being committed) with a typed outcome; with no draft
     * or no canvas it is `unchanged`. A draft of another document is never applied.
     */
    commitTextEdit(): Promise<TextEditOutcome>;
    /** True while `previewing` runs, so a caller that wraps edits can skip its own follow-up work. */
    get isPreviewing(): boolean;
    /**
     * Run `apply`, which asks for edits as usual (a gallery's pick handler, say), and hand the
     * drawing those edits would produce to `sink` instead of committing them: history, the saved
     * state and the selection are untouched. `sink` gets `undefined` when the edit is refused or
     * the drawing changed first. Edits are worked out on their own editor, so a preview never
     * cancels a real edit and a real edit never waits on one.
     */
    previewing(sink: (document: VisioDocument | undefined) => void, apply: () => void): void;
    /** Drop any preview in flight: its result will be ignored and its worker stopped. */
    cancelPreview(): void;
    captureTextReplaceToken(scope: ViewerTextReplaceScope): ViewerTextReplaceToken;
    isTextReplaceTokenCurrent(token: ViewerTextReplaceToken): boolean;
    /** Cancel only the pending application owned by this replacement token. */
    cancelTextReplace(token: ViewerTextReplaceToken): void;
    getTextReplaceOccurrences(token: ViewerTextReplaceToken, query: string): readonly VisioTextOccurrence[];
    planTextReplacement(token: ViewerTextReplaceToken, input: ViewerTextReplacementInput): VisioTextReplacePlan;
    selectTextReplaceOccurrence(token: ViewerTextReplaceToken, occurrence: VisioTextOccurrence, query: string): ViewerTextReplaceToken;
    applyTextReplacePlan(plan: VisioTextReplacePlan, token: ViewerTextReplaceToken): Promise<ViewerTextReplaceToken>;
    /** Gesture batches may only edit the captured current-page selection. */
    applySelectionEdits(edits: readonly VisioEdit[], expected?: VisioGeometryExpectation): Promise<void>;
    /** Capture an internal drawing intent before pointer movement or draft input. */
    captureCreationToken(pageId: string): ViewerCreationToken;
    isCreationTokenCurrent(token: ViewerCreationToken): boolean;
    /** Internal drawing adapter entry point: creation and its selection form one history edge. */
    applyCreationEdits(edits: readonly VisioEdit[], token: ViewerCreationToken): Promise<void>;
    /** Duplicate the current page selection as one source edit and selection history transition. */
    duplicateSelection(): Promise<void>;
    /** Group the selection, or ungroup one selected group, as one edit and selection transition. */
    groupSelection(operation: 'group' | 'ungroup'): Promise<void>;
    /** Insert > Container or Callout for the selection as one edit; the new part is selected. */
    insertDiagramPart(part: {
        kind: 'container';
        style: VisioContainerStyle;
        heading?: string;
    } | {
        kind: 'callout';
        style: VisioCalloutStyle;
    }): Promise<void>;
    captureClipboardToken(): ViewerClipboardToken;
    getPreparedClipboard(token: ViewerClipboardToken): string | null;
    prepareClipboardSelection(token: ViewerClipboardToken): Promise<string>;
    /** Called only after the DOM transport has successfully written the captured payload. */
    cutPreparedSelection(token: ViewerClipboardToken): Promise<void>;
    /** The supplied text must come from the current clipboard read, never an internal fallback. */
    pasteClipboardText(text: string, token: ViewerClipboardToken): Promise<void>;
    /** Number of undo steps kept (File > Options > Advanced); applies to the open drawing at once. */
    get undoLevels(): number | undefined;
    set undoLevels(levels: number | undefined);
    /**
     * While set (a shared drawing), undo and redo go to `history` instead of the package history,
     * and the edit state reports its stacks. Pass null to restore the package history.
     */
    setSharedHistory(history: SharedHistory | null): void;
    /** Re-reads the undo and redo availability of a shared history. */
    refreshHistory(): void;
    undo(): Promise<void>;
    /**
     * Adopt a package from a shared session as one undoable history step. Emits `document-change`
     * with kind `remote`, which a session must not publish back.
     */
    applyRemoteSource(bytes: Uint8Array, change?: RemoteSourceChange): Promise<void>;
    /** Adopt an AutoRecover snapshot only while the document is still editable and clean. */
    restoreRecovery(bytes: Uint8Array, current: () => boolean): Promise<void>;
    /**
     * Shows an edited copy of the drawing as one undoable edit of it: the page, layers and zoom
     * stay, and a shared room gets it as it gets any edit. `current` is asked once more just before.
     */
    replaceSource(bytes: Uint8Array, current: () => boolean): Promise<void>;
    redo(): Promise<void>;
    cancelEdit(): void;
    /**
     * Declare the current content saved, for hosts that persist `exportVsdx()` themselves. Clears
     * `edit.dirty` and emits `document-change` with `dirty: false` and kind `save`. Later edits
     * and undo steps are measured against this point.
     */
    markClean(): void;
    /** A binary copy is an export only. It cannot advance VSDX history. */
    exportLegacyText(pageId: string, shapeId: string, text: string): Promise<Uint8Array>;
    exportLegacyCopy(edits: readonly LegacyVsdEdit[]): Promise<Uint8Array>;
    exportVsdx(): VsdxExportResult;
}
export {};
