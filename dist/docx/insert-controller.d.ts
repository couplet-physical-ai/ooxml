import type { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocumentModel, PendingMediaPart } from 'ooxml-core/docx';
import { type LinkDialog } from './link-dialog.js';
import { type PictureDialog } from './picture-dialog.js';
import { type EditorField } from 'ooxml-core/docx/ui';
import { ShapeTool } from './shape-draw.js';
import { SmartArtSlot } from './smartart-slot.js';
import { EquationController } from './equation-controller.js';
import type { RibbonAction } from './ribbon.js';
import { type EditorLocale } from './localization.js';
import type { FormatDialog } from './font-dialog.js';
export interface InsertControllerHost {
    view(): EditorView | undefined;
    model(): DocumentModel;
    /** The editable content width in CSS pixels, used to fit inserted pictures. */
    contentWidth(): number;
    paper(): HTMLElement | undefined;
    toolbar(): HTMLElement | undefined;
    reportError(error: Error): void;
    /** Refreshes the ribbon and panes after a change that is not a document transaction. */
    refresh?(): void;
    /** Draws the Print Layout pages again after a view change, such as field codes shown. */
    relayout?(): void;
    /** The file's name as the host gave it, for FILENAME; undefined for an unnamed document. */
    fileName?(): string | undefined;
    /** Shared media hosts allocate immutable room-wide names and publish bytes before insertion. */
    newMediaPartName?(contentType: string): string;
    stageMedia?(partName: string, part: PendingMediaPart): void;
    /** The bytes of a media part of the document, in this session or loaded (Compress Pictures). */
    mediaBytes?(partName: string): Uint8Array | undefined;
}
/** Picture, link, character style and hidden-text commands shared by every editor instance. */
export declare class InsertController {
    private readonly host;
    readonly linkDialog: LinkDialog;
    readonly pictureDialog: PictureDialog;
    readonly pictureInput: HTMLInputElement;
    /** File chooser behind Picture Format > Change Picture > From a File. */
    readonly changeInput: HTMLInputElement;
    /** Picture Format > Compress Pictures, built on first use. */
    readonly compressDialog: FormatDialog;
    /** File chooser behind Bullets > Picture bullet. */
    readonly bulletInput: HTMLInputElement;
    /** Bytes for pictures inserted since the document was loaded; passed to save. */
    readonly pendingMedia: Map<string, PendingMediaPart>;
    /** The shape Insert > Shapes armed for the next drag on the page. */
    readonly shapeTool: ShapeTool;
    /** Insert > SmartArt, SmartArt Design and the SmartArt text pane (loaded on first use). */
    readonly smartArt: SmartArtSlot;
    /** Insert New Equation (Alt+=), the Equation tab and the in-place equation editor. */
    readonly equations: EquationController;
    private locale;
    private showHidden;
    private showMarks;
    private showGridlines;
    private showRuler;
    private showBookmarks;
    constructor(host: InsertControllerHost);
    /** Handles the actions this controller owns; returns false for everything else. */
    handle(action: RibbonAction): boolean;
    /** Ctrl+K opens the link dialog; Ctrl/Cmd+Click follows a link like Word. */
    plugins(): Plugin[];
    private runShapeAction;
    /** Update Field for `fields` of `view`, or for every field of the body. */
    updateFields(view: EditorView, fields?: readonly EditorField[]): Promise<void>;
    handleClick(view: EditorView, pos: number, event: MouseEvent): boolean;
    /** Media bytes for rendering: pictures inserted in this session first, then the loaded package. */
    media(partName: string, loaded?: ReadonlyMap<string, Uint8Array>): Uint8Array | undefined;
    reset(): void;
    setLocale(locale: EditorLocale): void;
    /** Word's Show bookmarks (File > Options > Advanced): brackets around each bookmark. */
    get bookmarksShown(): boolean;
    setShowBookmarks(show: boolean): void;
    /** Re-applies the hidden-text display state after the paper is rebuilt. */
    syncPaper(): void;
    /** The ruler sits above the page in the canvas while View > Ruler is on. */
    private syncRulerElement;
    private applyRulerChange;
    private setShowHidden;
    private insertSymbol;
    private insertIcon;
    private graphicsFill;
    private insertWordArt;
    private insertScreenshot;
    /** Change Picture to `file`, or to the picture on the clipboard. */
    private changePicture;
    private pictureChangeHost;
    private insertSelectedPicture;
    private applySelectedPictureBullet;
    /** Stages `file` as a new picture bullet and starts a list that uses it. */
    applyPictureBulletFile(file: File): Promise<boolean>;
    /** Stages `file` and inserts it at the selection; false when it could not be inserted. */
    insertPictureFile(file: File): Promise<boolean>;
    private insertPictureFiles;
}
