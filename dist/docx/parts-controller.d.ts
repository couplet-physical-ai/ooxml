import type { Block, DocumentModel, NoteSelection, ReviewDisplayMode } from 'ooxml-core/docx';
import type { FindStory } from 'ooxml-core/docx/ui';
import { type Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorHost } from './editor-host.js';
import { type HeaderFooterSlotName } from './header-footer-editor.js';
import { type ImageMediaCache } from './image-media.js';
import { type NoteKind } from './note-commands.js';
import type { HeaderFooterContext } from './header-footer-ribbon.js';
export interface PartsControllerHost extends EditorHost {
    images(): ImageMediaCache;
    /** Plugins shared with in-place editors (e.g. Ctrl+K). */
    plugins(): Plugin[];
    /** Where focus may go without closing an in-place editor: the ribbon and dialogs. */
    keepOpenWithin(): (Element | undefined)[];
    sectionIndex?(): number;
    refreshControls?(): void;
    reviewDisplayMode?(): ReviewDisplayMode;
    /** The model as last loaded or saved, whose note ids a conversion must not reuse. */
    savedModel?(): DocumentModel | undefined;
    /** Whether edits are recorded as tracked changes, in headers, footers and notes as in the body. */
    tracksChanges?(): boolean;
    /** `customization.forceTrackChanges`: formatting is recorded too, whatever the document says. */
    forcesTracking?(): boolean;
    /** The author tracked changes are recorded under. */
    reviewAuthor?(): string;
    /** Collision-resistant ids for recorded revisions (shared with a collaboration session). */
    revisionIds?(): ((kind: string) => string) | undefined;
}
/** Headers, footers, footnotes and endnotes around the continuous editing surface. */
export declare class PartsController {
    private readonly host;
    private headerEl?;
    private footerEl?;
    private notesEl?;
    private active?;
    private activeNote?;
    private closeActive?;
    private headerContext?;
    private shownSection;
    private renderingContext?;
    constructor(host: PartsControllerHost);
    private readonly reviewMode;
    /** Story previews show pictures from the body's media cache, so they share its URLs. */
    private readonly pictureUrl;
    /** Whether the previews repaint when the media cache refreshes (pictures arriving late). */
    private watchingMedia;
    /** Refresh appearance in place, retaining the active story's selection and history. */
    refreshReviewDisplay(): void;
    /** Re-renders the read-only previews (not an open story editor) from the current document. */
    private repaintPreviews;
    /** The in-place header/footer/note editor currently open, which the ribbon then targets. */
    activeView(): EditorView | undefined;
    /** Page-number insertion follows the first/even/default story currently being edited. */
    activeHeaderFooterSlot(): HeaderFooterSlotName | undefined;
    headerFooterContext(): HeaderFooterContext | undefined;
    /**
     * Edits a header or footer in place on a Print Layout page: `container` is that page's element.
     * The ribbon then targets it (Header & Footer tab) until it closes, which calls `closed`.
     */
    editOnPage(story: {
        container: HTMLElement;
        kind: 'headers' | 'footers';
        slot: HeaderFooterSlotName;
        sectionIndex: number;
        blocks: Block[];
        closed(): void;
    }): boolean;
    /**
     * Edits a footnote or endnote in place on a Print Layout page: `container` is the element the
     * note is drawn in. The ribbon targets the note until it closes (Escape, or focus leaving), which
     * calls `closed`. `opened` receives the editor so the caller can place the caret.
     */
    editNoteOnPage(story: {
        container: HTMLElement;
        kind: NoteKind;
        id: string;
        opened?(view: EditorView): void;
        closed(): void;
    }): boolean;
    /** Closes the open header, footer or note editor, leaving the body focused unless told not to. */
    closeOpenStory(focusBody?: boolean): void;
    closeHeaderFooter(canvas?: HTMLElement, paper?: HTMLElement): void;
    navigate(target: 'header' | 'footer' | 'previous' | 'next', canvas?: HTMLElement, paper?: HTMLElement): void;
    toggleLink(): void;
    private editorOptions;
    /** Header/footer typing and insertion use the body history; notes retain their local stack. */
    runHistory(key: 'undo' | 'redo'): boolean;
    usesBodyHistory(): boolean;
    syncSection(canvas?: HTMLElement, paper?: HTMLElement): void;
    /** Rebuilds the header/footer/note previews and wires in-place editing. */
    render(canvas: HTMLElement | undefined, paper: HTMLElement | undefined, keepEditor?: boolean): void;
    /** Inserts a footnote or endnote reference at the selection and opens the new note for typing. */
    insertNote(kind: NoteKind, canvas?: HTMLElement, paper?: HTMLElement): void;
    /** References > Convert Notes, or Convert to Endnote/Footnote on one note's reference. */
    convertNotes(selection: NoteSelection): void;
    /** Replaces one footnote's or endnote's blocks. */
    private updateNote;
    /** Applies header/footer edits to every section slot that shares the edited part. */
    private updateHeaderFooter;
    /** The footnote or endnote whose text editor is open, or undefined. */
    activeNoteStory(): {
        kind: NoteKind;
        id: string;
    } | undefined;
    /** The story key (`findStoryKey`) of the open header, footer or note editor. */
    activeStoryKey(): string | undefined;
    /**
     * Find's way into a story on the continuous surface: shows the header or footer's section (or
     * the note), opens its editor when editing is allowed and selects `from`..`to` in it.
     */
    showStory(story: FindStory, from: number, to: number, canvas?: HTMLElement, paper?: HTMLElement): void;
}
