/**
 * The comments panel as one state owner for every binding: the new-comment draft and its
 * `@`-mentions per slide, the comment being edited per slide and its edit draft, the open reply
 * composer and each reply draft with its mentions, and the add, edit, delete, resolve and reply
 * commands that write a slide's comments back through the binding's undoable commit.
 *
 * The comment-array transforms were already shared (`comments-list`); the panels around them were
 * not, and four of five kept less state than React's: Vue, Angular and Svelte had one draft for the
 * whole deck (switching slides carried a half-typed comment onto the next slide) and no edit in
 * place, and only React anchored a new comment to the selected element. React's behaviour is the one
 * chosen: drafts and edits are kept per slide, a reply composer opens empty, and a draft for a
 * slide that was deleted is dropped.
 *
 * A binding keeps one controller per viewer (drafts outlive the panel), reads `getSnapshot()`
 * through its store adapter and keeps only its templates and its mention typeahead, which reports
 * the text and mentions to {@link CommentsPanelController.setDraft} and friends.
 *
 * @module render/controller/comments-panel-controller
 */
import type { PptxComment, PptxCommentMention, PptxSlide } from 'ooxml-core/pptx';
import type { PptxController } from './controller.js';
export interface CommentsPanelState {
    /** The new-comment draft of each slide, by slide id, exactly as typed. */
    readonly draftBySlideId: Readonly<Record<string, string>>;
    /** The `@`-mentions recorded in each slide's draft. */
    readonly draftMentionsBySlideId: Readonly<Record<string, readonly PptxCommentMention[]>>;
    /** The comment being edited on each slide, or null. */
    readonly editingIdBySlideId: Readonly<Record<string, string | null>>;
    /** The edit draft of each comment being (or last) edited, by comment id. */
    readonly editDraftById: Readonly<Record<string, string>>;
    /** The comment whose reply composer is open (one at a time), or null. */
    readonly replyingToId: string | null;
    /** Each reply draft, by parent comment id. */
    readonly replyDraftById: Readonly<Record<string, string>>;
    /** The `@`-mentions recorded in each reply draft. */
    readonly replyMentionsById: Readonly<Record<string, readonly PptxCommentMention[]>>;
}
export interface CommentsPanelControllerDeps {
    /** The deck as it is now. */
    slides(): readonly PptxSlide[];
    /** Whether the host allows edits; every command is refused otherwise. */
    canEdit(): boolean;
    /** The author written on a new comment or reply. */
    authorName(): string;
    /** The element a new comment is anchored to (the selection), if any. */
    selectedElementId?(): string | null | undefined;
    /** Replace the deck: one undoable step, marked dirty. */
    commit(slides: PptxSlide[]): void;
}
export interface CommentsPanelController extends PptxController<CommentsPanelState> {
    /** The new-comment draft changed. Omitted `mentions` keep the ones recorded so far. */
    setDraft(slideId: string, text: string, mentions?: readonly PptxCommentMention[]): void;
    /** Add the slide's draft as a comment; returns the new comment's id, or null. */
    add(slideIndex: number): string | null;
    remove(slideIndex: number, commentId: string): boolean;
    toggleResolved(slideIndex: number, commentId: string): boolean;
    /** Edit a comment (or a reply) in place, starting from its text. */
    startEdit(slideId: string, commentId: string): void;
    cancelEdit(slideId: string): void;
    setEditDraft(commentId: string, text: string): void;
    /** Save the edit draft (trimmed; a blank one is refused). */
    saveEdit(slideIndex: number, commentId: string): boolean;
    /** Open the reply composer under `commentId`, empty. */
    startReply(commentId: string): void;
    cancelReply(): void;
    setReplyDraft(commentId: string, text: string, mentions?: readonly PptxCommentMention[]): void;
    /** Post the reply draft under `commentId`; returns the reply's id, or null. */
    submitReply(slideIndex: number, commentId: string): string | null;
    /** Drop the drafts and edits of slides no longer in the deck (call when the deck changes). */
    pruneDrafts(): void;
}
export declare const INITIAL_COMMENTS_PANEL_STATE: CommentsPanelState;
/** Find a comment or a reply at any depth. */
export declare function findCommentInThread(comments: readonly PptxComment[], id: string): PptxComment | undefined;
/** `slides` with slide `slideIndex`'s comments replaced, every other slide untouched. */
export declare function replaceSlideComments(slides: readonly PptxSlide[], slideIndex: number, comments: PptxComment[]): PptxSlide[];
export declare function createCommentsPanelController(deps: CommentsPanelControllerDeps): CommentsPanelController;
//# sourceMappingURL=comments-panel-controller.d.ts.map