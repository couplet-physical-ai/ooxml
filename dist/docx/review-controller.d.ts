import { type ReviewMarkup } from './review-balloons.js';
import type { EditorView } from 'prosemirror-view';
import type { DocumentModel } from 'ooxml-core/docx';
import type { WordYjsCollaboration } from 'ooxml-core/docx/ui';
import { type CommentsPanelHandle } from './comments-panel.js';
import type { RibbonAction } from './ribbon.js';
import { type ResolvedWordCustomization } from './customization.js';
import { type ResolvedWordRevisionPolicy } from './revision-policy.js';
/** Narrow view of the host element `ReviewController` needs; keeps component.ts's own diff small. */
export interface ReviewHost {
    getModel(): DocumentModel;
    setModel(model: DocumentModel): void;
    getView(): EditorView | undefined;
    getReviewAuthor(): string;
    /** Review > Show Markup, which "All Changes Shown" follows. */
    getReviewMarkup?(): ReviewMarkup;
    getCollaborationIds(): ((kind: string) => string) | undefined;
    getYjs(): WordYjsCollaboration | undefined;
    canEditComments(): boolean;
    /** `customization.comments`, resolved; omitted, everyone may resolve and delete. */
    getCommentPolicy?(): ResolvedWordCustomization['comments'];
    /** `customization.revisions`, resolved; omitted, everyone may accept and reject. */
    getRevisionPolicy?(): ResolvedWordRevisionPolicy;
    notifyChange(): void;
    refresh(): void;
}
/** Owns comment add/reply/resolve/delete and tracked-change accept/reject/navigate/toggle commands. */
export declare class ReviewController {
    private host;
    readonly commentsPanel: CommentsPanelHandle;
    constructor(host: ReviewHost);
    get commentsOpen(): boolean;
    setLocale(locale: string): void;
    /**
     * Find's way to a comment: the caret goes to its thread's anchored text, so the Comments pane,
     * opened, marks that thread.
     */
    showComment(id: string): void;
    /** Moves the caret to the start of a thread's anchored text (the pane keeps focus). */
    private goToAnchor;
    private author;
    /** Whether `customization.comments.resolve` lets the current author resolve thread `id`. */
    mayResolve(id: string): boolean;
    /** Whether `customization.comments.delete` lets the current author delete comment `id`. */
    mayDelete(id: string): boolean;
    /**
     * Disables Review > Delete Comment when `customization.comments.delete` refuses the comment it
     * would delete (the first one at the selection). Runs after `refreshEditorControls`, which only
     * knows whether a comment is there.
     */
    syncCommentControls(toolbar: HTMLElement): void;
    /** Removes a comment, its replies and its anchored range in one go. */
    private deleteById;
    private updateComments;
    private addComment;
    handleReview(key: Extract<RibbonAction, {
        type: 'review';
    }>['key']): void;
    private policy;
    /** Accept or Reject: the change at the caret, when the policy lets this author resolve it. */
    private resolveOne;
    /** Accept or Reject All (shown, formatting): `own` keeps only the current author's changes. */
    private resolveAll;
    /** The changes Show Markup shows, for Accept and Reject All Changes Shown. */
    private shown;
    handleComments(key: 'toggle' | 'add' | 'delete' | 'previous' | 'next'): void;
}
