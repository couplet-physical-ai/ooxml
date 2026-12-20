/**
 * Review > Comments commands (Previous, Next, Delete, Delete Slide Comments, Delete All Comments)
 * as one framework-free runner every binding calls from its `command-request` handler.
 *
 * The binding supplies a {@link ReviewCommentsHost} (its slides, its current slide, a slide
 * navigator, a way to open its comments pane and one history-aware writer) and keeps the id of
 * the current comment; the runner decides what to do and returns the new current comment.
 *
 * @module render/review-comment-commands
 */
import type { PptxComment } from 'ooxml-core/pptx';
import type { SlideWithComments } from './comment-navigation.js';
/** One slide whose comment list changed. */
export interface SlideCommentsChange {
    slideIndex: number;
    comments: PptxComment[];
}
export interface ReviewCommentsHost {
    slides(): readonly SlideWithComments[];
    currentSlide(): number;
    goToSlide(slideIndex: number): void;
    /** Open the comments pane if it is closed (never toggles it shut). */
    ensureCommentsOpen(): void;
    /** Write the changed slides as ONE history entry. */
    applyComments(changes: readonly SlideCommentsChange[]): void;
    /** Where the comment rows render; defaults to the host document. */
    root?(): ParentNode | null;
}
export type ReviewCommentCommandId = 'review.comments.previous' | 'review.comments.next' | 'review.comments.delete' | 'review.comments.deleteSlide' | 'review.comments.deleteAll';
export declare const REVIEW_COMMENT_COMMAND_IDS: ReadonlySet<string>;
export declare function isReviewCommentCommand(id: string): id is ReviewCommentCommandId;
/** Comments on the current slide and in the whole deck, for the ribbon state. */
export declare function commentCounts(slides: readonly SlideWithComments[], currentSlide: number): {
    slide: number;
    total: number;
};
/**
 * Run `id`. Returns the id of the comment that is current afterwards (null when there is none),
 * or `undefined` when the command did nothing.
 */
export declare function runReviewCommentCommand(id: ReviewCommentCommandId, host: ReviewCommentsHost, activeId: string | null): string | null | undefined;
//# sourceMappingURL=review-comment-commands.d.ts.map