import type { EditorView } from 'prosemirror-view';
import type { RevisionFilter } from 'ooxml-core/docx';
import { type ReviewMarkup } from './review-balloons.js';
/** The Show Markup menu: Formatting, All reviewers and each reviewer, filled in as changes come. */
export declare function createShowMarkupMenu(): HTMLElement;
/** The Accept or Reject menu: all changes shown, and only the formatting changes. */
export declare function createResolveMenu(mode: 'accept' | 'reject'): HTMLElement;
/** The markup after choosing `value` in the Show Markup menu among `authors`. */
export declare function toggleReviewMarkup(markup: ReviewMarkup, value: string, authors: readonly string[]): ReviewMarkup;
/** The reviewers of the changes in `view`, in document order. */
export declare const reviewersOf: (view: EditorView) => string[];
/** The changes "All Changes Shown" resolves: the shown reviewers and kinds of change. */
export declare function shownChanges(markup: ReviewMarkup, authors: readonly string[]): RevisionFilter;
/** Marks the shown items of the Show Markup menu and lists the reviewers of the document. */
export declare function syncShowMarkupMenu(toolbar: HTMLElement, authors: readonly string[], markup?: ReviewMarkup): void;
