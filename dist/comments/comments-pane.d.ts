import { type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
import { type OfficeComment, type OfficeCommentThread, type OfficeCommentsClassNames, type OfficeCommentsLabels } from './types.js';
/**
 * `<office-ui-comments-pane>`: Office's comments pane, one UX for Word, Excel and PowerPoint.
 * Threads show each comment's avatar initials, author, time and text, with Reply,
 * Resolve/Reopen, Edit (own comments, by `currentAuthor`) and Delete, under a new-comment box.
 * The pane never changes its threads: every action is an event and the product sets `threads`
 * again. Arrow keys, Home and End move between threads; Enter or Space (or a click) selects one
 * (`thread-select`) so the product can go to its anchor. Escape is left to the host.
 *
 * Properties: `threads`, `activeThreadId`, `readOnly` (controls shown but disabled),
 * `listOnly` (no composer, replies or actions: a navigation list), `closable`, `addDisabled`,
 * `currentAuthor`, `canResolve` and `canDelete` (host hooks; a control they refuse is left out),
 * `labels` (partial, English defaults), `classNames` (product hook classes),
 * `locale` (time formatting). Events (bubbling, composed): `comment-add` `{ text }`,
 * `comment-reply` `{ threadId, text }`, `comment-edit` `{ threadId, commentId, text }`,
 * `comment-delete` `{ threadId, commentId }`, `thread-resolve`, `thread-reopen` and
 * `thread-select` `{ threadId }`, `comments-close`.
 */
export declare class OfficeUiCommentsPane extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        threads: {
            attribute: boolean;
        };
        activeThreadId: {
            attribute: string;
            type: StringConstructor;
        };
        readOnly: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        listOnly: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        closable: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        addDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        currentAuthor: {
            attribute: string;
            type: StringConstructor;
        };
        canResolve: {
            attribute: boolean;
        };
        canDelete: {
            attribute: boolean;
        };
        labels: {
            attribute: boolean;
        };
        classNames: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
    };
    threads: readonly OfficeCommentThread[];
    activeThreadId: string | null;
    readOnly: boolean;
    listOnly: boolean;
    closable: boolean;
    addDisabled: boolean;
    currentAuthor: string | null;
    /** Whether a thread offers Resolve or Reopen; omitted, every thread does. */
    canResolve: ((thread: OfficeCommentThread) => boolean) | null;
    /** Whether a comment offers Delete; omitted, every comment does. */
    canDelete: ((thread: OfficeCommentThread, comment: OfficeComment) => boolean) | null;
    labels: Partial<OfficeCommentsLabels>;
    classNames: OfficeCommentsClassNames;
    locale: string | null;
    private focusedId;
    private editing;
    constructor();
    private get text();
    private get locked();
    /** The thread that takes Tab focus: the last one focused, else the active one, else the first. */
    private get rovingId();
    private card;
    /** Focus the current thread, or the new-comment box when there is none. */
    focus(options?: FocusOptions): void;
    /** Start composing even when the pane already has a selected thread. */
    focusComposer(): void;
    private submitNew;
    private submitReply;
    private startEdit;
    private stopEdit;
    private editConflict;
    private saveEdit;
    /** Ctrl+Enter (Cmd+Enter) posts from any box, like Office. */
    private onBoxKey;
    private onEditKey;
    private select;
    private onThreadClick;
    private onListKey;
    private renderActions;
    /** Use the plain text if the displayed runs are stale. */
    private commentBody;
    private renderComment;
    private renderThread;
    protected render(): TemplateResult<1>;
}
export declare const defineCommentsPane: import("../index.js").Definer;
