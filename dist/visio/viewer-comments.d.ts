import type { OfficeUiCommentsPane } from '../comments/comments-pane.js';
import type { ViewerController, ViewerState } from './controller.js';
export { visioCommentThreads } from './viewer-comment-threads.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Review comments: the shared comments pane in a side pane, comment markers on the canvas, and
 * the add, reply, edit, delete and resolve edits. The author is the shared Office profile name.
 */
export declare class ViewerComments {
    #private;
    private readonly root;
    private readonly viewport;
    private readonly controller;
    private readonly announce;
    private readonly run;
    readonly host: HTMLElement;
    readonly pane: OfficeUiCommentsPane;
    constructor(root: ShadowRoot, viewport: HTMLElement, controller: ViewerController, announce: (message: string) => void, run: Run);
    get open(): boolean;
    show(open?: boolean): void;
    /** Review > New Comment (or the page menu's Add Comment): open the pane at its new-comment box. */
    newComment(onPage: boolean): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
