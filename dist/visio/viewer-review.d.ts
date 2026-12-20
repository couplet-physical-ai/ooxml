import type { ViewerController, ViewerState } from './controller.js';
import type { VisioRibbonAction } from './ribbon-action.js';
import { ViewerComments } from './viewer-comments.js';
import { ViewerIssues } from './viewer-issues.js';
import { ViewerShapeReport } from './viewer-shape-report.js';
import { ViewerSubprocess } from './viewer-subprocess.js';
import { ViewerAccessibility } from './viewer-accessibility.js';
type Run = (action: () => Promise<void>, success: string) => void;
type ReviewAction = Extract<VisioRibbonAction, {
    type: 'review';
}>;
/** Review and Process tab commands: comments, shape reports, diagram checks and subprocesses. */
export declare class ViewerReview {
    private readonly root;
    readonly comments: ViewerComments;
    readonly issues: ViewerIssues;
    readonly report: ViewerShapeReport;
    readonly subprocess: ViewerSubprocess;
    readonly accessibility: ViewerAccessibility;
    constructor(root: ShadowRoot, viewport: HTMLElement, controller: ViewerController, announce: (message: string) => void, run: Run, commandHidden?: (id: string) => boolean);
    run(action: ReviewAction): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
export {};
