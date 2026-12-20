import { type VisioDiagramIssue, type VisioRuleSetId } from 'ooxml-core/visio/ui';
import { type ViewerController, type ViewerState } from './controller.js';
import { IssuesPane } from './viewer-issues-pane.js';
import { OwnRuleSets } from './viewer-rule-sets.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Process > Check Diagram and the Issues window: the core's generic rules, then the rule sets the
 * drawing carries. An editable drawing keeps what its own rules found, and which of those issues
 * and rules are ignored, as Visio saves them; everything else lasts for this session.
 */
export declare class ViewerIssues {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly run;
    readonly pane: IssuesPane;
    readonly ruleSets: OwnRuleSets;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run);
    get host(): HTMLElement;
    get open(): boolean;
    get issues(): readonly VisioDiagramIssue[];
    get ignored(): ReadonlySet<string>;
    show(open?: boolean): void;
    toggleRuleSet(id: VisioRuleSetId): void;
    /** Check Diagram: the enabled generic rule sets at once, then the drawing's own in a worker. */
    check(): void;
    /** Ignore This Issue, or stop ignoring it: the selected issue. */
    ignore(ignored?: boolean): void;
    /** Ignore Rule, or stop ignoring it: the rule of the selected issue. */
    ignoreRule(): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
export {};
