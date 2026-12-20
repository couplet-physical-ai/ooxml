import { type VisioDiagramIssue } from 'ooxml-core/visio/ui';
import type { Translate } from './issues-text.js';
/** What the Issues window shows for one issue, apart from the issue itself. */
export interface IssueRow {
    issue: VisioDiagramIssue;
    page: string;
    ignored: boolean;
    /** Its rule was not run by the last check, so it is listed as it was saved. */
    saved: boolean;
}
/** The markup of the Issues window (Process > Check Diagram); `ViewerIssues` owns its state. */
export declare class IssuesPane {
    #private;
    private readonly root;
    readonly host: HTMLElement;
    readonly list: HTMLUListElement;
    readonly summary: HTMLParagraphElement;
    readonly showIgnored: HTMLInputElement;
    readonly ignoreIssue: HTMLButtonElement;
    readonly ignoreRule: HTMLButtonElement;
    readonly unchecked: HTMLDetailsElement;
    constructor(root: ShadowRoot);
    /** The wording that does not depend on the issues. */
    label(t: Translate): void;
    renderList(rows: readonly IssueRow[], selected: string | undefined, t: Translate): void;
    row(id: string): HTMLButtonElement | undefined;
}
