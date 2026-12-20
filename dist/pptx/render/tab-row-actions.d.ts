import type { TitleBarTranslate } from './title-bar-state.js';
/**
 * What the ribbon tab row's right end shows: Comments and Share, drawn by the shared
 * `office-ui-ribbon-actions` (as `pptx-ui-ribbon-actions`), the same element Word and Excel put
 * there. PowerPoint 365 has no editing-mode selector on the tab row, so none is drawn; Record
 * stays a pptx control placed before these.
 */
export interface TabRowActionsInput {
    translate: TitleBarTranslate;
    /** Comments is a feature the host left on and the editor is in a mode that edits slides. */
    showComments: boolean;
    commentsOpen: boolean;
    /** Comments on the current slide, shown as a badge. */
    commentCount?: number;
    /** Share is not hidden by the host (`hiddenActions` / customisation). */
    showShare: boolean;
    /** A collaboration session is connected. */
    isCollaborating: boolean;
    /** People connected, for Share's tooltip; a binding that does not know it leaves it out. */
    collaboratorCount?: number;
}
/** The shared element's properties, in the names it declares. */
export interface TabRowActionsViewState {
    commentsLabel: string;
    commentsTitle: string;
    commentsPressed: boolean;
    commentsCount: number;
    noComments: boolean;
    shareLabel: string;
    shareTitle: string;
    sharePressed: boolean;
    noShare: boolean;
}
export declare function buildTabRowActionsState(input: TabRowActionsInput): TabRowActionsViewState;
/**
 * The same state as attributes, for bindings that cannot set custom-element properties
 * (React 18) or that server-render: strings as they are, flags as `''` or absent.
 */
export declare function tabRowActionsAttributes(state: TabRowActionsViewState): Record<string, string | undefined>;
//# sourceMappingURL=tab-row-actions.d.ts.map