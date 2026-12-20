/**
 * The controls at the right end of Excel's ribbon tab row: the Editing / Viewing selector, the
 * Comments toggle and Share, in that order, as Excel 365 places them. The shared
 * `office-ui-ribbon-actions` element draws them (Word uses the same one) in the shared ribbon's
 * `actions` slot; the title bar keeps the file name, search and the people in a shared session.
 */
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type OfficeUiRibbonActions } from '../ribbon/ribbon-actions.js';
import type { XlsxCollaborationState } from './collaboration-types.js';
export interface RibbonActionsHandlers {
    setReadOnly(readOnly: boolean): void;
    isHidden(id: string): boolean;
    /** Sharing state, for Share's pressed state; absent leaves it unpressed. */
    collaboration?(): XlsxCollaborationState;
}
export interface RibbonActions {
    readonly element: OfficeUiRibbonActions;
    /** Re-reads read-only, sharing and the comments pane state. */
    refresh(): void;
    relocalize(): void;
}
export declare function createRibbonActions(ctx: EditorContext, handlers: RibbonActionsHandlers): RibbonActions;
