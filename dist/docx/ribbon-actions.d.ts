/**
 * The controls at the right end of Word's ribbon tab row: the Editing / Viewing selector, the
 * Comments toggle and Share, in that order, as Word 365 places them (Excel uses the same
 * `office-ui-ribbon-actions` element). They sit in the shared ribbon's `actions` slot; the title
 * bar keeps the quick access toolbar, the file name and "Tell me".
 */
import { type OfficeUiRibbonActions } from '../ribbon/ribbon-actions.js';
import { type EditorLocale } from './localization.js';
export interface RibbonActionsHandlers {
    setReadOnly(readOnly: boolean): void;
    toggleComments(): void;
    share(): void;
}
export interface RibbonActions {
    readonly element: OfficeUiRibbonActions;
    setReadOnly(readOnly: boolean): void;
    setCommentsOpen(open: boolean): void;
    /** Share reads pressed while a collaboration session is live. */
    setSharing(active: boolean): void;
    relocalize(locale: EditorLocale): void;
}
export declare function createRibbonActions(handlers: RibbonActionsHandlers): RibbonActions;
