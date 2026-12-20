import type { EditorView } from 'prosemirror-view';
import type { EquationInputFormat } from 'ooxml-core/math';
import { EquationEditingBox } from './equation-editing.js';
import type { EditorState } from 'prosemirror-state';
import type { RibbonAction } from './ribbon-action.js';
import { type EditorLocale } from './localization.js';
type EquationAction = Extract<RibbonAction, {
    type: 'equation';
}>;
export interface EquationSessionHost {
    view(): EditorView | undefined;
    toolbar(): HTMLElement | undefined;
    locale(): EditorLocale;
}
/**
 * Shows the tab while an equation is selected (switching to it as the selection enters one),
 * enables its commands when the document and the equation can be edited and reflects the input
 * format and whether Normal Text is on.
 */
export declare function syncEquationTab(toolbar: HTMLElement, state: EditorState, editable: boolean, status: {
    format: 'unicode' | 'latex';
    normalText: boolean;
    canEdit: boolean;
    /** Why Ink Equation cannot run (no recognizer), translated; undefined when it can. */
    inkUnavailable?: string | undefined;
    /** Ink Equation's tooltip while it can run, translated. */
    inkTitle?: string;
}): void;
export declare class EquationSession {
    private readonly host;
    /** The input format linear text is typed in; Word starts in Unicode. */
    format: EquationInputFormat;
    readonly box: EquationEditingBox;
    /** The equation the selection was on at the last sync, to focus the editor on entering one. */
    private lastPos;
    constructor(host: EquationSessionHost);
    handle(action: EquationAction): void;
    /** Shows the Equation tab and the equation editor while an equation is selected. */
    sync(focus?: boolean): void;
    private syncTab;
    reset(): void;
}
export {};
