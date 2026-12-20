import type { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { RibbonAction } from './ribbon-action.js';
import type { EditorLocale } from './localization.js';
export interface EquationControllerHost {
    view(): EditorView | undefined;
    toolbar(): HTMLElement | undefined;
    reportError(error: Error): void;
}
export declare class EquationController {
    private readonly host;
    private locale;
    private session;
    private loading;
    constructor(host: EquationControllerHost);
    setLocale(locale: EditorLocale): void;
    private load;
    private fail;
    /** Alt+= inserts a new equation, as in Word. */
    plugins(): Plugin[];
    handle(action: RibbonAction): boolean;
    /** Shows the Equation tab and the equation editor while an equation is selected. */
    sync(focus?: boolean): void;
    reset(): void;
}
