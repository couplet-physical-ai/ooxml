import { type PropertyValues } from 'lit';
import { OfficeElement } from '../../controls.js';
import { type VbaTranslate, type VbaUiStrings } from '../strings/index.js';
import type { VbaDiagnosticEntry, VbaHighlighter, VbaProcedureEntry } from '../types.js';
import { type CodeFindState } from './code-find.js';
import { type CodeHistoryStep, type VbaCodePaneMetrics } from './code-session.js';
export { VBA_CODE_CHANGE_EVENT, type VbaCodePaneMetrics } from './code-session.js';
/**
 * `<office-ui-vba-code-pane>`: one module's code window. A `<textarea>` holds the text (so typing,
 * selection, IME, clipboard and screen readers are the browser's own) under an overlay that draws
 * only the visible lines: line numbers, the host highlighter's tokens, squiggles under
 * `diagnostics` and find matches. An edit updates only the lines it touches, so a keystroke costs
 * the same in a 5,000-line module as in a 60-line one; a very long line is drawn plain, around the
 * visible columns. `value` is the source (its line endings are kept); a host write replaces it,
 * clears undo and puts the caret at the top. The Object and Procedure boxes go to an object's or a
 * procedure's code. Tab and Shift+Tab indent; Escape then Tab leaves the code. Ctrl+Z and Ctrl+Y
 * undo and redo, Ctrl+F finds and Ctrl+H replaces within the module, F3 finds again. Emits
 * `office-vba-code-change` `{ source }` after each edit (`source` is built when read).
 */
export declare class OfficeUiVbaCodePane extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        readOnly: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        label: {
            type: StringConstructor;
        };
        highlighter: {
            attribute: boolean;
        };
        diagnostics: {
            attribute: boolean;
        };
        debugLines: {
            attribute: boolean;
        };
        procedures: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
        find: {
            state: boolean;
        };
    };
    readOnly: boolean;
    label: string;
    highlighter: VbaHighlighter | null;
    diagnostics: readonly VbaDiagnosticEntry[];
    debugLines: import('./code-lines.js').CodeDebugLines | null;
    procedures: readonly VbaProcedureEntry[];
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    find: CodeFindState;
    private readonly session;
    private readonly tokens;
    private readonly keys;
    private readonly finder;
    private window;
    private columns;
    private readonly measure;
    private selection;
    private readonly last;
    constructor();
    /** The module's source, with the line endings it was given. */
    get value(): string;
    set value(source: string);
    get metrics(): VbaCodePaneMetrics;
    get canUndo(): boolean;
    get canRedo(): boolean;
    private get buffer();
    /** 1-based caret line and column. */
    get caret(): {
        line: number;
        column: number;
    };
    /** The procedure the caret is in, or null in the declarations. */
    get currentProcedure(): VbaProcedureEntry | null;
    get t(): VbaTranslate;
    get area(): HTMLTextAreaElement | null;
    /** The text as the textarea holds it (`\n` line ends). */
    get code(): string;
    /** Where each line of `code` starts. */
    get offsets(): readonly number[];
    focusCode(): void;
    /** Put the caret at a 1-based line and column, scroll it into view and focus the code. */
    reveal(line: number, column?: number, length?: number): void;
    private scrollToLine;
    /** Replace `start`..`end` with `insert` as one undo step and select `select` after it. */
    replace(start: number, end: number, insert: string, select?: readonly [number, number]): void;
    undo(): void;
    redo(): void;
    /** After every edit: note the selection, redraw and tell the host. */
    changed(history?: CodeHistoryStep): void;
    /** Remember the selection an input starts from. */
    noteSelection(): void;
    onScroll(): void;
    openFind(replace: boolean): void;
    findStep(back: boolean): void;
    /** Where the last selection started (the Find bar searches from it). */
    get anchor(): number;
    /** Select `at`..`end` and scroll it into view. */
    select(at: number, end: number): void;
    protected firstUpdated(): void;
    protected willUpdate(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineVbaCodePane: import("../../index.js").Definer;
