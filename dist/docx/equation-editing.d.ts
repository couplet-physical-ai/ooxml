import type { EditorView } from 'prosemirror-view';
import { type EquationInputFormat } from 'ooxml-core/math';
import { type EditorLocale } from './localization.js';
export interface EquationEditingHost {
    view(): EditorView | undefined;
    toolbar(): HTMLElement | undefined;
    locale(): EditorLocale;
    format(): EquationInputFormat;
    setFormat(format: EquationInputFormat): void;
    refresh(): void;
}
/** The galleries' and editor's styles, which load with them rather than with the editor. */
export declare function equationStyle(): HTMLStyleElement;
export declare class EquationEditingBox {
    private readonly host;
    readonly element: HTMLDivElement;
    readonly input: HTMLInputElement;
    private readonly status;
    /** Which equation of a display paragraph with several is shown ("Equation 2 of 3"). */
    private readonly counter;
    /** The equation of the paragraph being edited, and how many the paragraph holds. */
    private part;
    private parts;
    private pos;
    /** The markup this box last wrote or read, so edits from elsewhere (undo, collaboration) reload it. */
    private committed;
    /** How the equation is edited, or undefined when it is read-only. */
    private edit;
    private statusTimer;
    private frame;
    private observer;
    private observed;
    private readonly reposition;
    constructor(host: EquationEditingHost);
    get attachedAt(): number | undefined;
    /** Whether the box edits one equation of a display paragraph that holds several. */
    get inPart(): boolean;
    /** Whether the equation can be edited here; read-only ones keep their markup untouched. */
    get editable(): boolean;
    /** Whether the caret is in normal text, for the Normal Text toggle. */
    get normalText(): boolean;
    /**
     * Opens the box on the equation at `pos`, or brings it up to date with the document. `same`
     * says the selection is still on the equation the box is open on (its position may have moved
     * with edits elsewhere); the text is then reloaded only when the equation itself changed.
     */
    sync(view: EditorView, pos: number | undefined, focus: boolean, same?: boolean): void;
    /** The box's name, with the equation it edits when the paragraph holds several. */
    private label;
    detach(): void;
    private setStatus;
    /** The part to pass the core: only a paragraph with several equations is edited by part. */
    private target;
    private load;
    /** Moves the box to the previous or next equation of the paragraph; false at either end. */
    private movePart;
    /** The equation on screen: in Draft its typeset maths, in Print Layout the page selection. */
    private anchor;
    /** Puts the box under the equation; in Draft the equation makes room for it below. */
    private place;
    /** Builds the box's text up (or keeps it linear) and writes it to the equation. */
    commit(): boolean;
    /** Replaces the box's selection with `text` and selects its first placeholder. */
    insert(text: string): void;
    /** Normal Text: wraps the selection in normal text, or unwraps the normal text at the caret. */
    toggleNormalText(): void;
    /** Switches the input format, rewriting the box's text in the new notation. */
    setFormat(format: EquationInputFormat): void;
    /** Professional or Linear display for this equation. */
    setLinear(linear: boolean): void;
    private exit;
    private keydown;
}
export * from './equation-insertions.js';
