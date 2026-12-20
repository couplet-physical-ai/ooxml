import { type PropertyValues } from 'lit';
import { OfficeElement } from '../../controls.js';
import { type VbaTranslate, type VbaUiStrings } from '../strings/index.js';
import type { VbaEditorModule, VbaEditorProject, VbaHighlighter } from '../types.js';
import type { OfficeUiVbaCodePane } from './code-pane.js';
import type { BottomTab } from './editor-bottom.js';
import { ImmediateLog } from './editor-immediate.js';
/** The editor's events and their details. */
export declare const VBA_EDITOR_EVENTS: {
    /** `{ module, source }` after each edit of a module's code (`source` is built when read). */
    readonly sourceChange: 'office-vba-source-change';
    /** `{ kind: 'standard' | 'class' }` */
    readonly insert: 'office-vba-module-insert';
    /** `{ module }`, after the user confirmed. */
    readonly remove: 'office-vba-module-remove';
    /** `{ module, name }`, a valid name no other module (and not the project) has. */
    readonly rename: 'office-vba-module-rename';
    /** `{ module, procedure }`: Run Sub (F5); `procedure` is the one the caret is in, or null. */
    readonly run: 'office-vba-run';
    readonly stepInto: 'office-vba-step-into';
    readonly pause: 'office-vba-pause';
    readonly reset: 'office-vba-reset';
    /** `{ text }`: a statement typed in the Immediate window (`?expr` prints), for the host to run. */
    readonly immediate: 'office-vba-immediate';
    readonly close: 'office-vba-editor-close';
};
/**
 * The VBA editor's state and behaviour: its properties, the module on show, focus, the keyboard
 * (F5, F6, Tab kept inside when modal), Run, Remove and Rename. `OfficeUiVbaEditor` draws it.
 */
export declare abstract class VbaEditorBase extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        project: {
            attribute: boolean;
        };
        active: {
            type: StringConstructor;
        };
        highlighter: {
            attribute: boolean;
        };
        running: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        modal: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        immediateDisabledReason: {
            type: StringConstructor;
            attribute: string;
        };
        note: {
            type: StringConstructor;
        };
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
        explorerOpen: {
            state: boolean;
        };
        tab: {
            state: boolean;
        };
        selected: {
            state: boolean;
        };
        nameDraft: {
            state: boolean;
        };
        nameError: {
            state: boolean;
        };
        sideWidth: {
            state: boolean;
        };
        bottomHeight: {
            state: boolean;
        };
        bottomOpen: {
            state: boolean;
        };
    };
    project: VbaEditorProject | null;
    active: string;
    highlighter: VbaHighlighter | null;
    running: boolean;
    modal: boolean;
    immediateDisabledReason: string;
    /** A one-line note the host shows under the toolbar (what macros cannot do here yet). */
    note: string;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    explorerOpen: boolean;
    tab: BottomTab;
    selected: string;
    nameDraft: string | null;
    nameError: string;
    sideWidth: number;
    bottomHeight: number;
    bottomOpen: boolean;
    protected opened: string[];
    protected returnFocus: HTMLElement | null;
    protected readonly immediateLog: ImmediateLog;
    /** Undo and redo availability as last drawn: a keystroke redraws the editor only when it changes. */
    protected history: string;
    constructor();
    protected get t(): VbaTranslate;
    protected get modules(): readonly VbaEditorModule[];
    protected module(id: string): VbaEditorModule | null;
    protected get editable(): boolean;
    /** The code pane of the module on show. */
    get codePane(): OfficeUiVbaCodePane | null;
    /** The Immediate window's lines, oldest first. */
    get immediateLines(): readonly string[];
    /** Add Debug.Print output; the window keeps the last `IMMEDIATE_LINES` (200) lines. */
    appendImmediate(text: string): void;
    clearImmediate(): void;
    /** Show a module's code: at a 1-based line when given, else where it was (the top at first). */
    openModule(id: string, line?: number, column?: number): void;
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(changed: PropertyValues<this>): void;
    disconnectedCallback(): void;
    protected restoreFocus(): void;
    protected run(): void;
    protected confirmRemove(): Promise<void>;
    protected commitName(): void;
    protected onKey(event: KeyboardEvent): void;
    protected debugShortcut(_event: KeyboardEvent): boolean;
    protected onCodeChange(event: Event): void;
    protected selectTab(tab: BottomTab): void;
}
