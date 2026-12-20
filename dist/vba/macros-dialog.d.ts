import { type PropertyValues } from 'lit';
import { OfficeElement } from '../controls.js';
import { type MacroOptionsDraft } from './macro-options.js';
import { type VbaUiStrings } from './strings/index.js';
import type { VbaMacroEntry, VbaMacrosModel } from './types.js';
/** The Macros dialog's events; each detail is {@link VbaMacrosEventDetail}. */
export declare const VBA_MACROS_EVENTS: {
    readonly run: 'office-vba-macro-run';
    readonly stepInto: 'office-vba-macro-step-into';
    readonly edit: 'office-vba-macro-edit';
    readonly create: 'office-vba-macro-create';
    readonly delete: 'office-vba-macro-delete';
    readonly optionsChange: 'office-vba-macro-options-change';
    readonly scopeChange: 'office-vba-macro-scope-change';
    readonly close: 'office-vba-macros-close';
};
export interface VbaMacrosEventDetail {
    /** The macro the name box names; null for `create` (a new name) and `scope-change`. */
    macro: VbaMacroEntry | null;
    /** The name box's text. */
    name: string;
    scope: string;
    /** `options-change` only: the new shortcut letter (`''` for none) and description. */
    shortcut?: string;
    description?: string;
}
/**
 * `<office-ui-vba-macros-dialog>`: the Macros dialog (Alt+F8), on `<office-ui-dialog>`. The list
 * is sorted by name, as Office lists it (a name two macros share shows qualified). Typing in the
 * Macro name box filters the list by prefix and selects the first match (a combobox: Up and Down
 * walk the list and put the macro's name in the box, Enter runs); "Macros in" picks the scope; the
 * description of the named macro shows below. Run, Edit, Create, Delete and Options... (shortcut
 * key and description) report what the user asked for; the host does it and updates `model`. Step
 * Into requires a host debugger and access to source. Every unavailable command with a
 * reason stays focusable and announces it. Delete asks first. Events: see
 * {@link VBA_MACROS_EVENTS}; any command closes the dialog except Delete and Options.
 */
export declare class OfficeUiVbaMacrosDialog extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        model: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
        typed: {
            state: boolean;
        };
        query: {
            state: boolean;
        };
        active: {
            state: boolean;
        };
        picked: {
            state: boolean;
        };
        draft: {
            state: boolean;
        };
    };
    open: boolean;
    model: VbaMacrosModel;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    typed: string;
    /** What the user typed last: it filters the list (picking a macro leaves it alone). */
    query: string;
    active: number;
    /** The entry chosen in the list: it stays the named macro while the box shows its name. */
    picked: VbaMacroEntry | null;
    draft: MacroOptionsDraft | null;
    /** The first Down after typing takes the selected first match rather than the one after it. */
    private soft;
    constructor();
    private get t();
    private get scope();
    private get sorted();
    private get named();
    private detail;
    protected willUpdate(changed: PropertyValues<this>): void;
    /** Focus the first field when the dialog or its Options dialog opens; keep the pick in view. */
    protected updated(changed: PropertyValues<this>): void;
    /** Restore the dialog's initial focus after its trust bar closes. */
    focusName(): void;
    private close;
    private command;
    private pick;
    private onInput;
    private onNameKey;
    private saveOptions;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineVbaMacrosDialog: import("../index.js").Definer;
