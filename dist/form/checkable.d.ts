import { OfficeElement } from '../base.js';
/**
 * Shared implementation of the two-state controls (checkbox, switch). `checked`, `disabled` and
 * `value` attributes and properties; Space (and Enter for the switch) toggles; `input` then
 * `change` bubble from the host; form-associated through ElementInternals where supported;
 * setting a property is silent.
 */
export declare abstract class OfficeUiCheckable extends OfficeElement {
    static formAssociated: boolean;
    static properties: {
        checked: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        value: {
            type: StringConstructor;
            converter: {
                fromAttribute: (value: string | null) => string;
            };
        };
    };
    checked: boolean;
    disabled: boolean;
    value: string;
    protected abstract readonly semantics: 'checkbox' | 'switch';
    private readonly internals;
    private defaultChecked;
    constructor();
    connectedCallback(): void;
    formResetCallback(): void;
    formDisabledCallback(disabled: boolean): void;
    private toggle;
    /** The host carries the semantics: role, state, tab stop and form value. */
    protected willUpdate(): void;
    /** The tick, shown through CSS when `checked`. */
    protected renderCheck(): import("lit").TemplateResult<1>;
}
