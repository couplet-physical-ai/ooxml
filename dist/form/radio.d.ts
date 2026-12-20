import { OfficeElement } from '../base.js';
/**
 * Radio button with a native-like contract. Moved from pptx-viewer `pptx-ui-radio`. Radios
 * sharing a `name` in one tree and form are a WAI-ARIA radiogroup with one roving tab stop (the
 * checked radio, else the first enabled one). Arrows move, select and focus the next enabled
 * radio (wrapping), Home and End jump to the ends, Space selects. Checking programmatically
 * silently unchecks peers; only user activation emits `input` then `change`, on the radio that
 * becomes checked. Disabled radios are inert.
 */
export declare class OfficeUiRadio extends OfficeElement {
    static formAssociated: boolean;
    static styles: import("lit").CSSResult[];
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
        name: {
            type: StringConstructor;
            reflect: boolean;
        };
    };
    checked: boolean;
    disabled: boolean;
    value: string;
    name: string;
    private readonly internals;
    private defaultChecked;
    private scope;
    private autoNamed;
    constructor();
    get form(): HTMLFormElement | null;
    connectedCallback(): void;
    disconnectedCallback(): void;
    formResetCallback(): void;
    formDisabledCallback(disabled: boolean): void;
    /** Check this radio and, for user intent, announce it. No-op when already checked. */
    select(emit: boolean): void;
    /**
     * A custom element is not named by a wrapping `<label>` in every browser's accessibility
     * tree, so mirror the label text into `aria-label` unless the host named it.
     */
    private syncName;
    private peers;
    private onKey;
    /** The host carries the semantics: role, state, form value and the group's tab stop. */
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineRadio: import("../index.js").Definer;
