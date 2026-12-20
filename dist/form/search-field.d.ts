import { OfficeElement } from '../base.js';
/**
 * A single styled search input (title bar, recent files, panel filters). Moved from pptx-viewer
 * `pptx-ui-search`. `value`, `placeholder`, `disabled`, `aria-label` (defaults to the
 * placeholder) and `variant="titlebar"` (compact). `input` and `change` bubble from the host;
 * setting `value` is silent. Tokens: `--office-field-*`.
 */
export declare class OfficeUiSearch extends OfficeElement {
    static shadowRootOptions: {
        clonable?: boolean;
        customElementRegistry?: CustomElementRegistry | null;
        mode: ShadowRootMode;
        serializable?: boolean;
        slotAssignment?: SlotAssignmentMode;
        delegatesFocus: boolean;
    };
    static styles: import("lit").CSSResult[];
    static properties: {
        value: {
            type: StringConstructor;
        };
        placeholder: {
            type: StringConstructor;
            reflect: boolean;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        variant: {
            type: StringConstructor;
            reflect: boolean;
        };
    };
    value: string;
    placeholder: string | null;
    disabled: boolean;
    variant: string;
    /** `aria-label` names the inner input, so it is watched rather than declared as a property. */
    static get observedAttributes(): string[];
    constructor();
    attributeChangedCallback(name: string, old: string | null, value: string | null): void;
    private get input();
    focus(options?: FocusOptions): void;
    select(): void;
    private onInput;
    private onChange;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineSearchField: import("../index.js").Definer;
