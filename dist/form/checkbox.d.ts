import { OfficeUiCheckable } from './checkable.js';
/** `<office-ui-checkbox checked disabled value aria-label>`. */
export declare class OfficeUiCheckbox extends OfficeUiCheckable {
    static styles: import("lit").CSSResult[];
    protected readonly semantics = "checkbox";
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineCheckbox: import("../index.js").Definer;
