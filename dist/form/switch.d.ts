import { OfficeUiCheckable } from './checkable.js';
/**
 * `<office-ui-switch>`: same contract as the checkbox with `role="switch"`. It draws a real knob
 * element, so hosts and tests can measure and style it.
 */
export declare class OfficeUiSwitch extends OfficeUiCheckable {
    static styles: import("lit").CSSResult[];
    protected readonly semantics = "switch";
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineSwitch: import("../index.js").Definer;
