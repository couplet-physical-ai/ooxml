import { OfficeElement } from '../base.js';
/**
 * A ribbon checkbox row (View > Ruler, Gridlines): a labelled `office-ui-checkbox` sharing its
 * keyboard and focus behaviour. Moved from pptx-viewer `pptx-ui-ribbon-toggle`. Controlled:
 * `label`, `checked`, `disabled`, `title` and `command` attributes; user activation emits
 * `office-toggle` `{ command, checked }` (static `requestEvent`, `idAttribute` and `detailKey`
 * let a product subclass keep its published names). The host reflects the new state.
 */
export declare class OfficeUiRibbonToggle extends OfficeElement {
    static requestEvent: string;
    static idAttribute: string;
    static detailKey: string;
    /** The checkbox drawn inside; a product subclass may use its own aliased tag. */
    static checkboxTag: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        label: {
            type: StringConstructor;
        };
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
    };
    label: string;
    checked: boolean;
    disabled: boolean;
    /** `title` is a native attribute, so it is watched rather than declared as a property. */
    static get observedAttributes(): string[];
    constructor();
    attributeChangedCallback(name: string, old: string | null, value: string | null): void;
    /** Clicking the label text presses the checkbox, which is the only control that toggles. */
    private onLabelClick;
    private onChange;
    protected render(): import("lit").TemplateResult;
}
export declare const defineRibbonToggle: import("../index.js").Definer;
