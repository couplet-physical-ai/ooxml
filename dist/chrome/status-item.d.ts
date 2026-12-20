import { OfficeElement } from '../base.js';
/**
 * One status entry: `label` and `value` attributes (textual, so assistive tech reads both).
 * With the `interactive` attribute it renders a button and emits `office-status-activate`
 * `{ id }` (`id` attribute) on click, Enter or Space; zoom or language pickers are examples.
 */
export declare class OfficeUiStatusItem extends OfficeElement {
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
        label: {
            type: StringConstructor;
        };
        value: {
            type: StringConstructor;
            reflect: boolean;
        };
        interactive: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
    };
    label: string;
    value: string;
    interactive: boolean;
    constructor();
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineStatusItem: import("../index.js").Definer;
