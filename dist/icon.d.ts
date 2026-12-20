import { OfficeElement } from './base.js';
/** `<office-ui-icon name="check" label="Done">`: decorative unless `label` is set. */
export declare class OfficeUiIcon extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        name: {
            type: StringConstructor;
        };
        label: {
            type: StringConstructor;
        };
    };
    name: string;
    label: string;
    constructor();
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult;
}
export declare const defineIcon: import("./registry.js").Definer;
