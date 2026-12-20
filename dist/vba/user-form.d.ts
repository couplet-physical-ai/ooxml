import { nothing } from 'lit';
import type { VbaUserFormDesign } from 'ooxml-core/vba';
import type { VbaUserFormState } from 'ooxml-core/vba/run';
import { OfficeElement } from '../controls.js';
export type FormAction = {
    kind: 'input';
    name: string;
    value: string;
} | {
    kind: 'click';
    name: string;
} | {
    kind: 'hide';
};
/** A document's own form, with a fixed application heading above the supplied
 * caption. The macro can change text and visibility, never the dialog chrome. */
export declare class OfficeUiVbaUserForm extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    static properties: {
        design: {
            attribute: boolean;
        };
        model: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        action: {
            attribute: boolean;
        };
    };
    design: VbaUserFormDesign | null;
    model: VbaUserFormState | null;
    locale: string;
    action: ((action: FormAction) => Promise<void>) | null;
    constructor();
    connectedCallback(): void;
    disconnectedCallback(): void;
    protected updated(): void;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineVbaUserForm: import("../index.js").Definer;
