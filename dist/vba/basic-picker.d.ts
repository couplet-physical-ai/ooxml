import type { BasicModuleSelection } from 'ooxml-core/vba/run';
import { OfficeElement } from '../controls.js';
type Entry = Required<BasicModuleSelection>;
/** No entry in an imported package is selected implicitly. The application
 * reads source only after a choice, and asks separately for permission to run. */
export declare class OfficeUiVbaBasicPicker extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    static properties: {
        entries: {
            attribute: boolean;
        };
        selection: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        busy: {
            type: BooleanConstructor;
        };
        forCopy: {
            attribute: boolean;
        };
        unavailable: {
            type: BooleanConstructor;
        };
    };
    entries: readonly Entry[];
    selection: ReadonlySet<Entry>;
    locale: string;
    busy: boolean;
    forCopy: boolean;
    unavailable: boolean;
    choose?: (selection: readonly Entry[]) => void;
    cancel?: () => void;
    constructor();
    connectedCallback(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineVbaBasicPicker: import("../index.js").Definer;
export {};
