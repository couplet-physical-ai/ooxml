import { OfficeElement } from '../base.js';
/**
 * `<office-ui-task-pane>`: a docked task pane, as Office shows Format Shape or Shape Data. A
 * header with the `label` as its title and a close button (named by `close-label`, default
 * "Close <label>"), then the slotted body. The close button emits `office-pane-close`; the host
 * decides whether to hide the pane. The host is a `complementary` landmark named by the label.
 * Parts: `header` and `body`, for a product that lays the pane out differently (a wide pane
 * docked under the document, whose body does not scroll as a whole).
 */
export declare class OfficeUiTaskPane extends OfficeElement {
    static closeEvent: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        label: {
            type: StringConstructor;
        };
        closeLabel: {
            type: StringConstructor;
            attribute: string;
        };
    };
    label: string;
    closeLabel: string;
    constructor();
    focusHeading(): void;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTaskPane: import("../index.js").Definer;
