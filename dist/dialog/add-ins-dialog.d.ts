import { nothing } from 'lit';
import { OfficeElement } from '../base.js';
import { type OpenAddInsOptions } from '../ribbon/add-in-dialog.js';
/** On-demand Office Add-ins browser with local manifest review and a host-configured storefront. */
export declare class OfficeUiAddInsDialog extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    show(options: OpenAddInsOptions, restoreFocus: () => void): void;
    private restore;
    private get shell();
    disconnectedCallback(): void;
    private close;
    private pivot;
    private pivotKey;
    private upload;
    private resolve;
    private read;
    private confirm;
    private cancel;
    private change;
    private showError;
    private renderError;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineAddInsDialog: import("../index.js").Definer;
export declare function mountAddInsDialog(options: OpenAddInsOptions, restoreFocus: () => void, dialogParent: OpenAddInsOptions['host']): HTMLElement | undefined;
