import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
export interface OfficeProgressDialogState {
    open: boolean;
    /** Translated heading, which also names the dialog and its progress bar. */
    title: string;
    /** Percent done; rounded and clamped to 0..100. */
    progress: number;
    /** Translated status line under the bar, announced politely. */
    status: string;
    /** Translated name of the Cancel button (English by default). */
    cancelLabel?: string;
}
/**
 * `<office-ui-progress-dialog>`: the modal a long job (an export, a package, a save) shows while
 * it runs: a heading, a determinate `role="progressbar"`, a status line and Cancel. Set `state`
 * (text arrives translated). It is deliberately not dismissable: Escape and the backdrop do
 * nothing, so the job ends by finishing, failing or Cancel, which emits `office-progress-cancel`
 * for the host to abort and close it. Focus moves to Cancel when it opens, stays inside while it
 * is open and returns to where it was when it closes. The event name and test id prefix are static
 * fields a product subclass may override.
 */
export declare class OfficeUiProgressDialog extends OfficeElement {
    static cancelEvent: string;
    static testIdPrefix: string;
    static styles: import("lit").CSSResult[];
    private model;
    private wasOpen;
    private returnFocus;
    constructor();
    get state(): OfficeProgressDialogState;
    set state(value: OfficeProgressDialogState);
    private get cancelButton();
    private onKey;
    private onPress;
    private cancel;
    protected willUpdate(): void;
    protected updated(_changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineProgressDialog: import("../index.js").Definer;
