import { OfficeElement } from '../base.js';
export type OfficeDialogFooterVariant = 'secondary' | 'primary' | 'warning' | 'danger';
export interface OfficeDialogFooterAction {
    /** Stable id echoed back in the request event. */
    id: string;
    /** Translated label and accessible name. */
    label: string;
    variant?: OfficeDialogFooterVariant;
    /** A registered icon name (for example `trash`, `pencil`, `restore`, `print`, `check`). */
    icon?: string;
    disabled?: boolean;
    /** Work in flight: disabled, `aria-busy` and a spinner. */
    busy?: boolean;
    title?: string;
    /** `start` pins a tertiary action (Remove link, Reset all) to the left edge. */
    align?: 'start' | 'end';
    testId?: string;
}
export interface OfficeDialogFooterState {
    actions: readonly OfficeDialogFooterAction[];
}
/**
 * `<office-ui-dialog-footer>`: a dialog's action row (Cancel, OK, Apply...). Not a dialog shell.
 * Set `state`; each button emits `office-dialog-footer-request` `{ id }`. Buttons are keyed by
 * action id and patched in place, so focus survives state changes. `focusAction(id)`. Text arrives
 * already translated; the event name is a static field a product subclass may override.
 */
export declare class OfficeUiDialogFooter extends OfficeElement {
    static requestEvent: string;
    static testIdPrefix: string;
    static styles: import("lit").CSSResult[];
    private model;
    get state(): OfficeDialogFooterState;
    set state(value: OfficeDialogFooterState);
    /** Move keyboard focus to an action, for example the primary one when a dialog opens. */
    focusAction(id: string): void;
    private classes;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineDialogFooter: import("../index.js").Definer;
