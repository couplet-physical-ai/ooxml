import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
export type OfficeDialogCloseReason = 'escape' | 'close-button' | 'backdrop' | 'api';
/** Cancelable: `preventDefault()` keeps the dialog open. */
export type OfficeDialogCloseEvent = CustomEvent<{
    reason: OfficeDialogCloseReason;
}>;
/**
 * Modal dialog shell. `open` and `heading` attributes, `dismissible` (default true; set
 * `dismissible="false"` to ignore Escape and backdrop). Default slot is the body, `slot="footer"`
 * holds actions. `role="dialog"`, `aria-modal`, labelled by the heading. Escape, the close button
 * and the backdrop emit a cancelable `office-dialog-close` and close unless prevented. Focus moves
 * in on open and returns to the previously focused element before `office-dialog-closed` fires.
 * While open, Tab and Shift+Tab stay inside and Escape works wherever focus has ended up; a nested
 * dialog takes both over.
 */
export declare class OfficeUiDialog extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        heading: {
            type: StringConstructor;
        };
        dismissible: {
            type: StringConstructor;
        };
        closeLabel: {
            type: StringConstructor;
            attribute: string;
        };
    };
    open: boolean;
    heading: string;
    dismissible: string | null;
    /** Name of the close button (English by default), so a product can translate it. */
    closeLabel: string | null;
    private returnFocus;
    /** Direction of the Tab press in progress, to catch a stop the walk did not predict. */
    private tabbing;
    constructor();
    show(): void;
    /** Programmatic close; still emits `office-dialog-close` (reason `api`). */
    close(): void;
    private requestClose;
    private get box();
    private get closeButton();
    /** The dialog's Tab stops, in the order Tab visits them. */
    private tabStops;
    private onOpen;
    private onClose;
    private register;
    private unregister;
    /** Keys pressed with focus outside the dialog reach it here. */
    private readonly onDocumentKey;
    /** A resize can move focus onto editor chrome with its own Escape shortcut. */
    private readonly onOutsideEscape;
    private readonly onDocumentKeyUp;
    /** A Tab that got past the walk (a stop it could not predict) is brought back in. */
    private readonly onDocumentFocus;
    private focusEnd;
    private onKey;
    private onTab;
    connectedCallback(): void;
    disconnectedCallback(): void;
    /** Focus moves in when the dialog opens (also when it connects open) and back when it closes. */
    protected updated(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineDialog: import("../index.js").Definer;
