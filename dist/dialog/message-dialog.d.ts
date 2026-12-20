import { type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
export type OfficeMessageDialogKind = 'alert' | 'confirm' | 'prompt';
export type OfficeMessageDialogTone = 'default' | 'danger';
export interface OfficeMessageDialogResult {
    /** True for the confirm button (or Enter); false for Cancel, Escape, the backdrop or removal. */
    confirmed: boolean;
    /** The input's text for a confirmed prompt; otherwise an empty string. */
    value: string;
}
/**
 * `<office-ui-message-dialog>`: the in-app replacement for `alert`, `confirm` and `prompt`. Use
 * the promise API (`confirmDialog`, `promptDialog`, `alertDialog`) instead of creating it by hand.
 * It is modal and always open while connected: `role="alertdialog"`, `aria-modal`, labelled by
 * the heading and described by the message. Focus moves in (to the input of a prompt, the confirm
 * button, or Cancel for the `danger` tone), is trapped with Tab and returns to the invoker when
 * the element is removed. Escape and the backdrop cancel, Enter confirms (a focused button keeps
 * its own meaning). It emits `office-message-dialog-result` once; removing it while open reports
 * a cancel. All text arrives translated from the caller.
 */
export declare class OfficeUiMessageDialog extends OfficeElement {
    static resultEvent: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        kind: {
            type: StringConstructor;
        };
        tone: {
            type: StringConstructor;
        };
        heading: {
            type: StringConstructor;
        };
        message: {
            type: StringConstructor;
        };
        confirmLabel: {
            type: StringConstructor;
            attribute: string;
        };
        cancelLabel: {
            type: StringConstructor;
            attribute: string;
        };
        inputLabel: {
            type: StringConstructor;
            attribute: string;
        };
        passwordPrompt: {
            type: BooleanConstructor;
            attribute: boolean;
        };
        value: {
            type: StringConstructor;
        };
        placeholder: {
            type: StringConstructor;
        };
    };
    kind: OfficeMessageDialogKind;
    tone: OfficeMessageDialogTone;
    heading: string;
    message: string;
    confirmLabel: string;
    cancelLabel: string;
    inputLabel: string;
    passwordPrompt: boolean;
    value: string;
    placeholder: string;
    private settled;
    private returnFocus;
    private readonly uid;
    constructor();
    connectedCallback(): void;
    disconnectedCallback(): void;
    private get input();
    /**
     * Show the box as a native modal `<dialog>`: it enters the top layer, so it sits above (and
     * takes over from) any other modal dialog the page has open, and the rest of the page goes
     * inert. Where `showModal` is missing the host's fixed overlay styling stands in.
     */
    private openModal;
    /** The control that takes focus when the dialog opens. */
    protected initialFocus(): HTMLElement | null;
    private focusInitial;
    /** A masked prompt returns its answer directly to the waiting caller.
     * Neither a public value property nor an event transports the password. */
    takePassword(): string;
    /** The result event's detail; a subclass adds its own fields. */
    protected resultDetail(confirmed: boolean): OfficeMessageDialogResult;
    /** Emit the result once; later calls (a second click, removal after a click) do nothing. */
    protected finish(confirmed: boolean): void;
    /** Escape, the native `cancel` and a press on the dim area outside the box: cancels. */
    protected dismiss(_reason: 'escape' | 'backdrop'): void;
    /** Enter outside a button: confirms. */
    protected accept(): void;
    private onKey;
    protected render(): TemplateResult<1>;
    /** The box's content: heading, message, the prompt's field and the buttons. */
    protected renderContent(title: string, body: string): TemplateResult;
    /**
     * Whether the confirm button comes before Cancel (in reading and Tab order), as in Windows
     * dialogs (`OK`, `Cancel`). The shared dialogs put Cancel first.
     */
    protected get confirmFirst(): boolean;
}
export declare const defineMessageDialog: import("../index.js").Definer;
