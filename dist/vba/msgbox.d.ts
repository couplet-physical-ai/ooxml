import { type TemplateResult } from 'lit';
import { OfficeUiMessageDialog, type OfficeMessageDialogResult } from '../controls.js';
import { type VbMsgBoxResultValue } from './msgbox-style.js';
import { type VbaUiStrings } from './strings/index.js';
/** The MsgBox result event's detail: the base result plus the `VbMsgBoxResult` chosen. */
export interface VbaMsgBoxResultDetail extends OfficeMessageDialogResult {
    /** `vbOK` (1) ... `vbNo` (7); 0 when the box was removed before anything was chosen. */
    button: VbMsgBoxResultValue | 0;
}
/**
 * `<office-ui-vba-msgbox>`: VBA's `MsgBox`, built on `<office-ui-message-dialog>` (the same modal
 * top-layer box, focus trap and focus return). `buttons` is MsgBox's `Buttons` argument (a
 * `VbMsgBoxStyle` sum): it picks the button set, the icon, the default button and the reading
 * order. `heading` is the title and `message` the prompt. Escape answers Cancel, or OK when OK is
 * the only button, and does nothing for Yes/No and Abort/Retry/Ignore; Enter presses the focused
 * (default) button. Emits `office-vba-msgbox-result` once with {@link VbaMsgBoxResultDetail}.
 * Captions come from `locale` (and a `strings` override). Use `showVbaMsgBox` rather than
 * creating it by hand.
 */
export declare class OfficeUiVbaMsgBox extends OfficeUiMessageDialog {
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
        buttons: {
            type: NumberConstructor;
        };
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
    };
    buttons: number;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    private answer;
    constructor();
    private get layout();
    /** Answer with `result`, the value of one of the box's buttons. */
    choose(result: VbMsgBoxResultValue): void;
    protected resultDetail(confirmed: boolean): VbaMsgBoxResultDetail;
    protected dismiss(reason: 'escape' | 'backdrop'): void;
    protected accept(): void;
    protected initialFocus(): HTMLElement | null;
    protected renderContent(title: string, body: string): TemplateResult;
}
export declare const defineVbaMsgBox: import("../index.js").Definer;
