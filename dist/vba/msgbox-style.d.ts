/**
 * VBA's `MsgBox` arguments as data: the `Buttons` argument's bit fields (button set, icon,
 * default button, modality, alignment) decoded into what the dialog shows, and the values the
 * function returns. Numbers follow the VBA language reference (`VbMsgBoxStyle`, `VbMsgBoxResult`).
 *
 * @module vba/msgbox-style
 */
import type { VbaUiStringKey } from './strings/index.js';
/** `VbMsgBoxStyle` constants. */
export declare const VbMsgBoxStyle: {
    readonly vbOKOnly: 0;
    readonly vbOKCancel: 1;
    readonly vbAbortRetryIgnore: 2;
    readonly vbYesNoCancel: 3;
    readonly vbYesNo: 4;
    readonly vbRetryCancel: 5;
    readonly vbCritical: 16;
    readonly vbQuestion: 32;
    readonly vbExclamation: 48;
    readonly vbInformation: 64;
    readonly vbDefaultButton1: 0;
    readonly vbDefaultButton2: 256;
    readonly vbDefaultButton3: 512;
    readonly vbDefaultButton4: 768;
    readonly vbApplicationModal: 0;
    readonly vbSystemModal: 4096;
    readonly vbMsgBoxHelpButton: 16384;
    readonly vbMsgBoxSetForeground: 65536;
    readonly vbMsgBoxRight: 524288;
    readonly vbMsgBoxRtlReading: 1048576;
};
/** `VbMsgBoxResult` constants: what `MsgBox` returns. */
export declare const VbMsgBoxResult: {
    readonly vbOK: 1;
    readonly vbCancel: 2;
    readonly vbAbort: 3;
    readonly vbRetry: 4;
    readonly vbIgnore: 5;
    readonly vbYes: 6;
    readonly vbNo: 7;
};
export type VbMsgBoxResultValue = (typeof VbMsgBoxResult)[keyof typeof VbMsgBoxResult];
export type VbaMsgBoxIcon = 'critical' | 'question' | 'exclamation' | 'information';
export interface VbaMsgBoxButton {
    /** The caption's key in the VBA strings. */
    label: VbaUiStringKey;
    /** What `MsgBox` returns when it is chosen. */
    result: VbMsgBoxResultValue;
}
/** A decoded `Buttons` argument. */
export interface VbaMsgBoxLayout {
    buttons: readonly VbaMsgBoxButton[];
    icon: VbaMsgBoxIcon | null;
    /** Index into `buttons` of the default (first focused) button. */
    defaultIndex: number;
    /**
     * What Escape returns: Cancel when the set has one, OK for `vbOKOnly`, and null (Escape does
     * nothing) for `vbYesNo` and `vbAbortRetryIgnore`, as the Windows message box behaves.
     */
    escapeResult: VbMsgBoxResultValue | null;
    /** `vbMsgBoxRight`: text aligned to the end. */
    alignEnd: boolean;
    /** `vbMsgBoxRtlReading`: right-to-left reading order. */
    rtl: boolean;
    /** `vbMsgBoxHelpButton` was asked for; there is no help file to open, so no Help button is shown. */
    helpRequested: boolean;
}
/** Decode `MsgBox`'s `Buttons` argument (a `VbMsgBoxStyle` sum; non-integers are truncated). */
export declare function vbaMsgBoxLayout(style?: number): VbaMsgBoxLayout;
