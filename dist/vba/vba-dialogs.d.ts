/**
 * Promise APIs for VBA's modal functions, for a macro session to await: `showVbaMsgBox` resolves
 * MsgBox's return value and `showVbaInputBox` InputBox's text. They share the app's message
 * dialog queue, so a macro's boxes and the app's own confirmations never overlap.
 *
 * @module vba/vba-dialogs
 */
import { type MessageDialogHost } from '../controls.js';
import type { VbMsgBoxResultValue } from './msgbox-style.js';
import { type VbaUiStrings } from './strings/index.js';
interface VbaBoxOptions {
    /** The prompt; newlines are kept. */
    prompt: string;
    /** The title bar text; the host's application name (or "Visual Basic") when omitted. */
    title?: string;
    /** Display locale of the captions (OK, Cancel, Yes...). */
    locale?: string;
    strings?: Partial<VbaUiStrings>;
    signal?: AbortSignal;
}
export interface VbaMsgBoxOptions extends VbaBoxOptions {
    /** MsgBox's `Buttons` argument, a `VbMsgBoxStyle` sum (`vbYesNo + vbQuestion`). Default 0. */
    buttons?: number;
}
export interface VbaInputBoxOptions extends VbaBoxOptions {
    /** The text the box starts with (InputBox's `Default`). */
    defaultValue?: string;
}
/** What an InputBox answered: `cancelled` tells Cancel from OK with an empty box. */
export interface VbaInputBoxAnswer {
    cancelled: boolean;
    value: string;
}
/**
 * Show VBA's MsgBox in `host` (see `MessageDialogHost`) and resolve its return value: `vbOK` (1)
 * ... `vbNo` (7). Resolves 0 when there is no DOM, or when the box is removed unanswered (a
 * session that stops a macro removes it), so the caller can end the macro.
 */
export declare function showVbaMsgBox(host: MessageDialogHost, options: VbaMsgBoxOptions): Promise<VbMsgBoxResultValue | 0>;
/** Show VBA's InputBox and resolve what was answered, telling Cancel apart. */
export declare function askVbaInputBox(host: MessageDialogHost, options: VbaInputBoxOptions): Promise<VbaInputBoxAnswer>;
/** Show VBA's InputBox and resolve its return value: the text for OK, `""` for Cancel. */
export declare function showVbaInputBox(host: MessageDialogHost, options: VbaInputBoxOptions): Promise<string>;
export {};
