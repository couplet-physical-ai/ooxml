import type { PropertyValues } from 'lit';
import { OfficeUiMessageDialog } from '../controls.js';
import { type VbaUiStrings } from './strings/index.js';
/**
 * `<office-ui-vba-inputbox>`: VBA's `InputBox`, the message dialog's prompt kind with VBA's
 * defaults: `heading` is the title (the host's application name when empty), `message` the
 * prompt and `value` the default text. OK and then Cancel are captioned from `locale` (and a `strings`
 * override). Emits `office-vba-inputbox-result` once with `{ confirmed, value }`: the typed text
 * for OK or Enter, and `""` for Cancel or Escape, which is what `InputBox` returns. Use
 * `showVbaInputBox` rather than creating it by hand.
 */
export declare class OfficeUiVbaInputBox extends OfficeUiMessageDialog {
    static resultEvent: string;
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
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
    };
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    constructor();
    /** OK comes before Cancel, as in VBA's InputBox. */
    protected get confirmFirst(): boolean;
    protected willUpdate(changed: PropertyValues<this>): void;
}
export declare const defineVbaInputBox: import("../index.js").Definer;
