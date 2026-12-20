type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
type Button = HTMLElement & {
    disabled: boolean;
};
export interface FieldSpec {
    name: string;
    label: string;
    /** A select lists choices; a text field accepts at most `maxLength` characters. */
    choices?: boolean;
    maxLength?: number;
    placeholder?: string;
    multiline?: boolean;
    /** A checkbox (read with `checked`) or a number field instead of text. */
    input?: 'checkbox' | 'number';
}
/**
 * A small form on the shared `office-ui-dialog` shell: labelled fields, an alert line and footer
 * buttons. Enter in a text field presses the first button. Document semantics stay with callers.
 */
export declare class InsertDialog {
    readonly dialog: Dialog;
    readonly error: HTMLElement;
    readonly fields: Map<string, HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>;
    readonly buttons: Map<string, Button>;
    constructor(root: ShadowRoot, className: string, heading: string, specs: readonly FieldSpec[], buttons: readonly string[], press: (button: string) => void);
    value(name: string): string;
    checked(name: string): boolean;
    /**
     * Replace a select's choices; the current value is kept as an extra choice when unknown.
     * `labels` names each value; `none: false` drops the leading empty choice.
     */
    choices(name: string, values: readonly string[], current: string, options?: {
        labels?: readonly string[];
        none?: boolean;
        noneLabel?: string;
    }): void;
    busy(value: boolean): void;
}
export {};
