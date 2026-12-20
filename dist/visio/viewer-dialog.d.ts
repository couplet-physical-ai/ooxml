export type ViewerDialogElement = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
type Button = HTMLElement & {
    disabled: boolean;
};
/**
 * A Visio command dialog on the shared `office-ui-dialog` shell: a body for the caller's
 * controls, an alert line and footer buttons. Document text is only ever set as text.
 */
export declare class ViewerDialog {
    readonly dialog: ViewerDialogElement;
    readonly body: HTMLElement;
    readonly error: HTMLElement;
    readonly buttons: Map<string, Button>;
    constructor(root: ShadowRoot | HTMLElement, className: string, heading: string, buttons: readonly string[], press: (button: string) => void);
    get open(): boolean;
    show(): void;
    close(): void;
    busy(value: boolean): void;
}
/** A labelled native checkbox or radio; `label` is plain text. */
export declare function choice(doc: Document, type: 'checkbox' | 'radio', name: string, value: string, label: string): {
    row: HTMLLabelElement;
    input: HTMLInputElement;
};
/** A fieldset with a plain-text legend. */
export declare function fieldset(doc: Document, legend: string, ...children: Node[]): HTMLFieldSetElement;
export {};
