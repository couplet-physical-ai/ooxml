/** Small builders for the ribbon's format dialogs (Font, Paragraph). Text stays English until localized. */
export declare function labelled<T extends HTMLElement>(label: string, control: T): HTMLLabelElement;
export declare function textInput(options?: {
    inputMode?: string;
}): HTMLInputElement;
/** A text input offering `values` through a native list (Word's editable drop-down). */
export declare function listInput(values: readonly string[]): {
    input: HTMLInputElement;
    list: HTMLDataListElement;
};
export declare function numberInput(min: number, max: number, step: number): HTMLInputElement;
export declare function selectOf(options: ReadonlyArray<readonly [value: string, label: string]>): HTMLSelectElement;
/** A checkbox row whose text is its accessible name. */
export declare function checkbox(label: string): {
    wrapper: HTMLLabelElement;
    input: HTMLInputElement;
};
export declare function fieldset(legend: string, ...children: HTMLElement[]): HTMLFieldSetElement;
export declare function row(...children: HTMLElement[]): HTMLDivElement;
export declare function dialogButton(label: string, primary?: boolean): HTMLButtonElement;
/** A tri-state checkbox: `null` shows the indeterminate mark (the selection mixes values). */
export declare function setTriState(input: HTMLInputElement, value: boolean | null): void;
/** A disabled control exposes the same reason to assistive technology and in its tooltip. */
export declare function setDisabledReason(control: HTMLButtonElement | HTMLInputElement | HTMLSelectElement, reason: string | undefined, title?: string): void;
