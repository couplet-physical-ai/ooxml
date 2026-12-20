import type { EditorContext } from 'ooxml-core/xlsx/ui';
type El = HTMLElement;
declare const make: <K extends keyof HTMLElementTagNameMap>(ctx: EditorContext, tag: K, className?: string) => HTMLElementTagNameMap[K];
export declare const el: typeof make;
export declare const nextId: (prefix: string) => string;
/** A labelled control in one row: `<label>text</label><control>`. */
export declare function field<T extends El>(ctx: EditorContext, label: string, control: T): HTMLLabelElement;
export declare function textInput(ctx: EditorContext, value?: string, name?: string): HTMLInputElement;
export declare function numberInput(ctx: EditorContext, value: number, min: number, max: number, step?: number): HTMLInputElement;
export declare function textArea(ctx: EditorContext, value?: string, rows?: number): HTMLTextAreaElement;
/** A native select; option labels are English keys unless `raw` is set. */
export declare function select(ctx: EditorContext, options: ReadonlyArray<readonly [value: string, label: string]>, value?: string, raw?: boolean): HTMLSelectElement;
export declare function checkbox(ctx: EditorContext, label: string, checked?: boolean): {
    wrapper: HTMLLabelElement;
    input: HTMLInputElement;
};
/** A radio group; returns the wrapper and a getter / setter for the chosen value. */
export declare function radios(ctx: EditorContext, legend: string, options: ReadonlyArray<readonly [value: string, label: string]>, value: string): {
    element: HTMLFieldSetElement;
    get(): string;
    set(v: string): void;
    inputs: HTMLInputElement[];
};
export declare function fieldset(ctx: EditorContext, legend: string, ...children: El[]): HTMLFieldSetElement;
export declare function row(ctx: EditorContext, ...children: El[]): HTMLDivElement;
export declare function text(ctx: EditorContext, key: string, className?: string, vars?: Record<string, string | number>): HTMLParagraphElement;
/** A list box (`role="listbox"`) of options with keyboard selection; `raw` labels are shown as is. */
export declare function listBox(ctx: EditorContext, label: string, onChange?: (value: string) => void, onActivate?: (value: string) => void): {
    element: HTMLDivElement;
    setItems(items: ReadonlyArray<readonly [value: string, label: string]>, raw?: boolean): void;
    value(): string | undefined;
    select(value: string): void;
};
/** Accessible tabs (`role="tablist"`, arrow keys move between tabs). */
export declare function tabs(ctx: EditorContext, pages: ReadonlyArray<{
    id: string;
    label: string;
    panel: HTMLElement;
}>, initial?: string): {
    element: HTMLDivElement;
    show(id: string): void;
    current(): string;
};
export declare function panel(ctx: EditorContext, ...children: El[]): HTMLDivElement;
/** Marks a field invalid with a translated message, focusing it; returns undefined. */
export declare function invalid(ctx: EditorContext, control: HTMLElement, message: string, vars?: Record<string, string | number>): undefined;
export {};
