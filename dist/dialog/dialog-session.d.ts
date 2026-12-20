/** A modal command's lifecycle, independent of its fields, translations and document model. */
export interface DialogSessionOptions<T> {
    element: HTMLElement;
    confirm?: HTMLButtonElement | undefined;
    cancel?: HTMLElement | undefined;
    submit?(): T | undefined | PromiseLike<T | undefined>;
    /** Product cleanup and focus restoration run once, including dismissal during an async submit. */
    finish(result: T | undefined): void;
    error?(error: unknown): void;
    /** Word permits Enter from radio choices; other dialogs normally confirm only text fields. */
    enter?(event: KeyboardEvent): boolean;
}
export declare function createDialogSession<T>(options: DialogSessionOptions<T>): {
    result: Promise<T | undefined>;
    submit: () => void;
    close: (value?: T) => void;
    dispose: () => void;
};
