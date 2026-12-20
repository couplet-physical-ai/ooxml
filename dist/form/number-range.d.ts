interface NumberRangeOptions {
    label(): string;
    enabled?(): boolean;
    onPreview?(value: number | undefined): void;
}
/** Pair a native range with a number field, committing once through the field's change handler. */
export declare function createNumberRange(input: HTMLInputElement, options: NumberRangeOptions): {
    element: HTMLDivElement;
    cancel: () => void;
    refresh: () => void;
};
export {};
