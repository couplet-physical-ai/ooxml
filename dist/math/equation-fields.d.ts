export interface EquationDraft {
    omml: string;
    latex: string;
    display: boolean;
}
export interface EquationLabels {
    equation: string;
    source: string;
    display: string;
    preview: string;
    empty: string;
    invalid: string;
}
export declare function equationMarkup(latex: string, display: boolean): string | undefined;
/** Shared inputs and live MathML preview, mounted inside the product's existing modal. */
export declare function createEquationFields(doc: Document, options: {
    labels: EquationLabels;
    latex?: string;
    display: boolean;
    allowInline?: boolean;
    onChange?(value: EquationDraft | undefined): void;
    accept?(): void;
}): {
    element: HTMLDivElement;
    source: HTMLTextAreaElement;
    preview: HTMLDivElement;
    readonly draft: EquationDraft | undefined;
};
