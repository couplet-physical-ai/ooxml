export interface EquationPreview {
    latex: string;
    markup: string;
}
/**
 * MathML (and LaTeX) for an equation's markup. With `placeholders`, empty arguments and an empty
 * equation show the dotted box an editor shows while they wait for input.
 */
export declare function equationPreview(omml: string, placeholders?: boolean): EquationPreview | undefined;
/** MathML comes only from the fixed-tag converter, which escapes equation text and formats. */
export declare function renderEquation(doc: Document, preview: EquationPreview, display: boolean, label: string): Element | undefined;
