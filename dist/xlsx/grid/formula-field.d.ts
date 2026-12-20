import { type ColoredReference, type CellAddress } from 'ooxml-core/xlsx';
export interface FormulaField {
    readonly root: HTMLElement;
    readonly input: HTMLTextAreaElement;
    /** Sets the text (and caret) without firing input events. */
    setText(text: string, caret?: number): void;
    /** Repaints the backdrop from the current input value. */
    refresh(): ColoredReference[];
    references(): ColoredReference[];
}
export declare function createFormulaField(doc: Document, className: string, label: string, r1c1Base?: () => CellAddress | undefined): FormulaField;
