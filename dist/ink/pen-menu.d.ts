import { type InkPen } from 'ooxml-core/drawingml';
import { type InkPensLabels } from './pen-labels.js';
/** The nearest thickness choice of a pen, in millimetres. */
export declare function inkPenThicknessMm(pen: InkPen): number;
export interface PenMenuHost {
    labels: InkPensLabels;
    pen: InkPen;
    /** The pen's name, which names the dialog. */
    name: string;
    /** A thickness in the product's language. */
    mm(value: number): string;
    change(change: {
        color?: string;
        width?: number;
    }): void;
    /** Delete Pen is off for the last pen. */
    removable: boolean;
    remove(): void;
}
export declare function penMenu(host: PenMenuHost): import("lit").TemplateResult<1>;
