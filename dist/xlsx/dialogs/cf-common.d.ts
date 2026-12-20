import { type CellRange, type ConditionalOperator, type ConditionalRule, type DifferentialStyle, type TimePeriod } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** A rule operand as typed: `=...` is a formula, a number stays, other text becomes a literal. */
export declare function operand(text: string): string;
/** The text a stored operand shows in a field (formulas get their `=` back). */
export declare function operandText(formula: string | undefined): string;
/** Parses "A1:B2 C3" or "=$A$1:$B$2,C3" into ranges; undefined when any part is invalid. */
export declare function parseRefs(text: string): CellRange[] | undefined;
export declare const formatRefs: (ranges: CellRange[]) => string;
export declare const OPERATORS: ReadonlyArray<readonly [ConditionalOperator, string]>;
/** "A Date Occurring" periods in the order Excel's drop-down lists them. */
export declare const TIME_PERIOD_LABELS: ReadonlyArray<readonly [TimePeriod, string]>;
/** A one-line description of a rule, as the Rules Manager lists it. */
export declare function describeRule(ctx: EditorContext, rule: ConditionalRule): string;
/** The "AaBbCcYyZz" sample of a differential style (or a gradient for scales and bars). */
export declare function previewBox(ctx: EditorContext): {
    element: HTMLDivElement;
    show(rule: ConditionalRule | DifferentialStyle | undefined): void;
};
/** Opens Format Cells in differential mode; resolves the new style or undefined. */
export declare function customFormat(ctx: EditorContext, dxf: DifferentialStyle): Promise<DifferentialStyle | undefined>;
/** Whether a rule carries a differential style. */
export declare const hasStyle: (rule: ConditionalRule) => rule is Extract<ConditionalRule, {
    style: DifferentialStyle;
}>;
/** Whether a rule type supports Stop If True in the model. */
export declare const hasStopIfTrue: (rule: ConditionalRule) => rule is Extract<ConditionalRule, {
    stopIfTrue?: boolean;
}>;
