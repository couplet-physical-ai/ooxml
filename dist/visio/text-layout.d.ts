import type { VisioTextRun } from 'ooxml-core/visio';
export interface TextLine {
    runs: VisioTextRun[];
    width: number;
    height: number;
}
export type MeasureText = (text: string, run: VisioTextRun) => number;
export interface TextLayoutLimits {
    maxCharacters: number;
    maxMeasurements: number;
    maxLines: number;
    maxFragments: number;
    maxShapeCharacters: number;
    maxShapeMeasurements: number;
    maxShapeLines: number;
    maxShapeFragments: number;
    maxCacheEntries: number;
}
export declare class TextLayoutBudgetError extends Error {
    constructor(message: string);
}
/** One bounded measurement cache and work budget per render; shape scopes share both. */
export declare class TextLayoutBudget {
    #private;
    readonly limits: Readonly<TextLayoutLimits>;
    private readonly cache;
    private readonly parent?;
    private constructor();
    static create(options?: Partial<TextLayoutLimits>): TextLayoutBudget;
    get characters(): number;
    get measurements(): number;
    get lines(): number;
    get fragments(): number;
    /** A shape may be omitted without consuming the rest of the page's budget. */
    forShape(): TextLayoutBudget;
    reserveCharacters(count: number): void;
    reserveLine(): void;
    reserveFragment(): void;
    private reserveMeasurement;
    measure(text: string, run: VisioTextRun, measure: MeasureText): number;
}
export declare const createTextLayoutBudget: (options?: Partial<TextLayoutLimits>) => TextLayoutBudget;
export declare const measureBrowserText: MeasureText;
/** Rendering-only greedy wrapping. Inject one budget across shapes to bound total UI-thread work. */
export declare function wrapText(runs: VisioTextRun[], width: number, measure?: MeasureText, firstLineIndent?: number, budget?: TextLayoutBudget): TextLine[];
