import type { FontView } from 'ooxml-core/xlsx';
export interface TextMeasurer {
    /** Width in CSS pixels of `text` in a CSS font shorthand. */
    measure(text: string, font: string): number;
    /** Width at 100% zoom of `text` in a core font view (for `autoFitColumnWidth`). */
    measureFont(text: string, font: FontView): number;
    /** Natural canvas font box for mixed-run baseline alignment. */
    fontMetrics(font: string): {
        ascent: number;
        descent: number;
    } | undefined;
    /** Forgets every cached width and font box (after webfont faces arrived). */
    clear(): void;
}
export declare function estimateWidth(text: string, font: string): number;
export declare function createTextMeasurer(doc: Document | undefined): TextMeasurer;
