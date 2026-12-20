/**
 * The box PowerPoint draws around a chart data label, sized from the label
 * text's MEASURED width.
 *
 * COM ground truth (`DataLabel.Width/Height` of boxed pie labels in
 * `chart-pie-best-fit.pptx`, 12pt Calibri): the box is the text's advance
 * width plus 3pt of padding on each side, and one line box (ascent + descent
 * + line gap, 1.2207em for Calibri) plus 1.5pt above and below: "25" is
 * 18.16 x 17.65pt, "Cat 1" (two lines) 30.86 x 32.3pt. The width used to be
 * estimated as 0.52em per character, which is about right for digits but
 * off by a third for narrow or wide text.
 *
 * The width comes from a {@link ChartTextMeasurer}. By default that is a
 * shared `<canvas>` 2D context, which measures identically in all five
 * bindings; a host (or a test) can inject its own with
 * {@link setChartTextMeasurer}. Where there is no DOM (node, vitest's default
 * environment) the old per-character estimate is the fallback.
 *
 * @module chart-label-measure
 */
import type { SvgText } from './chart-svg-primitives.js';
/** The font a label paints with, as its `SvgText` carries it. */
export interface ChartTextFont {
    /** px */
    fontSize: number;
    fontFamily?: string;
    fontWeight?: 'normal' | 'bold';
    fontStyle?: 'normal' | 'italic';
}
/** Measures the advance width of `text` in px, or `undefined` when it cannot. */
export type ChartTextMeasurer = (text: string, font: ChartTextFont) => number | undefined;
/** COM: 3pt of padding left and right of the text. */
export declare const DATA_LABEL_PAD_X: number;
/** COM: 1.5pt of padding above and below the text. */
export declare const DATA_LABEL_PAD_Y: number;
/** One line box as a fraction of the font size (Calibri's win ascent + descent). */
export declare const DATA_LABEL_LINE_HEIGHT = 1.2207;
/**
 * Replace the text measurer (`undefined` restores the canvas default). Meant
 * for hosts that render charts somewhere a canvas cannot measure, and tests.
 */
export declare function setChartTextMeasurer(measurer: ChartTextMeasurer | undefined): void;
/**
 * The family part of a canvas `font` shorthand. A single face is quoted here;
 * a Latin and East Asian pair arrives as a quoted list already
 * (`chartTextFontFamily`).
 */
export declare function canvasFontFamily(fontFamily: string | undefined): string;
/** The old per-character estimate, kept as the no-DOM fallback. */
export declare function estimateChartTextWidth(text: string, fontSize: number): number;
/** The advance width of `text` in px: measured when possible, else estimated. */
export declare function measureChartTextWidth(text: string, font: ChartTextFont): number;
/** A label box's size in px: the widest line plus padding, by the line count. */
export declare function dataLabelBoxSize(label: SvgText): {
    w: number;
    h: number;
};
/** The rectangle PowerPoint draws around `label`, from its anchor and baseline. */
export declare function dataLabelBox(label: SvgText): {
    x: number;
    y: number;
    w: number;
    h: number;
};
//# sourceMappingURL=chart-label-measure.d.ts.map