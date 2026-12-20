import type { PptxChartAxisFormatting, PptxChartShapeProps } from 'ooxml-core/pptx';
import type { SvgLine, SvgText } from './chart-view-model.js';
/**
 * SvgText style for axis-driven chart text (tick labels, category labels,
 * captions). `axis.fontSize` is parsed in POINTS by core; it crosses the
 * pt -> px boundary exactly here (see chart-font.ts). `defaultFontSizePx` is
 * already px and defaults to PowerPoint's 10 pt chart text (13.33 px).
 */
export declare function chartAxisTextStyle(axis: PptxChartAxisFormatting | undefined, defaultFontSizePx?: number): Pick<SvgText, 'fontSize' | 'fill' | 'fontWeight' | 'fontFamily'>;
/**
 * Text style for a display-units caption (`c:dispUnitsLbl` /
 * ChartEx `cx:unitsLabel`), starting from the axis's own text style and
 * overriding with the label's distinct `txPr` when one was parsed (only a
 * ChartEx `cx:unitsLabel/cx:txPr` populates these fields today; classic
 * `c:dispUnitsLbl` has no run-font child of its own).
 */
export declare function unitsLabelTextStyle(axis: PptxChartAxisFormatting | undefined, baseStyle: Pick<SvgText, 'fontSize' | 'fill' | 'fontWeight' | 'fontFamily'>): Pick<SvgText, 'fontSize' | 'fill' | 'fontWeight' | 'fontFamily'>;
/**
 * Whether a chart line is set to no line (`a:ln/a:noFill`). An explicit colour
 * wins: picking one in the editor replaces the `a:noFill` when it is saved.
 */
export declare function isNoLine(shape: PptxChartShapeProps | null | undefined): boolean;
export declare function chartLineStyle(shape: PptxChartShapeProps | null | undefined, fallbackColor?: string, fallbackWidth?: number): Pick<SvgLine, 'stroke' | 'strokeWidth' | 'dashArray'>;
//# sourceMappingURL=chart-axis-style.d.ts.map