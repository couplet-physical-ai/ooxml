/**
 * chart-font.ts: the single pt -> px boundary for chart text.
 *
 * Core parses every chart font size in POINTS (`c:txPr` run sizes are stored
 * as `sz / 100`, e.g. `sz="1195"` -> 11.95 pt; see core's chart-axis-parser),
 * and that unit is part of core's public model: editors and inspectors read
 * and write points. The SVG chart view-model, however, lives in slide-pixel
 * space (96 dpi), where PowerPoint paints one point as 4/3 px. Rendering the
 * parsed number directly as `SvgText.fontSize` therefore drew ALL chart text
 * at 75% of its true size (issue #132).
 *
 * Every parsed chart font size must cross the pt -> px boundary exactly once,
 * at the moment it enters an `SvgText` descriptor, and that conversion lives
 * here. Do NOT convert in core (its unit is points by contract) and do NOT
 * convert again in a binding projector (the view-model is already px).
 *
 * The default constants are PowerPoint's chart text defaults expressed in px:
 * 10 pt body text (axis ticks, category labels, axis titles) and 9 pt data
 * labels.
 *
 * @module chart-font
 */
import type { PptxChartLegendTextStyle } from 'ooxml-core/pptx';
/** CSS pixels per typographic point (96 dpi / 72 dpi = 4/3). */
export declare const CHART_PX_PER_PT: number;
/**
 * Convert a chart font size parsed in points (core's unit) to slide-px for
 * `SvgText.fontSize`. E.g. 11.95 pt -> 15.93 px.
 */
export declare function chartFontPx(sizePt: number): number;
/**
 * PowerPoint's default chart body text size (10 pt) in slide-px (13.33):
 * axis tick labels, category labels, axis titles, and display-unit captions
 * fall back to this when the chart XML declares no explicit size.
 */
export declare const DEFAULT_CHART_TEXT_PX: number;
/**
 * PowerPoint's default data-label text size (9 pt) in slide-px (12): value /
 * category / percent labels attached to data marks fall back to this.
 */
export declare const DEFAULT_CHART_DATA_LABEL_PX: number;
/**
 * CSS `font-family` for chart text from its `a:latin` and `a:ea` faces.
 * PowerPoint draws CJK characters in the East Asian face and the rest in the
 * Latin one. Listing the Latin face first lets the browser fall through to the
 * East Asian face for characters the Latin face has no glyph for, which
 * approximates that split.
 *
 * Each face brings its substitutes (as shape text does), so a theme font that
 * is not installed, such as Calibri, falls back to a look-alike instead of the
 * browser's serif. Generic families go last: one in the middle would catch
 * CJK characters before they reach the East Asian face. Every name is quoted,
 * so a name such as `HY견고딕` does not invalidate the declaration.
 */
export declare function chartTextFontFamily(style: Pick<PptxChartLegendTextStyle, 'fontFamily' | 'eastAsiaFontFamily'> | undefined): string | undefined;
//# sourceMappingURL=chart-font.d.ts.map