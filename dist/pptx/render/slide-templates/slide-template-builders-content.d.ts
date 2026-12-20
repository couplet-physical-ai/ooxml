/**
 * slide-template-builders-content.ts: builders for the content-heavy starter
 * slides: agenda, two-content, comparison, quote, timeline, and key metrics.
 * Layout is authored in EMU on the 16:9 reference canvas.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { SlideTemplateBuildContext } from './slide-template-types.js';
/** Agenda: numbered rows with divider rules. */
export declare function buildAgendaSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Two content: title band and two side-by-side content panels. */
export declare function buildTwoContentSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Comparison: two headed columns with accent headers. */
export declare function buildComparisonSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Quote: oversized quote mark, centred quote, attribution. */
export declare function buildQuoteSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Timeline: horizontal rule with four milestone markers. */
export declare function buildTimelineSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Key metrics: three stat tiles with a big accent value and a caption. */
export declare function buildKeyMetricsSlide(ctx: SlideTemplateBuildContext): PptxElement[];
//# sourceMappingURL=slide-template-builders-content.d.ts.map