import { type ChartEditIntent, type ChartFormatTarget } from 'ooxml-core/chart';
import type { ChartFormatFieldValue, ChartFormatSection } from './format-pane-types.js';
import type { ChartFormatSeriesOptionsView } from './format-pane-view.js';
export declare function chartAnalysisSections(series: ChartFormatSeriesOptionsView): ChartFormatSection[];
/** Converts only the selected analysis property, retaining other trendlines, bars and styles. */
export declare function chartAnalysisFieldIntent(series: ChartFormatSeriesOptionsView | undefined, target: ChartFormatTarget, field: string, value: ChartFormatFieldValue): ChartEditIntent | null | undefined;
