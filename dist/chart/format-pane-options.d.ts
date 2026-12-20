/**
 * The element-specific Options tab of a chart Format pane: Series Options,
 * Axis Options, Legend Options and Label Options.
 *
 * @module chart/format-pane-options
 */
import type { ChartFormatTarget } from 'ooxml-core/chart';
import type { ChartFormatSection } from './format-pane-types.js';
import type { ChartFormatSource } from './format-pane-view.js';
type OptionsSource = Pick<ChartFormatSource, 'seriesOptions' | 'axisOptions' | 'legendOptions' | 'labelOptions'>;
/** The Options tab's sections for `target`, or `undefined` when the target has no options. */
export declare function optionsSections(source: OptionsSource, target: ChartFormatTarget): ChartFormatSection[] | undefined;
export {};
