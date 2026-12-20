/**
 * The Fill & Line tab of a chart Format pane. Choices the element's source
 * cannot write (`support`) are left out rather than offered and refused.
 *
 * @module chart/format-pane-fill-line
 */
import type { ChartFormatTarget } from 'ooxml-core/chart';
import type { ChartFormatSection } from './format-pane-types.js';
import type { ChartFormatElementView, ChartFormatSource } from './format-pane-view.js';
export declare const ARROWS: Array<[string, string]>;
/** The Fill & Line tab's sections. */
export declare function fillLineSections(view: ChartFormatElementView, target: ChartFormatTarget, source?: Pick<ChartFormatSource, 'patternPresets' | 'slots'>): ChartFormatSection[];
