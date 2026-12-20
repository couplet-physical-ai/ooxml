/**
 * PowerPoint's adapter for the shared chart Format pane: turns one edit of
 * `office-ui-chart-format-pane` (a field change, with its neutral
 * `ChartEditIntent`) into a new `PptxChartData`, via the core's pptx chart
 * format operations. `PptxChartData` is not a `ChartSpace` yet, so the field
 * id drives the mapping; it also covers the PowerPoint-only fields (pattern
 * and picture fills, effects, 3-D, text, the secondary axis) the neutral
 * intents do not. Returns `null` when the value is not
 * usable (an empty or out-of-range number), so the pane can repaint the
 * current value instead of committing.
 *
 * @module render/chart-format/chart-format-pane-edit
 */
import type { PptxChartData, PptxChartFormatTargetKey } from 'ooxml-core/pptx';
import type { ChartFormatEditDetail } from '../../../chart/format-pane.js';
import type { ChartFormatFieldValue } from './chart-format-pane-types.js';
/**
 * Apply one pane field change to `data` for the element `targetKey`, or
 * return `null` when the value cannot be applied.
 */
export declare function applyChartFormatField(data: PptxChartData, targetKey: PptxChartFormatTargetKey, field: string, value: ChartFormatFieldValue): PptxChartData | null;
/** Reset to Match Style for `targetKey`. */
export declare function resetChartFormatTarget(data: PptxChartData, targetKey: PptxChartFormatTargetKey): PptxChartData;
/** Applies an edit of the shared chart Format pane to `data`; `null` when it is refused. */
export declare function applyChartFormatEdit(data: PptxChartData, edit: Pick<ChartFormatEditDetail, 'target' | 'field' | 'value'>): PptxChartData | null;
//# sourceMappingURL=chart-format-pane-edit.d.ts.map