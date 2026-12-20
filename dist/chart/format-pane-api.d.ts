/**
 * The chart Format pane's neutral model, for products that build their own
 * source or apply its edits: descriptor types, the source and view contracts,
 * the model builder, the `ChartSpace` source and the field-to-intent mapping.
 *
 * @module chart/format-pane-api
 */
export type * from './format-pane-types.js';
export type * from './format-pane-view.js';
export { translateChartFormatText, hexForInput, type ChartFormatTranslate, } from './format-pane-common.js';
export { chartFormatPaneTitle, chartFormatTargetLabel, chartFormatTargetOptions, type ChartFormatDescribe, } from './format-pane-targets.js';
export { buildChartFormatModel, chartFormatSourceTabs, resolveChartFormatSourceTarget, } from './format-pane-model.js';
export { chartFormatFieldIntent, defaultPaneGradient, drawingColorFromHex, drawingGradientFrom, } from './format-pane-intent.js';
export { chartSpaceFormatSource, type ChartSpaceFormatSourceOptions } from './format-pane-space.js';
export { chartFormatLocale, chartFormatTranslator } from './format-pane-translate.js';
export { CHART_FORMAT_LOCALES, CHART_FORMAT_STRINGS, prefixChartFormatStrings, type ChartFormatLocale, } from './format-pane-locales/index.js';
