import { chartSpaceFormatSource } from './chunk-3XKF7JBA.js';
import { chartColorScheme, chartBarSpacing } from 'ooxml-core/xlsx';

var XLSX_CHART_FILL_SLOT = "fill";
function workbookChartTheme(workbook) {
  let scheme = chartColorScheme(workbook.theme);
  return {
    scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
  };
}
var FILL_PARTS = ["chartArea", "plotArea", "title", "legend", "series"], xlsxFillsTarget = (target) => FILL_PARTS.includes(target.kind), xlsxSlotsFill = (kind) => kind !== "pattern" && kind !== "picture";
function xlsxChartFormatSource(chart, space, theme, target, resolveRange) {
  let source = chartSpaceFormatSource(space, {
    theme,
    pictures: true,
    ...resolveRange ? { resolveRange } : {}
  }), spacing = chartBarSpacing(chart);
  return {
    ...source,
    targets: chart.title ? source.targets : source.targets.filter((option) => option.target.kind !== "title"),
    seriesOptions: (seriesIndex) => {
      let view = source.seriesOptions?.(seriesIndex);
      return !view || view.chartType !== "bar" ? view : {
        ...view,
        gapWidth: view.gapWidth ?? spacing.barGapWidth,
        overlap: view.overlap ?? spacing.barOverlap,
        sliders: true
      };
    },
    ...target && xlsxFillsTarget(target) && xlsxSlotsFill(source.element(target).fill.kind) ? { slots: { fill: XLSX_CHART_FILL_SLOT } } : {},
    flat: true,
    picker: { key: "chartFormat.chartElement", fallback: "Chart element" }
  };
}

export { XLSX_CHART_FILL_SLOT, workbookChartTheme, xlsxChartFormatSource, xlsxFillsTarget, xlsxSlotsFill };
