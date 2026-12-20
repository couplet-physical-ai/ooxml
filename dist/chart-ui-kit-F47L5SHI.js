import { chartColorGallerySections, chartStyleGallerySection, chartQuickLayoutGallerySection } from './chunk-7WDGZQAW.js';
import './chunk-TTNA77S6.js';
import { chartColorScheme, chartStylePresetOf, chartTakesQuickLayout } from 'ooxml-core/xlsx';
import { activeChart } from 'ooxml-core/xlsx/ui';

function translated(ctx, section) {
  return {
    ...section.title === void 0 ? {} : { title: ctx.t(section.title) },
    columns: section.columns,
    tileWidth: section.tileWidth,
    tileHeight: section.tileHeight,
    items: section.items.map((item) => ({
      id: item.id,
      label: ctx.t(item.labelTemplate, item.labelParams),
      preview: item.previewSvg,
      applied: item.applied
    }))
  };
}
function chartColorGallerySections2(ctx) {
  let workbook = ctx.workbook(), selectedChart = activeChart(ctx);
  if (!workbook || !selectedChart) return [];
  let scheme = chartColorScheme(workbook.theme);
  return chartColorGallerySections(scheme, selectedChart.chart.colorPalette ?? 10).map(
    (section) => translated(ctx, section)
  );
}
var chartColorGalleryItems = (ctx) => chartColorGallerySections2(ctx).flatMap((section) => section.items);
function chartStyleGallerySections(ctx) {
  let selectedChart = activeChart(ctx);
  return selectedChart ? [translated(ctx, chartStyleGallerySection(chartStylePresetOf(selectedChart.chart)))] : [];
}
var chartStyleGalleryItems = (ctx) => chartStyleGallerySections(ctx).flatMap((section) => section.items);
function chartQuickLayoutGallerySections(ctx) {
  let selectedChart = activeChart(ctx);
  return !selectedChart || !chartTakesQuickLayout(selectedChart.chart) ? [] : [translated(ctx, chartQuickLayoutGallerySection(selectedChart.chart.quickLayout))];
}
var chartQuickLayoutGalleryItems = (ctx) => chartQuickLayoutGallerySections(ctx).flatMap((section) => section.items);

export { chartColorGalleryItems, chartColorGallerySections2 as chartColorGallerySections, chartQuickLayoutGalleryItems, chartQuickLayoutGallerySections, chartStyleGalleryItems, chartStyleGallerySections };
