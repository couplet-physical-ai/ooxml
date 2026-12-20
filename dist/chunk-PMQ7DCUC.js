import { editing, activeChart, icon } from 'ooxml-core/xlsx/ui';

// src/xlsx/commands/chart-format.ts
function activeChartEx(ctx) {
  let index = ctx.selection.get().drawing, book = ctx.workbook();
  if (index === void 0 || !book) return;
  let drawing = book.sheets[ctx.activeSheet()]?.drawings[index];
  return drawing?.kind === "unsupported" && drawing.chartExSpace && drawing.chartExPartName && !drawing.chartExIssues?.length ? { drawing, index } : void 0;
}
function chartAreaCommand() {
  return editing({
    id: "chart.format-area",
    label: "Format Chart Area",
    icon: icon("chartColumn"),
    lock: "objects",
    enabled: (ctx) => {
      let chart = activeChart(ctx)?.chart;
      return !!chart && !chart.editBlocked || !!activeChartEx(ctx);
    },
    run: async (ctx, arg) => {
      await ctx.dialogs.open(activeChartEx(ctx) ? "chart-ex" : "format-chart-area", arg);
    }
  });
}
function chartSeriesCommand() {
  return editing({
    id: "chart.format-series",
    label: "Format Data Series",
    icon: icon("chartColumn"),
    lock: "objects",
    enabled: (ctx) => {
      let chart = activeChart(ctx)?.chart;
      return !!chart && !chart.editBlocked && chart.series.length > 0;
    },
    run: async (ctx, arg) => {
      await ctx.dialogs.open("format-chart-series", arg);
    }
  });
}

export { activeChartEx, chartAreaCommand, chartSeriesCommand };
