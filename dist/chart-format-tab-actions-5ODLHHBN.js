import { bounded } from './chunk-JRJ6UC4M.js';
import { numberInput, field } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { chartTargetHasText, chartTextFormatIntents, chartShadowIntent, chartFillIntent, chartOutlineIntent, chartShapeFormatIntents, chartResetFormatIntents } from 'ooxml-core/chart';
import { WORD_ART_STYLES, parseShapeStylePick } from 'ooxml-core/drawingml';
import { chartShapeStyleFormat, createGridMetrics, anchorToPixelBox, pixelBoxToAnchor, chartDrawingColor } from 'ooxml-core/xlsx';
import { pickColor } from 'ooxml-core/xlsx/ui';

var chartFormatTarget = () => {
}, rgb = (value) => ({ kind: "srgb", value, transforms: [] });
function picked(arg) {
  let color = pickColor(arg);
  return color ? chartDrawingColor(color) : null;
}
function apply(ctx, chart, label, intents) {
  let session = ctx.session(), live = chartFormatTarget(ctx);
  if (!(!session || !intents.length || live?.index !== chart.index || live.key !== chart.key))
    try {
      session.batch(label, () => {
        for (let intent of intents) session.editChart(chart.sheet, chart.index, intent);
      });
    } catch (error) {
      if (!(error instanceof RangeError)) throw error;
      ctx.toast(ctx.t("This chart element cannot take that setting."), "warning");
    }
}
async function resize(ctx, chart, label) {
  let sheet = ctx.workbook()?.sheets[chart.sheet];
  if (!sheet) return;
  let metrics = createGridMetrics(sheet, { zoom: 100 }), box = anchorToPixelBox(sheet, chart.chart.anchor, metrics), width = numberInput(ctx, Math.round(box.w), 4, 1e4), height = numberInput(ctx, Math.round(box.h), 4, 1e4);
  await showDialog(ctx, {
    name: "chart-size",
    heading: label,
    body: [field(ctx, "Width (px)", width), field(ctx, "Height (px)", height)],
    submit: () => {
      let w = bounded(width), h = bounded(height), live = chartFormatTarget(ctx);
      if (!(w === void 0 || h === void 0 || live?.index !== chart.index))
        return ctx.session()?.setDrawingAnchor(
          chart.sheet,
          chart.index,
          pixelBoxToAnchor(sheet, { ...box, w, h }, metrics, chart.chart.anchor)
        ), true;
    }
  });
}
async function runChartFormat(ctx, chart, id, arg, current) {
  chartFormatTarget = current;
  let label = ctx.t(ctx.commands.get(id)?.label ?? ""), { target } = chart;
  switch (id) {
    case "chart.format-selection":
      await ctx.dialogs.open("format-chart-selection", chart.key);
      return;
    case "chart.reset-style":
      return apply(ctx, chart, label, chartResetFormatIntents(chart.space, target));
    case "chart.shape-style": {
      let pick = typeof arg == "string" ? parseShapeStylePick(arg) : void 0, book = ctx.workbook(), format = pick && book && chartShapeStyleFormat(book, pick);
      format && apply(ctx, chart, label, chartShapeFormatIntents(target, format));
      return;
    }
    case "chart.shape-fill":
    case "chart.shape-outline": {
      let color = picked(arg);
      if (color === void 0) return;
      let intent = id === "chart.shape-fill" ? chartFillIntent(target, color) : chartOutlineIntent(target, color);
      return apply(ctx, chart, label, [intent]);
    }
    case "chart.shape-effects":
      typeof arg == "boolean" && apply(ctx, chart, label, [chartShadowIntent(target, arg)]);
      return;
    case "chart.word-art-style":
    case "chart.text-fill":
    case "chart.text-outline": {
      if (target.kind !== "chartArea" && !chartTargetHasText(target)) {
        ctx.toast(ctx.t("This chart element cannot take that setting."), "warning");
        return;
      }
      if (id === "chart.word-art-style") {
        let style = typeof arg == "string" ? WORD_ART_STYLES[Number(arg)] : void 0;
        return !style || !/^\d{1,2}$/.test(String(arg)) ? void 0 : apply(
          ctx,
          chart,
          label,
          chartTextFormatIntents(target, {
            fill: rgb(style.fill),
            outline: style.outline ? rgb(style.outline) : null,
            shadow: !!style.shadow
          })
        );
      }
      let color = picked(arg);
      if (color === void 0) return;
      if (id === "chart.text-outline")
        return apply(ctx, chart, label, chartTextFormatIntents(target, { outline: color }));
      color && apply(ctx, chart, label, chartTextFormatIntents(target, { fill: color }));
      return;
    }
    case "chart.size":
      await resize(ctx, chart, label);
  }
}

export { runChartFormat };
