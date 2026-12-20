import { CHART_TYPES } from './chunk-RKFWYSEW.js';
import { text } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-WFDL47XY.js';
import './chunk-ZO4V4SWP.js';
import './chunk-4KOXU7WR.js';
import './chunk-4W2AFXBW.js';
import './chunk-5BZ4E2YZ.js';
import { defineChartPicker } from './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-DHWAV7LQ.js';
import './chunk-WC5W64BE.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { renderChartSvg, chartView } from 'ooxml-core/xlsx';
import { target, activeChart, regionOf, INSERT_CHART_EX_TYPES, evaluateRef, editChart, buildChartEx, buildChart } from 'ooxml-core/xlsx/ui';
import { chartExSummaryFromModel, renderChartSummarySvg } from 'ooxml-core/chart';

var MAP_NOTICE = "Map outlines here are approximate. Office draws a new map only after it adds map data through its online service.", GROUPINGS = [
  ["clustered", "Clustered"],
  ["stacked", "Stacked"],
  ["percentStacked", "100% Stacked"]
];
function openInsertChart(ctx, props = {}) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let change = props.change === true ? activeChart(ctx) : void 0, range = regionOf(t), doc = ctx.host.ownerDocument;
  defineChartPicker(doc.defaultView?.customElements);
  let picker = doc.createElement("office-ui-chart-picker");
  picker.types = [
    ...CHART_TYPES.map(([id, label]) => ({ id, label: ctx.t(label) })),
    ...change ? [] : INSERT_CHART_EX_TYPES.map(([family, label]) => ({
      id: `cx:${family}`,
      label: ctx.t(label)
    }))
  ];
  let familyOf = (type) => INSERT_CHART_EX_TYPES.find(([family]) => `cx:${family}` === type)?.[0], mapNotice = ctx.t(MAP_NOTICE), extended = (value, family) => buildChartEx(t.workbook, t.sheet, range, family, {
    ...value.title.trim() ? { title: value.title.trim() } : {}
  });
  picker.groupings = GROUPINGS.map(([id, label]) => ({ id, label: ctx.t(label) })), picker.groupedTypes = ["column", "bar"], picker.labels = {
    chartType: ctx.t("Chart type"),
    grouping: ctx.t("Grouping"),
    title: ctx.t("Chart title"),
    preview: ctx.t("Preview")
  }, picker.changeOnly = change !== void 0, picker.value = {
    type: props.type ?? change?.chart.chartType ?? "column",
    grouping: change?.chart.grouping ?? "clustered",
    title: change?.chart.title ?? ""
  };
  let current = (value) => {
    let grouping = value.grouping;
    return change ? { ...structuredClone(change.chart), chartType: value.type, grouping } : buildChart(t.workbook, t.sheet, range, value.type, {
      grouping,
      ...value.title.trim() ? { title: value.title.trim() } : {}
    });
  };
  picker.drawPreview = (value, size, tile) => {
    let family = familyOf(value.type);
    if (family)
      try {
        let summary = chartExSummaryFromModel(extended(value, family).chartExSpace).summary;
        if (!summary) return "";
        let { title: _title, ...bare } = summary;
        return renderChartSummarySvg(tile ? { ...bare, showLegend: !1 } : summary, {
          width: size.width,
          height: size.height,
          mapApproximationLabel: mapNotice
        });
      } catch {
        return "";
      }
    let chart = { ...current(value), ...tile ? { title: "", showLegend: false } : {} };
    return renderChartSvg(
      chartView(t.workbook, t.sheet, chart, (ref) => evaluateRef(t.workbook, t.sheet, ref)),
      size.width,
      size.height
    );
  };
  let note = doc.createElement("p");
  note.setAttribute("role", "note");
  let updateNote = () => {
    note.textContent = familyOf(picker.value.type) === "regionMap" ? mapNotice : "";
  };
  picker.addEventListener("office-chart-change", updateNote), updateNote();
  let body = [picker, note];
  return !change && t.ws.rows.size === 0 && body.push(text(ctx, "Select the data for the chart first, then insert it.")), showDialog(ctx, {
    name: "insert-chart",
    heading: change ? "Change Chart Type" : "Insert Chart",
    wide: true,
    body,
    opened: () => picker.shadowRoot?.querySelector(`[data-gallery-item="${picker.value.type}"]`)?.focus(),
    submit: () => {
      let value = picker.value, family = familyOf(value.type);
      if (family) {
        let built = extended(value, family);
        return ctx.selection.set({ drawing: t.session.addChartEx(t.sheet, built) }), built.chartEx;
      }
      let chart = current(value);
      if (change)
        editChart(ctx, () => ({
          chartType: value.type,
          ...value.type === "column" || value.type === "bar" ? { grouping: value.grouping } : {}
        }));
      else {
        let { kind: _kind, ...model } = chart;
        ctx.selection.set({ drawing: t.session.addChart(t.sheet, model) });
      }
      return chart;
    }
  });
}

export { openInsertChart };
