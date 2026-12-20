import { configureChartPicker, definePptxChartDataSheet, hideChartSeries, restoreFilteredSeries } from './chunk-GDCPAPFH.mjs';
import './chunk-2AL76BMG.mjs';
import './chunk-PWCOZQNR.mjs';
import './chunk-2727S7MT.mjs';
import './chunk-WZPWDFZX.mjs';
import './chunk-YNZE746P.mjs';
import './chunk-UW3SYYGC.mjs';
import './chunk-TR3UU5CV.mjs';
import { CHART_TYPE_OPTIONS, chartFilterItems, patchChartData } from './chunk-CYGGYZUG.mjs';
import './chunk-4P3ZI4RJ.mjs';
import './chunk-MPAGKGIO.mjs';
import './chunk-IEDQRPN3.mjs';
import './chunk-HNJKP3OP.mjs';
import { createInsertDialogFrame } from './chunk-6DMH3WXC.mjs';
import './chunk-GTZZYWPE.mjs';
import './chunk-MNEZYV7R.mjs';
import './chunk-WK3CT4IH.mjs';
import './chunk-A3VCNIRB.mjs';
import './chunk-3XWQEVGJ.mjs';
import './chunk-APQ3OOAT.mjs';
import './chunk-US7QDZQE.mjs';
import { INSERT_CHART_TYPES, insertChartPreviewSvg, INSERT_CHART_GROUPINGS } from './chunk-IRN2A34I.mjs';
import './chunk-Z66NPMYH.mjs';
import { defineChartPicker } from './chunk-UXQIW4KB.mjs';
import { defineCheckbox } from './chunk-TIYEJGXE.mjs';
import './chunk-JZP2EHXC.mjs';
import './chunk-YHSFDXC2.mjs';
import './chunk-VUL3RJJR.mjs';
import './chunk-DR6UF2LR.mjs';
import './chunk-F7TGQOJQ.mjs';
import './chunk-BTTTFDZY.mjs';
import './chunk-SC6PWKD6.mjs';
import './chunk-YHPDOBDI.mjs';
import './chunk-SRV6QNGA.mjs';
import './chunk-IRNPFMKV.mjs';
import './chunk-FAW74UET.mjs';
import './chunk-7BHPBO2O.mjs';
import './chunk-QUC7J2WE.mjs';
import './chunk-OV3JDDW2.mjs';
import './chunk-WSR2S2MY.mjs';
import './chunk-GVH4QN7R.mjs';
import './chunk-Y324ZD5N.mjs';
import './chunk-W35S62X4.mjs';
import './chunk-JA7WYSRE.mjs';
import './chunk-V4YMLIGL.mjs';
import './chunk-5S2MKR3D.mjs';
import './chunk-QJ3LIISX.mjs';
import './chunk-VO6GJIPW.mjs';
import './chunk-PI47Z46K.mjs';
import './chunk-RDOQMXAT.mjs';
import './chunk-26IWUXNF.mjs';
import './chunk-K7CPCR34.mjs';
import './chunk-7OUEDJSN.mjs';
import './chunk-X6TKO7DN.mjs';
import './chunk-SMSCEGAE.mjs';
import './chunk-KAJH2PIU.mjs';
import './chunk-L55MIOBC.mjs';
import './chunk-FFMMO5NF.mjs';
import './chunk-T7FRLIDM.mjs';
import './chunk-KMWU4FQQ.mjs';
import { resolveDisplayedChartType } from './chunk-PRLI7KST.mjs';
import './chunk-URZGBAH5.mjs';
import './chunk-MENDPAXT.mjs';
import './chunk-Y6R6T37B.mjs';
import './chunk-2V5ATMMB.mjs';
import './chunk-VQJFX45U.mjs';
import './chunk-G5NEBI7N.mjs';
import './chunk-5VSUIPDX.mjs';
import './chunk-WHUMPYEM.mjs';
import './chunk-IXFG46KB.mjs';
import './chunk-IEAO7N4E.mjs';
import './chunk-CX5XIQJ5.mjs';
import './chunk-52H36IC7.mjs';
import './chunk-RR4BYLJX.mjs';
import './chunk-DQJVHXLR.mjs';
import './chunk-DB3EEHTR.mjs';
import './chunk-DHRTUL3E.mjs';
import './chunk-GS6YX724.mjs';
import './chunk-WBR7ZLRX.mjs';
import './chunk-PM2SOLK3.mjs';
import './chunk-PEDGPFLR.mjs';
import { render, html } from 'lit';

// src/pptx/render/chart-design.ts
var DESIGN_CHART_TYPES = [
  ...INSERT_CHART_TYPES.filter((entry) => entry.id === "column"),
  ...CHART_TYPE_OPTIONS.map(({ value, label, labelKey }) => ({ id: value, label, labelKey }))
];
function designChartType(data) {
  if (data.chartType === "bar" && data.barDirection !== "bar") return "column";
  return resolveDisplayedChartType(data);
}
var extendedTypes = /* @__PURE__ */ new Set([
  "funnel",
  "waterfall",
  "treemap",
  "sunburst",
  "boxWhisker",
  "histogram",
  "regionMap",
  "pareto"
]);
function canFilterChartData(data) {
  return !extendedTypes.has(data.chartType) && data.chartType !== "stock";
}
function designChartChoices(data) {
  return DESIGN_CHART_TYPES.filter(({ id }) => {
    if ((extendedTypes.has(id) || id === "stock") && data.filteredSeries?.length) return false;
    if (id === "stock") return data.series.length === 3 || data.series.length === 4;
    if (id === "combo") return data.series.length >= 2;
    return true;
  });
}
function changeDesignChartType(data, choice) {
  const type = designChartChoices(data).find((item) => item.id === choice.type)?.id;
  if (!type) return data;
  const chartType = type === "column" ? "bar" : type;
  const grouped = chartType === "bar" || chartType === "line" || chartType === "area";
  const grouping = grouped ? INSERT_CHART_GROUPINGS.find((item) => item.id === choice.grouping)?.id : void 0;
  const sameType = type === designChartType(data);
  if (sameType && (!grouping || grouping === (data.grouping ?? "clustered"))) return data;
  const next = patchChartData(data, {
    chartType,
    ...chartType === "bar" && { barDirection: type === "column" ? "col" : "bar" },
    ...grouping && { grouping, ...data.groupingStandard && { groupingStandard: false } }
  });
  if (chartType === "combo") {
    next.series = next.series.map((series, i) => ({
      ...series,
      seriesChartType: i === next.series.length - 1 ? "line" : "bar"
    }));
    next.barDirection = "col";
  }
  if (data.chartType === "combo" && chartType !== "combo") {
    next.series = next.series.map(({ seriesChartType: _type, ...series }) => series);
  }
  if (designChartType(data) === "pareto" && chartType === "histogram") {
    const bars = next.series.filter((series) => series.histogramOptions?.layout !== "pareto");
    if (!bars.length) return data;
    next.series = bars;
  }
  return next;
}

// src/pptx/web-components/chart-design-dialog.ts
function openChartDesignDialog(context, signal, action, label, { text }, data, commit) {
  const { host, state } = context;
  const doc = host.ownerDocument;
  const registry = doc.defaultView.customElements;
  const body = doc.createElement("div");
  body.style.cssText = "display:grid;gap:12px;min-width:0;grid-template-columns:minmax(0,1fr)";
  let draft = data;
  const close = () => {
    if (!signal.aborted) context.close();
  };
  const frame = createInsertDialogFrame(
    host.closest("[data-pptx-editor-chrome]") ?? host,
    body,
    () => {
      if (signal.aborted) return;
      close();
      commit(draft);
    },
    close
  );
  signal.addEventListener(
    "abort",
    () => {
      frame.dialog.close();
      frame.dialog.remove();
    },
    { once: true }
  );
  frame.dialog.dataset.chartDesign = action;
  const sync = () => frame.sync(
    label,
    text("pptx.common.close", "Close"),
    text("pptx.common.cancel", "Cancel"),
    text("pptx.common.ok", "OK"),
    // An edited cell commits on blur when the user clicks OK.
    action !== "changeChartType" || draft !== data
  );
  if (action === "changeChartType") {
    defineChartPicker(registry);
    const picker = doc.createElement("office-ui-chart-picker");
    picker.changeOnly = true;
    configureChartPicker(picker, designChartChoices(data), text);
    picker.value = {
      type: designChartType(data),
      grouping: data.grouping ?? "clustered",
      title: data.title ?? ""
    };
    picker.drawPreview = (choice, size, tile) => insertChartPreviewSvg(
      doc,
      choice,
      size,
      tile,
      state.translate,
      tile ? void 0 : changeDesignChartType(data, choice)
    );
    picker.addEventListener("office-chart-change", () => {
      draft = changeDesignChartType(data, picker.value);
      sync();
    });
    body.append(picker);
  } else {
    definePptxChartDataSheet(registry);
    defineCheckbox(registry);
    const sheet = doc.createElement("pptx-ui-chart-data-sheet");
    const list = doc.createElement("div");
    list.setAttribute("role", "group");
    list.setAttribute("aria-label", text("pptx.chart.series", "Series"));
    list.style.cssText = "display:flex;flex-wrap:wrap;gap:8px 16px;max-height:8rem;overflow:auto";
    const canSelect = action === "selectData" && canFilterChartData(data);
    if (canSelect) {
      const hint = doc.createElement("div");
      hint.textContent = text(
        "pptx.chart.selectSeries",
        "Select the series to display in the chart."
      );
      body.append(hint, list);
    }
    body.append(sheet);
    const showSheet = () => {
      sheet.state = {
        chartData: draft,
        canEdit: true,
        translate: state.translate,
        followDataPoint: state.followDataPoint ?? true
      };
    };
    const filters = () => {
      if (!canSelect) return;
      render(
        chartFilterItems(draft).series.map(
          (row) => html` <label style="display:flex;gap:6px;align-items:center;overflow-wrap:anywhere">
							<office-ui-checkbox
								.checked=${row.visible}
								.disabled=${row.visible && draft.series.length <= 1}
								aria-label=${row.name}
								@change=${() => {
            const next = row.seriesIndex !== void 0 ? hideChartSeries(draft, row.seriesIndex) : restoreFilteredSeries(draft, row.filteredIndex);
            if (next) draft = next;
            showSheet();
            filters();
            sync();
          }}
							></office-ui-checkbox
							>${row.name}
						</label>`
        ),
        list
      );
    };
    sheet.addEventListener("pptx-chart-data-change", (event) => {
      draft = event.detail.chartData;
      filters();
      sync();
    });
    showSheet();
    filters();
  }
  sync();
  frame.dialog.show();
}

export { openChartDesignDialog };
