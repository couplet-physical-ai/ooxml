'use strict';

var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');
require('./chunk-DGZ65XEZ.cjs');
require('./chunk-6LAV7QXT.cjs');
require('./chunk-OUZ46KJO.cjs');
require('./chunk-NNFAQU2C.cjs');
require('./chunk-EAZ7FO4E.cjs');
require('./chunk-JKIRL6YJ.cjs');
require('./chunk-GLPYTOQG.cjs');
var chunk2UF7LPUU_cjs = require('./chunk-2UF7LPUU.cjs');
require('./chunk-IFTSGHU2.cjs');
require('./chunk-RAJSISPT.cjs');
require('./chunk-VF3VZ76J.cjs');
require('./chunk-AG5KC57I.cjs');
var chunkH2E3V352_cjs = require('./chunk-H2E3V352.cjs');
require('./chunk-ZNJIQQX4.cjs');
require('./chunk-2IHRYW64.cjs');
require('./chunk-AKYE7XND.cjs');
require('./chunk-X2UAJEJJ.cjs');
require('./chunk-J6YMDSLU.cjs');
require('./chunk-52LKIMK3.cjs');
require('./chunk-EUPLKPTJ.cjs');
var chunkUGSHCUGS_cjs = require('./chunk-UGSHCUGS.cjs');
require('./chunk-PUUOGGFU.cjs');
var chunkJRDBDVHA_cjs = require('./chunk-JRDBDVHA.cjs');
var chunkANJCNHMY_cjs = require('./chunk-ANJCNHMY.cjs');
require('./chunk-WICUYWD3.cjs');
require('./chunk-QEUPLALE.cjs');
require('./chunk-FMUIMOOR.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-HYGD5VKD.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-BI5RL2PV.cjs');
require('./chunk-T7ZAVLEE.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-W3X2UVYQ.cjs');
require('./chunk-IRNHCNLL.cjs');
require('./chunk-YLDAB7ZK.cjs');
require('./chunk-IOR4KOGN.cjs');
require('./chunk-X7FS7XHU.cjs');
require('./chunk-JX53WK77.cjs');
require('./chunk-6LJ6INEY.cjs');
require('./chunk-NTXHQHCS.cjs');
require('./chunk-JJP5HOLA.cjs');
require('./chunk-D6R2IIWS.cjs');
require('./chunk-OS7OGEUG.cjs');
require('./chunk-76RHZUC6.cjs');
require('./chunk-P27CIE4O.cjs');
require('./chunk-RVSFPUF4.cjs');
require('./chunk-REBRQWZA.cjs');
require('./chunk-HTLGCYNA.cjs');
require('./chunk-QAK4BGPO.cjs');
require('./chunk-POUQZENC.cjs');
require('./chunk-WB25PCHQ.cjs');
require('./chunk-CDTKROEH.cjs');
require('./chunk-ZJFN5POF.cjs');
require('./chunk-ILK3L4ZV.cjs');
require('./chunk-USBRSEJK.cjs');
require('./chunk-LPX27W27.cjs');
var chunkJKGLWPHS_cjs = require('./chunk-JKGLWPHS.cjs');
require('./chunk-JUW2EXXO.cjs');
require('./chunk-23WEOWLT.cjs');
require('./chunk-KCPJIUXR.cjs');
require('./chunk-G4WRLFMJ.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-FI2ATACZ.cjs');
require('./chunk-3CYWRMYZ.cjs');
require('./chunk-EW5DW5KR.cjs');
require('./chunk-FGKPZFLL.cjs');
require('./chunk-UPN5FFKP.cjs');
require('./chunk-PC43NNDU.cjs');
require('./chunk-YEHR47HA.cjs');
require('./chunk-3NTAMS6R.cjs');
require('./chunk-3CBZLIWH.cjs');
require('./chunk-AFXMQIIY.cjs');
require('./chunk-25XJVNO6.cjs');
require('./chunk-T4QQARNZ.cjs');
require('./chunk-APU4MA52.cjs');
require('./chunk-3RIGT7H6.cjs');
require('./chunk-PBZWDEXQ.cjs');
var lit = require('lit');

// src/pptx/render/chart-design.ts
var DESIGN_CHART_TYPES = [
  ...chunkUGSHCUGS_cjs.INSERT_CHART_TYPES.filter((entry) => entry.id === "column"),
  ...chunk2UF7LPUU_cjs.CHART_TYPE_OPTIONS.map(({ value, label, labelKey }) => ({ id: value, label, labelKey }))
];
function designChartType(data) {
  if (data.chartType === "bar" && data.barDirection !== "bar") return "column";
  return chunkJKGLWPHS_cjs.resolveDisplayedChartType(data);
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
  const grouping = grouped ? chunkUGSHCUGS_cjs.INSERT_CHART_GROUPINGS.find((item) => item.id === choice.grouping)?.id : void 0;
  const sameType = type === designChartType(data);
  if (sameType && (!grouping || grouping === (data.grouping ?? "clustered"))) return data;
  const next = chunk2UF7LPUU_cjs.patchChartData(data, {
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
  const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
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
    chunkJRDBDVHA_cjs.defineChartPicker(registry);
    const picker = doc.createElement("office-ui-chart-picker");
    picker.changeOnly = true;
    chunkYKJD2CKV_cjs.configureChartPicker(picker, designChartChoices(data), text);
    picker.value = {
      type: designChartType(data),
      grouping: data.grouping ?? "clustered",
      title: data.title ?? ""
    };
    picker.drawPreview = (choice, size, tile) => chunkUGSHCUGS_cjs.insertChartPreviewSvg(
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
    chunkYKJD2CKV_cjs.definePptxChartDataSheet(registry);
    chunkANJCNHMY_cjs.defineCheckbox(registry);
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
      lit.render(
        chunk2UF7LPUU_cjs.chartFilterItems(draft).series.map(
          (row) => lit.html` <label style="display:flex;gap:6px;align-items:center;overflow-wrap:anywhere">
							<office-ui-checkbox
								.checked=${row.visible}
								.disabled=${row.visible && draft.series.length <= 1}
								aria-label=${row.name}
								@change=${() => {
            const next = row.seriesIndex !== void 0 ? chunkYKJD2CKV_cjs.hideChartSeries(draft, row.seriesIndex) : chunkYKJD2CKV_cjs.restoreFilteredSeries(draft, row.filteredIndex);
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

exports.openChartDesignDialog = openChartDesignDialog;
