import { defineChartPicker } from './chunk-CKDVQ2AH.js';
import { INSERT_CHART_TYPES, INSERT_CHART_EX_TYPES, GROUPED_CHART_TYPES, parseChartGrid, gridChartSvg, gridChart, readEmbeddedChart, chartGridText, gridChartWorkbook, buildChartEx } from 'ooxml-core/xlsx/ui';
import { encodeBitmapEmf } from 'ooxml-core/visio';
import { chartExSummaryFromModel, renderChartSummarySvg } from 'ooxml-core/chart';
import { loadXlsxChartEngine, createEditSession, formatAddress, saveXlsx, createWorkbook } from 'ooxml-core/xlsx';

var EMBED_ANCHOR = { fromCol: 4, toCol: 14, rows: 20 }, MAP_APPROXIMATION_NOTICE = "Map outlines here are approximate. Office draws a new map only after it adds map data through its online service.";
function chartExFamilyFromPickerType(type) {
  return INSERT_CHART_EX_TYPES.find(([family]) => `cx:${family}` === type)?.[0];
}
function pickerTypeFromEmbeddedChart(chart) {
  switch (chart.chartType) {
    case "waterfall":
      return "cx:waterfall";
    case "histogram":
      return chart.histogram?.pareto ? "cx:pareto" : "cx:clusteredColumn";
    case "boxWhisker":
      return "cx:boxWhisker";
    case "treemap":
      return "cx:treemap";
    case "sunburst":
      return "cx:sunburst";
    case "funnel":
      return "cx:funnel";
    case "regionMap":
      return "cx:regionMap";
    default:
      return chart.chartType;
  }
}
function buildGridChartEx(rows, family, title) {
  let width = rows[0]?.length ?? 0;
  if (rows.length === 0 || width === 0) return;
  let workbook = createWorkbook();
  createEditSession(workbook).setRangeValues(
    0,
    { row: 0, col: 0 },
    rows.map((row) => [...row])
  );
  let range = { start: { row: 0, col: 0 }, end: { row: rows.length - 1, col: width - 1 } };
  try {
    let built = buildChartEx(workbook, 0, range, family, title ? { title } : {});
    return { workbook, built };
  } catch {
    return;
  }
}
function gridChartExSvg(rows, family, width, height, options = {}) {
  let built = buildGridChartEx(rows, family, options.title)?.built;
  if (!built) return "";
  let summary = chartExSummaryFromModel(built.chartExSpace).summary;
  if (!summary) return "";
  let { title: _title, ...bare } = summary;
  return renderChartSummarySvg(options.tile ? { ...bare, showLegend: false } : summary, {
    width,
    height,
    ...family === "regionMap" ? { mapApproximationLabel: MAP_APPROXIMATION_NOTICE } : {}
  });
}
async function gridChartExWorkbook(rows, family, options = {}) {
  let result = buildGridChartEx(rows, family, options.title);
  if (!result) return;
  let { workbook, built } = result;
  return built.anchor = {
    from: { row: 0, col: EMBED_ANCHOR.fromCol, colOffset: 0, rowOffset: 0 },
    to: { row: EMBED_ANCHOR.rows, col: EMBED_ANCHOR.toCol, colOffset: 0, rowOffset: 0 }
  }, built.chartEx && (built.chartEx.anchor = built.anchor), await loadXlsxChartEngine(), createEditSession(workbook).addChartEx(0, built), workbook.oleSize = `${formatAddress({ row: 0, col: EMBED_ANCHOR.fromCol })}:${formatAddress({
    row: EMBED_ANCHOR.rows - 1,
    col: EMBED_ANCHOR.toCol - 1
  })}`, saveXlsx(workbook);
}

// src/visio/viewer-insert-chart.ts
var PREVIEW_WIDTH = 640, NEW_HEIGHT = 400, SCALE = 1.5, SAMPLE = `Category	Series 1	Series 2
A	4	2
B	3	5
C	6	4
D	2	6`, GROUPINGS = [
  { id: "clustered", label: "Clustered" },
  { id: "stacked", label: "Stacked" },
  { id: "percentStacked", label: "100% Stacked" }
], EDIT_NOTE = "Saving draws the chart again from the data above; formatting made in Excel is not kept.", rasterizeSvg = async (doc, svg, width, height) => {
  let win = doc.defaultView;
  if (!win) throw new Error("There is no window to draw the chart in.");
  let url = win.URL.createObjectURL(new win.Blob([svg], { type: "image/svg+xml" }));
  try {
    let image = new win.Image();
    image.src = url, await image.decode();
    let canvas = doc.createElement("canvas");
    canvas.width = Math.round(width * SCALE), canvas.height = Math.round(height * SCALE);
    let context = canvas.getContext("2d");
    if (!context) throw new Error("This browser cannot draw the chart.");
    context.fillStyle = "#ffffff", context.fillRect(0, 0, canvas.width, canvas.height), context.drawImage(image, 0, 0, canvas.width, canvas.height);
    let pixels = context.getImageData(0, 0, canvas.width, canvas.height);
    return { width: pixels.width, height: pixels.height, rgba: pixels.data };
  } finally {
    win.URL.revokeObjectURL(url);
  }
}, InsertChartDialog = class {
  dialog;
  picker;
  error;
  #note;
  #submit;
  #rasterize;
  #buttons = /* @__PURE__ */ new Map();
  #target;
  #busy = false;
  constructor(root, submit, rasterize = rasterizeSvg) {
    this.#submit = submit, this.#rasterize = rasterize;
    let doc = root.ownerDocument;
    defineChartPicker(doc.defaultView?.customElements), this.dialog = doc.createElement("office-ui-dialog"), this.dialog.className = "chart-dialog", this.picker = doc.createElement("office-ui-chart-picker"), this.picker.types = [
      ...INSERT_CHART_TYPES.map(([id, label]) => ({ id, label })),
      ...INSERT_CHART_EX_TYPES.map(([family, label]) => ({ id: `cx:${family}`, label }))
    ], this.picker.groupings = GROUPINGS, this.picker.groupedTypes = [...GROUPED_CHART_TYPES], this.picker.drawPreview = (value, size, tile) => {
      let family = chartExFamilyFromPickerType(value.type);
      if (family)
        return gridChartExSvg(parseChartGrid(value.data ?? ""), family, size.width, size.height, {
          ...value.title.trim() ? { title: value.title.trim() } : {},
          tile
        });
      let grid = this.#grid(value);
      return grid ? gridChartSvg(grid, size.width, size.height, tile) : "";
    }, this.#note = doc.createElement("p"), this.#note.className = "chart-note", this.error = doc.createElement("p"), this.error.setAttribute("role", "alert"), this.dialog.append(this.picker, this.#note, this.error);
    for (let name of ["Cancel", "Insert"]) {
      let button = doc.createElement("office-ui-button");
      button.slot = "footer", button.setAttribute("label", name), button.setAttribute("command", `chart-dialog-${name.toLowerCase()}`), button.addEventListener("office-command", () => {
        button.disabled || (name === "Cancel" ? this.dialog.close() : this.#save());
      }), this.#buttons.set(name, button), this.dialog.append(button);
    }
    root.append(this.dialog);
  }
  #grid(value) {
    return gridChart(parseChartGrid(value.data ?? ""), value.type, {
      grouping: value.grouping,
      ...value.title.trim() ? { title: value.title.trim() } : {}
    });
  }
  #show(heading, action, note) {
    this.error.textContent = "", this.#note.textContent = note, this.#note.hidden = !note, this.dialog.setAttribute("heading", heading), this.#buttons.get("Insert").setAttribute("label", action), this.dialog.show();
  }
  /** Open for a new chart, with sample data ready to be replaced. */
  open() {
    this.#target = void 0, this.picker.value = { type: "column", grouping: "clustered", title: "", data: SAMPLE }, this.#show("Insert Chart", "Insert", "");
  }
  /** Open an existing chart object with its own type, title and data. False if it has no chart. */
  async edit(target, workbook) {
    let embedded = await readEmbeddedChart(workbook);
    return embedded ? (this.#target = target, this.picker.value = {
      type: pickerTypeFromEmbeddedChart(embedded.chart),
      grouping: embedded.chart.grouping ?? "clustered",
      title: embedded.chart.title ?? "",
      data: chartGridText(embedded.rows)
    }, this.#show("Edit Chart", "OK", EDIT_NOTE), true) : false;
  }
  close() {
    this.dialog.close();
  }
  /** The chart being edited while the dialog is open, so a host can close it if the shape goes. */
  get target() {
    return this.dialog.open ? this.#target : void 0;
  }
  async #save() {
    if (this.#busy) return;
    let value = this.picker.value, rows = parseChartGrid(value.data ?? ""), family = chartExFamilyFromPickerType(value.type), title = value.title.trim(), grid = family ? void 0 : this.#grid(value), target = this.#target, height = target ? Math.min(1600, Math.max(120, Math.round(PREVIEW_WIDTH * target.height / target.width))) : NEW_HEIGHT, previewSvg = family ? gridChartExSvg(rows, family, PREVIEW_WIDTH, height, { ...title ? { title } : {} }) : grid && grid.chart.series.length > 0 ? gridChartSvg(grid, PREVIEW_WIDTH, height) : "";
    if (!previewSvg) {
      this.error.textContent = "Enter a header row and at least one row of numbers, separated by tabs or commas.";
      return;
    }
    this.#busy = true;
    for (let button of this.#buttons.values()) button.disabled = true;
    try {
      let raster = await this.#rasterize(
        this.dialog.ownerDocument,
        previewSvg,
        PREVIEW_WIDTH,
        height
      ), workbook = family ? await gridChartExWorkbook(rows, family, { ...title ? { title } : {} }) : await gridChartWorkbook(rows, value.type, {
        grouping: value.grouping,
        ...title ? { title } : {}
      });
      if (!workbook) throw new Error("The chart could not be written.");
      await this.#submit(
        { workbook, preview: encodeBitmapEmf(raster.width, raster.height, raster.rgba) },
        target
      ), this.dialog.close();
    } catch (error) {
      this.error.textContent = error instanceof Error ? error.message : "The chart was not saved.";
    } finally {
      this.#busy = false;
      for (let button of this.#buttons.values()) button.disabled = false;
    }
  }
};

export { InsertChartDialog, rasterizeSvg };
