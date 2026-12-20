import { rasterizeSvg } from './chunk-RIAUHNL6.js';
import { chartExSpaceFormatSource } from './chunk-QSTFDOIF.js';
import { translateRibbonText, normalizeVisioLocale } from './chunk-PN3A2GRN.js';
import { defineChartDataSheet } from './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import { defineChartFormatPane } from './chunk-3XKF7JBA.js';
import './chunk-7X42NJZ3.js';
import './chunk-HN33O5PV.js';
import { parseSvgPreview } from './chunk-WC5W64BE.js';
import './chunk-MAEH2HZS.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { applyChartSpaceDataSheetEdits, applyChartExSpaceDataSheetEdits, applyChartEditIntent, applyChartExEditIntent, chartSpaceDataSheet, chartSpaceFormatting, renderChartSpaceSvg, chartExSpaceDataSheet, chartExSummaryFromModel, renderChartSummarySvg } from 'ooxml-core/chart';
import { readEmbeddedChartSpace, readEmbeddedChartExSpace, writeEmbeddedChartSpace, writeEmbeddedChartExSpace, renderChartSvg } from 'ooxml-core/xlsx';
import { readEmbeddedChart } from 'ooxml-core/xlsx/ui';
import { encodeBitmapEmf } from 'ooxml-core/visio';

var PREVIEW_WIDTH = 640, LIVE = { width: 320, height: 200 }, HEADINGS = { data: "Edit Data", format: "Format Chart" }, ChartObjectEditor = class {
  constructor(root, submit, rasterize = rasterizeSvg, locale = () => root.querySelector("office-ui-ribbon")?.dataset.visioLocale) {
    this.locale = locale;
    this.#submit = submit, this.#rasterize = rasterize;
    let doc = root.ownerDocument, registry = doc.defaultView?.customElements;
    defineChartDataSheet(registry), defineChartFormatPane(registry), this.dialog = doc.createElement("office-ui-dialog"), this.dialog.className = "chart-dialog chart-edit-dialog", this.sheet = doc.createElement("office-ui-chart-data-sheet"), this.pane = doc.createElement("office-ui-chart-format-pane"), this.pane.pictures = true, this.preview = doc.createElement("div"), this.preview.className = "chart-edit-preview", this.preview.setAttribute("role", "img"), this.preview.setAttribute("aria-label", "Chart preview");
    let body = doc.createElement("div");
    body.className = "chart-edit-body", body.append(this.sheet, this.pane, this.preview), this.error = doc.createElement("p"), this.error.setAttribute("role", "alert"), this.dialog.append(body, this.error);
    for (let name of ["Cancel", "OK"]) {
      let button = doc.createElement("office-ui-button");
      button.slot = "footer", button.setAttribute("label", name), button.setAttribute("command", `chart-edit-${name.toLowerCase()}`), button.addEventListener("office-command", () => {
        button.disabled || (name === "Cancel" ? this.dialog.close() : this.#save());
      }), this.#buttons.set(name, button), this.dialog.append(button);
    }
    this.sheet.addEventListener("office-chart-data-change", (event) => {
      let { edits } = event.detail;
      this.#space ? this.#update(applyChartSpaceDataSheetEdits(this.#space, edits)) : this.#exSpace && this.#updateEx(applyChartExSpaceDataSheetEdits(this.#exSpace, edits));
    }), this.pane.addEventListener("office-chart-format-target", (event) => {
      this.pane.target = event.detail.target;
    }), this.pane.addEventListener("office-chart-format-edit", (event) => {
      let { intent } = event.detail;
      if (intent)
        try {
          this.#space ? this.#update(applyChartEditIntent(this.#space, intent)) : this.#exSpace && this.#updateEx(applyChartExEditIntent(this.#exSpace, intent)), this.error.textContent = "";
        } catch (error) {
          this.error.textContent = error instanceof Error ? error.message : String(error), this.#update(this.#space), this.#updateEx(this.#exSpace);
        }
    }), this.pane.addEventListener("office-chart-format-close", () => this.dialog.close()), root.append(this.dialog);
  }
  locale;
  dialog;
  sheet;
  pane;
  preview;
  error;
  #submit;
  #rasterize;
  #buttons = /* @__PURE__ */ new Map();
  #target;
  #bytes;
  #space;
  #exSpace;
  #exPartName;
  #theme;
  #busy = false;
  /** The edited chart part, while the editor is open. */
  get space() {
    return this.#space;
  }
  get chartExSpace() {
    return this.#exSpace;
  }
  /** The chart being edited while the editor is open, so a host can close it if the shape goes. */
  get target() {
    return this.dialog.open ? this.#target : void 0;
  }
  /** Open `mode` for the chart object's workbook; false when the workbook holds no chart. */
  async open(mode, target, workbook) {
    let displayed = await readEmbeddedChart(workbook), candidate = await readEmbeddedChartSpace(workbook), classic = candidate?.partName === displayed?.chart.partName ? candidate : void 0, extended = classic || !displayed?.chart.partName ? void 0 : await readEmbeddedChartExSpace(workbook, displayed.chart.partName), found = classic ?? extended;
    if (!found) return false;
    let scheme = found.scheme;
    return this.#theme = {
      scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
    }, this.#target = target, this.#bytes = workbook, this.pane.theme = this.#theme, this.pane.target = "chartArea", this.sheet.hidden = mode !== "data", this.pane.hidden = mode !== "format", this.dialog.dataset.mode = mode, this.dialog.setAttribute("heading", HEADINGS[mode]), this.error.textContent = "", this.#buttons.get("OK").disabled = !found.editable, this.#space = void 0, this.#exSpace = void 0, this.#exPartName = extended?.partName, classic ? this.#update(classic.space) : extended && this.#updateEx(extended.space), found.editable || (this.#space = void 0, this.#exSpace = void 0, this.sheet.hidden = true, this.pane.hidden = true, this.error.textContent = translateRibbonText(
      normalizeVisioLocale(this.locale()),
      "This chart contains unsupported content and is read-only. Its original workbook is preserved."
    )), this.dialog.show(), found.editable;
  }
  close() {
    this.dialog.close();
  }
  #update(space) {
    if (this.#space = space, !space) return;
    this.sheet.data = chartSpaceDataSheet(space), this.pane.chartSpace = space;
    let formatting = chartSpaceFormatting(space), svg = parseSvgPreview(
      this.dialog.ownerDocument,
      renderChartSpaceSvg(space, { ...LIVE, ...formatting ? { formatting } : {} })
    );
    svg ? this.preview.replaceChildren(svg) : this.preview.replaceChildren();
  }
  #updateEx(space) {
    if (this.#exSpace = space, !space) return;
    this.sheet.data = chartExSpaceDataSheet(space), this.pane.source = chartExSpaceFormatSource(space, this.#theme);
    let summary = chartExSummaryFromModel(space)?.summary, svg = summary && parseSvgPreview(this.dialog.ownerDocument, renderChartSummarySvg(summary, LIVE));
    svg ? this.preview.replaceChildren(svg) : this.preview.replaceChildren();
  }
  async #save() {
    let target = this.#target, space = this.#space, bytes = this.#bytes, extended = this.#exSpace;
    if (!(this.#busy || !target || !space && !extended || !bytes)) {
      this.#busy = true;
      for (let button of this.#buttons.values()) button.disabled = true;
      try {
        let workbook = space ? await writeEmbeddedChartSpace(bytes, space) : await writeEmbeddedChartExSpace(bytes, extended, this.#exPartName), embedded = await readEmbeddedChart(workbook);
        if (!embedded) throw new Error("The chart could not be written.");
        let height = Math.min(
          1600,
          Math.max(120, Math.round(PREVIEW_WIDTH * target.height / target.width))
        ), raster = await this.#rasterize(
          this.dialog.ownerDocument,
          renderChartSvg(embedded.view, PREVIEW_WIDTH, height),
          PREVIEW_WIDTH,
          height
        );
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
  }
};

export { ChartObjectEditor };
