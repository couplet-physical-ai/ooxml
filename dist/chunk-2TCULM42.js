import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import { html, nothing } from 'lit';
import { live } from 'lit/directives/live.js';
import { applyChartDataSheetEdits, chartDataSheetCellEdit, chartDataSheetPasteEdits } from 'ooxml-core/chart';
import { parseLocaleNumber, formatLocaleNumber, parseTsv } from 'ooxml-core/text';

// src/chart/data-sheet-keys.ts
var STEPS = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1]
};
function exists(row, col, rows, cols) {
  return row >= 0 && col >= 0 && row < rows && col < cols && !(row === 0 && col === 0);
}
function step(row, col, [dr, dc], rows, cols) {
  return exists(row + dr, col + dc, rows, cols) ? { row: row + dr, col: col + dc } : { row, col };
}
function chartDataSheetKeyAction(key, mode, row, col, rows, cols) {
  if (key.ctrlKey || key.metaKey || key.altKey) return { type: "native" };
  let arrow = STEPS[key.key];
  if (arrow)
    return mode === "edit" ? { type: "native" } : { type: "move", ...step(row, col, arrow, rows, cols) };
  switch (key.key) {
    case "F2":
      return { type: "edit" };
    case "Escape":
      return { type: "revert" };
    case "Enter":
      return { type: "move", ...step(row, col, key.shiftKey ? [-1, 0] : [1, 0], rows, cols) };
    case "Tab": {
      let target = step(row, col, key.shiftKey ? [0, -1] : [0, 1], rows, cols);
      return target.col === col ? { type: "native" } : { type: "move", ...target };
    }
    case "Backspace":
    case "Delete":
      return mode === "ready" ? { type: "typing" } : { type: "native" };
    default:
      return key.key.length === 1 && mode === "ready" ? { type: "typing" } : { type: "native" };
  }
}

// src/chart/data-sheet-labels.ts
var CHART_DATA_SHEET_ENGLISH = {
  heading: "Data",
  addCategory: "Add category",
  addSeries: "Add series",
  addCategoryShort: "Cat",
  addSeriesShort: "Series",
  removeCategory: "Remove category",
  removeSeries: "Remove series",
  categories: "Categories",
  seriesName: "Series {number}",
  categoryLabel: "Categories {number}",
  valueCell: "{name} value {number}",
  summary: "{series} series \xB7 {categories} categories",
  invalidNumber: "Enter a number"
};
function fill(template, values) {
  return template.replace(
    /\{\{?(\w+)\}?\}/g,
    (whole, key) => key in values ? String(values[key]) : whole
  );
}

// raw-css:src/chart/data-sheet.css?raw
var data_sheet_default = `:host {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1-5);
	min-width: 0;
	font-family: var(--office-font);
	font-size: var(--office-font-size-xs);
	color: var(--office-foreground);
}
:host([hidden]),
[hidden] {
	display: none !important;
}
.head {
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
}
.heading {
	font-weight: var(--office-font-weight-bold);
}
.actions {
	display: flex;
	gap: var(--office-space-1);
	margin-inline-start: auto;
}
.actions button {
	min-height: var(--office-control-height-xs);
	padding: 0 var(--office-space-1-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-surface);
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.actions button:hover {
	background: var(--office-selected);
}
.summary,
.status {
	color: var(--office-muted-foreground);
}
.status:empty {
	display: none;
}
/* Wide sheets scroll inside the element; the pane around it never scrolls sideways. */
.scroll {
	overflow-x: auto;
}
table {
	width: 100%;
	border-collapse: collapse;
}
th,
td {
	min-width: calc(var(--office-space-4) * 4);
	padding: var(--office-space-px);
	border: var(--office-border-width) solid var(--office-border);
	font-weight: normal;
	text-align: start;
}
thead th,
th.category {
	background: var(--office-surface);
}
/* The category column stays in view while the value columns scroll. */
th.corner,
th.category {
	position: sticky;
	inset-inline-start: 0;
	z-index: 1;
}
.header {
	display: flex;
	align-items: center;
	gap: var(--office-space-0);
}
.cell {
	box-sizing: border-box;
	width: 100%;
	min-width: 0;
	height: var(--office-control-height-xs);
	padding: 0 var(--office-space-1);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius-xs);
	background: transparent;
	color: inherit;
	font: inherit;
	outline: none;
}
td .cell {
	text-align: end;
	font-variant-numeric: tabular-nums;
}
.cell:focus {
	border-color: var(--office-accent);
	background: var(--office-background);
}
.cell:disabled {
	opacity: 0.6;
}
/* The cell of the chart part picked on the canvas. */
.cell.highlight {
	box-shadow: inset 0 0 0 var(--office-border-width) var(--office-accent);
}
.remove {
	flex: none;
	width: var(--office-icon-size-md);
	padding: 0;
	border: none;
	background: transparent;
	color: var(--office-muted-foreground);
	cursor: pointer;
}
.remove:hover {
	color: var(--office-danger);
}
@media (pointer: coarse), (max-width: 767px) {
	.actions button,
	.remove {
		min-width: var(--office-touch-target);
		min-height: var(--office-touch-target);
	}
}
`;

// src/chart/data-sheet.ts
var EMPTY = { categories: [], series: [] }, OfficeUiChartDataSheet = class extends OfficeElement {
  static styles = controlStyles(data_sheet_default);
  static properties = {
    data: { attribute: false },
    highlight: { attribute: false },
    disabled: { type: Boolean, reflect: true },
    locale: { type: String }
  };
  text = CHART_DATA_SHEET_ENGLISH;
  mode = "ready";
  invalid = false;
  highlightKey = null;
  constructor() {
    super(), this.data = EMPTY, this.highlight = null, this.disabled = false, this.locale = "";
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...CHART_DATA_SHEET_ENGLISH, ...value }, this.requestUpdate("labels");
  }
  /** The number convention: `locale`, else the browser's, as Office follows the system locale. */
  get language() {
    return this.locale || globalThis.navigator?.language || void 0;
  }
  parse = (raw) => parseLocaleNumber(raw, this.language);
  /** The text a cell shows for the current data. */
  cellText(row, col) {
    if (row === 0) return this.data.series[col - 1]?.name ?? "";
    if (col === 0) return this.data.categories[row - 1] ?? "";
    let value = this.data.series[col - 1]?.values[row - 1];
    return typeof value == "number" ? formatLocaleNumber(value, this.language) : "";
  }
  /**
   * Applies `edits` to the shown data and emits them. Product subclasses override this to map
   * the edits onto their own model as well.
   */
  emitEdits(edits) {
    if (edits.length === 0 || this.disabled) return;
    this.data = applyChartDataSheetEdits(this.data, edits);
    let detail = { edits, data: this.data };
    this.fire("office-chart-data-change", detail);
  }
  position(input) {
    return { row: Number(input.dataset.row), col: Number(input.dataset.col) };
  }
  commit(input) {
    let cell = this.position(input);
    if (input.value === this.cellText(cell.row, cell.col)) return;
    let edit = chartDataSheetCellEdit(cell, input.value, this.parse);
    this.invalid = edit === null, edit && this.emitEdits([edit]), this.requestUpdate();
  }
  focusCell(row, col) {
    let cell = this.renderRoot.querySelector(
      `input[data-row="${row}"][data-col="${col}"]`
    );
    cell?.focus(), cell?.select();
  }
  onKeyDown(event) {
    event.stopPropagation();
    let input = event.target, { row, col } = this.position(input), rows = this.data.categories.length + 1, cols = this.data.series.length + 1, action = chartDataSheetKeyAction(event, this.mode, row, col, rows, cols);
    if (action.type !== "native") {
      if (action.type === "typing") {
        this.mode = "enter";
        return;
      }
      event.preventDefault(), action.type === "edit" ? (this.mode = "edit", input.setSelectionRange(input.value.length, input.value.length)) : action.type === "revert" ? (input.value = this.cellText(row, col), this.mode = "ready", this.invalid = false, this.requestUpdate(), input.select()) : (this.commit(input), this.focusCell(action.row, action.col));
    }
  }
  onFocus(event) {
    this.mode = "ready", event.target.select();
  }
  onPaste(event) {
    event.stopPropagation();
    let text = event.clipboardData?.getData("text/plain") ?? "";
    if (!/[\t\n\r]/.test(text.replace(/\r?\n$/, ""))) return;
    event.preventDefault();
    let anchor = this.position(event.target);
    this.emitEdits(chartDataSheetPasteEdits(this.data, anchor, parseTsv(text), this.parse));
  }
  updated() {
    let { highlight } = this, key = highlight ? `${highlight.series}:${highlight.point ?? ""}` : null;
    key !== null && key !== this.highlightKey && this.renderRoot.querySelector(".highlight")?.scrollIntoView?.({
      block: "nearest",
      inline: "nearest"
    }), this.highlightKey = key;
  }
  cell(row, col, label, marked) {
    return html`<input
			type="text"
			class=${marked ? "cell highlight" : "cell"}
			inputmode=${row > 0 && col > 0 ? "decimal" : "text"}
			data-row=${row}
			data-col=${col}
			aria-label=${label}
			?disabled=${this.disabled}
			.value=${live(this.cellText(row, col))}
			@focus=${this.onFocus}
			@keydown=${this.onKeyDown}
			@change=${(event) => this.commit(event.target)}
			@paste=${this.onPaste}
			@copy=${(event) => event.stopPropagation()}
			@cut=${(event) => event.stopPropagation()}
		/>`;
  }
  removeButton(label, edit) {
    return html`<button
			type="button"
			class="remove"
			title=${label}
			aria-label=${label}
			@click=${() => this.emitEdits([edit])}
			>×</button
		>`;
  }
  render() {
    let { categories, series } = this.data, t = this.text, edit = !this.disabled, mark = this.highlight;
    return html`<div class="head"
				><span class="heading">${t.heading}</span>${edit ? html`<span class="actions"
								><button
									type="button"
									data-action="add-category"
									title=${t.addCategory}
									aria-label=${t.addCategory}
									@click=${() => this.emitEdits([{ kind: "add-category" }])}
									>+ ${t.addCategoryShort}</button
								><button
									type="button"
									data-action="add-series"
									title=${t.addSeries}
									aria-label=${t.addSeries}
									@click=${() => this.emitEdits([{ kind: "add-series" }])}
									>+ ${t.addSeriesShort}</button
								></span
							>` : nothing}</div
			><div class="summary"
				>${fill(t.summary, { series: series.length, categories: categories.length })}</div
			><div class="scroll"
				><table role="grid" aria-label=${t.heading}
					><thead
						><tr
							><th class="corner" aria-label=${t.categories}></th>${series.map(
      (entry, index) => html`<th
										><span class="header"
											>${this.cell(
        0,
        index + 1,
        fill(t.seriesName, { number: index + 1 }),
        mark?.series === index && mark.point === void 0
      )}${edit && series.length > 1 ? this.removeButton(t.removeSeries, {
        kind: "remove-series",
        series: index
      }) : nothing}</span
										></th
									>`
    )}</tr
						></thead
					><tbody
						>${categories.map(
      (_, row) => html`<tr
									><th class="category"
										><span class="header"
											>${this.cell(row + 1, 0, fill(t.categoryLabel, { number: row + 1 }), false)}${edit && categories.length > 1 ? this.removeButton(t.removeCategory, {
        kind: "remove-category",
        category: row
      }) : nothing}</span
										></th
									>${series.map(
        (entry, col) => html`<td
												>${this.cell(
          row + 1,
          col + 1,
          fill(t.valueCell, { name: entry.name, number: row + 1 }),
          mark?.series === col && mark.point === row
        )}</td
											>`
      )}</tr
								>`
    )}</tbody
					></table
				></div
			><div class="status" role="status">${this.invalid ? t.invalidNumber : ""}</div>`;
  }
}, defineChartDataSheet = definer(
  "office-ui-chart-data-sheet",
  () => OfficeUiChartDataSheet
);

export { CHART_DATA_SHEET_ENGLISH, defineChartDataSheet };
