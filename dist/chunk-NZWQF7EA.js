import { safeColor, renderSvgPreview } from './chunk-TTNA77S6.js';
import { parseSvgPreview } from './chunk-WC5W64BE.js';
import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import { nothing, html } from 'lit';
import { appliedDiagramNativeId, DIAGRAM_NATIVE_COLOR_SECTIONS, DIAGRAM_NATIVE_COLOR_ENTRIES, DIAGRAM_NATIVE_STYLE_SECTIONS, DIAGRAM_NATIVE_STYLE_ENTRIES, diagramDesignEdit, diagramNodeOutline } from 'ooxml-core/diagram/ui';

// src/smartart/tiles.ts
var round = (value) => String(Math.round(value * 100) / 100), rect = (x, y, w, h, fill, rx = 1.5) => `<rect x="${round(x)}" y="${round(y)}" width="${round(w)}" height="${round(h)}" rx="${rx}" fill="${fill}"/>`, circle = (x, y, r, fill, opacity = 1) => `<circle cx="${round(x)}" cy="${round(y)}" r="${round(r)}" fill="${fill}" fill-opacity="${opacity}"/>`, poly = (points, fill) => `<polygon points="${points.map(([x, y]) => `${round(x)},${round(y)}`).join(" ")}" fill="${fill}"/>`, line = (x1, y1, x2, y2, stroke) => `<path d="M${round(x1)} ${round(y1)}L${round(x2)} ${round(y2)}" stroke="${stroke}" stroke-width="1" fill="none"/>`, DRAWINGS = {
  list: (f, w, h) => [0, 1, 2].map((i) => rect(6, 5 + i * (h - 10) * 0.36, w - 12, (h - 10) * 0.26, f)).join(""),
  process: (f, w, h) => [0, 1, 2].map((i) => rect(4 + i * ((w - 8) / 3), h * 0.3, (w - 8) / 3 - 4, h * 0.4, f)).join(""),
  cycle: (f, w, h) => [
    [w / 2, 8],
    [w - 14, h / 2],
    [w / 2, h - 8],
    [14, h / 2]
  ].map(([x, y]) => circle(x, y, 5, f)).join(""),
  hierarchy: (f, w) => rect(w / 2 - 9, 4, 18, 8, f) + line(w / 2, 12, w / 2, 18, f) + line(14, 18, w - 14, 18, f) + rect(6, 19, 18, 8, f) + rect(w - 24, 19, 18, 8, f),
  relationship: (f, w, h) => circle(w * 0.32, h / 2, 9, f) + circle(w * 0.68, h / 2, 9, f) + line(w * 0.32 + 9, h / 2, w * 0.68 - 9, h / 2, "#FFFFFF"),
  matrix: (f, w) => [0, 1, 2, 3].map(
    (i) => rect(10 + i % 2 * ((w - 20) / 2), 5 + Math.floor(i / 2) * 14, (w - 20) / 2 - 3, 11, f)
  ).join(""),
  pyramid: (f, w, h) => poly(
    [
      [w / 2, 4],
      [w / 2 + 6, 13],
      [w / 2 - 6, 13]
    ],
    f
  ) + poly(
    [
      [w / 2 - 7, 15],
      [w / 2 + 7, 15],
      [w / 2 + 13, 24],
      [w / 2 - 13, 24]
    ],
    f
  ) + poly(
    [
      [w / 2 - 14, 26],
      [w / 2 + 14, 26],
      [w / 2 + 20, h - 4],
      [w / 2 - 20, h - 4]
    ],
    f
  ),
  funnel: (f, w) => [0, 1, 2].map((i) => {
    let half = 20 - i * 6;
    return poly(
      [
        [w / 2 - half, 5 + i * 9],
        [w / 2 + half, 5 + i * 9],
        [w / 2 + half - 4, 12 + i * 9],
        [w / 2 - half + 4, 12 + i * 9]
      ],
      f
    );
  }).join(""),
  target: (f, w, h) => circle(w / 2, h / 2, 14, f, 0.35) + circle(w / 2, h / 2, 9, f, 0.6) + circle(w / 2, h / 2, 4, f),
  gear: (f, w, h) => circle(w * 0.38, h * 0.55, 9, f) + circle(w * 0.38, h * 0.55, 3, "#FFFFFF") + circle(w * 0.66, h * 0.36, 6, f) + circle(w * 0.66, h * 0.36, 2, "#FFFFFF"),
  venn: (f, w, h) => circle(w * 0.38, h * 0.42, 10, f, 0.55) + circle(w * 0.62, h * 0.42, 10, f, 0.55) + circle(w * 0.5, h * 0.64, 10, f, 0.55),
  timeline: (f, w, h) => line(5, h / 2, w - 5, h / 2, f) + [0, 1, 2].map((i) => circle(12 + i * ((w - 24) / 2), h / 2, 3.5, f)).join("") + [0, 1, 2].map((i) => rect(7 + i * ((w - 24) / 2), i % 2 ? h / 2 + 6 : 5, 10, 7, f)).join(""),
  chevron: (f, w, h) => [0, 1, 2].map((i) => {
    let x = 4 + i * ((w - 8) / 3), cw = (w - 8) / 3;
    return poly(
      [
        [x, h * 0.3],
        [x + cw - 5, h * 0.3],
        [x + cw, h / 2],
        [x + cw - 5, h * 0.7],
        [x, h * 0.7],
        [x + 5, h / 2]
      ],
      f
    );
  }).join(""),
  bending: (f, w, h) => rect(5, 5, 14, 9, f) + rect(w / 2 - 7, 5, 14, 9, f) + rect(w - 19, 5, 14, 9, f) + rect(w - 19, h - 14, 14, 9, f) + rect(w / 2 - 7, h - 14, 14, 9, f)
};
function smartArtLayoutTileSvg(type, fill, size) {
  let color = safeColor(fill, "#4472C4"), draw = (Object.hasOwn(DRAWINGS, type) ? DRAWINGS[type] : void 0) ?? DRAWINGS.process, bg = rect(0, 0, size.width, size.height, "#FFFFFF", 0);
  return renderSvgPreview(size.width, size.height, "", bg + draw(color, size.width, size.height));
}
function smartArtTileSvg(id, fills, style, size) {
  let safeId = `sat-${id}`.replace(/[^\w-]/gu, "_"), pad = 4, gap = 4, w = (size.width - pad * 2 - gap * 2) / 3, h = size.height * 0.46, y = (size.height - h) / 2, defs = "", filter = "";
  if (style !== "flat") {
    let intense = style === "intense";
    defs += `<filter id="${safeId}-s" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="${intense ? 1.6 : 0.9}" stdDeviation="${intense ? 1.2 : 0.7}" flood-color="#000000" flood-opacity="${intense ? 0.45 : 0.3}"/></filter>`, filter = ` filter="url(#${safeId}-s)"`;
  }
  let boxes = [];
  for (let i = 0; i < 3; i++) {
    let color = safeColor(fills[i % fills.length], "#4472C4"), paint = color;
    style === "intense" && (defs += `<linearGradient id="${safeId}-g${i}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${color}" stop-opacity="0.8"/><stop offset="1" stop-color="${color}"/></linearGradient>`, paint = `url(#${safeId}-g${i})`);
    let x = pad + i * (w + gap);
    boxes.push(
      `<rect x="${round(x)}" y="${round(y)}" width="${round(w)}" height="${round(h)}" rx="${round(Math.min(w, h) * 0.12)}" fill="${paint}" stroke="#FFFFFF" stroke-width="0.75"${filter}/>`
    );
  }
  let bg = `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`;
  return renderSvgPreview(size.width, size.height, defs, bg + boxes.join(""));
}

// raw-css:src/smartart/smartart-picker.css?raw
var smartart_picker_default = `:host {
	display: grid;
	grid-template-columns: minmax(
			calc(var(--office-space-6) * 5),
			calc(var(--office-space-4) * 10)
		) minmax(0, 1fr) minmax(calc(var(--office-space-4) * 10), calc(var(--office-space-5) * 11));
	gap: var(--office-space-3);
	min-height: calc(var(--office-space-5) * 14);
	font-family: var(--office-font);
	font-size: var(--office-font-size);
	color: var(--office-foreground);
}
[hidden] {
	display: none !important;
}
.categories {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
	padding-right: var(--office-space-2);
	border-right: var(--office-border-width) solid var(--office-border);
}
.category {
	min-height: var(--office-control-height-md);
	padding: var(--office-space-1) var(--office-space-2);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	text-align: left;
	cursor: pointer;
}
.category:hover {
	background: var(--office-surface);
}
.category[aria-pressed='true'] {
	background: var(--office-selected);
	border-color: var(--office-accent);
}
.layouts {
	display: grid;
	grid-template-columns: repeat(3, minmax(0, 1fr));
	align-content: start;
	gap: var(--office-space-2);
	max-height: calc(var(--office-space-6) * 15);
	overflow-y: auto;
	padding: var(--office-space-1);
}
.layout {
	display: flex;
	flex-direction: column;
	align-items: center;
	gap: var(--office-space-1);
	padding: var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.layout:hover {
	background: var(--office-surface);
}
.layout[aria-selected='true'] {
	border-color: var(--office-accent);
	background: var(--office-selected);
}
.tile {
	display: flex;
	align-items: center;
	justify-content: center;
	width: calc(var(--office-space-4) * 4);
	height: calc(var(--office-space-5) * 2);
	overflow: hidden;
	pointer-events: none;
}
.tile > * {
	max-width: 100%;
	max-height: 100%;
}
.name {
	font-size: var(--office-font-size-2xs);
	line-height: 1.2;
	text-align: center;
}
.details {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-2);
	min-width: 0;
}
.preview {
	display: flex;
	align-items: center;
	justify-content: center;
	aspect-ratio: 200 / 125;
	overflow: hidden;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
}
.preview > * {
	max-width: 100%;
	max-height: 100%;
}
.title {
	margin: 0;
	font-size: var(--office-font-size);
	font-weight: 600;
}
.description {
	margin: 0;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
}
.items {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
}
.items > span {
	font-size: var(--office-font-size-sm);
	color: var(--office-muted-foreground);
}
textarea {
	box-sizing: border-box;
	width: 100%;
	padding: var(--office-space-1) var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: inherit;
	font: inherit;
	resize: vertical;
}
button:focus-visible,
textarea:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: 0;
}
@media (max-width: 40em) {
	:host {
		grid-template-columns: minmax(0, 1fr);
	}
	.categories {
		flex-direction: row;
		flex-wrap: wrap;
		padding-right: 0;
		border-right: 0;
	}
}
@media (forced-colors: active) {
	.category[aria-pressed='true'],
	.layout[aria-selected='true'] {
		border-color: Highlight;
		outline: var(--office-focus-width) solid Highlight;
	}
}
`;

// src/smartart/smartart-picker.ts
var ENGLISH = {
  categories: "SmartArt categories",
  layouts: "SmartArt layouts",
  items: "Items (one per line)"
}, TILE = { width: 64, height: 40 }, PREVIEW = { width: 200, height: 125 }, COLUMNS = 3, sameItems = (a, b) => a.length === b.length && a.every((item, index) => item === b[index]), OfficeUiSmartArtPicker = class extends OfficeElement {
  static styles = controlStyles(smartart_picker_default);
  static properties = {
    itemsEditor: { type: Boolean, attribute: "items-editor" },
    accent: { type: String }
  };
  categoryList = [];
  layoutList = [];
  text = ENGLISH;
  draw;
  shown = "";
  choice = { layout: "", items: [] };
  previews = /* @__PURE__ */ new Map();
  constructor() {
    super(), this.itemsEditor = false, this.accent = null;
  }
  get categories() {
    return this.categoryList;
  }
  set categories(value) {
    this.categoryList = value, value.some((category) => category.id === this.shown) || this.showCategory(value[0]?.id), this.requestUpdate("categories");
  }
  get layouts() {
    return this.layoutList;
  }
  set layouts(value) {
    this.layoutList = value, this.previews.clear(), value.some((layout) => layout.id === this.choice.layout) || this.showCategory(this.shown), this.requestUpdate("layouts");
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...ENGLISH, ...value }, this.requestUpdate("labels");
  }
  get drawPreview() {
    return this.draw;
  }
  set drawPreview(value) {
    this.draw = value, this.previews.clear(), this.requestUpdate("drawPreview");
  }
  /** The category whose layouts the gallery shows. */
  get category() {
    return this.shown;
  }
  set category(value) {
    this.showCategory(value), this.requestUpdate("category");
  }
  /** The choice; `items` leaves out blank lines and surrounding spaces. */
  get value() {
    let items = this.choice.items.map((item) => item.trim()).filter(Boolean);
    return { layout: this.choice.layout, items };
  }
  set value(value) {
    this.choice = { layout: value.layout, items: [...value.items] };
    let layout = this.layoutList.find((entry) => entry.id === value.layout);
    layout && (this.shown = layout.category), this.requestUpdate("value");
  }
  /** Shows `id`'s layouts and selects the first, unless the choice is already one of them. */
  showCategory(id) {
    if (this.shown = id ?? "", this.layoutList.find((layout) => layout.id === this.choice.layout)?.category === this.shown) return;
    let first = this.layoutList.find((layout) => layout.category === this.shown);
    this.choice = { layout: first?.id ?? "", items: [...first?.defaultItems ?? []] };
  }
  pick(layout) {
    let previous = this.layoutList.find((entry) => entry.id === this.choice.layout), edited = previous && !sameItems(this.choice.items, previous.defaultItems ?? []);
    this.choice = {
      layout: layout.id,
      items: edited ? this.choice.items : [...layout.defaultItems ?? []]
    }, this.requestUpdate("value"), this.fire("office-smartart-change", this.value);
  }
  chooseCategory(id) {
    let before = this.choice.layout;
    this.showCategory(id), this.requestUpdate("category"), this.choice.layout !== before && this.fire("office-smartart-change", this.value);
  }
  visible() {
    return this.layoutList.filter((layout) => layout.category === this.shown);
  }
  onTileKey(event, index) {
    let layouts = this.visible(), step = {
      ArrowRight: 1,
      ArrowLeft: -1,
      ArrowDown: COLUMNS,
      ArrowUp: -COLUMNS
    }, next;
    if (event.key in step)
      next = Math.min(layouts.length - 1, Math.max(0, index + step[event.key]));
    else if (event.key === "Home") next = 0;
    else if (event.key === "End") next = layouts.length - 1;
    else if (event.key === "Enter") {
      event.preventDefault(), this.fire("office-smartart-activate", this.value);
      return;
    }
    let layout = next === void 0 ? void 0 : layouts[next];
    layout && (event.preventDefault(), this.pick(layout), [...this.renderRoot.querySelectorAll("[data-layout]")].find((tile2) => tile2.dataset.layout === layout.id)?.focus());
  }
  preview(layout, tile2) {
    let key = `${tile2 ? "t" : "p"}:${layout.id}`;
    if (this.previews.has(key)) return this.previews.get(key) ?? null;
    let size = tile2 ? TILE : PREVIEW, drawn;
    try {
      drawn = this.draw?.(layout, size, tile2);
    } catch {
      drawn = void 0;
    }
    let svg = drawn ?? smartArtLayoutTileSvg(layout.family ?? layout.category, this.accent ?? void 0, size), node = typeof svg == "string" ? parseSvgPreview(this.ownerDocument, svg) : svg;
    return this.previews.set(key, node), node;
  }
  render() {
    let text = this.text, layouts = this.visible(), chosen = this.layoutList.find((layout) => layout.id === this.choice.layout), category = this.categoryList.find((entry) => entry.id === this.shown), focusable = layouts.some((layout) => layout.id === this.choice.layout) ? this.choice.layout : layouts[0]?.id;
    return html`<nav class="categories" aria-label=${text.categories}
				>${this.categoryList.map(
      (entry) => html`<button
							type="button"
							class="category"
							data-category=${entry.id}
							aria-pressed=${entry.id === this.shown ? "true" : "false"}
							@click=${() => this.chooseCategory(entry.id)}
							>${entry.label}</button
						>`
    )}</nav
			><div class="layouts" role="listbox" aria-label=${text.layouts}
				>${layouts.map(
      (layout, index) => html`<button
							type="button"
							class="layout"
							role="option"
							data-layout=${layout.id}
							title=${layout.label}
							aria-selected=${layout.id === this.choice.layout ? "true" : "false"}
							tabindex=${layout.id === focusable ? "0" : "-1"}
							@click=${() => this.pick(layout)}
							@dblclick=${() => {
        this.pick(layout), this.fire("office-smartart-activate", this.value);
      }}
							@keydown=${(event) => this.onTileKey(event, index)}
							><span class="tile" aria-hidden="true">${this.preview(layout, true) ?? nothing}</span
							><span class="name">${layout.label}</span></button
						>`
    )}</div
			><div class="details" aria-live="polite"
				>${chosen ? html`<div class="preview" aria-hidden="true"
									>${this.preview(chosen, false) ?? nothing}</div
								><h3 class="title">${chosen.label}</h3
								>${category?.description ? html`<p class="description">${category.description}</p>` : nothing}` : nothing}${this.itemsEditor ? html`<label class="items"
								><span>${text.items}</span
								><textarea
									data-key="items"
									rows="5"
									aria-label=${text.items}
									.value=${this.choice.items.join(`
`)}
									@input=${(event) => {
      let value = event.target.value;
      this.choice = { ...this.choice, items: value.split(`
`) }, this.fire("office-smartart-change", this.value);
    }}
								></textarea>
							</label>` : nothing}</div
			>`;
  }
}, defineSmartArtPicker = definer(
  "office-ui-smartart-picker",
  () => OfficeUiSmartArtPicker
);

// raw-css:src/smartart/smartart-text-pane.css?raw
var smartart_text_pane_default = `:host {
	display: flex;
	flex-direction: column;
	min-width: calc(var(--office-space-6) * 8);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: var(--office-foreground);
	font-family: var(--office-font);
	font-size: var(--office-font-size);
	box-shadow: var(--office-shadow);
}
[hidden] {
	display: none !important;
}
.header {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2);
	padding: var(--office-space-1) var(--office-space-2);
	border-bottom: var(--office-border-width) solid var(--office-border);
	background: var(--office-surface);
}
.title {
	font-weight: var(--office-font-weight-bold);
}
.close {
	min-width: var(--office-control-height-xs);
	min-height: var(--office-control-height-xs);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.close:hover {
	background: var(--office-surface);
}
.close:focus-visible,
.append:focus-visible,
.tool:focus-visible,
input:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-width) * -1);
}
.outline {
	margin: 0;
	padding: var(--office-space-2);
	list-style: none;
	overflow-y: auto;
	max-height: calc(var(--office-space-6) * 10);
}
.line {
	display: flex;
	flex-wrap: wrap;
	align-items: center;
	gap: var(--office-space-2);
	padding-inline-start: calc(var(--level, 0) * var(--office-space-5));
}
.bullet {
	flex: none;
	width: calc(var(--office-space-1) * 1.5);
	height: calc(var(--office-space-1) * 1.5);
	border-radius: var(--office-radius-full);
	background: var(--office-foreground);
}
input {
	flex: 1;
	min-width: 0;
	min-height: var(--office-control-height-xs);
	padding: 0 var(--office-space-1);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
}
input:hover {
	border-color: var(--office-border);
}
.line[aria-selected='true'] input {
	background: var(--office-selected);
}
input::placeholder {
	color: var(--office-muted-foreground);
}
.empty {
	margin: 0;
	padding: var(--office-space-3);
	color: var(--office-muted-foreground);
}
.marker {
	flex: none;
	min-width: var(--office-space-3);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
	text-align: center;
}
.append,
.tool {
	min-height: var(--office-control-height-xs);
	padding: 0 var(--office-space-1);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.append {
	margin-inline-start: auto;
	border-color: var(--office-border);
}
.append:hover:not(:disabled),
.tool:hover:not(:disabled) {
	background: var(--office-background);
	border-color: var(--office-border);
}
.append:disabled,
.tool:disabled,
input:disabled {
	opacity: 0.45;
	cursor: not-allowed;
}
.tools,
.styles {
	display: flex;
	flex: none;
	align-items: center;
	gap: var(--office-space-1);
}
.styles {
	flex-basis: 100%;
	padding-inline-start: var(--office-space-5);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.swatch {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1);
}
.swatch input {
	flex: none;
	width: var(--office-space-5);
	min-height: 0;
	height: var(--office-space-4);
	padding: 0;
	border-color: var(--office-border);
	cursor: pointer;
}
.toggle.bold {
	font-weight: var(--office-font-weight-bold);
}
.toggle.italic {
	font-style: italic;
}
.toggle[aria-pressed='true'] {
	border-color: var(--office-accent);
	background: var(--office-selected);
}
.note {
	margin: 0;
	padding: 0 var(--office-space-2) var(--office-space-2);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.line[aria-selected='true'] input,
	.toggle[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;
var DEFAULT_FILL = "#4472c4", DEFAULT_FONT = "#ffffff";
function renderLineActions(node, name, text, disabled, fire) {
  let canRemove = node.canRemove !== false, button = (className, label, glyph, blocked, onClick, title = label) => html`<button
			type="button"
			class=${`tool ${className}`}
			aria-label=${`${label}: ${name}`}
			title=${title}
			?disabled=${disabled || blocked}
			@click=${onClick}
			>${glyph}</button
		>`;
  return html`<span class="tools"
		>${button(
    "move-up",
    text.moveUp,
    "\u2191",
    node.canMoveUp === false,
    () => fire("office-smartart-node-move", { id: node.id, direction: -1 })
  )}${button(
    "move-down",
    text.moveDown,
    "\u2193",
    node.canMoveDown === false,
    () => fire("office-smartart-node-move", { id: node.id, direction: 1 })
  )}${node.canAddChild === false ? nothing : button(
    "add-child",
    text.addChild,
    "+",
    false,
    () => fire("office-smartart-node-add-child", { id: node.id })
  )}${button(
    "remove",
    text.remove,
    "\xD7",
    !canRemove,
    () => fire("office-smartart-node-remove", { id: node.id }),
    canRemove ? text.remove : text.removeUnavailable
  )}</span
	>`;
}
function renderLineStyle(node, name, text, disabled, fire) {
  let style = node.style ?? {}, change = (patch) => fire("office-smartart-node-style", { id: node.id, style: patch }), swatch = (className, label, value, key) => html`<label class=${`swatch ${className}`}
			><span>${label}</span
			><input
				type="color"
				aria-label=${`${label}: ${name}`}
				.value=${value}
				?disabled=${disabled}
				@change=${(event) => change({ [key]: event.target.value })}
		/></label>`, toggle = (className, label, glyph, key) => html`<button
			type="button"
			class=${`tool toggle ${className}`}
			aria-label=${`${label}: ${name}`}
			aria-pressed=${style[key] ? "true" : "false"}
			title=${label}
			?disabled=${disabled}
			@click=${() => change({ [key]: !style[key] })}
			>${glyph}</button
		>`;
  return html`<span class="styles" role="group" aria-label=${name}
		>${swatch("fill", text.fill, style.fillColor ?? node.inheritedFillColor ?? DEFAULT_FILL, "fillColor")}${swatch(
    "font",
    text.fontColor,
    style.fontColor ?? DEFAULT_FONT,
    "fontColor"
  )}${toggle("bold", text.bold, "B", "bold")}${toggle("italic", text.italic, "I", "italic")}</span
	>`;
}

// src/smartart/smartart-text-pane.ts
var ENGLISH2 = {
  title: "Type your text here",
  placeholder: "[Text]",
  close: "Close",
  outline: "SmartArt text",
  empty: "This diagram has no shapes with text.",
  add: "Add shape",
  moveUp: "Move up",
  moveDown: "Move down",
  addChild: "Add sub-item",
  remove: "Remove",
  removeUnavailable: "The layout needs this shape",
  fill: "Fill",
  fontColor: "Text",
  bold: "Bold",
  italic: "Italic"
}, OfficeUiSmartArtTextPane = class extends OfficeElement {
  static styles = controlStyles(smartart_text_pane_default);
  static properties = {
    closable: { type: Boolean },
    selected: { type: String },
    disabled: { type: Boolean },
    tools: { type: Boolean },
    appendDisabled: { type: Boolean, attribute: "append-disabled" }
  };
  list = [];
  text = ENGLISH2;
  hints = [];
  focusPending = false;
  /** Tracked from focus events: reading a shadow root's `activeElement` is not safe everywhere. */
  focusWithin = false;
  constructor() {
    super(), this.closable = false, this.selected = null, this.disabled = false, this.tools = false, this.appendDisabled = false, this.addEventListener("focusin", () => this.focusWithin = true), this.addEventListener("focusout", () => this.focusWithin = false);
  }
  /** Hint lines shown under the outline. */
  get notes() {
    return this.hints;
  }
  set notes(value) {
    this.hints = value, this.requestUpdate("notes");
  }
  get nodes() {
    return this.list;
  }
  set nodes(value) {
    this.list = value, this.requestUpdate("nodes");
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...ENGLISH2, ...value }, this.requestUpdate("labels");
  }
  /** Moves the focus to the selected node's line (or the first line). */
  focusSelected() {
    let inputs = this.inputs();
    (inputs.find((input) => input.dataset.node === this.selected) ?? inputs[0])?.focus();
  }
  inputs() {
    return [...this.renderRoot.querySelectorAll("input[data-node]")];
  }
  onKey(event, node, index) {
    let input = event.target;
    if (this.disabled) return;
    let request = (name) => {
      event.preventDefault(), this.focusPending = true, this.fire(name, { id: node.id });
    };
    if (event.key === "Enter") request("office-smartart-node-add");
    else if (event.key === "Tab")
      request(event.shiftKey ? "office-smartart-node-promote" : "office-smartart-node-demote");
    else if ((event.key === "Backspace" || event.key === "Delete") && input.value === "" && node.canRemove !== false)
      request("office-smartart-node-remove");
    else if (event.key === "ArrowUp" || event.key === "ArrowDown") {
      let next = this.inputs()[index + (event.key === "ArrowUp" ? -1 : 1)];
      if (!next) return;
      event.preventDefault(), next.focus();
    }
  }
  updated(changed) {
    let byId = new Map(this.list.map((node) => [node.id, node]));
    for (let input of this.inputs()) {
      let text = byId.get(input.dataset.node ?? "")?.text ?? "";
      input.value !== text && (input.value = text);
    }
    (this.focusPending || this.focusWithin) && (changed.has("selected") || changed.has("nodes")) && (this.focusPending = false, this.inputs().find((input) => input.dataset.node === this.selected)?.focus());
  }
  render() {
    let text = this.text, fire = (name, detail) => this.fire(name, detail);
    return html`<div class="header"
				><span class="title">${text.title}</span>${this.tools ? html`<button
								type="button"
								class="append"
								?disabled=${this.disabled || this.appendDisabled}
								@click=${() => this.fire("office-smartart-node-append", {})}
								>${text.add}</button
							>` : nothing}${this.closable ? html`<button
								type="button"
								class="close"
								aria-label=${text.close}
								title=${text.close}
								@click=${() => this.fire("office-smartart-text-pane-close", {})}
								>×</button
							>` : nothing}</div
			>${this.list.length === 0 ? html`<p class="empty">${text.empty}</p>` : html`<ul class="outline" role="tree" aria-label=${text.outline}
							>${this.list.map((node, index) => {
      let name = node.label ?? (node.text || text.placeholder);
      return html`<li
									class="line"
									role="treeitem"
									aria-level=${String(node.level + 1)}
									aria-selected=${node.id === this.selected ? "true" : "false"}
									style="--level: ${node.level}"
									>${node.marker === void 0 ? html`<span class="bullet" aria-hidden="true"></span>` : html`<span class="marker" aria-hidden="true">${node.marker}</span>`}<input
										type="text"
										data-node=${node.id}
										data-testid="smartart-node-text"
										placeholder=${text.placeholder}
										aria-label=${name}
										?disabled=${this.disabled}
										@focus=${() => {
        this.selected !== node.id && (this.selected = node.id, this.fire("office-smartart-node-select", { id: node.id }));
      }}
										@input=${(event) => this.fire("office-smartart-text-change", {
        id: node.id,
        text: event.target.value
      })}
										@keydown=${(event) => this.onKey(event, node, index)}
									/>${this.tools ? [
        renderLineActions(node, name, text, this.disabled, fire),
        renderLineStyle(node, name, text, this.disabled, fire)
      ] : nothing}</li
								>`;
    })}</ul
						>`}${this.hints.map((note) => html`<p class="note" role="note">${note}</p>`)}`;
  }
}, defineSmartArtTextPane = definer(
  "office-ui-smartart-text-pane",
  () => OfficeUiSmartArtTextPane
);

// src/smartart/definition-tiles.ts
var DEFAULTS = {
  dk1: "#000000",
  lt1: "#FFFFFF",
  dk2: "#44546A",
  lt2: "#E7E6E6",
  accent1: "#4472C4",
  accent2: "#ED7D31",
  accent3: "#A5A5A5",
  accent4: "#FFC000",
  accent5: "#5B9BD5",
  accent6: "#70AD47"
}, round2 = (value) => String(Math.round(value * 100) / 100);
function rgb(color) {
  let hex2 = color.replace("#", ""), full = hex2.length === 3 ? [...hex2].map((c) => c + c).join("") : hex2.slice(0, 6), value = Number.parseInt(full, 16);
  return Number.isNaN(value) ? [68, 114, 196] : [value >> 16, value >> 8 & 255, value & 255];
}
var hex = (channels) => `#${channels.map(
  (c) => Math.round(Math.min(255, Math.max(0, c))).toString(16).padStart(2, "0")
).join("")}`;
function toned(color, tone = 0) {
  let channels = rgb(color);
  return hex(channels.map((c) => tone < 0 ? c * (1 + tone) : c + (255 - c) * tone));
}
function mix(a, b, t) {
  let [x, y] = [rgb(a), rgb(b)];
  return hex(x.map((c, i) => c + ((y[i] ?? c) - c) * t));
}
var resolve = (theme, name) => safeColor(theme[name] ?? DEFAULTS[name], DEFAULTS.accent1);
function smartArtDefinitionFills(entry, theme, count = 3) {
  let { fills, tones, mode } = entry.preview, colors = fills.map((name, i) => toned(resolve(theme, name), tones?.[i]));
  return colors.length ? Array.from({ length: Math.max(1, count) }, (_, i) => {
    if (mode === "span" && colors.length > 1) {
      let at = (count > 1 ? i / (count - 1) : 0) * (colors.length - 1), low = Math.floor(at);
      return mix(colors[low], colors[Math.min(low + 1, colors.length - 1)], at - low);
    }
    return mode === "cycle" ? colors[i % colors.length] : colors[Math.min(i, colors.length - 1)];
  }) : [resolve(theme, "accent1")];
}
function tile(id, look, size) {
  let safeId = `sad-${id}`.replace(/[^\w-]/gu, "_"), pad = 4, gap = 4, w = (size.width - pad * 2 - gap * 2) / 3, h = size.height * 0.46, y = (size.height - h) / 2, defs = "", filter = "";
  if (look.effect > 0) {
    let k = Math.min(look.effect, 3);
    defs += `<filter id="${safeId}-s" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="${round2(0.5 * k)}" stdDeviation="${round2(0.4 * k)}" flood-color="#000000" flood-opacity="${round2(0.15 + 0.1 * k)}"/></filter>`, filter = ` filter="url(#${safeId}-s)"`;
  }
  look.bevel && (defs += `<linearGradient id="${safeId}-b" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFFFFF" stop-opacity="0.45"/><stop offset="0.5" stop-color="#FFFFFF" stop-opacity="0"/><stop offset="1" stop-color="#000000" stop-opacity="0.2"/></linearGradient>`);
  let boxes = [0, 1, 2].map((i) => {
    let x = pad + i * (w + gap), fill = safeColor(look.fills[i % look.fills.length], DEFAULTS.accent1), attrs = `x="${round2(x)}" y="${round2(y)}" width="${round2(w)}" height="${round2(h)}" rx="${round2(Math.min(w, h) * 0.12)}"`, body = `<rect ${attrs} fill="${fill}" fill-opacity="${round2(look.opacity)}" stroke="${safeColor(look.line, "#FFFFFF")}" stroke-width="${round2(look.lineWidth)}"${filter}/>`;
    return look.bevel ? `${body}<rect ${attrs} fill="url(#${safeId}-b)"/>` : body;
  }), group = look.spatial ? `<g transform="translate(0 ${round2(size.height * 0.08)}) skewY(-6)">${boxes.join("")}</g>` : boxes.join(""), bg = `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`;
  return renderSvgPreview(size.width, size.height, defs, bg + group);
}
function smartArtColorDefinitionTileSvg(entry, theme, size) {
  let line2 = resolve(theme, entry.preview.line), outlined = entry.preview.line !== "lt1";
  return tile(
    entry.id,
    {
      fills: smartArtDefinitionFills(entry, theme),
      line: line2,
      lineWidth: outlined ? 1.5 : 0.75,
      opacity: entry.preview.transparent ? 0.6 : 1,
      effect: 0,
      bevel: false,
      spatial: false
    },
    size
  );
}
function smartArtStyleDefinitionTileSvg(entry, accent, size) {
  let { line: line2, effect, bevel, camera } = entry.preview;
  return tile(
    entry.id,
    {
      fills: [safeColor(accent, DEFAULTS.accent1)],
      line: "#FFFFFF",
      lineWidth: line2 >= 3 ? 1.75 : line2 > 0 ? 0.75 : 0,
      opacity: 1,
      effect,
      bevel: bevel === true,
      spatial: camera !== void 0
    },
    size
  );
}
var TILE2 = { width: 56, height: 36 }, same = (english) => english;
function smartArtColorsGalleryState(theme, current, t = same) {
  let applied = appliedDiagramNativeId("colors", current);
  return {
    id: "smartArtColors",
    label: t("Change Colors"),
    sections: DIAGRAM_NATIVE_COLOR_SECTIONS.map((section) => ({
      title: t(section.title),
      columns: 5,
      tileWidth: TILE2.width,
      tileHeight: TILE2.height,
      items: DIAGRAM_NATIVE_COLOR_ENTRIES.filter((entry) => entry.category === section.id).map(
        (entry) => ({
          id: entry.id,
          label: t(entry.name),
          applied: entry.id === applied,
          preview: smartArtColorDefinitionTileSvg(entry, theme, TILE2)
        })
      )
    }))
  };
}
function smartArtStylesGalleryState(accent1, current, t = same) {
  let applied = appliedDiagramNativeId("style", current);
  return {
    id: "smartArtStyles",
    label: t("SmartArt Styles"),
    sections: DIAGRAM_NATIVE_STYLE_SECTIONS.map((section) => ({
      title: t(section.title),
      columns: 5,
      tileWidth: TILE2.width,
      tileHeight: TILE2.height,
      items: DIAGRAM_NATIVE_STYLE_ENTRIES.filter((entry) => entry.category === section.id).map(
        (entry) => ({
          id: entry.id,
          label: t(entry.name),
          applied: entry.id === applied,
          preview: smartArtStyleDefinitionTileSvg(entry, accent1, TILE2)
        })
      )
    }))
  };
}
var SmartArtTextPaneController = class {
  /**
   * `pane` adopts an `<office-ui-smartart-text-pane>` the product placed before this module
   * loaded (it loads with the SmartArt engine on first use); without one a new pane is created.
   */
  constructor(doc, host, className, pane) {
    this.host = host;
    let registry = doc.defaultView?.customElements;
    defineSmartArtTextPane(registry), pane && registry?.upgrade(pane), this.pane = pane ?? doc.createElement("office-ui-smartart-text-pane"), this.pane.className = className, this.pane.closable = true, this.pane.hidden = true, this.pane.addEventListener("office-smartart-text-change", (event) => {
      let { id, text } = event.detail;
      host.setText(id, text);
    });
    let request = (name, edit) => this.pane.addEventListener(name, (event) => {
      let { id } = event.detail;
      this.current = id, this.apply(edit(id));
    });
    request("office-smartart-node-add", (id) => ({ kind: "add", position: "after", nodeId: id })), request("office-smartart-node-promote", (id) => ({ kind: "promote", nodeId: id })), request("office-smartart-node-demote", (id) => ({ kind: "demote", nodeId: id })), this.pane.addEventListener("office-smartart-node-remove", (event) => {
      let { id } = event.detail, nodes = this.pane.nodes, index = nodes.findIndex((node) => node.id === id);
      this.current = nodes[index - 1]?.id ?? nodes[index + 1]?.id ?? null, this.apply({ kind: "remove", nodeId: id });
    }), this.pane.addEventListener("office-smartart-node-select", (event) => {
      this.current = event.detail.id;
    }), this.pane.addEventListener("office-smartart-text-pane-close", () => this.setOpen(false));
  }
  host;
  pane;
  paneOpen = false;
  /** The node the text pane (and so Add Shape, Promote...) acts on. */
  current = null;
  get open() {
    return this.paneOpen;
  }
  /** Opens or closes the pane (Text Pane toggle); focuses its current line on opening. */
  setOpen(open) {
    this.paneOpen !== open && (this.paneOpen = open, this.sync(), this.host.toggled(open), open && this.pane.focusSelected());
  }
  /** Puts the pane on a node (a newly inserted diagram's first node, for example). */
  select(nodeId) {
    this.current = nodeId, this.sync();
  }
  /** The node commands act on: the text pane's, else the diagram's last node. */
  currentNode() {
    let nodes = this.host.nodes();
    if (nodes)
      return this.current && nodes.some((node) => node.id === this.current) ? this.current : nodes.at(-1)?.id;
  }
  /**
   * Runs a SmartArt Design node command on the current node; returns false for the commands that
   * are not node edits (`textPane`, `changeLayout`) or when nothing is selected.
   */
  runCommand(key) {
    if (!this.host.nodes()) return false;
    let edit = diagramDesignEdit(key, this.currentNode());
    return edit ? (this.apply(edit), true) : false;
  }
  apply(edit) {
    let nodeId = this.host.edit(edit);
    nodeId && (this.current = nodeId), this.sync();
  }
  /** Shows the pane for the selected diagram while it is open, with its current outline. */
  sync() {
    let nodes = this.host.nodes();
    if (this.pane.hidden = !this.paneOpen || !nodes, !nodes) return;
    this.pane.nodes = diagramNodeOutline(nodes);
    let current = this.currentNode() ?? null;
    this.pane.selected !== current && (this.pane.selected = current);
  }
  /** Translated pane strings; `t` looks up the shared SmartArt UI keys. */
  setLabels(t) {
    this.pane.labels = {
      title: t("Type your text here"),
      placeholder: t("[Text]"),
      close: t("Close"),
      outline: t("SmartArt text"),
      empty: t("This diagram has no shapes with text.")
    };
  }
  /** A new document: no current node, and the pane closed. */
  reset() {
    this.current = null, this.paneOpen = false, this.sync();
  }
};

export { OfficeUiSmartArtPicker, OfficeUiSmartArtTextPane, SmartArtTextPaneController, defineSmartArtPicker, defineSmartArtTextPane, smartArtColorDefinitionTileSvg, smartArtColorsGalleryState, smartArtDefinitionFills, smartArtLayoutTileSvg, smartArtStyleDefinitionTileSvg, smartArtStylesGalleryState, smartArtTileSvg };
