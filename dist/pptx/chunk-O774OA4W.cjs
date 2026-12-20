'use strict';

var chunkRAJSISPT_cjs = require('./chunk-RAJSISPT.cjs');
var chunkWICUYWD3_cjs = require('./chunk-WICUYWD3.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');

// raw-css:src/smartart/smartart-picker.css?raw
var smartart_picker_default = ":host {\n	display: grid;\n	grid-template-columns: minmax(\n			calc(var(--office-space-6) * 5),\n			calc(var(--office-space-4) * 10)\n		) minmax(0, 1fr) minmax(calc(var(--office-space-4) * 10), calc(var(--office-space-5) * 11));\n	gap: var(--office-space-3);\n	min-height: calc(var(--office-space-5) * 14);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size);\n	color: var(--office-foreground);\n}\n[hidden] {\n	display: none !important;\n}\n.categories {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-1);\n	padding-right: var(--office-space-2);\n	border-right: var(--office-border-width) solid var(--office-border);\n}\n.category {\n	min-height: var(--office-control-height-md);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	text-align: left;\n	cursor: pointer;\n}\n.category:hover {\n	background: var(--office-surface);\n}\n.category[aria-pressed='true'] {\n	background: var(--office-selected);\n	border-color: var(--office-accent);\n}\n.layouts {\n	display: grid;\n	grid-template-columns: repeat(3, minmax(0, 1fr));\n	align-content: start;\n	gap: var(--office-space-2);\n	max-height: calc(var(--office-space-6) * 15);\n	overflow-y: auto;\n	padding: var(--office-space-1);\n}\n.layout {\n	display: flex;\n	flex-direction: column;\n	align-items: center;\n	gap: var(--office-space-1);\n	padding: var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n}\n.layout:hover {\n	background: var(--office-surface);\n}\n.layout[aria-selected='true'] {\n	border-color: var(--office-accent);\n	background: var(--office-selected);\n}\n.tile {\n	display: flex;\n	align-items: center;\n	justify-content: center;\n	width: calc(var(--office-space-4) * 4);\n	height: calc(var(--office-space-5) * 2);\n	overflow: hidden;\n	pointer-events: none;\n}\n.tile > * {\n	max-width: 100%;\n	max-height: 100%;\n}\n.name {\n	font-size: var(--office-font-size-2xs);\n	line-height: 1.2;\n	text-align: center;\n}\n.details {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-2);\n	min-width: 0;\n}\n.preview {\n	display: flex;\n	align-items: center;\n	justify-content: center;\n	aspect-ratio: 200 / 125;\n	overflow: hidden;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n}\n.preview > * {\n	max-width: 100%;\n	max-height: 100%;\n}\n.title {\n	margin: 0;\n	font-size: var(--office-font-size);\n	font-weight: 600;\n}\n.description {\n	margin: 0;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n}\n.items {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-1);\n}\n.items > span {\n	font-size: var(--office-font-size-sm);\n	color: var(--office-muted-foreground);\n}\ntextarea {\n	box-sizing: border-box;\n	width: 100%;\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: inherit;\n	font: inherit;\n	resize: vertical;\n}\nbutton:focus-visible,\ntextarea:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: 0;\n}\n@media (max-width: 40em) {\n	:host {\n		grid-template-columns: minmax(0, 1fr);\n	}\n	.categories {\n		flex-direction: row;\n		flex-wrap: wrap;\n		padding-right: 0;\n		border-right: 0;\n	}\n}\n@media (forced-colors: active) {\n	.category[aria-pressed='true'],\n	.layout[aria-selected='true'] {\n		border-color: Highlight;\n		outline: var(--office-focus-width) solid Highlight;\n	}\n}\n";

// src/smartart/smartart-picker.ts
var ENGLISH = {
  categories: "SmartArt categories",
  layouts: "SmartArt layouts",
  items: "Items (one per line)"
};
var TILE = { width: 64, height: 40 };
var PREVIEW = { width: 200, height: 125 };
var COLUMNS = 3;
var sameItems = (a, b) => a.length === b.length && a.every((item, index) => item === b[index]);
var OfficeUiSmartArtPicker = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(smartart_picker_default);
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
    super();
    this.itemsEditor = false;
    this.accent = null;
  }
  get categories() {
    return this.categoryList;
  }
  set categories(value) {
    this.categoryList = value;
    if (!value.some((category) => category.id === this.shown)) this.showCategory(value[0]?.id);
    this.requestUpdate("categories");
  }
  get layouts() {
    return this.layoutList;
  }
  set layouts(value) {
    this.layoutList = value;
    this.previews.clear();
    if (!value.some((layout) => layout.id === this.choice.layout)) this.showCategory(this.shown);
    this.requestUpdate("layouts");
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...ENGLISH, ...value };
    this.requestUpdate("labels");
  }
  get drawPreview() {
    return this.draw;
  }
  set drawPreview(value) {
    this.draw = value;
    this.previews.clear();
    this.requestUpdate("drawPreview");
  }
  /** The category whose layouts the gallery shows. */
  get category() {
    return this.shown;
  }
  set category(value) {
    this.showCategory(value);
    this.requestUpdate("category");
  }
  /** The choice; `items` leaves out blank lines and surrounding spaces. */
  get value() {
    const items = this.choice.items.map((item) => item.trim()).filter(Boolean);
    return { layout: this.choice.layout, items };
  }
  set value(value) {
    this.choice = { layout: value.layout, items: [...value.items] };
    const layout = this.layoutList.find((entry) => entry.id === value.layout);
    if (layout) this.shown = layout.category;
    this.requestUpdate("value");
  }
  /** Shows `id`'s layouts and selects the first, unless the choice is already one of them. */
  showCategory(id) {
    this.shown = id ?? "";
    const current = this.layoutList.find((layout) => layout.id === this.choice.layout);
    if (current?.category === this.shown) return;
    const first = this.layoutList.find((layout) => layout.category === this.shown);
    this.choice = { layout: first?.id ?? "", items: [...first?.defaultItems ?? []] };
  }
  pick(layout) {
    const previous = this.layoutList.find((entry) => entry.id === this.choice.layout);
    const edited = previous && !sameItems(this.choice.items, previous.defaultItems ?? []);
    this.choice = {
      layout: layout.id,
      items: edited ? this.choice.items : [...layout.defaultItems ?? []]
    };
    this.requestUpdate("value");
    this.fire("office-smartart-change", this.value);
  }
  chooseCategory(id) {
    const before = this.choice.layout;
    this.showCategory(id);
    this.requestUpdate("category");
    if (this.choice.layout !== before) this.fire("office-smartart-change", this.value);
  }
  visible() {
    return this.layoutList.filter((layout) => layout.category === this.shown);
  }
  onTileKey(event, index) {
    const layouts = this.visible();
    const step = {
      ArrowRight: 1,
      ArrowLeft: -1,
      ArrowDown: COLUMNS,
      ArrowUp: -COLUMNS
    };
    let next;
    if (event.key in step)
      next = Math.min(layouts.length - 1, Math.max(0, index + step[event.key]));
    else if (event.key === "Home") next = 0;
    else if (event.key === "End") next = layouts.length - 1;
    else if (event.key === "Enter") {
      event.preventDefault();
      this.fire("office-smartart-activate", this.value);
      return;
    }
    const layout = next === void 0 ? void 0 : layouts[next];
    if (!layout) return;
    event.preventDefault();
    this.pick(layout);
    [...this.renderRoot.querySelectorAll("[data-layout]")].find((tile) => tile.dataset.layout === layout.id)?.focus();
  }
  preview(layout, tile) {
    const key = `${tile ? "t" : "p"}:${layout.id}`;
    if (this.previews.has(key)) return this.previews.get(key) ?? null;
    const size = tile ? TILE : PREVIEW;
    let drawn;
    try {
      drawn = this.draw?.(layout, size, tile);
    } catch {
      drawn = void 0;
    }
    const svg = drawn ?? chunkRAJSISPT_cjs.smartArtLayoutTileSvg(layout.family ?? layout.category, this.accent ?? void 0, size);
    const node = typeof svg === "string" ? chunkWICUYWD3_cjs.parseSvgPreview(this.ownerDocument, svg) : svg;
    this.previews.set(key, node);
    return node;
  }
  render() {
    const text = this.text;
    const layouts = this.visible();
    const chosen = this.layoutList.find((layout) => layout.id === this.choice.layout);
    const category = this.categoryList.find((entry) => entry.id === this.shown);
    const focusable = layouts.some((layout) => layout.id === this.choice.layout) ? this.choice.layout : layouts[0]?.id;
    return lit.html`<nav class="categories" aria-label=${text.categories}
				>${this.categoryList.map(
      (entry) => lit.html`<button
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
      (layout, index) => lit.html`<button
							type="button"
							class="layout"
							role="option"
							data-layout=${layout.id}
							title=${layout.label}
							aria-selected=${layout.id === this.choice.layout ? "true" : "false"}
							tabindex=${layout.id === focusable ? "0" : "-1"}
							@click=${() => this.pick(layout)}
							@dblclick=${() => {
        this.pick(layout);
        this.fire("office-smartart-activate", this.value);
      }}
							@keydown=${(event) => this.onTileKey(event, index)}
							><span class="tile" aria-hidden="true">${this.preview(layout, true) ?? lit.nothing}</span
							><span class="name">${layout.label}</span></button
						>`
    )}</div
			><div class="details" aria-live="polite"
				>${chosen ? lit.html`<div class="preview" aria-hidden="true"
									>${this.preview(chosen, false) ?? lit.nothing}</div
								><h3 class="title">${chosen.label}</h3
								>${category?.description ? lit.html`<p class="description">${category.description}</p>` : lit.nothing}` : lit.nothing}${this.itemsEditor ? lit.html`<label class="items"
								><span>${text.items}</span
								><textarea
									data-key="items"
									rows="5"
									aria-label=${text.items}
									.value=${this.choice.items.join("\n")}
									@input=${(event) => {
      const value = event.target.value;
      this.choice = { ...this.choice, items: value.split("\n") };
      this.fire("office-smartart-change", this.value);
    }}
								></textarea>
							</label>` : lit.nothing}</div
			>`;
  }
};
var defineSmartArtPicker = chunkTZF262D7_cjs.definer(
  "office-ui-smartart-picker",
  () => OfficeUiSmartArtPicker
);

exports.defineSmartArtPicker = defineSmartArtPicker;
