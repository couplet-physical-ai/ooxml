import { DEFAULT_INK_PENS_LABELS, INK_PEN_COLORS } from './chunk-LBNASNNP.js';
export { DEFAULT_INK_PENS_LABELS, INK_PEN_COLORS } from './chunk-LBNASNNP.js';
import { OfficeElement, controlStyles, flag, emit, definer } from './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { html, nothing } from 'lit';
import { inkThicknessPx, INK_PEN_THICKNESSES_MM } from 'ooxml-core/drawingml';

// raw-css:src/ink/ink-pens.css?raw
var ink_pens_default = `/* The Draw tab's pen strip: each pen a tall toggle showing its colour and thickness. */
:host {
	display: inline-block;
	vertical-align: top;
	/* The ribbon's own font, in the strip and its menu. */
	font: inherit;
	color: var(--office-foreground);
}
.strip {
	display: flex;
	align-items: stretch;
	gap: 2px;
	height: var(--office-command-large-height);
}
.pen {
	position: relative;
	display: flex;
	align-items: center;
	justify-content: center;
	box-sizing: border-box;
	width: 28px;
	padding: 2px 2px 8px;
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: inherit;
	cursor: pointer;
}
.pen:hover:not([aria-disabled='true']) {
	background: var(--office-selected);
}
.pen[aria-pressed='true'] {
	background: var(--office-command-active);
	border-color: var(--office-accent);
}
.pen:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.pen[aria-disabled='true'] {
	cursor: default;
	opacity: 0.45;
}
.pen svg,
.thickness span {
	/* A pen's colour is what it draws: keep it in forced colours too. */
	forced-color-adjust: none;
}
.pen svg {
	display: block;
	width: 20px;
	height: 36px;
	overflow: visible;
}
.paper {
	/* Ink colours read against paper in every theme, as on the page they draw on. */
	fill: var(--office-paper);
	stroke: var(--office-control-border);
	stroke-width: 1;
}
.colors {
	display: block;
	margin-top: 8px;
}
.more-input {
	position: absolute;
	width: 1px;
	height: 1px;
	opacity: 0;
	pointer-events: none;
}
.pen .caret {
	position: absolute;
	left: 50%;
	bottom: 1px;
	width: 8px;
	height: 5px;
	translate: -50% 0;
	fill: none;
	stroke: currentColor;
	stroke-width: 1.4;
}
.menu {
	position: fixed;
	z-index: var(--office-z-popover);
	box-sizing: border-box;
	width: 248px;
	max-height: calc(100vh - 16px);
	overflow: auto;
	padding: 8px;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow-lg);
}
.menu[hidden] {
	display: none;
}
.heading {
	margin: 4px 2px 6px;
	font-weight: var(--office-font-weight-bold);
}
.thicknesses {
	display: grid;
	grid-template-columns: repeat(5, 1fr);
	gap: 4px;
}
.thickness,
.remove {
	box-sizing: border-box;
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: inherit;
	cursor: pointer;
}
.thickness {
	display: flex;
	align-items: center;
	justify-content: center;
	height: 32px;
}
.thickness span {
	display: block;
	width: 26px;
	border-radius: var(--office-radius-full);
	background: currentColor;
}
.thickness:hover,
.remove:hover {
	background: var(--office-selected);
}
.thickness[aria-checked='true'] {
	border-color: var(--office-accent);
}
.thickness:focus-visible,
.remove:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
}
.remove {
	display: block;
	width: 100%;
	margin-top: 8px;
	padding: 6px 8px;
	text-align: start;
	border-top-color: var(--office-border);
}
.remove:disabled {
	cursor: default;
	opacity: 0.45;
}
@media (forced-colors: active) {
	.pen[aria-pressed='true'],
	.thickness[aria-checked='true'] {
		border-color: Highlight;
	}
}
`;
var choices = (pen) => pen.kind === "highlighter" ? INK_PEN_THICKNESSES_MM.highlighter : INK_PEN_THICKNESSES_MM.pen;
function inkPenThicknessMm(pen) {
  return choices(pen).reduce(
    (best, mm) => Math.abs(inkThicknessPx(mm) - pen.width) < Math.abs(inkThicknessPx(best) - pen.width) ? mm : best
  );
}
function palette(labels) {
  return INK_PEN_COLORS.map(({ value, name }) => {
    let label = labels.colorNames?.[name] ?? name;
    return { name: label, base: { hex: value.toLowerCase(), label }, variants: [] };
  });
}
function moreColors(event) {
  let input = event.currentTarget.closest(".menu")?.querySelector(".more-input");
  if (input)
    try {
      input.showPicker();
    } catch {
      input.click();
    }
}
function menuKey(event) {
  let menu = event.currentTarget;
  if (event.key === "Tab") {
    let stops = [
      menu.querySelector('.thickness[tabindex="0"]'),
      menu.querySelector("office-ui-color-grid"),
      menu.querySelector(".remove:not(:disabled)")
    ].filter((stop) => !!stop), root = menu.getRootNode(), at2 = stops.findIndex((stop) => stop === root.activeElement), next2 = stops[(at2 + (event.shiftKey ? -1 : 1) + stops.length) % stops.length];
    event.preventDefault(), event.stopPropagation(), next2?.focus();
    return;
  }
  let radios = [...menu.querySelectorAll(".thickness")], at = radios.indexOf(event.target), step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key];
  if (at < 0 || !step) return;
  event.preventDefault(), event.stopPropagation();
  let next = radios[(at + step + radios.length) % radios.length];
  next?.click(), menu.querySelector(`.thickness[data-mm="${next?.dataset.mm}"]`)?.focus();
}
function penMenu(host) {
  let { labels, pen } = host, current = inkPenThicknessMm(pen);
  return html`<div class="menu" role="dialog" aria-label=${host.name} @keydown=${menuKey}
		><div class="heading" id="thickness">${labels.thickness}</div
		><div class="thicknesses" role="radiogroup" aria-labelledby="thickness"
			>${choices(pen).map((mm) => {
    let px = inkThicknessPx(mm), on = current === mm, name = `${host.mm(mm)} mm`;
    return html`<button
					type="button"
					class="thickness"
					role="radio"
					data-mm=${mm}
					tabindex=${on ? "0" : "-1"}
					aria-checked=${String(on)}
					aria-label=${name}
					title=${name}
					@click=${() => host.change({ width: px })}
					><span style=${`height:${Math.max(1, Math.min(14, px))}px;color:${pen.color}`}></span
				></button>`;
  })}</div
		><office-ui-color-grid
			class="colors"
			.palette=${palette(labels)}
			.value=${pen.color.toLowerCase()}
			label=${labels.colors}
			theme-heading=${labels.colors}
			standard-heading=${labels.standardColors ?? "Standard Colors"}
			more-label=${labels.moreColors}
			@office-color-pick=${(event) => host.change({ color: event.detail.color.toUpperCase() })}
			@office-color-more=${moreColors}
		></office-ui-color-grid
		><input
			class="more-input"
			type="color"
			tabindex="-1"
			aria-hidden="true"
			.value=${pen.color.toLowerCase()}
			@change=${(event) => host.change({ color: event.target.value.toUpperCase() })}
		/><button
			type="button"
			class="remove"
			?disabled=${!host.removable}
			@click=${() => host.remove()}
			>${labels.remove}</button
		></div
	>`;
}

// src/ink/ink-pens.ts
var COLOR = /^#[\da-f]{6}$/iu, OfficeUiInkPens = class extends OfficeElement {
  static styles = controlStyles(ink_pens_default);
  static properties = {
    pens: { attribute: false },
    selected: { type: Number },
    disabled: { ...flag, reflect: true },
    disabledReason: { type: String, attribute: "disabled-reason" },
    labels: { attribute: false }
  };
  #open = -1;
  /** The pen that takes the strip's one tab stop. */
  #focus = 0;
  #justOpened = false;
  /** The pen to focus once the strip has updated (after Delete Pen). */
  #refocus = -1;
  #listening = false;
  #outside = (event) => {
    event.composedPath().includes(this) || this.close();
  };
  #key = (event) => {
    event.key !== "Escape" || this.#open < 0 || (event.preventDefault(), event.stopPropagation(), this.#closeToPen());
  };
  /** Focus leaving the strip and its menu closes the menu, which keeps no focus of its own. */
  #focusOut = (event) => {
    let next = event.relatedTarget;
    this.#open < 0 || !(next instanceof Node) || next !== this && !this.contains(next) && !this.renderRoot.contains(next) && this.close();
  };
  constructor() {
    super(), this.pens = [], this.selected = -1, this.disabled = false, this.disabledReason = "", this.labels = DEFAULT_INK_PENS_LABELS, this.addEventListener("focusout", this.#focusOut);
  }
  #closeToPen() {
    let index = this.#open;
    this.close(), this.renderRoot.querySelector(`.pen[data-index="${index}"]`)?.focus();
  }
  /** A thickness in the strip's language (`0,5` in German). */
  #mm(mm) {
    try {
      return new Intl.NumberFormat(this.labels.locale).format(mm);
    } catch {
      return String(mm);
    }
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.close();
  }
  /** Closes a pen's settings menu. */
  close() {
    this.#open < 0 || (this.#open = -1, this.#listen(false), this.requestUpdate());
  }
  #listen(on) {
    if (on === this.#listening) return;
    this.#listening = on;
    let doc = this.ownerDocument;
    on ? (doc.addEventListener("pointerdown", this.#outside, true), doc.addEventListener("keydown", this.#key, true)) : (doc.removeEventListener("pointerdown", this.#outside, true), doc.removeEventListener("keydown", this.#key, true));
  }
  #name(pen) {
    let labels = this.labels, color = labels.colorNames?.[INK_PEN_COLORS.find((c) => c.value === pen.color.toUpperCase())?.name ?? ""];
    return labels.pen.replace("{kind}", labels.kinds[pen.kind] ?? pen.kind).replace("{size}", this.#mm(inkPenThicknessMm(pen))).replace("{color}", color ?? pen.color.toUpperCase());
  }
  #pick(index) {
    this.disabled || (index === this.selected ? (this.#open = this.#open === index ? -1 : index, this.#justOpened = this.#open >= 0, this.#listen(this.#open >= 0), this.requestUpdate()) : this.close(), emit(this, "office-ink-pen-select", { index }));
  }
  #change(change) {
    let index = this.#open;
    index < 0 || emit(this, "office-ink-pen-change", { index, ...change });
  }
  updated() {
    if (this.#refocus >= 0) {
      let pen = this.renderRoot.querySelector(
        `.pen[data-index="${this.#refocus}"]`
      );
      this.#refocus = -1, pen?.focus();
    }
    let menu = this.renderRoot.querySelector(".menu");
    menu && this.#justOpened && (this.#justOpened = false, queueMicrotask(() => menu.querySelector('.thickness[tabindex="0"]')?.focus()));
    let anchor = this.renderRoot.querySelector(`.pen[data-index="${this.#open}"]`);
    if (!menu || !anchor || this.#open < 0) return;
    let view = this.ownerDocument.defaultView, width = view?.innerWidth ?? 1024, height = view?.innerHeight ?? 768, box = anchor.getBoundingClientRect(), own = menu.getBoundingClientRect(), left = Math.max(8, Math.min(box.left, width - own.width - 8)), below = box.bottom + 4, top = below + own.height <= height - 8 ? below : Math.max(8, box.top - own.height - 4);
    menu.style.left = `${left}px`, menu.style.top = `${top}px`;
  }
  /** A pen drawn as Office draws it in the gallery: a stroke in its colour and thickness on paper. */
  #swatch(pen) {
    let color = COLOR.test(pen.color) ? pen.color : "#000000", width = Math.max(1.5, Math.min(10, pen.width)), opacity = pen.kind === "highlighter" ? 0.5 : pen.kind === "pencil" ? 0.75 : 1;
    return html`<svg viewBox="0 0 22 40" aria-hidden="true">
			<rect class="paper" x="0.5" y="0.5" width="21" height="39" rx="3"></rect>
			<path
				d="M11 6C3 12 19 18 11 24S5 32 11 35"
				fill="none"
				stroke=${color}
				stroke-width=${width}
				stroke-opacity=${opacity}
				stroke-linecap=${pen.kind === "highlighter" ? "butt" : "round"}
			></path>
		</svg>`;
  }
  #keydown(event) {
    let buttons = [...this.renderRoot.querySelectorAll(".pen")], at = buttons.indexOf(event.target);
    if (at < 0) return;
    if (event.key === "ArrowDown" && at === this.selected && this.#open < 0) {
      event.preventDefault(), this.#pick(at);
      return;
    }
    let step = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0, next = event.key === "Home" ? 0 : event.key === "End" ? buttons.length - 1 : at + step;
    !step && event.key !== "Home" && event.key !== "End" || next < 0 || next >= buttons.length || (event.preventDefault(), event.stopPropagation(), this.#focus = next, this.requestUpdate(), buttons[next]?.focus());
  }
  render() {
    let labels = this.labels, open = this.pens[this.#open], reason = this.disabled ? this.disabledReason : "";
    return html`<div class="strip" role="group" aria-label=${labels.group}
				>${this.pens.map((pen, index) => {
      let name = this.#name(pen), stop = this.selected >= 0 ? this.selected : Math.min(this.#focus, this.pens.length - 1);
      return html`<button
						type="button"
						class="pen"
						data-index=${index}
						tabindex=${index === stop ? "0" : "-1"}
						@keydown=${(event) => this.#keydown(event)}
						aria-label=${name}
						title=${reason ? `${name}: ${reason}` : `${name}
${labels.description}`}
						aria-pressed=${String(index === this.selected)}
						aria-haspopup=${index === this.selected ? "dialog" : nothing}
						aria-expanded=${index === this.selected ? String(this.#open === index) : nothing}
						aria-description=${reason || nothing}
						aria-disabled=${this.disabled ? "true" : nothing}
						@click=${() => this.#pick(index)}
						>${this.#swatch(pen)}${index === this.selected ? html`<svg class="caret" viewBox="0 0 10 6" aria-hidden="true"><path d="M1 1l4 4 4-4"></path></svg>` : nothing}</button
					>`;
    })}</div
			>${open ? this.#menu(open) : nothing}`;
  }
  #menu(open) {
    return penMenu({
      labels: this.labels,
      pen: open,
      name: this.#name(open),
      mm: (value) => this.#mm(value),
      change: (change) => this.#change(change),
      removable: this.pens.length > 1,
      remove: () => {
        let index = this.#open;
        this.close(), this.#refocus = Math.max(0, Math.min(index, this.pens.length - 2)), emit(this, "office-ink-pen-remove", { index });
      }
    });
  }
}, defineInkPens = definer("office-ui-ink-pens", () => OfficeUiInkPens);

export { OfficeUiInkPens, defineInkPens, inkPenThicknessMm };
