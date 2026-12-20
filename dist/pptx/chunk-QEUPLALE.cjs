'use strict';

var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');
var ifDefined_js = require('lit/directives/if-defined.js');
var keyed_js = require('lit/directives/keyed.js');
var styleMap_js = require('lit/directives/style-map.js');

// src/form/select-menu.ts
var SELECT_OPTION_ATTRIBUTES = [
  "value",
  "disabled",
  "label",
  "selected",
  "hidden",
  "data-display-label",
  "data-description",
  "style"
];
function collectSelectChoices(options) {
  return options.map((option) => {
    const parent = option.parentElement;
    const group = parent?.localName === "optgroup" ? parent : null;
    return {
      value: option.value,
      label: option.label || option.textContent?.trim() || "",
      disabled: option.disabled || Boolean(group?.disabled),
      hidden: Boolean(option.hidden) || Boolean(group?.hidden),
      group: group?.label ?? "",
      ...option.dataset.displayLabel ? { displayLabel: option.dataset.displayLabel } : {},
      ...option.dataset.description ? { description: option.dataset.description } : {},
      ...option.style.fontFamily ? { fontFamily: option.style.fontFamily } : {}
    };
  });
}
function tokenPx(el, name, fallback) {
  const value = el.ownerDocument.defaultView?.getComputedStyle(el).getPropertyValue(name).trim();
  const px = value?.endsWith("px") ? parseFloat(value) : NaN;
  return Number.isFinite(px) ? px : fallback;
}
function positionSelectMenu(menu, trigger, host) {
  const view = menu.ownerDocument.defaultView;
  const rect = trigger.getBoundingClientRect();
  const margin = tokenPx(host, "--office-space-2", 8);
  const gap = tokenPx(host, "--office-space-1", 4);
  const width = Math.max(0, view.innerWidth - margin * 2);
  const below = Math.max(0, view.innerHeight - rect.bottom - gap - margin);
  const above = Math.max(0, rect.top - gap - margin);
  menu.style.minWidth = `${Math.min(rect.width, width)}px`;
  menu.style.maxWidth = `${width}px`;
  const cap = host.getAttribute("data-font-picker") === "family" ? tokenPx(host, "--office-font-picker-max-height", 320) : tokenPx(host, "--office-select-max-height", 240);
  menu.style.maxHeight = `${cap}px`;
  const preferred = menu.getBoundingClientRect().height;
  const flip = below < preferred && above > below;
  menu.style.maxHeight = `${Math.min(cap, flip ? above : below)}px`;
  const { height, width: menuWidth } = menu.getBoundingClientRect();
  menu.style.top = `${Math.max(margin, flip ? rect.top - gap - height : rect.bottom + gap)}px`;
  menu.style.left = `${Math.max(margin, Math.min(rect.left, view.innerWidth - menuWidth - margin))}px`;
}
function nextSelectActive(choices, active, step) {
  for (let i = 0; i < choices.length; i++) {
    active = (active + step + choices.length) % choices.length;
    if (!choices[active].disabled && !choices[active].hidden) return active;
  }
  return active;
}
var SELECT_PAGE_SIZE = 8;
function pageSelectActive(choices, active, direction) {
  const usable = (index) => !choices[index]?.disabled && !choices[index]?.hidden;
  const last = choices.length - 1;
  const target = Math.max(0, Math.min(last, Math.max(active, 0) + direction * SELECT_PAGE_SIZE));
  for (let index = target; index >= 0 && index <= last; index -= direction)
    if (usable(index)) return index;
  return active;
}

// raw-css:src/form/select.css?raw
var select_default = "/*\n * `variant=\"ribbon-font\"` and `variant=\"ribbon-icon\"` are the compact ribbon combo and icon\n * picker; `data-font-picker=\"family\"` widens and lengthens the popup. Moved from pptx-viewer\n * (`select-styles.ts`, `select-ribbon-styles.ts`) and expressed in tokens.\n */\n:host {\n	display: inline-block;\n	box-sizing: border-box;\n	min-width: 0;\n	max-width: 100%;\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	vertical-align: middle;\n}\n:host([disabled]) {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\nbutton {\n	box-sizing: border-box;\n	width: 100%;\n	min-height: var(--office-field-height);\n	display: flex;\n	align-items: center;\n	justify-content: space-between;\n	gap: var(--office-space-2-5);\n	padding: var(--office-space-1) var(--office-space-1-5);\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-field-radius);\n	background: var(--office-select-background);\n	color: inherit;\n	font: inherit;\n	font-size: inherit;\n	text-align: start;\n	cursor: pointer;\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\nbutton:disabled {\n	cursor: not-allowed;\n}\n.value {\n	overflow: hidden;\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.chevron svg {\n	display: none;\n}\n.chevron {\n	flex: none;\n	width: var(--office-chevron-size);\n	height: var(--office-chevron-size);\n	margin: 0 var(--office-space-0) var(--office-space-0) 0;\n	border-right: calc(var(--office-border-width) * 1.5) solid currentColor;\n	border-bottom: calc(var(--office-border-width) * 1.5) solid currentColor;\n	transform: rotate(45deg);\n}\n:host([open]) .chevron {\n	margin: var(--office-space-0) var(--office-space-0) 0 0;\n	transform: rotate(225deg);\n}\n\n.menu {\n	box-sizing: border-box;\n	position: fixed;\n	margin: 0;\n	padding: var(--office-space-1);\n	min-width: var(--office-select-menu-min-width);\n	max-height: min(var(--office-select-max-height), 50vh);\n	overflow: auto;\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-field-radius);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow);\n	font: inherit;\n	font-size: inherit;\n}\n.menu:not(:popover-open):not([data-fallback-open]) {\n	display: none;\n}\n.option {\n	display: block;\n	box-sizing: border-box;\n	width: 100%;\n	padding: var(--office-space-1-5) var(--office-space-2);\n	border-radius: var(--office-radius-sm);\n	cursor: pointer;\n	white-space: nowrap;\n}\n.group {\n	padding: var(--office-space-1-5) var(--office-space-2) var(--office-space-0);\n	color: var(--office-muted-foreground);\n	font-size: 0.9em;\n	font-weight: var(--office-font-weight-bold);\n}\n.option:not([aria-disabled='true']):hover,\n.option[data-active]:not([aria-selected='true']) {\n	background: var(--office-select-option-active);\n}\n.option[aria-selected='true'] {\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\n.option[aria-selected='true']:hover {\n	filter: brightness(1.08);\n}\n.option[aria-disabled='true'] {\n	opacity: 0.45;\n	cursor: not-allowed;\n}\n.description {\n	flex: none;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-2xs);\n}\n\n/* Ribbon variants */\n:host([variant^='ribbon-'][disabled]) {\n	opacity: 0.4;\n}\n:host([variant^='ribbon-']) button {\n	height: var(--office-ribbon-combo-height);\n	min-height: var(--office-ribbon-combo-height);\n	padding: var(--office-space-1) var(--office-space-2);\n	gap: var(--office-space-1);\n	border: var(--office-border-width) solid\n		color-mix(in oklab, var(--office-border) 60%, transparent);\n	border-radius: var(--office-radius-sm);\n	font-size: var(--office-font-size-sm);\n	background: color-mix(in oklab, var(--office-background) 60%, transparent);\n	color: var(--office-foreground);\n}\n:host([variant^='ribbon-']) .value {\n	flex: 1;\n	min-width: 0;\n}\n:host([variant^='ribbon-']) .chevron {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	margin: 0;\n	border: 0;\n	transform: none;\n}\n:host([variant^='ribbon-']) .chevron svg {\n	display: block;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n}\n:host([variant='ribbon-font']) .chevron {\n	color: var(--office-muted-foreground);\n}\n:host([variant='ribbon-font'][data-font-picker='size']) button {\n	padding-inline: var(--office-space-1-5);\n}\n:host([variant='ribbon-icon']) button {\n	width: var(--office-ribbon-icon-select-width);\n	gap: var(--office-space-1-5);\n	padding: var(--office-space-1-5) var(--office-space-2-5);\n	border: 0;\n	background: var(--office-surface);\n	justify-content: center;\n}\n:host([variant='ribbon-icon']) :is(.value, .chevron) {\n	display: none;\n}\n::slotted(svg[slot='icon']) {\n	display: block;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	flex: none;\n}\n:host([variant^='ribbon-']) button:hover:not(:disabled) {\n	background: var(--office-selected);\n}\n:host([variant^='ribbon-']) .menu {\n	width: var(--office-select-ribbon-menu-width);\n	padding: var(--office-space-1) 0;\n	border-radius: var(--office-radius-lg);\n	font-size: var(--office-font-size-sm);\n}\n:host([data-font-picker='family']) .menu {\n	width: var(--office-font-picker-width);\n}\n:host([variant^='ribbon-']) .option {\n	display: flex;\n	justify-content: space-between;\n	gap: var(--office-space-3);\n	padding: var(--office-space-1-5) var(--office-space-3);\n	border-radius: 0;\n}\n:host([variant^='ribbon-']) .option[aria-selected='true'] {\n	background: transparent;\n	color: var(--office-foreground);\n}\n:host([variant^='ribbon-']) .option:hover,\n:host([variant^='ribbon-']) .option[data-active] {\n	background: var(--office-surface);\n	filter: none;\n}\n:host([variant^='ribbon-']) .group {\n	padding: var(--office-space-2) var(--office-space-3) var(--office-space-1);\n	text-transform: uppercase;\n	letter-spacing: 0.02em;\n	font-size: var(--office-font-size-2xs);\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	button,\n	:host([variant^='ribbon-']) button {\n		min-height: var(--office-target-size-touch);\n	}\n	:host([variant^='ribbon-']) button {\n		height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	button,\n	.menu {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	.option[aria-selected='true'],\n	.option[data-active],\n	.option:not([aria-disabled='true']):hover,\n	:host([variant^='ribbon-']) .option[aria-selected='true'],\n	:host([variant^='ribbon-']) .option[data-active],\n	:host([variant^='ribbon-']) .option:hover {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";

// src/form/select.ts
var uid = 0;
var OfficeUiSelect = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static formAssociated = true;
  static shadowRootOptions = { ...lit.LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = chunkYKQC6SDC_cjs.controlStyles(select_default);
  static properties = {
    // `value` and `options` are derived from the `<option>` children, so they have accessors.
    value: { type: String, reflect: true, noAccessor: true },
    disabled: chunkYKQC6SDC_cjs.flag,
    open: chunkYKQC6SDC_cjs.flag,
    active: { state: true },
    choices: { state: true },
    opened: { state: true }
  };
  /** Attributes the trigger renders from: a change repaints it (a relabel on a language switch). */
  static watched = [
    "aria-label",
    "aria-description",
    "variant",
    "data-font-picker",
    "commit-on-reselect"
  ];
  internals;
  observer;
  menuId = `office-ui-select-options-${++uid}`;
  requested = null;
  data = [];
  refreshFrame = 0;
  search = "";
  searchTimer = 0;
  defaultValue = "";
  constructor() {
    super();
    this.disabled = false;
    this.open = false;
    this.active = -1;
    this.choices = [];
    this.opened = false;
    try {
      this.internals = this.attachInternals();
    } catch {
      this.internals = void 0;
    }
    const Observer = this.ownerDocument.defaultView?.MutationObserver;
    this.observer = Observer ? new Observer(() => {
      const view = this.ownerDocument.defaultView;
      if (this.refreshFrame || !view) return;
      this.refreshFrame = view.requestAnimationFrame(() => {
        this.refreshFrame = 0;
        this.refresh();
      });
    }) : void 0;
  }
  /** The `<option>` children, or the programmatic options when there are none. */
  get options() {
    const children = [...this.querySelectorAll("option")];
    return children.length ? children : this.data;
  }
  set options(next) {
    this.data = [...next];
    this.refresh();
  }
  get value() {
    const requested = this.requested;
    const choices = this.choices.length ? this.choices : this.collect();
    if (requested !== null && this.getAttribute("variant") === "ribbon-font") return requested;
    if (requested !== null && (!choices.length || choices.some((c) => c.value === requested)))
      return requested;
    return [...this.querySelectorAll("option")].find((option) => option.selected)?.value ?? choices.find((choice) => !choice.disabled && !choice.hidden)?.value ?? choices[0]?.value ?? requested ?? "";
  }
  set value(next) {
    this.requested = String(next ?? "");
    this.requestUpdate("value", void 0);
  }
  get selectedIndex() {
    return this.options.findIndex((option) => option.value === this.value);
  }
  set selectedIndex(index) {
    this.value = this.options[index]?.value ?? "";
  }
  get menu() {
    return this.renderRoot.querySelector(".menu");
  }
  get trigger() {
    return this.renderRoot.querySelector("button");
  }
  focus(options) {
    this.trigger?.focus(options);
  }
  formResetCallback() {
    this.value = this.defaultValue;
  }
  formDisabledCallback(disabled) {
    this.disabled = disabled;
  }
  connectedCallback() {
    this.defaultValue = this.getAttribute("value") ?? "";
    this.observer?.observe(this, {
      childList: true,
      subtree: true,
      attributes: true,
      characterData: true,
      attributeFilter: SELECT_OPTION_ATTRIBUTES
    });
    this.choices = this.collect();
    super.connectedCallback();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.open = false;
    this.closePopup();
    const view = this.ownerDocument.defaultView;
    view?.clearTimeout(this.searchTimer);
    this.searchTimer = 0;
    this.search = "";
    this.observer?.disconnect();
    if (this.refreshFrame) view?.cancelAnimationFrame(this.refreshFrame);
    this.refreshFrame = 0;
  }
  collect() {
    const children = [...this.querySelectorAll("option")];
    if (children.length) return collectSelectChoices(children);
    return this.data.map((option) => ({
      value: option.value,
      label: option.label,
      disabled: option.disabled === true,
      hidden: false,
      group: ""
    }));
  }
  /** Re-read the choices after the `<option>` children or the `options` data changed. */
  refresh() {
    this.choices = this.collect();
    this.requestUpdate();
  }
  isUsable(choice) {
    return Boolean(choice) && !choice.disabled && !choice.hidden;
  }
  show() {
    this.choices = this.collect();
    if (chunkTZF262D7_cjs.present(this.disabled) || this.open || !this.choices.some((c) => this.isUsable(c))) return;
    const selected = this.choices.findIndex((c) => c.value === this.value && this.isUsable(c));
    this.active = selected >= 0 ? selected : this.choices.findIndex((c) => this.isUsable(c));
    this.opened = true;
    this.open = true;
  }
  close() {
    this.open = false;
  }
  /** The popup is a top-layer popover: show or hide it as `open` changes. */
  openPopup() {
    const menu = this.menu;
    if (!menu) return;
    if (typeof menu.showPopover === "function") menu.showPopover();
    this.position();
    const view = this.ownerDocument.defaultView;
    this.ownerDocument.addEventListener("pointerdown", this.onOutside, true);
    view?.addEventListener("resize", this.position);
    view?.addEventListener("scroll", this.onScroll, true);
  }
  closePopup() {
    const view = this.ownerDocument.defaultView;
    view?.clearTimeout(this.searchTimer);
    this.search = "";
    try {
      if (this.menu?.matches(":popover-open")) this.menu.hidePopover();
    } catch {
    }
    this.ownerDocument.removeEventListener("pointerdown", this.onOutside, true);
    view?.removeEventListener("resize", this.position);
    view?.removeEventListener("scroll", this.onScroll, true);
  }
  onOutside = (event) => {
    if (!event.composedPath().includes(this)) this.close();
  };
  /**
   * A scroll that carries the trigger out of its scroll container's visible area closes the
   * list, as a native select does, rather than leaving it floating over the ribbon; any other
   * scroll re-places it. Scrolling inside the list itself changes nothing.
   */
  onScroll = (event) => {
    const { menu, trigger } = this;
    if (!this.open || !menu || !trigger) return;
    const source = event.target;
    if (source === this || source instanceof Node && (source === menu || menu.contains(source)))
      return;
    if (source instanceof Element && composedContains(source, this)) {
      const box = trigger.getBoundingClientRect();
      const clip = source.getBoundingClientRect();
      if (box.top < clip.top - 1 || box.bottom > clip.bottom + 1) {
        this.close();
        return;
      }
    }
    this.position();
  };
  position = () => {
    const { menu, trigger } = this;
    if (this.open && menu && trigger) positionSelectMenu(menu, trigger, this);
  };
  move(step) {
    if (!this.open) this.show();
    if (this.open) this.active = nextSelectActive(this.choices, this.active, step);
  }
  commit(index) {
    const choice = this.choices[index];
    if (!choice || !this.isUsable(choice)) return;
    const changed = this.value !== choice.value;
    this.value = choice.value;
    this.close();
    this.trigger?.focus();
    if (changed || this.hasAttribute("commit-on-reselect")) {
      this.dispatchEvent(new Event("input", { bubbles: true, composed: true }));
      this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
    }
  }
  onKeyDown(event) {
    if (chunkTZF262D7_cjs.present(this.disabled)) return;
    const stop = () => {
      event.preventDefault();
      event.stopPropagation();
    };
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      stop();
      this.move(event.key === "ArrowDown" ? 1 : -1);
    } else if (event.key === "Home" || event.key === "End") {
      stop();
      this.show();
      this.active = event.key === "Home" ? nextSelectActive(this.choices, -1, 1) : nextSelectActive(this.choices, 0, -1);
    } else if (event.key === "PageUp" || event.key === "PageDown") {
      stop();
      this.show();
      this.active = pageSelectActive(this.choices, this.active, event.key === "PageDown" ? 1 : -1);
    } else if (event.key === "Enter" || event.key === " ") {
      stop();
      if (this.open) this.commit(this.active);
      else this.show();
    } else if (event.key === "Escape" && this.open) {
      stop();
      this.close();
      this.trigger?.focus();
    } else if (event.key === "Tab") this.close();
    else if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.stopPropagation();
      this.typeAhead(event.key);
    }
  }
  typeAhead(key) {
    const view = this.ownerDocument.defaultView;
    this.search += key.toLocaleLowerCase();
    view?.clearTimeout(this.searchTimer);
    this.searchTimer = view?.setTimeout(() => {
      this.search = "";
    }, 700) ?? 0;
    this.show();
    const index = this.choices.findIndex(
      (choice) => this.isUsable(choice) && choice.label.toLocaleLowerCase().startsWith(this.search)
    );
    if (index >= 0) this.active = index;
  }
  willUpdate() {
    this.choices = this.collect();
    if (this.requested === null && this.choices.length) {
      this.requested = this.value;
      this.requestUpdate("value", void 0);
    }
    this.internals?.setFormValue?.(chunkTZF262D7_cjs.present(this.disabled) ? null : this.value);
    if (chunkTZF262D7_cjs.present(this.disabled) && this.open) this.open = false;
  }
  updated(changed) {
    if (changed.has("open")) {
      if (this.open) this.openPopup();
      else if (changed.get("open") !== void 0) this.closePopup();
    }
    if (this.open) {
      this.position();
      this.menu?.querySelector("[data-active]")?.scrollIntoView?.({ block: "nearest" });
    }
  }
  optionTemplates() {
    let previousGroup = "";
    return this.choices.map((choice, index) => {
      if (choice.hidden) return "";
      const heading = choice.group && choice.group !== previousGroup ? lit.html`<div class="group" role="presentation">${choice.group}</div>` : "";
      previousGroup = choice.group;
      const text = choice.displayLabel ?? choice.label;
      const note = choice.description ? lit.html`<span class="description">${choice.description}</span>` : "";
      return lit.html`${heading}<div
					class="option"
					role="option"
					id="${this.menuId}-${index}"
					data-index=${index}
					?data-active=${this.open && index === this.active}
					aria-selected=${String(choice.value === this.value)}
					aria-disabled=${String(choice.disabled)}
					style=${styleMap_js.styleMap({ "font-family": choice.fontFamily })}
					>${text}${note}</div
				>`;
    });
  }
  render() {
    const value = this.value;
    const shown = this.choices.find((choice) => choice.value === value);
    const name = this.getAttribute("aria-label");
    const open = chunkTZF262D7_cjs.present(this.open);
    const native = typeof HTMLElement.prototype.showPopover === "function";
    return lit.html`
			<button
				part="trigger"
				type="button"
				role="combobox"
				aria-haspopup="listbox"
				aria-expanded=${String(open)}
				aria-controls=${this.menuId}
				aria-label=${ifDefined_js.ifDefined(name ?? void 0)}
				aria-description=${ifDefined_js.ifDefined(this.getAttribute("aria-description") ?? void 0)}
				aria-activedescendant=${ifDefined_js.ifDefined(
      open && this.active >= 0 ? `${this.menuId}-${this.active}` : void 0
    )}
				?disabled=${chunkTZF262D7_cjs.present(this.disabled)}
				@click=${() => this.open ? this.close() : this.show()}
				@keydown=${this.onKeyDown}
			>
				<slot name="icon"></slot>
				<span class="value" part="value">${shown?.displayLabel ?? shown?.label ?? value}</span>
				<span class="chevron" part="indicator" aria-hidden="true">
					<svg
						viewBox="0 0 24 24"
						fill="none"
						stroke="currentColor"
						stroke-width="2"
						stroke-linecap="round"
						stroke-linejoin="round"
					>
						<path d="m6 9 6 6 6-6"></path>
					</svg>
				</span>
			</button>
			<div
				class="menu"
				id=${this.menuId}
				role="listbox"
				popover="manual"
				part="popup"
				?data-fallback-open=${open && !native}
				@pointerdown=${(event) => {
      if (event.target.closest("[data-index]")) event.preventDefault();
    }}
				@click=${(event) => {
      const target = event.target.closest("[data-index]");
      if (target) this.commit(Number(target.dataset.index));
    }}
			>
				${this.querySelector('[slot="custom"]') ? lit.html`<slot name="custom"></slot>` : ""}
				${this.opened ? keyed_js.keyed(value, this.optionTemplates()) : ""}
			</div>
		`;
  }
};
var defineSelect = chunkTZF262D7_cjs.definer("office-ui-select", () => OfficeUiSelect);
function composedContains(ancestor, node) {
  for (let current = node; current; ) {
    if (current === ancestor) return true;
    current = current instanceof ShadowRoot ? current.host : current.parentNode;
  }
  return false;
}

exports.defineSelect = defineSelect;
