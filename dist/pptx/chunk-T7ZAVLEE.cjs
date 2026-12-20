'use strict';

var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');
var ifDefined_js = require('lit/directives/if-defined.js');

// raw-css:src/menu/menu-item.css?raw
var menu_item_default = ":host {\n	display: block;\n}\n:host([hidden]) {\n	display: none;\n}\nbutton {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	width: 100%;\n	min-height: var(--office-target-size);\n	padding: 0 var(--office-space-2-5) 0 var(--office-space-2);\n	border: 0;\n	border-radius: var(--office-radius-sm);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	text-align: start;\n	cursor: pointer;\n}\nbutton:hover:not(:disabled),\nbutton:focus-visible {\n	background: var(--office-surface);\n	outline: none;\n}\nbutton:disabled {\n	cursor: not-allowed;\n}\nbutton:disabled:not([aria-describedby]),\nbutton:disabled[aria-describedby] #label,\nbutton:disabled[aria-describedby] .check,\nbutton:disabled[aria-describedby] svg {\n	opacity: 0.5;\n}\n#description {\n	display: block;\n	max-inline-size: 32ch;\n	padding-block-end: var(--office-space-1);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n	white-space: normal;\n}\n.check {\n	width: var(--office-icon-size);\n	text-align: center;\n}\nsvg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	flex: none;\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\nsvg:not([data-painted]) {\n	visibility: hidden;\n}\n\n@media (forced-colors: active) {\n	button:focus-visible {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";

// src/menu/menu-item.ts
var OfficeUiMenuItem = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static shadowRootOptions = { ...lit.LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = chunkYKQC6SDC_cjs.controlStyles(menu_item_default);
  static properties = {
    label: { type: String },
    icon: { type: String },
    command: { type: String },
    description: { type: String },
    checked: { type: String },
    disabled: chunkYKQC6SDC_cjs.flag
  };
  /** `title` is a native attribute, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "title"];
  }
  constructor() {
    super();
    this.label = "";
    this.icon = null;
    this.command = null;
    this.description = null;
    this.checked = null;
    this.disabled = false;
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value);
    if (name === "title") this.requestUpdate();
  }
  /** Focus the menuitem itself, so arrow navigation never depends on delegatesFocus. */
  focus(options) {
    this.renderRoot.querySelector("button")?.focus(options);
  }
  onClick() {
    if (!chunkTZF262D7_cjs.present(this.disabled) && this.command)
      this.fire("office-command", { command: this.command });
  }
  render() {
    const checkable = this.checked !== null;
    const on = checkable && this.checked !== "false";
    return lit.html`
			<button
				type="button"
				tabindex="-1"
				role=${checkable ? "menuitemcheckbox" : "menuitem"}
				aria-checked=${ifDefined_js.ifDefined(checkable ? String(on) : void 0)}
				aria-labelledby=${ifDefined_js.ifDefined(this.description ? "label" : void 0)}
				aria-describedby=${ifDefined_js.ifDefined(this.description ? "description" : void 0)}
				title=${this.getAttribute("title") ?? ""}
				?disabled=${chunkTZF262D7_cjs.present(this.disabled)}
				@click=${this.onClick}
			>
				<span class="check" aria-hidden="true">${on ? "\u2713" : ""}</span>${chunkYKQC6SDC_cjs.glyph(this.icon)}<span>
					<span id="label">${this.label}</span>${this.description ? lit.html`<span id="description">${this.description}</span>` : ""}
				</span>
			</button>
		`;
  }
};
var defineMenuItem = chunkTZF262D7_cjs.definer("office-ui-menu-item", () => OfficeUiMenuItem);

// raw-css:src/menu/menu-button.css?raw
var menu_button_default = ":host {\n	display: inline-flex;\n	vertical-align: middle;\n}\n:host([submenu]) {\n	display: flex;\n}\n:host([submenu]) .wrap {\n	width: 100%;\n}\n:host([submenu]) .main {\n	flex: 1;\n	justify-content: flex-start;\n	padding-left: var(--office-space-6);\n}\n.wrap {\n	display: inline-flex;\n	align-items: stretch;\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n}\n:host([variant='stacked']) .wrap {\n	flex-direction: column;\n}\nbutton {\n	box-sizing: border-box;\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	gap: var(--office-space-1);\n	min-width: var(--office-target-size);\n	min-height: var(--office-target-size);\n	padding: 0 var(--office-space-1-5);\n	border: 0;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	cursor: pointer;\n	white-space: nowrap;\n}\n:host([variant='stacked']) .main {\n	flex-direction: column;\n	padding: var(--office-space-1) var(--office-space-1-5) 0;\n}\n/* WCAG 2.5.8: the stacked caret is a minimum-size target. Its face keeps the icon height, as in Office;\n   the rest is a clear border that hangs below the control, so nothing moves. */\n:host([variant='stacked']) .caret {\n	/* The WCAG minimum target is the control height. */\n	--_hang: calc(var(--office-control-height) - var(--office-icon-size-md));\n	min-height: calc(var(--office-icon-size-md) + var(--_hang));\n	margin-bottom: calc(-1 * var(--_hang));\n	padding: 0 var(--office-space-1-5) var(--office-space-0);\n	border-bottom: var(--_hang) solid transparent;\n	background-clip: padding-box;\n}\n:host([variant='stacked']) .caret:is(:hover, [aria-expanded='true']) {\n	background-clip: padding-box;\n}\n:host([variant='stacked']:not([command])) .main {\n	padding-bottom: 0;\n}\n.wrap:hover:not(.disabled) {\n	border-color: var(--office-border);\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-surface);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\nbutton:disabled {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\nbutton[aria-expanded='true'] {\n	background: var(--office-surface);\n}\n.caret svg {\n	width: var(--office-icon-size-sm);\n	height: var(--office-icon-size-sm);\n}\nsvg {\n	width: var(--office-icon-size-ml);\n	height: var(--office-icon-size-ml);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\nsvg:not([data-painted]) {\n	display: none;\n}\n.panel {\n	position: fixed;\n	inset: auto;\n	margin: 0;\n	min-width: var(--office-menu-min-width);\n	padding: var(--office-space-1);\n	box-sizing: border-box;\n	background: var(--office-background);\n	color: var(--office-foreground);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--_office-look-menu-radius, var(--office-radius));\n	box-shadow: var(--_office-look-menu-shadow, var(--office-shadow));\n}\n.panel[hidden] {\n	display: none;\n}\n\n@media (forced-colors: active) {\n	button {\n		color: ButtonText;\n	}\n	button:disabled {\n		color: GrayText;\n	}\n	.panel {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n}\n";

// src/menu/menu-button.ts
function menuOwner(element) {
  for (let parent = element.parentElement; parent; parent = parent.parentElement)
    if (parent instanceof OfficeUiMenuButton) return parent;
  return void 0;
}
var OfficeUiMenuButton = class _OfficeUiMenuButton extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(menu_button_default);
  static properties = {
    label: { type: String },
    icon: { type: String },
    command: { type: String, reflect: true },
    keyshortcuts: { type: String },
    disabled: chunkYKQC6SDC_cjs.flag,
    mainDisabled: { attribute: "main-disabled", ...chunkYKQC6SDC_cjs.flag },
    submenu: chunkYKQC6SDC_cjs.flag,
    iconOnly: { attribute: "icon-only", ...chunkYKQC6SDC_cjs.flag },
    open: { state: true }
  };
  outside;
  /** `title` is a native attribute, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "title"];
  }
  constructor() {
    super();
    this.label = "";
    this.icon = null;
    this.command = null;
    this.keyshortcuts = null;
    this.disabled = false;
    this.mainDisabled = false;
    this.submenu = false;
    this.iconOnly = false;
    this.open = false;
    this.addEventListener("office-command", (event) => {
      if (event.target !== this) this.hide(true);
    });
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value);
    if (name === "title") this.requestUpdate();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.hide(false);
  }
  get panel() {
    return this.renderRoot.querySelector(".panel");
  }
  get split() {
    return this.command !== null;
  }
  get nativePopover() {
    return typeof (this.panel ?? HTMLElement.prototype).showPopover === "function";
  }
  items() {
    return [...this.querySelectorAll("*")].filter(
      (item) => (item instanceof OfficeUiMenuItem || item instanceof _OfficeUiMenuButton && chunkTZF262D7_cjs.present(item.submenu) || item.hasAttribute("data-menu-item")) && !chunkTZF262D7_cjs.present(item.disabled) && !item.hidden && menuOwner(item) === this
    );
  }
  focus(options) {
    this.renderRoot.querySelector(this.split && chunkTZF262D7_cjs.present(this.mainDisabled) ? ".caret" : ".main")?.focus(options);
  }
  toggle() {
    if (chunkTZF262D7_cjs.present(this.submenu)) {
      this.show(0);
      return;
    }
    if (this.open) this.hide(true);
    else this.show(0);
  }
  show(focusIndex) {
    if (chunkTZF262D7_cjs.present(this.disabled)) return;
    if (this.open) {
      this.items()[focusIndex]?.focus();
      return;
    }
    this.fire("office-menu-open", {});
    const parent = menuOwner(this);
    for (const sibling of parent?.items() ?? [])
      if (sibling !== this && sibling instanceof _OfficeUiMenuButton) sibling.hide(false);
    const panel = this.panel;
    const wrap = this.renderRoot.querySelector(".wrap");
    if (!panel || !wrap) return;
    const anchor = wrap.getBoundingClientRect();
    panel.style.left = `${Math.round(anchor.left)}px`;
    panel.style.top = `${Math.round(anchor.bottom + 2)}px`;
    if (panel.hasAttribute("popover")) panel.showPopover?.();
    else {
      this.outside = (event) => {
        if (!event.composedPath().includes(this)) this.hide(false);
      };
      this.ownerDocument.addEventListener("pointerdown", this.outside, true);
    }
    this.open = true;
    this.place(panel, anchor);
    this.items()[focusIndex]?.focus();
  }
  /** Keep the open menu inside the viewport: flip left of the trigger's right edge if needed. */
  place(panel, anchor) {
    const view = this.ownerDocument.defaultView;
    const width = panel.offsetWidth;
    const height = panel.offsetHeight;
    if (!view || !width) return;
    const maxLeft = view.innerWidth - width - 4;
    if (chunkTZF262D7_cjs.present(this.submenu)) {
      panel.style.left = `${Math.round(Math.max(4, Math.min(anchor.right + 2 + width > view.innerWidth ? anchor.left - width - 2 : anchor.right + 2, Math.max(4, maxLeft))))}px`;
      panel.style.top = `${Math.round(Math.max(4, Math.min(anchor.top, view.innerHeight - height - 4)))}px`;
      return;
    }
    const left = anchor.left > maxLeft ? Math.max(4, anchor.right - width) : anchor.left;
    const top = anchor.bottom + 2 + height > view.innerHeight && anchor.top - height - 2 > 0 ? anchor.top - height - 2 : anchor.bottom + 2;
    panel.style.left = `${Math.round(Math.min(left, Math.max(4, maxLeft)))}px`;
    panel.style.top = `${Math.round(top)}px`;
  }
  hide(restoreFocus) {
    if (!this.open) return;
    const panel = this.panel;
    if (panel?.hasAttribute("popover")) {
      try {
        panel.hidePopover?.();
      } catch {
      }
    }
    this.closed();
    if (restoreFocus)
      this.renderRoot.querySelector(this.split ? ".caret" : ".main")?.focus();
  }
  closed() {
    for (const item of this.items()) if (item instanceof _OfficeUiMenuButton) item.hide(false);
    if (this.outside) this.ownerDocument.removeEventListener("pointerdown", this.outside, true);
    this.outside = void 0;
    this.open = false;
  }
  onMain() {
    if (chunkTZF262D7_cjs.present(this.disabled) || this.split && chunkTZF262D7_cjs.present(this.mainDisabled)) return;
    if (this.command) this.fire("office-command", { command: this.command });
    else this.toggle();
  }
  onTriggerKey(event) {
    if ((event.key === "ArrowDown" || chunkTZF262D7_cjs.present(this.submenu) && event.key === "ArrowRight") && !chunkTZF262D7_cjs.present(this.disabled)) {
      event.preventDefault();
      event.stopPropagation();
      this.show(0);
    }
  }
  onMenuKey(event) {
    const items = this.items();
    const from = items.findIndex(
      (item) => item === event.target || item.contains(event.target)
    );
    const move = (index) => {
      event.preventDefault();
      event.stopPropagation();
      items[(index + items.length) % items.length]?.focus();
    };
    if (event.key === "ArrowDown") move(from + 1);
    else if (event.key === "ArrowUp") move(from - 1);
    else if (event.key === "Home") move(0);
    else if (event.key === "End") move(items.length - 1);
    else if (event.key === "Escape" || chunkTZF262D7_cjs.present(this.submenu) && event.key === "ArrowLeft") {
      event.preventDefault();
      event.stopPropagation();
      this.hide(true);
    } else if (event.key === "Tab") this.hide(false);
  }
  willUpdate() {
    if (chunkTZF262D7_cjs.present(this.disabled)) this.hide(false);
  }
  render() {
    const { label, split, open } = this;
    const iconOnly = chunkTZF262D7_cjs.present(this.iconOnly);
    const disabled = chunkTZF262D7_cjs.present(this.disabled);
    const title = this.getAttribute("title") ?? label;
    const popover = this.nativePopover;
    return lit.html`
			<div class="wrap ${disabled ? "disabled" : ""}">
				<button
					class="main"
					part="button"
					type="button"
					title=${title}
					aria-label=${ifDefined_js.ifDefined(iconOnly ? label : void 0)}
					aria-keyshortcuts=${ifDefined_js.ifDefined(this.keyshortcuts || void 0)}
					aria-haspopup=${ifDefined_js.ifDefined(split ? void 0 : "menu")}
					role=${ifDefined_js.ifDefined(chunkTZF262D7_cjs.present(this.submenu) ? "menuitem" : void 0)}
					tabindex=${chunkTZF262D7_cjs.present(this.submenu) ? -1 : 0}
					aria-expanded=${ifDefined_js.ifDefined(split ? void 0 : String(open))}
					?disabled=${disabled || split && chunkTZF262D7_cjs.present(this.mainDisabled)}
					@click=${this.onMain}
					@keydown=${this.onTriggerKey}
					@pointerenter=${() => chunkTZF262D7_cjs.present(this.submenu) && this.show(-1)}
					>${chunkYKQC6SDC_cjs.glyph(this.icon)}<span class="text" ?hidden=${iconOnly}>${label}</span></button
				>
				<!-- Without a split command the caret is decoration on one control, not a second button. -->
				<button
					class="caret"
					part="caret"
					type="button"
					title=${split ? `${label} options` : title}
					aria-label=${ifDefined_js.ifDefined(split ? `${label} options` : void 0)}
					aria-hidden=${ifDefined_js.ifDefined(split ? void 0 : "true")}
					aria-haspopup="menu"
					aria-expanded=${String(open)}
					tabindex=${split ? 0 : -1}
					?disabled=${disabled}
					@click=${() => !disabled && this.toggle()}
					@keydown=${this.onTriggerKey}
					>${chunkYKQC6SDC_cjs.glyph(chunkTZF262D7_cjs.present(this.submenu) ? "chevronRight" : "chevronDown", "chevron")}</button
				>
			</div>
			<div
				class="panel"
				role="menu"
				popover=${ifDefined_js.ifDefined(popover ? "auto" : void 0)}
				?hidden=${!popover && !open}
				@toggle=${(event) => event.newState === "closed" && this.closed()}
				@keydown=${this.onMenuKey}
			>
				<slot></slot>
			</div>
		`;
  }
};
var defineMenuButton = chunkTZF262D7_cjs.definer("office-ui-menu-button", () => OfficeUiMenuButton);

exports.defineMenuButton = defineMenuButton;
exports.defineMenuItem = defineMenuItem;
