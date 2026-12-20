import { OfficeUiCheckable } from './chunk-MAEH2HZS.js';
import { glyph } from './chunk-LC3J4FK3.js';
import { controlStyles, definer, OfficeElement, flag, present } from './chunk-RC3W3CDI.js';
import { html, LitElement } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';

// raw-css:src/form/switch.css?raw
var switch_default = `/* Switch metrics are tokens so a host (a title bar) can size it: --office-switch-width, -height,
 * -border-width, -knob-size, -knob-offset, -knob-travel, -track, -track-on, -thumb, -thumb-on. */
:host {
	--_w: var(--office-switch-width);
	--_h: var(--office-switch-height);
	--_b: var(--office-switch-border-width);
	--_k: var(--office-switch-knob-size);
	--_o: var(--office-switch-knob-offset);
	display: inline-block;
	box-sizing: border-box;
	position: relative;
	width: var(--_w);
	height: var(--_h);
	flex: none;
	border: var(--_b) solid var(--office-switch-border);
	border-radius: var(--office-radius-full);
	background: var(--office-switch-track);
	cursor: pointer;
	vertical-align: middle;
	touch-action: manipulation;
	transition: background-color var(--office-duration);
}
.knob {
	display: block;
	position: absolute;
	top: calc((var(--_h) - 2 * var(--_b) - var(--_k)) / 2);
	left: var(--_o);
	width: var(--_k);
	height: var(--_k);
	border-radius: 50%;
	background: var(--office-switch-thumb);
	box-shadow: var(--office-shadow-sm);
	transition: transform var(--office-duration);
}
:host([checked]) {
	border-color: var(--office-switch-track-on);
	background: var(--office-switch-track-on);
}
:host([checked]) .knob {
	transform: translateX(
		var(--office-switch-knob-travel, calc(var(--_w) - var(--_k) - 2 * var(--_o) - 2 * var(--_b)))
	);
	background: var(--office-switch-thumb-on);
}
:host(:focus-visible) {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
:host([disabled]) {
	opacity: 0.5;
	cursor: not-allowed;
}
svg {
	display: none;
}

@media (pointer: coarse), (max-width: 767px) {
	:host {
		--_w: var(--office-switch-width-touch);
		--_h: var(--office-switch-height-touch);
		--_k: var(--office-switch-knob-size-touch);
	}
}
@media (forced-colors: active) {
	:host {
		border-color: CanvasText;
		background: Canvas;
		forced-color-adjust: none;
	}
	.knob {
		background: CanvasText;
	}
	:host([checked]) {
		border-color: Highlight;
		background: Highlight;
	}
	:host([checked]) .knob {
		background: HighlightText;
	}
}
`;

// src/form/switch.ts
var OfficeUiSwitch = class extends OfficeUiCheckable {
  static styles = controlStyles(switch_default);
  semantics = "switch";
  render() {
    return html`${this.renderCheck()}<span class="knob" part="knob"></span>`;
  }
}, defineSwitch = definer("office-ui-switch", () => OfficeUiSwitch);

// raw-css:src/menu/menu-item.css?raw
var menu_item_default = `:host {
	display: block;
}
:host([hidden]) {
	display: none;
}
button {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
	width: 100%;
	min-height: var(--office-target-size);
	padding: 0 var(--office-space-2-5) 0 var(--office-space-2);
	border: 0;
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: inherit;
	font: inherit;
	font-size: var(--office-font-size-sm);
	text-align: start;
	cursor: pointer;
}
button:hover:not(:disabled),
button:focus-visible {
	background: var(--office-surface);
	outline: none;
}
button:disabled {
	cursor: not-allowed;
}
button:disabled:not([aria-describedby]),
button:disabled[aria-describedby] #label,
button:disabled[aria-describedby] .check,
button:disabled[aria-describedby] svg {
	opacity: 0.5;
}
#description {
	display: block;
	max-inline-size: 32ch;
	padding-block-end: var(--office-space-1);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
	white-space: normal;
}
.check {
	width: var(--office-icon-size);
	text-align: center;
}
svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	flex: none;
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
svg:not([data-painted]) {
	visibility: hidden;
}

@media (forced-colors: active) {
	button:focus-visible {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// src/menu/menu-item.ts
var OfficeUiMenuItem = class extends OfficeElement {
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(menu_item_default);
  static properties = {
    label: { type: String },
    icon: { type: String },
    command: { type: String },
    description: { type: String },
    checked: { type: String },
    disabled: flag
  };
  /** `title` is a native attribute, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "title"];
  }
  constructor() {
    super(), this.label = "", this.icon = null, this.command = null, this.description = null, this.checked = null, this.disabled = false;
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value), name === "title" && this.requestUpdate();
  }
  /** Focus the menuitem itself, so arrow navigation never depends on delegatesFocus. */
  focus(options) {
    this.renderRoot.querySelector("button")?.focus(options);
  }
  onClick() {
    !present(this.disabled) && this.command && this.fire("office-command", { command: this.command });
  }
  render() {
    let checkable = this.checked !== null, on = checkable && this.checked !== "false";
    return html`
			<button
				type="button"
				tabindex="-1"
				role=${checkable ? "menuitemcheckbox" : "menuitem"}
				aria-checked=${ifDefined(checkable ? String(on) : void 0)}
				aria-labelledby=${ifDefined(this.description ? "label" : void 0)}
				aria-describedby=${ifDefined(this.description ? "description" : void 0)}
				title=${this.getAttribute("title") ?? ""}
				?disabled=${present(this.disabled)}
				@click=${this.onClick}
			>
				<span class="check" aria-hidden="true">${on ? "\u2713" : ""}</span>${glyph(this.icon)}<span>
					<span id="label">${this.label}</span>${this.description ? html`<span id="description">${this.description}</span>` : ""}
				</span>
			</button>
		`;
  }
}, defineMenuItem = definer("office-ui-menu-item", () => OfficeUiMenuItem);

// raw-css:src/menu/menu-button.css?raw
var menu_button_default = `:host {
	display: inline-flex;
	vertical-align: middle;
}
:host([submenu]) {
	display: flex;
}
:host([submenu]) .wrap {
	width: 100%;
}
:host([submenu]) .main {
	flex: 1;
	justify-content: flex-start;
	padding-left: var(--office-space-6);
}
.wrap {
	display: inline-flex;
	align-items: stretch;
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
}
:host([variant='stacked']) .wrap {
	flex-direction: column;
}
button {
	box-sizing: border-box;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: var(--office-space-1);
	min-width: var(--office-target-size);
	min-height: var(--office-target-size);
	padding: 0 var(--office-space-1-5);
	border: 0;
	border-radius: var(--office-radius);
	background: transparent;
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size-sm);
	cursor: pointer;
	white-space: nowrap;
}
:host([variant='stacked']) .main {
	flex-direction: column;
	padding: var(--office-space-1) var(--office-space-1-5) 0;
}
/* WCAG 2.5.8: the stacked caret is a minimum-size target. Its face keeps the icon height, as in Office;
   the rest is a clear border that hangs below the control, so nothing moves. */
:host([variant='stacked']) .caret {
	/* The WCAG minimum target is the control height. */
	--_hang: calc(var(--office-control-height) - var(--office-icon-size-md));
	min-height: calc(var(--office-icon-size-md) + var(--_hang));
	margin-bottom: calc(-1 * var(--_hang));
	padding: 0 var(--office-space-1-5) var(--office-space-0);
	border-bottom: var(--_hang) solid transparent;
	background-clip: padding-box;
}
:host([variant='stacked']) .caret:is(:hover, [aria-expanded='true']) {
	background-clip: padding-box;
}
:host([variant='stacked']:not([command])) .main {
	padding-bottom: 0;
}
.wrap:hover:not(.disabled) {
	border-color: var(--office-border);
}
button:hover:not(:disabled) {
	background: var(--office-surface);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
button:disabled {
	opacity: 0.5;
	cursor: not-allowed;
}
button[aria-expanded='true'] {
	background: var(--office-surface);
}
.caret svg {
	width: var(--office-icon-size-sm);
	height: var(--office-icon-size-sm);
}
svg {
	width: var(--office-icon-size-ml);
	height: var(--office-icon-size-ml);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
svg:not([data-painted]) {
	display: none;
}
.panel {
	position: fixed;
	inset: auto;
	margin: 0;
	min-width: var(--office-menu-min-width);
	padding: var(--office-space-1);
	box-sizing: border-box;
	background: var(--office-background);
	color: var(--office-foreground);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--_office-look-menu-radius, var(--office-radius));
	box-shadow: var(--_office-look-menu-shadow, var(--office-shadow));
}
.panel[hidden] {
	display: none;
}

@media (forced-colors: active) {
	button {
		color: ButtonText;
	}
	button:disabled {
		color: GrayText;
	}
	.panel {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
}
`;

// src/menu/menu-button.ts
function menuOwner(element) {
  for (let parent = element.parentElement; parent; parent = parent.parentElement)
    if (parent instanceof OfficeUiMenuButton) return parent;
}
var OfficeUiMenuButton = class _OfficeUiMenuButton extends OfficeElement {
  static styles = controlStyles(menu_button_default);
  static properties = {
    label: { type: String },
    icon: { type: String },
    command: { type: String, reflect: true },
    keyshortcuts: { type: String },
    disabled: flag,
    mainDisabled: { attribute: "main-disabled", ...flag },
    submenu: flag,
    iconOnly: { attribute: "icon-only", ...flag },
    open: { state: true }
  };
  outside;
  /** `title` is a native attribute, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "title"];
  }
  constructor() {
    super(), this.label = "", this.icon = null, this.command = null, this.keyshortcuts = null, this.disabled = false, this.mainDisabled = false, this.submenu = false, this.iconOnly = false, this.open = false, this.addEventListener("office-command", (event) => {
      event.target !== this && this.hide(true);
    });
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value), name === "title" && this.requestUpdate();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.hide(false);
  }
  get panel() {
    return this.renderRoot.querySelector(".panel");
  }
  get split() {
    return this.command !== null;
  }
  get nativePopover() {
    return typeof (this.panel ?? HTMLElement.prototype).showPopover == "function";
  }
  items() {
    return [...this.querySelectorAll("*")].filter(
      (item) => (item instanceof OfficeUiMenuItem || item instanceof _OfficeUiMenuButton && present(item.submenu) || item.hasAttribute("data-menu-item")) && !present(item.disabled) && !item.hidden && menuOwner(item) === this
    );
  }
  focus(options) {
    this.renderRoot.querySelector(this.split && present(this.mainDisabled) ? ".caret" : ".main")?.focus(options);
  }
  toggle() {
    if (present(this.submenu)) {
      this.show(0);
      return;
    }
    this.open ? this.hide(true) : this.show(0);
  }
  show(focusIndex) {
    if (present(this.disabled)) return;
    if (this.open) {
      this.items()[focusIndex]?.focus();
      return;
    }
    this.fire("office-menu-open", {});
    let parent = menuOwner(this);
    for (let sibling of parent?.items() ?? [])
      sibling !== this && sibling instanceof _OfficeUiMenuButton && sibling.hide(false);
    let panel = this.panel, wrap = this.renderRoot.querySelector(".wrap");
    if (!panel || !wrap) return;
    let anchor = wrap.getBoundingClientRect();
    panel.style.left = `${Math.round(anchor.left)}px`, panel.style.top = `${Math.round(anchor.bottom + 2)}px`, panel.hasAttribute("popover") ? panel.showPopover?.() : (this.outside = (event) => {
      event.composedPath().includes(this) || this.hide(false);
    }, this.ownerDocument.addEventListener("pointerdown", this.outside, true)), this.open = true, this.place(panel, anchor), this.items()[focusIndex]?.focus();
  }
  /** Keep the open menu inside the viewport: flip left of the trigger's right edge if needed. */
  place(panel, anchor) {
    let view = this.ownerDocument.defaultView, width = panel.offsetWidth, height = panel.offsetHeight;
    if (!view || !width) return;
    let maxLeft = view.innerWidth - width - 4;
    if (present(this.submenu)) {
      panel.style.left = `${Math.round(Math.max(4, Math.min(anchor.right + 2 + width > view.innerWidth ? anchor.left - width - 2 : anchor.right + 2, Math.max(4, maxLeft))))}px`, panel.style.top = `${Math.round(Math.max(4, Math.min(anchor.top, view.innerHeight - height - 4)))}px`;
      return;
    }
    let left = anchor.left > maxLeft ? Math.max(4, anchor.right - width) : anchor.left, top = anchor.bottom + 2 + height > view.innerHeight && anchor.top - height - 2 > 0 ? anchor.top - height - 2 : anchor.bottom + 2;
    panel.style.left = `${Math.round(Math.min(left, Math.max(4, maxLeft)))}px`, panel.style.top = `${Math.round(top)}px`;
  }
  hide(restoreFocus) {
    if (!this.open) return;
    let panel = this.panel;
    if (panel?.hasAttribute("popover"))
      try {
        panel.hidePopover?.();
      } catch {
      }
    this.closed(), restoreFocus && this.renderRoot.querySelector(this.split ? ".caret" : ".main")?.focus();
  }
  closed() {
    for (let item of this.items()) item instanceof _OfficeUiMenuButton && item.hide(false);
    this.outside && this.ownerDocument.removeEventListener("pointerdown", this.outside, true), this.outside = void 0, this.open = false;
  }
  onMain() {
    present(this.disabled) || this.split && present(this.mainDisabled) || (this.command ? this.fire("office-command", { command: this.command }) : this.toggle());
  }
  onTriggerKey(event) {
    (event.key === "ArrowDown" || present(this.submenu) && event.key === "ArrowRight") && !present(this.disabled) && (event.preventDefault(), event.stopPropagation(), this.show(0));
  }
  onMenuKey(event) {
    let items = this.items(), from = items.findIndex(
      (item) => item === event.target || item.contains(event.target)
    ), move = (index) => {
      event.preventDefault(), event.stopPropagation(), items[(index + items.length) % items.length]?.focus();
    };
    event.key === "ArrowDown" ? move(from + 1) : event.key === "ArrowUp" ? move(from - 1) : event.key === "Home" ? move(0) : event.key === "End" ? move(items.length - 1) : event.key === "Escape" || present(this.submenu) && event.key === "ArrowLeft" ? (event.preventDefault(), event.stopPropagation(), this.hide(true)) : event.key === "Tab" && this.hide(false);
  }
  willUpdate() {
    present(this.disabled) && this.hide(false);
  }
  render() {
    let { label, split, open } = this, iconOnly = present(this.iconOnly), disabled = present(this.disabled), title = this.getAttribute("title") ?? label, popover = this.nativePopover;
    return html`
			<div class="wrap ${disabled ? "disabled" : ""}">
				<button
					class="main"
					part="button"
					type="button"
					title=${title}
					aria-label=${ifDefined(iconOnly ? label : void 0)}
					aria-keyshortcuts=${ifDefined(this.keyshortcuts || void 0)}
					aria-haspopup=${ifDefined(split ? void 0 : "menu")}
					role=${ifDefined(present(this.submenu) ? "menuitem" : void 0)}
					tabindex=${present(this.submenu) ? -1 : 0}
					aria-expanded=${ifDefined(split ? void 0 : String(open))}
					?disabled=${disabled || split && present(this.mainDisabled)}
					@click=${this.onMain}
					@keydown=${this.onTriggerKey}
					@pointerenter=${() => present(this.submenu) && this.show(-1)}
					>${glyph(this.icon)}<span class="text" ?hidden=${iconOnly}>${label}</span></button
				>
				<!-- Without a split command the caret is decoration on one control, not a second button. -->
				<button
					class="caret"
					part="caret"
					type="button"
					title=${split ? `${label} options` : title}
					aria-label=${ifDefined(split ? `${label} options` : void 0)}
					aria-hidden=${ifDefined(split ? void 0 : "true")}
					aria-haspopup="menu"
					aria-expanded=${String(open)}
					tabindex=${split ? 0 : -1}
					?disabled=${disabled}
					@click=${() => !disabled && this.toggle()}
					@keydown=${this.onTriggerKey}
					>${glyph(present(this.submenu) ? "chevronRight" : "chevronDown", "chevron")}</button
				>
			</div>
			<div
				class="panel"
				role="menu"
				popover=${ifDefined(popover ? "auto" : void 0)}
				?hidden=${!popover && !open}
				@toggle=${(event) => event.newState === "closed" && this.closed()}
				@keydown=${this.onMenuKey}
			>
				<slot></slot>
			</div>
		`;
  }
}, defineMenuButton = definer("office-ui-menu-button", () => OfficeUiMenuButton);

export { defineMenuButton, defineMenuItem, defineSwitch };
