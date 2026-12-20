'use strict';

var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');
var ifDefined_js = require('lit/directives/if-defined.js');

// raw-css:src/ribbon/button.css?raw
var button_default = ":host {\n	display: inline-flex;\n	vertical-align: middle;\n}\nbutton {\n	box-sizing: border-box;\n	position: relative;\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	gap: var(--office-space-1-5);\n	min-width: var(--office-target-size);\n	min-height: var(--office-target-size);\n	padding: 0 var(--office-space-2);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	cursor: pointer;\n	white-space: nowrap;\n}\n:host([variant='stacked']) button {\n	flex-direction: column;\n	padding: var(--office-space-1) var(--office-space-2);\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-surface);\n}\nbutton:active:not(:disabled) {\n	background: var(--office-selected);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\nbutton[aria-pressed='true'],\nbutton[aria-expanded='true'] {\n	border-color: var(--office-accent);\n	background: var(--office-surface);\n}\n:host([active]) button {\n	background: var(--office-command-active);\n	color: var(--office-accent-ink);\n}\nbutton:disabled {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\nimg.glyph,\nsvg {\n	width: var(--office-icon-size-ml);\n	height: var(--office-icon-size-ml);\n	flex: none;\n	color: var(--office-command-icon-color);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\nimg.glyph {\n	object-fit: contain;\n}\nsvg.glyph:not([data-painted]) {\n	display: none;\n}\n.label[hidden],\n.caret[hidden],\n.badge[hidden] {\n	display: none;\n}\n/* Office trails a menu chevron after the last line of the label. */\n.caret {\n	display: inline-block;\n	width: var(--office-icon-size-xs);\n	height: var(--office-icon-size-xs);\n	margin-inline-start: var(--office-space-0);\n	vertical-align: middle;\n	color: var(--office-muted-foreground);\n}\n.badge {\n	position: absolute;\n	top: 0;\n	inset-inline-end: 0;\n	padding: 0 var(--office-space-0);\n	border-radius: var(--office-radius-full);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n	font-size: var(--office-font-size-3xs);\n}\n\n/* Large ribbon command: a big glyph above a two-line label. */\n:host([size='large']) button {\n	flex-direction: column;\n	justify-content: flex-start;\n	gap: var(--office-space-0);\n	min-width: var(--office-command-large-min-width);\n	max-width: var(--office-command-large-max-width);\n	height: var(--office-command-large-height);\n	padding: var(--office-space-0) var(--office-space-1);\n	border: 0;\n	white-space: normal;\n	text-align: center;\n	line-height: var(--office-line-height-tight);\n}\n:host([size='large']) .glyph {\n	width: var(--office-command-large-icon);\n	height: var(--office-command-large-icon);\n}\n\n/* Small ribbon command: icon and label in one row. */\n:host([size='small']) button {\n	justify-content: flex-start;\n	min-width: 0;\n	height: var(--office-control-height);\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-1-5);\n	border: 0;\n	text-align: start;\n}\n:host([size='small']) .glyph {\n	width: var(--office-command-small-icon);\n	height: var(--office-command-small-icon);\n}\n\n/* Tall, label-less tool tiles (pens, erasers). */\n:host([icon-only][tall]) button {\n	min-width: var(--office-command-tall-min-width);\n	height: var(--office-command-tall-height);\n	padding: var(--office-space-1);\n}\n:host([icon-only][tall]) svg.glyph {\n	width: var(--office-command-tall-icon);\n	height: var(--office-command-tall-icon);\n}\n:host([icon-only][tall][active]) button {\n	box-shadow: inset 0 0 0 var(--office-border-width) var(--office-accent);\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	:host([size='small']) button {\n		min-height: var(--office-target-size-touch);\n	}\n	:host([icon-only]) button {\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	button {\n		border-color: ButtonText;\n		color: ButtonText;\n		background: ButtonFace;\n	}\n	img.glyph,\n	svg {\n		color: ButtonText;\n	}\n	button:disabled {\n		color: GrayText;\n		border-color: GrayText;\n	}\n	button[aria-pressed='true'],\n	button[aria-expanded='true'],\n	:host([active]) button,\n	:host([icon-only][tall][active]) button {\n		/* No text backplate: it would paint Canvas behind the HighlightText label. */\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n		box-shadow: none;\n	}\n	button[aria-pressed='true'] svg,\n	button[aria-expanded='true'] svg,\n	:host([active]) button img.glyph,\n	svg {\n		forced-color-adjust: none;\n		color: HighlightText;\n	}\n}\n";

// src/ribbon/button.ts
var asAttribute = (value) => value === void 0 ? void 0 : String(value);
var OfficeUiButton = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-command";
  static idAttribute = "command";
  static detailKey = "command";
  static shadowRootOptions = { ...lit.LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = chunkYKQC6SDC_cjs.controlStyles(button_default);
  static properties = { disabled: chunkYKQC6SDC_cjs.flag, pressed: chunkYKQC6SDC_cjs.triState };
  /** Everything else is an attribute, as it always was (see `OfficeElement.watched`). */
  static watched = [
    "label",
    "icon",
    "icon-image",
    "command",
    "badge",
    "caret",
    "keyshortcuts",
    "size",
    "variant",
    "active",
    "tall",
    "icon-only",
    "expanded",
    "title",
    "aria-description"
  ];
  constructor() {
    super();
    this.disabled = false;
  }
  /** The registered icon to draw; a product subclass may map names onto its glyph set. */
  iconName() {
    return this.getAttribute("icon");
  }
  /** The tooltip: `title`, else the label of an icon-only button; a product may always show it. */
  tooltip(label, iconOnly) {
    return this.getAttribute("title") ?? (iconOnly ? label : "");
  }
  /** Whether the trailing menu chevron shows. */
  showsCaret() {
    const caret = this.getAttribute("caret");
    return caret !== null && caret !== "false";
  }
  onKeydown(event) {
    if ((event.key === " " || event.key === "Enter") && !event.ctrlKey && !event.metaKey && !event.altKey)
      event.stopPropagation();
  }
  onClick() {
    const { requestEvent, idAttribute, detailKey } = this.constructor;
    const id = this.getAttribute(idAttribute);
    if (!chunkTZF262D7_cjs.present(this.disabled) && id) this.fire(requestEvent, { [detailKey]: id });
  }
  render() {
    const label = this.getAttribute("label") ?? "";
    const image = this.getAttribute("icon-image");
    const png = image && image.length <= 2 * 1024 * 1024 && /^data:image\/png;base64,[a-z0-9+/]+={0,2}$/i.test(image) ? image : void 0;
    const iconOnly = this.hasAttribute("icon-only");
    const badge = this.getAttribute("badge") ?? "";
    const expanded = this.getAttribute("expanded");
    const tooltip = this.tooltip(label, iconOnly);
    return lit.html`<button
			part="button"
			type="button"
			?disabled=${chunkTZF262D7_cjs.present(this.disabled)}
			title=${tooltip || lit.nothing}
			aria-label=${ifDefined_js.ifDefined(iconOnly && label ? label : void 0)}
			aria-description=${this.getAttribute("aria-description") ?? lit.nothing}
			aria-keyshortcuts=${ifDefined_js.ifDefined(this.getAttribute("keyshortcuts") || void 0)}
			aria-pressed=${ifDefined_js.ifDefined(asAttribute(this.pressed))}
			aria-expanded=${ifDefined_js.ifDefined(expanded === null ? void 0 : String(expanded !== "false"))}
			@click=${this.onClick}
			@keydown=${this.onKeydown}
			>${png ? lit.html`<img class="glyph" src=${png} alt="" />` : chunkYKQC6SDC_cjs.glyph(this.iconName())}<span
				class="label"
				?hidden=${iconOnly}
				>${label}${chunkYKQC6SDC_cjs.glyph("chevronDown", "caret", !this.showsCaret())}</span
			><span class="badge" aria-hidden="true" ?hidden=${!badge}>${badge}</span></button
		>`;
  }
};
var defineButton = chunkTZF262D7_cjs.definer("office-ui-button", () => OfficeUiButton);

// raw-css:src/ribbon/ribbon-group.css?raw
var ribbon_group_default = ":host {\n	display: inline-flex;\n	flex: none;\n	align-self: stretch;\n}\n.group {\n	position: relative;\n	box-sizing: border-box;\n	display: flex;\n	flex-direction: column;\n	justify-content: space-between;\n	min-height: var(--office-ribbon-group-height);\n	padding: var(--office-ribbon-group-padding);\n}\n/* Office draws a hairline between groups; a product may stop it short of the top and bottom. */\n.group::after {\n	content: '';\n	position: absolute;\n	top: var(--office-ribbon-separator-inset);\n	bottom: var(--office-ribbon-separator-inset);\n	inset-inline-end: 0;\n	width: var(--office-border-width);\n	background: var(--office-ribbon-separator);\n}\n:host(:last-child) .group::after {\n	content: none;\n}\n.row {\n	display: flex;\n	align-items: flex-start;\n	gap: var(--office-space-1);\n	flex: 1;\n}\n/* One-line groups centre their commands on the whole group box. */\n:host([data-compact-row]) .row {\n	align-items: center;\n}\n/* Several small drop-down galleries stack in columns of three. A grid, not a wrapping flex column:\n   Safari and Firefox size a column-wrap flex container as one column wide, so the later columns\n   spilled over the next group there. */\n:host([data-stack]) .row {\n	display: grid;\n	grid-auto-flow: column;\n	grid-template-rows: repeat(3, max-content);\n	grid-auto-columns: max-content;\n	align-content: start;\n	justify-content: start;\n	max-height: var(--office-ribbon-stack-max-height);\n	gap: var(--office-space-0);\n}\n/* An inline gallery with several small drop-downs beside it: three rows, the gallery spans them. */\n:host([data-stack-beside]) .row {\n	display: grid;\n	grid-auto-flow: column;\n	grid-template-rows: repeat(3, auto);\n	align-items: center;\n	gap: var(--office-space-0) var(--office-space-1);\n}\n:host([data-stack-beside]) ::slotted([data-stack-span]) {\n	grid-row: 1 / span 3;\n}\n/* Small commands three to a column (PowerPoint's Arrange group). A product sets `data-stack-small`\n   and flattens the wrappers around its buttons; the group's own measuring never touches it. */\n:host([data-stack-small]:not([data-collapsed])) .row {\n	display: grid;\n	grid-auto-flow: column;\n	grid-template-rows: repeat(3, minmax(var(--office-control-height), auto));\n	grid-auto-columns: max-content;\n	align-items: center;\n	align-content: center;\n	justify-items: start;\n	gap: var(--office-border-width) var(--office-space-0);\n}\n::slotted(*) {\n	flex-shrink: 0;\n}\n.foot {\n	position: relative;\n	display: flex;\n	align-items: center;\n	justify-content: center;\n	padding: var(--office-ribbon-caption-padding);\n}\n.caption {\n	color: var(--office-muted-foreground);\n	font-size: var(--office-ribbon-caption-size);\n	line-height: var(--office-ribbon-caption-line-height);\n	text-align: center;\n	white-space: nowrap;\n}\n.launcher {\n	position: absolute;\n	inset-inline-end: var(--office-launcher-inset-end);\n	bottom: var(--office-launcher-inset-bottom);\n	display: inline-grid;\n	place-items: center;\n	width: var(--office-launcher-width);\n	height: var(--office-launcher-height);\n	padding: 0;\n	border: 0;\n	border-radius: var(--office-radius-xs);\n	background: transparent;\n	color: var(--office-muted-foreground);\n	cursor: pointer;\n}\n.launcher:hover:not(:disabled) {\n	background: var(--office-surface);\n	color: var(--office-foreground);\n}\n.launcher:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n}\n.launcher:disabled {\n	opacity: 0.45;\n	cursor: not-allowed;\n}\n.launcher[hidden] {\n	display: none;\n}\n.launcher svg {\n	width: var(--office-icon-size-xs);\n	height: var(--office-icon-size-xs);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n\n/* Collapsed (narrow window): the group is one button; its commands open in a popup. */\n.face {\n	display: none;\n}\n:host([data-collapsed]) .face {\n	display: flex;\n	flex-direction: column;\n	align-items: center;\n	justify-content: flex-start;\n	gap: var(--office-space-0);\n	min-width: var(--office-collapsed-group-min-width);\n	min-height: var(--office-command-large-height);\n	padding: var(--office-space-0) var(--office-space-1-5);\n	border: 0;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	cursor: pointer;\n}\n.face > span {\n	min-inline-size: min-content;\n	max-inline-size: var(--office-collapsed-group-label-max);\n	line-height: 1.15;\n	white-space: normal;\n	text-wrap: balance;\n	overflow-wrap: normal;\n	word-break: keep-all;\n}\n:host([data-collapsed]) .face:hover,\n:host([data-open]) .face {\n	background: var(--office-selected);\n}\n.face:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.face svg {\n	flex: none;\n	width: var(--office-command-large-icon);\n	height: var(--office-command-large-icon);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n	color: var(--office-command-icon-color);\n}\n.face svg.chev {\n	width: var(--office-icon-size-xs);\n	height: var(--office-icon-size-xs);\n	color: currentColor;\n}\n:host([data-collapsed]) .foot,\n:host([data-collapsed]) .row {\n	display: none;\n}\n:host([data-collapsed][data-open]) .row {\n	display: flex;\n	flex-wrap: wrap;\n	position: fixed;\n	/* In the top layer (see updated()) the UA's popover inset and margin would centre it. */\n	inset: auto;\n	margin: 0;\n	overflow: visible;\n	top: var(--office-ribbon-collapse-y);\n	left: var(--office-ribbon-collapse-x);\n	z-index: var(--office-z-popover);\n	box-sizing: border-box;\n	max-width: calc(100vw - 2 * var(--office-space-2));\n	padding: var(--office-space-2);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	box-shadow: var(--office-shadow);\n}\n\n@media (forced-colors: active) {\n	.group::after {\n		background: CanvasText;\n	}\n	.caption,\n	.launcher {\n		color: CanvasText;\n	}\n	:host([data-collapsed][data-open]) .row {\n		border-color: CanvasText;\n	}\n}\n";

// src/ribbon/ribbon-group.ts
var breakAfterSlash = (label) => label.split(/(?<=\/)/u).map((part, index) => index ? lit.html`<wbr />${part}` : part);
function tokenPx(el, name, fallback) {
  const value = el.ownerDocument.defaultView?.getComputedStyle(el).getPropertyValue(name).trim();
  const px = value?.endsWith("px") ? parseFloat(value) : NaN;
  return Number.isFinite(px) ? px : fallback;
}
var OfficeUiRibbonGroup = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static launcherEvent = "office-command";
  static collapseEvent = "office-ribbon-collapse-toggle";
  static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_group_default);
  /** The group is configured by attributes, as it always was (see `OfficeElement.watched`). */
  static watched = [
    "label",
    "launcher",
    "launcher-label",
    "launcher-disabled",
    "icon",
    "data-open"
  ];
  observer;
  /** The launcher's event detail; null emits nothing. */
  launcherDetail() {
    const command = this.getAttribute("launcher");
    return command ? { command } : null;
  }
  /** The registered icon on the collapsed face; a product subclass may map names. */
  iconName() {
    return this.getAttribute("icon") ?? "grid";
  }
  connectedCallback() {
    super.connectedCallback();
    this.observe();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.observer?.disconnect();
  }
  observe() {
    this.observer?.disconnect();
    if (!this.isConnected) return;
    const Observer = this.ownerDocument.defaultView?.ResizeObserver;
    if (Observer) this.observer ??= new Observer(() => this.measure());
    const slot = this.renderRoot.querySelector("slot");
    for (const el of slot?.assignedElements() ?? []) this.observer?.observe(el);
    this.measure();
  }
  measure() {
    const children = [...this.children];
    const stackable = children.filter((el) => {
      const gallery = el.matches('[mode="dropdown"]') ? el : el.querySelector('[mode="dropdown"]');
      return gallery !== null && !gallery.hasAttribute("data-command-large");
    });
    this.toggleAttribute(
      "data-stack",
      stackable.length > 1 && stackable.length === children.length
    );
    const inline = children.filter(
      (el) => el.matches('[mode="inline"]') || el.querySelector('[mode="inline"]') !== null
    );
    const beside = inline.length > 0 && stackable.length > 1 && stackable.length + inline.length === children.length;
    this.toggleAttribute("data-stack-beside", beside);
    for (const el of children) el.toggleAttribute("data-stack-span", beside && inline.includes(el));
    const tallest = Math.max(0, ...children.map((el) => el.getBoundingClientRect().height));
    if (tallest > 0)
      this.toggleAttribute(
        "data-compact-row",
        tallest <= tokenPx(this, "--office-ribbon-compact-row-max", 36)
      );
  }
  onLauncher() {
    if (this.hasAttribute("launcher-disabled")) return;
    const detail = this.launcherDetail();
    if (detail) this.fire(this.constructor.launcherEvent, detail);
  }
  /** The overflow controller listens for this and owns which popup is open. */
  onFace() {
    this.fire(this.constructor.collapseEvent, void 0);
  }
  /**
   * An open collapsed group shows its commands in the top layer, so a host ancestor with a
   * transform or layout containment cannot become the popup's containing block and shift it away
   * from the group's button (the overflow controller places it with viewport coordinates).
   */
  updated() {
    const row = this.renderRoot.querySelector(".row");
    if (!row || typeof row.showPopover !== "function") return;
    const open = this.hasAttribute("data-open") && this.hasAttribute("data-collapsed");
    if (open && !row.matches(":popover-open")) {
      row.popover = "manual";
      row.showPopover();
    } else if (!open && row.hasAttribute("popover")) {
      if (row.matches(":popover-open")) row.hidePopover();
      row.removeAttribute("popover");
    }
  }
  willUpdate() {
    this.setAttribute("role", "group");
    this.setAttribute("aria-label", this.getAttribute("label") ?? "");
  }
  render() {
    const label = this.getAttribute("label") ?? "";
    const launcherLabel = this.getAttribute("launcher-label") ?? `${label} options`;
    return lit.html`
			<div class="group">
				<button
					class="face"
					type="button"
					aria-haspopup="true"
					aria-label=${label}
					aria-expanded=${String(this.hasAttribute("data-open"))}
					title=${label}
					@click=${this.onFace}
					>${chunkYKQC6SDC_cjs.glyph(this.iconName(), "face-icon")}<span>${breakAfterSlash(label)}</span>${chunkYKQC6SDC_cjs.glyph("chevronDown", "chev")}</button
				>
				<div class="row">
					<slot @slotchange=${this.observe}></slot>
				</div>
				<div class="foot">
					<span class="caption">${label}</span>
					<button
						class="launcher"
						type="button"
						aria-label=${launcherLabel}
						title=${launcherLabel}
						?hidden=${!this.hasAttribute("launcher")}
						?disabled=${this.hasAttribute("launcher-disabled")}
						@click=${this.onLauncher}
						>${chunkYKQC6SDC_cjs.glyph("launcher", "launcher-icon")}</button
					>
				</div>
			</div>
		`;
  }
};
var defineRibbonGroup = chunkTZF262D7_cjs.definer("office-ui-ribbon-group", () => OfficeUiRibbonGroup);

// raw-css:src/ribbon/ribbon-stack.css?raw
var ribbon_stack_default = ":host {\n	display: inline-flex;\n	flex-direction: column;\n	align-items: flex-start;\n	justify-content: flex-start;\n	gap: var(--office-space-px);\n	align-self: stretch;\n}\n:host([orientation='horizontal']) {\n	flex-direction: row;\n	align-items: center;\n	gap: var(--office-space-0);\n	align-self: auto;\n}\n::slotted(*) {\n	flex-shrink: 0;\n}\n";

// src/ribbon/ribbon-stack.ts
var OfficeUiRibbonStack = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_stack_default);
  render() {
    return lit.html`<slot></slot>`;
  }
};
var defineRibbonStack = chunkTZF262D7_cjs.definer("office-ui-ribbon-stack", () => OfficeUiRibbonStack);

exports.defineButton = defineButton;
exports.defineRibbonGroup = defineRibbonGroup;
exports.defineRibbonStack = defineRibbonStack;
