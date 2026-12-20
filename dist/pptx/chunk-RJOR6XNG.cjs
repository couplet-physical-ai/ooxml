'use strict';

var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');

// raw-css:src/dialog/dialog.css?raw
var dialog_default = ":host {\n	display: none;\n	position: fixed;\n	inset: 0;\n	z-index: 1000;\n	align-items: center;\n	justify-content: center;\n}\n:host([open]) {\n	display: flex;\n}\n.backdrop {\n	position: absolute;\n	inset: 0;\n	background: var(--office-overlay);\n}\n.box {\n	position: relative;\n	box-sizing: border-box;\n	display: flex;\n	flex-direction: column;\n	width: var(--office-dialog-width);\n	min-width: var(--office-dialog-min-width);\n	max-width: var(--office-dialog-max-width);\n	max-height: var(--office-dialog-max-height);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-lg);\n	font-family: var(--office-font);\n}\nheader {\n	display: flex;\n	align-items: center;\n	justify-content: space-between;\n	gap: var(--office-space-2);\n	padding: var(--office-space-3) var(--office-space-4);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\nh2 {\n	margin: 0;\n	font-size: var(--office-font-size-lg);\n	font-weight: 600;\n}\n.body {\n	padding: var(--office-space-4);\n	overflow: auto;\n	font-size: var(--office-font-size);\n}\nfooter {\n	display: flex;\n	justify-content: flex-end;\n	gap: var(--office-space-2);\n	padding: var(--office-space-3) var(--office-space-4);\n	border-top: var(--office-border-width) solid var(--office-border);\n}\nfooter[hidden] {\n	display: none;\n}\n.close {\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	min-width: var(--office-target-size);\n	min-height: var(--office-target-size);\n	border: 0;\n	background: transparent;\n	color: inherit;\n	cursor: pointer;\n	border-radius: var(--office-radius);\n}\n.close svg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n}\n.close:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n}\n\n@media (forced-colors: active) {\n	.box {\n		border-color: CanvasText;\n		background: Canvas;\n	}\n	.backdrop {\n		background: transparent;\n	}\n}\n";

// src/dialog/dialog.ts
var openDialogs = [];
var OfficeUiDialog = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(dialog_default);
  static properties = {
    open: chunkYKQC6SDC_cjs.flag,
    heading: { type: String },
    dismissible: { type: String },
    closeLabel: { type: String, attribute: "close-label" }
  };
  returnFocus = null;
  /** Direction of the Tab press in progress, to catch a stop the walk did not predict. */
  tabbing = null;
  constructor() {
    super();
    this.open = false;
    this.heading = "";
    this.dismissible = null;
    this.closeLabel = null;
    this.addEventListener("keydown", (event) => this.onKey(event));
  }
  show() {
    this.open = true;
  }
  /** Programmatic close; still emits `office-dialog-close` (reason `api`). */
  close() {
    this.requestClose("api");
  }
  requestClose(reason) {
    const dismissible = this.dismissible !== "false";
    if ((reason === "escape" || reason === "backdrop") && !dismissible) return;
    if (this.fire("office-dialog-close", { reason }, true)) this.open = false;
  }
  get box() {
    return this.renderRoot.querySelector(".box");
  }
  get closeButton() {
    return this.renderRoot.querySelector(".close");
  }
  /** The dialog's Tab stops, in the order Tab visits them. */
  tabStops() {
    return this.box ? chunkRC3VAESC_cjs.modalFocusableElements(this.box) : [];
  }
  onOpen() {
    const doc = this.ownerDocument;
    const active = chunkRC3VAESC_cjs.modalActiveElement(doc);
    this.returnFocus = active instanceof HTMLElement && active !== doc.body ? active : null;
    this.register();
    const stops = this.tabStops();
    (stops.find((stop) => stop !== this.closeButton) ?? stops[0] ?? this.box)?.focus();
  }
  onClose() {
    this.unregister();
    const target = this.returnFocus;
    this.returnFocus = null;
    if (target?.isConnected) target.focus();
    this.fire("office-dialog-closed", void 0);
  }
  register() {
    if (openDialogs.includes(this)) return;
    openDialogs.push(this);
    const doc = this.ownerDocument;
    doc.addEventListener("keydown", this.onDocumentKey);
    doc.addEventListener("keydown", this.onOutsideEscape, true);
    doc.addEventListener("keyup", this.onDocumentKeyUp, true);
    doc.addEventListener("focusin", this.onDocumentFocus, true);
  }
  unregister() {
    const index = openDialogs.indexOf(this);
    if (index >= 0) openDialogs.splice(index, 1);
    this.tabbing = null;
    const doc = this.ownerDocument;
    doc.removeEventListener("keydown", this.onDocumentKey);
    doc.removeEventListener("keydown", this.onOutsideEscape, true);
    doc.removeEventListener("keyup", this.onDocumentKeyUp, true);
    doc.removeEventListener("focusin", this.onDocumentFocus, true);
  }
  /** Keys pressed with focus outside the dialog reach it here. */
  onDocumentKey = (event) => this.onKey(event);
  /** A resize can move focus onto editor chrome with its own Escape shortcut. */
  onOutsideEscape = (event) => {
    if (event.key === "Escape" && !event.composedPath().includes(this)) this.onKey(event);
  };
  onDocumentKeyUp = () => {
    this.tabbing = null;
  };
  /** A Tab that got past the walk (a stop it could not predict) is brought back in. */
  onDocumentFocus = (event) => {
    if (!this.tabbing || openDialogs.at(-1) !== this) return;
    if (chunkRC3VAESC_cjs.containsComposed(this, event.composedPath()[0])) return;
    this.focusEnd(this.tabbing);
  };
  focusEnd(direction) {
    const stops = this.tabStops();
    (direction === "forward" ? stops[0] : stops.at(-1))?.focus();
    if (stops.length === 0) this.box?.focus();
  }
  onKey(event) {
    if (!this.open || event.defaultPrevented || openDialogs.at(-1) !== this) return;
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      this.requestClose("escape");
    } else if (event.key === "Tab") {
      this.onTab(event);
    }
  }
  onTab(event) {
    const direction = event.shiftKey ? "back" : "forward";
    this.tabbing = direction;
    const stops = this.tabStops();
    const active = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
    const atEnd = active === (event.shiftKey ? stops[0] : stops.at(-1));
    const outside = active === this.box || !chunkRC3VAESC_cjs.containsComposed(this, active);
    if (!atEnd && !outside && stops.length > 0) return;
    event.preventDefault();
    this.focusEnd(direction);
  }
  connectedCallback() {
    super.connectedCallback();
    if (this.open && this.hasUpdated) this.register();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.unregister();
  }
  /** Focus moves in when the dialog opens (also when it connects open) and back when it closes. */
  updated(changed) {
    if (!changed.has("open")) return;
    if (this.open) this.onOpen();
    else if (changed.get("open") !== void 0) this.onClose();
  }
  render() {
    return lit.html`
			<div class="backdrop" @click=${() => this.requestClose("backdrop")}></div>
			<div
				class="box"
				part="box"
				role="dialog"
				aria-modal="true"
				aria-labelledby="title"
				tabindex="-1"
			>
				<header>
					<h2 id="title">${this.heading}</h2>
					<button
						class="close"
						type="button"
						aria-label=${this.closeLabel || "Close"}
						@click=${() => this.requestClose("close-button")}
						>${chunkYKQC6SDC_cjs.glyph("close", "icon")}</button
					>
				</header>
				<div class="body" part="body"><slot></slot></div>
				<footer ?hidden=${this.querySelector('[slot="footer"]') === null}>
					<slot name="footer" @slotchange=${() => this.requestUpdate()}></slot>
				</footer>
			</div>
		`;
  }
};
var defineDialog = chunkTZF262D7_cjs.definer("office-ui-dialog", () => OfficeUiDialog);

exports.defineDialog = defineDialog;
