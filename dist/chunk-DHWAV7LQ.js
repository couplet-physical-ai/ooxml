import { modalFocusableElements, modalActiveElement, containsComposed } from './chunk-CNLG6MPB.js';
import { glyph } from './chunk-LC3J4FK3.js';
import { OfficeElement, controlStyles, flag, definer } from './chunk-RC3W3CDI.js';
import { html } from 'lit';

// raw-css:src/dialog/dialog.css?raw
var dialog_default = `:host {
	display: none;
	position: fixed;
	inset: 0;
	z-index: 1000;
	align-items: center;
	justify-content: center;
}
:host([open]) {
	display: flex;
}
.backdrop {
	position: absolute;
	inset: 0;
	background: var(--office-overlay);
}
.box {
	position: relative;
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	width: var(--office-dialog-width);
	min-width: var(--office-dialog-min-width);
	max-width: var(--office-dialog-max-width);
	max-height: var(--office-dialog-max-height);
	background: var(--office-background);
	color: var(--office-foreground);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-lg);
	font-family: var(--office-font);
}
header {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2);
	padding: var(--office-space-3) var(--office-space-4);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
h2 {
	margin: 0;
	font-size: var(--office-font-size-lg);
	font-weight: 600;
}
.body {
	padding: var(--office-space-4);
	overflow: auto;
	font-size: var(--office-font-size);
}
footer {
	display: flex;
	justify-content: flex-end;
	gap: var(--office-space-2);
	padding: var(--office-space-3) var(--office-space-4);
	border-top: var(--office-border-width) solid var(--office-border);
}
footer[hidden] {
	display: none;
}
.close {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	min-width: var(--office-target-size);
	min-height: var(--office-target-size);
	border: 0;
	background: transparent;
	color: inherit;
	cursor: pointer;
	border-radius: var(--office-radius);
}
.close svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
}
.close:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
}

@media (forced-colors: active) {
	.box {
		border-color: CanvasText;
		background: Canvas;
	}
	.backdrop {
		background: transparent;
	}
}
`;

// src/dialog/dialog.ts
var openDialogs = [], OfficeUiDialog = class extends OfficeElement {
  static styles = controlStyles(dialog_default);
  static properties = {
    open: flag,
    heading: { type: String },
    dismissible: { type: String },
    closeLabel: { type: String, attribute: "close-label" }
  };
  returnFocus = null;
  /** Direction of the Tab press in progress, to catch a stop the walk did not predict. */
  tabbing = null;
  constructor() {
    super(), this.open = false, this.heading = "", this.dismissible = null, this.closeLabel = null, this.addEventListener("keydown", (event) => this.onKey(event));
  }
  show() {
    this.open = true;
  }
  /** Programmatic close; still emits `office-dialog-close` (reason `api`). */
  close() {
    this.requestClose("api");
  }
  requestClose(reason) {
    let dismissible = this.dismissible !== "false";
    (reason === "escape" || reason === "backdrop") && !dismissible || this.fire("office-dialog-close", { reason }, true) && (this.open = false);
  }
  get box() {
    return this.renderRoot.querySelector(".box");
  }
  get closeButton() {
    return this.renderRoot.querySelector(".close");
  }
  /** The dialog's Tab stops, in the order Tab visits them. */
  tabStops() {
    return this.box ? modalFocusableElements(this.box) : [];
  }
  onOpen() {
    let doc = this.ownerDocument, active = modalActiveElement(doc);
    this.returnFocus = active instanceof HTMLElement && active !== doc.body ? active : null, this.register();
    let stops = this.tabStops();
    (stops.find((stop) => stop !== this.closeButton) ?? stops[0] ?? this.box)?.focus();
  }
  onClose() {
    this.unregister();
    let target = this.returnFocus;
    this.returnFocus = null, target?.isConnected && target.focus(), this.fire("office-dialog-closed", void 0);
  }
  register() {
    if (openDialogs.includes(this)) return;
    openDialogs.push(this);
    let doc = this.ownerDocument;
    doc.addEventListener("keydown", this.onDocumentKey), doc.addEventListener("keydown", this.onOutsideEscape, true), doc.addEventListener("keyup", this.onDocumentKeyUp, true), doc.addEventListener("focusin", this.onDocumentFocus, true);
  }
  unregister() {
    let index = openDialogs.indexOf(this);
    index >= 0 && openDialogs.splice(index, 1), this.tabbing = null;
    let doc = this.ownerDocument;
    doc.removeEventListener("keydown", this.onDocumentKey), doc.removeEventListener("keydown", this.onOutsideEscape, true), doc.removeEventListener("keyup", this.onDocumentKeyUp, true), doc.removeEventListener("focusin", this.onDocumentFocus, true);
  }
  /** Keys pressed with focus outside the dialog reach it here. */
  onDocumentKey = (event) => this.onKey(event);
  /** A resize can move focus onto editor chrome with its own Escape shortcut. */
  onOutsideEscape = (event) => {
    event.key === "Escape" && !event.composedPath().includes(this) && this.onKey(event);
  };
  onDocumentKeyUp = () => {
    this.tabbing = null;
  };
  /** A Tab that got past the walk (a stop it could not predict) is brought back in. */
  onDocumentFocus = (event) => {
    !this.tabbing || openDialogs.at(-1) !== this || containsComposed(this, event.composedPath()[0]) || this.focusEnd(this.tabbing);
  };
  focusEnd(direction) {
    let stops = this.tabStops();
    (direction === "forward" ? stops[0] : stops.at(-1))?.focus(), stops.length === 0 && this.box?.focus();
  }
  onKey(event) {
    !this.open || event.defaultPrevented || openDialogs.at(-1) !== this || (event.key === "Escape" ? (event.preventDefault(), event.stopPropagation(), this.requestClose("escape")) : event.key === "Tab" && this.onTab(event));
  }
  onTab(event) {
    let direction = event.shiftKey ? "back" : "forward";
    this.tabbing = direction;
    let stops = this.tabStops(), active = modalActiveElement(this.ownerDocument), atEnd = active === (event.shiftKey ? stops[0] : stops.at(-1)), outside = active === this.box || !containsComposed(this, active);
    !atEnd && !outside && stops.length > 0 || (event.preventDefault(), this.focusEnd(direction));
  }
  connectedCallback() {
    super.connectedCallback(), this.open && this.hasUpdated && this.register();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.unregister();
  }
  /** Focus moves in when the dialog opens (also when it connects open) and back when it closes. */
  updated(changed) {
    changed.has("open") && (this.open ? this.onOpen() : changed.get("open") !== void 0 && this.onClose());
  }
  render() {
    return html`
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
						>${glyph("close", "icon")}</button
					>
				</header>
				<div class="body" part="body"><slot></slot></div>
				<footer ?hidden=${this.querySelector('[slot="footer"]') === null}>
					<slot name="footer" @slotchange=${() => this.requestUpdate()}></slot>
				</footer>
			</div>
		`;
  }
}, defineDialog = definer("office-ui-dialog", () => OfficeUiDialog);

export { defineDialog };
