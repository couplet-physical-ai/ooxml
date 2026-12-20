'use strict';

var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');

var OfficeUiCheckable = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static formAssociated = true;
  static properties = {
    checked: chunkYKQC6SDC_cjs.flag,
    disabled: chunkYKQC6SDC_cjs.flag,
    value: chunkYKQC6SDC_cjs.valueOn
  };
  internals;
  defaultChecked = false;
  constructor() {
    super();
    this.checked = false;
    this.disabled = false;
    this.value = "on";
    try {
      this.internals = this.attachInternals();
    } catch {
      this.internals = void 0;
    }
    this.addEventListener("click", (event) => {
      if (chunkTZF262D7_cjs.present(this.disabled)) event.preventDefault();
      else this.toggle();
    });
    this.addEventListener("keydown", (event) => {
      const toggles = event.key === " " || this.semantics === "switch" && event.key === "Enter";
      if (!toggles || chunkTZF262D7_cjs.present(this.disabled)) return;
      event.preventDefault();
      this.toggle();
    });
  }
  connectedCallback() {
    this.defaultChecked = chunkTZF262D7_cjs.present(this.checked);
    super.connectedCallback();
  }
  formResetCallback() {
    this.checked = this.defaultChecked;
  }
  formDisabledCallback(disabled) {
    this.disabled = disabled;
  }
  toggle() {
    this.checked = !chunkTZF262D7_cjs.present(this.checked);
    this.dispatchEvent(new Event("input", { bubbles: true, composed: true }));
    this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
  }
  /** The host carries the semantics: role, state, tab stop and form value. */
  willUpdate() {
    const checked = chunkTZF262D7_cjs.present(this.checked);
    const disabled = chunkTZF262D7_cjs.present(this.disabled);
    this.setAttribute("role", this.semantics);
    this.setAttribute("aria-checked", String(checked));
    this.setAttribute("aria-disabled", String(disabled));
    this.setAttribute("tabindex", disabled ? "-1" : "0");
    this.internals?.setFormValue?.(checked && !disabled ? this.value : null);
  }
  /** The tick, shown through CSS when `checked`. */
  renderCheck() {
    return lit.html`<svg
			viewBox="0 0 16 16"
			fill="none"
			stroke="currentColor"
			stroke-width="2"
			stroke-linecap="round"
			stroke-linejoin="round"
			aria-hidden="true"
		>
			<path d="m3 8 3.2 3.2L13 4.5"></path>
		</svg>`;
  }
};

// raw-css:src/form/checkbox.css?raw
var checkbox_default = ":host {\n	display: inline-grid;\n	box-sizing: border-box;\n	width: var(--office-checkbox-size);\n	height: var(--office-checkbox-size);\n	flex: none;\n	place-items: center;\n	border: var(--office-border-width) solid var(--office-checkbox-border);\n	border-radius: var(--office-checkbox-radius);\n	background: var(--office-checkbox-background);\n	color: var(--office-checkbox-accent-foreground);\n	cursor: pointer;\n	vertical-align: middle;\n}\n:host([checked]) {\n	border-color: var(--office-checkbox-accent);\n	background: var(--office-checkbox-accent);\n}\n:host(:focus-visible) {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n:host([disabled]) {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\nsvg {\n	display: none;\n	width: var(--office-icon-size-sm);\n	height: var(--office-icon-size-sm);\n}\n:host([checked]) svg {\n	display: block;\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	:host {\n		width: var(--office-checkbox-size-touch);\n		height: var(--office-checkbox-size-touch);\n	}\n	svg {\n		width: var(--office-icon-size-md);\n		height: var(--office-icon-size-md);\n	}\n}\n@media (forced-colors: active) {\n	:host {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n		forced-color-adjust: auto;\n	}\n	:host([checked]) {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";

// src/form/checkbox.ts
var OfficeUiCheckbox = class extends OfficeUiCheckable {
  static styles = chunkYKQC6SDC_cjs.controlStyles(checkbox_default);
  semantics = "checkbox";
  render() {
    return this.renderCheck();
  }
};
var defineCheckbox = chunkTZF262D7_cjs.definer("office-ui-checkbox", () => OfficeUiCheckbox);

exports.OfficeUiCheckable = OfficeUiCheckable;
exports.defineCheckbox = defineCheckbox;
