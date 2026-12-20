'use strict';

var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');
var ifDefined_js = require('lit/directives/if-defined.js');
var repeat_js = require('lit/directives/repeat.js');

// raw-css:src/dialog/dialog-footer.css?raw
var dialog_footer_default = ":host {\n	display: block;\n	flex: 1 1 auto;\n	min-width: 0;\n}\n:host([hidden]) {\n	display: none !important;\n}\nsvg {\n	flex: none;\n	width: var(--office-icon-size);\n	height: var(--office-icon-size);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.footer {\n	box-sizing: border-box;\n	display: flex;\n	flex-wrap: wrap;\n	justify-content: flex-end;\n	gap: var(--office-space-2);\n}\nbutton {\n	box-sizing: border-box;\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	gap: var(--office-space-1-5);\n	min-width: var(--office-control-height);\n	min-height: var(--office-control-height-lg);\n	padding: var(--office-space-1-5) var(--office-space-3-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: 500 var(--office-font-size)/1.2 var(--office-font);\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-selected);\n}\nbutton.primary {\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\nbutton.primary:hover:not(:disabled) {\n	opacity: 0.9;\n	background: var(--office-accent);\n}\nbutton.warning {\n	border-color: var(--office-warning);\n	background: var(--office-warning);\n	color: var(--office-warning-foreground);\n}\nbutton.warning:hover:not(:disabled) {\n	opacity: 0.9;\n	background: var(--office-warning);\n}\nbutton.danger {\n	border-color: var(--office-danger);\n	background: var(--office-danger);\n	color: var(--office-danger-foreground);\n}\nbutton.danger:hover:not(:disabled) {\n	opacity: 0.9;\n	background: var(--office-danger);\n}\nbutton.start {\n	margin-right: auto;\n}\nbutton.busy::before {\n	content: '';\n	width: var(--office-icon-size-sm);\n	height: var(--office-icon-size-sm);\n	border: var(--office-border-width-thick) solid currentColor;\n	border-right-color: transparent;\n	border-radius: 50%;\n	animation: office-footer-spin var(--office-duration-spin) linear infinite;\n}\n@keyframes office-footer-spin {\n	to {\n		transform: rotate(360deg);\n	}\n}\n@media (prefers-reduced-motion: reduce) {\n	button.busy::before {\n		animation: none;\n	}\n}\nbutton:disabled {\n	cursor: not-allowed;\n	opacity: 0.55;\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (pointer: coarse), (max-width: 767px) {\n	button {\n		min-width: var(--office-target-size-touch);\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	button,\n	button.primary,\n	button.warning,\n	button.danger {\n		border-color: ButtonText;\n		background: ButtonFace;\n		color: ButtonText;\n	}\n	button:hover:not(:disabled) {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n	button.primary {\n		border-width: var(--office-border-width-thick);\n	}\n	button:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/dialog/dialog-footer.ts
var OfficeUiDialogFooter = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-dialog-footer-request";
  static testIdPrefix = "office-dialog-footer";
  static styles = chunkYKQC6SDC_cjs.controlStyles(dialog_footer_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { actions: [] };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value;
    this.requestUpdate("state");
  }
  /** Move keyboard focus to an action, for example the primary one when a dialog opens. */
  focusAction(id) {
    this.renderRoot.querySelector(`button[data-action="${id}"]`)?.focus();
  }
  classes(action) {
    return [
      action.variant === "secondary" ? "" : action.variant ?? "",
      action.align === "start" ? "start" : "",
      action.busy ? "busy" : ""
    ].filter(Boolean).join(" ");
  }
  render() {
    const { requestEvent } = this.constructor;
    return lit.html`
			<div class="footer" part="footer">
				${repeat_js.repeat(
      this.model.actions,
      (action) => action.id,
      (action) => lit.html`<button
							type="button"
							class=${this.classes(action)}
							data-action=${action.id}
							data-testid=${ifDefined_js.ifDefined(action.testId)}
							title=${ifDefined_js.ifDefined(action.title)}
							aria-busy=${ifDefined_js.ifDefined(action.busy ? "true" : void 0)}
							?disabled=${action.disabled === true || action.busy === true}
							@click=${() => this.fire(requestEvent, { id: action.id })}
							>${action.icon ? chunkYKQC6SDC_cjs.glyph(action.icon, "icon") : ""}${action.label}</button
						>`
    )}
			</div>
		`;
  }
};
var defineDialogFooter = chunkTZF262D7_cjs.definer("office-ui-dialog-footer", () => OfficeUiDialogFooter);

exports.defineDialogFooter = defineDialogFooter;
