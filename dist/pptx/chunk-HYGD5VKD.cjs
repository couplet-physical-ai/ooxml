'use strict';

var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var lit = require('lit');

// raw-css:src/chrome/task-pane.css?raw
var task_pane_default = ":host {\n	display: flex;\n	flex-direction: column;\n	min-width: 0;\n	min-height: 0;\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size-sm);\n}\n:host([hidden]) {\n	display: none;\n}\n.header {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	padding: var(--office-space-2-5) var(--office-space-2) var(--office-space-2) var(--office-space-3);\n}\n.title {\n	flex: 1;\n	min-width: 0;\n	margin: 0;\n	overflow: hidden;\n	text-overflow: ellipsis;\n	white-space: nowrap;\n	font-size: var(--office-font-size-lg);\n	font-weight: var(--office-font-weight-bold);\n}\n.close {\n	display: inline-grid;\n	place-items: center;\n	flex: none;\n	width: var(--office-target-size);\n	height: var(--office-target-size);\n	padding: 0;\n	border: 0;\n	border-radius: var(--office-radius-sm);\n	background: transparent;\n	color: inherit;\n	cursor: pointer;\n}\n.close:hover {\n	background: var(--office-surface);\n}\n.close:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n}\n.icon {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.body {\n	flex: 1;\n	min-height: 0;\n	overflow: auto;\n	padding: 0 var(--office-space-3) var(--office-space-3);\n}\n@media (forced-colors: active) {\n	.close:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/chrome/task-pane.ts
var OfficeUiTaskPane = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static closeEvent = "office-pane-close";
  static styles = chunkYKQC6SDC_cjs.controlStyles(task_pane_default);
  static properties = {
    label: { type: String },
    closeLabel: { type: String, attribute: "close-label" }
  };
  constructor() {
    super();
    this.label = "";
    this.closeLabel = "";
  }
  focusHeading() {
    this.renderRoot.querySelector(".title")?.focus();
  }
  willUpdate() {
    this.setAttribute("role", "complementary");
    this.setAttribute("aria-label", this.label);
  }
  render() {
    const close = this.closeLabel || `Close ${this.label}`;
    return lit.html`<div class="header" part="header"
				><h2 class="title" tabindex="-1">${this.label}</h2
				><button
					type="button"
					class="close"
					title=${close}
					aria-label=${close}
					@click=${() => this.fire(this.constructor.closeEvent, {})}
					>${chunkYKQC6SDC_cjs.glyph("close", "icon")}</button
				></div
			><div class="body" part="body"><slot></slot></div>`;
  }
};
var defineTaskPane = chunkTZF262D7_cjs.definer("office-ui-task-pane", () => OfficeUiTaskPane);

exports.defineTaskPane = defineTaskPane;
