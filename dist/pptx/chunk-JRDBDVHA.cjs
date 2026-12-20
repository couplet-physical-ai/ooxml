'use strict';

var chunkANJCNHMY_cjs = require('./chunk-ANJCNHMY.cjs');
var chunkWICUYWD3_cjs = require('./chunk-WICUYWD3.cjs');
var chunkRJOR6XNG_cjs = require('./chunk-RJOR6XNG.cjs');
var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
var chunkBI5RL2PV_cjs = require('./chunk-BI5RL2PV.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var chunk3CBZLIWH_cjs = require('./chunk-3CBZLIWH.cjs');
var chunkAPU4MA52_cjs = require('./chunk-APU4MA52.cjs');
var lit = require('lit');
var ifDefined_js = require('lit/directives/if-defined.js');
var repeat_js = require('lit/directives/repeat.js');
var staticHtml_js = require('lit/static-html.js');
var live_js = require('lit/directives/live.js');
var chart = require('ooxml-core/chart');
var drawingml = require('ooxml-core/drawingml');
var i18n = require('ooxml-core/i18n');
var text$1 = require('ooxml-core/text');
var color = require('ooxml-core/color');

// src/chart/format-pane-common.ts
var t = (key, fallback) => ({
  key: `chartFormat.${key}`,
  fallback
});
var choice = (value, key, fallback, extra) => ({ value, label: t(key, fallback), ...extra });
var pct = (value) => Math.round(value ?? 0);
function hexForInput(color, fallback = "#000000") {
  if (color && /^#?[0-9a-f]{6}$/iu.test(color)) {
    return `#${color.replace(/^#/u, "").toUpperCase()}`;
  }
  return fallback;
}
var fill = (text2, params) => text2.replace(/\{\{(\w+)\}\}/gu, (_, name) => String(params?.[name] ?? ""));
function translateChartFormatText(value, tr) {
  const nested = Object.entries(value.paramTexts ?? {}).map(
    ([name, caption2]) => [name, translateChartFormatText(caption2, tr)]
  );
  const params = value.params || nested.length > 0 ? { ...value.params, ...Object.fromEntries(nested) } : void 0;
  const translated = tr(value.key, params, value.fallback);
  return fill(translated && translated !== value.key ? translated : value.fallback, params);
}

// src/chart/format-pane-3d.ts
var CHART_BEVEL_TYPES = [
  "circle",
  "relaxedInset",
  "cross",
  "coolSlant",
  "angle",
  "softRound",
  "convex",
  "slope",
  "divot",
  "riblet",
  "hardEdge",
  "artDeco"
];
var MATERIALS = [
  "warmMatte",
  "matte",
  "plastic",
  "metal",
  "dkEdge",
  "softEdge",
  "flat",
  "softmetal",
  "clear",
  "powder",
  "translucentPowder"
];
var LIGHTING = [
  ["threePt", "Three Point"],
  ["balanced", "Balanced"],
  ["soft", "Soft"],
  ["harsh", "Harsh"],
  ["flood", "Flood"],
  ["contrasting", "Contrasting"],
  ["flat", "Flat"],
  ["twoPt", "Two Point"],
  ["brightRoom", "Bright Room"]
];
var bevelChoices = () => [
  { value: "none", label: t("marker.none", "None") },
  ...CHART_BEVEL_TYPES.map((type) => ({
    value: type,
    label: t(`bevel.${type}`, type)
  }))
];
var size = (id, key, fallback, value) => ({
  id,
  kind: "number",
  label: t(key, fallback),
  value: Math.round(value * 100) / 100,
  min: 0,
  max: 1584,
  step: 0.5,
  unit: "pt"
});
function bevelFields(which, bevel) {
  const fields = [
    {
      id: `threeD.bevel${which}`,
      kind: "select",
      label: which === "Top" ? t("bevelTop", "Top bevel") : t("bevelBottom", "Bottom bevel"),
      value: bevel?.type ?? "none",
      choices: bevelChoices()
    }
  ];
  if (bevel) {
    fields.push(
      size(`threeD.bevel${which}Width`, "width", "Width", bevel.width),
      size(`threeD.bevel${which}Height`, "height", "Height", bevel.height)
    );
  }
  return fields;
}
function threeDSection(threeD) {
  return {
    id: "threeD",
    title: t("section.threeD", "3-D Format"),
    fields: [
      ...bevelFields("Top", threeD.bevelTop),
      ...bevelFields("Bottom", threeD.bevelBottom),
      {
        id: "threeD.depthColor",
        kind: "color",
        label: t("depthColor", "Depth color"),
        value: hexForInput(threeD.depth?.color)
      },
      size("threeD.depthSize", "depthSize", "Depth size", threeD.depth?.size ?? 0),
      {
        id: "threeD.contourColor",
        kind: "color",
        label: t("contourColor", "Contour color"),
        value: hexForInput(threeD.contour?.color)
      },
      size("threeD.contourSize", "contourSize", "Contour size", threeD.contour?.size ?? 0),
      {
        id: "threeD.material",
        kind: "select",
        label: t("material", "Material"),
        value: threeD.material ?? "warmMatte",
        choices: MATERIALS.map((material) => ({
          value: material,
          label: t(`material.${material}`, material)
        }))
      },
      {
        id: "threeD.lighting",
        kind: "select",
        label: t("lighting", "Lighting"),
        value: threeD.lighting ?? "threePt",
        choices: LIGHTING.map(([value, fallback]) => ({
          value,
          label: t(`lighting.${value}`, fallback)
        }))
      }
    ],
    note: t(
      "threeDSaveNote",
      "3-D settings are saved for Office; this preview does not reproduce every 3-D effect."
    )
  };
}

// src/chart/format-pane-effects.ts
var DEFAULT_CHART_SHADOW = {
  color: "#000000",
  transparency: 60,
  blur: 4,
  distance: 3,
  angle: 45
};
var DEFAULT_CHART_GLOW = { color: "#4472C4", transparency: 60, radius: 5 };
var num = (id, key, fallback, value, max, unit, step2 = 1) => ({
  id,
  kind: "number",
  label: t(key, fallback),
  value: Math.round(value * 100) / 100,
  min: 0,
  max,
  step: step2,
  unit
});
function shadowSection(prefix, shadow) {
  const section = {
    id: `${prefix}shadow`,
    title: t("section.shadow", "Shadow"),
    fields: [
      {
        id: `${prefix}shadow.enabled`,
        kind: "checkbox",
        label: t("shadow.enabled", "Outer shadow"),
        value: Boolean(shadow)
      }
    ]
  };
  if (shadow) {
    section.fields.push(
      {
        id: `${prefix}shadow.color`,
        kind: "color",
        label: t("color", "Color"),
        value: hexForInput(shadow.color)
      },
      num(
        `${prefix}shadow.transparency`,
        "transparency",
        "Transparency",
        shadow.transparency ?? 0,
        100,
        "%"
      ),
      num(`${prefix}shadow.blur`, "blur", "Blur", shadow.blur, 100, "pt", 0.5),
      num(`${prefix}shadow.angle`, "angle", "Angle", shadow.angle, 359, "\xB0"),
      num(`${prefix}shadow.distance`, "distance", "Distance", shadow.distance, 200, "pt", 0.5)
    );
  }
  return section;
}
function glowSection(prefix, glow) {
  const section = {
    id: `${prefix}glow`,
    title: t("section.glow", "Glow"),
    fields: [
      {
        id: `${prefix}glow.enabled`,
        kind: "checkbox",
        label: t("glow.enabled", "Glow"),
        value: Boolean(glow)
      }
    ]
  };
  if (glow) {
    section.fields.push(
      {
        id: `${prefix}glow.color`,
        kind: "color",
        label: t("color", "Color"),
        value: hexForInput(glow.color)
      },
      num(`${prefix}glow.radius`, "size", "Size", glow.radius, 150, "pt", 0.5),
      num(
        `${prefix}glow.transparency`,
        "transparency",
        "Transparency",
        glow.transparency ?? 0,
        100,
        "%"
      )
    );
  }
  return section;
}
function effectsSections(view) {
  const effects = view.effects ?? {};
  return [
    shadowSection("", effects.shadow),
    glowSection("", effects.glow),
    {
      id: "softEdges",
      title: t("section.softEdges", "Soft Edges"),
      fields: [num("softEdge.size", "size", "Size", effects.softEdge ?? 0, 100, "pt", 0.5)]
    },
    ...view.support.threeD && view.threeD ? [threeDSection(view.threeD)] : []
  ];
}

// raw-css:src/chrome/status-bar.css?raw
var status_bar_default = ":host {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-3);\n	min-height: var(--office-status-bar-height);\n	padding: 0 var(--office-space-2);\n	font-size: var(--office-font-size-xs);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	border-top: var(--office-border-width) solid var(--office-border);\n	font-family: var(--office-font);\n}\n::slotted([slot='end']) {\n	margin-inline-start: auto;\n}\n.bar {\n	display: contents;\n}\n[hidden] {\n	display: none !important;\n}\n:host([data-controlled]) {\n	display: block;\n	flex: none;\n	padding: 0;\n	gap: 0;\n}\n:host([data-controlled]) .bar {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	width: 100%;\n	min-height: var(--office-status-bar-height);\n	padding: var(--office-space-0) var(--office-space-2);\n	color: var(--office-muted-foreground);\n}\n:host([data-controlled]) ::slotted([slot='end']) {\n	margin-inline-start: 0;\n}\n.items {\n	display: flex;\n	flex: 0 1 auto;\n	align-items: center;\n	min-width: 0;\n	overflow: hidden;\n}\n.item {\n	flex: 0 1 auto;\n	min-width: 0;\n	overflow: hidden;\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n/* The page counter is the one text that stays whole. */\n.item[aria-live] {\n	flex: none;\n}\n.item + .item::before {\n	content: '';\n	display: inline-block;\n	width: var(--office-border-width);\n	height: var(--office-space-3);\n	margin: 0 var(--office-space-2);\n	vertical-align: middle;\n	background: var(--office-border);\n	opacity: var(--office-status-bar-separator-opacity);\n}\n.item.sr,\n.item.sr::before {\n	position: absolute;\n	width: var(--office-space-px);\n	height: var(--office-space-px);\n	margin: calc(-1 * var(--office-space-px));\n	padding: 0;\n	overflow: hidden;\n	clip-path: inset(50%);\n	white-space: nowrap;\n	border: 0;\n}\n.item.sr::before {\n	display: none;\n}\n.item.saving {\n	color: var(--office-warning);\n}\n.item.error {\n	color: var(--office-danger);\n}\n.spacer {\n	flex: 1;\n}\n.toggles,\n.group {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-0);\n}\n/* The cards look (look.ts) turns the view switcher and the zoom into pills. */\n.group {\n	border-radius: var(--_office-look-pill, 0);\n	background: var(--_office-look-pill-track, transparent);\n}\n.group button {\n	border-radius: var(--_office-look-pill, var(--office-radius-sm));\n}\n.sep {\n	flex: none;\n	width: var(--office-border-width);\n	height: var(--office-space-3);\n	margin: 0 var(--office-space-0);\n	background: var(--office-border);\n	opacity: var(--office-status-bar-separator-opacity);\n}\n.bar button {\n	box-sizing: border-box;\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	gap: var(--office-space-1);\n	min-width: var(--office-control-height-xs);\n	min-height: var(--office-control-height-xs);\n	padding: var(--office-space-1);\n	border: 0;\n	border-radius: var(--office-radius-sm);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n	touch-action: manipulation;\n}\n.bar .text-action {\n	display: inline-block;\n	padding-inline: 0 var(--office-space-1);\n}\n.bar .text-action:focus-visible {\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n.bar button:hover {\n	background: var(--office-selected);\n	color: var(--office-foreground);\n}\n.bar button[aria-pressed='true'] {\n	color: var(--office-accent-ink);\n}\n.bar button:active {\n	opacity: 0.8;\n}\n.bar button:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.bar svg {\n	flex: none;\n	width: var(--office-icon-size);\n	height: var(--office-icon-size);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.toggle svg,\n.zoom-step svg {\n	width: var(--office-icon-size-sm);\n	height: var(--office-icon-size-sm);\n}\n.zoom-fit {\n	min-width: var(--office-zoom-value-width);\n	font-variant-numeric: tabular-nums;\n}\n@media (max-width: 767px) {\n	.narrow-hide,\n	.toggle .label {\n		display: none !important;\n	}\n}\n@media (pointer: coarse) {\n	.bar button {\n		min-width: var(--office-touch-target, 44px);\n		min-height: var(--office-touch-target, 44px);\n	}\n}\n@media (forced-colors: active) {\n	:host {\n		background: Canvas;\n		color: CanvasText;\n		border-top-color: CanvasText;\n	}\n	.bar button {\n		color: ButtonText;\n	}\n	.bar button:hover {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n	.bar button[aria-pressed='true'] {\n		border: var(--office-border-width) solid Highlight;\n	}\n	.bar button:focus-visible {\n		outline-color: Highlight;\n	}\n	.sep,\n	.item + .item::before {\n		background: CanvasText;\n	}\n}\n";

// src/chrome/status-bar.ts
var zoomPercentText = (percent3) => `${Math.round(percent3)}%`;
var zoomFitName = (percent3, fitLabel) => `${zoomPercentText(percent3)}, ${fitLabel}`;
var OfficeUiStatusBar = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static activateEvent = "office-status-activate";
  static styles = chunkYKQC6SDC_cjs.controlStyles(status_bar_default);
  static properties = {
    // Setting `state` marks the bar controlled, so it has an accessor below.
    label: { type: String },
    hasCollaboration: { state: true }
  };
  model;
  constructor() {
    super();
    this.label = null;
    this.hasCollaboration = false;
  }
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value ?? void 0;
    this.toggleAttribute("data-controlled", this.model !== void 0);
    this.requestUpdate("state");
  }
  activate(id) {
    this.fire(this.constructor.activateEvent, { id });
  }
  /** Keep native activation out of the host document's navigation shortcuts. */
  onKeydown(event) {
    const { key, ctrlKey, metaKey, altKey } = event;
    if ((key === " " || key === "Enter") && !ctrlKey && !metaKey && !altKey)
      event.stopPropagation();
  }
  willUpdate() {
    this.setAttribute("role", "group");
    if (!this.hasAttribute("aria-label")) this.setAttribute("aria-label", this.label ?? "Status");
  }
  button(className, spec) {
    return lit.html`<button
			type="button"
			class=${className}
			data-id=${spec.id}
			title=${spec.label}
			aria-label=${spec.label}
			aria-pressed=${ifDefined_js.ifDefined(spec.pressed === void 0 ? void 0 : String(spec.pressed))}
			?hidden=${spec.hidden === true}
			?disabled=${spec.disabled === true}
			@click=${() => this.activate(spec.id)}
			@keydown=${this.onKeydown}
			>${chunkYKQC6SDC_cjs.glyph(spec.icon, "icon")}${spec.text ? lit.html`<span class="label">${spec.text}</span>` : ""}</button
		>`;
  }
  zoomStep(id, label, icon) {
    return lit.html`<button
			type="button"
			class="zoom-step"
			data-id=${id}
			title=${label}
			aria-label=${label}
			@click=${() => this.activate(id)}
			@keydown=${this.onKeydown}
			>${chunkYKQC6SDC_cjs.glyph(icon, "icon")}</button
		>`;
  }
  render() {
    const state = this.model;
    const items = state?.items ?? [];
    const toggles = state?.toggles ?? [];
    const views = state?.views || [];
    const zoom = state?.zoom;
    const viewsHidden = views.every((spec) => spec.hidden === true);
    const togglesHidden = toggles.every((spec) => spec.hidden === true);
    const zoomHidden = !zoom || zoom.hidden === true;
    const percent3 = zoom ? zoomPercentText(zoom.percent) : "";
    const fitName = zoom ? zoomFitName(zoom.percent, zoom.fitLabel) : "";
    return lit.html`
			<div class="bar" part="bar">
				<span class="items" ?hidden=${items.length === 0}>
					${repeat_js.repeat(
      items,
      (spec) => spec.id,
      (spec) => spec.action ? lit.html`<button
										type="button"
										class="item text-action"
										data-item=${spec.id}
										title=${ifDefined_js.ifDefined(spec.title)}
										@click=${() => this.activate(spec.id)}
										@keydown=${this.onKeydown}
										>${spec.text}</button
									>` : lit.html`<span
										class="item${spec.tone === "saving" ? " saving" : ""}${spec.tone === "error" ? " error" : ""}${spec.narrowHide ? " narrow-hide" : ""}${spec.srOnly ? " sr" : ""}"
										data-item=${spec.id}
										title=${ifDefined_js.ifDefined(spec.title)}
										aria-live=${ifDefined_js.ifDefined(spec.live ? "polite" : void 0)}
										>${spec.text}</span
									>`
    )}
				</span>
				<slot></slot>
				<span class="spacer" ?hidden=${!state}></span>
				<slot name="summary"></slot>
				<span class="toggles" ?hidden=${togglesHidden}>
					${repeat_js.repeat(
      toggles,
      (spec) => spec.id,
      (spec) => this.button("toggle", spec)
    )}
				</span>
				<i class="sep tight" aria-hidden="true" ?hidden=${viewsHidden || togglesHidden}></i>
				<div class="group views" part="views" ?hidden=${viewsHidden}>
					${repeat_js.repeat(
      views,
      (spec) => spec.id,
      (spec) => this.button("view", spec)
    )}
				</div>
				<i class="sep tight" aria-hidden="true" ?hidden=${!this.hasCollaboration}></i>
				<slot
					name="collaboration"
					@slotchange=${(event) => this.hasCollaboration = event.target.assignedNodes().length > 0}
				></slot>
				<slot name="end"></slot>
				<i class="sep tight" aria-hidden="true" ?hidden=${zoomHidden}></i>
				<div class="group zoom" part="zoom" ?hidden=${zoomHidden}>
					${this.zoomStep("zoomOut", zoom?.outLabel ?? "", zoom?.outIcon ?? "minus")}
					<button
						type="button"
						class="zoom-fit"
						data-id="zoomFit"
						title=${zoom?.fitLabel ?? ""}
						aria-label=${fitName}
						@click=${() => this.activate("zoomFit")}
						@keydown=${this.onKeydown}
						>${percent3}</button
					>${this.zoomStep("zoomIn", zoom?.inLabel ?? "", zoom?.inIcon ?? "plus")}</div
				>
			</div>
		`;
  }
};
var defineStatusBar = chunkTZF262D7_cjs.definer("office-ui-status-bar", () => OfficeUiStatusBar);

// raw-css:src/form/zoom-slider.css?raw
var zoom_slider_default = ":host {\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-0);\n	font-size: var(--office-font-size-xs);\n	color: var(--office-foreground);\n	font-family: var(--office-font);\n}\nbutton {\n	box-sizing: border-box;\n	display: inline-grid;\n	place-items: center;\n	min-width: var(--office-target-size);\n	min-height: var(--office-target-size);\n	padding: 0;\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	font-size: var(--office-font-size-lg);\n	line-height: 1;\n	cursor: pointer;\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-background);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\nbutton:disabled {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\ninput {\n	width: var(--office-zoom-slider-width);\n	min-width: var(--office-zoom-slider-min-width);\n	margin: 0 var(--office-space-0);\n}\noutput {\n	min-width: var(--office-zoom-value-width);\n	text-align: center;\n	font-variant-numeric: tabular-nums;\n}\nsvg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n:host(:not([fit])) .fit {\n	display: none;\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	input {\n		flex: 1;\n	}\n}\n@media (forced-colors: active) {\n	button {\n		color: ButtonText;\n	}\n	button:disabled {\n		color: GrayText;\n	}\n}\n";

// raw-css:src/form/range-control.css?raw
var range_control_default = ".office-range-control {\n	accent-color: var(--office-accent);\n}\n.office-range-control:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\n.office-range-control:disabled {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\n";
function rangeControl(options) {
  return lit.html`<input
		class="office-range-control"
		type="range"
		aria-label=${options.label}
		aria-valuetext=${options.valueText}
		min=${options.min}
		max=${options.max}
		step=${options.step ?? 1}
		.value=${String(options.value)}
		?disabled=${options.disabled}
		@input=${(event) => {
    if (!options.disabled) options.onInput(event.target.valueAsNumber);
  }}
		@change=${() => {
    if (!options.disabled) options.onChange();
  }}
	/>`;
}

// src/form/zoom-slider.ts
var clampTo = (value, min, max) => Math.min(max, Math.max(min, Math.round(value)));
var finite = (value, fallback) => Number.isFinite(value) ? value : fallback;
var OfficeUiZoomSlider = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(zoom_slider_default, range_control_default);
  static properties = {
    // `value` clamps to the range, so it has a hand-written accessor below.
    value: { type: Number, reflect: true, noAccessor: true },
    min: { type: Number },
    max: { type: Number },
    step: { type: Number },
    disabled: chunkYKQC6SDC_cjs.flag,
    fit: { type: String, reflect: true },
    label: { type: String },
    outLabel: { type: String, attribute: "out-label" },
    inLabel: { type: String, attribute: "in-label" },
    sliderLabel: { type: String, attribute: "slider-label" }
  };
  requested = 100;
  constructor() {
    super();
    this.min = 10;
    this.max = 400;
    this.step = 10;
    this.disabled = false;
    this.fit = null;
    this.label = null;
    this.outLabel = null;
    this.inLabel = null;
    this.sliderLabel = null;
  }
  get value() {
    return clampTo(this.requested, this.low, this.high);
  }
  set value(next2) {
    const old = this.value;
    this.requested = finite(Number(next2), 100);
    this.requestUpdate("value", old);
  }
  get low() {
    return finite(this.min, 10);
  }
  get high() {
    return Math.max(this.low, finite(this.max, 400));
  }
  /** Office buttons snap to the next multiple of `step`, so 67% steps to 70%, not 77%. */
  stepBy(direction) {
    const step2 = Math.max(1, finite(this.step, 10));
    const current = this.value;
    const next2 = direction > 0 ? Math.floor(current / step2) * step2 + step2 : Math.ceil(current / step2) * step2 - step2;
    this.commit(next2, "change");
  }
  commit(next2, type) {
    if (chunkTZF262D7_cjs.present(this.disabled)) return;
    const value = clampTo(next2, this.low, this.high);
    if (value === this.value && type === "change") return;
    this.value = value;
    this.dispatchEvent(new Event("input", { bubbles: true, composed: true }));
    if (type === "change")
      this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
  }
  willUpdate() {
    this.setAttribute("role", "group");
    this.setAttribute("aria-label", this.label ?? "Zoom");
  }
  render() {
    const { value } = this;
    const disabled = chunkTZF262D7_cjs.present(this.disabled);
    const fit = this.fit || "Fit";
    const out = this.outLabel || "Zoom out";
    const inn = this.inLabel || "Zoom in";
    return lit.html`
			<button
				type="button"
				aria-label=${out}
				title=${out}
				?disabled=${disabled || value <= this.low}
				@click=${() => this.stepBy(-1)}
				>−</button
			>
			${rangeControl({
      label: this.sliderLabel || "Zoom",
      value,
      valueText: `${value}%`,
      min: this.low,
      max: this.high,
      disabled,
      onInput: (next2) => this.commit(next2, "input"),
      onChange: () => this.dispatchEvent(new Event("change", { bubbles: true, composed: true }))
    })}
			<button
				type="button"
				aria-label=${inn}
				title=${inn}
				?disabled=${disabled || value >= this.high}
				@click=${() => this.stepBy(1)}
				>+</button
			>
			<output>${value}%</output>
			<button
				class="fit"
				type="button"
				aria-label=${fit}
				title=${fit}
				?disabled=${disabled}
				@click=${() => this.fire("office-command", { command: "zoom-fit" })}
				>${chunkYKQC6SDC_cjs.glyph("fitPage", "fit-icon")}</button
			>
		`;
  }
};
var defineZoomSlider = chunkTZF262D7_cjs.definer("office-ui-zoom-slider", () => OfficeUiZoomSlider);

// raw-css:src/ribbon/gallery-host.css?raw
var gallery_host_default = ":host {\n	display: inline-flex;\n	position: relative;\n	flex: none;\n}\n";

// raw-css:src/ribbon/gallery.css?raw
var gallery_default = "[data-office-gallery] {\n	display: inline-flex;\n	position: relative;\n	flex: none;\n	color: var(--office-foreground);\n}\n[data-office-gallery] .gallery-view {\n	display: contents;\n}\n[data-office-gallery] button {\n	box-sizing: border-box;\n	font: inherit;\n	color: inherit;\n	cursor: pointer;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n}\n[data-office-gallery] button:hover:not(:disabled) {\n	background: var(--office-selected);\n}\n[data-office-gallery] button:disabled {\n	opacity: 0.4;\n	cursor: not-allowed;\n}\n[data-office-gallery] button:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n[data-office-gallery] .trigger {\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n	min-height: var(--office-gallery-trigger-height);\n	padding: 0 var(--office-space-1-5);\n	font-size: var(--office-font-size-sm);\n	white-space: nowrap;\n}\n[data-office-gallery]:not([mode='inline']) .trigger {\n	border-color: transparent;\n	background: transparent;\n}\n[data-office-gallery] .trigger svg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n[data-office-gallery][mode='inline'] .trigger,\n[data-office-gallery][chevron-only] .trigger {\n	align-self: stretch;\n	padding: 0 var(--office-space-1);\n}\n[data-office-gallery] .strip {\n	display: flex;\n	gap: var(--office-space-0);\n	padding: var(--office-space-0);\n	align-items: center;\n}\n[data-office-gallery] .tile {\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	flex: none;\n	padding: var(--office-space-0);\n}\n[data-office-gallery] .tile[aria-pressed='true'] {\n	border: var(--office-border-width-thick) solid var(--office-accent);\n	background: color-mix(in srgb, var(--office-accent) 15%, var(--office-background));\n}\n[data-office-gallery] .tile svg {\n	max-width: 100%;\n	max-height: 100%;\n}\n[data-office-gallery][mode='inline'] .strip {\n	/* A ribbon that runs out of room shows fewer tiles before it folds a group (the rest stay\n	   behind More), as Office does; unset, the strip keeps every tile. */\n	max-width: var(--office-ribbon-strip-max, none);\n	overflow-x: var(--office-ribbon-strip-overflow, visible);\n	gap: 0;\n	border: var(--office-border-width) solid var(--office-border);\n	border-inline-end: 0;\n	border-radius: var(--office-radius-sm) 0 0 var(--office-radius-sm);\n	background: var(--office-gallery-strip-background);\n}\n/* A tile the capped strip clips (gallery-strip-fit.ts) is behind More, as in Office. */\n[data-office-gallery][mode='inline'] .strip > .tile[data-strip-clipped] {\n	visibility: hidden;\n}\n[data-office-gallery][mode='inline'] .trigger {\n	border-radius: 0 var(--office-radius-sm) var(--office-radius-sm) 0;\n	background: var(--office-gallery-strip-background);\n}\n[data-office-gallery] .trigger.command {\n	border-color: transparent;\n	background: transparent;\n	justify-content: flex-start;\n}\n[data-office-gallery] .trigger.command:hover:not(:disabled) {\n	border-color: var(--office-border);\n	background: var(--office-selected);\n}\n[data-office-gallery] .trigger.command svg {\n	color: var(--office-command-icon-color);\n}\n[data-office-gallery] .trigger.command-large {\n	flex-direction: column;\n	align-items: center;\n	justify-content: flex-start;\n	gap: var(--office-space-0);\n	min-width: var(--office-gallery-command-min-width);\n	max-width: var(--office-gallery-command-max-width);\n	height: var(--office-gallery-command-height);\n	padding: var(--office-space-1);\n	font-size: var(--office-font-size-2xs);\n	line-height: var(--office-line-height-tight);\n	white-space: normal;\n	text-align: center;\n}\n[data-office-gallery] .trigger.command-large svg {\n	width: var(--office-gallery-command-icon);\n	height: var(--office-gallery-command-icon);\n}\n[data-office-gallery] .popup {\n	box-sizing: border-box;\n	position: fixed;\n	z-index: var(--office-z-popover);\n	max-width: calc(100vw - var(--office-space-4));\n	max-height: var(--office-gallery-popup-max-height);\n	overflow: auto;\n	padding: var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n}\n[data-office-gallery] .popup[hidden] {\n	display: none;\n}\n[data-office-gallery] .grid {\n	display: grid;\n	gap: var(--office-space-1);\n	width: max-content;\n	max-width: 100%;\n}\n[data-office-gallery] .heading {\n	margin: var(--office-space-1) 0 var(--office-space-1-5);\n	font-size: var(--office-font-size-xs);\n	font-weight: var(--office-font-weight-bold);\n}\n[data-office-gallery] .section + .section {\n	margin-top: var(--office-space-2-5);\n}\n[data-office-gallery][mode='panel'] {\n	display: block;\n}\n[data-office-gallery][mode='panel'] .grid {\n	width: 100%;\n}\n[data-office-gallery][mode='panel']:not([compact]) .tile {\n	flex-direction: column;\n	gap: var(--office-space-1);\n	width: 100% !important;\n	height: auto !important;\n	min-height: var(--office-target-size-touch);\n	padding: var(--office-space-1);\n}\n/* A compact panel's tiles share its width, so a row of touch-size tiles never runs past a narrow\n   pane; the preview keeps its size in the middle. */\n[data-office-gallery][mode='panel'][compact] .tile {\n	width: 100% !important;\n	min-width: 0;\n}\n[data-office-gallery][mode='panel'] .tile-label {\n	font-size: var(--office-font-size-xs);\n}\n[data-office-gallery][mode='panel'] .tile svg {\n	width: var(--office-gallery-preview-width);\n	height: var(--office-gallery-preview-height);\n}\n/* A labelled list (Borders): one entry per row, its preview beside its name. */\n[data-office-gallery] .section.list .grid {\n	gap: 0;\n	width: auto;\n	min-width: 12rem;\n}\n[data-office-gallery] .section.list .tile {\n	justify-content: flex-start;\n	gap: var(--office-space-2);\n	width: 100%;\n	padding: var(--office-space-0) var(--office-space-2);\n	border-color: transparent;\n	background: transparent;\n	font-size: var(--office-font-size-sm);\n	text-align: start;\n	white-space: nowrap;\n}\n[data-office-gallery] .section.list .tile svg {\n	flex: none;\n	width: var(--office-gallery-preview-width);\n	height: var(--office-gallery-preview-height);\n}\n/* The colour dialog behind a footer command (More Colors): opened by script, never seen itself. */\n[data-office-gallery] .footer-color-input {\n	position: absolute;\n	inset-inline-start: 0;\n	bottom: 0;\n	width: 1px;\n	height: 1px;\n	padding: 0;\n	border: 0;\n	opacity: 0;\n	pointer-events: none;\n}\n[data-office-gallery] .footer {\n	display: flex;\n	flex-direction: column;\n	margin-top: var(--office-space-2);\n	padding-top: var(--office-space-1);\n	border-top: var(--office-border-width) solid var(--office-border);\n}\n[data-office-gallery] .footer-item,\n[data-office-gallery] .tile-menu-item {\n	display: block;\n	padding: var(--office-space-1) var(--office-space-2);\n	border-color: transparent;\n	background: transparent;\n	font-size: var(--office-font-size-sm);\n	text-align: start;\n	white-space: nowrap;\n}\n[data-office-gallery] .tile-menu {\n	box-sizing: border-box;\n	position: fixed;\n	z-index: calc(var(--office-z-popover) + 1);\n	display: flex;\n	flex-direction: column;\n	min-width: 12rem;\n	padding: var(--office-space-1);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n}\n@media (pointer: coarse), (max-width: 1023px) {\n	[data-office-gallery] .trigger,\n	[data-office-gallery] .tile {\n		min-height: var(--office-target-size-touch);\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	[data-office-gallery] button,\n	[data-office-gallery] .popup {\n		color: ButtonText;\n		background: Canvas;\n		border-color: ButtonText;\n	}\n	[data-office-gallery] button:disabled {\n		color: GrayText;\n		opacity: 1;\n	}\n	[data-office-gallery] button:focus-visible,\n	[data-office-gallery] .tile[aria-pressed='true'] {\n		outline: var(--office-focus-width) solid Highlight;\n		border-color: Highlight;\n	}\n}\n";

// src/ribbon/gallery-styles.ts
var GALLERY_LIGHT_CSS = chunkYKQC6SDC_cjs.withTokens(gallery_default);
var injected = /* @__PURE__ */ new WeakSet();
function attachGalleryStyles(host) {
  const root = host.getRootNode();
  if (injected.has(root)) return;
  const doc = host.ownerDocument;
  const Sheet = doc.defaultView?.CSSStyleSheet;
  if (Sheet && "adoptedStyleSheets" in root && "replaceSync" in Sheet.prototype) {
    try {
      const sheet = new Sheet();
      sheet.replaceSync(GALLERY_LIGHT_CSS);
      root.adoptedStyleSheets = [...root.adoptedStyleSheets, sheet];
      injected.add(root);
      return;
    } catch {
    }
  }
  const style = doc.createElement("style");
  style.dataset.officeGalleryStyles = "";
  style.textContent = GALLERY_LIGHT_CSS;
  (root.nodeType === 9 ? doc.head : root).append(style);
  injected.add(root);
}

// src/ribbon/gallery-strip-fit.ts
var STRIP_CLIPPED_ATTRIBUTE = "data-strip-clipped";
function markClippedTiles(strip) {
  const box = strip.getBoundingClientRect();
  for (const tile of strip.querySelectorAll(":scope > .tile")) {
    const rect = tile.getBoundingClientRect();
    const clipped = box.width > 0 && (rect.right > box.right + 0.5 || rect.left < box.left - 0.5);
    tile.toggleAttribute(STRIP_CLIPPED_ATTRIBUTE, clipped);
  }
}
var StripFit = class {
  #strip = null;
  #observer;
  observe(strip) {
    if (strip !== this.#strip) {
      this.disconnect();
      this.#strip = strip;
      if (strip && typeof ResizeObserver === "function") {
        this.#observer = new ResizeObserver(() => markClippedTiles(strip));
        this.#observer.observe(strip);
      }
    }
    if (strip) markClippedTiles(strip);
  }
  disconnect() {
    this.#observer?.disconnect();
    this.#observer = void 0;
    this.#strip = null;
  }
};

// src/ribbon/popup-placement.ts
function placePopup(input) {
  const gap = input.gap ?? 4;
  const margin = input.margin ?? 8;
  const below = Math.max(0, input.viewportHeight - input.anchor.bottom - gap - margin);
  const above = Math.max(0, input.anchor.top - gap - margin);
  const side = input.height > below && above > below ? "above" : "below";
  const room = side === "above" ? above : below;
  const height = Math.min(input.height, room);
  const top = side === "above" ? input.anchor.top - gap - height : input.anchor.bottom + gap;
  const left = Math.max(
    margin,
    Math.min(input.anchor.left, input.viewportWidth - input.width - margin)
  );
  return {
    left,
    top: Math.max(margin, top),
    maxHeight: height < input.height ? height : null,
    side
  };
}
function placePopupAt(popup, anchor, options = {}) {
  const view = popup.ownerDocument.defaultView;
  if (!view) return null;
  popup.style.removeProperty("max-height");
  if (popup.dataset["popupCapped"] !== void 0) {
    popup.style.removeProperty("overflow-y");
    delete popup.dataset["popupCapped"];
  }
  const { width, height } = popup.getBoundingClientRect();
  const placement = placePopup({
    anchor,
    width,
    height,
    viewportWidth: view.innerWidth,
    viewportHeight: view.innerHeight,
    ...options
  });
  if (placement.maxHeight !== null) {
    popup.style.maxHeight = `${placement.maxHeight}px`;
    if (view.getComputedStyle(popup).overflowY === "visible") {
      popup.style.overflowY = "auto";
      popup.dataset["popupCapped"] = "";
    }
  }
  popup.style.left = `${placement.left}px`;
  popup.style.top = `${placement.top}px`;
  return placement;
}

// src/ribbon/gallery.ts
var OfficeUiGallery = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static pickEvent = "office-gallery-pick";
  static previewEvent = "office-gallery-preview";
  static previewEndEvent = "office-gallery-preview-end";
  /** Hover time before the first preview shows, so sweeping across the strip does not flash. */
  static previewDelayMs = 120;
  /** Grace before a preview ends, so moving between tiles does not flash the original. */
  static previewEndDelayMs = 60;
  static triggerAttribute = "data-gallery";
  static popupAttribute = "data-gallery-popup";
  static itemAttribute = "data-gallery-item";
  static compactAttribute = null;
  static styles = chunkYKQC6SDC_cjs.controlStyles(gallery_host_default);
  /** `mode`, `chevron-only`, `icon` and `compact` are read from the attributes. */
  static get observedAttributes() {
    return [...super.observedAttributes, "mode", "chevron-only", "icon", "compact"];
  }
  model;
  locked = false;
  opened = false;
  previewing;
  previewStartTimer;
  previewEndTimer;
  menu;
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value);
    if (name === "mode" && value === "panel") this.close();
    this.requestUpdate();
  }
  get state() {
    return this.model;
  }
  set state(value) {
    const next2 = value ?? void 0;
    const json = next2 ? JSON.stringify(next2) : "";
    if (this.stateJson === json && this.hasUpdated) return;
    this.stateJson = json;
    this.model = next2;
    this.pruneParsed(next2);
    this.requestUpdate("state");
  }
  stateJson = "";
  /** The parsed preview of each tile, kept while its markup is unchanged so Lit leaves it alone. */
  parsed = /* @__PURE__ */ new Map();
  parsedPreview(slot, item) {
    if (!item.preview) return null;
    const key = `${slot}::${item.id}`;
    const cached = this.parsed.get(key);
    if (cached?.markup === item.preview) return cached.node;
    const node = chunkWICUYWD3_cjs.parseSvgPreview(this.ownerDocument, item.preview);
    this.parsed.set(key, { markup: item.preview, node });
    return node;
  }
  /** Forget previews of tiles the new state no longer has. */
  pruneParsed(state) {
    const keep = /* @__PURE__ */ new Set();
    for (const item of state?.inline ?? []) keep.add(`inline::${item.id}`);
    for (const section of state?.sections ?? [])
      for (const item of section.items) keep.add(`${section.title ?? ""}::${item.id}`);
    for (const key of this.parsed.keys()) if (!keep.has(key)) this.parsed.delete(key);
  }
  get disabled() {
    return this.locked;
  }
  set disabled(value) {
    this.locked = chunkTZF262D7_cjs.present(value);
    this.requestUpdate("disabled");
  }
  get open() {
    return this.opened;
  }
  set open(value) {
    const next2 = chunkTZF262D7_cjs.present(value) && !this.unavailable() && this.getAttribute("mode") !== "panel";
    if (next2 === this.opened) return;
    this.opened = next2;
    this.cleanup();
    this.requestUpdate("open");
    if (next2 && this.isConnected) {
      const doc = this.ownerDocument;
      doc.addEventListener("pointerdown", this.onOutside, true);
      doc.addEventListener("keydown", this.onEscape);
      doc.defaultView?.addEventListener("resize", this.position);
      doc.addEventListener("scroll", this.position, true);
      this.position();
    }
  }
  close() {
    this.endPreview(true);
    this.closeMenu();
    this.open = false;
  }
  /** Close the popup and menu but leave a running preview for the pick that follows to settle. */
  dismiss() {
    clearTimeout(this.previewStartTimer);
    this.previewStartTimer = void 0;
    this.closeMenu();
    this.open = false;
  }
  // ---- Preview and context menu ---------------------------------------------------------
  canPreview() {
    return this.model?.preview === true && !this.model.command && !this.unavailable() && this.getAttribute("mode") !== "panel";
  }
  startPreview(itemId) {
    if (!this.canPreview() || this.menu) return;
    clearTimeout(this.previewEndTimer);
    if (this.previewing === itemId) return;
    clearTimeout(this.previewStartTimer);
    const show2 = () => {
      const state = this.model;
      if (!state || !this.canPreview()) return;
      this.previewing = itemId;
      this.fire(this.constructor.previewEvent, {
        gallery: state.id,
        itemId
      });
    };
    const statics = this.constructor;
    if (this.previewing !== void 0) show2();
    else this.previewStartTimer = setTimeout(show2, statics.previewDelayMs);
  }
  endPreview(immediate = false) {
    clearTimeout(this.previewStartTimer);
    this.previewStartTimer = void 0;
    clearTimeout(this.previewEndTimer);
    this.previewEndTimer = void 0;
    if (this.previewing === void 0) return;
    const end = () => {
      this.previewEndTimer = void 0;
      const state = this.model;
      if (this.previewing === void 0) return;
      this.previewing = void 0;
      this.fire(this.constructor.previewEndEvent, {
        gallery: state?.id ?? ""
      });
    };
    const statics = this.constructor;
    if (immediate) end();
    else this.previewEndTimer = setTimeout(end, statics.previewEndDelayMs);
  }
  findItem(itemId) {
    for (const section of this.model?.sections ?? []) {
      const found = section.items.find((item) => item.id === itemId);
      if (found) return found;
    }
    return this.model?.inline?.find((item) => item.id === itemId);
  }
  openMenu(itemId, x, y) {
    if (this.unavailable() || !this.findItem(itemId)?.actions?.length) return;
    this.endPreview(true);
    this.menu = { itemId, x, y };
    this.ownerDocument.addEventListener("pointerdown", this.onMenuOutside, true);
    this.requestUpdate();
  }
  closeMenu() {
    if (!this.menu) return;
    this.menu = void 0;
    this.ownerDocument.removeEventListener("pointerdown", this.onMenuOutside, true);
    this.requestUpdate();
  }
  onMenuOutside = (event) => {
    if (!event.composedPath().some((node) => node.classList?.contains("tile-menu")))
      this.closeMenu();
  };
  onTileContextMenu(event, itemId) {
    if (!this.findItem(itemId)?.actions?.length) return;
    event.preventDefault();
    event.stopPropagation();
    this.openMenu(itemId, event.clientX, event.clientY);
  }
  onMenuKey(event) {
    const items = Array.from(
      event.currentTarget.querySelectorAll("button")
    );
    const index = items.indexOf(event.target);
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      const itemId = this.menu?.itemId;
      this.closeMenu();
      const statics = this.constructor;
      this.querySelector(`[${statics.itemAttribute}="${itemId}"]`)?.focus();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      event.stopPropagation();
      const step2 = event.key === "ArrowDown" ? 1 : -1;
      items[(index + step2 + items.length) % items.length]?.focus();
    } else if (event.key === "Tab") {
      this.closeMenu();
    }
  }
  menuTemplate() {
    const menu = this.menu;
    const item = menu ? this.findItem(menu.itemId) : void 0;
    if (!menu || !item?.actions?.length) return "";
    return lit.html`<div
			class="tile-menu"
			role="menu"
			aria-label=${item.label}
			style="left:${menu.x}px;top:${menu.y}px"
			@keydown=${this.onMenuKey}
		>
			${item.actions.map(
      (action) => lit.html`<button
						type="button"
						role="menuitem"
						class="tile-menu-item"
						data-gallery-action=${action.id}
						@click=${() => this.pick(menu.itemId, action.id)}
						>${action.label}</button
					>`
    )}
		</div>`;
  }
  get trigger() {
    this.ensureRendered();
    return this.querySelector(".trigger");
  }
  /** The open popup; while closed it is not in the DOM, so this is a detached hidden placeholder. */
  get popup() {
    this.ensureRendered();
    const open = this.querySelector(".popup");
    if (open) return open;
    const attribute = this.constructor.popupAttribute;
    const id = this.state?.id;
    if (id === void 0) this.closedPopup.removeAttribute(attribute);
    else this.closedPopup.setAttribute(attribute, id);
    return this.closedPopup;
  }
  closedPopup = Object.assign(this.ownerDocument.createElement("div"), {
    className: "popup",
    hidden: true
  });
  /** The trigger glyph: `command.icon` for a command, else the `icon` attribute. */
  triggerIcon() {
    const name = this.model?.command?.icon ?? this.getAttribute("icon");
    if (!name) return null;
    const svg = this.iconNode ??= chunkYKQC6SDC_cjs.createIconSvg(this.ownerDocument);
    return chunkYKQC6SDC_cjs.paintIcon(svg, name) ? svg : null;
  }
  iconNode;
  emptyIcon;
  stripFit = new StripFit();
  connectedCallback() {
    this.setAttribute("data-office-gallery", "");
    attachGalleryStyles(this);
    super.connectedCallback();
    this.markHost();
  }
  /** Host attributes (never written before the element is connected). */
  markHost() {
    if (!this.isConnected) return;
    this.toggleAttribute("data-command", Boolean(this.model?.command));
    this.toggleAttribute("data-command-large", Boolean(this.model?.command?.large));
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.stripFit.disconnect();
    this.close();
    this.cleanup();
    clearTimeout(this.previewStartTimer);
    clearTimeout(this.previewEndTimer);
  }
  unavailable() {
    const state = this.model;
    return this.locked || !state || state.disabled === true || !state.sections.some((section) => section.items.length > 0);
  }
  pick(itemId, action) {
    const state = this.model;
    if (this.unavailable() || !state || !(state.sections.some((section) => section.items.some((item) => item.id === itemId)) || state.footer?.some((entry) => entry.id === itemId)))
      return;
    this.dismiss();
    if (this.getAttribute("mode") !== "panel") this.trigger.focus();
    this.fire(
      this.constructor.pickEvent,
      action === void 0 ? { gallery: state.id, itemId } : { gallery: state.id, itemId, action }
    );
    this.endPreview(true);
  }
  onTrigger() {
    if (this.model?.command) {
      this.pick(this.model.sections[0]?.items[0]?.id ?? "");
      return;
    }
    this.open = !this.open;
  }
  onKey(event) {
    const panel = this.getAttribute("mode") === "panel";
    if (panel || this.open) {
      const target = event.target;
      const tile = target.closest(".tile");
      const section = tile?.closest(".section");
      const items = Array.from(
        (panel ? section : this.popup)?.querySelectorAll(
          ".tile:not(:disabled)"
        ) ?? []
      );
      const index = tile ? items.indexOf(tile) : -1;
      const columns = this.model?.sections[Array.from(this.querySelectorAll(".section")).indexOf(section)]?.columns ?? 1;
      const delta = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: columns, ArrowUp: -columns }[event.key];
      const next2 = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : delta === void 0 ? -1 : (index + delta + items.length) % items.length;
      if (index >= 0 && next2 >= 0) {
        event.preventDefault();
        event.stopPropagation();
        items[next2]?.focus();
        if (panel && !this.hasAttribute("compact")) items[next2]?.click();
        return;
      }
      if (panel) return;
    }
    const trigger = this.trigger;
    if (event.key === "Escape" && this.open) {
      event.stopPropagation();
      event.preventDefault();
      this.close();
      trigger.focus();
    }
    if (event.key === "ArrowDown" && event.target === trigger) {
      event.stopPropagation();
      event.preventDefault();
      this.open = true;
      this.popup.querySelector("button:not(:disabled)")?.focus();
    }
    if (event.key === "Enter" || event.key === " ") event.stopPropagation();
  }
  /** The Menu key and Shift+F10 open a tile's context menu where the tile is. */
  onTileKey(event, itemId) {
    if (event.key !== "ContextMenu" && !(event.key === "F10" && event.shiftKey)) return;
    if (!this.findItem(itemId)?.actions?.length) return;
    event.preventDefault();
    event.stopPropagation();
    const box = event.currentTarget.getBoundingClientRect();
    this.openMenu(itemId, box.left, box.bottom);
  }
  onOutside = (event) => {
    if (!event.composedPath().includes(this)) this.close();
  };
  onEscape = (event) => {
    if (event.key !== "Escape") return;
    event.stopPropagation();
    this.close();
    this.trigger.focus();
  };
  position = () => {
    const window = this.ownerDocument.defaultView;
    const popup = this.querySelector(".popup");
    if (!window || !popup) return;
    const placement = placePopupAt(popup, this.trigger.getBoundingClientRect());
    if (!placement) return;
    const { left, top } = placement;
    const placed = popup.getBoundingClientRect();
    if (placed.width > 0 && (placed.left !== left || placed.top !== top)) {
      popup.style.left = `${2 * left - placed.left}px`;
      popup.style.top = `${2 * top - placed.top}px`;
    }
  };
  cleanup() {
    const doc = this.ownerDocument;
    doc.removeEventListener("pointerdown", this.onOutside, true);
    doc.removeEventListener("keydown", this.onEscape);
    doc.defaultView?.removeEventListener("resize", this.position);
    doc.removeEventListener("scroll", this.position, true);
  }
  // ---- Light-DOM template ---------------------------------------------------------------
  tile(slot, item, width, height, disabled, listed = false) {
    const { itemAttribute, compactAttribute } = this.constructor;
    const preview = this.parsedPreview(slot, item);
    return staticHtml_js.html`<button
			type="button"
			class="tile"
			${staticHtml_js.unsafeStatic(compactAttribute ?? "")}
			${staticHtml_js.unsafeStatic(itemAttribute)}=${item.id}
			?disabled=${disabled}
			aria-pressed=${String(item.applied === true)}
			aria-label=${item.label}
			title=${item.title ?? item.label}
			style=${listed ? `--office-gallery-preview-width:${width}px;--office-gallery-preview-height:${height}px` : `width:${width + 6}px;height:${height + 6}px;--office-gallery-preview-width:${width}px;--office-gallery-preview-height:${height}px`}
			@click=${() => this.pick(item.id)}
			@pointerenter=${(event) => {
      if (event.pointerType !== "touch") this.startPreview(item.id);
    }}
			@pointerleave=${() => this.endPreview()}
			@focus=${(event) => {
      if (event.currentTarget.matches(":focus-visible"))
        this.startPreview(item.id);
    }}
			@blur=${() => this.endPreview()}
			@contextmenu=${(event) => this.onTileContextMenu(event, item.id)}
			@keydown=${(event) => this.onTileKey(event, item.id)}
		>${preview}${listed || this.getAttribute("mode") === "panel" && !this.hasAttribute("compact") ? lit.html`<span class="tile-label">${item.label}</span>` : ""}</button>`;
  }
  lightTemplate() {
    const statics = this.constructor;
    const state = this.model;
    const disabled = this.unavailable();
    const title = state?.label ?? "";
    if (this.getAttribute("mode") === "panel")
      return lit.html`<div class="gallery-panel" role="group" aria-label=${title} @keydown=${this.onKey}
				>${(state?.sections ?? []).map((section) => this.section(section, disabled))}</div
			>`;
    const inline = this.getAttribute("mode") === "inline" && !this.hasAttribute("chevron-only");
    const chevronOnly = this.hasAttribute("chevron-only");
    const command = state?.command;
    const first = state?.sections[0];
    const inlineItems = state?.inline ?? first?.items ?? [];
    const triggerTitle = command ? command.hint ?? title : inline ? state?.moreLabel ?? `More ${title}` : title;
    const icon = this.triggerIcon() ?? (this.emptyIcon ??= chunkYKQC6SDC_cjs.createIconSvg(this.ownerDocument));
    const trigger = staticHtml_js.html`<button
			type="button"
			class="trigger${command ? " command" : ""}${command?.large ? " command-large" : ""}"
			${staticHtml_js.unsafeStatic(statics.compactAttribute ?? "")}
			${staticHtml_js.unsafeStatic(statics.triggerAttribute)}=${ifDefined_js.ifDefined(state?.id)}
			title=${disabled ? state?.disabledReason ?? triggerTitle : triggerTitle}
			aria-label=${command ? title : triggerTitle}
			aria-description=${ifDefined_js.ifDefined(disabled ? state?.disabledReason : void 0)}
			aria-pressed=${ifDefined_js.ifDefined(command?.pressed)}
			aria-haspopup=${ifDefined_js.ifDefined(command ? void 0 : "dialog")}
			aria-expanded=${ifDefined_js.ifDefined(command || !state ? void 0 : String(this.opened))}
			?disabled=${!state || disabled}
			@click=${this.onTrigger}
		>${command || !inline && !chevronOnly ? lit.html`${icon}<span>${title}</span>` : ""}${command ? "" : lit.html`<span aria-hidden="true">⌄</span>`}</button>`;
    const popup = staticHtml_js.html`<div
			class="popup"
			role="dialog"
			aria-label=${title}
			${staticHtml_js.unsafeStatic(statics.popupAttribute)}=${ifDefined_js.ifDefined(state?.id)}
		>${(state?.sections ?? []).map((section) => this.section(section, disabled))}${this.footer(disabled)}</div>`;
    return lit.html`<span class="gallery-view" @keydown=${this.onKey}>
			<div class="strip" ?hidden=${!inline} style=${inline ? "" : "display:none"}>
				${inline ? repeat_js.repeat(
      inlineItems,
      (item) => item.id,
      (item) => this.tile(
        "inline",
        item,
        first?.tileWidth ?? 40,
        first?.tileHeight ?? 30,
        disabled
      )
    ) : ""}
			</div>
			${trigger}${this.opened ? popup : ""}${this.menuTemplate()}${state?.footer?.some((entry) => entry.input === "color") ? lit.html`<input
							type="color"
							class="footer-color-input"
							tabindex="-1"
							aria-hidden="true"
							@change=${this.onColorInput}
						/>` : ""}
		</span>`;
  }
  /** Footer commands; one that asks for a colour first (see {@link OfficeGalleryAction.input}) does that. */
  footer(disabled) {
    const entries = (this.model?.footer ?? []).filter(
      (entry) => entry.input !== "eyedropper" || eyeDropperCtor(this.ownerDocument) !== void 0
    );
    if (entries.length === 0) return "";
    return lit.html`<div class="footer" role="group">
			${entries.map(
      (entry) => lit.html`<button
						type="button"
						class="footer-item"
						data-gallery-footer=${entry.id}
						?disabled=${disabled}
						@click=${() => this.onFooter(entry)}
						>${entry.label}</button
					>`
    )}
		</div>`;
  }
  onFooter(entry) {
    if (entry.input === "color") {
      const input = this.querySelector(".footer-color-input");
      if (!input) return;
      input.dataset.galleryFooterInput = entry.id;
      input.value = /^#[0-9a-f]{6}$/iu.test(entry.value ?? "") ? entry.value : "#000000";
      this.dismiss();
      input.click();
      return;
    }
    if (entry.input === "eyedropper") {
      const Dropper = eyeDropperCtor(this.ownerDocument);
      if (!Dropper) return;
      this.dismiss();
      void new Dropper().open().then((result) => this.pickColor(entry.id, result.sRGBHex)).catch(() => void 0);
      return;
    }
    this.pick(entry.id);
  }
  /** A footer command's colour arrived: pick it with the colour as its `action`. */
  pickColor(entryId, color) {
    const hex = color.trim().toLowerCase();
    if (/^#[0-9a-f]{6}$/u.test(hex)) this.pick(entryId, hex);
  }
  onColorInput = (event) => {
    const input = event.currentTarget;
    const entryId = input.dataset.galleryFooterInput;
    if (entryId) this.pickColor(entryId, input.value);
  };
  section(section, disabled) {
    const listed = section.list === true;
    return lit.html`<section class="section${listed ? " list" : ""}">
			${section.title ? lit.html`<div class="heading">${section.title}</div>` : ""}
			<div
				class="grid"
				style="grid-template-columns:repeat(${listed ? 1 : section.columns}, minmax(0, 1fr))"
			>
				${repeat_js.repeat(
      section.items,
      (item) => item.id,
      (item) => this.tile(
        section.title ?? "",
        item,
        section.tileWidth,
        section.tileHeight,
        disabled,
        listed
      )
    )}
			</div>
		</section>`;
  }
  /** The tiles are light-DOM children of the host, shown through this slot. */
  render() {
    return lit.html`<slot></slot>`;
  }
  updated() {
    const state = this.model;
    if (state && this.unavailable() && this.opened) this.close();
    if (this.detachedFirstRender) return;
    lit.render(this.lightTemplate(), this, { host: this });
    this.markHost();
    this.stripFit.observe(
      this.getAttribute("mode") === "inline" ? this.querySelector(":scope > .gallery-view > .strip") : null
    );
    if (this.opened) this.position();
    const menu = this.querySelector(".tile-menu");
    if (menu && !menu.contains(this.ownerDocument.activeElement))
      menu.querySelector("button")?.focus();
  }
};
function eyeDropperCtor(doc) {
  const view = doc.defaultView;
  return typeof view?.EyeDropper === "function" ? view.EyeDropper : void 0;
}
var defineGallery = chunkTZF262D7_cjs.definer("office-ui-gallery", () => OfficeUiGallery);

// raw-css:src/dialog/chart-picker.css?raw
var chart_picker_default = ":host {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-3);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size);\n	color: var(--office-foreground);\n}\n/* Keep the current chart preview and grouping on screen when the catalogue is long. */\n:host([change-only]) office-ui-gallery {\n	max-height: min(45vh, 28rem);\n	overflow: auto;\n	overscroll-behavior: contain;\n}\n@media (min-width: 760px) {\n	:host([change-only]) {\n		display: grid;\n		grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);\n		grid-template-rows: auto auto 1fr;\n		align-items: start;\n	}\n	:host([change-only]) office-ui-gallery {\n		grid-row: 1 / 4;\n		max-height: min(65vh, 32rem);\n	}\n	:host([change-only]) .preview {\n		grid-column: 2;\n		grid-row: 1;\n	}\n	:host([change-only]) .field {\n		grid-column: 2;\n		grid-row: 2;\n	}\n}\n[hidden] {\n	display: none !important;\n}\n.field {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-1);\n}\n.field > span {\n	font-size: var(--office-font-size-sm);\n	color: var(--office-muted-foreground);\n}\n.field small {\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-2xs);\n}\ninput,\nselect,\ntextarea {\n	box-sizing: border-box;\n	width: 100%;\n	min-height: var(--office-control-height-md);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: inherit;\n	font: inherit;\n}\ntextarea {\n	font-family: ui-monospace, 'Cascadia Mono', Consolas, monospace;\n	resize: vertical;\n}\ninput:focus-visible,\nselect:focus-visible,\ntextarea:focus-visible,\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: 0;\n}\n.preview {\n	display: flex;\n	align-items: center;\n	justify-content: center;\n	aspect-ratio: 360 / 220;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n}\n.preview svg {\n	max-width: 100%;\n	height: auto;\n}\n";

// src/dialog/chart-picker.ts
var ENGLISH = {
  chartType: "Chart type",
  grouping: "Grouping",
  title: "Chart title",
  data: "Chart data",
  dataHint: "One row per line, values separated by tabs or commas. The first row names the series.",
  preview: "Preview"
};
var TILE = { width: 96, height: 60 };
var PREVIEW = { width: 360, height: 220 };
var OfficeUiChartPicker = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(chart_picker_default);
  static properties = {
    changeOnly: { type: Boolean, attribute: "change-only", reflect: true }
  };
  choice = { type: "", grouping: "", title: "" };
  typeList = [];
  groupingList = [];
  grouped = [];
  text = ENGLISH;
  draw;
  constructor() {
    super();
    this.changeOnly = false;
  }
  get types() {
    return this.typeList;
  }
  set types(value) {
    this.typeList = value;
    if (!this.choice.type && value[0]) this.choice = { ...this.choice, type: value[0].id };
    this.requestUpdate("types");
  }
  get groupings() {
    return this.groupingList;
  }
  set groupings(value) {
    this.groupingList = value;
    if (!this.choice.grouping && value[0]) this.choice = { ...this.choice, grouping: value[0].id };
    this.requestUpdate("groupings");
  }
  get groupedTypes() {
    return this.grouped;
  }
  set groupedTypes(value) {
    this.grouped = value;
    this.requestUpdate("groupedTypes");
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...ENGLISH, ...value };
    this.requestUpdate("labels");
  }
  get drawPreview() {
    return this.draw;
  }
  set drawPreview(value) {
    this.draw = value;
    this.requestUpdate("drawPreview");
  }
  get value() {
    return { ...this.choice };
  }
  set value(value) {
    this.choice = { ...value };
    this.requestUpdate("value");
  }
  edit(patch) {
    this.choice = { ...this.choice, ...patch };
    this.requestUpdate("value");
    this.fire("office-chart-change", this.value);
  }
  picked(event) {
    const id = event.detail.itemId;
    if (this.typeList.some((type) => type.id === id)) this.edit({ type: id });
  }
  svg(value, tile) {
    try {
      return this.draw?.(value, PREVIEW, tile) ?? "";
    } catch {
      return "";
    }
  }
  updated() {
    const gallery = this.renderRoot.querySelector(
      "office-ui-gallery"
    );
    if (gallery)
      gallery.state = {
        id: "chart-type",
        label: this.text.chartType,
        sections: [
          {
            columns: this.changeOnly ? 3 : 4,
            tileWidth: TILE.width,
            tileHeight: TILE.height,
            items: this.typeList.map((type) => ({
              id: type.id,
              label: type.label,
              applied: type.id === this.choice.type,
              preview: this.svg({ ...this.choice, type: type.id, title: "" }, true)
            }))
          }
        ]
      };
    const preview = this.renderRoot.querySelector(".preview");
    if (preview) {
      const node = chunkWICUYWD3_cjs.parseSvgPreview(this.ownerDocument, this.svg(this.choice, false));
      preview.replaceChildren(...node ? [node] : []);
    }
  }
  render() {
    defineGallery(this.ownerDocument.defaultView?.customElements);
    const text2 = this.text;
    const hasGrouping = this.groupingList.length > 0 && this.grouped.includes(this.choice.type);
    return lit.html`<office-ui-gallery
				mode="panel"
				@office-gallery-pick=${(event) => this.picked(event)}
			></office-ui-gallery
			>${hasGrouping ? lit.html`<label class="field"
							><span>${text2.grouping}</span
							><select
								data-key="grouping"
								aria-label=${text2.grouping}
								@change=${(event) => this.edit({ grouping: event.target.value })}
								>${this.groupingList.map(
      (grouping) => lit.html`<option
											value=${grouping.id}
											?selected=${grouping.id === this.choice.grouping}
											>${grouping.label}</option
										>`
    )}</select
							></label
						>` : lit.nothing}${this.changeOnly ? lit.nothing : lit.html`<label class="field"
							><span>${text2.title}</span
							><input
								data-key="title"
								type="text"
								aria-label=${text2.title}
								.value=${this.choice.title}
								@input=${(event) => this.edit({ title: event.target.value })}
						/></label>`}${this.choice.data === void 0 || this.changeOnly ? lit.nothing : lit.html`<label class="field"
							><span>${text2.data}</span
							><textarea
								data-key="data"
								rows="5"
								spellcheck="false"
								aria-label=${text2.data}
								.value=${this.choice.data}
								@input=${(event) => this.edit({ data: event.target.value })}
							></textarea
							><small>${text2.dataHint}</small></label
						>`} <div class="preview" role="img" aria-label=${text2.preview}></div>`;
  }
};
var defineChartPicker = chunkTZF262D7_cjs.definer("office-ui-chart-picker", () => OfficeUiChartPicker);

// raw-css:src/dialog/message-dialog.css?raw
var message_dialog_default = "/* The box is a native modal <dialog>, so it enters the top layer and sits above any other modal\n   dialog on the page. The host's own overlay only stands in where showModal is unavailable. */\n:host {\n	position: fixed;\n	inset: 0;\n	z-index: calc(var(--office-z-popover) + 200);\n	display: flex;\n	align-items: center;\n	justify-content: center;\n	background: var(--office-overlay);\n}\n:host([data-modal]) {\n	position: static;\n	display: contents;\n	background: none;\n}\n:host([hidden]) {\n	display: none !important;\n}\ndialog.box {\n	box-sizing: border-box;\n	width: min(calc(100vw - 2 * var(--office-space-4)), 26rem);\n	max-width: none;\n	max-height: var(--office-dialog-max-height);\n	margin: auto;\n	padding: 0;\n	overflow: auto;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-lg);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size);\n}\ndialog.box:not([open]) {\n	display: none;\n}\n:host(:not([data-modal])) dialog.box {\n	position: relative;\n	inset: auto;\n}\ndialog.box::backdrop {\n	background: var(--office-overlay);\n}\ndialog.box:focus {\n	outline: none;\n}\n.content {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-3);\n	padding: var(--office-space-5);\n}\nh2 {\n	margin: 0;\n	font-size: var(--office-font-size-lg);\n	font-weight: 600;\n}\n.message {\n	margin: 0;\n	overflow: auto;\n	white-space: pre-wrap;\n	overflow-wrap: anywhere;\n}\nlabel {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-1);\n}\ninput {\n	box-sizing: border-box;\n	width: 100%;\n	min-height: var(--office-control-height-lg);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n}\ninput:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.actions {\n	display: flex;\n	flex-wrap: wrap;\n	justify-content: flex-end;\n	gap: var(--office-space-2);\n}\nbutton {\n	box-sizing: border-box;\n	min-width: var(--office-dialog-button-min-width);\n	min-height: var(--office-control-height-lg);\n	padding: var(--office-space-1-5) var(--office-space-3-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: 500 var(--office-font-size) / 1.2 var(--office-font);\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton:hover {\n	background: var(--office-selected);\n}\nbutton.primary {\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\nbutton.danger {\n	border-color: var(--office-danger);\n	background: var(--office-danger);\n	color: var(--office-danger-foreground);\n}\nbutton.primary:hover,\nbutton.danger:hover {\n	opacity: 0.9;\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (pointer: coarse), (max-width: 767px) {\n	button {\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	dialog.box {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	dialog.box::backdrop {\n		background: transparent;\n	}\n	button,\n	button.primary,\n	button.danger {\n		border-color: ButtonText;\n		background: ButtonFace;\n		color: ButtonText;\n	}\n	button:hover {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";

// src/dialog/message-dialog.ts
var nextId = 0;
var OfficeUiMessageDialog = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static resultEvent = "office-message-dialog-result";
  static styles = chunkYKQC6SDC_cjs.controlStyles(message_dialog_default);
  static properties = {
    kind: { type: String },
    tone: { type: String },
    heading: { type: String },
    message: { type: String },
    confirmLabel: { type: String, attribute: "confirm-label" },
    cancelLabel: { type: String, attribute: "cancel-label" },
    inputLabel: { type: String, attribute: "input-label" },
    passwordPrompt: { type: Boolean, attribute: false },
    value: { type: String },
    placeholder: { type: String }
  };
  settled = false;
  returnFocus = null;
  uid = `office-message-${++nextId}`;
  constructor() {
    super();
    this.kind = "confirm";
    this.tone = "default";
    this.heading = "";
    this.message = "";
    this.confirmLabel = "OK";
    this.cancelLabel = "Cancel";
    this.inputLabel = "";
    this.passwordPrompt = false;
    this.value = "";
    this.placeholder = "";
    this.addEventListener("keydown", (event) => this.onKey(event));
  }
  connectedCallback() {
    const active2 = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
    this.returnFocus = active2 instanceof HTMLElement && active2 !== this.ownerDocument.body ? active2 : null;
    super.connectedCallback();
    this.settled = false;
    queueMicrotask(() => {
      if (this.isConnected) this.focusInitial();
    });
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.finish(false);
    const target = this.returnFocus;
    this.returnFocus = null;
    if (target?.isConnected) target.focus?.();
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  /**
   * Show the box as a native modal `<dialog>`: it enters the top layer, so it sits above (and
   * takes over from) any other modal dialog the page has open, and the rest of the page goes
   * inert. Where `showModal` is missing the host's fixed overlay styling stands in.
   */
  openModal() {
    const box = this.renderRoot.querySelector("dialog.box");
    if (!box || box.open) return;
    try {
      box.showModal();
      this.setAttribute("data-modal", "");
    } catch {
      box.setAttribute("open", "");
      this.removeAttribute("data-modal");
    }
  }
  /** The control that takes focus when the dialog opens. */
  initialFocus() {
    if (this.kind === "prompt") return this.input;
    return this.renderRoot.querySelector(
      this.tone === "danger" && this.kind === "confirm" ? ".cancel" : ".confirm"
    );
  }
  focusInitial() {
    this.ensureRendered();
    this.openModal();
    const box = this.renderRoot.querySelector(".box");
    (this.initialFocus() ?? box)?.focus();
    if (this.kind === "prompt") this.input?.select();
  }
  /** A masked prompt returns its answer directly to the waiting caller.
   * Neither a public value property nor an event transports the password. */
  takePassword() {
    const input = this.input;
    if (!this.passwordPrompt || input?.type !== "password") return "";
    const answer = input.value;
    input.value = "";
    return answer;
  }
  /** The result event's detail; a subclass adds its own fields. */
  resultDetail(confirmed) {
    const value = confirmed && this.kind === "prompt" && !this.passwordPrompt ? this.input?.value ?? this.value : "";
    return { confirmed, value };
  }
  /** Emit the result once; later calls (a second click, removal after a click) do nothing. */
  finish(confirmed) {
    if (this.settled) return;
    this.settled = true;
    const { resultEvent } = this.constructor;
    this.fire(resultEvent, this.resultDetail(confirmed));
  }
  /** Escape, the native `cancel` and a press on the dim area outside the box: cancels. */
  dismiss(_reason) {
    this.finish(false);
  }
  /** Enter outside a button: confirms. */
  accept() {
    this.finish(true);
  }
  onKey(event) {
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      this.dismiss("escape");
    } else if (event.key === "Enter" && !event.isComposing) {
      const target = event.composedPath()[0];
      if (target instanceof HTMLButtonElement) return;
      event.preventDefault();
      event.stopPropagation();
      this.accept();
    } else if (event.key === "Tab") {
      const box = this.renderRoot.querySelector(".box");
      if (!box) return;
      const items = chunkRC3VAESC_cjs.modalFocusableElements(box);
      const current = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
      const at = items.findIndex((item) => item === current);
      const last = items.length - 1;
      if (at < 0 || !event.shiftKey && at === last || event.shiftKey && at === 0) {
        event.preventDefault();
        items[at < 0 || !event.shiftKey ? 0 : last]?.focus();
      }
    }
  }
  render() {
    const title = `${this.uid}-title`;
    const body = `${this.uid}-body`;
    return lit.html`
			<dialog
				class="box"
				role="alertdialog"
				aria-modal="true"
				aria-labelledby=${title}
				aria-describedby=${body}
				tabindex="-1"
				@click=${(event) => {
      if (event.target === event.currentTarget) this.dismiss("backdrop");
    }}
				@cancel=${(event) => {
      event.preventDefault();
      this.dismiss("escape");
    }}
			>
				<div class="content">${this.renderContent(title, body)}</div>
			</dialog>
		`;
  }
  /** The box's content: heading, message, the prompt's field and the buttons. */
  renderContent(title, body) {
    const confirmClass = this.tone === "danger" ? "confirm danger" : "confirm primary";
    const confirm = lit.html`<button
			class=${confirmClass}
			type="button"
			@click=${() => this.finish(true)}
			>${this.confirmLabel}</button
		>`;
    return lit.html`<h2 id=${title}>${this.heading}</h2>
			<p class="message" id=${body}>${this.message}</p>
			${this.kind === "prompt" ? lit.html`<label
							>${this.inputLabel ? lit.html`<span>${this.inputLabel}</span>` : lit.nothing}<input
								type=${this.passwordPrompt ? "password" : "text"}
								.value=${this.value}
								placeholder=${this.placeholder}
								aria-label=${this.inputLabel || this.heading}
								aria-describedby=${body}
								autocomplete="off"
						/></label>` : lit.nothing}
			<div class="actions">
				${this.confirmFirst ? confirm : lit.nothing}${this.kind === "alert" ? lit.nothing : lit.html`<button class="cancel" type="button" @click=${() => this.finish(false)}
								>${this.cancelLabel}</button
							>`}${this.confirmFirst ? lit.nothing : confirm}
			</div>`;
  }
  /**
   * Whether the confirm button comes before Cancel (in reading and Tab order), as in Windows
   * dialogs (`OK`, `Cancel`). The shared dialogs put Cancel first.
   */
  get confirmFirst() {
    return false;
  }
};
var defineMessageDialog = chunkTZF262D7_cjs.definer("office-ui-message-dialog", () => OfficeUiMessageDialog);

// src/dialog/message-dialogs.ts
var queue = [];
var active = false;
function mountPoint(host) {
  const doc = typeof document === "undefined" ? void 0 : document;
  if (!host) return doc?.body ?? null;
  if (host instanceof ShadowRoot) return host;
  if (host instanceof Document) return host.body;
  if (host instanceof Element) {
    if (host.shadowRoot) return host.shadowRoot;
    const themed = host.closest("[data-office-theme]");
    if (themed) return themed.shadowRoot ?? themed;
    const root = host.getRootNode();
    return root instanceof ShadowRoot ? root : host.ownerDocument.body ?? null;
  }
  return doc?.body ?? null;
}
function createDialog(parent, tag) {
  const doc = parent.ownerDocument ?? (parent instanceof Document ? parent : null);
  const registered = doc?.defaultView?.customElements?.get(tag);
  const dialog = doc?.createElement(tag) ?? null;
  if (!dialog || !registered || !(dialog instanceof registered)) {
    return null;
  }
  return dialog;
}
function show(request, settle) {
  if (request.signal?.aborted) return settle(request.fallback);
  const parent = mountPoint(request.host);
  if (!parent) return settle(request.fallback);
  request.define();
  const dialog = createDialog(parent, request.tag);
  if (!dialog) return settle(request.fallback);
  request.configure(dialog);
  const { resultEvent } = dialog.constructor;
  const close = (value) => {
    dialog.removeEventListener(resultEvent, onResult);
    request.signal?.removeEventListener("abort", onAbort);
    dialog.remove();
    settle(value);
  };
  const onAbort = () => close(request.fallback);
  const onResult = (event) => {
    event.stopPropagation();
    const detail = event.detail;
    close(request.result(detail));
  };
  dialog.addEventListener(resultEvent, onResult);
  request.signal?.addEventListener("abort", onAbort, { once: true });
  parent.appendChild(dialog);
}
function next() {
  if (active) return;
  const pending2 = queue.shift();
  if (!pending2) return;
  active = true;
  let settled = false;
  pending2.run(() => {
    if (settled) return;
    settled = true;
    active = false;
    next();
  });
}
function queueMessageDialog(request) {
  return new Promise((resolve) => {
    queue.push({
      run: (done) => {
        let answered = false;
        const settle = (value) => {
          if (answered) return;
          answered = true;
          resolve(value);
          done();
        };
        try {
          show(request, settle);
        } catch {
          settle(request.fallback);
        }
      }
    });
    next();
  });
}
function ask(kind, options) {
  let masked;
  return queueMessageDialog({
    tag: "office-ui-message-dialog",
    define: defineMessageDialog,
    host: options.host,
    ...options.signal ? { signal: options.signal } : {},
    fallback: { confirmed: false, value: "" },
    result: (detail) => {
      if (!masked) return detail;
      const value = masked.takePassword();
      return { confirmed: detail.confirmed, value: detail.confirmed ? value : "" };
    },
    configure: (element) => {
      const dialog = element;
      if (kind === "prompt" && options.password) {
        if (typeof dialog.takePassword !== "function")
          throw new Error("Masked prompts are unavailable.");
        masked = dialog;
        dialog.passwordPrompt = true;
      }
      dialog.kind = kind;
      dialog.tone = options.tone ?? "default";
      dialog.heading = options.title;
      dialog.message = options.message;
      if (options.confirmLabel) dialog.confirmLabel = options.confirmLabel;
      if (options.cancelLabel) dialog.cancelLabel = options.cancelLabel;
      if (options.label) dialog.inputLabel = options.label;
      dialog.value = masked ? "" : options.defaultValue ?? "";
      dialog.placeholder = options.placeholder ?? "";
    }
  });
}
async function confirmDialog(options) {
  return (await ask("confirm", options)).confirmed;
}
async function promptDialog(options) {
  const result = await ask("prompt", options);
  return result.confirmed ? result.value : null;
}
async function alertDialog(options) {
  await ask("alert", options);
}

// src/form/color-input/live-color-leaves.ts
function isContainer(value) {
  if (Array.isArray(value)) {
    return true;
  }
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}
function childOf(value, key) {
  return isContainer(value) ? value[key] : void 0;
}
function hasChild(value, key) {
  return isContainer(value) && Object.hasOwn(value, key);
}
function diffLeaves(before, beforeHas, after, afterHas, path, out) {
  if (beforeHas === afterHas && Object.is(before, after)) {
    return;
  }
  if (before === void 0 && isContainer(after)) {
    out.created.push(path);
    for (const key of Object.keys(after)) {
      diffLeaves(void 0, false, childOf(after, key), true, [...path, key], out);
    }
    return;
  }
  if (isContainer(before) && isContainer(after) && Array.isArray(before) === Array.isArray(after)) {
    const keys = /* @__PURE__ */ new Set([...Object.keys(before), ...Object.keys(after)]);
    for (const key of keys) {
      diffLeaves(
        childOf(before, key),
        hasChild(before, key),
        childOf(after, key),
        hasChild(after, key),
        [...path, key],
        out
      );
    }
    return;
  }
  out.changed.push(path);
}
var isAncestor = (ancestor, path) => ancestor.every((segment, index) => path[index] === segment);
function recordLiveColorLeaves(leaves, value, patch) {
  const diff = { changed: [], created: [] };
  for (const [key, next2] of Object.entries(patch)) {
    diffLeaves(childOf(value, key), hasChild(value, key), next2, true, [key], diff);
  }
  for (const path of diff.created) {
    const id = `created:${JSON.stringify(path)}`;
    if (!leaves.has(id)) {
      leaves.set(id, { path, present: false, value: void 0, created: true });
    }
  }
  for (const path of diff.changed) {
    const covered = [...leaves.values()].some(
      (leaf) => !leaf.created && isAncestor(leaf.path, path)
    );
    if (covered) {
      continue;
    }
    let holder = value;
    for (const segment of path.slice(0, -1)) {
      holder = childOf(holder, segment);
    }
    const last = path[path.length - 1];
    leaves.set(JSON.stringify(path), {
      path,
      present: hasChild(holder, last),
      value: childOf(holder, last)
    });
  }
}
function writeLeaf(container, path, leaf) {
  const [head, ...rest] = path;
  const copy = Array.isArray(container) ? [...container] : { ...isContainer(container) ? container : {} };
  const record = copy;
  if (rest.length > 0) {
    record[head] = writeLeaf(record[head], rest, leaf);
  } else if (leaf.present) {
    record[head] = leaf.value;
  } else if (Array.isArray(copy)) {
    record[head] = void 0;
  } else {
    delete record[head];
  }
  return copy;
}
function isEmptyContainer(value) {
  return isContainer(value) && Object.keys(value).length === 0;
}
function liveColorRevertPatch(value, leaves) {
  const patch = {};
  const entry = (head) => Object.hasOwn(patch, head) ? patch[head] : childOf(value, head);
  const all = [...leaves];
  for (const leaf of all.filter((candidate) => !candidate.created)) {
    const [head, ...rest] = leaf.path;
    if (head === void 0) {
      continue;
    }
    patch[head] = rest.length === 0 ? leaf.present ? leaf.value : void 0 : writeLeaf(entry(head), rest, leaf);
  }
  const created = all.filter((candidate) => candidate.created).sort((left, right) => right.path.length - left.path.length);
  for (const leaf of created) {
    const [head, ...rest] = leaf.path;
    if (head === void 0) {
      continue;
    }
    let held = entry(head);
    for (const segment of rest) {
      held = childOf(held, segment);
    }
    if (isEmptyContainer(held)) {
      patch[head] = rest.length === 0 ? void 0 : writeLeaf(entry(head), rest, leaf);
    }
  }
  return patch;
}

// src/form/color-input/live-color-input.ts
function normalizeColor(color) {
  return color.trim().toLowerCase();
}
function createLiveColorInput(options) {
  let drag;
  const carriedOn = (source) => drag && drag.key === source.key && (source.value === drag.last || drag.colors.has(normalizeColor(source.color))) ? drag : void 0;
  const leave = (source) => {
    const stale = drag;
    drag = void 0;
    if (!stale || source && stale.key === source.key) {
      return false;
    }
    const now = stale.leaves.size > 0 ? options.lookup(stale.key) : void 0;
    if (now !== void 0) {
      options.preview(liveColorRevertPatch(now, stale.leaves.values()), stale.key);
    }
    return true;
  };
  const settle = (hex, picked) => {
    const source = options.read();
    const current = source ? carriedOn(source) : void 0;
    if (!current && (leave(source) || !picked)) {
      return;
    }
    if (!source) {
      return;
    }
    drag = void 0;
    let base = source.value;
    if (current && current.leaves.size > 0) {
      const revert = liveColorRevertPatch(source.value, current.leaves.values());
      options.preview(revert, current.key);
      base = { ...source.value, ...revert };
    }
    const start = current ? current.start : source.color;
    const moved = normalizeColor(hex) !== normalizeColor(start);
    if (moved || picked) {
      options.remember(hex);
    }
    const patch = moved ? options.patch(base, hex) : void 0;
    if (patch) {
      options.commit(patch, source.key, hex);
    }
  };
  return {
    input(hex) {
      const source = options.read();
      let current = source ? carriedOn(source) : void 0;
      if (!current) {
        leave(source);
      }
      if (!source) {
        return;
      }
      current ??= {
        key: source.key,
        start: source.color,
        colors: /* @__PURE__ */ new Set([normalizeColor(source.color)]),
        leaves: /* @__PURE__ */ new Map(),
        last: source.value
      };
      drag = current;
      current.last = source.value;
      current.colors.add(normalizeColor(hex));
      const patch = options.patch(source.value, hex);
      if (patch) {
        recordLiveColorLeaves(current.leaves, source.value, patch);
        options.preview(patch, current.key);
      }
    },
    change: (hex) => settle(hex, true),
    blur(hex) {
      if (drag) {
        settle(hex, false);
      }
    }
  };
}
function handleLiveColorEvent(control2, event) {
  const target = event.target;
  const hex = typeof target?.value === "string" ? target.value.trim() : "";
  if (!hex) {
    return;
  }
  if (event.type === "input") {
    control2.input(hex);
  } else if (event.type === "change") {
    control2.change(hex);
  } else if (event.type === "blur") {
    control2.blur(hex);
  }
}

// src/fonts/availability.ts
function browserFontSource() {
  return typeof document === "undefined" ? void 0 : document.fonts;
}
function isFontFamilyAvailable(family, source = browserFontSource()) {
  if (!source) {
    return false;
  }
  try {
    const escaped = family.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
    return source.check(`12px "${escaped}"`);
  } catch {
    return false;
  }
}
async function scanAvailableFontFamilies(families, source = browserFontSource()) {
  if (!source) {
    return /* @__PURE__ */ new Set();
  }
  try {
    await source.ready;
    return new Set(families.filter((family) => isFontFamilyAvailable(family, source)));
  } catch {
    return /* @__PURE__ */ new Set();
  }
}

// raw-css:src/notices/toasts.css?raw
var toasts_default = ":host {\n	box-sizing: border-box;\n	display: flex;\n	flex-direction: column;\n	overflow-y: auto;\n	max-height: 70%;\n	pointer-events: none;\n}\n:host([hidden]) {\n	display: none !important;\n}\n[hidden] {\n	display: none !important;\n}\nsvg {\n	flex: none;\n	width: var(--office-icon-size);\n	height: var(--office-icon-size);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.header,\n.toast,\n.overflow {\n	pointer-events: auto;\n}\n.header {\n	display: flex;\n	align-items: center;\n	justify-content: space-between;\n	padding: 0 var(--office-space-1);\n	color: var(--office-muted-foreground);\n	font: 600 var(--office-font-size-xs)/1.4 var(--office-font);\n}\n.toast {\n	box-sizing: border-box;\n	display: flex;\n	flex-wrap: wrap;\n	align-items: flex-start;\n	gap: var(--office-space-2);\n	padding: var(--office-space-2) var(--office-space-2-5);\n	margin-top: var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-popover);\n	color: var(--office-foreground);\n	box-shadow: var(--office-shadow-lg);\n	font: var(--office-font-size-sm)/1.4 var(--office-font);\n}\n.toast svg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	margin-top: var(--office-space-px);\n}\n.toast[data-severity='warning'] svg {\n	color: var(--office-warning);\n}\n.toast[data-severity='info'] svg {\n	color: var(--office-info);\n}\n.message {\n	flex: 1;\n	min-width: 0;\n	margin: 0;\n	overflow-wrap: anywhere;\n}\n/* Under the message, on its own row. */\ndetails {\n	flex-basis: 100%;\n	min-width: 0;\n	margin: 0 0 0 calc(var(--office-icon-size-md) + var(--office-space-2));\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\nsummary {\n	cursor: pointer;\n	color: var(--office-foreground);\n}\nsummary:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\ndetails ul {\n	max-height: 12em;\n	overflow-y: auto;\n	margin: var(--office-space-1) 0 0;\n	padding-inline-start: var(--office-space-4);\n}\n.overflow {\n	margin: var(--office-space-2) 0 0;\n	text-align: center;\n	color: var(--office-muted-foreground);\n	font: var(--office-font-size-xs) var(--office-font);\n}\nbutton {\n	box-sizing: border-box;\n	flex: none;\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	min-width: var(--office-control-height);\n	min-height: var(--office-control-height);\n	padding: var(--office-space-0) var(--office-space-1);\n	border: 0;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: var(--office-muted-foreground);\n	font: inherit;\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton:hover {\n	background: var(--office-surface);\n	color: var(--office-foreground);\n}\n.dismiss-all {\n	font-weight: 500;\n	text-decoration: underline;\n	text-underline-offset: var(--office-space-0);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\n@media (pointer: coarse) {\n	button {\n		min-width: var(--office-target-size-touch);\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.toast {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	.toast svg,\n	button {\n		color: ButtonText;\n	}\n	button:hover {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n	button:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/notices/toasts.ts
var OFFICE_TOAST_VISIBLE_LIMIT = 5;
var OfficeUiToasts = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-toasts-request";
  static testIdPrefix = "office-toast";
  static styles = chunkYKQC6SDC_cjs.controlStyles(toasts_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { toasts: [] };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value;
    this.requestUpdate("state");
  }
  willUpdate(_changed) {
    const { testIdPrefix } = this.constructor;
    this.setAttribute("data-testid", `${testIdPrefix}s`);
    this.toggleAttribute("hidden", this.model.toasts.length === 0);
  }
  render() {
    const { requestEvent, testIdPrefix: p } = this.constructor;
    const s = this.model;
    const visible = s.toasts.slice(0, OFFICE_TOAST_VISIBLE_LIMIT);
    const hiddenCount = (s.overflowCount ?? 0) + s.toasts.length - visible.length;
    const labels = s.labels ?? {};
    return lit.html`
			<div>
				<div class="header">
					<span>${labels.title ?? "Compatibility"}</span>
					<button
						type="button"
						class="dismiss-all"
						data-testid="${p}s-dismiss-all"
						@click=${() => this.fire(requestEvent, { id: "dismissAll" })}
						>${labels.dismissAll ?? "Dismiss all"}</button
					>
				</div>
				${visible.map(
      (toast) => lit.html`<div
							class="toast"
							role="status"
							data-testid=${p}
							data-code=${ifDefined_js.ifDefined(toast.code)}
							data-severity=${toast.severity}
						>
							${chunkYKQC6SDC_cjs.glyph(toast.severity === "warning" ? "warning" : "info", "icon")}
							<p class="message">${toast.message}</p>
							<button
								type="button"
								data-testid="${p}-dismiss"
								aria-label=${labels.dismiss ?? "Dismiss"}
								@click=${() => this.fire(requestEvent, { id: "dismiss", toastId: toast.id })}
								>${chunkYKQC6SDC_cjs.glyph("close", "icon")}</button
							>
							${toast.details?.length ? lit.html`<details data-testid="${p}-details">
											<summary>${labels.details ?? "Details"}</summary>
											<ul>
												${toast.details.map((line) => lit.html`<li>${line}</li>`)}
											</ul>
										</details>` : ""}
						</div>`
    )}
				${hiddenCount > 0 ? lit.html`<p class="overflow">+${hiddenCount}</p>` : ""}
			</div>
		`;
  }
};
var defineToasts = chunkTZF262D7_cjs.definer("office-ui-toasts", () => OfficeUiToasts);

// raw-css:src/notices/paste-options.css?raw
var paste_options_default = ":host {\n	position: fixed;\n	z-index: 1100;\n	display: block;\n}\n:host([hidden]) {\n	display: none !important;\n}\n.toolbar {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-0);\n	padding: var(--office-space-1);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-popover);\n	box-shadow: var(--office-shadow-lg);\n	font: var(--office-font-size-xs)/1.2 var(--office-font);\n}\nbutton {\n	box-sizing: border-box;\n	min-height: var(--office-control-height);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: 0;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: var(--office-foreground);\n	font: inherit;\n	white-space: nowrap;\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton:hover {\n	background: var(--office-surface);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\n@media (pointer: coarse) {\n	button {\n		min-height: var(--office-target-size-touch);\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.toolbar {\n		border-color: CanvasText;\n		background: Canvas;\n	}\n	button {\n		color: ButtonText;\n	}\n	button:hover {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n	button:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/notices/paste-options.ts
var OfficeUiPasteOptions = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-paste-options-request";
  static dismissEvent = "office-paste-options-dismiss";
  static testIdPrefix = "office-paste-options";
  static styles = chunkYKQC6SDC_cjs.controlStyles(paste_options_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { left: 0, top: 0, options: [] };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value;
    this.requestUpdate("state");
  }
  disarm;
  dismiss() {
    this.fire(this.constructor.dismissEvent, void 0);
  }
  connectedCallback() {
    super.connectedCallback();
    const view = this.ownerDocument.defaultView;
    if (!view) return;
    const dismiss = (event) => {
      const toolbar2 = this.renderRoot.querySelector(".toolbar");
      if (toolbar2 && event.composedPath().includes(toolbar2) && (!(event instanceof KeyboardEvent) || event.key !== "Escape"))
        return;
      this.dismiss();
    };
    const timer = view.setTimeout(() => {
      view.addEventListener("pointerdown", dismiss, true);
      view.addEventListener("keydown", dismiss, true);
    }, 0);
    this.disarm = () => {
      view.clearTimeout(timer);
      view.removeEventListener("pointerdown", dismiss, true);
      view.removeEventListener("keydown", dismiss, true);
    };
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.disarm?.();
    this.disarm = void 0;
  }
  choose(option) {
    this.fire(this.constructor.requestEvent, {
      format: option.id
    });
    this.dismiss();
  }
  willUpdate() {
    const { left, top } = this.model;
    this.hostWrite(() => {
      this.style.left = `calc(${left}px + ${chunk3CBZLIWH_cjs.tok("--office-space-1")})`;
      this.style.top = `calc(${top}px + ${chunk3CBZLIWH_cjs.tok("--office-space-1")})`;
    });
  }
  render() {
    return lit.html`
			<div
				class="toolbar"
				role="toolbar"
				tabindex="-1"
				aria-label=${this.model.label ?? "Paste Options"}
				@mousedown=${(event) => event.stopPropagation()}
			>
				${repeat_js.repeat(
      this.model.options,
      (option) => option.id,
      (option) => lit.html`<button
							type="button"
							data-format=${option.id}
							title=${option.label}
							@click=${() => this.choose(option)}
							>${option.label}</button
						>`
    )}
			</div>
		`;
  }
};
var definePasteOptions = chunkTZF262D7_cjs.definer("office-ui-paste-options", () => OfficeUiPasteOptions);

// raw-css:src/notices/read-only-banner.css?raw
var read_only_banner_default = ":host {\n	display: block;\n	flex: none;\n}\n:host([hidden]) {\n	display: none !important;\n}\n[hidden] {\n	display: none !important;\n}\nsvg {\n	flex: none;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n	color: var(--office-notice-accent);\n}\n.banner {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-3);\n	padding: var(--office-space-1-5) var(--office-space-4);\n	border-bottom: var(--office-border-width) solid var(--office-notice-border);\n	background: var(--office-notice-background);\n	color: var(--office-notice-foreground);\n	font: var(--office-font-size-sm)/1.4 var(--office-font);\n}\n.text {\n	flex: 1 1 auto;\n	min-width: 0;\n	margin: 0;\n}\n.form {\n	display: flex;\n	flex: none;\n	align-items: center;\n	gap: var(--office-space-2);\n}\n.sr-only {\n	position: absolute;\n	width: var(--office-space-px);\n	height: var(--office-space-px);\n	margin: calc(-1 * var(--office-space-px));\n	padding: 0;\n	overflow: hidden;\n	clip: rect(0, 0, 0, 0);\n	white-space: nowrap;\n	border: 0;\n}\nbutton,\ninput {\n	font: inherit;\n}\nbutton {\n	box-sizing: border-box;\n	flex: none;\n	min-height: var(--office-control-height);\n	padding: var(--office-space-1) var(--office-space-3);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font-weight: 500;\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton.primary {\n	border-color: color-mix(in srgb, var(--office-notice-accent) 50%, transparent);\n}\nbutton:hover {\n	background: color-mix(in srgb, var(--office-notice-accent) 15%, transparent);\n}\nbutton:disabled {\n	opacity: 0.6;\n	cursor: not-allowed;\n}\nbutton:focus-visible,\ninput:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\ninput {\n	box-sizing: border-box;\n	min-height: var(--office-control-height);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid\n		color-mix(in srgb, var(--office-notice-accent) 40%, transparent);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n}\n.error {\n	flex: none;\n	color: var(--office-danger);\n}\n@media (pointer: coarse) {\n	button,\n	input {\n		min-height: var(--office-target-size-touch);\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.banner {\n		border-bottom-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	svg,\n	.error {\n		color: CanvasText;\n	}\n	button,\n	input {\n		border-color: ButtonText;\n		color: ButtonText;\n		background: ButtonFace;\n	}\n	button:focus-visible,\n	input:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/notices/read-only-banner.ts
var OfficeUiReadOnlyBanner = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-read-only-request";
  static testIdPrefix = "office-readonly";
  static styles = chunkYKQC6SDC_cjs.controlStyles(read_only_banner_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { kind: null, message: "" };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value;
    this.requestUpdate("state");
  }
  promptWasOpen = false;
  send(intent) {
    this.fire(this.constructor.requestEvent, intent);
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  onSubmit(event) {
    event.preventDefault();
    this.send({ id: "submitPassword", password: this.input?.value ?? "" });
  }
  willUpdate() {
    const { testIdPrefix } = this.constructor;
    this.setAttribute("data-testid", `${testIdPrefix}-banner`);
    if (this.model.kind) this.setAttribute("data-kind", this.model.kind);
    else this.removeAttribute("data-kind");
  }
  /** The password field takes focus when the prompt opens and is cleared when it closes. */
  updated(_changed) {
    const open = this.model.passwordPromptOpen === true;
    if (open && !this.promptWasOpen) this.input?.focus();
    else if (!open && this.promptWasOpen && this.input) this.input.value = "";
    this.promptWasOpen = open;
  }
  render() {
    const { testIdPrefix: p } = this.constructor;
    const s = this.model;
    const l = s.labels ?? {};
    const open = s.passwordPromptOpen === true;
    const failed = s.passwordError ?? null;
    return lit.html`
			<div class="banner" role="status" part="banner">
				${chunkYKQC6SDC_cjs.glyph("lock", "icon")}
				<p class="text"
					><strong>${l.title ?? "Read-only recommended"}</strong>: <span>${s.message}</span></p
				>
				<button
					type="button"
					class="primary"
					data-testid="${p}-edit-anyway"
					?hidden=${open}
					@click=${() => this.send({ id: "editAnyway" })}
					>${l.editAnyway ?? "Edit anyway"}</button
				>
				<button
					type="button"
					data-testid="${p}-dismiss"
					?hidden=${open}
					@click=${() => this.send({ id: "dismiss" })}
					>${l.dismiss ?? "Dismiss"}</button
				>
				<form
					class="form"
					data-testid="${p}-password-form"
					?hidden=${!open}
					@submit=${this.onSubmit}
				>
					<label class="sr-only" for="password">${l.passwordLabel ?? "Password"}</label>
					<input
						id="password"
						type="password"
						autocomplete="off"
						data-testid="${p}-password-input"
						placeholder=${l.passwordPlaceholder ?? "Password"}
						aria-invalid=${String(failed !== null)}
						aria-describedby=${ifDefined_js.ifDefined(failed ? "error" : void 0)}
						?disabled=${s.checkingPassword === true}
					/>
					<button
						type="submit"
						class="primary"
						data-testid="${p}-unlock"
						?disabled=${s.checkingPassword === true}
						>${l.unlock ?? "Unlock"}</button
					>
					<button
						type="button"
						data-testid="${p}-password-cancel"
						@click=${() => this.send({ id: "cancelPassword" })}
						>${l.cancel ?? "Cancel"}</button
					>
					<span
						class="error"
						id="error"
						role="alert"
						data-testid="${p}-password-error"
						?hidden=${failed === null}
						>${failed ?? ""}</span
					>
				</form>
			</div>
		`;
  }
};
var defineReadOnlyBanner = chunkTZF262D7_cjs.definer(
  "office-ui-read-only-banner",
  () => OfficeUiReadOnlyBanner
);

// raw-css:src/notices/message-bar.css?raw
var message_bar_default = ":host {\n	display: block;\n	flex: none;\n}\n:host([hidden]) {\n	display: none !important;\n}\nsvg {\n	flex: none;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.icon {\n	color: var(--office-notice-accent);\n}\n.bar {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-3);\n	padding: var(--office-space-1-5) var(--office-space-4);\n	border-bottom: var(--office-border-width) solid var(--office-notice-border);\n	background: var(--office-notice-background);\n	color: var(--office-notice-foreground);\n	font: var(--office-font-size-sm)/1.4 var(--office-font);\n}\n:host([data-kind='risk']) .bar {\n	border-bottom-color: color-mix(in srgb, var(--office-danger) 40%, transparent);\n	background: color-mix(in srgb, var(--office-danger) 12%, var(--office-background));\n	color: var(--office-foreground);\n}\n:host([data-kind='risk']) .icon {\n	color: var(--office-danger);\n}\n.text {\n	flex: 1 1 auto;\n	min-width: 0;\n	margin: 0;\n	display: flex;\n	flex-wrap: wrap;\n	column-gap: var(--office-space-3);\n}\nbutton {\n	box-sizing: border-box;\n	flex: none;\n	min-height: var(--office-control-height);\n	padding: var(--office-space-1) var(--office-space-3);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	font-weight: 500;\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton.action {\n	border-color: color-mix(in srgb, var(--office-notice-accent) 50%, transparent);\n	background: var(--office-background);\n	color: var(--office-foreground);\n}\nbutton.close {\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	padding: var(--office-space-1);\n	min-width: var(--office-control-height);\n}\nbutton:hover {\n	background: color-mix(in srgb, var(--office-notice-accent) 15%, transparent);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\n/* A phone: the message and the close button on the first row, the actions on a row of their own. */\n@media (max-width: 36rem) {\n	.bar {\n		flex-wrap: wrap;\n		row-gap: var(--office-space-2);\n	}\n	.text {\n		flex: 1 1\n			calc(\n				100% - var(--office-icon-size-md) - var(--office-target-size-touch) - 2 *\n					var(--office-space-3)\n			);\n	}\n	button.close {\n		order: 1;\n	}\n	::slotted(*),\n	button.action {\n		order: 2;\n	}\n}\n@media (pointer: coarse) {\n	button {\n		min-height: var(--office-target-size-touch);\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.bar {\n		border-bottom-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	.icon {\n		color: CanvasText;\n	}\n	button {\n		border-color: ButtonText;\n		color: ButtonText;\n		background: ButtonFace;\n	}\n	button:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/notices/message-bar.ts
var OfficeUiMessageBar = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-message-bar-request";
  static testIdPrefix = "office-message-bar";
  static styles = chunkYKQC6SDC_cjs.controlStyles(message_bar_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it.
  model = { kind: "info", title: "", message: "" };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value;
    this.requestUpdate("state");
  }
  send(intent) {
    this.fire(this.constructor.requestEvent, intent);
  }
  willUpdate() {
    const { testIdPrefix } = this.constructor;
    this.setAttribute("data-testid", `${testIdPrefix}-bar`);
    this.setAttribute("data-kind", this.model.kind);
  }
  render() {
    const { testIdPrefix: p } = this.constructor;
    const s = this.model;
    return lit.html`
			<div class="bar" role="status" part="bar">
				${chunkYKQC6SDC_cjs.glyph(s.kind === "info" ? "help" : "shield", "icon")}
				<p class="text"
					>${s.title ? lit.html`<strong>${s.title}</strong>` : ""}<span>${s.message}</span></p
				><slot></slot>
				${s.actionLabel ? lit.html`<button
								type="button"
								class="action"
								data-testid="${p}-action"
								@click=${() => this.send({ id: "action" })}
								>${s.actionLabel}</button
							>` : ""}
				<button
					type="button"
					class="close"
					data-testid="${p}-close"
					aria-label=${s.closeLabel ?? "Close"}
					title=${s.closeLabel ?? "Close"}
					@click=${() => this.send({ id: "close" })}
					>${chunkYKQC6SDC_cjs.glyph("close", "close-icon")}</button
				>
			</div>
		`;
  }
};
var defineMessageBar = chunkTZF262D7_cjs.definer("office-ui-message-bar", () => OfficeUiMessageBar);

// raw-css:src/form/radio.css?raw
var radio_default = "/* Tokens: --office-checkbox-size, --office-radio-dot-size and their -touch variants. */\n:host {\n	display: inline-grid;\n	box-sizing: border-box;\n	width: var(--office-checkbox-size);\n	height: var(--office-checkbox-size);\n	flex: none;\n	place-items: center;\n	border: var(--office-border-width) solid var(--office-checkbox-border);\n	border-radius: 50%;\n	background: var(--office-checkbox-background);\n	cursor: pointer;\n	vertical-align: middle;\n}\n:host([checked]) {\n	border-color: var(--office-checkbox-accent);\n}\n:host(:focus-visible) {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n:host([disabled]) {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\n.dot {\n	display: none;\n	width: var(--office-radio-dot-size);\n	height: var(--office-radio-dot-size);\n	border-radius: 50%;\n	background: var(--office-checkbox-accent);\n}\n:host([checked]) .dot {\n	display: block;\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	:host {\n		width: var(--office-checkbox-size-touch);\n		height: var(--office-checkbox-size-touch);\n	}\n	.dot {\n		width: var(--office-radio-dot-size-touch);\n		height: var(--office-radio-dot-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	:host {\n		border-color: CanvasText;\n		background: Canvas;\n		forced-color-adjust: auto;\n	}\n	:host([checked]) {\n		border-color: Highlight;\n	}\n	.dot {\n		background: Highlight;\n	}\n	:host([disabled]) {\n		border-color: GrayText;\n	}\n	:host([disabled]) .dot {\n		background: GrayText;\n	}\n	:host(:focus-visible) {\n		outline-color: Highlight;\n	}\n}\n";

// src/form/radio.ts
function groupOf(radio, scope) {
  const name = radio.name;
  if (!name || !scope) return [radio];
  return [...scope.querySelectorAll(radio.localName)].filter(
    (other) => other.name === name && other.form === radio.form
  );
}
function labelText(label, self) {
  let text2 = "";
  for (const node of label.childNodes) {
    if (node === self) continue;
    if (node.nodeType === 3) text2 += node.textContent ?? "";
    else if (node instanceof Element && !node.localName.includes("-") && !/^(select|input|textarea)$/u.test(node.localName))
      text2 += labelText(node, self);
  }
  return text2;
}
function refreshTabStops(group) {
  const enabled = group.filter((item) => !chunkTZF262D7_cjs.present(item.disabled));
  const stop = enabled.find((item) => chunkTZF262D7_cjs.present(item.checked)) ?? enabled[0];
  for (const item of group) item.tabIndex = item === stop ? 0 : -1;
}
var OfficeUiRadio = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static formAssociated = true;
  static styles = chunkYKQC6SDC_cjs.controlStyles(radio_default);
  static properties = {
    checked: chunkYKQC6SDC_cjs.flag,
    disabled: chunkYKQC6SDC_cjs.flag,
    value: chunkYKQC6SDC_cjs.valueOn,
    name: { type: String, reflect: true }
  };
  internals;
  defaultChecked = false;
  scope = null;
  autoNamed = false;
  constructor() {
    super();
    this.checked = false;
    this.disabled = false;
    this.value = "on";
    this.name = "";
    try {
      this.internals = this.attachInternals();
    } catch {
      this.internals = void 0;
    }
    this.addEventListener("click", (event) => {
      if (chunkTZF262D7_cjs.present(this.disabled)) event.preventDefault();
      else this.select(true);
    });
    this.addEventListener("keydown", (event) => this.onKey(event));
    this.addEventListener("focus", () => this.syncName());
  }
  get form() {
    return this.internals?.form ?? null;
  }
  connectedCallback() {
    this.defaultChecked = chunkTZF262D7_cjs.present(this.checked);
    const root = this.getRootNode();
    this.scope = root instanceof Document || root instanceof ShadowRoot ? root : null;
    super.connectedCallback();
    this.syncName();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    if (this.scope)
      refreshTabStops(groupOf(this, this.scope).filter((item) => item !== this));
  }
  formResetCallback() {
    this.checked = this.defaultChecked;
  }
  formDisabledCallback(disabled) {
    this.disabled = disabled;
  }
  /** Check this radio and, for user intent, announce it. No-op when already checked. */
  select(emit2) {
    if (chunkTZF262D7_cjs.present(this.checked)) return;
    this.checked = true;
    if (emit2) {
      this.dispatchEvent(new Event("input", { bubbles: true, composed: true }));
      this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
    }
  }
  /**
   * A custom element is not named by a wrapping `<label>` in every browser's accessibility
   * tree, so mirror the label text into `aria-label` unless the host named it.
   */
  syncName() {
    if (this.hasAttribute("aria-labelledby")) return;
    if (this.hasAttribute("aria-label") && !this.autoNamed) return;
    const label = this.closest("label") ?? this.internals?.labels?.[0];
    const text2 = label ? labelText(label, this).replace(/\s+/gu, " ").trim() : "";
    if (text2) {
      this.autoNamed = true;
      this.setAttribute("aria-label", text2);
    }
  }
  peers() {
    return groupOf(this, this.scope ?? this.getRootNode());
  }
  onKey(event) {
    if (chunkTZF262D7_cjs.present(this.disabled) || event.ctrlKey || event.metaKey || event.altKey) return;
    if (event.key === " ") {
      event.preventDefault();
      this.select(true);
      return;
    }
    const list2 = this.peers().filter((item) => !chunkTZF262D7_cjs.present(item.disabled));
    const index = list2.indexOf(this);
    const last = list2.length - 1;
    const next2 = event.key === "ArrowRight" || event.key === "ArrowDown" ? (index + 1) % list2.length : event.key === "ArrowLeft" || event.key === "ArrowUp" ? (index + last) % list2.length : event.key === "Home" ? 0 : event.key === "End" ? last : -1;
    if (next2 < 0 || index < 0) return;
    event.preventDefault();
    event.stopPropagation();
    const target = list2[next2];
    target.select(true);
    target.focus();
  }
  /** The host carries the semantics: role, state, form value and the group's tab stop. */
  willUpdate() {
    const checked = chunkTZF262D7_cjs.present(this.checked);
    const disabled = chunkTZF262D7_cjs.present(this.disabled);
    this.setAttribute("role", "radio");
    this.setAttribute("aria-checked", String(checked));
    this.setAttribute("aria-disabled", String(disabled));
    this.internals?.setFormValue?.(checked && !disabled ? this.value : null);
    if (this.isConnected) {
      this.scope = this.getRootNode();
      if (checked) {
        for (const peer of this.peers())
          if (peer !== this && chunkTZF262D7_cjs.present(peer.checked)) peer.checked = false;
      }
      refreshTabStops(this.peers());
    } else this.setAttribute("tabindex", disabled ? "-1" : "0");
  }
  render() {
    return lit.html`<span class="dot"></span>`;
  }
};
var defineRadio = chunkTZF262D7_cjs.definer("office-ui-radio", () => OfficeUiRadio);

// raw-css:src/ribbon/ribbon-toggle.css?raw
var ribbon_toggle_default = ":host {\n	display: block;\n}\nlabel {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	min-height: var(--office-ribbon-row-height);\n	padding: 0 var(--office-space-1);\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	white-space: nowrap;\n	cursor: pointer;\n}\n:host([disabled]) label {\n	color: var(--office-muted-foreground);\n	cursor: not-allowed;\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	label {\n		min-height: var(--office-target-size-touch);\n		font-size: var(--office-font-size-sm);\n	}\n}\n";

// src/ribbon/ribbon-toggle.ts
var OfficeUiRibbonToggle = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-toggle";
  static idAttribute = "command";
  static detailKey = "command";
  /** The checkbox drawn inside; a product subclass may use its own aliased tag. */
  static checkboxTag = "office-ui-checkbox";
  static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_toggle_default);
  static properties = {
    label: { type: String },
    checked: chunkYKQC6SDC_cjs.flag,
    disabled: chunkYKQC6SDC_cjs.flag
  };
  /** `title` is a native attribute, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "title", "aria-description"];
  }
  constructor() {
    super();
    this.label = "";
    this.checked = false;
    this.disabled = false;
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value);
    if (name === "title" || name === "aria-description") this.requestUpdate();
  }
  /** Clicking the label text presses the checkbox, which is the only control that toggles. */
  onLabelClick(event) {
    event.preventDefault();
    const checkbox = this.renderRoot.querySelector('[part="checkbox"]');
    if (event.target !== checkbox) checkbox?.click();
  }
  onChange(event) {
    event.stopPropagation();
    const checkbox = event.target;
    const checked = checkbox.checked;
    checkbox.checked = chunkTZF262D7_cjs.present(this.checked);
    const { requestEvent, idAttribute, detailKey } = this.constructor;
    const id = this.getAttribute(idAttribute);
    if (!chunkTZF262D7_cjs.present(this.disabled) && id) this.fire(requestEvent, { [detailKey]: id, checked });
  }
  render() {
    const checkboxTag = this.constructor.checkboxTag;
    const tag = staticHtml_js.unsafeStatic(checkboxTag);
    return staticHtml_js.html`
			<label @click=${this.onLabelClick}>
				<${tag}
					part="checkbox"
					aria-label=${this.label}
					aria-description=${this.getAttribute("aria-description") ?? lit.nothing}
					title=${this.getAttribute("title") ?? this.label}
					?checked=${chunkTZF262D7_cjs.present(this.checked)}
					?disabled=${chunkTZF262D7_cjs.present(this.disabled)}
					@input=${(event) => event.stopPropagation()}
					@change=${this.onChange}
				></${tag}
				>${this.label}</label
			>
		`;
  }
};
var defineRibbonToggle = chunkTZF262D7_cjs.definer("office-ui-ribbon-toggle", () => OfficeUiRibbonToggle, [
  chunkANJCNHMY_cjs.defineCheckbox
]);

// raw-css:src/form/search-field.css?raw
var search_field_default = "/* Tokens: --office-field-*. */\n:host {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	box-sizing: border-box;\n	width: 100%;\n	height: var(--office-field-height-lg);\n	padding: 0 var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-field-radius);\n	background: var(--office-field-background);\n	color: var(--office-field-placeholder);\n	font: inherit;\n}\n:host(:focus-within) {\n	border-color: var(--office-field-border-focus);\n	/* A recoloured hairline border is not an indicator: against the border it replaces it stays\n	   under 3:1 (WCAG 1.4.11). The box takes the shared ring, inset so it keeps its footprint. */\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n:host([variant='titlebar']) {\n	height: var(--office-field-height);\n	gap: var(--office-space-1-5);\n	padding-inline: var(--office-space-3-5);\n	border-color: var(--office-field-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-background);\n}\n:host([variant='titlebar']:focus-within) {\n	border-color: var(--office-field-border-focus);\n	color: var(--office-foreground);\n}\n:host([disabled]) {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\nsvg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	flex: none;\n}\n:host([variant='titlebar']) svg {\n	width: var(--office-icon-size);\n	height: var(--office-icon-size);\n}\ninput {\n	min-width: 0;\n	width: 100%;\n	height: 100%;\n	flex: 1;\n	padding: 0;\n	border: 0;\n	outline: 0;\n	background: transparent;\n	color: var(--office-field-foreground);\n	font: inherit;\n	font-size: var(--office-font-size);\n}\n:host([variant='titlebar']) input {\n	font-size: var(--office-font-size-xs);\n	color: var(--office-foreground);\n}\ninput::placeholder {\n	color: var(--office-field-placeholder);\n	opacity: 0.8;\n}\ninput::-webkit-search-cancel-button {\n	display: none;\n}\n\n@media (forced-colors: active) {\n	:host {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	:host(:focus-within) {\n		outline: var(--office-focus-width) solid Highlight;\n		outline-offset: var(--office-focus-offset);\n	}\n	input {\n		color: CanvasText;\n	}\n}\n";

// src/form/search-field.ts
var OfficeUiSearch = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static shadowRootOptions = { ...lit.LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = chunkYKQC6SDC_cjs.controlStyles(search_field_default);
  static properties = {
    value: { type: String },
    placeholder: { type: String, reflect: true },
    disabled: chunkYKQC6SDC_cjs.flag,
    variant: { type: String, reflect: true }
  };
  /** `aria-label` names the inner input, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "aria-label"];
  }
  constructor() {
    super();
    this.value = "";
    this.placeholder = null;
    this.disabled = false;
    this.variant = "";
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value);
    if (name === "aria-label") this.requestUpdate();
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  focus(options) {
    this.input?.focus(options);
  }
  select() {
    this.input?.select();
  }
  onInput(event) {
    event.stopPropagation();
    this.value = event.target.value;
    this.dispatchEvent(new Event("input", { bubbles: true, composed: true }));
  }
  onChange(event) {
    event.stopPropagation();
    this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
  }
  render() {
    return lit.html`
			<svg
				part="icon"
				viewBox="0 0 24 24"
				fill="none"
				stroke="currentColor"
				stroke-width="2"
				stroke-linecap="round"
				aria-hidden="true"
			>
				<circle cx="11" cy="11" r="8"></circle>
				<path d="m21 21-4.35-4.35"></path>
			</svg>
			<input
				part="input"
				type="search"
				placeholder=${this.placeholder ?? ""}
				aria-label=${this.getAttribute("aria-label") ?? this.placeholder ?? ""}
				.value=${this.value}
				?disabled=${chunkTZF262D7_cjs.present(this.disabled)}
				@input=${this.onInput}
				@change=${this.onChange}
			/>
		`;
  }
};
var defineSearchField = chunkTZF262D7_cjs.definer("office-ui-search", () => OfficeUiSearch);

// raw-css:src/files/cloud-files.css?raw
var cloud_files_default = "/* Tokens: --office-* (backstage look). */\n:host {\n	display: block;\n	min-width: 0;\n	color: var(--office-foreground);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size-md);\n}\nh2 {\n	margin: 0 0 var(--office-space-3);\n	font-size: var(--office-font-size-xl);\n	font-weight: var(--office-font-weight-medium);\n}\np {\n	margin: 0 0 var(--office-space-3);\n	color: var(--office-muted-foreground);\n}\nbutton {\n	min-height: var(--office-control-height-lg);\n	padding: 0 var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n}\nbutton:hover:enabled {\n	background: var(--office-surface);\n}\nbutton.primary {\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\nbutton.primary:hover:enabled {\n	background: var(--office-accent-hover);\n}\nbutton:disabled {\n	opacity: 0.55;\n	cursor: default;\n}\nbutton:focus-visible,\n[role='option']:focus-visible,\ninput:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.signin {\n	max-width: 36em;\n	padding: var(--office-space-6) 0;\n}\n.bar {\n	display: flex;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: var(--office-space-2);\n	margin-bottom: var(--office-space-3);\n}\n.bar .grow {\n	flex: 1;\n	min-width: 0;\n}\n.account {\n	color: var(--office-muted-foreground);\n}\n.tabs {\n	display: flex;\n	flex-wrap: wrap;\n	gap: var(--office-space-1);\n}\n.tabs button {\n	border-color: transparent;\n	background: transparent;\n}\n.tabs button[aria-pressed='true'] {\n	border-bottom: var(--office-border-width-thick) solid var(--office-accent);\n	border-radius: 0;\n	font-weight: var(--office-font-weight-bold);\n}\noffice-ui-search {\n	flex: 1 1 12em;\n	max-width: 24em;\n}\n.link {\n	display: flex;\n	gap: var(--office-space-2);\n	flex: 1 1 16em;\n	max-width: 32em;\n}\n.link input {\n	flex: 1;\n	min-width: 0;\n	min-height: var(--office-control-height-lg);\n	padding: 0 var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-radius);\n	background: var(--office-field-background);\n	color: inherit;\n	font: inherit;\n}\nnav ol {\n	display: flex;\n	flex-wrap: wrap;\n	gap: var(--office-space-1);\n	margin: 0 0 var(--office-space-2);\n	padding: 0;\n	list-style: none;\n}\nnav li + li::before {\n	content: '/';\n	margin-inline-end: var(--office-space-1);\n	color: var(--office-muted-foreground);\n}\nnav button {\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-1);\n	border: 0;\n	background: transparent;\n}\nnav button[aria-current='page'] {\n	font-weight: var(--office-font-weight-bold);\n}\n.head,\n.row {\n	display: grid;\n	grid-template-columns: minmax(0, 1fr) 9em 6em;\n	gap: var(--office-space-3);\n	align-items: center;\n	padding: 0 var(--office-space-3);\n}\n.head {\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\nul {\n	margin: 0;\n	padding: 0;\n	list-style: none;\n}\n.row {\n	min-height: var(--office-target-size);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	cursor: pointer;\n}\n.row:hover,\n.row[aria-selected='true'] {\n	background: var(--office-surface);\n}\n.row[aria-disabled='true'] {\n	opacity: 0.5;\n	cursor: default;\n}\n.row[aria-busy='true'] {\n	background: var(--office-selected);\n}\n.name {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	min-width: 0;\n}\n.title {\n	min-width: 0;\n}\n.title b {\n	display: block;\n	overflow: hidden;\n	font-weight: var(--office-font-weight-medium);\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.title small {\n	display: block;\n	overflow: hidden;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.icon {\n	display: inline-flex;\n	flex: none;\n	align-items: center;\n	justify-content: center;\n	width: var(--office-icon-size-lg);\n	height: var(--office-icon-size-lg);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n	font-size: var(--office-font-size-xs);\n	font-weight: var(--office-font-weight-bold);\n}\n.icon.docx {\n	background: var(--office-word-brand);\n	color: var(--office-app-brand-foreground);\n}\n.icon.xlsx {\n	background: var(--office-excel-brand);\n	color: var(--office-app-brand-foreground);\n}\n.icon.pptx {\n	background: var(--office-powerpoint-brand);\n	color: var(--office-app-brand-foreground);\n}\n.icon.vsdx {\n	background: var(--office-visio-brand);\n	color: var(--office-app-brand-foreground);\n}\n.icon.folder {\n	background: var(--office-warning);\n	color: var(--office-warning-foreground);\n}\n.icon.other {\n	background: var(--office-muted-foreground);\n	color: var(--office-background);\n}\n.cell {\n	overflow: hidden;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.status {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-3);\n	margin-top: var(--office-space-3);\n}\n.error {\n	margin-top: var(--office-space-3);\n	padding: var(--office-space-2) var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-danger);\n	border-radius: var(--office-radius);\n	color: var(--office-danger);\n}\n.error:empty {\n	display: none;\n}\n.empty {\n	padding: var(--office-space-6) var(--office-space-3);\n	color: var(--office-muted-foreground);\n}\n.skeleton {\n	height: var(--office-target-size);\n	margin-top: var(--office-space-1);\n	border-radius: var(--office-radius);\n	background: var(--office-surface);\n	animation: pulse 1.2s ease-in-out infinite;\n}\n@keyframes pulse {\n	50% {\n		opacity: 0.5;\n	}\n}\n.more {\n	margin-top: var(--office-space-3);\n}\n@media (max-width: 600px) {\n	.head {\n		display: none;\n	}\n	.row {\n		grid-template-columns: minmax(0, 1fr) auto;\n		min-height: var(--office-target-size-touch);\n	}\n	.row .size {\n		display: none;\n	}\n	.link input {\n		font-size: var(--office-font-size-touch);\n	}\n}\n@media (prefers-reduced-motion: reduce) {\n	.skeleton {\n		animation: none;\n	}\n}\n@media (forced-colors: active) {\n	.row[aria-selected='true'] {\n		outline: var(--office-focus-width) solid Highlight;\n	}\n}\n";

// src/files/cloud-files-labels.ts
var DEFAULT_CLOUD_FILES_LABELS = {
  signInHeading: "Sign in to {provider}",
  signInText: "Sign in to open and save your files in {provider}.",
  signIn: "Sign in",
  signOut: "Sign out",
  providers: "Places",
  recent: "Recent",
  myFiles: "My files",
  location: "Location",
  searchPlaceholder: "Search files",
  openLink: "Open from a link",
  openLinkPlaceholder: "Paste a sharing link",
  openLinkButton: "Open",
  files: "Files",
  name: "Name",
  modified: "Modified",
  size: "Size",
  loadMore: "Load more",
  loading: "Loading",
  empty: "There are no files here.",
  emptySearch: "No files match your search.",
  unsupported: "This file cannot be opened here",
  opening: "Opening {name}",
  openingPercent: "Opening {name} ({percent}%)",
  cancel: "Cancel",
  folder: "Folder",
  failed: "Something went wrong."
};
function fillLabel(template, values) {
  return template.replace(/\{(\w+)\}/g, (whole, key) => values[key] ?? whole);
}
var KIND_BADGE = { docx: "W", xlsx: "X", pptx: "P", vsdx: "V" };
function entryBadge(entry) {
  return entry.type === "folder" ? "" : entry.kind ? KIND_BADGE[entry.kind] : "\u2022";
}
function formatSize(bytes) {
  if (bytes === void 0) return "";
  if (bytes < 1024) return `${bytes} B`;
  const units = ["KB", "MB", "GB", "TB"];
  let value = bytes / 1024;
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024;
    unit++;
  }
  return `${value >= 10 ? Math.round(value) : Math.round(value * 10) / 10} ${units[unit]}`;
}
function formatModified(modified, locale) {
  if (modified === void 0) return "";
  try {
    return new Intl.DateTimeFormat(locale, { dateStyle: "medium" }).format(modified);
  } catch {
    return new Date(modified).toISOString().slice(0, 10);
  }
}
function messageOf(error, fallback) {
  return error instanceof Error && error.message ? error.message : fallback;
}
function row(vm, entry, index) {
  const { text: text2 } = vm;
  const ok = vm.accepted(entry);
  const busy = vm.opening === entry.id;
  const blocked = entry.type === "file" && (!ok || vm.opening !== void 0 && !busy);
  const place = vm.view === "files" ? void 0 : entry.location;
  return lit.html`<li
		class="row"
		role="option"
		data-index=${index}
		data-entry=${entry.id}
		tabindex=${index === vm.focusIndex ? 0 : -1}
		aria-selected=${index === vm.focusIndex ? "true" : "false"}
		aria-disabled=${blocked ? "true" : "false"}
		aria-busy=${busy ? "true" : "false"}
		title=${ifDefined_js.ifDefined(entry.type === "file" && !ok ? text2.unsupported : void 0)}
		@click=${() => vm.select(index, entry)}
		><span class="name"
			><span
				class="icon ${entry.type === "folder" ? "folder" : entry.kind ?? "other"}"
				aria-hidden="true"
				>${entryBadge(entry)}</span
			><span class="title"
				><b>${entry.name}</b>${place ? lit.html`<small>${place}</small>` : lit.nothing}</span
			></span
		><span class="cell">${formatModified(entry.modified, vm.locale)}</span
		><span class="cell size">${entry.type === "folder" ? "" : formatSize(entry.size)}</span></li
	>`;
}
function list(vm) {
  const { text: text2 } = vm;
  if (vm.loading && vm.entries.length === 0)
    return lit.html`<div aria-hidden="true"
			><div class="skeleton"></div><div class="skeleton"></div><div class="skeleton"></div
		></div>`;
  if (vm.entries.length === 0 && !vm.error)
    return lit.html`<div class="empty">${vm.view === "search" ? text2.emptySearch : text2.empty}</div>`;
  return lit.html`
		<div class="head" aria-hidden="true"
			><span>${text2.name}</span><span>${text2.modified}</span
			><span class="size">${text2.size}</span></div
		>
		<ul role="listbox" aria-label=${text2.files} @keydown=${vm.keydown}
			>${vm.entries.map((entry, index) => row(vm, entry, index))}</ul
		>
		${vm.next ? lit.html`<button class="more" type="button" ?disabled=${vm.loading} @click=${vm.loadMore}
						>${text2.loadMore}</button
					>` : lit.nothing}
	`;
}
function renderSignedOut(vm, provider) {
  const { text: text2 } = vm;
  const values = { provider: provider.label };
  return lit.html`<div class="signin"
		><h2>${fillLabel(text2.signInHeading, values)}</h2><p>${fillLabel(text2.signInText, values)}</p
		><button type="button" class="primary" @click=${vm.signIn}>${text2.signIn}</button
		><div class="error" role="alert">${vm.error}</div></div
	>`;
}
function toolbar(vm, provider, account) {
  const { text: text2 } = vm;
  const tab = (view, label) => lit.html`<button
			type="button"
			data-view=${view}
			aria-pressed=${vm.view === view ? "true" : "false"}
			@click=${() => vm.show(view)}
			>${label}</button
		>`;
  const switcher = vm.providers.length > 1 ? lit.html`<div class="tabs" role="group" aria-label=${text2.providers}
					>${vm.providers.map(
    (other) => lit.html`<button
								type="button"
								data-provider=${other.id}
								aria-pressed=${other === provider ? "true" : "false"}
								@click=${() => vm.choose(other.id)}
								>${other.label}</button
							>`
  )}</div
				>` : lit.nothing;
  const search = provider.search ? lit.html`<office-ui-search
				placeholder=${text2.searchPlaceholder}
				.value=${vm.query}
				@input=${vm.search}
			></office-ui-search>` : lit.nothing;
  const signOut = provider.signOut ? lit.html`<button type="button" data-action="sign-out" @click=${vm.signOut}
				>${text2.signOut}</button
			>` : lit.nothing;
  return lit.html`<div class="bar"
		>${switcher}<div class="tabs"
			>${provider.recent ? tab("recent", text2.recent) : lit.nothing}${tab("files", text2.myFiles)}</div
		>${search}<span class="grow"></span><span class="account">${account.name}</span> ${signOut}</div
	>`;
}
function linkField(vm) {
  const { text: text2 } = vm;
  return lit.html`<form class="bar link" @submit=${vm.openLink}
		><input
			type="text"
			aria-label=${text2.openLink}
			placeholder=${text2.openLinkPlaceholder}
		/><button type="submit" ?disabled=${vm.opening !== void 0}
			>${text2.openLinkButton}</button
		></form
	>`;
}
function statusLine(vm) {
  const { text: text2, progress } = vm;
  if (!vm.opening) return lit.nothing;
  const entry = vm.entries.find((candidate) => candidate.id === vm.opening);
  const name = entry?.name ?? text2.openLink;
  const percent3 = progress?.total && progress.total > 0 ? Math.min(100, Math.round(progress.loaded / progress.total * 100)) : void 0;
  const message = percent3 === void 0 ? fillLabel(text2.opening, { name }) : fillLabel(text2.openingPercent, { name, percent: String(percent3) });
  return lit.html`<div class="status"
		><span role="status" data-progress=${ifDefined_js.ifDefined(percent3)}>${message}</span
		><button type="button" data-action="cancel" @click=${vm.cancel}>${text2.cancel}</button></div
	>`;
}
function crumbs(vm) {
  return lit.html`<nav aria-label=${vm.text.location}
		><ol
			>${vm.path.map(
    (crumb, index) => lit.html`<li
						><button
							type="button"
							data-crumb=${index}
							aria-current=${ifDefined_js.ifDefined(
      vm.view === "files" && index === vm.path.length - 1 ? "page" : void 0
    )}
							@click=${() => vm.enter(index)}
							>${index === 0 ? vm.text.myFiles : crumb.name}</button
						></li
					>`
  )}</ol
		></nav
	>`;
}
function renderBrowser(vm, provider, account) {
  return lit.html`<div aria-busy=${vm.loading ? "true" : "false"}
		>${toolbar(vm, provider, account)}${provider.openLink ? linkField(vm) : lit.nothing}${vm.view === "files" ? crumbs(vm) : lit.nothing}${list(vm)}${statusLine(vm)} <div class="error" role="alert">${vm.error}</div></div
	>`;
}

// src/files/cloud-files.ts
var ALL_KINDS = ["docx", "xlsx", "pptx", "vsdx"];
var LINK_ID = "\0link";
var OfficeUiCloudFiles = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(cloud_files_default);
  static properties = {
    providers: { attribute: false },
    accept: { attribute: false },
    labels: { attribute: false },
    searchDelay: { type: Number, attribute: "search-delay" },
    locale: { type: String },
    active: { state: true },
    view: { state: true },
    path: { state: true },
    entries: { state: true },
    next: { state: true },
    loading: { state: true },
    error: { state: true },
    query: { state: true },
    opening: { state: true },
    progress: { state: true },
    focusIndex: { state: true }
  };
  listAbort;
  openAbort;
  searchTimer;
  accountKey = "";
  subscriptions = [];
  constructor() {
    super();
    this.providers = [];
    this.accept = ALL_KINDS;
    this.labels = {};
    this.searchDelay = 300;
    this.locale = void 0;
    this.active = void 0;
    this.view = "files";
    this.path = [];
    this.entries = [];
    this.next = void 0;
    this.loading = false;
    this.error = "";
    this.query = "";
    this.opening = void 0;
    this.progress = void 0;
    this.focusIndex = 0;
  }
  get text() {
    return { ...DEFAULT_CLOUD_FILES_LABELS, ...this.labels };
  }
  /** The provider being browsed: the chosen one, else the first. */
  get provider() {
    return this.providers.find((p) => p.id === this.active) ?? this.providers[0];
  }
  connectedCallback() {
    super.connectedCallback();
    this.subscribe();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.unsubscribe();
    this.listAbort?.abort();
    this.openAbort?.abort();
    clearTimeout(this.searchTimer);
    this.accountKey = "";
  }
  willUpdate(changed) {
    if (changed.has("providers") && this.isConnected) this.subscribe();
    if (changed.has("providers") || changed.has("active")) this.syncAccount();
  }
  subscribe() {
    this.unsubscribe();
    for (const p of this.providers)
      this.subscriptions.push(p.subscribe?.(() => this.onAccountChange(p)) ?? (() => {
      }));
  }
  unsubscribe() {
    for (const off of this.subscriptions) off();
    this.subscriptions = [];
  }
  onAccountChange(p) {
    if (p === this.provider) this.syncAccount();
    this.requestUpdate();
  }
  /** Reload from scratch when the browsed provider or its account changed. */
  syncAccount() {
    const p = this.provider;
    const key = p ? `${p.id}\0${p.account()?.name ?? ""}` : "";
    if (key === this.accountKey) return;
    this.accountKey = key;
    this.listAbort?.abort();
    this.openAbort?.abort();
    this.entries = [];
    this.next = void 0;
    this.error = "";
    this.query = "";
    this.opening = void 0;
    this.loading = false;
    this.path = [{ id: void 0, name: this.text.myFiles }];
    this.view = p?.recent ? "recent" : "files";
    if (p?.account()) void this.load();
  }
  async fetch(p, signal, page) {
    const options = { signal, ...page === void 0 ? {} : { page } };
    if (this.view === "recent") return p.recent(options);
    if (this.view === "search") return p.search(this.query.trim(), options);
    return p.list(this.path[this.path.length - 1]?.id, options);
  }
  async load(append = false) {
    const p = this.provider;
    if (!p) return;
    this.listAbort?.abort();
    const controller = new AbortController();
    this.listAbort = controller;
    this.loading = true;
    this.error = "";
    if (!append) {
      this.entries = [];
      this.next = void 0;
      this.focusIndex = 0;
    }
    try {
      const listing = await this.fetch(
        p,
        controller.signal,
        append ? this.next : void 0
      );
      if (controller.signal.aborted) return;
      this.entries = append ? [...this.entries, ...listing.entries] : listing.entries;
      this.next = listing.next;
    } catch (error) {
      if (!controller.signal.aborted) this.error = messageOf(error, this.text.failed);
    } finally {
      if (this.listAbort === controller) this.loading = false;
    }
  }
  show(view) {
    this.view = view;
    void this.load();
  }
  enter(index) {
    const root = this.path.slice(0, index + 1);
    this.path = root;
    this.show("files");
  }
  async signIn() {
    this.error = "";
    try {
      await this.provider?.signIn();
      this.syncAccount();
    } catch (error) {
      this.error = messageOf(error, this.text.failed);
    }
    this.requestUpdate();
  }
  async signOut() {
    try {
      await this.provider?.signOut?.();
      this.syncAccount();
    } catch (error) {
      this.error = messageOf(error, this.text.failed);
    }
    this.requestUpdate();
  }
  onSearchInput(event) {
    this.query = event.target.value;
    clearTimeout(this.searchTimer);
    this.searchTimer = setTimeout(() => {
      if (this.query.trim()) this.show("search");
      else if (this.view === "search") this.show(this.provider?.recent ? "recent" : "files");
    }, this.searchDelay);
  }
  accepted(entry) {
    return entry.type === "folder" || entry.kind !== void 0 && this.accept.includes(entry.kind);
  }
  /** Folders navigate; accepted files download and then emit `office-cloud-file-open`. */
  activate(entry) {
    if (entry.type === "folder") {
      this.path = this.view === "files" ? [...this.path, entry] : [this.path[0], entry];
      return this.show("files");
    }
    if (this.opening || !this.accepted(entry)) return;
    void this.run(entry.id, (options) => this.provider.open(entry, options));
  }
  async openLink(link) {
    if (this.opening || !link.trim()) return;
    await this.run(LINK_ID, (options) => this.provider.openLink(link.trim(), options));
  }
  async run(id, start) {
    const controller = new AbortController();
    this.openAbort = controller;
    this.opening = id;
    this.progress = void 0;
    this.error = "";
    try {
      const file = await start({
        signal: controller.signal,
        onProgress: (loaded, total) => {
          if (!controller.signal.aborted)
            this.progress = total === void 0 ? { loaded } : { loaded, total };
        }
      });
      if (controller.signal.aborted) return;
      this.fire("office-cloud-file-open", {
        providerId: this.provider.id,
        file
      });
    } catch (error) {
      if (!controller.signal.aborted) this.error = messageOf(error, this.text.failed);
    } finally {
      if (this.openAbort === controller) {
        this.opening = void 0;
        this.progress = void 0;
      }
    }
  }
  onKeydown(event) {
    const last = this.entries.length - 1;
    const move = {
      ArrowDown: this.focusIndex + 1,
      ArrowUp: this.focusIndex - 1,
      Home: 0,
      End: last
    };
    if (event.key in move) {
      event.preventDefault();
      this.focusIndex = Math.max(0, Math.min(last, move[event.key]));
      this.renderRoot.querySelector(`[data-index="${this.focusIndex}"]`)?.focus();
    } else if (event.key === "Enter" || event.key === " ") {
      const entry = this.entries[this.focusIndex];
      if (!entry) return;
      event.preventDefault();
      this.activate(entry);
    }
  }
  /** The template's view of this element: its state and bound actions. */
  viewModel() {
    return {
      text: this.text,
      providers: this.providers,
      locale: this.locale,
      view: this.view,
      path: this.path,
      entries: this.entries,
      next: this.next,
      loading: this.loading,
      error: this.error,
      query: this.query,
      opening: this.opening,
      progress: this.progress,
      focusIndex: this.focusIndex,
      accepted: (entry) => this.accepted(entry),
      select: (index, entry) => {
        this.focusIndex = index;
        this.activate(entry);
      },
      show: (view) => this.show(view),
      enter: (index) => this.enter(index),
      loadMore: () => void this.load(true),
      choose: (id) => {
        this.active = id;
      },
      signIn: () => void this.signIn(),
      signOut: () => void this.signOut(),
      search: (event) => this.onSearchInput(event),
      openLink: (event) => {
        event.preventDefault();
        const input = event.currentTarget.querySelector("input");
        if (input) void this.openLink(input.value);
      },
      cancel: () => this.openAbort?.abort(),
      keydown: (event) => this.onKeydown(event)
    };
  }
  render() {
    const p = this.provider;
    if (!p) return lit.nothing;
    const account = p.account();
    const vm = this.viewModel();
    return account ? renderBrowser(vm, p, account) : renderSignedOut(vm, p);
  }
};
var defineCloudFiles = chunkTZF262D7_cjs.definer("office-ui-cloud-files", () => OfficeUiCloudFiles, [
  defineSearchField
]);

// raw-css:src/files/open-places.css?raw
var open_places_default = ":host {\n	display: block;\n	min-width: 0;\n}\n.places {\n	display: flex;\n	flex-wrap: wrap;\n	gap: var(--office-space-1);\n	margin-bottom: var(--office-space-4);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\n.places button {\n	position: relative;\n	padding: var(--office-space-2) var(--office-space-3);\n	border: 0;\n	border-radius: var(--office-radius-sm) var(--office-radius-sm) 0 0;\n	background: transparent;\n	color: var(--office-muted-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-md);\n	font-weight: var(--office-font-weight-medium);\n	cursor: pointer;\n}\n.places button:hover {\n	color: var(--office-foreground);\n	box-shadow: inset 0 calc(-1 * var(--office-border-width-thick)) 0 var(--office-border);\n}\n.places button[aria-selected='true'] {\n	color: var(--office-foreground);\n}\n.places button[aria-selected='true']::after {\n	position: absolute;\n	right: var(--office-space-2);\n	bottom: calc(-1 * var(--office-border-width));\n	left: var(--office-space-2);\n	height: var(--office-border-width-thick);\n	border-radius: var(--office-border-width);\n	background: var(--office-accent);\n	content: '';\n}\n.places button:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n.panel {\n	min-width: 0;\n}\nslot[hidden] {\n	display: none;\n}\n@media (forced-colors: active) {\n	.places button[aria-selected='true']::after {\n		background: Highlight;\n	}\n}\n";

// src/files/open-places.ts
var DEFAULT_OPEN_PLACES_LABELS = {
  thisDevice: "This device",
  places: "Places"
};
var DEVICE_PLACE = "device";
var KEY_STEPS = {
  ArrowLeft: -1,
  ArrowRight: 1,
  ArrowUp: -1,
  ArrowDown: 1
};
var OfficeUiOpenPlaces = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(open_places_default);
  static properties = {
    providers: { attribute: false },
    accept: { attribute: false },
    labels: { attribute: false },
    locale: { type: String },
    selected: { type: String }
  };
  constructor() {
    super();
    this.providers = [];
    this.accept = void 0;
    this.labels = {};
    this.locale = void 0;
    this.selected = DEVICE_PLACE;
  }
  get places() {
    const thisDevice = this.labels.thisDevice ?? DEFAULT_OPEN_PLACES_LABELS.thisDevice;
    return [
      { id: DEVICE_PLACE, label: thisDevice },
      ...this.providers.map((provider) => ({ id: provider.id, label: provider.label }))
    ];
  }
  /** The place shown: the chosen one while it still exists, else This device. */
  get place() {
    return this.places.some((place) => place.id === this.selected) ? this.selected : DEVICE_PLACE;
  }
  choose(id, focus = false) {
    if (id !== this.place) {
      this.selected = id;
      this.fire("office-open-place-change", { place: id });
    }
    if (focus)
      void this.updateComplete.then(
        () => this.renderRoot.querySelector(`[data-place="${CSS.escape(id)}"]`)?.focus()
      );
  }
  onKeydown(event) {
    const { places } = this;
    const index = places.findIndex((place) => place.id === this.place);
    const next2 = event.key === "Home" ? 0 : event.key === "End" ? places.length - 1 : event.key in KEY_STEPS ? (index + KEY_STEPS[event.key] + places.length) % places.length : -1;
    if (next2 < 0) return;
    event.preventDefault();
    this.choose(places[next2].id, true);
  }
  render() {
    if (!this.providers.length) return lit.html`<slot></slot>`;
    const current = this.place;
    const provider = this.providers.find((candidate) => candidate.id === current);
    return lit.html`<div
				class="places"
				role="tablist"
				aria-label=${this.labels.places ?? DEFAULT_OPEN_PLACES_LABELS.places}
				@keydown=${this.onKeydown}
				>${this.places.map(
      (place) => lit.html`<button
							type="button"
							role="tab"
							id=${`place-${place.id}`}
							data-place=${place.id}
							aria-selected=${place.id === current ? "true" : "false"}
							aria-controls="panel"
							tabindex=${place.id === current ? 0 : -1}
							@click=${() => this.choose(place.id)}
							>${place.label}</button
						>`
    )}</div
			><div id="panel" class="panel" role="tabpanel" aria-labelledby=${`place-${current}`}
				>${provider ? lit.html`<office-ui-cloud-files
								.providers=${[provider]}
								.accept=${this.accept ?? ["docx", "xlsx", "pptx", "vsdx"]}
								.labels=${this.labels}
								.locale=${this.locale}
							></office-ui-cloud-files>` : lit.nothing}<slot ?hidden=${provider !== void 0}></slot
			></div>`;
  }
};
var defineOpenPlaces = chunkTZF262D7_cjs.definer("office-ui-open-places", () => OfficeUiOpenPlaces, [
  defineCloudFiles
]);

// raw-css:src/files/connected-services.css?raw
var connected_services_default = ":host {\n	display: block;\n	min-width: 0;\n	color: var(--office-foreground);\n}\n.heading {\n	margin: 0;\n	font-size: var(--office-font-size-lg);\n	font-weight: var(--office-font-weight-bold);\n}\n.description {\n	margin: var(--office-space-1) 0 var(--office-space-3);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-md);\n}\n.services {\n	display: grid;\n	gap: var(--office-space-2);\n	margin: 0;\n	padding: 0;\n	list-style: none;\n}\n.service {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-3);\n	padding: var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n}\n.badge {\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	flex: none;\n	width: var(--office-control-height);\n	height: var(--office-control-height);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n	font-weight: var(--office-font-weight-bold);\n}\n.details {\n	display: grid;\n	flex: 1;\n	min-width: 0;\n}\n.name {\n	font-weight: var(--office-font-weight-bold);\n}\n.account,\n.managed {\n	overflow: hidden;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.error {\n	color: var(--office-danger);\n	font-size: var(--office-font-size-sm);\n}\nbutton {\n	flex: none;\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: inherit;\n	cursor: pointer;\n}\nbutton.primary {\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-backstage-item-hover);\n}\nbutton.primary:hover:not(:disabled) {\n	background: var(--office-accent-hover);\n}\nbutton:disabled {\n	cursor: default;\n	opacity: 0.6;\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (max-width: 30rem) {\n	.service {\n		flex-wrap: wrap;\n	}\n}\n";

// src/files/connected-services.ts
var DEFAULT_CONNECTED_SERVICES_LABELS = {
  heading: "Connected services",
  description: "Link your storage to open and save files from every app.",
  notConnected: "Not connected",
  connect: "Connect",
  disconnect: "Disconnect",
  managed: "Managed by your organization",
  failed: "Could not update {provider}. Try again."
};
var OfficeUiConnectedServices = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(connected_services_default);
  static properties = {
    providers: { attribute: false },
    labels: { attribute: false },
    headingLevel: { type: Number, attribute: "heading-level" },
    busy: { state: true },
    failed: { state: true }
  };
  subscriptions = [];
  constructor() {
    super();
    this.providers = [];
    this.labels = {};
    this.headingLevel = 2;
    this.busy = null;
    this.failed = null;
  }
  connectedCallback() {
    super.connectedCallback();
    this.subscribe();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.unsubscribe();
  }
  willUpdate(changed) {
    if (changed.has("providers") && this.isConnected) this.subscribe();
  }
  label(key, provider) {
    const text2 = this.labels[key] ?? DEFAULT_CONNECTED_SERVICES_LABELS[key];
    return provider ? text2.replaceAll("{provider}", provider.label) : text2;
  }
  subscribe() {
    this.unsubscribe();
    for (const provider of this.providers)
      this.subscriptions.push(provider.subscribe?.(() => this.requestUpdate()) ?? (() => {
      }));
  }
  unsubscribe() {
    for (const stop of this.subscriptions.splice(0)) stop();
  }
  async toggle(provider) {
    const connect = !provider.account();
    this.busy = provider.id;
    this.failed = null;
    try {
      if (connect) await provider.signIn();
      else await provider.signOut?.();
      this.fire("office-connected-service-change", {
        providerId: provider.id,
        connected: Boolean(provider.account())
      });
    } catch {
      this.failed = provider.id;
    } finally {
      this.busy = null;
      this.requestUpdate();
    }
  }
  row(provider) {
    const account = provider.account();
    const busy = this.busy === provider.id;
    const action = account ? provider.signOut ? this.label("disconnect") : null : this.label("connect");
    return lit.html`<li class="service" data-provider=${provider.id}>
			<span class="badge" aria-hidden="true">${provider.label.slice(0, 1)}</span>
			<span class="details">
				<span class="name">${provider.label}</span>
				<span class="account"
					>${account ? `${account.name}${account.email && account.email !== account.name ? ` (${account.email})` : ""}` : this.label("notConnected")}</span
				>
				${this.failed === provider.id ? lit.html`<span class="error" role="alert">${this.label("failed", provider)}</span>` : lit.nothing}
			</span>
			${action ? lit.html`<button
							type="button"
							class=${account ? "secondary" : "primary"}
							?disabled=${busy}
							aria-busy=${busy ? "true" : "false"}
							aria-label=${`${action} ${provider.label}`}
							@click=${() => void this.toggle(provider)}
						>
							${action}
						</button>` : lit.html`<span class="managed">${this.label("managed")}</span>`}
		</li>`;
  }
  render() {
    if (!this.providers.length) return lit.nothing;
    const level = Math.min(6, Math.max(1, Math.round(this.headingLevel) || 2));
    return lit.html`<section aria-labelledby="heading">
			<div id="heading" class="heading" role="heading" aria-level=${level}
				>${this.label("heading")}</div
			>
			<p class="description">${this.label("description")}</p>
			<ul class="services">
				${this.providers.map((provider) => this.row(provider))}
			</ul>
		</section>`;
  }
};
var defineConnectedServices = chunkTZF262D7_cjs.definer(
  "office-ui-connected-services",
  () => OfficeUiConnectedServices
);

// src/files/save-progress-label.ts
var SAVE_PROGRESS_TEXT = {
  /** Before any fragment is confirmed; most files upload in one request, so this is common. */
  uploadingStart: "Saving\u2026",
  uploading: "Saving\u2026 {percent}%",
  checking: "Checking for changes\u2026",
  downloading: "Getting the latest version\u2026 {percent}%",
  downloadingUnknown: "Getting the latest version\u2026",
  merging: "Combining edits\u2026"
};
var percent = (loaded, total) => String(Math.max(0, Math.min(100, Math.round(loaded / total * 100))));
function saveProgressLabel(progress, t2 = (text2) => text2) {
  switch (progress.phase) {
    case "uploading":
      return progress.loaded > 0 && progress.total > 0 ? t2(SAVE_PROGRESS_TEXT.uploading).replace(
        "{percent}",
        percent(progress.loaded, progress.total)
      ) : t2(SAVE_PROGRESS_TEXT.uploadingStart);
    case "checking":
      return t2(SAVE_PROGRESS_TEXT.checking);
    case "downloading":
      return progress.total ? t2(SAVE_PROGRESS_TEXT.downloading).replace(
        "{percent}",
        percent(progress.loaded, progress.total)
      ) : t2(SAVE_PROGRESS_TEXT.downloadingUnknown);
    case "merging":
      return t2(SAVE_PROGRESS_TEXT.merging);
  }
}
function saveProgressStepChanged(previous, next2) {
  if (!previous || previous.phase !== next2.phase) return true;
  if ((next2.phase === "uploading" || next2.phase === "downloading") && (previous.phase === "uploading" || previous.phase === "downloading") && next2.total && previous.total)
    return Math.floor(next2.loaded / next2.total * 10) !== Math.floor(previous.loaded / previous.total * 10);
  return false;
}

// raw-css:src/chart/format-pane.css?raw
var format_pane_default = ":host {\n	display: block;\n	box-sizing: border-box;\n	min-width: 0;\n	min-height: 0;\n	color: var(--office-foreground);\n	background: var(--office-background);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size-sm);\n	line-height: var(--office-line-height);\n}\n:host([hidden]) {\n	display: none;\n}\n* {\n	box-sizing: border-box;\n}\n.panel {\n	display: flex;\n	flex-direction: column;\n	height: 100%;\n	min-height: 0;\n}\nheader {\n	display: flex;\n	flex: none;\n	align-items: center;\n	justify-content: space-between;\n	gap: var(--office-space-2);\n	padding: var(--office-space-2-5) var(--office-space-2-5) var(--office-space-1-5);\n}\nh3 {\n	margin: 0;\n	font-size: var(--office-font-size-md);\n	font-weight: var(--office-font-weight-bold);\n}\n.options-row {\n	display: flex;\n	flex: none;\n	align-items: end;\n	gap: var(--office-space-1-5);\n	padding: 0 var(--office-space-2-5) var(--office-space-1-5);\n}\n.picker {\n	flex: 1;\n	min-width: 0;\n}\n.picker > span,\n.caption {\n	display: block;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\n.picker > span {\n	margin-bottom: var(--office-space-1);\n}\n.tabs {\n	display: flex;\n	flex: none;\n	gap: var(--office-space-px);\n	padding: 0 var(--office-space-2-5);\n	overflow-x: auto;\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\n.tabs button {\n	padding: var(--office-space-1-5) var(--office-space-2);\n	border: 0;\n	border-bottom: var(--office-border-width-thick) solid transparent;\n	border-radius: 0;\n	background: transparent;\n	white-space: nowrap;\n}\n.tabs button[aria-selected='true'] {\n	border-bottom-color: var(--office-accent);\n	font-weight: var(--office-font-weight-bold);\n}\n.content {\n	display: grid;\n	flex: 1;\n	align-content: start;\n	gap: var(--office-space-1);\n	min-height: 0;\n	padding: var(--office-space-1-5) var(--office-space-2-5) var(--office-space-3);\n	overflow-y: auto;\n}\nsection {\n	padding-bottom: var(--office-space-1-5);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\n.section-toggle {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n	width: 100%;\n	padding: var(--office-space-1-5) 0;\n	border: 0;\n	background: transparent;\n	font-weight: var(--office-font-weight-bold);\n	text-align: left;\n}\n.section-toggle::before {\n	content: '';\n	width: 0;\n	height: 0;\n	border-top: var(--office-space-1) solid transparent;\n	border-bottom: var(--office-space-1) solid transparent;\n	border-left: var(--office-space-1-5) solid currentColor;\n	transition: transform 0.12s;\n}\n.section-toggle[aria-expanded='true']::before {\n	transform: rotate(90deg);\n}\n.fields {\n	display: grid;\n	gap: var(--office-space-1-5);\n	padding: var(--office-space-px) 0 var(--office-space-1) var(--office-space-3);\n}\n.fields[hidden] {\n	display: none;\n}\n.radio-group {\n	display: grid;\n	gap: var(--office-space-1);\n	margin: 0;\n	padding: 0;\n	border: 0;\n}\n.radio-group legend {\n	position: absolute;\n	width: var(--office-space-px);\n	height: var(--office-space-px);\n	overflow: hidden;\n	clip: rect(0 0 0 0);\n}\n.choice,\n.field-checkbox {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n}\n.choice .caption,\n.field-checkbox .caption {\n	color: inherit;\n	font-size: var(--office-font-size-sm);\n}\n.field {\n	display: grid;\n	grid-template-columns: 1fr minmax(0, calc(var(--office-space-6) * 4 + var(--office-space-4))) auto;\n	align-items: center;\n	gap: var(--office-space-1-5);\n}\n.field-checkbox {\n	display: flex;\n}\n.unit {\n	min-width: var(--office-space-3-5);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\n.slider {\n	display: grid;\n	padding-right: var(--office-space-5);\n}\n.slider input {\n	width: 100%;\n}\nselect,\ninput[type='number'],\ninput[type='text'] {\n	display: block;\n	width: 100%;\n	min-height: var(--office-input-height);\n	padding: var(--office-space-1) var(--office-space-1-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-surface);\n	color: inherit;\n	font: inherit;\n}\ninput[type='color'] {\n	justify-self: start;\n	width: calc(var(--office-space-5) * 2 + var(--office-space-1));\n	height: var(--office-input-height);\n	padding: 0;\n	border: var(--office-border-width) solid var(--office-border);\n	background: transparent;\n}\nbutton {\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-surface);\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-selected);\n}\nbutton:disabled,\ninput:disabled,\nselect:disabled {\n	opacity: 0.5;\n	cursor: default;\n}\n.text-options[aria-pressed='true'] {\n	border-color: var(--office-accent);\n	background: var(--office-selected);\n}\n.file-button {\n	justify-self: start;\n}\n.close {\n	min-width: var(--office-target-size);\n	min-height: var(--office-target-size);\n	border: 0;\n	background: transparent;\n	font-size: var(--office-font-size-xl);\n	line-height: 1;\n}\n.note {\n	margin: var(--office-space-px) 0 0;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\nbutton:focus-visible,\ninput:focus-visible,\nselect:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (pointer: coarse), (max-width: 767px) {\n	select,\n	input[type='number'],\n	input[type='text'],\n	.close,\n	.tabs button {\n		min-height: var(--office-target-size-touch);\n	}\n	.choice,\n	.field-checkbox {\n		min-height: var(--office-control-height-lg);\n	}\n}\n@media (forced-colors: active) {\n	section,\n	button,\n	input,\n	select {\n		border-color: CanvasText;\n	}\n	.tabs button[aria-selected='true'] {\n		border-bottom-color: Highlight;\n	}\n}\n\n/* Forced colours: selected, current and pressed states keep a system highlight. */\n@media (forced-colors: active) {\n	.text-options[aria-pressed='true'] {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";
var caption = (text2) => lit.html`<span class="caption">${text2}</span>`;
function readValue(field, input) {
  if (field.kind === "checkbox") return Boolean(input.checked);
  if (field.kind === "number") return input.value.trim() === "" ? "" : Number(input.value);
  return input.value;
}
function radioGroup(field, ctx) {
  const tag = staticHtml_js.unsafeStatic(ctx.tags.radio);
  return lit.html`<fieldset class="radio-group" data-chart-format-field=${field.id}
		><legend>${ctx.tr(field.label)}</legend>${field.choices.map(
    (choice2) => lit.html`<label class="choice" title=${choice2.hint ? ctx.tr(choice2.hint) : lit.nothing}
					>${staticHtml_js.html`<${tag}
					name=${`cfp-${field.id}`}
					.value=${choice2.value}
					data-chart-format-choice=${choice2.value}
					.checked=${live_js.live(choice2.value === field.value)}
					?disabled=${ctx.locked || Boolean(choice2.disabled) || Boolean(field.disabled)}
					@change=${(event) => {
      if (event.currentTarget.checked) ctx.change(field.id, choice2.value);
    }}
				></${tag}>`}${caption(ctx.tr(choice2.label))}</label
				>`
  )}</fieldset
	>`;
}
function fileField(field, ctx) {
  const pick = (event) => {
    const input = event.currentTarget;
    const file = input.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.addEventListener("load", () => {
      if (typeof reader.result === "string") ctx.change(field.id, reader.result);
    });
    reader.readAsDataURL(file);
    input.value = "";
  };
  return lit.html`<div
		class="field field-file"
		data-chart-format-field=${field.id}
		data-chart-format-file-set=${String(field.value)}
		>${caption(ctx.tr(field.label))}<button
			type="button"
			class="file-button"
			?disabled=${ctx.locked || Boolean(field.disabled)}
			@click=${(event) => event.currentTarget.nextElementSibling?.click()}
			>${ctx.tr(field.button)}</button
		><input type="file" accept=${field.accept} hidden @change=${pick}
	/></div>`;
}
function control(field, ctx, label) {
  const disabled = ctx.locked || Boolean(field.disabled);
  const commit = (event) => ctx.change(field.id, readValue(field, event.currentTarget));
  if (field.kind === "select") {
    const tag = staticHtml_js.unsafeStatic(ctx.tags.select);
    return staticHtml_js.html`<${tag}
			aria-label=${label}
			data-value=${field.value}
			?disabled=${disabled}
			@change=${commit}
		>${field.choices.map(
      (choice2) => lit.html`<option
					value=${choice2.value}
					.selected=${live_js.live(choice2.value === field.value)}
					?disabled=${Boolean(choice2.disabled)}
					>${ctx.tr(choice2.label)}</option
				>`
    )}</${tag}>`;
  }
  if (field.kind === "checkbox") {
    const tag = staticHtml_js.unsafeStatic(ctx.tags.checkbox);
    return staticHtml_js.html`<${tag}
			aria-label=${label}
			.checked=${live_js.live(field.value)}
			?disabled=${disabled}
			@change=${commit}
		></${tag}>`;
  }
  const number2 = field.kind === "number" ? field : void 0;
  return lit.html`<input
		type=${field.kind === "color" ? "color" : number2 ? "number" : "text"}
		aria-label=${label}
		data-value=${String(field.value)}
		min=${number2?.min ?? lit.nothing}
		max=${number2?.max ?? lit.nothing}
		step=${number2 ? number2.step ?? "any" : lit.nothing}
		placeholder=${number2?.auto ? ctx.autoLabel : lit.nothing}
		inputmode=${number2 ? "decimal" : lit.nothing}
		?disabled=${disabled}
		@change=${commit}
	/>`;
}
function slider(field, ctx, label) {
  const value = field.value === "" ? field.min ?? 0 : field.value;
  let last = value;
  return lit.html`<div class="slider" data-chart-format-slider=${field.id}
		>${rangeControl({
    label,
    value,
    valueText: `${value}${field.unit ?? ""}`,
    min: field.min ?? 0,
    max: field.max ?? 100,
    ...field.step === void 0 ? {} : { step: field.step },
    disabled: ctx.locked || Boolean(field.disabled),
    onInput: (next2) => {
      last = next2;
      ctx.preview(field.id, next2, `${next2}${field.unit ?? ""}`);
    },
    onChange: () => ctx.change(field.id, last)
  })}</div
	>`;
}
function fieldTemplate(field, ctx) {
  if (field.kind === "radio") return radioGroup(field, ctx);
  if (field.kind === "file") return fileField(field, ctx);
  const label = ctx.tr(field.label);
  const title = field.hint ? ctx.tr(field.hint) : lit.nothing;
  if (field.kind === "checkbox")
    return lit.html`<label
			class="field field-checkbox"
			data-chart-format-field=${field.id}
			title=${title}
			>${control(field, ctx, label)}${caption(label)}</label
		>`;
  const unit = field.kind === "number" && field.unit ? lit.html`<span class="unit">${field.unit}</span>` : lit.nothing;
  return lit.html`<label
			class="field field-${field.kind}"
			data-chart-format-field=${field.id}
			title=${title}
			>${caption(label)}${control(field, ctx, label)}${unit}</label
		>${field.kind === "number" && field.slider ? slider(field, ctx, label) : lit.nothing}`;
}

// src/chart/format-pane-trendlines.ts
var CHART_TRENDLINE_TYPES = [
  ["linear", "Linear"],
  ["exp", "Exponential"],
  ["log", "Logarithmic"],
  ["poly", "Polynomial"],
  ["power", "Power"],
  ["movingAvg", "Moving average"]
];
var typeChoices = () => CHART_TRENDLINE_TYPES.map(([value, label]) => choice(value, `trendline.${value}`, label));
var chartFormatNumberField = (id, key, fallback, value, min, max) => ({ id, kind: "number", label: t(key, fallback), value, min, max, step: 1 });
function trendlineFields(prefix, trend) {
  const fields = [
    {
      id: `${prefix}type`,
      kind: "select",
      label: t("trendline.type", "Trendline"),
      value: trend?.trendlineType ?? "none",
      choices: [choice("none", "marker.none", "None"), ...typeChoices()]
    }
  ];
  if (!trend) return fields;
  const number2 = (key, fallback, value, min, max) => chartFormatNumberField(`${prefix}${key}`, `trendline.${key}`, fallback, value, min, max);
  if (trend.trendlineType === "poly")
    fields.push(number2("order", "Polynomial order", trend.order ?? 2, 2, 6));
  if (trend.trendlineType === "movingAvg")
    fields.push(number2("period", "Period", trend.period ?? 2, 2, 1e5));
  fields.push(
    number2("forward", "Forecast forward", trend.forward ?? 0, 0, 1e5),
    number2("backward", "Forecast backward", trend.backward ?? 0, 0, 1e5)
  );
  if (trend.trendlineType !== "movingAvg")
    fields.push(
      {
        id: `${prefix}equation`,
        kind: "checkbox",
        label: t("trendline.equation", "Display equation"),
        value: trend.displayEquation ?? false
      },
      {
        id: `${prefix}rSquared`,
        kind: "checkbox",
        label: t("trendline.rSquared", "Display R-squared"),
        value: trend.displayRSquared ?? false
      }
    );
  return fields;
}
function chartTrendlineSections(trends) {
  const sections = [
    {
      id: "trendlines",
      title: t("section.trendlines", "Trendlines"),
      fields: trendlineFields("trendline.", trends[0])
    }
  ];
  trends.slice(1).forEach(
    (trend, i) => sections.push({
      id: `trendline-${i + 1}`,
      title: {
        key: "chartFormat.section.trendlineN",
        fallback: "Trendline {{n}}",
        params: { n: i + 2 }
      },
      fields: trendlineFields(`trendline.${i + 1}.`, trend)
    })
  );
  if (trends.length > 0)
    sections[sections.length - 1].fields.push({
      id: "trendline.add",
      kind: "select",
      label: t("trendline.add", "Add trendline"),
      value: "none",
      choices: [choice("none", "marker.none", "None"), ...typeChoices()]
    });
  return sections;
}
function chartTrendlineFieldIntent(trends, seriesIndex, field, value) {
  const text2 = String(value);
  const isType = CHART_TRENDLINE_TYPES.some(([type]) => type === text2);
  if (field === "trendline.add")
    return isType ? {
      op: "trendline",
      seriesIndex,
      index: trends.length,
      edit: { type: text2 }
    } : null;
  const match = /^trendline\.(?:(\d+)\.)?(\w+)$/u.exec(field);
  if (!match) return null;
  const index = match[1] === void 0 ? 0 : Number(match[1]);
  const key = match[2];
  const wrap = (edit) => ({
    op: "trendline",
    seriesIndex,
    index,
    edit
  });
  const trend = trends[index];
  if (key === "type") {
    if (text2 === "none") return trend ? wrap(null) : null;
    return isType && (trend || index === trends.length) ? wrap({ type: text2 }) : null;
  }
  if (!trend) return null;
  if (key === "equation") return wrap({ displayEquation: Boolean(value) });
  if (key === "rSquared") return wrap({ displayRSquared: Boolean(value) });
  const n = value === "" || typeof value === "boolean" ? NaN : Number(value);
  if (!["order", "period", "forward", "backward"].includes(key) || !Number.isFinite(n) || n < 0)
    return null;
  return wrap({ [key]: n });
}

// src/chart/format-pane-analysis.ts
var ERRORS = [
  ["fixedVal", "Fixed value"],
  ["percentage", "Percentage"],
  ["stdDev", "Standard deviation"],
  ["stdErr", "Standard error"],
  ["cust", "Custom source"]
];
var sourceField = (side, error) => ({
  id: `errorBars.${side}Values`,
  kind: "text",
  label: t(
    `errorBars.${side}Values`,
    side === "plus" ? "Positive error value" : "Negative error value"
  ),
  value: chart.chartErrorBarSourceText(error[side])
});
function errorBarSection(analysis) {
  const error = analysis.errorBars;
  const fields = [
    {
      id: "errorBars.type",
      kind: "select",
      label: t("errorBars.amount", "Error amount"),
      value: error?.valueType ?? "none",
      disabled: analysis.multipleErrorBars,
      choices: [
        choice("none", "marker.none", "None"),
        ...ERRORS.map(
          ([value, label]) => choice(value, value === "cust" ? "errorBars.custom" : `errorBars.${value}`, label)
        )
      ]
    }
  ];
  if (error && !analysis.multipleErrorBars) {
    fields.push(
      {
        id: "errorBars.side",
        kind: "select",
        label: t("errorBars.direction", "Error bar direction"),
        value: error.barType ?? "both",
        choices: [
          ["both", "Both"],
          ["plus", "Plus"],
          ["minus", "Minus"]
        ].map(([value, label]) => choice(value, `errorBars.${value}`, label))
      },
      {
        id: "errorBars.cap",
        kind: "checkbox",
        label: t("errorBars.cap", "End caps"),
        value: !error.noEndCap
      }
    );
    if (error.valueType === "cust") {
      if (error.barType !== "minus") fields.push(sourceField("plus", error));
      if (error.barType !== "plus") fields.push(sourceField("minus", error));
    } else if (error.valueType !== "stdErr")
      fields.push(
        chartFormatNumberField("errorBars.value", "errorBars.value", "Error value", error.value ?? 1, 0, 1e5)
      );
  }
  const note = analysis.multipleErrorBars ? t(
    "analysis.multipleErrorBars",
    "Ambiguous error bars are preserved and cannot be edited here."
  ) : error?.valueType === "cust" ? !analysis.resolveRange ? t("errorBars.customValuesHint", "Enter values such as 1, 2, 3.") : analysis.workbookRanges ? t(
    "errorBars.customHint",
    "Enter values such as 1, 2, 3 or a range such as Sheet1!$C$2:$C$4."
  ) : t(
    "errorBars.customCachedHint",
    "Enter values such as 1, 2, 3, or a range of cells this chart already plots."
  ) : void 0;
  return {
    id: "errorBars",
    title: t("section.errorBars", "Error bars"),
    fields,
    ...note ? { note } : {}
  };
}
function chartAnalysisSections(series) {
  const sections = [];
  if (series.marker)
    sections.push({
      id: "markers",
      title: t("section.markers", "Markers"),
      fields: [
        {
          id: "marker.symbol",
          kind: "select",
          label: t("marker.symbol", "Marker"),
          value: series.marker.symbol ?? "auto",
          choices: chart.CHART_MARKER_SYMBOLS.map((symbol) => choice(symbol, `marker.${symbol}`, symbol))
        },
        chartFormatNumberField("marker.size", "marker.size", "Marker size", series.marker.size ?? 5, 2, 72)
      ]
    });
  const analysis = series.analysis;
  if (!analysis) return sections;
  if (analysis.trendlines) sections.push(...chartTrendlineSections(analysis.trendlines));
  sections.push(errorBarSection(analysis));
  return sections;
}
var ones = (count) => chart.chartErrorBarSourceFromText("1", { pointCount: count });
function chartAnalysisFieldIntent(series, target, field, value) {
  if (!/^(marker|trendline|errorBars)\./u.test(field)) return void 0;
  if (!series || target.kind !== "series") return null;
  const seriesIndex = target.seriesIndex;
  const text2 = String(value);
  const n = value === "" || typeof value === "boolean" ? NaN : Number(value);
  if (field.startsWith("marker.")) {
    if (!series.marker) return null;
    if (field === "marker.symbol")
      return chart.CHART_MARKER_SYMBOLS.some((symbol) => symbol === text2) ? { op: "marker", seriesIndex, edit: { symbol: text2 } } : null;
    return field === "marker.size" && Number.isInteger(n) && n >= 2 && n <= 72 ? { op: "marker", seriesIndex, edit: { size: n } } : null;
  }
  const analysis = series.analysis;
  if (!analysis) return null;
  if (field.startsWith("trendline."))
    return chartTrendlineFieldIntent(analysis.trendlines ?? [], seriesIndex, field, value);
  if (analysis.multipleErrorBars) return null;
  const wrap = (edit) => ({
    op: "errorBars",
    seriesIndex,
    direction: "y",
    edit
  });
  const error = analysis.errorBars;
  const count = analysis.pointCount ?? 1;
  if (field === "errorBars.type") {
    if (text2 === "none") return error ? wrap(null) : null;
    if (!ERRORS.some(([type]) => type === text2)) return null;
    return text2 === "cust" ? error?.valueType === "cust" ? null : wrap({ valueType: "cust", plus: ones(count), minus: ones(count) }) : wrap({ valueType: text2 });
  }
  if (!error) return null;
  if (field === "errorBars.cap") return wrap({ noEndCap: !value });
  if (field === "errorBars.side") {
    if (!["both", "plus", "minus"].includes(text2)) return null;
    const edit = {
      barType: text2
    };
    if (error.valueType === "cust") {
      if (text2 !== "minus" && !error.plus) edit.plus = ones(count);
      if (text2 !== "plus" && !error.minus) edit.minus = ones(count);
    }
    return wrap(edit);
  }
  if (field === "errorBars.plusValues" || field === "errorBars.minusValues") {
    if (error.valueType !== "cust") return null;
    const source = chart.chartErrorBarSourceFromText(text2, {
      pointCount: count,
      ...analysis.resolveRange ? { resolveRange: analysis.resolveRange } : {}
    });
    return source ? wrap(field === "errorBars.plusValues" ? { plus: source } : { minus: source }) : null;
  }
  return field === "errorBars.value" && Number.isFinite(n) && n >= 0 ? wrap({ value: n }) : null;
}

// src/chart/format-pane-advanced-intent.ts
var num2 = (value) => value === "" || typeof value === "boolean" || !Number.isFinite(Number(value)) ? null : Number(value);
function effectIntent(view, target, field, value) {
  const text2 = field.startsWith("text.");
  const name = text2 ? field.slice(5) : field;
  const match = /^(shadow|glow)\.(enabled|color|transparency|blur|distance|angle|radius)$/u.exec(
    name
  );
  const wrap = (edit) => text2 ? { op: "text", target, edit: { effect: edit } } : { op: "effect", target, edit };
  if (name === "softEdge.size" && !text2) {
    const n2 = num2(value);
    return n2 === null || n2 < 0 || n2 > 100 ? null : wrap(
      n2 === 0 ? { kind: "softEdge", remove: true } : { kind: "softEdge", radiusEmu: chart.chartPointsToEmu(n2) }
    );
  }
  if (!match) return void 0;
  const kind = match[1] === "shadow" ? "outerShadow" : "glow";
  const property = match[2];
  const effects = text2 ? view.text?.effects : view.effects;
  const current = match[1] === "shadow" ? effects?.shadow : effects?.glow;
  if (property === "enabled") {
    if (!value) return wrap({ kind, remove: true });
    return wrap(
      chart.chartEffectEditsFromAppearance(
        kind === "outerShadow" ? { shadow: DEFAULT_CHART_SHADOW } : { glow: DEFAULT_CHART_GLOW }
      )[0]
    );
  }
  if (property === "color") {
    const color = chart.chartDrawingColorFromHex(String(value), current?.transparency ?? 0);
    return color ? wrap(kind === "outerShadow" ? { kind, color } : { kind: "glow", color }) : null;
  }
  const n = num2(value);
  if (n === null || n < 0) return null;
  if (property === "transparency") return n <= 100 ? wrap({ kind, transparency: n }) : null;
  if (kind === "glow")
    return property === "radius" && n <= 150 ? wrap({ kind, radiusEmu: chart.chartPointsToEmu(n) }) : null;
  if (property === "angle")
    return n <= 359 ? wrap({ kind, directionAngle: Math.round(n * 6e4) }) : null;
  if (property === "blur")
    return n <= 100 ? wrap({ kind, blurRadiusEmu: chart.chartPointsToEmu(n) }) : null;
  return property === "distance" && n <= 200 ? wrap({ kind, distanceEmu: chart.chartPointsToEmu(n) }) : null;
}
function threeDIntent(view, target, field, value) {
  const properties = view.threeD ?? {};
  const text2 = String(value);
  const n = num2(value);
  const bevel = /^threeD\.bevel(Top|Bottom)(Width|Height)?$/u.exec(field);
  if (bevel) {
    const key2 = bevel[1] === "Top" ? "bevelTop" : "bevelBottom";
    const current2 = properties[key2] ?? { type: "circle", width: 6, height: 6 };
    if (!bevel[2])
      return {
        op: "threeD",
        target,
        edit: chart.chartThreeDFromAppearance({
          [key2]: text2 === "none" ? null : { ...current2, type: text2 }
        })
      };
    if (n === null || n < 0 || n > 1584) return null;
    return {
      op: "threeD",
      target,
      edit: chart.chartThreeDFromAppearance({
        [key2]: { ...current2, [bevel[2] === "Width" ? "width" : "height"]: n }
      })
    };
  }
  if (field === "threeD.material" || field === "threeD.lighting")
    return {
      op: "threeD",
      target,
      edit: chart.chartThreeDFromAppearance({
        [field === "threeD.material" ? "material" : "lighting"]: text2
      })
    };
  const size2 = /^threeD\.(depth|contour)(Color|Size)$/u.exec(field);
  if (!size2) return null;
  const key = size2[1] === "depth" ? "depth" : "contour";
  const current = properties[key] ?? { size: 0 };
  if (size2[2] === "Color")
    return chart.chartDrawingColorFromHex(text2) ? {
      op: "threeD",
      target,
      edit: chart.chartThreeDFromAppearance({ [key]: { ...current, color: text2 } })
    } : null;
  return n === null || n < 0 || n > 1584 ? null : { op: "threeD", target, edit: chart.chartThreeDFromAppearance({ [key]: { ...current, size: n } }) };
}
function textIntent(view, target, field, value) {
  const text2 = String(value);
  const n = num2(value);
  const properties = view.text ?? {};
  const wrap = (edit) => ({ op: "text", target, edit });
  if (field === "text.rotation")
    return value === "" ? wrap({ rotation: null }) : n === null || n < -90 || n > 90 ? null : wrap({ rotation: n });
  if (field === "text.anchor")
    return ["t", "ctr", "b"].includes(text2) ? wrap({ anchor: text2 }) : null;
  if (field === "text.direction")
    return ["horz", "vert", "vert270", "wordArtVert"].includes(text2) ? wrap({ direction: text2 }) : null;
  if (field === "text.fill.transparency" || field === "text.outline.transparency")
    return n === null || n < 0 || n > 100 ? null : wrap(
      field === "text.fill.transparency" ? { fillTransparency: n } : { lineTransparency: n }
    );
  const fill3 = field.startsWith("text.fill.");
  const prefix = fill3 ? "text.fill." : "text.outline.";
  const key = field.slice(prefix.length);
  if (!field.startsWith(prefix)) return null;
  const current = fill3 ? properties.fill : properties.outline;
  if (key === "kind" && text2 === "automatic") return wrap(fill3 ? { fill: null } : { line: null });
  if (key === "kind" && text2 === "none")
    return wrap(fill3 ? { fill: { kind: "none" } } : { line: { fill: { kind: "none" } } });
  if (key === "color" || key === "kind" && text2 === "solid") {
    const color = chart.chartDrawingColorFromHex(
      key === "color" ? text2 : current?.color ?? "#000000",
      current?.transparency ?? 0
    );
    return color ? wrap(
      fill3 ? { fill: { kind: "solid", color } } : { line: { fill: { kind: "solid", color } } }
    ) : null;
  }
  if (fill3 && key === "kind" && text2 === "gradient") {
    const gradient = chart.chartDrawingGradientFrom(
      properties.fill?.gradient ?? defaultPaneGradient(properties.fill?.color)
    );
    return gradient ? wrap({ fill: gradient }) : null;
  }
  if (fill3 && /^gradient(Type|Start|End|Angle)$/u.test(key)) {
    const gradient = gradientEdit(
      properties.fill?.gradient ?? defaultPaneGradient(properties.fill?.color),
      key.slice(8),
      value
    );
    const next2 = gradient && chart.chartDrawingGradientFrom(gradient);
    return next2 ? wrap({ fill: next2 }) : null;
  }
  if (!fill3 && key === "width")
    return n === null || n < 0 || n > 1584 ? null : wrap({ line: { widthEmu: chart.chartPointsToEmu(n) } });
  return null;
}
function chartAdvancedFieldIntent(view, target, field, value) {
  try {
    if (field.startsWith("text.") && !view.support.text) return null;
    if (field.startsWith("threeD.") && !view.support.threeD) return null;
    if (/^(shadow|glow|softEdge)\./u.test(field) && view.support.effects === false) return null;
    if ((field.startsWith("fill.pattern") || field === "fill.kind" && value === "pattern") && !view.support.pattern)
      return null;
    if (/^line\.(compound|join|beginArrow|endArrow)$/u.test(field) && view.support.lineDetails === false)
      return null;
    const analysis = chartAnalysisFieldIntent(view.series, target, field, value);
    if (analysis !== void 0) return analysis;
    const effect = effectIntent(view, target, field, value);
    if (effect !== void 0) return effect;
    if (field.startsWith("threeD.")) return threeDIntent(view, target, field, value);
    if (field.startsWith("text.")) return textIntent(view, target, field, value);
    if (field === "fill.kind" && value === "pattern") return { op: "pattern", target, edit: {} };
    if (field.startsWith("fill.pattern")) {
      const text2 = String(value);
      if (field === "fill.patternPreset")
        return /^[A-Za-z][A-Za-z0-9]*$/u.test(text2) ? { op: "pattern", target, edit: { preset: text2 } } : null;
      const color = chart.chartDrawingColorFromHex(text2);
      if (!color) return null;
      if (field === "fill.patternForeground")
        return { op: "pattern", target, edit: { foreground: color } };
      if (field === "fill.patternBackground")
        return { op: "pattern", target, edit: { background: color } };
      return null;
    }
    if (field === "line.width" && value === "")
      return { op: "lineOptions", target, edit: { widthEmu: null } };
    if (field === "line.compound")
      return ["sng", "dbl", "thickThin", "thinThick", "tri"].includes(String(value)) ? { op: "lineOptions", target, edit: { compound: String(value) } } : null;
    if (field === "line.join")
      return ["round", "bevel", "miter"].includes(String(value)) ? { op: "lineOptions", target, edit: { join: { kind: String(value) } } } : null;
    if (field === "line.beginArrow" || field === "line.endArrow")
      return ["none", "arrow", "triangle", "stealth", "diamond", "oval"].includes(String(value)) ? {
        op: "lineOptions",
        target,
        edit: field === "line.beginArrow" ? { headEnd: { type: String(value) } } : { tailEnd: { type: String(value) } }
      } : null;
    if (field === "series.axis")
      return target.kind === "series" && view.support.secondaryAxis && ["primary", "secondary"].includes(String(value)) ? { op: "secondaryAxis", seriesIndex: target.seriesIndex, secondary: value === "secondary" } : null;
    return void 0;
  } catch {
    return null;
  }
}

// src/chart/format-pane-fill-kinds.ts
function gradientFields(prefix, gradient) {
  const stops = gradient.stops;
  const fields = [
    {
      id: `${prefix}.gradientType`,
      kind: "select",
      label: t("gradientType", "Type"),
      value: gradient.type,
      choices: [
        choice("linear", "gradientType.linear", "Linear"),
        choice("radial", "gradientType.radial", "Radial")
      ]
    },
    {
      id: `${prefix}.gradientStart`,
      kind: "color",
      label: t("gradientStart", "Start color"),
      value: hexForInput(stops[0]?.color, "#FFFFFF")
    },
    {
      id: `${prefix}.gradientEnd`,
      kind: "color",
      label: t("gradientEnd", "End color"),
      value: hexForInput(stops[stops.length - 1]?.color)
    }
  ];
  if (gradient.type === "linear") {
    fields.push({
      id: `${prefix}.gradientAngle`,
      kind: "number",
      label: t("angle", "Angle"),
      value: Math.round(gradient.angle ?? 0),
      min: 0,
      max: 359,
      step: 1,
      unit: "\xB0"
    });
  }
  return fields;
}
function patternFields(pattern, presets) {
  return [
    {
      id: "fill.patternPreset",
      kind: "select",
      label: t("pattern", "Pattern"),
      value: pattern.preset,
      choices: [...presets]
    },
    {
      id: "fill.patternForeground",
      kind: "color",
      label: t("foreground", "Foreground"),
      value: hexForInput(pattern.foreground)
    },
    {
      id: "fill.patternBackground",
      kind: "color",
      label: t("background", "Background"),
      value: hexForInput(pattern.background, "#FFFFFF")
    }
  ];
}
var DEFAULT_CHART_TEXTURE = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAABoUlEQVR42j3S504CQRQF4Hn/19BojCUxMYiiomIBFKmCIh1sgL389sMxJpPZnXPvKXd2QyW70qlt37UOn0f5m/Jmq5L8HJcm/dN2dev25mA6yObSc+PeSa++E6vhvp2xvPUbu3atjmpozdIGGpyWhQwPHhYHBzU7zvB6l+3wOo3sJRpqgwQHYi+3Z93LFJSqAj0ZRIJoeL07Z/7n8DTMqT12j9vVzZjn/eFi1Nx/6BzpsKMRZt5vpIgG7F59Ow4QTY2I/z2toL3dF3DKp8t0NTAMylRRo7DEuuPccub35+GcaX08FqkEA+izWHGnhKAsAO14y/bB1R5cTyDjTI+7s0itSgIBrhUHAneN5IGBarOUiMMVMoscBCVGwmXIgyAnOXPW8msB9WtSbhTW+ZgEEyK0DCS18jGSLxPB0Kklncmz06Gbkr7I91I8XlICCsJ5NrTEatjcoZpI0KvmViVUjbdnEllm1wr1ackIKrpUo+aemgHscBeKz9wK8REHRTNWHFckO3L8ZZjQnf0av//P7B7PDxf+/2o1IA4HNEeiGij+AIB5gfnxhkAIAAAAAElFTkSuQmCC";
function pictureFields(picture) {
  const fields = [
    {
      id: "fill.picture",
      kind: "file",
      label: t("pictureSource", "Picture source"),
      accept: "image/png,image/jpeg,image/gif,image/bmp",
      button: t("insertPicture", "Insert..."),
      value: Boolean(picture?.src || picture?.relId)
    }
  ];
  if (picture?.src || picture?.relId) {
    fields.push(
      {
        id: "fill.pictureTransparency",
        kind: "number",
        label: t("transparency", "Transparency"),
        value: Math.round(picture.transparency ?? 0),
        min: 0,
        max: 100,
        step: 1,
        unit: "%"
      },
      {
        id: "fill.pictureTile",
        kind: "checkbox",
        label: t("pictureTile", "Tile picture as texture"),
        value: Boolean(picture.tile)
      }
    );
  }
  return fields;
}
var number = (value) => {
  if (value === "" || typeof value === "boolean") return null;
  const n = typeof value === "number" ? value : Number(value);
  return Number.isFinite(n) ? n : null;
};
function drawingColorFromHex(hex, transparency4 = 0) {
  return chart.chartDrawingColorFromHex(hex, transparency4);
}
function drawingGradientFrom(gradient) {
  return chart.chartDrawingGradientFrom(gradient);
}
function defaultPaneGradient(color = "#4472C4") {
  return {
    type: "linear",
    angle: 90,
    stops: [
      { color, position: 0 },
      { color: "#FFFFFF", position: 100 }
    ]
  };
}
var GRADIENT = /^(fill|line)\.gradient(Type|Start|End|Angle)$/u;
function gradientEdit(current, part, value) {
  const stops = current.stops.map((stop) => ({ ...stop }));
  switch (part) {
    case "Type":
      return value === "linear" || value === "radial" ? { ...current, type: value, stops } : null;
    case "Start":
    case "End": {
      const stop = part === "Start" ? stops[0] : stops[stops.length - 1];
      if (!stop || !drawingColorFromHex(String(value))) return null;
      stop.color = String(value);
      return { ...current, stops };
    }
    default: {
      const n = number(value);
      return n === null ? null : { ...current, stops, angle: (n % 360 + 360) % 360 };
    }
  }
}
function paintIntent(view, target, field, value) {
  const n = number(value);
  const text2 = String(value);
  const gradient = GRADIENT.exec(field);
  if (gradient) {
    const paint = gradient[1] === "fill" ? view.fill : view.line;
    const next2 = gradientEdit(
      paint.gradient ?? defaultPaneGradient(paint.color),
      gradient[2],
      value
    );
    const fill3 = next2 && drawingGradientFrom(next2);
    if (!fill3) return null;
    return gradient[1] === "fill" ? { op: "fill", target, fill: fill3 } : { op: "line", target, line: { fill: fill3 }, merge: true };
  }
  switch (field) {
    case "fill.kind": {
      if (text2 === "none") return { op: "fill", target, fill: { kind: "none" } };
      if (text2 === "automatic") return { op: "fill", target, fill: void 0 };
      if (text2 === "solid") {
        const color = drawingColorFromHex(view.fill.color ?? "#4472C4", view.fill.transparency);
        return color && { op: "fill", target, fill: { kind: "solid", color } };
      }
      if (text2 === "gradient") {
        const fill3 = drawingGradientFrom(
          view.fill.gradient ?? defaultPaneGradient(view.fill.color)
        );
        return fill3 && { op: "fill", target, fill: fill3 };
      }
      if (text2 === "picture")
        return !view.support.picture || view.fill.kind === "picture" ? null : { op: "picture", target, edit: { src: DEFAULT_CHART_TEXTURE, tile: true } };
      return null;
    }
    case "fill.picture":
      return view.support.picture && text2.startsWith("data:image/") ? {
        op: "picture",
        target,
        edit: { src: text2, tile: Boolean(view.fill.picture?.tile) }
      } : null;
    case "fill.pictureTile":
      return view.support.picture && view.fill.kind === "picture" ? { op: "picture", target, edit: { tile: Boolean(value) } } : null;
    case "fill.pictureTransparency":
      return !view.support.picture || view.fill.kind !== "picture" || n === null || n < 0 || n > 100 ? null : { op: "picture", target, edit: { transparency: n } };
    case "fill.color": {
      const color = drawingColorFromHex(text2, view.fill.transparency);
      return color && { op: "fill", target, fill: { kind: "solid", color } };
    }
    case "fill.transparency":
    case "line.transparency":
      return n === null || n < 0 || n > 100 ? null : {
        op: "transparency",
        target,
        paint: field === "fill.transparency" ? "fill" : "line",
        percent: n
      };
    case "line.kind": {
      if (text2 === "none")
        return { op: "line", target, line: { fill: { kind: "none" } }, merge: true };
      if (text2 === "automatic") return { op: "line", target, line: void 0 };
      if (text2 === "solid") {
        const color = drawingColorFromHex(view.line.color ?? "#000000", view.line.transparency);
        return color && { op: "line", target, line: { fill: { kind: "solid", color } }, merge: true };
      }
      if (text2 === "gradient") {
        const fill3 = drawingGradientFrom(
          view.line.gradient ?? defaultPaneGradient(view.line.color)
        );
        return fill3 && { op: "line", target, line: { fill: fill3 }, merge: true };
      }
      return null;
    }
    case "line.color": {
      const color = drawingColorFromHex(text2, view.line.transparency);
      return color && { op: "line", target, line: { fill: { kind: "solid", color } }, merge: true };
    }
    case "line.width":
      return n === null || n < 0 || n > 1584 ? null : { op: "line", target, line: { widthEmu: Math.round(n * 12700) }, merge: true };
    case "line.dash":
      return { op: "line", target, line: { dash: text2 }, merge: true };
    case "line.cap":
      return { op: "line", target, line: { cap: text2 }, merge: true };
    default:
      return null;
  }
}
var DISPLAY_UNITS = /* @__PURE__ */ new Set([
  "hundreds",
  "thousands",
  "tenThousands",
  "hundredThousands",
  "millions",
  "tenMillions",
  "hundredMillions",
  "billions",
  "trillions"
]);
var one = (key, value) => {
  const edit = {};
  edit[key] = value;
  return edit;
};
function axisEdit(field, value) {
  const n = number(value);
  const text2 = String(value);
  switch (field) {
    case "axis.title":
      return { title: text2 };
    case "axis.numberFormatSourceLinked":
      return { numberFormatSourceLinked: Boolean(value) };
    case "axis.baseTimeUnit":
    case "axis.majorTimeUnit":
    case "axis.minorTimeUnit": {
      const key = field.slice(5);
      return text2 === "" ? { [key]: null } : ["days", "months", "years"].includes(text2) ? { [key]: text2 } : null;
    }
    case "axis.min":
    case "axis.max": {
      const key = field === "axis.min" ? "min" : "max";
      return value === "" ? one(key, null) : n === null ? null : one(key, n);
    }
    case "axis.majorUnit":
    case "axis.minorUnit": {
      const key = field === "axis.majorUnit" ? "majorUnit" : "minorUnit";
      if (value === "") return one(key, null);
      return n === null || n <= 0 ? null : one(key, n);
    }
    case "axis.crosses":
      return text2 === "autoZero" || text2 === "min" || text2 === "max" ? { crosses: text2 } : text2 === "value" ? { crosses: 0 } : null;
    case "axis.crossesAt":
      return n === null ? null : { crosses: n };
    case "axis.displayUnits":
      return text2 === "none" ? { displayUnits: null } : DISPLAY_UNITS.has(text2) ? { displayUnits: text2 } : null;
    case "axis.logScale":
      return { logBase: value ? 10 : null };
    case "axis.logBase":
      return n === null || n < 2 || n > 1e3 ? null : { logBase: n };
    case "axis.reverseOrder":
      return { reverse: Boolean(value) };
    case "axis.majorTickMark":
    case "axis.minorTickMark":
      return text2 === "none" || text2 === "in" || text2 === "out" || text2 === "cross" ? one(field === "axis.majorTickMark" ? "majorTickMark" : "minorTickMark", text2) : null;
    case "axis.tickLabelPosition":
      return text2 === "nextTo" || text2 === "high" || text2 === "low" || text2 === "none" ? { tickLabelPosition: text2 } : null;
    case "axis.numberFormat":
      return { numberFormat: text2.trim() };
    default:
      return null;
  }
}
var LABEL_SWITCHES = {
  "labels.showSeriesName": "showSeriesName",
  "labels.showCategory": "showCategoryName",
  "labels.showValue": "showValue",
  "labels.showPercent": "showPercent",
  "labels.showLegendKey": "showLegendKey"
};
var SPACING = {
  "series.gapWidth": ["gapWidth", 0, 500],
  "series.overlap": ["overlap", -100, 100],
  "series.firstSliceAngle": ["firstSliceAngle", 0, 360],
  "series.holeSize": ["holeSize", 10, 90]
};
function chartFormatFieldIntent(view, target, field, value) {
  const advanced = chartAdvancedFieldIntent(view, target, field, value);
  if (advanced !== void 0) return advanced;
  if (field.startsWith("fill.") || field.startsWith("line."))
    return paintIntent(view, target, field, value);
  if (field.startsWith("axis.")) {
    if (target.kind !== "axis") return null;
    const edit = axisEdit(field, value);
    return edit && { op: "axis", axisIndex: target.axisIndex, edit };
  }
  if (field === "legend.position")
    return ["t", "b", "l", "r", "tr"].includes(String(value)) ? { op: "legend", edit: { position: String(value) } } : null;
  if (field === "legend.noOverlap") return { op: "legend", edit: { overlay: !value } };
  if (field.startsWith("labels.") && target.kind === "dataLabels") {
    const seriesIndex = target.seriesIndex;
    const scope = seriesIndex === void 0 ? {} : { seriesIndex };
    const key = LABEL_SWITCHES[field];
    if (key) {
      const edit = {};
      edit[key] = Boolean(value);
      return { op: "dataLabels", ...scope, edit };
    }
    return field === "labels.position" && value !== "" ? { op: "dataLabels", ...scope, edit: { position: String(value) } } : null;
  }
  const spacing = SPACING[field];
  if (spacing && target.kind === "series") {
    const n = number(value);
    const [key, min, max] = spacing;
    if (n === null || !Number.isInteger(n) || n < min || n > max) return null;
    const edit = {};
    edit[key] = n;
    return { op: "groupOptions", seriesIndex: target.seriesIndex, edit };
  }
  return null;
}

// src/chart/format-pane-fill-line.ts
var DASHES = [
  ["solid", "Solid"],
  ["sysDot", "Round Dot"],
  ["sysDash", "Square Dot"],
  ["dash", "Dash"],
  ["dashDot", "Dash Dot"],
  ["lgDash", "Long Dash"],
  ["lgDashDot", "Long Dash Dot"],
  ["lgDashDotDot", "Long Dash Dot Dot"]
];
var COMPOUNDS = [
  ["sng", "Single"],
  ["dbl", "Double"],
  ["thickThin", "Thick Thin"],
  ["thinThick", "Thin Thick"],
  ["tri", "Triple"]
];
var CAPS = [
  ["flat", "Flat"],
  ["sq", "Square"],
  ["rnd", "Round"]
];
var JOINS = [
  ["round", "Round"],
  ["bevel", "Bevel"],
  ["miter", "Miter"]
];
var ARROWS = [
  ["none", "None"],
  ["arrow", "Open Arrow"],
  ["triangle", "Arrow"],
  ["stealth", "Stealth Arrow"],
  ["diamond", "Diamond Arrow"],
  ["oval", "Oval Arrow"]
];
var choices = (prefix, list2) => list2.map(([value, label]) => choice(value, `${prefix}.${value}`, label));
function fillSection(view, source) {
  if (!view.support.fill) {
    return void 0;
  }
  if (source.slots?.fill) {
    return { id: "fill", title: t("section.fill", "Fill"), fields: [], slot: source.slots.fill };
  }
  const kind = view.fill.kind;
  const presets = source.patternPresets ?? [];
  const support = view.support;
  const section = {
    id: "fill",
    title: t("section.fill", "Fill"),
    fields: [
      {
        id: "fill.kind",
        kind: "radio",
        label: t("section.fill", "Fill"),
        value: kind,
        choices: [
          choice("none", "fill.none", "No fill"),
          choice("solid", "fill.solid", "Solid fill"),
          ...support.gradient ? [choice("gradient", "fill.gradient", "Gradient fill")] : [],
          ...support.picture ? [choice("picture", "fill.picture", "Picture or texture fill")] : [],
          ...support.pattern && presets.length > 0 ? [choice("pattern", "fill.pattern", "Pattern fill")] : [],
          choice("automatic", "fill.automatic", "Automatic")
        ]
      }
    ]
  };
  if (kind === "solid") {
    section.fields.push(
      {
        id: "fill.color",
        kind: "color",
        label: t("color", "Color"),
        value: hexForInput(view.fill.color)
      },
      {
        id: "fill.transparency",
        kind: "number",
        label: t("transparency", "Transparency"),
        value: pct(view.fill.transparency),
        min: 0,
        max: 100,
        step: 1,
        unit: "%"
      }
    );
  } else if (kind === "gradient" && view.fill.gradient) {
    section.fields.push(...gradientFields("fill", view.fill.gradient));
  } else if (kind === "pattern" && view.fill.pattern) {
    section.fields.push(...patternFields(view.fill.pattern, presets));
  } else if (kind === "picture") {
    section.fields.push(...pictureFields(view.fill.picture));
  }
  return section;
}
function lineSection(view, target) {
  const isLine = !view.support.fill;
  const line = view.line;
  const details = view.support.lineDetails !== false;
  const section = {
    id: "line",
    title: isLine ? t("section.line", "Line") : t("section.border", "Border"),
    fields: [
      {
        id: "line.kind",
        kind: "radio",
        label: isLine ? t("section.line", "Line") : t("section.border", "Border"),
        value: line.kind,
        choices: [
          choice("none", "line.none", "No line"),
          choice("solid", "line.solid", "Solid line"),
          ...details ? [choice("gradient", "line.gradient", "Gradient line")] : [],
          choice("automatic", "fill.automatic", "Automatic")
        ]
      }
    ]
  };
  if (line.kind === "none") {
    return section;
  }
  if (line.kind === "solid") {
    section.fields.push(
      {
        id: "line.color",
        kind: "color",
        label: t("color", "Color"),
        value: hexForInput(line.color)
      },
      {
        id: "line.transparency",
        kind: "number",
        label: t("transparency", "Transparency"),
        value: pct(line.transparency),
        min: 0,
        max: 100,
        step: 1,
        unit: "%"
      }
    );
  } else if (line.kind === "gradient" && line.gradient) {
    section.fields.push(...gradientFields("line", line.gradient));
  }
  section.fields.push({
    id: "line.width",
    kind: "number",
    label: t("width", "Width"),
    value: line.width ?? "",
    min: 0,
    max: 1584,
    step: 0.25,
    unit: "pt",
    auto: true
  });
  if (details) {
    section.fields.push({
      id: "line.compound",
      kind: "select",
      label: t("compound", "Compound type"),
      value: line.compound ?? "sng",
      choices: choices("compound", COMPOUNDS)
    });
  }
  section.fields.push(
    {
      id: "line.dash",
      kind: "select",
      label: t("dash", "Dash type"),
      value: line.dash ?? "solid",
      choices: choices("dash", DASHES)
    },
    {
      id: "line.cap",
      kind: "select",
      label: t("cap", "Cap type"),
      value: line.cap ?? "flat",
      choices: choices("cap", CAPS)
    }
  );
  if (!details) {
    return section;
  }
  section.fields.push({
    id: "line.join",
    kind: "select",
    label: t("join", "Join type"),
    value: line.join ?? "round",
    choices: choices("join", JOINS)
  });
  if (isLine || target.kind === "axis") {
    section.fields.push(
      {
        id: "line.beginArrow",
        kind: "select",
        label: t("beginArrow", "Begin Arrow type"),
        value: line.beginArrow ?? "none",
        choices: choices("arrow", ARROWS)
      },
      {
        id: "line.endArrow",
        kind: "select",
        label: t("endArrow", "End Arrow type"),
        value: line.endArrow ?? "none",
        choices: choices("arrow", ARROWS)
      }
    );
  }
  return section;
}
function fillLineSections(view, target, source = {}) {
  const fill3 = fillSection(view, source);
  const line = view.support.line === false ? [] : [lineSection(view, target)];
  return [...fill3 ? [fill3] : [], ...line];
}

// src/chart/format-pane-axis.ts
var auto = (id, key, fallback, value, extra = {}) => ({
  id,
  kind: "number",
  label: t(key, fallback),
  value: value ?? "",
  auto: true,
  ...extra
});
var TICKS = [
  ["none", "None"],
  ["in", "Inside"],
  ["out", "Outside"],
  ["cross", "Cross"]
];
var tickChoices = () => TICKS.map(([value, label]) => choice(value, `tick.${value}`, label));
function axisOptions(axis) {
  const value = axis.kind === "val" || axis.kind === "date";
  const fields = [];
  if (axis.title !== void 0)
    fields.push({
      id: "axis.title",
      kind: "text",
      label: t("axis.title", "Axis title"),
      value: axis.title
    });
  if (axis.timeUnitsEditable)
    for (const [key, fallback] of [
      ["baseTimeUnit", "Base unit"],
      ["majorTimeUnit", "Major time unit"],
      ["minorTimeUnit", "Minor time unit"]
    ])
      fields.push({
        id: `axis.${key}`,
        kind: "select",
        label: t(`axis.${key}`, fallback),
        value: axis[key] ?? "",
        choices: [
          choice("", "automatic", "Auto"),
          choice("days", "axis.days", "Days"),
          choice("months", "axis.months", "Months"),
          choice("years", "axis.years", "Years")
        ]
      });
  if (value) {
    fields.push(
      auto("axis.min", "minimum", "Minimum", axis.min),
      auto("axis.max", "maximum", "Maximum", axis.max),
      auto("axis.majorUnit", "majorUnit", "Major unit", axis.majorUnit, { min: 0 }),
      auto("axis.minorUnit", "minorUnit", "Minor unit", axis.minorUnit, { min: 0 })
    );
  }
  const crosses = axis.crossesAt !== void 0 ? "value" : axis.crosses ?? "autoZero";
  fields.push({
    id: "axis.crosses",
    kind: "select",
    label: value ? t("crossesValue", "Horizontal axis crosses") : t("crossesCategory", "Vertical axis crosses"),
    value: crosses,
    choices: [
      choice("autoZero", "crosses.auto", "Automatic"),
      choice("min", "crosses.min", "At minimum"),
      choice("max", "crosses.max", "At maximum"),
      choice("value", "crosses.value", "At value")
    ]
  });
  if (crosses === "value") {
    fields.push({
      id: "axis.crossesAt",
      kind: "number",
      label: t("crossesAt", "Axis value"),
      value: axis.crossesAt ?? 0
    });
  }
  if (axis.kind === "val") {
    fields.push(
      {
        id: "axis.displayUnits",
        kind: "select",
        label: t("displayUnits", "Display units"),
        value: axis.displayUnits ?? "none",
        choices: [
          choice("none", "units.none", "None"),
          choice("hundreds", "units.hundreds", "Hundreds"),
          choice("thousands", "units.thousands", "Thousands"),
          choice("tenThousands", "units.tenThousands", "Ten Thousands"),
          choice("hundredThousands", "units.hundredThousands", "Hundred Thousands"),
          choice("millions", "units.millions", "Millions"),
          choice("tenMillions", "units.tenMillions", "Ten Millions"),
          choice("hundredMillions", "units.hundredMillions", "Hundred Millions"),
          choice("billions", "units.billions", "Billions"),
          choice("trillions", "units.trillions", "Trillions")
        ]
      },
      {
        id: "axis.logScale",
        kind: "checkbox",
        label: t("logScale", "Logarithmic scale"),
        value: Boolean(axis.logScale)
      }
    );
    if (axis.logScale) {
      fields.push({
        id: "axis.logBase",
        kind: "number",
        label: t("logBase", "Base"),
        value: axis.logBase ?? 10,
        min: 2,
        max: 1e3,
        step: 1
      });
    }
  }
  fields.push({
    id: "axis.reverseOrder",
    kind: "checkbox",
    label: value ? t("reverseValues", "Values in reverse order") : t("reverseCategories", "Categories in reverse order"),
    value: axis.reverse
  });
  return [
    { id: "axisOptions", title: t("section.axisOptions", "Axis Options"), fields },
    {
      id: "tickMarks",
      title: t("section.tickMarks", "Tick Marks"),
      fields: [
        {
          id: "axis.majorTickMark",
          kind: "select",
          label: t("majorTick", "Major type"),
          value: axis.majorTickMark ?? "out",
          choices: tickChoices()
        },
        {
          id: "axis.minorTickMark",
          kind: "select",
          label: t("minorTick", "Minor type"),
          value: axis.minorTickMark ?? "none",
          choices: tickChoices()
        }
      ]
    },
    {
      id: "labels",
      title: t("section.labels", "Labels"),
      fields: [
        {
          id: "axis.tickLabelPosition",
          kind: "select",
          label: t("labelPosition", "Label Position"),
          value: axis.tickLabelPosition ?? "nextTo",
          choices: [
            choice("nextTo", "labelPos.nextTo", "Next to Axis"),
            choice("high", "labelPos.high", "High"),
            choice("low", "labelPos.low", "Low"),
            choice("none", "labelPos.none", "None")
          ]
        }
      ]
    },
    {
      id: "number",
      title: t("section.number", "Number"),
      fields: [
        {
          id: "axis.numberFormat",
          kind: "text",
          label: t("formatCode", "Format Code"),
          value: axis.numberFormat ?? ""
        },
        ...axis.numberFormatSourceLinked === void 0 ? [] : [
          {
            id: "axis.numberFormatSourceLinked",
            kind: "checkbox",
            label: t("axis.linkedFormat", "Linked to source"),
            value: axis.numberFormatSourceLinked
          }
        ]
      ]
    }
  ];
}

// src/chart/format-pane-options.ts
var pctField = (id, key, fallback, value, min, max, unit = "%", slider2 = false) => ({
  id,
  kind: "number",
  label: t(key, fallback),
  value,
  min,
  max,
  step: 1,
  unit,
  ...slider2 ? { slider: slider2 } : {}
});
function seriesOptions(series) {
  const type = series.chartType;
  const sliders = Boolean(series.sliders);
  const fields = [];
  if (series.secondaryAxis !== void 0) {
    fields.push({
      id: "series.axis",
      kind: "radio",
      label: t("plotSeriesOn", "Plot Series On"),
      value: series.secondaryAxis ? "secondary" : "primary",
      choices: [
        choice("primary", "axis.primary", "Primary Axis"),
        choice("secondary", "axis.secondary", "Secondary Axis")
      ]
    });
  }
  if (type === "bar" || type === "bar3D") {
    if (type === "bar") {
      fields.push(
        pctField(
          "series.overlap",
          "seriesOverlap",
          "Series Overlap",
          series.overlap ?? 0,
          -100,
          100,
          "%",
          sliders
        )
      );
    }
    fields.push(
      pctField(
        "series.gapWidth",
        "gapWidth",
        "Gap Width",
        series.gapWidth ?? 150,
        0,
        500,
        "%",
        sliders
      )
    );
  } else if (type === "pie" || type === "pie3D" || type === "doughnut") {
    fields.push(
      pctField(
        "series.firstSliceAngle",
        "firstSliceAngle",
        "Angle of first slice",
        series.firstSliceAngle ?? 0,
        0,
        360,
        "\xB0"
      )
    );
    if (type === "doughnut") {
      fields.push(
        pctField(
          "series.holeSize",
          "holeSize",
          "Doughnut Hole Size",
          series.holeSize ?? 50,
          10,
          90
        )
      );
    }
  } else if (type === "ofPie") {
    fields.push(
      pctField("series.gapWidth", "gapWidth", "Gap Width", series.gapWidth ?? 100, 0, 500)
    );
  }
  const section = {
    id: "seriesOptions",
    title: t("section.seriesOptions", "Series Options"),
    fields
  };
  if (fields.length === 0) {
    section.note = t("noSeriesOptions", "This chart type has no series spacing options");
  }
  return [section];
}
function legendOptions(legend) {
  const fields = [
    {
      id: "legend.position",
      kind: "radio",
      label: t("legendPosition", "Legend Position"),
      value: legend.position ?? "r",
      choices: [
        choice("t", "legendPos.top", "Top"),
        choice("b", "legendPos.bottom", "Bottom"),
        choice("l", "legendPos.left", "Left"),
        choice("r", "legendPos.right", "Right"),
        choice("tr", "legendPos.topRight", "Top Right")
      ]
    }
  ];
  if (legend.overlaySupported !== false) {
    fields.push({
      id: "legend.noOverlap",
      kind: "checkbox",
      label: t("legendNoOverlap", "Show the legend without overlapping the chart"),
      value: legend.overlay === false
    });
  }
  return [{ id: "legendOptions", title: t("section.legendOptions", "Legend Options"), fields }];
}
function labelPositions(type) {
  if (type === "pie" || type === "pie3D" || type === "ofPie") {
    return [
      ["ctr", "center", "Center"],
      ["inEnd", "insideEnd", "Inside End"],
      ["outEnd", "outsideEnd", "Outside End"],
      ["bestFit", "bestFit", "Best Fit"]
    ];
  }
  if (type === "bar") {
    return [
      ["ctr", "center", "Center"],
      ["inEnd", "insideEnd", "Inside End"],
      ["inBase", "insideBase", "Inside Base"],
      ["outEnd", "outsideEnd", "Outside End"]
    ];
  }
  if (type === "line" || type === "scatter" || type === "bubble") {
    return [
      ["ctr", "center", "Center"],
      ["l", "left", "Left"],
      ["r", "right", "Right"],
      ["t", "above", "Above"],
      ["b", "below", "Below"]
    ];
  }
  return [];
}
function labelOptions(labels) {
  const check = (id, key, fallback, value) => ({
    id,
    kind: "checkbox",
    label: t(key, fallback),
    value: Boolean(value)
  });
  const fields = [
    check("labels.showSeriesName", "labelSeriesName", "Series Name", labels.showSeriesName),
    check("labels.showCategory", "labelCategoryName", "Category Name", labels.showCategory),
    check("labels.showValue", "labelValue", "Value", labels.showValue)
  ];
  const type = labels.chartType;
  if (type === "pie" || type === "pie3D" || type === "doughnut" || type === "ofPie") {
    fields.push(check("labels.showPercent", "labelPercentage", "Percentage", labels.showPercent));
  }
  fields.push(check("labels.showLegendKey", "labelLegendKey", "Legend key", labels.showLegendKey));
  const accepted = labels.positions;
  const positions = labelPositions(type).filter(
    ([value]) => accepted === void 0 || accepted.includes(value)
  );
  if (positions.length > 0) {
    fields.push({
      id: "labels.position",
      kind: "radio",
      label: t("labelPosition", "Label Position"),
      value: labels.position ?? "",
      choices: positions.map(
        ([value, key, fallback]) => choice(value, `dataLabelPos.${key}`, fallback)
      )
    });
  }
  const note = labels.seriesScoped ? t("labelsOneSeries", "Label options apply to this series only") : t("labelsAllSeries", "Label options apply to every series");
  return [{ id: "labelOptions", title: t("section.labelOptions", "Label Options"), fields, note }];
}
function optionsSections(source, target) {
  switch (target.kind) {
    case "series": {
      const view = source.seriesOptions?.(target.seriesIndex);
      return view && [...seriesOptions(view), ...chartAnalysisSections(view)];
    }
    case "axis": {
      const view = source.axisOptions?.(target.axisIndex);
      return view && axisOptions(view);
    }
    case "legend": {
      const view = source.legendOptions?.();
      return view && legendOptions(view);
    }
    case "dataLabels": {
      const view = source.labelOptions?.(target.seriesIndex);
      return view && labelOptions(view);
    }
    default:
      return void 0;
  }
}
var text = (key, fallback, params) => params ? { ...t(key, fallback), params } : t(key, fallback);
function axisCaption(info) {
  if (!info) return text("target.axis", "Axis");
  if (info.kind === "ser") return text("target.depthAxis", "Depth (Series) Axis");
  const value = info.kind === "val";
  const orientation = info.vertical ? "Vertical" : "Horizontal";
  const id = info.secondary ? `secondary${orientation}` : orientation.toLowerCase();
  const english = `${info.secondary ? "Secondary " : ""}${orientation} (${value ? "Value" : "Category"}) Axis`;
  return text(`target.axis.${id}${value ? "Value" : "Category"}`, english);
}
function chartFormatTargetLabel(target, describe) {
  switch (target.kind) {
    case "plotArea":
      return text("target.plotArea", "Plot Area");
    case "title":
      return text("target.title", "Chart Title");
    case "legend":
      return text("target.legend", "Legend");
    case "axis":
      return axisCaption(describe.axis(target.axisIndex));
    case "majorGridlines":
    case "minorGridlines": {
      const major = target.kind === "majorGridlines";
      return {
        ...text(
          major ? "target.majorGridlines" : "target.minorGridlines",
          major ? "{{axis}} Major Gridlines" : "{{axis}} Minor Gridlines"
        ),
        paramTexts: { axis: axisCaption(describe.axis(target.axisIndex)) }
      };
    }
    case "series":
      return text("target.series", 'Series "{{name}}"', {
        name: describe.seriesName(target.seriesIndex)
      });
    case "dataLabels":
      return target.seriesIndex === void 0 ? text("target.dataLabels", "Data Labels") : text("target.seriesDataLabels", 'Series "{{name}}" Data Labels', {
        name: describe.seriesName(target.seriesIndex)
      });
    default:
      return text("target.chartArea", "Chart Area");
  }
}
function chartFormatPaneTitle(target) {
  switch (target.kind) {
    case "plotArea":
      return text("title.plotArea", "Format Plot Area");
    case "title":
      return text("title.title", "Format Chart Title");
    case "legend":
      return text("title.legend", "Format Legend");
    case "axis":
      return text("title.axis", "Format Axis");
    case "majorGridlines":
      return text("title.majorGridlines", "Format Major Gridlines");
    case "minorGridlines":
      return text("title.minorGridlines", "Format Minor Gridlines");
    case "series":
      return text("title.series", "Format Data Series");
    case "dataLabels":
      return text("title.dataLabels", "Format Data Labels");
    default:
      return text("title.chartArea", "Format Chart Area");
  }
}
function chartFormatTargetOptions(targets, describe) {
  return targets.map((target) => ({
    key: chart.chartFormatTargetKey(target),
    target,
    label: chartFormatTargetLabel(target, describe)
  }));
}
var CHART_AREA_TARGET = {
  key: "chartArea",
  target: { kind: "chartArea" },
  label: text("target.chartArea", "Chart Area")
};

// src/chart/format-pane-text.ts
function chartTextTabs() {
  return [
    { id: "textFill", label: t("tab.textFill", "Text Fill & Outline") },
    { id: "textEffects", label: t("tab.textEffects", "Text Effects") },
    { id: "textBox", label: t("tab.textBox", "Textbox") }
  ];
}
var transparency = (id, value) => ({
  id,
  kind: "number",
  label: t("transparency", "Transparency"),
  value: pct(value),
  min: 0,
  max: 100,
  step: 1,
  unit: "%"
});
function textFillSections(text2) {
  const fill3 = text2.fill ?? { kind: "automatic" };
  const fillSection2 = {
    id: "textFill",
    title: t("section.textFill", "Text Fill"),
    fields: [
      {
        id: "text.fill.kind",
        kind: "radio",
        label: t("section.textFill", "Text Fill"),
        value: fill3.kind,
        choices: [
          choice("none", "fill.none", "No fill"),
          choice("solid", "fill.solid", "Solid fill"),
          choice("gradient", "fill.gradient", "Gradient fill"),
          choice("automatic", "fill.automatic", "Automatic")
        ]
      }
    ]
  };
  if (fill3.kind === "solid") {
    fillSection2.fields.push(
      {
        id: "text.fill.color",
        kind: "color",
        label: t("color", "Color"),
        value: hexForInput(fill3.color)
      },
      transparency("text.fill.transparency", fill3.transparency)
    );
  } else if (fill3.kind === "gradient" && fill3.gradient) {
    fillSection2.fields.push(...gradientFields("text.fill", fill3.gradient));
  }
  const outline = text2.outline ?? { kind: "automatic" };
  const outlineSection = {
    id: "textOutline",
    title: t("section.textOutline", "Text Outline"),
    fields: [
      {
        id: "text.outline.kind",
        kind: "radio",
        label: t("section.textOutline", "Text Outline"),
        value: outline.kind,
        choices: [
          choice("none", "line.none", "No line"),
          choice("solid", "line.solid", "Solid line"),
          choice("automatic", "fill.automatic", "Automatic")
        ]
      }
    ]
  };
  if (outline.kind === "solid") {
    outlineSection.fields.push(
      {
        id: "text.outline.color",
        kind: "color",
        label: t("color", "Color"),
        value: hexForInput(outline.color)
      },
      transparency("text.outline.transparency", outline.transparency),
      {
        id: "text.outline.width",
        kind: "number",
        label: t("width", "Width"),
        value: outline.width ?? 0.75,
        min: 0,
        max: 1584,
        step: 0.25,
        unit: "pt"
      }
    );
  }
  return [fillSection2, outlineSection];
}
function textBoxSection(text2) {
  return {
    id: "textBox",
    title: t("section.textBox", "Text Box"),
    fields: [
      {
        id: "text.anchor",
        kind: "select",
        label: t("verticalAlignment", "Vertical alignment"),
        value: text2.anchor ?? "ctr",
        choices: [
          choice("t", "anchor.top", "Top"),
          choice("ctr", "anchor.middle", "Middle"),
          choice("b", "anchor.bottom", "Bottom")
        ]
      },
      {
        id: "text.direction",
        kind: "select",
        label: t("textDirection", "Text direction"),
        value: text2.direction ?? "horz",
        choices: [
          choice("horz", "direction.horizontal", "Horizontal"),
          choice("vert", "direction.rotate90", "Rotate all text 90\xB0"),
          choice("vert270", "direction.rotate270", "Rotate all text 270\xB0"),
          choice("wordArtVert", "direction.stacked", "Stacked")
        ]
      },
      {
        id: "text.rotation",
        kind: "number",
        label: t("customAngle", "Custom angle"),
        value: text2.rotation ?? "",
        min: -90,
        max: 90,
        step: 1,
        unit: "\xB0",
        auto: true
      }
    ]
  };
}
function textOptionsSections(text2, tab) {
  if (tab === "textEffects") {
    return [shadowSection("text.", text2.effects?.shadow), glowSection("text.", text2.effects?.glow)];
  }
  return tab === "textBox" ? [textBoxSection(text2)] : textFillSections(text2);
}

// src/chart/format-pane-model.ts
function resolveChartFormatSourceTarget(source, key) {
  const match = key ? source?.targets.find((option) => option.key === key) : void 0;
  return match ?? (key ? source?.resolve?.(key) : void 0) ?? source?.targets[0] ?? CHART_AREA_TARGET;
}
var hasText = (view) => view.support.text && view.text !== void 0;
var hasEffects = (view) => view.support.effects !== false && view.effects !== void 0;
function optionsLabel(target) {
  switch (target.kind) {
    case "series":
      return t("tab.seriesOptions", "Series Options");
    case "axis":
      return t("tab.axisOptions", "Axis Options");
    case "legend":
      return t("tab.legendOptions", "Legend Options");
    default:
      return t("tab.labelOptions", "Label Options");
  }
}
function chartFormatSourceTabs(source, target, mode = "chart") {
  const view = source.element(target);
  if (mode === "text" && hasText(view)) return chartTextTabs();
  const tabs = [{ id: "fillLine", label: t("tab.fillLine", "Fill & Line") }];
  if (hasEffects(view)) tabs.push({ id: "effects", label: t("tab.effects", "Effects") });
  if (optionsSections(source, target)) tabs.push({ id: "options", label: optionsLabel(target) });
  return tabs;
}
function tabSections(source, target, view, tab) {
  switch (tab) {
    case "textFill":
    case "textEffects":
    case "textBox":
      return view.text ? textOptionsSections(view.text, tab) : [];
    case "effects":
      return hasEffects(view) ? effectsSections(view) : [];
    case "options":
      return optionsSections(source, target) ?? [];
    default:
      return fillLineSections(view, target, source);
  }
}
function buildChartFormatModel(source, targetKey, tab = "fillLine", mode = "chart") {
  const resolved = resolveChartFormatSourceTarget(source, targetKey);
  const view = source.element(resolved.target);
  const activeMode = mode === "text" && hasText(view) ? "text" : "chart";
  const tabs = chartFormatSourceTabs(source, resolved.target, activeMode);
  const activeTab = tabs.some((candidate) => candidate.id === tab) ? tab : tabs[0].id;
  const flat = Boolean(source.flat) && activeMode === "chart";
  const sections = flat ? tabs.flatMap((entry) => tabSections(source, resolved.target, view, entry.id)) : tabSections(source, resolved.target, view, activeTab);
  return {
    title: chartFormatPaneTitle(resolved.target),
    targetKey: resolved.key,
    target: resolved.target,
    targets: [...source.targets],
    picker: source.picker ?? t("chartOptions", "Chart Options"),
    tabs: flat ? [] : tabs,
    activeTab: flat ? "fillLine" : activeTab,
    sections,
    mode: activeMode,
    textOptions: hasText(view)
  };
}
var transparency2 = (alpha) => Math.round((1 - alpha) * 100);
var chartGroupFormatType = (group) => group.element.replace(/Chart$/u, "");
function chartSeriesOptionsView(space, entry, seriesIndex, advanced, workbookRanges) {
  const group = entry?.group;
  if (!entry || !group) return void 0;
  const view = { chartType: chartGroupFormatType(group) };
  for (const key of ["overlap", "gapWidth", "firstSliceAngle", "holeSize"])
    if (group[key] !== void 0) view[key] = group[key];
  if (advanced && chart.chartSeriesSecondaryAxisSupported(space, seriesIndex))
    view.secondaryAxis = chart.chartSeriesOnSecondaryAxis(space, seriesIndex);
  if (advanced && chart.chartSeriesMarkersSupported(space, seriesIndex))
    view.marker = { ...entry.series.marker };
  if (advanced && chart.chartSeriesAnalysisSupported(space, seriesIndex)) {
    const trends = entry.series.trendlines ?? [];
    const errors = (entry.series.errorBars ?? []).filter(
      (error) => (error.direction ?? "y") === "y"
    );
    const values = entry.series.values ?? entry.series.yValues;
    const cached = chart.chartSpaceRangeNumbers(space);
    view.analysis = {
      multipleTrendlines: trends.length > 1,
      multipleErrorBars: errors.length > 1,
      trendlines: structuredClone(trends),
      pointCount: Math.max(1, values?.cache?.pointCount ?? values?.cache?.points.length ?? 1),
      resolveRange: workbookRanges ? (formula) => workbookRanges(formula) ?? cached(formula) : cached,
      ...workbookRanges ? { workbookRanges: true } : {},
      ...trends[0] ? { trendline: structuredClone(trends[0]) } : {},
      ...errors[0] ? { errorBars: structuredClone(errors[0]) } : {}
    };
  }
  return view;
}
function chartEffectsView(list2, resolve) {
  const view = { shadow: null, glow: null, softEdge: 0 };
  for (const effect of list2?.effects ?? []) {
    if (effect.kind === "outerShadow") {
      const color = effect.color && resolve(effect.color);
      view.shadow = {
        color: color?.hex ?? "#000000",
        transparency: transparency2(color?.alpha ?? 1),
        blur: (effect.blurRadiusEmu ?? 0) / 12700,
        distance: (effect.distanceEmu ?? 0) / 12700,
        angle: (effect.directionAngle ?? 0) / 6e4
      };
    } else if (effect.kind === "glow") {
      const color = effect.color && resolve(effect.color);
      view.glow = {
        color: color?.hex ?? "#4472C4",
        transparency: transparency2(color?.alpha ?? 1),
        radius: (effect.radiusEmu ?? 0) / 12700
      };
    } else if (effect.kind === "softEdge") view.softEdge = (effect.radiusEmu ?? 0) / 12700;
  }
  return view;
}
function chartThreeDView(space, target, resolve) {
  const properties = chart.chartTargetThreeD(space, target);
  const color = (value) => value ? resolve(value)?.hex : void 0;
  const view = {};
  if (properties.bevelTop)
    view.bevelTop = {
      type: properties.bevelTop.preset,
      width: properties.bevelTop.widthEmu / 12700,
      height: properties.bevelTop.heightEmu / 12700
    };
  if (properties.bevelBottom)
    view.bevelBottom = {
      type: properties.bevelBottom.preset,
      width: properties.bevelBottom.widthEmu / 12700,
      height: properties.bevelBottom.heightEmu / 12700
    };
  const depth = color(properties.depthColor);
  const contour = color(properties.contourColor);
  view.depth = { size: (properties.depthEmu ?? 0) / 12700, ...depth ? { color: depth } : {} };
  view.contour = {
    size: (properties.contourWidthEmu ?? 0) / 12700,
    ...contour ? { color: contour } : {}
  };
  if (properties.material !== void 0) view.material = properties.material;
  if (properties.lighting !== void 0) view.lighting = properties.lighting;
  return view;
}
function chartAdvancedElementView(space, target, resolve, fillView2, lineView2, threeD) {
  const result = {
    effects: chartEffectsView(chart.chartTargetEffects(space, target), resolve)
  };
  if (threeD) result.threeD = chartThreeDView(space, target, resolve);
  if (chart.chartTargetHasText(target)) {
    const properties = chart.chartTargetTextFormatting(space, target);
    const fill3 = fillView2(properties.fill ?? void 0);
    const line = lineView2(properties.line ?? void 0);
    const text2 = {
      fill: {
        ...fill3,
        kind: fill3.kind === "picture" || fill3.kind === "pattern" ? "automatic" : fill3.kind
      },
      outline: { ...line, kind: line.kind === "gradient" ? "automatic" : line.kind },
      effects: chartEffectsView(properties.effects, resolve)
    };
    if (properties.rotation !== void 0) text2.rotation = properties.rotation;
    if (properties.direction !== void 0) text2.direction = properties.direction;
    if (properties.anchor !== void 0) text2.anchor = properties.anchor;
    result.text = text2;
  }
  return result;
}
var vertical = (axis, space) => {
  if (axis.position) return axis.position === "l" || axis.position === "r";
  const horizontalBars = space.plotArea.groups.some((group) => group.barDirection === "bar");
  return axis.kind === "val" ? !horizontalBars : horizontalBars;
};
var seriesName = (series, index) => series?.tx?.text || series?.tx?.value || `Series ${index + 1}`;
function chartSpaceTargets(space) {
  const targets = [{ kind: "chartArea" }];
  if (space.title) targets.push({ kind: "title" });
  space.plotArea.axes.forEach((axis, axisIndex) => {
    if (axis.deleted) return;
    targets.push({ kind: "axis", axisIndex });
    if (axis.majorGridlines) targets.push({ kind: "majorGridlines", axisIndex });
    if (axis.minorGridlines) targets.push({ kind: "minorGridlines", axisIndex });
  });
  if (space.legend) targets.push({ kind: "legend" });
  targets.push({ kind: "plotArea" });
  if (space.plotArea.groups.some((group) => group.dataLabels && !group.dataLabels.deleted))
    targets.push({ kind: "dataLabels" });
  chart.chartSeriesEntries(space).forEach((_, seriesIndex) => {
    targets.push({ kind: "series", seriesIndex }, { kind: "dataLabels", seriesIndex });
  });
  return targets;
}
function chartSpaceDescribe(space) {
  const entries = chart.chartSeriesEntries(space);
  return {
    axis: (axisIndex) => {
      const axis = space.plotArea.axes[axisIndex];
      if (!axis) return void 0;
      const secondary = space.plotArea.axes.slice(0, axisIndex).some((other) => other.kind === axis.kind);
      return { kind: axis.kind, vertical: vertical(axis, space), secondary };
    },
    seriesName: (seriesIndex) => seriesName(entries[seriesIndex]?.series, seriesIndex)
  };
}
var chartSpaceTargetOptions = (space) => chartFormatTargetOptions(chartSpaceTargets(space), chartSpaceDescribe(space));

// src/chart/format-pane-space.ts
var transparency3 = (alpha) => Math.round((1 - alpha) * 100);
function fillView(fill3, resolve, sources) {
  switch (fill3?.kind) {
    case "none":
      return { kind: "none" };
    case "solid": {
      const color = resolve(fill3.color);
      return color ? { kind: "solid", color: color.hex, transparency: transparency3(color.alpha) } : { kind: "solid" };
    }
    case "gradient":
      return { kind: "gradient", gradient: chart.resolveChartGradient(fill3, resolve) };
    case "pattern":
      return {
        kind: "pattern",
        pattern: {
          preset: fill3.preset,
          foreground: fill3.foreground ? resolve(fill3.foreground)?.hex ?? "#000000" : "#000000",
          background: fill3.background ? resolve(fill3.background)?.hex ?? "#FFFFFF" : "#FFFFFF"
        }
      };
    case "picture": {
      const alpha = fill3.effects?.find((effect) => effect.kind === "alphaModFix");
      const src = fill3.relId ? sources?.[fill3.relId] : void 0;
      return {
        kind: "picture",
        picture: {
          ...fill3.relId ? { relId: fill3.relId } : {},
          ...src ? { src } : {},
          tile: Boolean(fill3.layout?.tile),
          transparency: alpha?.kind === "alphaModFix" ? Math.round((1 - alpha.amount) * 100) : 0
        }
      };
    }
    default:
      return { kind: "automatic" };
  }
}
function lineView(line, resolve) {
  const paint = fillView(line?.fill, resolve);
  const kind = paint.kind === "pattern" || paint.kind === "picture" ? "automatic" : paint.kind;
  return {
    kind,
    ...paint.color === void 0 ? {} : { color: paint.color },
    ...paint.transparency === void 0 ? {} : { transparency: paint.transparency },
    ...paint.gradient === void 0 ? {} : { gradient: paint.gradient },
    ...line?.widthEmu === void 0 ? {} : { width: Math.round(line.widthEmu / 12700 * 100) / 100 },
    ...line?.dash === void 0 ? {} : { dash: line.dash },
    ...line?.cap === void 0 ? {} : { cap: line.cap },
    ...line?.compound === void 0 ? {} : { compound: line.compound },
    ...line?.join === void 0 ? {} : { join: line.join.kind },
    ...line?.headEnd?.type === void 0 ? {} : { beginArrow: line.headEnd.type },
    ...line?.tailEnd?.type === void 0 ? {} : { endArrow: line.tailEnd.type }
  };
}
function axisView(axis, advanced = false) {
  const view = {
    kind: axis.kind,
    reverse: axis.scaling.orientation === "maxMin",
    logScale: axis.scaling.logBase !== void 0,
    numberFormat: axis.numberFormat && !axis.numberFormat.sourceLinked ? axis.numberFormat.formatCode : ""
  };
  const copy = (key, value) => {
    if (value !== void 0) view[key] = value;
  };
  copy("min", axis.scaling.min);
  copy("max", axis.scaling.max);
  copy("logBase", axis.scaling.logBase);
  copy("majorUnit", axis.majorUnit);
  copy("minorUnit", axis.minorUnit);
  copy("crosses", axis.crosses);
  copy("crossesAt", axis.crossesAt);
  copy("displayUnits", axis.displayUnits?.builtInUnit);
  copy("majorTickMark", axis.majorTickMark);
  copy("minorTickMark", axis.minorTickMark);
  copy("tickLabelPosition", axis.tickLabelPosition);
  if (advanced) {
    view.title = axis.title?.text ?? "";
    if (axis.numberFormat) view.numberFormatSourceLinked = axis.numberFormat.sourceLinked ?? true;
    if (axis.kind === "date") {
      view.timeUnitsEditable = true;
      copy("baseTimeUnit", axis.baseTimeUnit);
      copy("majorTimeUnit", axis.majorTimeUnit);
      copy("minorTimeUnit", axis.minorTimeUnit);
    }
  }
  return view;
}
function chartSpaceFormatSource(space, options = {}) {
  const resolve = (color) => {
    const resolved = drawingml.resolveDrawingColor(color, options.theme);
    return resolved && { hex: resolved.hex, alpha: resolved.alpha };
  };
  const entries = chart.chartSeriesEntries(space);
  const advanced = options.advanced !== false;
  const seriesOptions2 = (seriesIndex) => chartSeriesOptionsView(
    space,
    entries[seriesIndex],
    seriesIndex,
    advanced,
    options.resolveRange
  );
  const element = (target) => {
    const lineTarget = target.kind === "axis" || target.kind === "majorGridlines" || target.kind === "minorGridlines" || target.kind === "series" && entries[target.seriesIndex] !== void 0 && chart.chartGroupPaintsLine(entries[target.seriesIndex].group);
    let shape;
    try {
      shape = chart.chartTargetShape(space, target);
    } catch {
      shape = void 0;
    }
    return {
      ...target.kind === "series" && seriesOptions2(target.seriesIndex) ? { series: seriesOptions2(target.seriesIndex) } : {},
      ...advanced ? chartAdvancedElementView(
        space,
        target,
        resolve,
        (fill3) => fillView(fill3, resolve, space.pictureSources),
        (line) => lineView(line, resolve),
        !lineTarget
      ) : {},
      support: {
        fill: !lineTarget,
        gradient: true,
        pattern: advanced && !lineTarget,
        picture: advanced && !lineTarget && options.pictures === true,
        threeD: advanced && !lineTarget,
        text: advanced && chart.chartTargetHasText(target),
        lineDetails: advanced,
        effects: advanced,
        secondaryAxis: target.kind === "series" && advanced && chart.chartSeriesSecondaryAxisSupported(space, target.seriesIndex)
      },
      fill: fillView(shape?.fill, resolve, space.pictureSources),
      line: lineView(shape?.line, resolve)
    };
  };
  const labels = (seriesIndex) => {
    const entry = seriesIndex === void 0 ? void 0 : entries[seriesIndex];
    if (seriesIndex !== void 0 && !entry) return void 0;
    const group = entry?.group ?? space.plotArea.groups[0];
    const chart$1 = group?.dataLabels;
    const own = entry?.series.dataLabels;
    const pick = (key) => own?.[key] ?? chart$1?.[key];
    const view = { seriesScoped: entry !== void 0 };
    const set = (key, value) => {
      if (value !== void 0) view[key] = value;
    };
    set("chartType", group && chartGroupFormatType(group));
    set("showSeriesName", pick("showSeriesName"));
    set("showCategory", pick("showCategoryName"));
    set("showValue", pick("showValue"));
    set("showPercent", pick("showPercent"));
    set("showLegendKey", pick("showLegendKey"));
    set("position", pick("position"));
    const edited = entry ? [entry.group] : space.plotArea.groups.filter((item) => item.kind !== "surface");
    if (edited.length > 0)
      view.positions = edited.map((item) => chart.chartLabelPositions(item.element, item.grouping)).reduce((all, own2) => all.filter((value) => own2.includes(value)));
    return view;
  };
  return {
    targets: chartSpaceTargetOptions(space),
    textOptions: advanced,
    patternPresets: [
      "pct5",
      "pct10",
      "pct25",
      "pct50",
      "horz",
      "vert",
      "ltHorz",
      "cross",
      "diagCross"
    ].map((preset) => ({
      value: preset,
      label: { key: `chartFormat.pattern.${preset}`, fallback: preset }
    })),
    element,
    seriesOptions: seriesOptions2,
    axisOptions: (axisIndex) => {
      const axis = space.plotArea.axes[axisIndex];
      return axis && axisView(axis, advanced);
    },
    legendOptions: () => space.legend && {
      ...space.legend.position === void 0 ? {} : { position: space.legend.position },
      overlay: space.legend.overlay ?? false
    },
    labelOptions: labels
  };
}

// src/chart/format-pane-strings.ts
var table;
var pending;
var chartFormatStrings = (locale) => table?.[locale] ?? chunkAPU4MA52_cjs.chartFormatEn;
function loadChartFormatStrings() {
  if (table) return Promise.resolve();
  return pending ??= import('./format-pane-locales-WY7WI7KT.cjs').then(
    (m) => {
      table = m.CHART_FORMAT_STRINGS;
    },
    (error) => {
      pending = void 0;
      throw error;
    }
  );
}
function requestChartFormatStrings(locale, ready) {
  if (!table && locale !== "en") void loadChartFormatStrings().then(ready, () => void 0);
}
var chartFormatLocale = (value) => i18n.normalizeLocale(value, chunkAPU4MA52_cjs.CHART_FORMAT_LOCALES, "en");
function chartFormatTranslator(locale, override) {
  const shown = chartFormatLocale(locale);
  return (key, params, fallback) => {
    const own = override?.(key, params, fallback);
    if (own && own !== key) return own;
    return chartFormatStrings(shown)[key] ?? chunkAPU4MA52_cjs.chartFormatEn[key] ?? key;
  };
}

// src/chart/format-pane.ts
var echo = (key) => key;
var OfficeUiChartFormatPane = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static editEvent = "office-chart-format-edit";
  static targetEvent = "office-chart-format-target";
  static closeEvent = "office-chart-format-close";
  static controlTags = {
    select: "select",
    radio: "office-ui-radio",
    checkbox: "office-ui-checkbox"
  };
  static styles = chunkYKQC6SDC_cjs.controlStyles(range_control_default, format_pane_default);
  static properties = { disabled: chunkYKQC6SDC_cjs.flag };
  /** Properties a host may set before the element is defined; replayed through their setters. */
  static replayed = [
    "source",
    "pictures",
    "chartSpace",
    "theme",
    "target",
    "translateLabel",
    "locale"
  ];
  sourceValue;
  spaceValue;
  themeValue;
  picturesValue = false;
  targetValue = "chartArea";
  translator = echo;
  localeValue = "en";
  /** The translator captions go through: the product's, then the pane's own dictionary. */
  captions = chartFormatTranslator("en");
  paneTab = "fillLine";
  paneMode = "chart";
  collapsed = /* @__PURE__ */ new Set();
  /** After an edit, write the model's values even into the focused box (a refused value). */
  forceSync = false;
  /** The pane title, the host's accessible name. */
  hostLabel = "";
  /** The value each box and select was last given, to tell typing from a stale value. */
  synced = /* @__PURE__ */ new WeakMap();
  constructor() {
    super();
    this.disabled = false;
  }
  connectedCallback() {
    const self = this;
    for (const name of this.constructor.replayed) {
      if (!Object.prototype.hasOwnProperty.call(this, name)) continue;
      const value = self[name];
      delete self[name];
      self[name] = value;
    }
    super.connectedCallback();
  }
  /** What the pane reads; replaces `chartSpace`. */
  get source() {
    return this.sourceValue;
  }
  set source(value) {
    this.sourceValue = value;
    this.spaceValue = void 0;
    this.requestUpdate("source");
  }
  /** A chart part model, read through `chartSpaceFormatSource` with `theme`. */
  get chartSpace() {
    return this.spaceValue;
  }
  set chartSpace(value) {
    this.spaceValue = value;
    this.sourceValue = value && chartSpaceFormatSource(value, this.themeOptions());
    this.requestUpdate("chartSpace");
  }
  /**
   * Offer Picture or texture fill for a `chartSpace`: set by a host that keeps the chart's
   * `pictureSources` and stores pending pictures when it saves (`embedChartSpacePictures`).
   */
  get pictures() {
    return this.picturesValue;
  }
  set pictures(value) {
    this.picturesValue = Boolean(value);
    if (this.spaceValue) this.chartSpace = this.spaceValue;
  }
  /** Resolves scheme colours of a `chartSpace`. */
  get theme() {
    return this.themeValue;
  }
  set theme(value) {
    this.themeValue = value;
    if (this.spaceValue) this.chartSpace = this.spaceValue;
  }
  /** The element the pane formats (`chartArea`, `series:0`, `axis:1`, ...). */
  get target() {
    return this.targetValue;
  }
  set target(value) {
    this.targetValue = value || "chartArea";
    this.requestUpdate("target");
  }
  /** Translates captions: `(key, params, fallback)`, returning the key when it has none. */
  get translateLabel() {
    return this.translator;
  }
  set translateLabel(value) {
    this.translator = value ?? echo;
    this.captions = chartFormatTranslator(this.localeValue, this.translator);
    this.requestUpdate("translateLabel");
  }
  /**
   * The display locale of the pane's own captions (`en`, `fr`, `de`, `es`, `zh-CN`; any BCP 47
   * tag maps onto them). `translateLabel` still wins where it knows a key.
   */
  get locale() {
    return this.localeValue;
  }
  set locale(value) {
    this.localeValue = value || "en";
    this.captions = chartFormatTranslator(this.localeValue, this.translator);
    requestChartFormatStrings(chartFormatLocale(this.localeValue), () => this.requestUpdate());
    this.requestUpdate("locale");
  }
  themeOptions() {
    return {
      ...this.themeValue ? { theme: this.themeValue } : {},
      ...this.picturesValue ? { pictures: true } : {}
    };
  }
  statics() {
    return this.constructor;
  }
  tr = (text2) => translateChartFormatText(text2, (key, params, fallback) => this.captions(key, params, fallback));
  label(key, fallback) {
    return this.tr({ key: `chartFormat.${key}`, fallback });
  }
  /** The pane for the current source, target, tab and mode, or undefined without a source. */
  model() {
    const source = this.sourceValue;
    return source && buildChartFormatModel(source, this.targetValue, this.paneTab, this.paneMode);
  }
  /** A committed field: its edit (with the neutral intent) goes to {@link commit}. */
  edit(field, value) {
    const source = this.sourceValue;
    const model = this.model();
    if (this.disabled || !source || !model) {
      this.refreshValues();
      return;
    }
    const view = source.element(model.target);
    this.commit({
      target: model.targetKey,
      field,
      value,
      intent: chartFormatFieldIntent(view, model.target, field, value)
    });
    this.refreshValues();
  }
  /**
   * Fires the edit event. A product subclass that applies edits itself overrides this (PowerPoint
   * maps the edit onto its own chart model); either way the pane repaints afterwards.
   */
  commit(edit) {
    chunkTZF262D7_cjs.emit(this, this.statics().editEvent, edit);
  }
  /** Repaints every value from the model, even the box being typed in (a refused value). */
  refreshValues() {
    this.forceSync = true;
    this.requestUpdate();
  }
  pickTarget(target) {
    this.targetValue = target;
    this.requestUpdate("target");
    chunkTZF262D7_cjs.emit(this, this.statics().targetEvent, { target });
  }
  requestClose() {
    chunkTZF262D7_cjs.emit(this, this.statics().closeEvent, void 0);
  }
  toggleText() {
    this.paneMode = this.paneMode === "text" ? "chart" : "text";
    this.paneTab = this.paneMode === "text" ? "textFill" : "fillLine";
    this.requestUpdate();
  }
  onKey = (event) => {
    event.stopPropagation();
    if (event.key === "Escape" && !event.defaultPrevented) {
      event.preventDefault();
      this.requestClose();
    }
  };
  preview = (id, value, text2) => {
    const field = CSS.escape(id);
    const box = this.renderRoot.querySelector(
      `[data-chart-format-field="${field}"] input`
    );
    if (box) box.value = String(value);
    this.renderRoot.querySelector(`[data-chart-format-slider="${field}"] input`)?.setAttribute("aria-valuetext", text2);
  };
  section(section, ctx) {
    const open = !this.collapsed.has(section.id);
    const toggle = () => {
      if (open) this.collapsed.add(section.id);
      else this.collapsed.delete(section.id);
      this.requestUpdate();
    };
    const body = section.slot ? lit.html`<slot name=${section.slot}></slot>` : lit.html`${repeat_js.repeat(
      section.fields,
      (field) => field.id,
      (field) => fieldTemplate(field, ctx)
    )}${section.note ? lit.html`<p class="note">${this.tr(section.note)}</p>` : lit.nothing}`;
    return lit.html`<section data-chart-format-section=${section.id}
			><button type="button" class="section-toggle" aria-expanded=${String(open)} @click=${toggle}
				>${this.tr(section.title)}</button
			><div class="fields" ?hidden=${!open}>${body}</div></section
		>`;
  }
  render() {
    const model = this.model();
    const closeLabel = this.label("close", "Close");
    const header = lit.html`<header
			><h3>${model ? this.tr(model.title) : ""}</h3
			><button
				type="button"
				class="close"
				data-chart-format-close
				aria-label=${closeLabel}
				title=${closeLabel}
				@click=${() => this.requestClose()}
				>×</button
			></header
		>`;
    if (!model) {
      this.hostLabel = "";
      return lit.html`<div class="panel">${header}</div>`;
    }
    this.paneTab = model.activeTab;
    this.paneMode = model.mode;
    const title = this.tr(model.title);
    this.hostLabel = title;
    const tags = this.statics().controlTags;
    const picker = this.tr(model.picker);
    const select = staticHtml_js.unsafeStatic(tags.select);
    const ctx = {
      tags,
      tr: this.tr,
      change: (id, value) => this.edit(id, value),
      preview: this.preview,
      locked: this.disabled,
      autoLabel: this.label("automatic", "Auto")
    };
    const textToggle = this.sourceValue?.textOptions === false ? lit.nothing : lit.html`<button
						type="button"
						class="text-options"
						data-chart-format-text-options
						aria-pressed=${String(model.mode === "text")}
						title=${model.textOptions ? this.label("textOptionsHint", "Fill, outline, effects and text box of the text") : this.label("textOptionsNone", "This element has no text")}
						?disabled=${this.disabled || !model.textOptions}
						@click=${() => this.toggleText()}
						>${this.label("textOptions", "Text Options")}</button
					>`;
    const tabs = model.tabs.length ? lit.html`<div class="tabs" role="tablist" aria-label=${this.label("tabs", "Format categories")}
					>${model.tabs.map(
      (tab) => lit.html`<button
								type="button"
								role="tab"
								data-chart-format-tab=${tab.id}
								aria-selected=${String(tab.id === model.activeTab)}
								tabindex=${tab.id === model.activeTab ? 0 : -1}
								@click=${() => {
        this.paneTab = tab.id;
        this.requestUpdate();
      }}
								>${this.tr(tab.label)}</button
							>`
    )}</div
				>` : lit.nothing;
    return lit.html`<div
			class="panel"
			data-chart-format-pane
			data-chart-format-mode=${model.mode}
			data-chart-format-target-key=${model.targetKey}
			@keydown=${this.onKey}
			>${header}<div class="options-row"
				><label class="picker"
					><span>${picker}</span>${staticHtml_js.html`<${select}
						data-chart-format-target
						aria-label=${picker}
						data-value=${model.targetKey}
						?disabled=${this.disabled}
						@change=${(event) => this.pickTarget(event.currentTarget.value)}
					>${model.targets.map(
      (option) => lit.html`<option value=${option.key} .selected=${live_js.live(option.key === model.targetKey)}
								>${this.tr(option.label)}</option
							>`
    )}</${select}>`}</label
				>${textToggle}</div
			>${tabs}<div class="content" role="tabpanel"
				>${repeat_js.repeat(
      model.sections,
      (section) => section.id,
      (section) => this.section(section, ctx)
    )}</div
			></div
		>`;
  }
  updated(changed) {
    super.updated(changed);
    this.setAttribute("role", "complementary");
    if (this.hostLabel) this.setAttribute("aria-label", this.hostLabel);
    else this.removeAttribute("aria-label");
    const force = this.forceSync;
    this.forceSync = false;
    for (const node of this.renderRoot.querySelectorAll(
      "[data-value]"
    )) {
      const value = node.dataset.value ?? "";
      const typing = node.matches(":focus, :focus-within") && node.value !== (this.synced.get(node) ?? value);
      if (node.value !== value && (force || !typing)) node.value = value;
      this.synced.set(node, value);
    }
  }
};
var defineChartFormatPane = chunkTZF262D7_cjs.definer(
  "office-ui-chart-format-pane",
  () => OfficeUiChartFormatPane,
  [defineRadio, chunkANJCNHMY_cjs.defineCheckbox]
);

// src/ribbon/auto-collapse.ts
var SHORT_VIEWPORT_MEDIA = "(max-height: 500px)";
function resolveCollapsed(shortViewport, userChoice) {
  return userChoice ?? shortViewport;
}

// src/ribbon/ribbon-tab-cue-loader.ts
var RibbonTabCueLoader = class {
  controller;
  ribbon;
  load;
  constructor(ribbon, load = () => import('./ribbon-tab-cue-NUIPVBPL.cjs')) {
    this.ribbon = ribbon;
    this.load = load;
  }
  ensure() {
    if (this.controller || !this.ribbon.hasAttribute("overflow-label")) return;
    const controller = this.controller = new AbortController();
    const { signal } = controller;
    void this.load().then(
      ({ wireRibbonTabCue }) => {
        if (!signal.aborted)
          signal.addEventListener("abort", wireRibbonTabCue(this.ribbon), { once: true });
      },
      () => {
        if (this.controller === controller) this.controller = void 0;
      }
    );
  }
  stop() {
    this.controller?.abort();
    this.controller = void 0;
  }
};

// src/ribbon/ribbon-tab-model.ts
function tabsFromItems(items) {
  return items.map((item) => ({
    id: item.id,
    label: item.label,
    contextual: item.contextual === true,
    ...item.keytip ? { keytip: item.keytip } : {},
    ...item.title ? { title: item.title } : {}
  }));
}
function tabsFromPanels(panels) {
  return panels.map((panel) => {
    const id = panel.dataset.ribbonTab;
    panel.setAttribute("role", "tabpanel");
    panel.setAttribute("aria-label", panel.dataset.label ?? id);
    return {
      id,
      label: panel.dataset.label ?? id,
      contextual: panel.dataset.contextual !== void 0,
      ...panel.dataset.tabKeytip ? {
        keytip: panel.dataset.tabKeytip,
        ...panel.id ? { keytipPanel: panel.id } : {}
      } : {}
    };
  });
}
function tabForKey(tabs, at, key) {
  if (key === "Home") return tabs[0];
  if (key === "End") return tabs.at(-1);
  const step2 = { ArrowRight: 1, ArrowLeft: -1 }[key];
  return step2 ? tabs[(at + step2 + tabs.length) % tabs.length] : void 0;
}
function revealTab(active2) {
  const list2 = active2?.parentElement;
  if (!active2 || !list2 || list2.scrollWidth <= list2.clientWidth) return;
  const tab = active2.getBoundingClientRect();
  const view = list2.getBoundingClientRect();
  if (tab.left < view.left) list2.scrollLeft -= view.left - tab.left;
  else if (tab.right > view.right) list2.scrollLeft += tab.right - view.right;
}

// raw-css:src/ribbon/ribbon-tabs.css?raw
var ribbon_tabs_default = ":host {\n	display: block;\n	min-width: 0;\n}\n.head {\n	display: flex;\n	align-items: stretch;\n	min-width: 0;\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\n.file {\n	flex: none;\n	min-height: var(--office-ribbon-tab-height);\n	margin: 0 var(--office-space-1) 0 0;\n	padding: var(--office-space-1-5) var(--office-space-4);\n	border: 0;\n	border-radius: 0;\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n	font: inherit;\n	font-size: var(--office-font-size);\n	cursor: pointer;\n}\n.file:hover {\n	background: var(--office-accent-hover);\n}\n.file[hidden] {\n	display: none;\n}\n[role='tablist'] {\n	display: flex;\n	flex: 0 1 auto;\n	align-items: stretch;\n	min-width: 0;\n	overflow-x: auto;\n	scrollbar-width: none;\n	scroll-snap-type: x proximity;\n	scroll-padding-inline: var(--office-space-4);\n	overscroll-behavior-x: contain;\n	-webkit-overflow-scrolling: touch;\n}\n[role='tablist']::-webkit-scrollbar {\n	display: none;\n}\n[role='tab'] {\n	scroll-snap-align: start;\n	position: relative;\n	flex: none;\n	min-height: var(--office-ribbon-tab-height);\n	padding: var(--office-space-1-5) var(--office-space-3);\n	border: 0;\n	border-radius: 0;\n	background: transparent;\n	color: var(--office-muted-foreground);\n	font: inherit;\n	font-size: var(--office-font-size);\n	cursor: pointer;\n}\n[role='tab']:hover {\n	color: var(--office-foreground);\n	background: var(--office-surface);\n}\n/*\n * When the tabs do not fit (a phone, or a host's add-in tabs) the strip scrolls: the edge with more\n * tabs fades out and the chevron in the end slot pages through them (ribbon-tab-cue.ts sets the\n * attributes). A tab under the fade stays focusable; the arrow keys scroll it into view. The fade is\n * as wide as the chevron (a target); a mask reads only alpha, so its opaque stop is plain black.\n */\n:host([data-tabs-end]) [role='tablist'] {\n	mask-image: linear-gradient(to right, black calc(100% - var(--office-target-size)), transparent);\n}\n:host([data-tabs-start]) [role='tablist'] {\n	mask-image: linear-gradient(to left, black calc(100% - var(--office-target-size)), transparent);\n}\n:host([data-tabs-start][data-tabs-end]) [role='tablist'] {\n	mask-image: linear-gradient(\n		to right,\n		transparent,\n		black var(--office-target-size),\n		black calc(100% - var(--office-target-size)),\n		transparent\n	);\n}\n[role='tab'][aria-selected='true'] {\n	color: var(--office-accent-ink);\n}\n[role='tab'][aria-selected='true']::after {\n	content: '';\n	position: absolute;\n	inset: auto 0 0;\n	height: var(--office-tab-indicator-width);\n	background: var(--office-accent);\n}\n[role='tab'][data-contextual],\n[role='tab'][data-contextual][aria-selected='true'] {\n	color: var(--office-ribbon-contextual);\n}\n[role='tab'][data-contextual][aria-selected='true']::after {\n	background: var(--office-ribbon-contextual);\n}\n[role='tab']:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n/* The File tab is filled with the accent, and `--office-ring` is a shade of the accent: the ring\n   was drawn in the colour it sat on, so focus showed nothing at all. */\n.file:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring-on-accent);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\nslot[name='end'] {\n	display: flex;\n	flex: none;\n}\n::slotted(.tab-scroll-more) {\n	flex: none;\n	align-self: center;\n	inline-size: var(--office-target-size);\n	block-size: var(--office-target-size);\n	margin-inline: var(--office-space-1);\n	padding: 0;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size-lg);\n	cursor: pointer;\n}\n::slotted(.tab-scroll-more[hidden]) {\n	display: none;\n}\n::slotted(.tab-scroll-more:focus-visible) {\n	outline: var(--office-focus-width) solid var(--office-ring);\n}\n::slotted([slot='search']) {\n	align-self: center;\n}\n/* The auto start margin keeps the actions, and the collapse button after them, at the right end of\n   the tab row even while the slot is empty. */\nslot[name='actions'] {\n	display: flex;\n	flex: none;\n	align-items: center;\n	gap: var(--office-space-1);\n	margin-inline: auto var(--office-space-1);\n}\n\n.collapse {\n	flex: none;\n	align-self: center;\n	width: var(--office-target-size);\n	height: var(--office-target-size);\n	margin-inline: 0 var(--office-space-1);\n	padding: 0;\n	border: 0;\n	border-radius: var(--office-radius-sm);\n	background: none;\n	color: var(--office-muted-foreground);\n	cursor: pointer;\n}\n.collapse[hidden] {\n	display: none;\n}\n.collapse:hover {\n	background: var(--office-surface);\n}\n.collapse:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n}\n.collapse .glyph {\n	width: var(--office-icon-size);\n	height: var(--office-icon-size);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: 1.5;\n	transform: rotate(90deg);\n}\n.collapse[aria-pressed='true'] .glyph {\n	transform: rotate(-90deg);\n}\n:host([collapsed][peek]) {\n	position: relative;\n}\n:host([collapsed][peek]) ::slotted([data-ribbon-tab]:not([hidden])) {\n	position: absolute;\n	inset: 100% 0 auto;\n	z-index: 60;\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	background: var(--office-background);\n	box-shadow: var(--office-shadow);\n}\n\n@media (max-width: 760px), (pointer: coarse) {\n	.file,\n	[role='tab'] {\n		min-height: var(--office-target-size-touch);\n	}\n	[role='tab'] {\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (pointer: coarse) {\n	.collapse {\n		width: var(--office-target-size-touch);\n		height: var(--office-target-size-touch);\n	}\n}\n@media (max-width: 760px), (pointer: coarse) {\n	.file {\n		min-width: var(--office-ribbon-file-min-width);\n	}\n}\n/* A phone portrait row cannot hold the tabs and the actions: the tabs keep the first row (File, a\n   scrolling tab strip and its chevron) and the actions wrap under them. The strip has no basis, so\n   the chevron never wraps onto a row of its own; the zero-height break ends the first row. */\n@media (max-width: 520px) {\n	.head {\n		flex-wrap: wrap;\n	}\n	.head::after {\n		content: '';\n		order: 1;\n		flex-basis: 100%;\n	}\n	[role='tablist'] {\n		flex: 1 1 0;\n	}\n	slot[name='actions'] {\n		order: 2;\n	}\n	.collapse {\n		order: 3;\n	}\n}\n@media (forced-colors: active) {\n	.file {\n		border: var(--office-border-width) solid ButtonText;\n	}\n	[role='tab'][aria-selected='true'],\n	[role='tab'][data-contextual][aria-selected='true'] {\n		color: CanvasText;\n	}\n	[role='tab'][aria-selected='true']::after,\n	[role='tab'][data-contextual][aria-selected='true']::after {\n		background: Highlight;\n	}\n}\n";

// src/ribbon/ribbon-tabs.ts
var OfficeUiRibbon = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_tabs_default);
  static properties = {
    // The default selection is the first panel, so `selected` has an accessor below.
    selected: { type: String, noAccessor: true },
    label: { type: String },
    fileLabel: { attribute: "file-label", type: String },
    noFile: { attribute: "no-file", ...chunkYKQC6SDC_cjs.flag },
    fileExpanded: { attribute: "file-expanded", type: String },
    fileKeytip: { attribute: "file-keytip", type: String },
    collapsible: chunkYKQC6SDC_cjs.flag,
    collapsed: chunkYKQC6SDC_cjs.flag,
    peek: chunkYKQC6SDC_cjs.flag,
    collapseLabel: { attribute: "collapse-label", type: String },
    items: { attribute: false },
    tabs: { state: true }
  };
  tabCue = new RibbonTabCueLoader(this);
  chosen = null;
  constructor() {
    super();
    this.label = null;
    this.fileLabel = null;
    this.noFile = false;
    this.fileExpanded = null;
    this.fileKeytip = null;
    this.collapsible = false;
    this.collapsed = false;
    this.peek = false;
    this.collapseLabel = null;
    this.items = null;
    this.tabs = [];
  }
  get selected() {
    if (this.items) {
      return this.items.some((item) => item.id === this.chosen) ? this.chosen ?? "" : "";
    }
    const shown = this.shown();
    const chosen = shown.find((panel) => panel.dataset.ribbonTab === this.chosen);
    return chosen?.dataset.ribbonTab ?? shown[0]?.dataset.ribbonTab ?? "";
  }
  set selected(tab) {
    this.chosen = tab;
    this.reflectAttribute("selected", tab, {});
    this.requestUpdate("selected");
  }
  /**
   * Focus the File button (for example when the backstage it opened closes); the selected tab
   * when `no-file` removed File.
   */
  focusFile() {
    const file = this.fileButton();
    if (file) file.focus();
    else this.focusTab();
  }
  /** Focus the selected tab. */
  focusTab() {
    this.renderRoot.querySelector('[role="tab"][aria-selected="true"]')?.focus();
  }
  /** The rendered tab button of `tab`, or null before the first render. */
  tabButton(tab) {
    return this.renderRoot.querySelector(`[role="tab"][data-tab="${tab}"]`);
  }
  /** The rendered File button, or null before the first render and while `no-file` hides it. */
  fileButton() {
    if (this.noFile) return null;
    return this.renderRoot.querySelector(".file");
  }
  /**
   * Hide or show the tab of panel `tab` for one reason (`contextual`, `custom`, ...). The tab shows
   * only while no reason hides it, so a table's tools and a customisation do not undo each other.
   */
  setTabHidden(tab, reason, hidden) {
    const panel = this.panels().find((item) => item.dataset.ribbonTab === tab);
    if (!panel) return;
    const reasons = new Set((panel.dataset.tabHiddenBy ?? "").split(" ").filter(Boolean));
    if (hidden) reasons.add(reason);
    else reasons.delete(reason);
    if (reasons.size) panel.dataset.tabHiddenBy = [...reasons].join(" ");
    else delete panel.dataset.tabHiddenBy;
    panel.toggleAttribute("data-tab-hidden", reasons.size > 0);
  }
  panels() {
    return [...this.children].filter(
      (child) => child instanceof HTMLElement && !!child.dataset.ribbonTab
    );
  }
  /** The panels that have a tab: those not marked `data-tab-hidden`. */
  shown() {
    return this.panels().filter((panel) => panel.dataset.tabHidden === void 0);
  }
  /** Read the tabs off the panels (on connection and whenever the slotted panels change). */
  build() {
    this.tabs = this.items ? tabsFromItems(this.items) : tabsFromPanels(this.shown());
  }
  /** The user's own collapse choice; it wins over the automatic one on short viewports. */
  userCollapsed;
  shortQuery;
  /** Collapses to the tab row on a short viewport (phone landscape) unless the user chose. */
  applyAuto = () => {
    if (!this.collapsible) return;
    const next2 = resolveCollapsed(this.shortQuery?.matches ?? false, this.userCollapsed);
    if (next2 === this.collapsed) return;
    this.collapsed = next2;
    this.peek = false;
  };
  setCollapsed(value) {
    this.userCollapsed = value;
    if (value === this.collapsed) return;
    this.collapsed = value;
    this.peek = false;
    this.fire("office-ribbon-collapse", { collapsed: value });
  }
  onOutside = (event) => {
    if (!event.composedPath().includes(this)) this.peek = false;
  };
  onTabDoubleClick(event) {
    if (this.collapsible && event.target.closest?.('[role="tab"]'))
      this.setCollapsed(!this.collapsed);
  }
  /** A command run from an overlaid panel closes it; a menu opener keeps it open. */
  onPanelClick(event) {
    if (!this.collapsed || !this.peek) return;
    const button = event.target.closest?.("button");
    if (button && !button.hasAttribute("aria-haspopup") && !button.closest('[role="tablist"]'))
      this.peek = false;
  }
  willUpdate(changed) {
    if (changed.has("items")) this.build();
    if (changed.has("collapsible")) this.applyAuto();
    if (changed.has("peek")) {
      const doc = this.ownerDocument;
      if (this.peek) doc.addEventListener("pointerdown", this.onOutside, true);
      else doc.removeEventListener("pointerdown", this.onOutside, true);
    }
  }
  choose(tab) {
    if (this.collapsible && this.collapsed) this.peek = true;
    if (tab === this.selected && !this.items) return;
    if (this.fire("office-ribbon-select", { tab }, true)) this.selected = tab;
  }
  onTabClick(event) {
    const tab = event.target.closest?.('[role="tab"]');
    if (tab) this.choose(tab.dataset.tab);
  }
  /** Ctrl+F1 and Escape work from anywhere in the ribbon, panels included. */
  onHostKey = (event) => {
    if (this.collapsible && event.key === "F1" && event.ctrlKey) {
      event.preventDefault();
      this.setCollapsed(!this.collapsed);
    } else if (event.key === "Escape" && this.peek) this.peek = false;
  };
  onKey(event) {
    const tabs = [...this.renderRoot.querySelectorAll('[role="tab"]')];
    const focused = event.target.closest?.('[role="tab"]');
    const at = focused ? tabs.indexOf(focused) : tabs.findIndex((tab) => tab.dataset.tab === this.selected);
    const next2 = tabForKey(tabs, at, event.key);
    if (!next2) return;
    event.preventDefault();
    const id = next2.dataset.tab;
    if (!this.items?.some((item) => item.id === id && item.activateOnFocus === false))
      this.choose(id);
    if (this.items) next2.focus();
    else this.focusTab();
  }
  /** Rebuild the tab row when a panel's label or visibility flag changes. */
  watcher;
  connectedCallback() {
    this.build();
    super.connectedCallback();
    this.addEventListener("keydown", this.onHostKey);
    this.shortQuery = this.ownerDocument.defaultView?.matchMedia?.(SHORT_VIEWPORT_MEDIA);
    this.shortQuery?.addEventListener("change", this.applyAuto);
    this.tabCue.ensure();
    this.applyAuto();
    const Observer = this.ownerDocument.defaultView?.MutationObserver;
    this.watcher = Observer ? new Observer(() => this.build()) : void 0;
    this.watcher?.observe(this, {
      attributes: true,
      subtree: true,
      attributeFilter: ["data-tab-hidden", "data-label"]
    });
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.removeEventListener("keydown", this.onHostKey);
    this.watcher?.disconnect();
    this.tabCue.stop();
    this.shortQuery?.removeEventListener("change", this.applyAuto);
    this.ownerDocument.removeEventListener("pointerdown", this.onOutside, true);
    this.watcher = void 0;
  }
  /** The selection and tab row the active tab was last scrolled into view for. */
  revealed;
  /** Exactly one panel shows. */
  updated() {
    const selected = this.selected;
    if (this.isConnected) this.tabCue.ensure();
    const hideAll = this.collapsed && !this.peek;
    if (!this.items)
      for (const panel of this.panels())
        panel.hidden = hideAll || panel.dataset.ribbonTab !== selected;
    if (this.revealed?.selected === selected && this.revealed.tabs === this.tabs) return;
    this.revealed = { selected, tabs: this.tabs };
    revealTab(this.tabButton(selected));
  }
  render() {
    const selected = this.selected;
    return lit.html`
			<div class="head" part="head">
				<slot name="quick-access"></slot>
				<button
					class="file"
					part="file"
					type="button"
					aria-haspopup="dialog"
					aria-expanded=${String(this.fileExpanded === "true")}
					data-keytip=${ifDefined_js.ifDefined(this.noFile ? void 0 : this.fileKeytip ?? void 0)}
					?hidden=${chunkTZF262D7_cjs.present(this.noFile)}
					@click=${() => this.fire("office-ribbon-file", {})}
					>${this.fileLabel ?? "File"}</button
				>
				<div
					role="tablist"
					part="tabs"
					aria-label=${this.label ?? "Ribbon"}
					@click=${this.onTabClick}
					@keydown=${this.onKey}
					@dblclick=${this.onTabDoubleClick}
				>
					${this.tabs.map(
      (tab) => lit.html`<button
								type="button"
								role="tab"
								id="tab-${tab.id}"
								data-tab=${tab.id}
								data-contextual=${ifDefined_js.ifDefined(tab.contextual ? "" : void 0)}
								data-keytip=${ifDefined_js.ifDefined(tab.keytip)}
								data-keytip-panel=${ifDefined_js.ifDefined(tab.keytipPanel)}
								title=${ifDefined_js.ifDefined(tab.title)}
								aria-selected=${String(tab.id === selected)}
								tabindex=${tab.id === selected ? 0 : -1}
								>${tab.label}</button
							>`
    )}
				</div>
				<slot name="search"></slot>
				<slot name="end"></slot>
				<slot name="actions" part="actions"></slot>
				<button
					class="collapse"
					part="collapse"
					type="button"
					aria-pressed=${String(this.collapsed)}
					aria-label=${this.collapseLabel ?? "Collapse the ribbon"}
					title=${this.collapseLabel ?? "Collapse the ribbon"}
					?hidden=${!this.collapsible}
					@click=${() => this.setCollapsed(!this.collapsed)}
				>
					${chunkYKQC6SDC_cjs.glyph("chevronLeft", "glyph")}
				</button>
			</div>
			<slot @slotchange=${this.build} @click=${this.onPanelClick}></slot>
		`;
  }
};
var defineRibbon = chunkTZF262D7_cjs.definer("office-ui-ribbon", () => OfficeUiRibbon);

// raw-css:src/ribbon/ribbon-actions.css?raw
var ribbon_actions_default = ":host {\n	display: inline-flex;\n	flex: none;\n	align-items: center;\n	gap: var(--office-space-1-5);\n	padding-inline-start: var(--office-space-2);\n	color: var(--office-foreground);\n	font: inherit;\n	font-size: var(--office-font-size);\n}\n[hidden] {\n	display: none !important;\n}\n.glyph {\n	flex: none;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.glyph:not([data-painted]) {\n	display: none;\n}\n.mode {\n	position: relative;\n	display: inline-flex;\n	align-items: center;\n	height: var(--office-control-height-md);\n}\n.mode > .glyph {\n	position: absolute;\n	inset-inline-start: var(--office-space-2);\n	pointer-events: none;\n}\n.mode-select {\n	height: var(--office-control-height-md);\n	padding: 0 var(--office-space-1-5) 0 calc(var(--office-space-2) * 2 + var(--office-icon-size-md));\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n	cursor: pointer;\n}\nbutton {\n	position: relative;\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n	height: var(--office-control-height-md);\n	padding: 0 var(--office-space-2-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	background: transparent;\n	color: var(--office-foreground);\n	font: inherit;\n	white-space: nowrap;\n	cursor: pointer;\n}\n.comments:hover {\n	background: var(--office-surface);\n}\n.comments[aria-pressed='true'] {\n	background: var(--office-selected);\n}\n.badge {\n	min-width: var(--office-space-4);\n	padding: 0 var(--office-space-1);\n	border-radius: var(--office-radius-full);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n	font-size: var(--office-font-size-2xs);\n	line-height: var(--office-space-4);\n	text-align: center;\n}\n.share {\n	padding: 0 var(--office-space-3);\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\n.share:hover,\n.share[aria-pressed='true'] {\n	/* Darkened here rather than read from --office-accent-hover, which resolves where the theme\n	   is installed and so would miss a product's own accent. */\n	filter: brightness(0.88);\n}\n.mode-select:focus-visible,\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n/* Narrow windows keep the icons and drop the labels, as Office's simplified layout does. */\n@media (max-width: 900px) {\n	.label {\n		display: none;\n	}\n	button {\n		padding: 0 var(--office-space-1-5);\n	}\n}\n\n/* Forced colours: selected, current and pressed states keep a system highlight. */\n@media (forced-colors: active) {\n	.comments[aria-pressed='true'] {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";

// src/ribbon/ribbon-actions.ts
var OfficeUiRibbonActions = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static modeEvent = "office-ribbon-mode";
  static commentsEvent = "office-ribbon-comments";
  static shareEvent = "office-ribbon-share";
  static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_actions_default);
  static properties = {
    modes: { attribute: false },
    mode: { type: String },
    modeLabel: { attribute: "mode-label", type: String },
    commentsLabel: { attribute: "comments-label", type: String },
    commentsTitle: { attribute: "comments-title", type: String },
    commentsPressed: { attribute: "comments-pressed", ...chunkYKQC6SDC_cjs.flag },
    commentsCount: { attribute: "comments-count", type: Number },
    noComments: { attribute: "no-comments", ...chunkYKQC6SDC_cjs.flag },
    shareLabel: { attribute: "share-label", type: String },
    shareTitle: { attribute: "share-title", type: String },
    sharePressed: { attribute: "share-pressed", ...chunkYKQC6SDC_cjs.flag },
    noShare: { attribute: "no-share", ...chunkYKQC6SDC_cjs.flag }
  };
  constructor() {
    super();
    this.modes = [];
    this.mode = "";
    this.modeLabel = "Editing mode";
    this.commentsLabel = "Comments";
    this.commentsTitle = null;
    this.commentsPressed = false;
    this.commentsCount = 0;
    this.noComments = false;
    this.shareLabel = "Share";
    this.shareTitle = null;
    this.sharePressed = false;
    this.noShare = false;
  }
  /** The rendered control of a part, or null before the first render. */
  control(part) {
    return this.renderRoot.querySelector(`[part="${part}"]`);
  }
  onMode(event) {
    event.stopPropagation();
    const select = event.target;
    const mode = select.value;
    select.value = this.mode;
    if (mode !== this.mode) this.fire(this.events().modeEvent, { mode });
  }
  events() {
    return this.constructor;
  }
  updated() {
    const select = this.control("mode-select");
    if (select && select.value !== this.mode) select.value = this.mode;
  }
  render() {
    const modes = this.modes ?? [];
    const count = Number(this.commentsCount) || 0;
    const commentsTitle = this.commentsTitle ?? this.commentsLabel;
    const shareTitle = this.shareTitle ?? this.shareLabel;
    return lit.html`<label class="mode" part="mode" ?hidden=${modes.length === 0}>${chunkYKQC6SDC_cjs.glyph("pencil", "glyph")}<select class="mode-select" part="mode-select" aria-label=${this.modeLabel} title=${this.modeLabel} @change=${this.onMode}>${modes.map((option) => lit.html`<option value=${option.value} ?selected=${option.value === this.mode}>${option.label}</option>`)}</select></label><button class="comments" part="comments" type="button" aria-label=${this.commentsLabel} title=${count > 0 ? `${commentsTitle} (${count})` : commentsTitle} aria-pressed=${String(chunkTZF262D7_cjs.present(this.commentsPressed))} ?hidden=${chunkTZF262D7_cjs.present(this.noComments)} @click=${() => this.fire(this.events().commentsEvent, {})}>${chunkYKQC6SDC_cjs.glyph("message", "glyph")}<span class="label">${this.commentsLabel}</span>${count > 0 ? lit.html`<span class="badge" aria-hidden="true">${count}</span>` : ""}</button><button class="share" part="share" type="button" aria-label=${this.shareLabel} title=${shareTitle} aria-pressed=${String(chunkTZF262D7_cjs.present(this.sharePressed))} ?hidden=${chunkTZF262D7_cjs.present(this.noShare)} @click=${() => this.fire(this.events().shareEvent, {})}>${chunkYKQC6SDC_cjs.glyph("share", "glyph")}<span class="label">${this.shareLabel}</span></button>`;
  }
};
var defineRibbonActions = chunkTZF262D7_cjs.definer("office-ui-ribbon-actions", () => OfficeUiRibbonActions);

// raw-css:src/ribbon/ribbon-section.css?raw
var ribbon_section_default = "/* Fill the ribbon row as a group does, so a group's caption keeps its place inside a section. */\n:host {\n	display: inline-flex;\n	align-self: stretch;\n	align-items: stretch;\n}\n::slotted(*) {\n	flex: none;\n}\n";

// src/ribbon/ribbon-section.ts
var COLUMN_STYLE = { display: "flex", flexDirection: "column", gap: chunk3CBZLIWH_cjs.tok("--office-space-0") };
function setOptional(el, name, value) {
  if (value === void 0) el.removeAttribute(name);
  else el.setAttribute(name, String(value));
}
function syncCommand(el, command, idAttribute) {
  el.setAttribute(idAttribute, command.id);
  el.setAttribute("label", command.label);
  el.setAttribute("title", command.title ?? command.label);
  el.setAttribute("icon", command.icon);
  if (command.badge) el.setAttribute("badge", String(command.badge));
  else el.removeAttribute("badge");
  if (command.size) el.setAttribute("size", command.size);
  for (const name of ["disabled", "active", "compact", "hidden", "caret"])
    el.toggleAttribute(name, command[name] === true);
  setOptional(el, "pressed", command.pressed);
  setOptional(el, "expanded", command.expanded);
}
var OfficeUiRibbonSection = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_section_default);
  static groupTag = "office-ui-ribbon-group";
  static commandTag = "office-ui-button";
  static groupIdAttribute = "data-ribbon-group";
  static commandIdAttribute = "command";
  #groups = [];
  #groupNodes = /* @__PURE__ */ new Map();
  #commandNodes = /* @__PURE__ */ new Map();
  render() {
    return lit.html`<slot></slot>`;
  }
  get groups() {
    return this.#groups;
  }
  set groups(value) {
    this.#groups = value ?? [];
    this.#render();
  }
  connectedCallback() {
    super.connectedCallback();
    this.#render();
  }
  /**
   * The groups and commands are light-DOM children keyed by id and patched in place (so focus
   * and a product's tags and id attributes survive), which a shadow template cannot express.
   */
  #render() {
    const statics = this.constructor;
    const doc = this.ownerDocument;
    const model = this.#groups;
    const wantedGroups = new Set(model.map((group) => group.id));
    const wantedCommands = new Set(model.flatMap((g) => g.commands.map((c) => c.id)));
    for (const [id, el] of this.#commandNodes)
      if (!wantedCommands.has(id)) {
        el.remove();
        this.#commandNodes.delete(id);
      }
    for (const [id, group] of this.#groupNodes)
      if (!wantedGroups.has(id)) {
        group.el.remove();
        this.#groupNodes.delete(id);
      }
    for (const [index, group] of model.entries()) {
      let node = this.#groupNodes.get(group.id);
      if (!node) {
        node = { el: doc.createElement(statics.groupTag), columns: /* @__PURE__ */ new Map() };
        this.#groupNodes.set(group.id, node);
      }
      node.el.setAttribute(statics.groupIdAttribute, group.id);
      node.el.setAttribute("label", group.label);
      if (this.children[index] !== node.el)
        this.insertBefore(node.el, this.children[index] ?? null);
      const offsets = /* @__PURE__ */ new Map();
      for (const command of group.commands) {
        let parent = node.el;
        if (command.column !== void 0) {
          let column = node.columns.get(command.column);
          if (!column) {
            column = doc.createElement("div");
            Object.assign(column.style, COLUMN_STYLE);
            node.columns.set(command.column, column);
            node.el.append(column);
          }
          parent = column;
        }
        let el = this.#commandNodes.get(command.id);
        if (!el) {
          el = doc.createElement(statics.commandTag);
          this.#commandNodes.set(command.id, el);
        }
        syncCommand(el, command, statics.commandIdAttribute);
        const offset = offsets.get(parent) ?? 0;
        if (parent.children[offset] !== el)
          parent.insertBefore(el, parent.children[offset] ?? null);
        offsets.set(parent, offset + 1);
      }
    }
  }
};
var defineRibbonSection = chunkTZF262D7_cjs.definer(
  "office-ui-ribbon-section",
  () => OfficeUiRibbonSection,
  [chunkBI5RL2PV_cjs.defineRibbonGroup, chunkBI5RL2PV_cjs.defineButton]
);

// raw-css:src/form/switch.css?raw
var switch_default = "/* Switch metrics are tokens so a host (a title bar) can size it: --office-switch-width, -height,\n * -border-width, -knob-size, -knob-offset, -knob-travel, -track, -track-on, -thumb, -thumb-on. */\n:host {\n	--_w: var(--office-switch-width);\n	--_h: var(--office-switch-height);\n	--_b: var(--office-switch-border-width);\n	--_k: var(--office-switch-knob-size);\n	--_o: var(--office-switch-knob-offset);\n	display: inline-block;\n	box-sizing: border-box;\n	position: relative;\n	width: var(--_w);\n	height: var(--_h);\n	flex: none;\n	border: var(--_b) solid var(--office-switch-border);\n	border-radius: var(--office-radius-full);\n	background: var(--office-switch-track);\n	cursor: pointer;\n	vertical-align: middle;\n	touch-action: manipulation;\n	transition: background-color var(--office-duration);\n}\n.knob {\n	display: block;\n	position: absolute;\n	top: calc((var(--_h) - 2 * var(--_b) - var(--_k)) / 2);\n	left: var(--_o);\n	width: var(--_k);\n	height: var(--_k);\n	border-radius: 50%;\n	background: var(--office-switch-thumb);\n	box-shadow: var(--office-shadow-sm);\n	transition: transform var(--office-duration);\n}\n:host([checked]) {\n	border-color: var(--office-switch-track-on);\n	background: var(--office-switch-track-on);\n}\n:host([checked]) .knob {\n	transform: translateX(\n		var(--office-switch-knob-travel, calc(var(--_w) - var(--_k) - 2 * var(--_o) - 2 * var(--_b)))\n	);\n	background: var(--office-switch-thumb-on);\n}\n:host(:focus-visible) {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n:host([disabled]) {\n	opacity: 0.5;\n	cursor: not-allowed;\n}\nsvg {\n	display: none;\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	:host {\n		--_w: var(--office-switch-width-touch);\n		--_h: var(--office-switch-height-touch);\n		--_k: var(--office-switch-knob-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	:host {\n		border-color: CanvasText;\n		background: Canvas;\n		forced-color-adjust: none;\n	}\n	.knob {\n		background: CanvasText;\n	}\n	:host([checked]) {\n		border-color: Highlight;\n		background: Highlight;\n	}\n	:host([checked]) .knob {\n		background: HighlightText;\n	}\n}\n";

// src/form/switch.ts
var OfficeUiSwitch = class extends chunkANJCNHMY_cjs.OfficeUiCheckable {
  static styles = chunkYKQC6SDC_cjs.controlStyles(switch_default);
  semantics = "switch";
  render() {
    return lit.html`${this.renderCheck()}<span class="knob" part="knob"></span>`;
  }
};
var defineSwitch = chunkTZF262D7_cjs.definer("office-ui-switch", () => OfficeUiSwitch);

// src/menu/menu-model.ts
var EMPTY_MENU_STATE = { x: 0, y: 0, label: "", items: [] };
function nextEnabledIndex(items, from, step2) {
  const count = items.length;
  for (let offset = 1; offset <= count; offset += 1) {
    const index = ((from + step2 * offset) % count + count) % count;
    if (!items[index]?.disabled) return index;
  }
  return -1;
}
function typeAheadIndex(items, from, query) {
  const needle = query.toLowerCase();
  const cycling = [...needle].every((char) => char === needle[0]);
  const prefix = cycling ? needle[0] : needle;
  for (let offset = cycling ? 1 : 0; offset <= items.length; offset += 1) {
    const index = (from + offset + items.length) % items.length;
    const item = items[index];
    if (item && !item.disabled && item.label.trim().toLowerCase().startsWith(prefix ?? ""))
      return index;
  }
  return -1;
}
function clampFlyoutPosition(input) {
  const margin = input.margin ?? 8;
  const maxLeft = input.viewportWidth - input.width - margin;
  const maxTop = input.viewportHeight - input.height - margin;
  return {
    left: Math.max(margin, input.width > 0 ? Math.min(input.x, maxLeft) : input.x),
    top: Math.max(margin, input.height > 0 ? Math.min(input.y, maxTop) : input.y)
  };
}

// raw-css:src/menu/context-menu.css?raw
var context_menu_default = ":host {\n	display: contents;\n}\n:host([data-controlled]) {\n	display: block;\n	position: fixed;\n	z-index: var(--office-z-popover);\n	color: var(--office-popover-foreground);\n	font: var(--office-font-size-sm) / var(--office-line-height) var(--office-font);\n}\n:host([data-controlled][hidden]) {\n	display: none;\n}\n\n/* Children mode: a popover panel around the slotted menu items. */\n.panel {\n	position: fixed;\n	inset: auto;\n	margin: 0;\n	min-width: var(--office-context-menu-min-width);\n	padding: var(--office-space-1);\n	box-sizing: border-box;\n	background: var(--office-background);\n	color: var(--office-foreground);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--_office-look-menu-radius, var(--office-radius));\n	box-shadow: var(--_office-look-menu-shadow, var(--office-shadow));\n	font-family: var(--office-font);\n}\n.panel[hidden] {\n	display: none;\n}\n\n/* Controlled mode: the host is the fixed box; rows are drawn here from `state`. */\n.menu {\n	box-sizing: border-box;\n	display: flex;\n	flex-direction: column;\n	min-width: var(--office-menu-min-width);\n	max-height: calc(100vh - 2 * var(--office-space-2));\n	overflow-y: auto;\n	padding: var(--office-space-1-5) 0;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-popover);\n	color: inherit;\n	box-shadow: var(--office-shadow-lg);\n	-webkit-user-select: none;\n	user-select: none;\n}\n.menu:focus {\n	outline: none;\n}\n.item {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n	width: 100%;\n	min-height: var(--office-field-height);\n	padding: var(--office-space-1-5) var(--office-space-3);\n	border: 0;\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	text-align: start;\n	white-space: nowrap;\n	cursor: pointer;\n}\n.item:hover:not(:disabled),\n.item:focus:not(:disabled) {\n	background: var(--office-selected);\n	outline: none;\n}\n.item:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n.item:disabled {\n	opacity: 0.45;\n	cursor: default;\n}\n.item.danger {\n	color: var(--office-danger);\n}\n.item svg {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	flex: none;\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.check {\n	flex: none;\n	width: var(--office-icon-size);\n	text-align: center;\n}\n.shortcut {\n	margin-inline-start: auto;\n	padding-inline-start: var(--office-space-4);\n	color: var(--office-muted-foreground);\n}\n.separator {\n	height: var(--office-border-width);\n	margin: var(--office-space-1) 0;\n	background: var(--office-border);\n}\n.heading {\n	padding: var(--office-space-1-5) var(--office-space-3) var(--office-space-0);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-2xs);\n	font-weight: var(--office-font-weight-bold);\n	letter-spacing: 0.06em;\n	text-transform: uppercase;\n}\n\n@media (pointer: coarse) {\n	.item {\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.panel,\n	.menu {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n		box-shadow: none;\n	}\n	.item,\n	.item.danger {\n		color: CanvasText;\n	}\n	.item:disabled {\n		color: GrayText;\n		opacity: 1;\n	}\n	.item:hover:not(:disabled),\n	.item:focus:not(:disabled) {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n	.separator {\n		background: CanvasText;\n	}\n	.heading {\n		color: CanvasText;\n	}\n}\n";

// src/menu/context-menu.ts
var ITEMS = "office-ui-menu-item:not([disabled]):not([hidden])";
var TYPE_AHEAD_MS = 700;
var openMenus = /* @__PURE__ */ new WeakMap();
var stateChanged = (next2, old) => JSON.stringify(next2) !== JSON.stringify(old);
var OfficeUiContextMenu = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static requestEvent = "office-menu-request";
  static closeEvent = "office-menu-close";
  static markerPattern = /^data-[a-z0-9-]+$/;
  static styles = chunkYKQC6SDC_cjs.controlStyles(context_menu_default);
  static properties = {
    label: { type: String },
    open: { attribute: "data-open", ...chunkYKQC6SDC_cjs.flag }
  };
  model = EMPTY_MENU_STATE;
  controlled = false;
  returnFocus = null;
  outside;
  active = -1;
  focused = false;
  query = "";
  queryTimer;
  markers = [];
  listening = false;
  opener = null;
  constructor() {
    super();
    this.label = null;
    this.open = false;
    this.addEventListener("office-command", () => this.close());
  }
  // ---- Shared -------------------------------------------------------------------------
  get panel() {
    return this.renderRoot.querySelector(".panel");
  }
  get rows() {
    return [...this.renderRoot.querySelectorAll(".item")];
  }
  config() {
    return this.constructor;
  }
  connectedCallback() {
    const reconnect = this.hasUpdated;
    if (this.controlled) this.opener = this.deepActive();
    super.connectedCallback();
    if (this.controlled && reconnect) this.settle();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.close();
    if (!this.controlled) return;
    this.stopListening();
    clearTimeout(this.queryTimer);
    this.focused = false;
    const opener = this.opener;
    this.opener = null;
    const active2 = this.ownerDocument.activeElement;
    if (opener?.isConnected && (!active2 || active2 === this.ownerDocument.body))
      opener.focus({ preventScroll: true });
  }
  typeAhead(items, from, key) {
    this.query += key;
    clearTimeout(this.queryTimer);
    this.queryTimer = setTimeout(() => this.query = "", TYPE_AHEAD_MS);
    return typeAheadIndex(items, from, this.query);
  }
  isTypeAhead(event) {
    return event.key.length === 1 && event.key !== " " && !event.ctrlKey && !event.metaKey && !event.altKey;
  }
  // ---- Children mode ------------------------------------------------------------------
  items() {
    return [...this.querySelectorAll(ITEMS)];
  }
  /** Show at client coordinates; focus the first enabled item. */
  openAt(x, y, opener = this.deepActive()) {
    const doc = this.ownerDocument;
    const panel = this.panel;
    if (!panel) return;
    this.returnFocus = opener;
    if (panel.hasAttribute("popover")) {
      if (!this.open) panel.showPopover?.();
    } else {
      this.outside ??= (event) => {
        if (!event.composedPath().includes(this)) this.close();
      };
      doc.addEventListener("pointerdown", this.outside, true);
    }
    this.open = true;
    const view = doc.defaultView;
    const { left, top } = clampFlyoutPosition({
      x,
      y,
      width: panel.offsetWidth,
      height: panel.offsetHeight,
      viewportWidth: view?.innerWidth ?? x,
      viewportHeight: view?.innerHeight ?? y,
      margin: 4
    });
    panel.style.left = `${Math.round(left)}px`;
    panel.style.top = `${Math.round(top)}px`;
    this.items()[0]?.focus();
  }
  close() {
    if (!this.open) return;
    const panel = this.panel;
    if (panel?.hasAttribute("popover")) {
      try {
        panel.hidePopover?.();
      } catch {
      }
    }
    this.closed(true);
  }
  closed(restoreFocus) {
    if (!this.open) return;
    this.open = false;
    if (this.outside) this.ownerDocument.removeEventListener("pointerdown", this.outside, true);
    if (restoreFocus) this.returnFocus?.focus?.();
    this.returnFocus = null;
  }
  onChildKey(event) {
    const items = this.items();
    const from = items.findIndex(
      (item) => item === event.target || item.contains(event.target)
    );
    const move = (index) => {
      event.preventDefault();
      items[(index + items.length) % items.length]?.focus();
    };
    if (event.key === "ArrowDown") move(from + 1);
    else if (event.key === "ArrowUp") move(from - 1);
    else if (event.key === "Home") move(0);
    else if (event.key === "End") move(items.length - 1);
    else if (event.key === "Escape" || event.key === "Tab") {
      if (event.key === "Escape") event.preventDefault();
      this.close();
    } else if (this.isTypeAhead(event)) {
      const labels = items.map((item) => ({
        label: item.getAttribute("label") ?? item.textContent ?? ""
      }));
      const target = this.typeAhead(labels, from, event.key);
      if (target >= 0) move(target);
    }
  }
  // ---- Controlled mode ----------------------------------------------------------------
  get state() {
    return this.model;
  }
  set state(value) {
    const old = this.model;
    this.model = value;
    if (!this.controlled) {
      this.controlled = true;
      this.toggleAttribute("data-controlled", true);
      if (this.isConnected) this.opener = this.deepActive();
    }
    if (stateChanged(value, old)) this.requestUpdate("state", old);
  }
  deepActive() {
    let node = this.ownerDocument.activeElement;
    while (node?.shadowRoot?.activeElement) node = node.shadowRoot.activeElement;
    return node instanceof HTMLElement && node !== this.ownerDocument.body ? node : null;
  }
  willUpdate(changed) {
    if (!this.controlled) return;
    if (changed.has("state")) {
      const { items, markers, zIndex } = this.model;
      this.toggleAttribute("hidden", items.length === 0);
      this.applyMarkers(markers ?? []);
      this.hostWrite(() => {
        if (zIndex !== void 0) this.style.zIndex = String(zIndex);
        else this.style.removeProperty("z-index");
      });
      const same = items[this.active];
      this.active = same && !same.disabled ? this.active : nextEnabledIndex(items, -1, 1);
    }
  }
  updated(changed) {
    if (this.controlled && changed.has("state")) this.settle();
  }
  /** Position the open menu, listen for dismissal and keep focus on the active row. */
  settle() {
    const { items, autoFocus } = this.model;
    if (items.length === 0) {
      this.stopListening();
      this.focused = false;
      return;
    }
    if (!this.isConnected) return;
    this.place();
    this.listen();
    if (!this.focused && autoFocus !== false) {
      this.focused = true;
      this.focusRow(nextEnabledIndex(items, -1, 1));
    } else if (this.focused && this.active >= 0)
      this.rows[this.active]?.focus({ preventScroll: true });
  }
  applyMarkers(next2) {
    for (const name of this.markers) this.removeAttribute(name);
    const pattern = this.config().markerPattern;
    this.markers = next2.filter((name) => pattern.test(name));
    for (const name of this.markers) this.setAttribute(name, "true");
  }
  place() {
    const view = this.ownerDocument.defaultView;
    this.style.left = `${this.model.x}px`;
    this.style.top = `${this.model.y}px`;
    const box = this.getBoundingClientRect();
    const { left, top } = clampFlyoutPosition({
      x: this.model.x,
      y: this.model.y,
      width: box.width,
      height: box.height,
      viewportWidth: view?.innerWidth ?? box.right,
      viewportHeight: view?.innerHeight ?? box.bottom
    });
    this.style.left = `${left}px`;
    this.style.top = `${top}px`;
  }
  focusRow(index) {
    if (index < 0) return;
    this.active = index;
    const rows = this.rows;
    rows.forEach((row2, at) => row2.tabIndex = at === index ? 0 : -1);
    rows[index]?.focus({ preventScroll: true });
  }
  onRowKey(event) {
    const items = this.model.items;
    let target = -2;
    if (event.key === "ArrowDown") target = nextEnabledIndex(items, this.active, 1);
    else if (event.key === "ArrowUp") target = nextEnabledIndex(items, this.active, -1);
    else if (event.key === "Home") target = nextEnabledIndex(items, -1, 1);
    else if (event.key === "End") target = nextEnabledIndex(items, items.length, -1);
    else if (this.isTypeAhead(event)) target = this.typeAhead(items, this.active, event.key);
    if (target === -2) return;
    event.preventDefault();
    this.focusRow(target);
  }
  onRowOver(event) {
    const row2 = event.target?.closest("button");
    const index = row2 ? this.rows.indexOf(row2) : -1;
    if (index >= 0 && !row2?.disabled && index !== this.active) this.focusRow(index);
  }
  dismiss(reason) {
    this.fire(this.config().closeEvent, { reason });
  }
  onDocumentKey = (event) => {
    if (openMenus.get(this.ownerDocument)?.at(-1) !== this) return;
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      this.dismiss("escape");
    } else if (event.key === "Tab") this.dismiss("tab");
  };
  onDocumentPointer = (event) => {
    if (!event.composedPath().includes(this)) this.dismiss("outside");
  };
  listen() {
    if (this.listening) return;
    this.listening = true;
    const doc = this.ownerDocument;
    openMenus.set(doc, [...openMenus.get(doc) ?? [], this]);
    doc.addEventListener("keydown", this.onDocumentKey, true);
    doc.addEventListener("pointerdown", this.onDocumentPointer, true);
  }
  stopListening() {
    if (!this.listening) return;
    this.listening = false;
    const doc = this.ownerDocument;
    openMenus.set(
      doc,
      (openMenus.get(doc) ?? []).filter((menu) => menu !== this)
    );
    doc.removeEventListener("keydown", this.onDocumentKey, true);
    doc.removeEventListener("pointerdown", this.onDocumentPointer, true);
  }
  // ---- Templates ----------------------------------------------------------------------
  row(item, index) {
    const checkable = item.checked !== void 0;
    return lit.html`<button
			type="button"
			class=${item.danger ? "item danger" : "item"}
			data-item-id=${item.id}
			title=${ifDefined_js.ifDefined(item.title)}
			aria-keyshortcuts=${ifDefined_js.ifDefined(item.shortcut)}
			role=${checkable ? "menuitemcheckbox" : "menuitem"}
			aria-checked=${ifDefined_js.ifDefined(checkable ? String(item.checked) : void 0)}
			aria-disabled=${ifDefined_js.ifDefined(item.disabled ? "true" : void 0)}
			tabindex=${index === this.active ? 0 : -1}
			?disabled=${Boolean(item.disabled)}
			@click=${() => this.fire(this.config().requestEvent, { id: item.id })}
			>${checkable ? lit.html`<span class="check" aria-hidden="true">${item.checked ? "\u2713" : ""}</span>` : ""}${item.icon ? chunkYKQC6SDC_cjs.glyph(item.icon, "icon") : ""}${item.label}${item.shortcut ? lit.html`<span class="shortcut" aria-hidden="true">${item.shortcut}</span>` : ""}</button
		>`;
  }
  /** Rows with their rules and headings; a heading opens a labelled group for the rows after it. */
  rowTemplates() {
    const out = [];
    let group;
    const closeGroup = () => {
      if (!group) return;
      out.push(
        lit.html`<div role="group" aria-label=${group.heading}>
					<div class="heading" aria-hidden="true">${group.heading}</div>${group.rows}</div
				>`
      );
      group = void 0;
    };
    this.model.items.forEach((item, index) => {
      if (item.separatorBefore || item.heading) closeGroup();
      if (item.separatorBefore) out.push(lit.html`<div class="separator" role="separator"></div>`);
      if (item.heading) group = { heading: item.heading, rows: [] };
      (group ? group.rows : out).push(this.row(item, index));
    });
    closeGroup();
    return out;
  }
  render() {
    if (this.controlled)
      return lit.html`
				<div
					class="menu"
					role="menu"
					aria-orientation="vertical"
					aria-label=${this.model.label}
					tabindex="-1"
					?hidden=${this.model.items.length === 0}
					@keydown=${this.onRowKey}
					@pointerover=${this.onRowOver}
					@contextmenu=${(event) => event.preventDefault()}
					>${this.rowTemplates()}</div
				>
			`;
    const popover = typeof HTMLElement.prototype.showPopover === "function";
    return lit.html`
			<div
				class="panel"
				role="menu"
				aria-label=${this.label ?? "Context menu"}
				popover=${ifDefined_js.ifDefined(popover ? "auto" : void 0)}
				?hidden=${!popover && !chunkTZF262D7_cjs.present(this.open)}
				@toggle=${(event) => event.newState === "closed" && this.closed(false)}
				@keydown=${this.onChildKey}
			>
				<slot></slot>
			</div>
		`;
  }
};
var defineContextMenu = chunkTZF262D7_cjs.definer("office-ui-context-menu", () => OfficeUiContextMenu);
function orderedList(host, control2, disabled) {
  const ids = String(host.draft[control2.key] ?? "").split(",").filter(Boolean);
  const choices2 = new Map(control2.choices.map((choice2) => [choice2.value, choice2.label]));
  const shown = ids.filter((id) => choices2.has(id));
  const available = control2.choices.filter((choice2) => !ids.includes(choice2.value));
  const set = (ids2) => host.set(control2.key, ids2.join(","));
  const add = (event) => {
    if (!(event.currentTarget instanceof HTMLButtonElement)) return;
    const select = event.currentTarget.parentElement?.querySelector("select");
    if (!select?.value || !choices2.has(select.value) || ids.includes(select.value)) return;
    set([...ids, select.value]);
    if (!select.disabled) select.focus();
    else
      select.closest(".ordered-list")?.querySelector("li:last-child button")?.focus();
  };
  const move = (event, id, target) => {
    if (!target || !(event.currentTarget instanceof HTMLButtonElement)) return;
    const button = event.currentTarget;
    set(ids.map((value) => value === id ? target : value === target ? id : value));
    button.focus();
  };
  const remove = (event, id) => {
    if (!(event.currentTarget instanceof HTMLButtonElement)) return;
    const list2 = event.currentTarget.closest(".ordered-list");
    set(ids.filter((value) => value !== id));
    list2?.querySelector("select")?.focus();
  };
  return lit.html`<div class="ordered-list" data-key=${control2.key}>
		${shown.length ? lit.html`<ol role="list" aria-label=${control2.label}>
						${repeat_js.repeat(
    shown,
    (id) => id,
    (id, index) => {
      const command = choices2.get(id) ?? id;
      const label = (text2) => i18n.interpolate(text2, { command });
      return lit.html`<li>
									<span>${command}</span>
									<button
										type="button"
										aria-label=${label(control2.moveUpLabel)}
										title=${label(control2.moveUpLabel)}
										?disabled=${disabled}
										aria-disabled=${index === 0 ? "true" : "false"}
										@click=${(event) => move(event, id, shown[index - 1])}
										>↑</button
									>
									<button
										type="button"
										aria-label=${label(control2.moveDownLabel)}
										title=${label(control2.moveDownLabel)}
										?disabled=${disabled}
										aria-disabled=${index === shown.length - 1 ? "true" : "false"}
										@click=${(event) => move(event, id, shown[index + 1])}
										>↓</button
									>
									<button
										type="button"
										aria-label=${label(control2.removeLabel)}
										title=${label(control2.removeLabel)}
										?disabled=${disabled}
										@click=${(event) => remove(event, id)}
										>×</button
									>
								</li>`;
    }
  )}
					</ol>` : lit.html`<p class="desc">${control2.emptyLabel}</p>`}
		<div class="row ordered-list-add">
			<label class="label" for=${`choices-${control2.key}`}>${control2.availableLabel}</label>
			<select id=${`choices-${control2.key}`} ?disabled=${disabled || !available.length}>
				${repeat_js.repeat(
    available,
    (choice2) => choice2.value,
    (choice2) => lit.html`<option value=${choice2.value}>${choice2.label}</option>`
  )}
			</select>
			<button type="button" ?disabled=${disabled || !available.length} @click=${add}
				>${control2.addLabel}</button
			>
		</div>
	</div>`;
}

// src/dialog/options-controls.ts
function clampOptionNumber(raw, min, max) {
  const parsed = Number(raw);
  return Number.isFinite(parsed) && raw.trim() !== "" ? Math.min(max, Math.max(min, parsed)) : void 0;
}
function optionRow(host, control2) {
  const { draft } = host;
  const value = draft[control2.key];
  const locked = Boolean(control2.disabled) || control2.enabledBy && draft[control2.enabledBy] !== true;
  const disabled = Boolean(locked);
  if (control2.kind === "ordered-list") return orderedList(host, control2, disabled);
  const info = control2.info ? lit.html`<span class="info" title=${control2.info} role="img" aria-label=${control2.info}>i</span>` : "";
  const label = lit.html`<span class="label">${control2.label}${info}</span>`;
  let body;
  if (control2.kind === "toggle")
    body = lit.html`${label}<input
				type="checkbox"
				.checked=${value === true}
				?disabled=${disabled}
				@change=${(event) => host.set(control2.key, event.target.checked)}
			/>`;
  else if (control2.kind === "select") {
    const current = String(value ?? control2.choices[0]?.value ?? "");
    body = lit.html`${label}<select
				aria-label=${control2.label}
				?disabled=${disabled}
				@change=${(event) => host.set(control2.key, event.target.value)}
			>
				${control2.choices.map(
      (choice2) => lit.html`<option value=${choice2.value} .selected=${choice2.value === current}
							>${choice2.label}</option
						>`
    )}
			</select>`;
  } else if (control2.kind === "number")
    body = lit.html`${label}<span class="number"
				><input
					type="number"
					min=${control2.min}
					max=${control2.max}
					step=${ifDefined_js.ifDefined(control2.step ? String(control2.step) : void 0)}
					aria-label=${control2.label}
					.value=${value === void 0 ? "" : String(value)}
					?disabled=${disabled}
					@change=${(event) => {
      const field = event.target;
      const next2 = clampOptionNumber(field.value, control2.min, control2.max);
      if (next2 === void 0) field.value = String(draft[control2.key] ?? "");
      else {
        field.value = String(next2);
        host.set(control2.key, next2);
      }
    }}
				/>${control2.unit ? lit.html`<span class="unit">${control2.unit}</span>` : ""}</span
			>`;
  else
    body = lit.html`${label}<input
				type="text"
				maxlength=${ifDefined_js.ifDefined(control2.maxLength ? String(control2.maxLength) : void 0)}
				aria-label=${control2.label}
				.value=${value === void 0 ? "" : String(value)}
				?disabled=${disabled}
				@input=${(event) => host.set(control2.key, event.target.value)}
			/>`;
  return lit.html`<label
		class="row${control2.indent ? " indent" : ""}"
		data-key=${control2.key}
		?data-disabled=${disabled}
		title=${ifDefined_js.ifDefined(control2.disabled)}
		>${body}</label
	>`;
}

// raw-css:src/dialog/options-dialog.css?raw
var options_dialog_default = ":host {\n	display: contents;\n}\noffice-ui-dialog {\n	--office-dialog-width: var(--office-options-width);\n	--office-dialog-max-width: var(--office-options-width);\n	--office-dialog-max-height: 88vh;\n}\n.custom {\n	max-height: calc(88vh - var(--office-options-chrome-height));\n	overflow: auto;\n	font-size: var(--office-font-size-sm);\n}\n.layout {\n	display: grid;\n	grid-template-columns: var(--office-options-nav-width) minmax(0, 1fr);\n	height: var(--office-options-height);\n	max-height: calc(88vh - var(--office-options-chrome-height));\n	margin: calc(-1 * var(--office-space-4));\n	font-size: var(--office-font-size-sm);\n}\nnav {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-0);\n	padding: var(--office-space-2);\n	border-inline-end: var(--office-border-width) solid var(--office-border);\n	overflow: auto;\n}\nnav button {\n	padding: var(--office-space-2) var(--office-space-2-5);\n	border: 0;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	text-align: start;\n	white-space: nowrap;\n	cursor: pointer;\n}\nnav button:hover {\n	background: var(--office-selected);\n}\nnav button[aria-selected='true'] {\n	background: color-mix(in srgb, var(--office-accent) 14%, transparent);\n	color: var(--office-accent-ink);\n	font-weight: 600;\n}\nnav button:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n[role='tabpanel'] {\n	min-width: 0;\n	padding: var(--office-space-3-5) var(--office-space-5);\n	overflow: auto;\n}\n.lead {\n	margin: 0 0 var(--office-space-3);\n	font-weight: 600;\n}\n.unavailable {\n	margin: 0 0 var(--office-space-3);\n	color: var(--office-muted-foreground);\n}\nsection {\n	margin: 0 0 var(--office-space-4);\n}\nh3 {\n	margin: 0 0 var(--office-space-1);\n	padding-bottom: var(--office-space-0);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-2xs);\n	font-weight: 700;\n	letter-spacing: 0.04em;\n	text-transform: uppercase;\n}\n.desc {\n	margin: 0 0 var(--office-space-2);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\n.row {\n	display: flex;\n	align-items: center;\n	justify-content: space-between;\n	gap: var(--office-space-3);\n	min-height: var(--office-options-row-height);\n	padding: var(--office-space-0) 0;\n	cursor: pointer;\n}\n.row.indent {\n	padding-inline-start: var(--office-space-6);\n}\n.row[data-disabled] {\n	color: var(--office-muted-foreground);\n	cursor: default;\n}\n.label {\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	min-width: 0;\n}\ninput[type='text'],\ninput[type='number'],\nselect {\n	box-sizing: border-box;\n	max-width: 55%;\n	padding: var(--office-space-1) var(--office-space-1-5);\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-field-radius);\n	background: var(--office-field-background);\n	color: var(--office-field-foreground);\n	font: inherit;\n}\ninput[type='text']:focus-visible,\ninput[type='number']:focus-visible,\nselect:focus-visible {\n	border-color: var(--office-field-border-focus);\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\ninput[type='text'] {\n	width: var(--office-options-text-width);\n}\ninput[type='number'] {\n	width: var(--office-options-number-width);\n	text-align: end;\n}\ninput:disabled,\nselect:disabled {\n	opacity: 0.55;\n}\ninput[type='checkbox'] {\n	flex: none;\n	width: var(--office-options-check-size);\n	height: var(--office-options-check-size);\n	margin: 0;\n	appearance: none;\n	display: inline-grid;\n	place-content: center;\n	box-sizing: border-box;\n	border: var(--office-border-width) solid var(--office-checkbox-border);\n	border-radius: var(--office-checkbox-radius);\n	background: var(--office-checkbox-background);\n	cursor: inherit;\n}\ninput[type='checkbox']:checked {\n	border-color: var(--office-checkbox-accent);\n	background: var(--office-checkbox-accent);\n}\ninput[type='checkbox']:checked::after {\n	content: '';\n	width: calc(var(--office-options-check-size) * 0.7);\n	height: calc(var(--office-options-check-size) * 0.7);\n	background: var(--office-checkbox-accent-foreground);\n	clip-path: polygon(14% 52%, 0 66%, 38% 100%, 100% 22%, 86% 8%, 38% 72%);\n}\ninput[type='checkbox']:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (forced-colors: active) {\n	input[type='checkbox']:checked {\n		background: Highlight;\n	}\n	input[type='checkbox']:checked::after {\n		background: HighlightText;\n	}\n}\n.number {\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n}\n.unit {\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\n.info {\n	display: inline-grid;\n	place-items: center;\n	flex: none;\n	width: var(--office-info-size);\n	height: var(--office-info-size);\n	border: var(--office-border-width) solid currentColor;\n	border-radius: 50%;\n	font-size: var(--office-font-size-3xs);\n	font-style: normal;\n	color: var(--office-accent-ink);\n	opacity: 0.75;\n	cursor: help;\n}\n.actions {\n	display: flex;\n	flex: 1;\n	justify-content: flex-end;\n	gap: var(--office-space-2);\n}\n.actions button,\n.ordered-list button,\n.section-action {\n	min-width: var(--office-dialog-button-min-width);\n	min-height: var(--office-control-height-md);\n	padding: 0 var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-surface);\n	color: inherit;\n	font: inherit;\n	font-size: var(--office-font-size-sm);\n	cursor: pointer;\n}\n.actions button:hover,\n.section-action:hover,\n.ordered-list button:hover:not(:disabled, [aria-disabled='true']) {\n	background: var(--office-selected);\n}\n.ordered-list ol {\n	margin: var(--office-space-2) 0 0;\n	padding: 0;\n	list-style: none;\n}\n.ordered-list li {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	padding: var(--office-space-0) 0;\n}\n.ordered-list li span,\n.ordered-list-add label {\n	flex: 1;\n}\n.ordered-list-add {\n	flex-wrap: wrap;\n	cursor: auto;\n}\n.ordered-list li button {\n	min-width: var(--office-control-height-md);\n	padding: 0 var(--office-space-1);\n}\n.ordered-list button:is(:disabled, [aria-disabled='true']) {\n	opacity: 0.55;\n	cursor: default;\n}\n.ordered-list button:focus-visible,\n.section-action:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.actions .primary {\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\n.actions .primary:hover {\n	background: var(--office-accent);\n	filter: brightness(1.08);\n}\n@media (max-width: 767px) {\n	.layout {\n		grid-template-columns: minmax(0, 1fr);\n		grid-template-rows: auto minmax(0, 1fr);\n	}\n	nav {\n		flex-direction: row;\n		border-inline-end: 0;\n		border-bottom: var(--office-border-width) solid var(--office-border);\n	}\n	nav button,\n	.actions button,\n	.ordered-list button,\n	.section-action {\n		min-height: var(--office-target-size-touch);\n	}\n	.ordered-list li button {\n		min-width: var(--office-target-size-touch);\n	}\n	.row {\n		min-height: var(--office-target-size-touch);\n	}\n	input[type='text'],\n	input[type='number'],\n	select {\n		min-height: var(--office-target-size-touch);\n	}\n	.actions {\n		flex-wrap: wrap;\n	}\n}\n@media (forced-colors: active) {\n	nav button[aria-selected='true'] {\n		outline: var(--office-border-width) solid Highlight;\n	}\n}\n";

// src/dialog/options-dialog.ts
var DEFAULT_LABELS = {
  ok: "OK",
  cancel: "Cancel",
  reset: "Reset all options",
  categories: "Categories",
  close: "Close"
};
var OfficeUiOptionsDialog = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(options_dialog_default);
  static properties = {
    open: chunkYKQC6SDC_cjs.flag,
    live: chunkYKQC6SDC_cjs.flag,
    customBody: { ...chunkYKQC6SDC_cjs.flag, attribute: "custom-body" },
    heading: { type: String },
    categories: { attribute: false },
    defaults: { attribute: false },
    labels: { attribute: false },
    // `values` keeps a private copy and `category` validates its id, so both have accessors.
    active: { state: true }
  };
  committed = {};
  draftValues = {};
  constructor() {
    super();
    this.open = false;
    this.live = false;
    this.customBody = false;
    this.heading = null;
    this.categories = [];
    this.defaults = null;
    this.labels = {};
    this.active = "";
  }
  get draft() {
    return this.draftValues;
  }
  get values() {
    return { ...this.committed };
  }
  set values(value) {
    this.committed = { ...value };
    if (!chunkTZF262D7_cjs.present(this.open) || chunkTZF262D7_cjs.present(this.live)) this.draftValues = { ...value };
    this.requestUpdate("values");
  }
  /** The selected category id. */
  get category() {
    return this.active;
  }
  set category(id) {
    if (this.categories.some((category) => category.id === id)) this.active = id;
  }
  show() {
    this.open = true;
  }
  /** Closes without applying: the draft is dropped and `office-options-cancel` is emitted. */
  close() {
    const wasOpen = chunkTZF262D7_cjs.present(this.open);
    this.open = false;
    if (wasOpen) this.fire("office-options-cancel", {});
  }
  commit() {
    const changed = Object.keys(this.draftValues).filter(
      (key) => this.draftValues[key] !== this.committed[key]
    );
    this.committed = { ...this.draftValues };
    this.fire("office-options-change", { values: { ...this.committed }, changed });
    this.open = false;
  }
  resetAll() {
    if (chunkTZF262D7_cjs.present(this.live)) {
      this.fire("office-options-reset", {});
      return;
    }
    this.draftValues = { ...this.draftValues, ...this.defaults };
    this.requestUpdate();
  }
  /** Panes the product slots in sit outside the dialog's own focus trap: let Tab walk through them. */
  onPaneKey(event) {
    if (event.key !== "Tab") return;
    const origin = event.composedPath()[0];
    if (origin instanceof Node && !this.renderRoot.contains(origin)) event.stopPropagation();
  }
  onNavKey(event) {
    const tabs = [...this.renderRoot.querySelectorAll('nav [role="tab"]')];
    const at = tabs.findIndex((tab) => tab.getAttribute("aria-selected") === "true");
    const step2 = { ArrowDown: 1, ArrowRight: 1, ArrowUp: -1, ArrowLeft: -1 }[event.key];
    const target = event.key === "Home" ? tabs[0] : event.key === "End" ? tabs.at(-1) : step2 ? tabs[(at + step2 + tabs.length) % tabs.length] : void 0;
    if (!target) return;
    event.preventDefault();
    this.category = target.dataset.category;
    this.renderRoot.querySelector('nav [aria-selected="true"]')?.focus();
  }
  /** Native controls and popups follow the theme: dark when `--office-background` is dark. */
  syncColorScheme() {
    const probe = this.ownerDocument.createElement("span");
    probe.style.cssText = "display:none;background-color:var(--office-background)";
    this.renderRoot.append(probe);
    const match = /\d+(\.\d+)?/g;
    let background = "";
    try {
      background = getComputedStyle(probe).backgroundColor;
    } catch {
    }
    probe.remove();
    if (!background) return;
    const [r = 255, g = 255, b = 255] = (background.match(match) ?? []).slice(0, 3).map(Number);
    this.style.colorScheme = 0.2126 * r + 0.7152 * g + 0.0722 * b < 128 ? "dark" : "light";
  }
  updated(changed) {
    if (changed.has("open") && chunkTZF262D7_cjs.present(this.open)) this.syncColorScheme();
    if (changed.has("active") && this.active)
      this.fire("office-options-category", { id: this.active });
  }
  willUpdate(changed) {
    if (!this.categories.some((category) => category.id === this.active))
      this.active = this.categories[0]?.id ?? "";
    if (changed.has("open") && chunkTZF262D7_cjs.present(this.open)) this.draftValues = { ...this.committed };
  }
  set(key, next2) {
    this.draftValues[key] = next2;
    if (chunkTZF262D7_cjs.present(this.live)) this.committed[key] = next2;
    this.fire("office-option-input", { key, value: next2 });
    this.requestUpdate();
  }
  pane(category) {
    if (!category) return "";
    return lit.html`
			${category.description ? lit.html`<p class="lead">${category.description}</p>` : ""}
			${category.disabled ? lit.html`<p class="unavailable">${category.disabled}</p>` : ""}
			${category.sections.map(
      (section) => lit.html`<section>
						<h3>${section.title}</h3>
						${section.description ? lit.html`<p class="desc">${section.description}</p>` : ""}
						${section.controls.map((control2) => optionRow(this, control2))}
						${section.action ? lit.html`<button
										type="button"
										class="section-action"
										aria-haspopup="dialog"
										@click=${() => section.action?.run()}
										>${section.action.label}</button
									>` : ""}
						${section.slot ? lit.html`<slot name=${section.slot}></slot>` : ""}
					</section>`
    )}
			${category.custom ? lit.html`<slot name="pane-${category.id}"></slot>` : ""}
		`;
  }
  render() {
    const category = this.categories.find((entry) => entry.id === this.active);
    const text2 = { ...DEFAULT_LABELS, ...this.labels };
    return lit.html`
			<office-ui-dialog
				heading=${this.heading ?? "Options"}
				close-label=${text2.close}
				?open=${chunkTZF262D7_cjs.present(this.open)}
				@office-dialog-close=${(event) => {
      if (event.defaultPrevented) return;
      if (chunkTZF262D7_cjs.present(this.live)) this.commit();
      else this.close();
    }}
			>
				${chunkTZF262D7_cjs.present(this.customBody) ? lit.html`<div class="custom" @keydown=${this.onPaneKey}><slot name="body"></slot></div>` : this.layout(category, text2)}
			</office-ui-dialog>
		`;
  }
  layout(category, text2) {
    return lit.html`
			<div class="layout">
				<nav
					role="tablist"
					aria-orientation="vertical"
					aria-label=${text2.categories}
					@keydown=${this.onNavKey}
				>
					${this.categories.map(
      (entry) => lit.html`<button
								type="button"
								role="tab"
								id="tab-${entry.id}"
								data-category=${entry.id}
								aria-controls="pane"
								aria-selected=${String(entry.id === this.active)}
								tabindex=${entry.id === this.active ? 0 : -1}
								@click=${() => this.category = entry.id}
								>${entry.label}</button
							>`
    )}
				</nav>
				<div
					role="tabpanel"
					id="pane"
					@keydown=${this.onPaneKey}
					aria-labelledby=${ifDefined_js.ifDefined(category ? `tab-${category.id}` : void 0)}
					>${this.pane(category)}</div
				>
			</div>
			<div slot="footer" class="actions">
				${this.defaults ? lit.html`<button type="button" class="reset" data-action="reset" @click=${this.resetAll}>
								${text2.reset}
							</button>` : ""}
				<button type="button" data-action="cancel" @click=${this.close}>${text2.cancel}</button>
				<button type="button" class="primary" data-action="ok" @click=${this.commit}>
					${text2.ok}
				</button>
			</div>
		`;
  }
};
var defineOptionsDialog = chunkTZF262D7_cjs.definer(
  "office-ui-options-dialog",
  () => OfficeUiOptionsDialog,
  [chunkRJOR6XNG_cjs.defineDialog]
);

// raw-css:src/chrome/format-section.css?raw
var format_section_default = ":host {\n	display: block;\n	min-width: 0;\n	color: var(--office-foreground);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size-sm);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\n:host([hidden]) {\n	display: none;\n}\nsummary {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	/* The cards look (look.ts) sets the private properties; the fallbacks are the default look. */\n	min-height: var(--_office-look-heading-height, var(--office-target-size));\n	padding: var(--office-space-1);\n	border-radius: var(--_office-look-control-radius, var(--office-radius-sm));\n	font-size: var(--_office-look-heading-size, inherit);\n	cursor: pointer;\n	list-style: none;\n	-webkit-user-select: none;\n	user-select: none;\n	font-weight: var(--office-font-weight-bold);\n}\nsummary::-webkit-details-marker {\n	display: none;\n}\nsummary:hover {\n	background: var(--office-surface);\n}\nsummary:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-border-width));\n}\n.chevron {\n	flex: none;\n	width: var(--office-icon-size-sm);\n	height: var(--office-icon-size-sm);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n	transition: transform 120ms ease;\n}\ndetails[open] > summary .chevron {\n	transform: rotate(90deg);\n}\n.label {\n	flex: 1;\n	min-width: 0;\n	overflow: hidden;\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.badge {\n	flex: none;\n	padding: 0 var(--office-space-1);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n	font-weight: normal;\n}\n.body {\n	padding: var(--office-space-1) var(--office-space-1) var(--office-space-3);\n}\n@media (prefers-reduced-motion: reduce) {\n	.chevron {\n		transition: none;\n	}\n}\n@media (forced-colors: active) {\n	summary:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/chrome/format-section.ts
var OfficeUiFormatSection = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static toggleEvent = "office-section-toggle";
  static styles = chunkYKQC6SDC_cjs.controlStyles(format_section_default);
  static properties = {
    label: { type: String },
    open: chunkYKQC6SDC_cjs.flag,
    mixed: chunkYKQC6SDC_cjs.flag,
    mixedLabel: { type: String, attribute: "mixed-label" }
  };
  constructor() {
    super();
    this.label = "";
    this.open = false;
    this.mixed = false;
    this.mixedLabel = "";
  }
  focus(options) {
    this.shadowRoot?.querySelector("summary")?.focus(options);
  }
  onToggle(event) {
    event.preventDefault();
    const open = !this.open;
    const type = this.constructor.toggleEvent;
    if (this.fire(type, { open }, true)) this.open = open;
  }
  render() {
    const mixed = this.mixed ? lit.html`<span class="badge" part="badge">${this.mixedLabel || "Mixed"}</span>` : lit.nothing;
    return lit.html`<details ?open=${this.open}
			><summary part="heading" @click=${(event) => this.onToggle(event)}
				>${chunkYKQC6SDC_cjs.glyph("chevronRight", "chevron", true)}<span class="label" part="label"
					>${this.label}</span
				>${mixed}</summary
			><div class="body" part="body"><slot></slot></div
		></details>`;
  }
};
var defineFormatSection = chunkTZF262D7_cjs.definer("office-ui-format-section", () => OfficeUiFormatSection);

// src/chrome/title-bar-types.ts
var OFFICE_TITLE_BAR_SEARCH_LIMIT = 8;
function matchTitleBarCommands(search, query) {
  if (search.match) return search.match(query);
  const needle = query.trim().toLowerCase();
  return (search.commands ?? []).filter((entry) => entry.label.toLowerCase().includes(needle));
}

// raw-css:src/chrome/title-bar.css?raw
var title_bar_default = ":host {\n	display: block;\n	flex: none;\n}\n:host([data-empty]) {\n	display: none !important;\n}\n[hidden] {\n	display: none !important;\n}\n.bar {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	width: 100%;\n	height: var(--office-title-bar-height);\n	padding: 0 var(--office-space-2);\n	border-bottom: var(--office-border-width) solid var(--office-title-bar-border);\n	background: var(--office-title-bar-background);\n	color: var(--office-title-bar-foreground);\n	font: var(--office-font-size-xs)/var(--office-line-height-tight) var(--office-font);\n	-webkit-user-select: none;\n	user-select: none;\n}\n:host([placement='belowRibbon']) .bar {\n	height: auto;\n	min-height: var(--office-title-bar-below-height);\n	padding-block: var(--office-space-0);\n}\n.mark {\n	flex: none;\n	display: flex;\n	align-items: center;\n	justify-content: center;\n	width: var(--office-title-bar-mark-size);\n	height: var(--office-title-bar-mark-size);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-title-bar-mark-background);\n	color: var(--office-title-bar-mark-foreground);\n	font-size: var(--office-font-size-2xs);\n	font-weight: var(--office-font-weight-bold);\n}\n.autosave {\n	flex: none;\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n	padding: 0 var(--office-space-0) 0 var(--office-space-1-5);\n	white-space: nowrap;\n}\n.label,\n.dot,\n.status {\n	color: var(--office-muted-foreground);\n	white-space: nowrap;\n}\n.sep {\n	flex: none;\n	width: var(--office-border-width);\n	height: var(--office-space-4);\n	margin: 0 var(--office-space-1);\n	background: var(--office-title-bar-border);\n}\n.qat {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-0);\n	min-width: 0;\n}\n.qat button,\n.search-toggle,\n.results button {\n	box-sizing: border-box;\n	display: inline-flex;\n	align-items: center;\n	justify-content: center;\n	gap: var(--office-space-1);\n	min-width: var(--office-control-height-md);\n	min-height: var(--office-control-height-md);\n	padding: var(--office-space-1);\n	border: 0;\n	border-radius: var(--office-radius-sm);\n	background: transparent;\n	color: var(--office-muted-foreground);\n	font: inherit;\n	cursor: pointer;\n	touch-action: manipulation;\n}\n.qat button:hover:not(:disabled),\n.search-toggle:hover:not(:disabled) {\n	background: var(--office-selected);\n}\n.qat button:active:not(:disabled),\n.search-toggle:active:not(:disabled) {\n	opacity: 0.7;\n}\n.qat button:disabled {\n	opacity: 0.4;\n	cursor: not-allowed;\n}\n.qat small {\n	font-size: var(--office-font-size-xs);\n	white-space: nowrap;\n}\nsvg {\n	flex: none;\n	width: var(--office-icon-size);\n	height: var(--office-icon-size);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.file {\n	display: flex;\n	align-items: baseline;\n	gap: var(--office-space-1-5);\n	min-width: 0;\n	padding: 0 var(--office-space-1);\n	flex: 0 1 auto;\n}\n/* `centered`: the file name sits in the middle of the bar, as in Visio's window title. */\n@media (min-width: 761px) {\n	:host([centered]) .bar {\n		position: relative;\n	}\n	:host([centered]) .file {\n		position: absolute;\n		inset-inline-start: 50%;\n		transform: translateX(-50%);\n	}\n	:host([centered][dir='rtl']) .file {\n		transform: translateX(50%);\n	}\n}\n.name {\n	max-width: var(--office-title-bar-name-max-width);\n	overflow: hidden;\n	text-overflow: ellipsis;\n	white-space: nowrap;\n	color: var(--office-title-bar-name-foreground);\n	font-size: var(--office-font-size-sm);\n	font-weight: var(--office-font-weight-medium);\n}\n.status.saving {\n	color: var(--office-warning);\n}\n.status.error {\n	color: var(--office-danger);\n}\n.search {\n	position: relative;\n	flex: 1;\n	display: flex;\n	justify-content: center;\n	min-width: 0;\n	padding: 0 var(--office-space-2);\n}\n.box {\n	position: relative;\n	width: 100%;\n	max-width: var(--office-title-bar-search-max-width);\n	min-width: 0;\n}\n.box > [part='search'] {\n	width: 100%;\n}\n.results {\n	position: absolute;\n	z-index: var(--office-z-popover);\n	top: calc(100% + var(--office-space-1));\n	right: 0;\n	left: 0;\n	max-height: var(--office-title-bar-results-max-height);\n	overflow-y: auto;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-lg);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n}\n.heading {\n	padding: var(--office-space-1-5) var(--office-space-3);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-2xs);\n	font-weight: var(--office-font-weight-bold);\n	letter-spacing: 0.05em;\n	text-transform: uppercase;\n}\n.empty {\n	padding: var(--office-space-2) var(--office-space-3);\n	color: var(--office-muted-foreground);\n}\n.results button {\n	display: flex;\n	width: 100%;\n	justify-content: flex-start;\n	gap: var(--office-space-2);\n	padding: var(--office-space-1-5) var(--office-space-3);\n	border-radius: 0;\n	color: inherit;\n	text-align: start;\n}\n.results button:hover,\n.results button[aria-selected='true'] {\n	background: var(--office-title-bar-result-selected);\n}\n.results .cat {\n	margin-inline-start: auto;\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-2xs);\n	text-transform: capitalize;\n}\n.results .content {\n	border-top: var(--office-border-width) solid var(--office-border);\n}\n.end {\n	flex: none;\n	/* Without a search box nothing else pushes the account to the far edge. */\n	margin-inline-start: auto;\n	display: flex;\n	align-items: center;\n	justify-content: flex-end;\n	gap: var(--office-space-1);\n}\n.sr {\n	position: absolute;\n	width: var(--office-space-px);\n	height: var(--office-space-px);\n	overflow: hidden;\n	clip-path: inset(50%);\n	white-space: nowrap;\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (max-width: 767px), (max-width: 1023px) and (max-height: 520px) {\n	:host(:not([placement='belowRibbon'], [mobile-quick-access])) {\n		display: none !important;\n	}\n	:host([mobile-quick-access]) .bar > :not(.mark, .qat, .file) {\n		display: none;\n	}\n	:host([mobile-quick-access]) .file {\n		flex: 1;\n	}\n	:host([mobile-quick-access][centered]) .file {\n		position: static;\n		transform: none;\n	}\n	:host([mobile-quick-access]) .status {\n		overflow: hidden;\n		text-overflow: ellipsis;\n	}\n}\n/* Keep room for the document at the short viewports used for reflow. */\n@media (max-width: 1023px) and (max-height: 280px) {\n	:host([mobile-quick-access]:not([placement='belowRibbon'])) {\n		display: none !important;\n	}\n}\n@media (max-width: 1100px) {\n	.qat small {\n		display: none;\n	}\n	.name {\n		max-width: var(--office-title-bar-name-max-width-narrow);\n	}\n}\n@media (pointer: coarse) {\n	.qat button,\n	.search-toggle,\n	.results button {\n		min-width: var(--office-target-size-touch);\n		min-height: var(--office-target-size-touch);\n	}\n	.bar {\n		height: auto;\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.bar {\n		border-bottom-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	.mark {\n		border: var(--office-border-width) solid CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	.label,\n	.dot,\n	.status,\n	.name,\n	.qat button,\n	.search-toggle,\n	.results button {\n		color: CanvasText;\n	}\n	.sep {\n		background: CanvasText;\n	}\n	.qat button:hover:not(:disabled),\n	.search-toggle:hover:not(:disabled),\n	.results button:hover,\n	.results button[aria-selected='true'] {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n	}\n	.qat button:disabled {\n		color: GrayText;\n		opacity: 1;\n	}\n	.results {\n		border-color: CanvasText;\n		background: Canvas;\n	}\n	button:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/chrome/title-bar.ts
var EMPTY = { fileName: "" };
var OfficeUiTitleBar = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static autosaveEvent = "office-autosave-toggle";
  static commandEvent = "office-command";
  static searchEvent = "office-command-search";
  /** Inner controls; a product subclass may use its own aliased tags. */
  static switchTag = "office-ui-switch";
  static searchTag = "office-ui-search";
  static styles = chunkYKQC6SDC_cjs.controlStyles(title_bar_default);
  static properties = {
    placement: { type: String, noAccessor: true },
    stop: { state: true },
    found: { state: true },
    active: { state: true },
    resultsOpen: { state: true },
    searchExpanded: { state: true },
    live: { state: true }
  };
  model = EMPTY;
  wasCollapsed = false;
  constructor() {
    super();
    this.stop = "";
    this.found = [];
    this.active = 0;
    this.resultsOpen = false;
    this.searchExpanded = false;
    this.live = "";
  }
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value ?? EMPTY;
    this.requestUpdate("state");
  }
  /** Read from the attribute, so a subclass that intercepts attribute changes still sees it. */
  get placement() {
    return this.getAttribute("placement") === "belowRibbon" ? "belowRibbon" : "titleBar";
  }
  set placement(value) {
    if (this.getAttribute("placement") !== value) this.setAttribute("placement", value);
    this.requestUpdate("placement");
  }
  /** The search field inside the bar, for hosts that move focus to it (Alt+Q). */
  get searchField() {
    this.ensureRendered();
    return this.renderRoot.querySelector('[part="search"]');
  }
  /** A Quick Access button was pressed; subclasses may route by id. */
  activate(id) {
    this.fire(this.constructor.commandEvent, { command: id });
  }
  /** Called after every render; subclasses mirror state onto the host here. */
  rendered() {
  }
  // ---- Quick Access Toolbar -------------------------------------------------------------
  enabledButtons() {
    return [...this.renderRoot.querySelectorAll(".qat button:not(:disabled)")];
  }
  onQatFocus(event) {
    const target = event.target.closest("button");
    if (target?.dataset.command) this.stop = target.dataset.command;
  }
  onQatKey(event) {
    if (event.ctrlKey || event.metaKey || event.altKey) return;
    const list2 = this.enabledButtons();
    const index = list2.findIndex((b) => b === event.target.closest("button"));
    const last = list2.length - 1;
    const moves = {
      ArrowRight: (index + 1) % list2.length,
      ArrowLeft: (index + last) % list2.length,
      Home: 0,
      End: last
    };
    const next2 = moves[event.key] ?? -1;
    if (next2 >= 0 && index >= 0) {
      event.preventDefault();
      list2[next2]?.focus();
    }
    if (next2 >= 0 || event.key === " " || event.key === "Enter") event.stopPropagation();
  }
  quickAccess() {
    const qa = this.model.quickAccess;
    const items = qa?.items ?? [];
    const enabled = items.filter((item) => item.disabled !== true);
    const current = enabled.find((item) => item.id === this.stop) ?? enabled[0];
    return lit.html`<div
			class="qat"
			role="toolbar"
			part="quick-access"
			aria-label=${qa?.label ?? ""}
			?hidden=${items.length === 0}
			@focusin=${this.onQatFocus}
			@keydown=${this.onQatKey}
		>
			${repeat_js.repeat(
      items,
      (item) => item.id,
      (item) => lit.html`<button
						type="button"
						data-command=${item.id}
						aria-label=${item.label}
						title=${ifDefined_js.ifDefined(item.title)}
						tabindex=${item === current ? 0 : -1}
						?disabled=${item.disabled === true}
						@click=${() => this.activate(item.id)}
						>${chunkYKQC6SDC_cjs.glyph(item.icon, "icon")}${qa?.showLabels === true ? lit.html`<small>${item.label}</small>` : ""}</button
					>`
    )}
		</div>`;
  }
  // ---- Command search -------------------------------------------------------------------
  get query() {
    return this.searchField?.value ?? "";
  }
  openResults() {
    const search = this.model.search;
    const query = this.query;
    if (!search || !query.trim()) return this.closeResults();
    this.found = [...matchTitleBarCommands(search, query)].slice(0, OFFICE_TITLE_BAR_SEARCH_LIMIT);
    this.active = Math.min(this.active, Math.max(this.found.length - 1, 0));
    this.resultsOpen = true;
    this.live = this.found.length > 0 ? search.heading : search.empty;
  }
  closeResults() {
    this.resultsOpen = false;
    this.live = "";
    this.found = [];
  }
  expandSearch() {
    this.searchExpanded = true;
    if (this.isUpdatePending) this.performUpdate();
    this.searchField?.focus();
  }
  onSearchFocus() {
    if (this.model.search?.collapsed && !this.searchExpanded) {
      this.searchExpanded = true;
    }
    this.openResults();
  }
  commit(entry) {
    const query = this.query;
    this.searchField.value = "";
    this.closeResults();
    if (this.model.search?.collapsed) this.searchExpanded = false;
    this.fire(
      this.constructor.searchEvent,
      entry ? { query, command: entry.id } : { query }
    );
  }
  onSearchKey(event) {
    const { key, ctrlKey, metaKey } = event;
    const field = this.searchField;
    if (key === "Enter" && field.value.trim()) this.commit(this.found[this.active]);
    else if (key === "Escape" && field.value) {
      field.value = "";
      this.closeResults();
    } else if (key === "Escape" && this.model.search?.collapsed && this.searchExpanded) {
      this.searchExpanded = false;
      if (this.isUpdatePending) this.performUpdate();
      this.renderRoot.querySelector(".search-toggle")?.focus();
    } else if ((key === "ArrowDown" || key === "ArrowUp") && this.found.length > 0) {
      event.preventDefault();
      this.active = (this.active + (key === "ArrowDown" ? 1 : this.found.length - 1)) % this.found.length;
    }
    if (!ctrlKey && !metaKey) event.stopPropagation();
  }
  onSearchBlur(event) {
    const next2 = event.relatedTarget;
    const box = this.renderRoot.querySelector(".box");
    if (!next2 || !box?.contains(next2)) {
      this.closeResults();
      if (this.model.search?.collapsed) this.searchExpanded = false;
    }
  }
  results(search) {
    if (!search || !this.resultsOpen)
      return lit.html`<div class="results" role="listbox" hidden></div>
				<div class="sr" role="status"></div>`;
    const query = this.query;
    const pick = (event, run) => {
      event.preventDefault();
      run();
    };
    return lit.html`
			<div class="results" role="listbox" ?hidden=${!this.resultsOpen}>
				${this.found.length > 0 ? lit.html`<div class="heading">${search.heading}</div> ${this.found.map(
      (entry, index) => lit.html`<button
											type="button"
											role="option"
											tabindex="-1"
											aria-selected=${String(index === this.active)}
											@mousedown=${(event) => pick(event, () => this.commit(entry))}
											@mouseenter=${() => this.active = index}
											><span>${entry.label}</span
											><span class="cat">${entry.category ?? ""}</span></button
										>`
    )}` : lit.html`<div class="empty">${search.empty}</div>`}
				${search.content ? lit.html`<button
								type="button"
								class="content"
								tabindex="-1"
								@mousedown=${(event) => pick(event, () => this.commit())}
								>${chunkYKQC6SDC_cjs.glyph(search.contentIcon ?? "search", "icon")}<span
									>${search.content(query)}</span
								></button
							>` : ""}
			</div>
			<div class="sr" role="status">${this.live}</div>
		`;
  }
  searchBox() {
    const search = this.model.search;
    const collapsed = Boolean(search?.collapsed) && !this.searchExpanded;
    const tag = staticHtml_js.unsafeStatic(this.constructor.searchTag);
    return lit.html`<span class="search" ?hidden=${!search}>
			<button
				type="button"
				class="search-toggle"
				part="search-toggle"
				aria-label=${search?.label ?? ""}
				title=${search?.label ?? ""}
				aria-expanded=${String(!collapsed)}
				?hidden=${!search || !collapsed}
				@click=${this.expandSearch}
				>${chunkYKQC6SDC_cjs.glyph(search?.contentIcon ?? "search", "icon")}</button
			>
			<div class="box" ?hidden=${!search || collapsed} @focusout=${this.onSearchBlur}>
				${staticHtml_js.html`<${tag}
					variant="titlebar"
					part="search"
					placeholder=${ifDefined_js.ifDefined(search?.placeholder)}
					aria-label=${ifDefined_js.ifDefined(search?.label)}
					@input=${() => {
      this.active = 0;
      this.openResults();
    }}
					@focusin=${this.onSearchFocus}
					@keydown=${this.onSearchKey}
				></${tag}>`}
				${this.results(search)}
			</div>
		</span>`;
  }
  // ---- AutoSave, mark and file name -----------------------------------------------------
  autosave() {
    const autosave = this.model.autosave;
    const tag = staticHtml_js.unsafeStatic(this.constructor.switchTag);
    return lit.html`<span class="autosave" ?hidden=${!autosave}>
				<span class="label">${autosave?.label ?? ""}</span>
				${staticHtml_js.html`<${tag}
					class="switch"
					part="autosave-switch"
					aria-label=${autosave?.toggleLabel ?? ""}
					title=${autosave ? autosave.title ?? autosave.toggleLabel : ""}
					.checked=${autosave?.enabled === true}
					?disabled=${autosave?.available === false}
					@change=${(event) => {
      this.fire(this.constructor.autosaveEvent, null);
      event.target.checked = this.model.autosave?.enabled === true;
    }}
				></${tag}>`}
				<span class="label">${autosave?.stateLabel ?? ""}</span>
			</span>
			<i class="sep" aria-hidden="true" ?hidden=${!autosave}></i>`;
  }
  willUpdate(changed) {
    const items = this.model.quickAccess?.items ?? [];
    this.toggleAttribute("data-empty", this.placement === "belowRibbon" && items.length === 0);
    const nextCollapsed = Boolean(this.model.search?.collapsed);
    if (nextCollapsed !== this.wasCollapsed) {
      this.wasCollapsed = nextCollapsed;
      this.searchExpanded = false;
    }
    if (changed.has("state") && this.resultsOpen) this.openResults();
  }
  updated() {
    this.rendered();
  }
  render() {
    const state = this.model;
    const below = this.placement === "belowRibbon";
    const items = state.quickAccess?.items ?? [];
    if (below) return lit.html`<div class="bar" part="bar">${this.quickAccess()}</div>`;
    return lit.html`
			<div class="bar" part="bar">
				<span class="mark" aria-hidden="true" ?hidden=${!state.appMark}
					>${state.appMark ?? ""}</span
				>
				${this.autosave()} ${this.quickAccess()}
				<i class="sep" aria-hidden="true" ?hidden=${items.length === 0}></i>
				<span class="file">
					<span class="name" part="file-name">${state.fileName}</span>
					<span class="dot" aria-hidden="true" ?hidden=${!state.status}>•</span>
					<span
						class="status${state.tone === "saving" ? " saving" : ""}${state.tone === "error" ? " error" : ""}"
						?hidden=${!state.status}
						>${state.status ?? ""}</span
					>
				</span>
				${this.searchBox()}
				<div class="end">
					<slot name="actions"></slot>
					<slot name="collaboration"></slot>
					<slot name="account"></slot>
				</div>
			</div>
		`;
  }
};
var defineTitleBar = chunkTZF262D7_cjs.definer("office-ui-title-bar", () => OfficeUiTitleBar, [
  defineSearchField,
  defineSwitch
]);

// raw-css:src/form/symbol-picker.css?raw
var symbol_picker_default = "/* Tokens: --office-field-*, --office-border, --office-selected. */\n:host {\n	display: grid;\n	gap: var(--office-space-2);\n	color: var(--office-foreground);\n	font: inherit;\n}\n.grid {\n	display: grid;\n	grid-template-columns: repeat(auto-fill, minmax(2.5em, 1fr));\n	gap: var(--office-space-0);\n	max-height: 15em;\n	overflow: auto;\n}\n.symbol {\n	min-width: 2.5em;\n	height: 2.5em;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-field-background);\n	color: var(--office-field-foreground);\n	font-size: var(--office-font-size-lg);\n	cursor: pointer;\n}\n.symbol:hover:not(:disabled),\n.symbol:focus-visible {\n	background: var(--office-selected);\n	border-color: var(--office-field-border-focus);\n}\n.code {\n	display: flex;\n	align-items: end;\n	gap: var(--office-space-2);\n}\nlabel {\n	display: grid;\n	gap: var(--office-space-1);\n	font-size: var(--office-font-size-sm);\n}\nselect,\ninput {\n	width: fit-content;\n	max-width: 100%;\n	height: var(--office-field-height);\n	padding: 0 var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-field-border);\n	border-radius: var(--office-field-radius);\n	background: var(--office-field-background);\n	color: var(--office-field-foreground);\n	font: inherit;\n}\ninput {\n	width: 9ch;\n}\nselect:focus,\ninput:focus {\n	border-color: var(--office-field-border-focus);\n	outline: none;\n}\n.preview {\n	min-width: 2.5em;\n	height: var(--office-field-height);\n	font-size: var(--office-font-size-lg);\n	line-height: var(--office-field-height);\n	text-align: center;\n}\n.insert {\n	height: var(--office-field-height);\n	padding: 0 var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-field-background);\n	color: var(--office-field-foreground);\n	font: inherit;\n	cursor: pointer;\n}\nbutton:disabled,\nselect:disabled,\ninput:disabled {\n	opacity: 0.5;\n	cursor: default;\n}\n";
var OFFICE_SYMBOLS = [
  "\xA9",
  "\xAE",
  "\u2122",
  "\xA7",
  "\xB6",
  "\u2020",
  "\u2021",
  "\u2022",
  "\u2026",
  "\u2013",
  "\xB0",
  "\xB1",
  "\xD7",
  "\xF7",
  "\u2260",
  "\u2264",
  "\u2265",
  "\u2248",
  "\u221E",
  "\u221A",
  "\u2211",
  "\u03C0",
  "\u03A9",
  "\xB5",
  "\u20AC",
  "\xA3",
  "\xA5",
  "\xA2",
  "\u2190",
  "\u2192",
  "\u2191",
  "\u2193",
  "\u2194",
  "\u21D2",
  "\u2713",
  "\u2717",
  "\u2605",
  "\u2606",
  "\u25CF",
  "\u25CB",
  "\u25A0",
  "\u25A1",
  "\u25B2",
  "\u25BC",
  "\u25C6",
  "\u2665",
  "\u263A",
  "\xBD"
];
var codeOf = (symbol) => `U+${symbol.codePointAt(0).toString(16).toUpperCase().padStart(4, "0")}`;
var OfficeUiSymbolPicker = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(symbol_picker_default);
  static properties = {
    symbols: { attribute: false },
    label: { type: String },
    fontLabel: { type: String },
    disabled: chunkYKQC6SDC_cjs.flag,
    code: { state: true },
    font: { state: true }
  };
  constructor() {
    super();
    this.symbols = OFFICE_SYMBOLS;
    this.label = null;
    this.fontLabel = null;
    this.disabled = false;
    this.code = "";
    this.font = "";
  }
  pick(symbol) {
    if (chunkTZF262D7_cjs.present(this.disabled)) return;
    chunkTZF262D7_cjs.emit(this, "office-symbol-pick", { symbol, code: codeOf(symbol) });
  }
  onCode(event) {
    event.stopPropagation();
    this.code = event.target.value;
  }
  insertCode() {
    const symbol = text$1.parseOfficeSymbolCode(this.code);
    if (symbol) this.pick(symbol);
  }
  willUpdate() {
    this.setAttribute("role", "group");
    this.setAttribute("aria-label", this.label ?? "Symbols");
  }
  render() {
    const disabled = chunkTZF262D7_cjs.present(this.disabled);
    const typed = text$1.parseOfficeSymbolCode(this.code);
    const symbols = this.font ? text$1.officeSymbolFontGlyphs(this.font) : this.symbols ?? [];
    return lit.html`<select
				aria-label=${this.fontLabel ?? "Font"}
				?disabled=${disabled}
				@change=${(event) => {
      if (event.target instanceof HTMLSelectElement) this.font = event.target.value;
    }}
			>
				<option value="">Unicode</option>
				${text$1.OFFICE_SYMBOL_FONTS.map((font) => lit.html`<option value=${font}>${font}</option>`)} </select
			><div class="grid" part="grid"
				>${symbols.map(
      (symbol) => lit.html`<button
							type="button"
							class="symbol"
							title=${`${symbol} ${codeOf(symbol)}`}
							aria-label=${`${symbol} ${codeOf(symbol)}`}
							?disabled=${disabled}
							@click=${() => this.pick(symbol)}
							>${symbol}</button
						>`
    )}</div
			><div class="code" part="code"
				><label
					>Character code<input
						type="text"
						spellcheck="false"
						maxlength="8"
						placeholder="00A9"
						.value=${this.code}
						?disabled=${disabled}
						@input=${this.onCode}
						@keydown=${(event) => {
      if (event.key !== "Enter") return;
      event.preventDefault();
      this.insertCode();
    }} /></label
				><span class="preview" aria-live="polite">${typed ?? ""}</span
				><button
					type="button"
					class="insert"
					?disabled=${disabled || !typed}
					@click=${() => this.insertCode()}
					>Insert</button
				></div
			>`;
  }
};
var defineSymbolPicker = chunkTZF262D7_cjs.definer("office-ui-symbol-picker", () => OfficeUiSymbolPicker);
function pickOfficeSymbol(host, labels) {
  const doc = host.ownerDocument;
  const registry = doc.defaultView?.customElements;
  chunkRJOR6XNG_cjs.defineDialog(registry);
  defineSymbolPicker(registry);
  const dialog = doc.createElement("office-ui-dialog");
  dialog.heading = labels.heading;
  dialog.closeLabel = labels.close;
  const picker = doc.createElement("office-ui-symbol-picker");
  picker.label = labels.heading;
  picker.fontLabel = labels.font ?? null;
  dialog.append(picker);
  return new Promise((resolve) => {
    picker.addEventListener("office-symbol-pick", (event) => {
      resolve(event.detail.symbol);
      dialog.close();
    });
    dialog.addEventListener("office-dialog-close", () => {
      resolve(void 0);
      queueMicrotask(() => dialog.remove());
    });
    host.append(dialog);
    dialog.show();
  });
}

// raw-css:src/form/color-grid.css?raw
var color_grid_default = "/* Tokens: --office-space-*, --office-color-swatch-gap, --office-border, --office-selected,\n   --office-field-border-focus. */\n:host {\n	display: block;\n	color: var(--office-foreground);\n	font: var(--office-font-size-sm) / var(--office-line-height-tight) var(--office-font);\n}\n:host([hidden]) {\n	display: none;\n}\n.grid {\n	box-sizing: border-box;\n	display: grid;\n	gap: var(--office-space-1);\n	padding: var(--office-space-1);\n	width: max-content;\n	/* In a pane narrower than the grid, the swatches shrink instead of overflowing it. */\n	max-width: 100%;\n}\n.heading {\n	padding: var(--office-space-0) var(--office-space-1);\n	background: var(--office-selected);\n	color: var(--office-foreground);\n	font-weight: var(--office-font-weight-bold);\n}\n.cells {\n	display: grid;\n	grid-template-columns: repeat(var(--_columns, 10), minmax(0, var(--office-space-4)));\n	gap: var(--office-color-swatch-gap);\n}\n/* The five variant rows sit flush under one another, as in Office. */\n.variants {\n	display: grid;\n	gap: 0;\n}\n.swatch {\n	box-sizing: border-box;\n	width: 100%;\n	aspect-ratio: 1;\n	padding: 0;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: 0;\n	background: var(--swatch);\n	cursor: pointer;\n}\n.swatch:hover:not(:disabled),\n.swatch:focus-visible,\n.swatch[aria-checked='true'] {\n	outline: var(--office-space-0) solid var(--office-field-border-focus);\n	outline-offset: var(--office-space-px);\n	position: relative;\n	z-index: 1;\n}\n.command {\n	box-sizing: border-box;\n	display: flex;\n	align-items: center;\n	width: 100%;\n	min-height: var(--office-control-height-md);\n	padding: 0 var(--office-space-2);\n	border: 0;\n	border-radius: var(--office-radius-sm);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	text-align: start;\n	cursor: pointer;\n}\n.command:hover:not(:disabled),\n.command:focus-visible,\n.command[aria-checked='true'] {\n	background: var(--office-selected);\n	outline: none;\n}\nbutton:disabled {\n	opacity: 0.4;\n	cursor: not-allowed;\n}\n@media (forced-colors: active) {\n	.swatch {\n		forced-color-adjust: none;\n		border-color: CanvasText;\n	}\n	.swatch:focus-visible,\n	.swatch[aria-checked='true'] {\n		outline-color: Highlight;\n	}\n}\n";

// src/form/color-grid.ts
var COLUMNS = 10;
var OfficeUiColorGrid = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(color_grid_default);
  static properties = {
    themeColors: { attribute: false },
    themeNames: { attribute: false },
    palette: { attribute: false },
    selectedTheme: { attribute: false },
    variantLabel: { attribute: false },
    extraColors: { attribute: false },
    standardColors: { attribute: false },
    recentColors: { attribute: false },
    recentLabel: { attribute: false },
    value: { type: String },
    label: { type: String },
    noneLabel: { attribute: "none-label", type: String },
    automaticLabel: { attribute: "automatic-label", type: String },
    moreLabel: { attribute: "more-label", type: String },
    themeHeading: { attribute: "theme-heading", type: String },
    standardHeading: { attribute: "standard-heading", type: String },
    recentHeading: { attribute: "recent-heading", type: String },
    disabled: chunkYKQC6SDC_cjs.flag
  };
  constructor() {
    super();
    this.themeColors = null;
    this.themeNames = null;
    this.variantLabel = null;
    this.palette = null;
    this.selectedTheme = null;
    this.extraColors = [];
    this.standardColors = color.OFFICE_STANDARD_COLORS;
    this.recentColors = [];
    this.recentLabel = null;
    this.value = null;
    this.label = null;
    this.noneLabel = null;
    this.automaticLabel = null;
    this.moreLabel = null;
    this.themeHeading = "Theme Colors";
    this.standardHeading = "Standard Colors";
    this.recentHeading = "Recent Colors";
    this.disabled = false;
  }
  /** Focus the current choice, or the first item. */
  focus(options) {
    const items = this.items();
    (items.find((item) => item.getAttribute("aria-checked") === "true") ?? items[0])?.focus(
      options
    );
  }
  items() {
    return [...this.renderRoot.querySelectorAll("button:not(:disabled)")];
  }
  pick(color, source, label, more = {}) {
    if (chunkTZF262D7_cjs.present(this.disabled)) return;
    chunkTZF262D7_cjs.emit(this, "office-color-pick", { color, source, label, ...more });
  }
  more() {
    if (!chunkTZF262D7_cjs.present(this.disabled)) chunkTZF262D7_cjs.emit(this, "office-color-more", {});
  }
  onKey(event) {
    const items = this.items();
    const current = items.indexOf(event.target);
    if (current < 0) return;
    const at = (item) => ({
      row: Number(item.dataset.row),
      column: Number(item.dataset.column)
    });
    const from = at(items[current]);
    const inRow = (row2) => items.filter((item) => at(item).row === row2);
    const rows = [...new Set(items.map((item) => at(item).row))];
    const vertical2 = (step2) => {
      const target = rows[rows.indexOf(from.row) + step2];
      if (target === void 0) return void 0;
      return inRow(target).reduce(
        (best, item) => Math.abs(at(item).column - from.column) < Math.abs(at(best).column - from.column) ? item : best
      );
    };
    const next2 = event.key === "ArrowRight" ? items[current + 1] : event.key === "ArrowLeft" ? items[current - 1] : event.key === "ArrowDown" ? vertical2(1) : event.key === "ArrowUp" ? vertical2(-1) : event.key === "Home" ? items[0] : event.key === "End" ? items.at(-1) : void 0;
    if (!["ArrowRight", "ArrowLeft", "ArrowDown", "ArrowUp", "Home", "End"].includes(event.key))
      return;
    if (!next2 && (event.key === "ArrowDown" || event.key === "ArrowUp")) return;
    event.preventDefault();
    event.stopPropagation();
    next2?.focus();
  }
  willUpdate() {
    this.setAttribute("role", "group");
    this.setAttribute("aria-label", this.label ?? "Colors");
  }
  render() {
    const disabled = chunkTZF262D7_cjs.present(this.disabled);
    const value = this.value ? color.normalizePaletteHex(this.value) ?? this.value : null;
    const position = this.selectedTheme;
    const checked = (item, source, column) => position ? source === "theme" && column === position.column && item.variant?.kind === position.variant?.kind && item.variant?.percent === position.variant?.percent : value === item.hex;
    let row2 = 0;
    const command = (text2, name2, checked2, run) => lit.html`<button
				type="button"
				class="command"
				data-command=${name2}
				data-row=${row2++}
				data-column="0"
				role=${checked2 === void 0 ? "button" : "menuitemradio"}
				aria-checked=${checked2 === void 0 ? lit.nothing : String(checked2)}
				?disabled=${disabled}
				@click=${run}
				>${text2}</button
			>`;
    const swatch = (item, source, column) => lit.html`<button
				type="button"
				class="swatch"
				role="menuitemradio"
				data-color=${item.hex}
				data-source=${source}
				data-row=${row2}
				data-column=${column}
				title=${item.label}
				aria-label=${item.label}
				aria-checked=${String(checked(item, source, column))}
				style=${`--swatch:${item.hex}`}
				?disabled=${disabled}
				@click=${() => this.pick(
      item.hex,
      source,
      item.label,
      source === "theme" ? { theme: { column, ...item.variant ? { variant: item.variant } : {} } } : source === "extra" ? { index: column } : {}
    )}
			></button>`;
    const cells = (items, source, columns = COLUMNS) => {
      const result = lit.html`<div class="cells" data-cells=${source} style=${`--_columns:${columns}`}
				>${items.map(
        (item, index) => item ? swatch(item, source, index) : lit.html`<span></span>`
      )}</div
			>`;
      row2++;
      return result;
    };
    const palette = this.palette ?? color.buildThemePalette(this.themeColors ?? void 0, this.themeNames ?? void 0);
    const extra = (this.extraColors ?? []).slice(0, COLUMNS);
    const name = this.palette ? null : this.variantLabel;
    const standard = this.standardColors ?? color.OFFICE_STANDARD_COLORS;
    const variants = (index) => palette.map((column) => {
      const item = column.variants[index];
      return item && name ? { ...item, label: name(column.name, item.variant) } : item;
    });
    const recent = (this.recentColors ?? []).map((hex) => color.normalizePaletteHex(hex)).filter((hex) => !!hex).slice(0, COLUMNS).map((hex) => {
      const upper = hex.toUpperCase();
      return { hex, label: this.recentLabel?.(upper) ?? upper };
    });
    const automatic = this.automaticLabel;
    const none = this.noneLabel;
    const more = this.moreLabel;
    return lit.html`<div class="grid" part="grid" @keydown=${this.onKey}
			>${automatic ? command(
      automatic,
      "automatic",
      value === "automatic",
      () => this.pick("automatic", "automatic", automatic)
    ) : lit.nothing}${none ? command(none, "none", value === "none", () => this.pick("none", "none", none)) : lit.nothing}
			${palette.length ? lit.html`<div class="heading">${this.themeHeading}</div>
							${cells(
      palette.map((column) => column.base),
      "theme",
      palette.length
    )}
							<div class="variants"
								>${[0, 1, 2, 3, 4].map(
      (index) => cells(variants(index), "theme", palette.length)
    )}</div
							>` : lit.nothing}
			${extra.length ? cells(extra, "extra") : lit.nothing}
			${standard.length ? lit.html`<div class="heading">${this.standardHeading}</div> ${cells(standard, "standard")}` : lit.nothing}
			${recent.length ? lit.html`<div class="heading">${this.recentHeading}</div> ${cells(recent, "recent")}` : lit.nothing}
			${more ? command(more, "more", void 0, () => this.more()) : lit.nothing}</div
		>`;
  }
};
var defineColorGrid = chunkTZF262D7_cjs.definer("office-ui-color-grid", () => OfficeUiColorGrid);

// src/chart/data-sheet-keys.ts
var STEPS = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1]
};
function exists(row2, col, rows, cols) {
  return row2 >= 0 && col >= 0 && row2 < rows && col < cols && !(row2 === 0 && col === 0);
}
function step(row2, col, [dr, dc], rows, cols) {
  return exists(row2 + dr, col + dc, rows, cols) ? { row: row2 + dr, col: col + dc } : { row: row2, col };
}
function chartDataSheetKeyAction(key, mode, row2, col, rows, cols) {
  if (key.ctrlKey || key.metaKey || key.altKey) return { type: "native" };
  const arrow = STEPS[key.key];
  if (arrow) {
    return mode === "edit" ? { type: "native" } : { type: "move", ...step(row2, col, arrow, rows, cols) };
  }
  switch (key.key) {
    case "F2":
      return { type: "edit" };
    case "Escape":
      return { type: "revert" };
    case "Enter":
      return { type: "move", ...step(row2, col, key.shiftKey ? [-1, 0] : [1, 0], rows, cols) };
    case "Tab": {
      const target = step(row2, col, key.shiftKey ? [0, -1] : [0, 1], rows, cols);
      return target.col === col ? { type: "native" } : { type: "move", ...target };
    }
    case "Backspace":
    case "Delete":
      return mode === "ready" ? { type: "typing" } : { type: "native" };
    default:
      return key.key.length === 1 && mode === "ready" ? { type: "typing" } : { type: "native" };
  }
}

// src/chart/data-sheet-labels.ts
var CHART_DATA_SHEET_ENGLISH = {
  heading: "Data",
  addCategory: "Add category",
  addSeries: "Add series",
  addCategoryShort: "Cat",
  addSeriesShort: "Series",
  removeCategory: "Remove category",
  removeSeries: "Remove series",
  categories: "Categories",
  seriesName: "Series {number}",
  categoryLabel: "Categories {number}",
  valueCell: "{name} value {number}",
  summary: "{series} series \xB7 {categories} categories",
  invalidNumber: "Enter a number"
};
function fill2(template, values) {
  return template.replace(
    /\{\{?(\w+)\}?\}/g,
    (whole, key) => key in values ? String(values[key]) : whole
  );
}

// raw-css:src/chart/data-sheet.css?raw
var data_sheet_default = ":host {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-1-5);\n	min-width: 0;\n	font-family: var(--office-font);\n	font-size: var(--office-font-size-xs);\n	color: var(--office-foreground);\n}\n:host([hidden]),\n[hidden] {\n	display: none !important;\n}\n.head {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1-5);\n}\n.heading {\n	font-weight: var(--office-font-weight-bold);\n}\n.actions {\n	display: flex;\n	gap: var(--office-space-1);\n	margin-inline-start: auto;\n}\n.actions button {\n	min-height: var(--office-control-height-xs);\n	padding: 0 var(--office-space-1-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-sm);\n	background: var(--office-surface);\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n}\n.actions button:hover {\n	background: var(--office-selected);\n}\n.summary,\n.status {\n	color: var(--office-muted-foreground);\n}\n.status:empty {\n	display: none;\n}\n/* Wide sheets scroll inside the element; the pane around it never scrolls sideways. */\n.scroll {\n	overflow-x: auto;\n}\ntable {\n	width: 100%;\n	border-collapse: collapse;\n}\nth,\ntd {\n	min-width: calc(var(--office-space-4) * 4);\n	padding: var(--office-space-px);\n	border: var(--office-border-width) solid var(--office-border);\n	font-weight: normal;\n	text-align: start;\n}\nthead th,\nth.category {\n	background: var(--office-surface);\n}\n/* The category column stays in view while the value columns scroll. */\nth.corner,\nth.category {\n	position: sticky;\n	inset-inline-start: 0;\n	z-index: 1;\n}\n.header {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-0);\n}\n.cell {\n	box-sizing: border-box;\n	width: 100%;\n	min-width: 0;\n	height: var(--office-control-height-xs);\n	padding: 0 var(--office-space-1);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius-xs);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	outline: none;\n}\ntd .cell {\n	text-align: end;\n	font-variant-numeric: tabular-nums;\n}\n.cell:focus {\n	border-color: var(--office-accent);\n	background: var(--office-background);\n}\n.cell:disabled {\n	opacity: 0.6;\n}\n/* The cell of the chart part picked on the canvas. */\n.cell.highlight {\n	box-shadow: inset 0 0 0 var(--office-border-width) var(--office-accent);\n}\n.remove {\n	flex: none;\n	width: var(--office-icon-size-md);\n	padding: 0;\n	border: none;\n	background: transparent;\n	color: var(--office-muted-foreground);\n	cursor: pointer;\n}\n.remove:hover {\n	color: var(--office-danger);\n}\n@media (pointer: coarse), (max-width: 767px) {\n	.actions button,\n	.remove {\n		min-width: var(--office-touch-target);\n		min-height: var(--office-touch-target);\n	}\n}\n";

// src/chart/data-sheet.ts
var EMPTY2 = { categories: [], series: [] };
var OfficeUiChartDataSheet = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(data_sheet_default);
  static properties = {
    data: { attribute: false },
    highlight: { attribute: false },
    disabled: { type: Boolean, reflect: true },
    locale: { type: String }
  };
  text = CHART_DATA_SHEET_ENGLISH;
  mode = "ready";
  invalid = false;
  highlightKey = null;
  constructor() {
    super();
    this.data = EMPTY2;
    this.highlight = null;
    this.disabled = false;
    this.locale = "";
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...CHART_DATA_SHEET_ENGLISH, ...value };
    this.requestUpdate("labels");
  }
  /** The number convention: `locale`, else the browser's, as Office follows the system locale. */
  get language() {
    return this.locale || globalThis.navigator?.language || void 0;
  }
  parse = (raw) => text$1.parseLocaleNumber(raw, this.language);
  /** The text a cell shows for the current data. */
  cellText(row2, col) {
    if (row2 === 0) return this.data.series[col - 1]?.name ?? "";
    if (col === 0) return this.data.categories[row2 - 1] ?? "";
    const value = this.data.series[col - 1]?.values[row2 - 1];
    return typeof value === "number" ? text$1.formatLocaleNumber(value, this.language) : "";
  }
  /**
   * Applies `edits` to the shown data and emits them. Product subclasses override this to map
   * the edits onto their own model as well.
   */
  emitEdits(edits) {
    if (edits.length === 0 || this.disabled) return;
    this.data = chart.applyChartDataSheetEdits(this.data, edits);
    const detail = { edits, data: this.data };
    this.fire("office-chart-data-change", detail);
  }
  position(input) {
    return { row: Number(input.dataset.row), col: Number(input.dataset.col) };
  }
  commit(input) {
    const cell = this.position(input);
    if (input.value === this.cellText(cell.row, cell.col)) return;
    const edit = chart.chartDataSheetCellEdit(cell, input.value, this.parse);
    this.invalid = edit === null;
    if (edit) this.emitEdits([edit]);
    this.requestUpdate();
  }
  focusCell(row2, col) {
    const cell = this.renderRoot.querySelector(
      `input[data-row="${row2}"][data-col="${col}"]`
    );
    cell?.focus();
    cell?.select();
  }
  onKeyDown(event) {
    event.stopPropagation();
    const input = event.target;
    const { row: row2, col } = this.position(input);
    const rows = this.data.categories.length + 1;
    const cols = this.data.series.length + 1;
    const action = chartDataSheetKeyAction(event, this.mode, row2, col, rows, cols);
    if (action.type === "native") return;
    if (action.type === "typing") {
      this.mode = "enter";
      return;
    }
    event.preventDefault();
    if (action.type === "edit") {
      this.mode = "edit";
      input.setSelectionRange(input.value.length, input.value.length);
    } else if (action.type === "revert") {
      input.value = this.cellText(row2, col);
      this.mode = "ready";
      this.invalid = false;
      this.requestUpdate();
      input.select();
    } else {
      this.commit(input);
      this.focusCell(action.row, action.col);
    }
  }
  onFocus(event) {
    this.mode = "ready";
    event.target.select();
  }
  onPaste(event) {
    event.stopPropagation();
    const text2 = event.clipboardData?.getData("text/plain") ?? "";
    if (!/[\t\n\r]/.test(text2.replace(/\r?\n$/, ""))) return;
    event.preventDefault();
    const anchor = this.position(event.target);
    this.emitEdits(chart.chartDataSheetPasteEdits(this.data, anchor, text$1.parseTsv(text2), this.parse));
  }
  updated() {
    const { highlight } = this;
    const key = highlight ? `${highlight.series}:${highlight.point ?? ""}` : null;
    if (key !== null && key !== this.highlightKey) {
      this.renderRoot.querySelector(".highlight")?.scrollIntoView?.({
        block: "nearest",
        inline: "nearest"
      });
    }
    this.highlightKey = key;
  }
  cell(row2, col, label, marked) {
    return lit.html`<input
			type="text"
			class=${marked ? "cell highlight" : "cell"}
			inputmode=${row2 > 0 && col > 0 ? "decimal" : "text"}
			data-row=${row2}
			data-col=${col}
			aria-label=${label}
			?disabled=${this.disabled}
			.value=${live_js.live(this.cellText(row2, col))}
			@focus=${this.onFocus}
			@keydown=${this.onKeyDown}
			@change=${(event) => this.commit(event.target)}
			@paste=${this.onPaste}
			@copy=${(event) => event.stopPropagation()}
			@cut=${(event) => event.stopPropagation()}
		/>`;
  }
  removeButton(label, edit) {
    return lit.html`<button
			type="button"
			class="remove"
			title=${label}
			aria-label=${label}
			@click=${() => this.emitEdits([edit])}
			>×</button
		>`;
  }
  render() {
    const { categories, series } = this.data;
    const t2 = this.text;
    const edit = !this.disabled;
    const mark = this.highlight;
    return lit.html`<div class="head"
				><span class="heading">${t2.heading}</span>${edit ? lit.html`<span class="actions"
								><button
									type="button"
									data-action="add-category"
									title=${t2.addCategory}
									aria-label=${t2.addCategory}
									@click=${() => this.emitEdits([{ kind: "add-category" }])}
									>+ ${t2.addCategoryShort}</button
								><button
									type="button"
									data-action="add-series"
									title=${t2.addSeries}
									aria-label=${t2.addSeries}
									@click=${() => this.emitEdits([{ kind: "add-series" }])}
									>+ ${t2.addSeriesShort}</button
								></span
							>` : lit.nothing}</div
			><div class="summary"
				>${fill2(t2.summary, { series: series.length, categories: categories.length })}</div
			><div class="scroll"
				><table role="grid" aria-label=${t2.heading}
					><thead
						><tr
							><th class="corner" aria-label=${t2.categories}></th>${series.map(
      (entry, index) => lit.html`<th
										><span class="header"
											>${this.cell(
        0,
        index + 1,
        fill2(t2.seriesName, { number: index + 1 }),
        mark?.series === index && mark.point === void 0
      )}${edit && series.length > 1 ? this.removeButton(t2.removeSeries, {
        kind: "remove-series",
        series: index
      }) : lit.nothing}</span
										></th
									>`
    )}</tr
						></thead
					><tbody
						>${categories.map(
      (_, row2) => lit.html`<tr
									><th class="category"
										><span class="header"
											>${this.cell(row2 + 1, 0, fill2(t2.categoryLabel, { number: row2 + 1 }), false)}${edit && categories.length > 1 ? this.removeButton(t2.removeCategory, {
        kind: "remove-category",
        category: row2
      }) : lit.nothing}</span
										></th
									>${series.map(
        (entry, col) => lit.html`<td
												>${this.cell(
          row2 + 1,
          col + 1,
          fill2(t2.valueCell, { name: entry.name, number: row2 + 1 }),
          mark?.series === col && mark.point === row2
        )}</td
											>`
      )}</tr
								>`
    )}</tbody
					></table
				></div
			><div class="status" role="status">${this.invalid ? t2.invalidNumber : ""}</div>`;
  }
};
var defineChartDataSheet = chunkTZF262D7_cjs.definer(
  "office-ui-chart-data-sheet",
  () => OfficeUiChartDataSheet
);

// raw-css:src/dialog/progress-dialog.css?raw
var progress_dialog_default = ":host {\n	display: none;\n	position: fixed;\n	inset: 0;\n	/* Above popovers and the File backstage the job is started from. */\n	z-index: calc(var(--office-z-popover) + 100);\n	align-items: center;\n	justify-content: center;\n}\n:host([open]) {\n	display: flex;\n}\n.backdrop {\n	position: absolute;\n	inset: 0;\n	background: var(--office-overlay);\n}\n.box {\n	position: relative;\n	box-sizing: border-box;\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-3);\n	width: min(calc(100vw - 2 * var(--office-space-4)), 24rem);\n	padding: var(--office-space-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-lg);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n	font-family: var(--office-font);\n}\nh2 {\n	margin: 0;\n	font-size: var(--office-font-size);\n	font-weight: 600;\n}\n.track {\n	height: var(--office-space-2-5);\n	overflow: hidden;\n	border-radius: var(--office-radius-full);\n	background: var(--office-selected);\n}\n.fill {\n	height: 100%;\n	border-radius: inherit;\n	background: var(--office-accent);\n	transition: width 300ms ease-out;\n}\n.row {\n	display: flex;\n	align-items: center;\n	justify-content: space-between;\n	gap: var(--office-space-2);\n	font-size: var(--office-font-size-xs);\n	color: var(--office-muted-foreground);\n}\n.percent {\n	font-variant-numeric: tabular-nums;\n}\n.actions {\n	display: flex;\n	justify-content: flex-end;\n}\nbutton {\n	box-sizing: border-box;\n	min-height: var(--office-control-height-lg);\n	padding: var(--office-space-1-5) var(--office-space-3-5);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: 500 var(--office-font-size) / 1.2 var(--office-font);\n	cursor: pointer;\n}\nbutton:hover {\n	background: var(--office-selected);\n}\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n@media (prefers-reduced-motion: reduce) {\n	.fill {\n		transition: none;\n	}\n}\n@media (pointer: coarse) {\n	button {\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.fill {\n		background: Highlight;\n	}\n	.track {\n		border: var(--office-border-width) solid CanvasText;\n	}\n}\n";

// src/dialog/progress-dialog.ts
function percent2(value) {
  return Number.isFinite(value) ? Math.min(100, Math.max(0, Math.round(value))) : 0;
}
var OfficeUiProgressDialog = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static cancelEvent = "office-progress-cancel";
  static testIdPrefix = "office-progress";
  static styles = chunkYKQC6SDC_cjs.controlStyles(progress_dialog_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { open: false, title: "", progress: 0, status: "" };
  wasOpen = false;
  returnFocus = null;
  constructor() {
    super();
    this.addEventListener("keydown", (event) => this.onKey(event));
    this.addEventListener("mousedown", (event) => this.onPress(event));
  }
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value;
    this.requestUpdate("state");
  }
  get cancelButton() {
    return this.renderRoot.querySelector("button");
  }
  onKey(event) {
    if (!this.model.open) return;
    if (event.key === "Tab" || event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      this.cancelButton?.focus();
    }
  }
  onPress(event) {
    if (!this.model.open) return;
    const cancel = this.cancelButton;
    if (cancel && event.composedPath().includes(cancel)) return;
    event.preventDefault();
  }
  cancel() {
    this.fire(this.constructor.cancelEvent, {});
  }
  willUpdate() {
    this.toggleAttribute("open", this.model.open);
  }
  updated(_changed) {
    const open = this.model.open;
    if (open && !this.wasOpen) {
      const active2 = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
      this.returnFocus = active2 && active2 !== this.ownerDocument.body ? active2 : null;
      this.cancelButton?.focus();
    } else if (!open && this.wasOpen) {
      const target = this.returnFocus;
      this.returnFocus = null;
      target?.focus?.();
    }
    this.wasOpen = open;
  }
  render() {
    const { testIdPrefix: p } = this.constructor;
    const s = this.model;
    if (!s.open) return lit.html``;
    const value = percent2(s.progress);
    return lit.html`
			<div class="backdrop"></div>
			<div
				class="box"
				role="dialog"
				aria-modal="true"
				aria-labelledby="title"
				aria-describedby="status"
				data-testid="${p}-dialog"
			>
				<h2 id="title">${s.title}</h2>
				<div
					class="track"
					role="progressbar"
					aria-labelledby="title"
					aria-valuemin="0"
					aria-valuemax="100"
					aria-valuenow=${value}
					data-testid="${p}-bar"
				>
					<div class="fill" style="width:${value}%"></div>
				</div>
				<div class="row">
					<span id="status" aria-live="polite">${s.status}</span>
					<span class="percent" aria-hidden="true">${value}%</span>
				</div>
				<div class="actions">
					<button type="button" data-testid="${p}-cancel" @click=${() => this.cancel()}
						>${s.cancelLabel ?? "Cancel"}</button
					>
				</div>
			</div>
		`;
  }
};
var defineProgressDialog = chunkTZF262D7_cjs.definer(
  "office-ui-progress-dialog",
  () => OfficeUiProgressDialog
);
var VBA_UI_LOCALES = ["en", "fr", "de", "es", "zh-CN", "ja", "ko"];
function vbaUiLocale(locale) {
  if (/^zh(?:[-_]|$)/iu.test(locale ?? "")) return "zh-CN";
  return i18n.normalizeLocale(locale, VBA_UI_LOCALES, "en");
}

// src/vba/strings/security.ts
var MACRO_SECURITY_COPY = {
  en: {
    securityTitle: "Macro Settings",
    securityOn: "Disable VBA macros with notification: a file opens with its macros disabled, and they run only after you select Enable Content on its message bar. Enabling lasts until the file is closed. This app sets this; it cannot be changed here.",
    securityOff: "Disable VBA macros without notification: this app has turned macros off."
  },
  fr: {
    securityTitle: "Param\xE8tres des macros",
    securityOn: "D\xE9sactiver les macros VBA avec notification : un fichier s'ouvre avec ses macros d\xE9sactiv\xE9es, qui ne s'ex\xE9cutent qu'apr\xE8s avoir s\xE9lectionn\xE9 Activer le contenu dans sa barre de messages. L'activation dure jusqu'\xE0 la fermeture du fichier. Ce param\xE8tre est fix\xE9 par cette application et ne peut pas \xEAtre modifi\xE9 ici.",
    securityOff: "D\xE9sactiver les macros VBA sans notification : cette application a d\xE9sactiv\xE9 les macros."
  },
  de: {
    securityTitle: "Makroeinstellungen",
    securityOn: "VBA-Makros mit Benachrichtigung deaktivieren: Eine Datei wird mit deaktivierten Makros ge\xF6ffnet; sie werden erst ausgef\xFChrt, nachdem Sie in der Meldungsleiste \u201EInhalt aktivieren\u201C gew\xE4hlt haben. Die Aktivierung gilt, bis die Datei geschlossen wird. Diese App legt die Einstellung fest; sie kann hier nicht ge\xE4ndert werden.",
    securityOff: "VBA-Makros ohne Benachrichtigung deaktivieren: Diese App hat Makros ausgeschaltet."
  },
  es: {
    securityTitle: "Configuraci\xF3n de macros",
    securityOn: "Deshabilitar macros de VBA con notificaci\xF3n: un archivo se abre con sus macros deshabilitadas, que solo se ejecutan despu\xE9s de seleccionar Habilitar contenido en su barra de mensajes. La habilitaci\xF3n dura hasta que se cierra el archivo. Esta aplicaci\xF3n fija esta opci\xF3n; no se puede cambiar aqu\xED.",
    securityOff: "Deshabilitar macros de VBA sin notificaci\xF3n: esta aplicaci\xF3n ha desactivado las macros."
  },
  "zh-CN": {
    securityTitle: "\u5B8F\u8BBE\u7F6E",
    securityOn: "\u7981\u7528 VBA \u5B8F,\u5E76\u53D1\u51FA\u901A\u77E5:\u6587\u4EF6\u6253\u5F00\u65F6\u5176\u5B8F\u5904\u4E8E\u7981\u7528\u72B6\u6001,\u53EA\u6709\u5728\u6D88\u606F\u680F\u4E2D\u9009\u62E9\u201C\u542F\u7528\u5185\u5BB9\u201D\u540E\u624D\u4F1A\u8FD0\u884C\u3002\u542F\u7528\u72B6\u6001\u6301\u7EED\u5230\u6587\u4EF6\u5173\u95ED\u4E3A\u6B62\u3002\u6B64\u8BBE\u7F6E\u7531\u6B64\u5E94\u7528\u51B3\u5B9A,\u65E0\u6CD5\u5728\u6B64\u5904\u66F4\u6539\u3002",
    securityOff: "\u7981\u7528 VBA \u5B8F,\u4E14\u4E0D\u901A\u77E5:\u6B64\u5E94\u7528\u5DF2\u5173\u95ED\u5B8F\u3002"
  },
  ja: {
    securityTitle: "\u30DE\u30AF\u30ED\u306E\u8A2D\u5B9A",
    securityOn: "\u8B66\u544A\u3057\u3066 VBA \u30DE\u30AF\u30ED\u3092\u7121\u52B9\u306B\u3059\u308B: \u30D5\u30A1\u30A4\u30EB\u306F\u30DE\u30AF\u30ED\u304C\u7121\u52B9\u306A\u72B6\u614B\u3067\u958B\u304D\u3001\u30E1\u30C3\u30BB\u30FC\u30B8 \u30D0\u30FC\u3067 [\u30B3\u30F3\u30C6\u30F3\u30C4\u306E\u6709\u52B9\u5316] \u3092\u9078\u629E\u3057\u305F\u5F8C\u306B\u306E\u307F\u5B9F\u884C\u3055\u308C\u307E\u3059\u3002\u6709\u52B9\u5316\u306F\u30D5\u30A1\u30A4\u30EB\u3092\u9589\u3058\u308B\u307E\u3067\u7D9A\u304D\u307E\u3059\u3002\u3053\u306E\u8A2D\u5B9A\u306F\u3053\u306E\u30A2\u30D7\u30EA\u304C\u6C7A\u3081\u3066\u304A\u308A\u3001\u3053\u3053\u3067\u306F\u5909\u66F4\u3067\u304D\u307E\u305B\u3093\u3002",
    securityOff: "\u8B66\u544A\u305B\u305A\u306B VBA \u30DE\u30AF\u30ED\u3092\u7121\u52B9\u306B\u3059\u308B: \u3053\u306E\u30A2\u30D7\u30EA\u306F\u30DE\u30AF\u30ED\u3092\u30AA\u30D5\u306B\u3057\u3066\u3044\u307E\u3059\u3002"
  },
  ko: {
    securityTitle: "\uB9E4\uD06C\uB85C \uC124\uC815",
    securityOn: "\uC54C\uB9BC\uC774 \uD3EC\uD568\uB41C VBA \uB9E4\uD06C\uB85C \uC0AC\uC6A9 \uC548 \uD568: \uD30C\uC77C\uC740 \uB9E4\uD06C\uB85C\uAC00 \uAEBC\uC9C4 \uC0C1\uD0DC\uB85C \uC5F4\uB9AC\uBA70 \uBA54\uC2DC\uC9C0 \uD45C\uC2DC\uC904\uC5D0\uC11C [\uCF58\uD150\uCE20 \uC0AC\uC6A9]\uC744 \uC120\uD0DD\uD55C \uD6C4\uC5D0\uB9CC \uC2E4\uD589\uB429\uB2C8\uB2E4. \uC0AC\uC6A9 \uC0C1\uD0DC\uB294 \uD30C\uC77C\uC744 \uB2EB\uC744 \uB54C\uAE4C\uC9C0 \uC720\uC9C0\uB429\uB2C8\uB2E4. \uC774 \uC124\uC815\uC740 \uC774 \uC571\uC774 \uC815\uD558\uBA70 \uC5EC\uAE30\uC11C \uBC14\uAFC0 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
    securityOff: "\uC54C\uB9BC \uC5C6\uC774 VBA \uB9E4\uD06C\uB85C \uC0AC\uC6A9 \uC548 \uD568: \uC774 \uC571\uC774 \uB9E4\uD06C\uB85C\uB97C \uAED0\uC2B5\uB2C8\uB2E4."
  }
};
function macroSecurityCopy(locale) {
  return MACRO_SECURITY_COPY[vbaUiLocale(locale)];
}

exports.CHART_AREA_TARGET = CHART_AREA_TARGET;
exports.DEFAULT_CHART_GLOW = DEFAULT_CHART_GLOW;
exports.DEFAULT_CHART_SHADOW = DEFAULT_CHART_SHADOW;
exports.DEFAULT_CHART_TEXTURE = DEFAULT_CHART_TEXTURE;
exports.DEFAULT_CLOUD_FILES_LABELS = DEFAULT_CLOUD_FILES_LABELS;
exports.DEFAULT_CONNECTED_SERVICES_LABELS = DEFAULT_CONNECTED_SERVICES_LABELS;
exports.MACRO_SECURITY_COPY = MACRO_SECURITY_COPY;
exports.OfficeUiMessageDialog = OfficeUiMessageDialog;
exports.SAVE_PROGRESS_TEXT = SAVE_PROGRESS_TEXT;
exports.alertDialog = alertDialog;
exports.buildChartFormatModel = buildChartFormatModel;
exports.chartAnalysisFieldIntent = chartAnalysisFieldIntent;
exports.chartFormatPaneTitle = chartFormatPaneTitle;
exports.chartFormatSourceTabs = chartFormatSourceTabs;
exports.chartFormatTargetLabel = chartFormatTargetLabel;
exports.chartFormatTargetOptions = chartFormatTargetOptions;
exports.confirmDialog = confirmDialog;
exports.createLiveColorInput = createLiveColorInput;
exports.defineChartDataSheet = defineChartDataSheet;
exports.defineChartFormatPane = defineChartFormatPane;
exports.defineChartPicker = defineChartPicker;
exports.defineColorGrid = defineColorGrid;
exports.defineConnectedServices = defineConnectedServices;
exports.defineContextMenu = defineContextMenu;
exports.defineFormatSection = defineFormatSection;
exports.defineGallery = defineGallery;
exports.defineMessageBar = defineMessageBar;
exports.defineOpenPlaces = defineOpenPlaces;
exports.defineOptionsDialog = defineOptionsDialog;
exports.definePasteOptions = definePasteOptions;
exports.defineProgressDialog = defineProgressDialog;
exports.defineRadio = defineRadio;
exports.defineReadOnlyBanner = defineReadOnlyBanner;
exports.defineRibbon = defineRibbon;
exports.defineRibbonActions = defineRibbonActions;
exports.defineRibbonSection = defineRibbonSection;
exports.defineRibbonToggle = defineRibbonToggle;
exports.defineSearchField = defineSearchField;
exports.defineStatusBar = defineStatusBar;
exports.defineSwitch = defineSwitch;
exports.defineTitleBar = defineTitleBar;
exports.defineToasts = defineToasts;
exports.defineZoomSlider = defineZoomSlider;
exports.handleLiveColorEvent = handleLiveColorEvent;
exports.isFontFamilyAvailable = isFontFamilyAvailable;
exports.macroSecurityCopy = macroSecurityCopy;
exports.pickOfficeSymbol = pickOfficeSymbol;
exports.placePopupAt = placePopupAt;
exports.promptDialog = promptDialog;
exports.queueMessageDialog = queueMessageDialog;
exports.saveProgressLabel = saveProgressLabel;
exports.saveProgressStepChanged = saveProgressStepChanged;
exports.scanAvailableFontFamilies = scanAvailableFontFamilies;
exports.translateChartFormatText = translateChartFormatText;
exports.vbaUiLocale = vbaUiLocale;
exports.zoomFitName = zoomFitName;
