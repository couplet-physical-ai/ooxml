import { chartFormatEn, CHART_FORMAT_LOCALES, CHART_FORMAT_STRINGS } from './chunk-HN33O5PV.js';
import { OfficeUiCheckable } from './chunk-MAEH2HZS.js';
import { OfficeElement, controlStyles, valueOn, flag, present, definer, emit } from './chunk-RC3W3CDI.js';
import { html, nothing } from 'lit';
import { chartSeriesEntries, chartLabelPositions, chartGroupPaintsLine, chartTargetShape, chartSeriesSecondaryAxisSupported, chartTargetHasText, chartDrawingColorFromHex, chartSeriesOnSecondaryAxis, chartSeriesMarkersSupported, chartSeriesAnalysisSupported, chartSpaceRangeNumbers, resolveChartGradient, chartTargetEffects, chartTargetTextFormatting, chartFormatTargetKey, CHART_MARKER_SYMBOLS, chartErrorBarSourceFromText, chartPointsToEmu, chartEffectEditsFromAppearance, chartThreeDFromAppearance, chartDrawingGradientFrom, chartTargetThreeD, chartErrorBarSourceText } from 'ooxml-core/chart';
import { resolveDrawingColor } from 'ooxml-core/drawingml';
import { normalizeLocale } from 'ooxml-core/i18n';
import { live } from 'lit/directives/live.js';
import { repeat } from 'lit/directives/repeat.js';
import { unsafeStatic, html as html$1 } from 'lit/static-html.js';

// raw-css:src/form/radio.css?raw
var radio_default = `/* Tokens: --office-checkbox-size, --office-radio-dot-size and their -touch variants. */
:host {
	display: inline-grid;
	box-sizing: border-box;
	width: var(--office-checkbox-size);
	height: var(--office-checkbox-size);
	flex: none;
	place-items: center;
	border: var(--office-border-width) solid var(--office-checkbox-border);
	border-radius: 50%;
	background: var(--office-checkbox-background);
	cursor: pointer;
	vertical-align: middle;
}
:host([checked]) {
	border-color: var(--office-checkbox-accent);
}
:host(:focus-visible) {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
:host([disabled]) {
	opacity: 0.5;
	cursor: not-allowed;
}
.dot {
	display: none;
	width: var(--office-radio-dot-size);
	height: var(--office-radio-dot-size);
	border-radius: 50%;
	background: var(--office-checkbox-accent);
}
:host([checked]) .dot {
	display: block;
}

@media (pointer: coarse), (max-width: 767px) {
	:host {
		width: var(--office-checkbox-size-touch);
		height: var(--office-checkbox-size-touch);
	}
	.dot {
		width: var(--office-radio-dot-size-touch);
		height: var(--office-radio-dot-size-touch);
	}
}
@media (forced-colors: active) {
	:host {
		border-color: CanvasText;
		background: Canvas;
		forced-color-adjust: auto;
	}
	:host([checked]) {
		border-color: Highlight;
	}
	.dot {
		background: Highlight;
	}
	:host([disabled]) {
		border-color: GrayText;
	}
	:host([disabled]) .dot {
		background: GrayText;
	}
	:host(:focus-visible) {
		outline-color: Highlight;
	}
}
`;

// src/form/radio.ts
function groupOf(radio, scope) {
  let name = radio.name;
  return !name || !scope ? [radio] : [...scope.querySelectorAll(radio.localName)].filter(
    (other) => other.name === name && other.form === radio.form
  );
}
function labelText(label, self) {
  let text2 = "";
  for (let node of label.childNodes)
    node !== self && (node.nodeType === 3 ? text2 += node.textContent ?? "" : node instanceof Element && !node.localName.includes("-") && !/^(select|input|textarea)$/u.test(node.localName) && (text2 += labelText(node, self)));
  return text2;
}
function refreshTabStops(group) {
  let enabled = group.filter((item) => !present(item.disabled)), stop = enabled.find((item) => present(item.checked)) ?? enabled[0];
  for (let item of group) item.tabIndex = item === stop ? 0 : -1;
}
var OfficeUiRadio = class extends OfficeElement {
  static formAssociated = true;
  static styles = controlStyles(radio_default);
  static properties = {
    checked: flag,
    disabled: flag,
    value: valueOn,
    name: { type: String, reflect: true }
  };
  internals;
  defaultChecked = false;
  scope = null;
  autoNamed = false;
  constructor() {
    super(), this.checked = false, this.disabled = false, this.value = "on", this.name = "";
    try {
      this.internals = this.attachInternals();
    } catch {
      this.internals = void 0;
    }
    this.addEventListener("click", (event) => {
      present(this.disabled) ? event.preventDefault() : this.select(true);
    }), this.addEventListener("keydown", (event) => this.onKey(event)), this.addEventListener("focus", () => this.syncName());
  }
  get form() {
    return this.internals?.form ?? null;
  }
  connectedCallback() {
    this.defaultChecked = present(this.checked);
    let root = this.getRootNode();
    this.scope = root instanceof Document || root instanceof ShadowRoot ? root : null, super.connectedCallback(), this.syncName();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.scope && refreshTabStops(groupOf(this, this.scope).filter((item) => item !== this));
  }
  formResetCallback() {
    this.checked = this.defaultChecked;
  }
  formDisabledCallback(disabled) {
    this.disabled = disabled;
  }
  /** Check this radio and, for user intent, announce it. No-op when already checked. */
  select(emit2) {
    present(this.checked) || (this.checked = true, emit2 && (this.dispatchEvent(new Event("input", { bubbles: true, composed: true })), this.dispatchEvent(new Event("change", { bubbles: true, composed: true }))));
  }
  /**
   * A custom element is not named by a wrapping `<label>` in every browser's accessibility
   * tree, so mirror the label text into `aria-label` unless the host named it.
   */
  syncName() {
    if (this.hasAttribute("aria-labelledby") || this.hasAttribute("aria-label") && !this.autoNamed) return;
    let label = this.closest("label") ?? this.internals?.labels?.[0], text2 = label ? labelText(label, this).replace(/\s+/gu, " ").trim() : "";
    text2 && (this.autoNamed = true, this.setAttribute("aria-label", text2));
  }
  peers() {
    return groupOf(this, this.scope ?? this.getRootNode());
  }
  onKey(event) {
    if (present(this.disabled) || event.ctrlKey || event.metaKey || event.altKey) return;
    if (event.key === " ") {
      event.preventDefault(), this.select(true);
      return;
    }
    let list = this.peers().filter((item) => !present(item.disabled)), index = list.indexOf(this), last = list.length - 1, next = event.key === "ArrowRight" || event.key === "ArrowDown" ? (index + 1) % list.length : event.key === "ArrowLeft" || event.key === "ArrowUp" ? (index + last) % list.length : event.key === "Home" ? 0 : event.key === "End" ? last : -1;
    if (next < 0 || index < 0) return;
    event.preventDefault(), event.stopPropagation();
    let target = list[next];
    target.select(true), target.focus();
  }
  /** The host carries the semantics: role, state, form value and the group's tab stop. */
  willUpdate() {
    let checked = present(this.checked), disabled = present(this.disabled);
    if (this.setAttribute("role", "radio"), this.setAttribute("aria-checked", String(checked)), this.setAttribute("aria-disabled", String(disabled)), this.internals?.setFormValue?.(checked && !disabled ? this.value : null), this.isConnected) {
      if (this.scope = this.getRootNode(), checked)
        for (let peer of this.peers())
          peer !== this && present(peer.checked) && (peer.checked = false);
      refreshTabStops(this.peers());
    } else this.setAttribute("tabindex", disabled ? "-1" : "0");
  }
  render() {
    return html`<span class="dot"></span>`;
  }
}, defineRadio = definer("office-ui-radio", () => OfficeUiRadio);

// raw-css:src/form/checkbox.css?raw
var checkbox_default = `:host {
	display: inline-grid;
	box-sizing: border-box;
	width: var(--office-checkbox-size);
	height: var(--office-checkbox-size);
	flex: none;
	place-items: center;
	border: var(--office-border-width) solid var(--office-checkbox-border);
	border-radius: var(--office-checkbox-radius);
	background: var(--office-checkbox-background);
	color: var(--office-checkbox-accent-foreground);
	cursor: pointer;
	vertical-align: middle;
}
:host([checked]) {
	border-color: var(--office-checkbox-accent);
	background: var(--office-checkbox-accent);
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
	width: var(--office-icon-size-sm);
	height: var(--office-icon-size-sm);
}
:host([checked]) svg {
	display: block;
}

@media (pointer: coarse), (max-width: 767px) {
	:host {
		width: var(--office-checkbox-size-touch);
		height: var(--office-checkbox-size-touch);
	}
	svg {
		width: var(--office-icon-size-md);
		height: var(--office-icon-size-md);
	}
}
@media (forced-colors: active) {
	:host {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
		forced-color-adjust: auto;
	}
	:host([checked]) {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// src/form/checkbox.ts
var OfficeUiCheckbox = class extends OfficeUiCheckable {
  static styles = controlStyles(checkbox_default);
  semantics = "checkbox";
  render() {
    return this.renderCheck();
  }
}, defineCheckbox = definer("office-ui-checkbox", () => OfficeUiCheckbox);

// src/chart/format-pane-common.ts
var t = (key, fallback) => ({
  key: `chartFormat.${key}`,
  fallback
}), choice = (value, key, fallback, extra) => ({ value, label: t(key, fallback), ...extra }), pct = (value) => Math.round(value ?? 0);
function hexForInput(color, fallback = "#000000") {
  return color && /^#?[0-9a-f]{6}$/iu.test(color) ? `#${color.replace(/^#/u, "").toUpperCase()}` : fallback;
}
var fill = (text2, params) => text2.replace(/\{\{(\w+)\}\}/gu, (_, name) => String(params?.[name] ?? ""));
function translateChartFormatText(value, tr) {
  let nested = Object.entries(value.paramTexts ?? {}).map(
    ([name, caption2]) => [name, translateChartFormatText(caption2, tr)]
  ), params = value.params || nested.length > 0 ? { ...value.params, ...Object.fromEntries(nested) } : void 0, translated = tr(value.key, params, value.fallback);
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
], MATERIALS = [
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
], LIGHTING = [
  ["threePt", "Three Point"],
  ["balanced", "Balanced"],
  ["soft", "Soft"],
  ["harsh", "Harsh"],
  ["flood", "Flood"],
  ["contrasting", "Contrasting"],
  ["flat", "Flat"],
  ["twoPt", "Two Point"],
  ["brightRoom", "Bright Room"]
], bevelChoices = () => [
  { value: "none", label: t("marker.none", "None") },
  ...CHART_BEVEL_TYPES.map((type) => ({
    value: type,
    label: t(`bevel.${type}`, type)
  }))
], size = (id, key, fallback, value) => ({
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
  let fields = [
    {
      id: `threeD.bevel${which}`,
      kind: "select",
      label: which === "Top" ? t("bevelTop", "Top bevel") : t("bevelBottom", "Bottom bevel"),
      value: bevel?.type ?? "none",
      choices: bevelChoices()
    }
  ];
  return bevel && fields.push(
    size(`threeD.bevel${which}Width`, "width", "Width", bevel.width),
    size(`threeD.bevel${which}Height`, "height", "Height", bevel.height)
  ), fields;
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
}, DEFAULT_CHART_GLOW = { color: "#4472C4", transparency: 60, radius: 5 }, num = (id, key, fallback, value, max, unit, step = 1) => ({
  id,
  kind: "number",
  label: t(key, fallback),
  value: Math.round(value * 100) / 100,
  min: 0,
  max,
  step,
  unit
});
function shadowSection(prefix, shadow) {
  let section = {
    id: `${prefix}shadow`,
    title: t("section.shadow", "Shadow"),
    fields: [
      {
        id: `${prefix}shadow.enabled`,
        kind: "checkbox",
        label: t("shadow.enabled", "Outer shadow"),
        value: !!shadow
      }
    ]
  };
  return shadow && section.fields.push(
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
  ), section;
}
function glowSection(prefix, glow) {
  let section = {
    id: `${prefix}glow`,
    title: t("section.glow", "Glow"),
    fields: [
      {
        id: `${prefix}glow.enabled`,
        kind: "checkbox",
        label: t("glow.enabled", "Glow"),
        value: !!glow
      }
    ]
  };
  return glow && section.fields.push(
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
  ), section;
}
function effectsSections(view) {
  let effects = view.effects ?? {};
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

// src/chart/format-pane-trendlines.ts
var CHART_TRENDLINE_TYPES = [
  ["linear", "Linear"],
  ["exp", "Exponential"],
  ["log", "Logarithmic"],
  ["poly", "Polynomial"],
  ["power", "Power"],
  ["movingAvg", "Moving average"]
], typeChoices = () => CHART_TRENDLINE_TYPES.map(([value, label]) => choice(value, `trendline.${value}`, label)), chartFormatNumberField = (id, key, fallback, value, min, max) => ({ id, kind: "number", label: t(key, fallback), value, min, max, step: 1 });
function trendlineFields(prefix, trend) {
  let fields = [
    {
      id: `${prefix}type`,
      kind: "select",
      label: t("trendline.type", "Trendline"),
      value: trend?.trendlineType ?? "none",
      choices: [choice("none", "marker.none", "None"), ...typeChoices()]
    }
  ];
  if (!trend) return fields;
  let number2 = (key, fallback, value, min, max) => chartFormatNumberField(`${prefix}${key}`, `trendline.${key}`, fallback, value, min, max);
  return trend.trendlineType === "poly" && fields.push(number2("order", "Polynomial order", trend.order ?? 2, 2, 6)), trend.trendlineType === "movingAvg" && fields.push(number2("period", "Period", trend.period ?? 2, 2, 1e5)), fields.push(
    number2("forward", "Forecast forward", trend.forward ?? 0, 0, 1e5),
    number2("backward", "Forecast backward", trend.backward ?? 0, 0, 1e5)
  ), trend.trendlineType !== "movingAvg" && fields.push(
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
  ), fields;
}
function chartTrendlineSections(trends) {
  let sections = [
    {
      id: "trendlines",
      title: t("section.trendlines", "Trendlines"),
      fields: trendlineFields("trendline.", trends[0])
    }
  ];
  return trends.slice(1).forEach(
    (trend, i) => sections.push({
      id: `trendline-${i + 1}`,
      title: {
        key: "chartFormat.section.trendlineN",
        fallback: "Trendline {{n}}",
        params: { n: i + 2 }
      },
      fields: trendlineFields(`trendline.${i + 1}.`, trend)
    })
  ), trends.length > 0 && sections[sections.length - 1].fields.push({
    id: "trendline.add",
    kind: "select",
    label: t("trendline.add", "Add trendline"),
    value: "none",
    choices: [choice("none", "marker.none", "None"), ...typeChoices()]
  }), sections;
}
function chartTrendlineFieldIntent(trends, seriesIndex, field, value) {
  let text2 = String(value), isType = CHART_TRENDLINE_TYPES.some(([type]) => type === text2);
  if (field === "trendline.add")
    return isType ? {
      op: "trendline",
      seriesIndex,
      index: trends.length,
      edit: { type: text2 }
    } : null;
  let match = /^trendline\.(?:(\d+)\.)?(\w+)$/u.exec(field);
  if (!match) return null;
  let index = match[1] === void 0 ? 0 : Number(match[1]), key = match[2], wrap = (edit) => ({
    op: "trendline",
    seriesIndex,
    index,
    edit
  }), trend = trends[index];
  if (key === "type")
    return text2 === "none" ? trend ? wrap(null) : null : isType && (trend || index === trends.length) ? wrap({ type: text2 }) : null;
  if (!trend) return null;
  if (key === "equation") return wrap({ displayEquation: !!value });
  if (key === "rSquared") return wrap({ displayRSquared: !!value });
  let n = value === "" || typeof value == "boolean" ? NaN : Number(value);
  return !["order", "period", "forward", "backward"].includes(key) || !Number.isFinite(n) || n < 0 ? null : wrap({ [key]: n });
}

// src/chart/format-pane-analysis.ts
var ERRORS = [
  ["fixedVal", "Fixed value"],
  ["percentage", "Percentage"],
  ["stdDev", "Standard deviation"],
  ["stdErr", "Standard error"],
  ["cust", "Custom source"]
], sourceField = (side, error) => ({
  id: `errorBars.${side}Values`,
  kind: "text",
  label: t(
    `errorBars.${side}Values`,
    side === "plus" ? "Positive error value" : "Negative error value"
  ),
  value: chartErrorBarSourceText(error[side])
});
function errorBarSection(analysis) {
  let error = analysis.errorBars, fields = [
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
  error && !analysis.multipleErrorBars && (fields.push(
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
  ), error.valueType === "cust" ? (error.barType !== "minus" && fields.push(sourceField("plus", error)), error.barType !== "plus" && fields.push(sourceField("minus", error))) : error.valueType !== "stdErr" && fields.push(
    chartFormatNumberField("errorBars.value", "errorBars.value", "Error value", error.value ?? 1, 0, 1e5)
  ));
  let note = analysis.multipleErrorBars ? t(
    "analysis.multipleErrorBars",
    "Ambiguous error bars are preserved and cannot be edited here."
  ) : error?.valueType === "cust" ? analysis.resolveRange ? analysis.workbookRanges ? t(
    "errorBars.customHint",
    "Enter values such as 1, 2, 3 or a range such as Sheet1!$C$2:$C$4."
  ) : t(
    "errorBars.customCachedHint",
    "Enter values such as 1, 2, 3, or a range of cells this chart already plots."
  ) : t("errorBars.customValuesHint", "Enter values such as 1, 2, 3.") : void 0;
  return {
    id: "errorBars",
    title: t("section.errorBars", "Error bars"),
    fields,
    ...note ? { note } : {}
  };
}
function chartAnalysisSections(series) {
  let sections = [];
  series.marker && sections.push({
    id: "markers",
    title: t("section.markers", "Markers"),
    fields: [
      {
        id: "marker.symbol",
        kind: "select",
        label: t("marker.symbol", "Marker"),
        value: series.marker.symbol ?? "auto",
        choices: CHART_MARKER_SYMBOLS.map((symbol) => choice(symbol, `marker.${symbol}`, symbol))
      },
      chartFormatNumberField("marker.size", "marker.size", "Marker size", series.marker.size ?? 5, 2, 72)
    ]
  });
  let analysis = series.analysis;
  return analysis && (analysis.trendlines && sections.push(...chartTrendlineSections(analysis.trendlines)), sections.push(errorBarSection(analysis))), sections;
}
var ones = (count) => chartErrorBarSourceFromText("1", { pointCount: count });
function chartAnalysisFieldIntent(series, target, field, value) {
  if (!/^(marker|trendline|errorBars)\./u.test(field)) return;
  if (!series || target.kind !== "series") return null;
  let seriesIndex = target.seriesIndex, text2 = String(value), n = value === "" || typeof value == "boolean" ? NaN : Number(value);
  if (field.startsWith("marker."))
    return series.marker ? field === "marker.symbol" ? CHART_MARKER_SYMBOLS.some((symbol) => symbol === text2) ? { op: "marker", seriesIndex, edit: { symbol: text2 } } : null : field === "marker.size" && Number.isInteger(n) && n >= 2 && n <= 72 ? { op: "marker", seriesIndex, edit: { size: n } } : null : null;
  let analysis = series.analysis;
  if (!analysis) return null;
  if (field.startsWith("trendline."))
    return chartTrendlineFieldIntent(analysis.trendlines ?? [], seriesIndex, field, value);
  if (analysis.multipleErrorBars) return null;
  let wrap = (edit) => ({
    op: "errorBars",
    seriesIndex,
    direction: "y",
    edit
  }), error = analysis.errorBars, count = analysis.pointCount ?? 1;
  if (field === "errorBars.type")
    return text2 === "none" ? error ? wrap(null) : null : ERRORS.some(([type]) => type === text2) ? text2 === "cust" ? error?.valueType === "cust" ? null : wrap({ valueType: "cust", plus: ones(count), minus: ones(count) }) : wrap({ valueType: text2 }) : null;
  if (!error) return null;
  if (field === "errorBars.cap") return wrap({ noEndCap: !value });
  if (field === "errorBars.side") {
    if (!["both", "plus", "minus"].includes(text2)) return null;
    let edit = {
      barType: text2
    };
    return error.valueType === "cust" && (text2 !== "minus" && !error.plus && (edit.plus = ones(count)), text2 !== "plus" && !error.minus && (edit.minus = ones(count))), wrap(edit);
  }
  if (field === "errorBars.plusValues" || field === "errorBars.minusValues") {
    if (error.valueType !== "cust") return null;
    let source = chartErrorBarSourceFromText(text2, {
      pointCount: count,
      ...analysis.resolveRange ? { resolveRange: analysis.resolveRange } : {}
    });
    return source ? wrap(field === "errorBars.plusValues" ? { plus: source } : { minus: source }) : null;
  }
  return field === "errorBars.value" && Number.isFinite(n) && n >= 0 ? wrap({ value: n }) : null;
}

// src/chart/format-pane-advanced-intent.ts
var num2 = (value) => value === "" || typeof value == "boolean" || !Number.isFinite(Number(value)) ? null : Number(value);
function effectIntent(view, target, field, value) {
  let text2 = field.startsWith("text."), name = text2 ? field.slice(5) : field, match = /^(shadow|glow)\.(enabled|color|transparency|blur|distance|angle|radius)$/u.exec(
    name
  ), wrap = (edit) => text2 ? { op: "text", target, edit: { effect: edit } } : { op: "effect", target, edit };
  if (name === "softEdge.size" && !text2) {
    let n2 = num2(value);
    return n2 === null || n2 < 0 || n2 > 100 ? null : wrap(
      n2 === 0 ? { kind: "softEdge", remove: true } : { kind: "softEdge", radiusEmu: chartPointsToEmu(n2) }
    );
  }
  if (!match) return;
  let kind = match[1] === "shadow" ? "outerShadow" : "glow", property = match[2], effects = text2 ? view.text?.effects : view.effects, current = match[1] === "shadow" ? effects?.shadow : effects?.glow;
  if (property === "enabled")
    return wrap(
      value ? chartEffectEditsFromAppearance(
        kind === "outerShadow" ? { shadow: DEFAULT_CHART_SHADOW } : { glow: DEFAULT_CHART_GLOW }
      )[0] : { kind, remove: true }
    );
  if (property === "color") {
    let color = chartDrawingColorFromHex(String(value), current?.transparency ?? 0);
    return color ? wrap(kind === "outerShadow" ? { kind, color } : { kind: "glow", color }) : null;
  }
  let n = num2(value);
  return n === null || n < 0 ? null : property === "transparency" ? n <= 100 ? wrap({ kind, transparency: n }) : null : kind === "glow" ? property === "radius" && n <= 150 ? wrap({ kind, radiusEmu: chartPointsToEmu(n) }) : null : property === "angle" ? n <= 359 ? wrap({ kind, directionAngle: Math.round(n * 6e4) }) : null : property === "blur" ? n <= 100 ? wrap({ kind, blurRadiusEmu: chartPointsToEmu(n) }) : null : property === "distance" && n <= 200 ? wrap({ kind, distanceEmu: chartPointsToEmu(n) }) : null;
}
function threeDIntent(view, target, field, value) {
  let properties = view.threeD ?? {}, text2 = String(value), n = num2(value), bevel = /^threeD\.bevel(Top|Bottom)(Width|Height)?$/u.exec(field);
  if (bevel) {
    let key2 = bevel[1] === "Top" ? "bevelTop" : "bevelBottom", current2 = properties[key2] ?? { type: "circle", width: 6, height: 6 };
    return bevel[2] ? n === null || n < 0 || n > 1584 ? null : {
      op: "threeD",
      target,
      edit: chartThreeDFromAppearance({
        [key2]: { ...current2, [bevel[2] === "Width" ? "width" : "height"]: n }
      })
    } : {
      op: "threeD",
      target,
      edit: chartThreeDFromAppearance({
        [key2]: text2 === "none" ? null : { ...current2, type: text2 }
      })
    };
  }
  if (field === "threeD.material" || field === "threeD.lighting")
    return {
      op: "threeD",
      target,
      edit: chartThreeDFromAppearance({
        [field === "threeD.material" ? "material" : "lighting"]: text2
      })
    };
  let size2 = /^threeD\.(depth|contour)(Color|Size)$/u.exec(field);
  if (!size2) return null;
  let key = size2[1] === "depth" ? "depth" : "contour", current = properties[key] ?? { size: 0 };
  return size2[2] === "Color" ? chartDrawingColorFromHex(text2) ? {
    op: "threeD",
    target,
    edit: chartThreeDFromAppearance({ [key]: { ...current, color: text2 } })
  } : null : n === null || n < 0 || n > 1584 ? null : { op: "threeD", target, edit: chartThreeDFromAppearance({ [key]: { ...current, size: n } }) };
}
function textIntent(view, target, field, value) {
  let text2 = String(value), n = num2(value), properties = view.text ?? {}, wrap = (edit) => ({ op: "text", target, edit });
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
  let fill2 = field.startsWith("text.fill."), prefix = fill2 ? "text.fill." : "text.outline.", key = field.slice(prefix.length);
  if (!field.startsWith(prefix)) return null;
  let current = fill2 ? properties.fill : properties.outline;
  if (key === "kind" && text2 === "automatic") return wrap(fill2 ? { fill: null } : { line: null });
  if (key === "kind" && text2 === "none")
    return wrap(fill2 ? { fill: { kind: "none" } } : { line: { fill: { kind: "none" } } });
  if (key === "color" || key === "kind" && text2 === "solid") {
    let color = chartDrawingColorFromHex(
      key === "color" ? text2 : current?.color ?? "#000000",
      current?.transparency ?? 0
    );
    return color ? wrap(
      fill2 ? { fill: { kind: "solid", color } } : { line: { fill: { kind: "solid", color } } }
    ) : null;
  }
  if (fill2 && key === "kind" && text2 === "gradient") {
    let gradient = chartDrawingGradientFrom(
      properties.fill?.gradient ?? defaultPaneGradient(properties.fill?.color)
    );
    return gradient ? wrap({ fill: gradient }) : null;
  }
  if (fill2 && /^gradient(Type|Start|End|Angle)$/u.test(key)) {
    let gradient = gradientEdit(
      properties.fill?.gradient ?? defaultPaneGradient(properties.fill?.color),
      key.slice(8),
      value
    ), next = gradient && chartDrawingGradientFrom(gradient);
    return next ? wrap({ fill: next }) : null;
  }
  return !fill2 && key === "width" ? n === null || n < 0 || n > 1584 ? null : wrap({ line: { widthEmu: chartPointsToEmu(n) } }) : null;
}
function chartAdvancedFieldIntent(view, target, field, value) {
  try {
    if (field.startsWith("text.") && !view.support.text || field.startsWith("threeD.") && !view.support.threeD || /^(shadow|glow|softEdge)\./u.test(field) && view.support.effects === !1 || (field.startsWith("fill.pattern") || field === "fill.kind" && value === "pattern") && !view.support.pattern || /^line\.(compound|join|beginArrow|endArrow)$/u.test(field) && view.support.lineDetails === !1)
      return null;
    let analysis = chartAnalysisFieldIntent(view.series, target, field, value);
    if (analysis !== void 0) return analysis;
    let effect = effectIntent(view, target, field, value);
    if (effect !== void 0) return effect;
    if (field.startsWith("threeD.")) return threeDIntent(view, target, field, value);
    if (field.startsWith("text.")) return textIntent(view, target, field, value);
    if (field === "fill.kind" && value === "pattern") return { op: "pattern", target, edit: {} };
    if (field.startsWith("fill.pattern")) {
      let text2 = String(value);
      if (field === "fill.patternPreset")
        return /^[A-Za-z][A-Za-z0-9]*$/u.test(text2) ? { op: "pattern", target, edit: { preset: text2 } } : null;
      let color = chartDrawingColorFromHex(text2);
      return color ? field === "fill.patternForeground" ? { op: "pattern", target, edit: { foreground: color } } : field === "fill.patternBackground" ? { op: "pattern", target, edit: { background: color } } : null : null;
    }
    return field === "line.width" && value === "" ? { op: "lineOptions", target, edit: { widthEmu: null } } : field === "line.compound" ? ["sng", "dbl", "thickThin", "thinThick", "tri"].includes(String(value)) ? { op: "lineOptions", target, edit: { compound: String(value) } } : null : field === "line.join" ? ["round", "bevel", "miter"].includes(String(value)) ? { op: "lineOptions", target, edit: { join: { kind: String(value) } } } : null : field === "line.beginArrow" || field === "line.endArrow" ? ["none", "arrow", "triangle", "stealth", "diamond", "oval"].includes(String(value)) ? {
      op: "lineOptions",
      target,
      edit: field === "line.beginArrow" ? { headEnd: { type: String(value) } } : { tailEnd: { type: String(value) } }
    } : null : field === "series.axis" ? target.kind === "series" && view.support.secondaryAxis && ["primary", "secondary"].includes(String(value)) ? { op: "secondaryAxis", seriesIndex: target.seriesIndex, secondary: value === "secondary" } : null : void 0;
  } catch {
    return null;
  }
}

// src/chart/format-pane-fill-kinds.ts
function gradientFields(prefix, gradient) {
  let stops = gradient.stops, fields = [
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
  return gradient.type === "linear" && fields.push({
    id: `${prefix}.gradientAngle`,
    kind: "number",
    label: t("angle", "Angle"),
    value: Math.round(gradient.angle ?? 0),
    min: 0,
    max: 359,
    step: 1,
    unit: "\xB0"
  }), fields;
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
  let fields = [
    {
      id: "fill.picture",
      kind: "file",
      label: t("pictureSource", "Picture source"),
      accept: "image/png,image/jpeg,image/gif,image/bmp",
      button: t("insertPicture", "Insert..."),
      value: !!(picture?.src || picture?.relId)
    }
  ];
  return (picture?.src || picture?.relId) && fields.push(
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
      value: !!picture.tile
    }
  ), fields;
}
var number = (value) => {
  if (value === "" || typeof value == "boolean") return null;
  let n = typeof value == "number" ? value : Number(value);
  return Number.isFinite(n) ? n : null;
};
function drawingColorFromHex(hex, transparency4 = 0) {
  return chartDrawingColorFromHex(hex, transparency4);
}
function drawingGradientFrom(gradient) {
  return chartDrawingGradientFrom(gradient);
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
  let stops = current.stops.map((stop) => ({ ...stop }));
  switch (part) {
    case "Type":
      return value === "linear" || value === "radial" ? { ...current, type: value, stops } : null;
    case "Start":
    case "End": {
      let stop = part === "Start" ? stops[0] : stops[stops.length - 1];
      return !stop || !drawingColorFromHex(String(value)) ? null : (stop.color = String(value), { ...current, stops });
    }
    default: {
      let n = number(value);
      return n === null ? null : { ...current, stops, angle: (n % 360 + 360) % 360 };
    }
  }
}
function paintIntent(view, target, field, value) {
  let n = number(value), text2 = String(value), gradient = GRADIENT.exec(field);
  if (gradient) {
    let paint = gradient[1] === "fill" ? view.fill : view.line, next = gradientEdit(
      paint.gradient ?? defaultPaneGradient(paint.color),
      gradient[2],
      value
    ), fill2 = next && drawingGradientFrom(next);
    return fill2 ? gradient[1] === "fill" ? { op: "fill", target, fill: fill2 } : { op: "line", target, line: { fill: fill2 }, merge: true } : null;
  }
  switch (field) {
    case "fill.kind": {
      if (text2 === "none") return { op: "fill", target, fill: { kind: "none" } };
      if (text2 === "automatic") return { op: "fill", target, fill: void 0 };
      if (text2 === "solid") {
        let color = drawingColorFromHex(view.fill.color ?? "#4472C4", view.fill.transparency);
        return color && { op: "fill", target, fill: { kind: "solid", color } };
      }
      if (text2 === "gradient") {
        let fill2 = drawingGradientFrom(
          view.fill.gradient ?? defaultPaneGradient(view.fill.color)
        );
        return fill2 && { op: "fill", target, fill: fill2 };
      }
      return text2 === "picture" ? !view.support.picture || view.fill.kind === "picture" ? null : { op: "picture", target, edit: { src: DEFAULT_CHART_TEXTURE, tile: true } } : null;
    }
    case "fill.picture":
      return view.support.picture && text2.startsWith("data:image/") ? {
        op: "picture",
        target,
        edit: { src: text2, tile: !!view.fill.picture?.tile }
      } : null;
    case "fill.pictureTile":
      return view.support.picture && view.fill.kind === "picture" ? { op: "picture", target, edit: { tile: !!value } } : null;
    case "fill.pictureTransparency":
      return !view.support.picture || view.fill.kind !== "picture" || n === null || n < 0 || n > 100 ? null : { op: "picture", target, edit: { transparency: n } };
    case "fill.color": {
      let color = drawingColorFromHex(text2, view.fill.transparency);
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
        let color = drawingColorFromHex(view.line.color ?? "#000000", view.line.transparency);
        return color && { op: "line", target, line: { fill: { kind: "solid", color } }, merge: true };
      }
      if (text2 === "gradient") {
        let fill2 = drawingGradientFrom(
          view.line.gradient ?? defaultPaneGradient(view.line.color)
        );
        return fill2 && { op: "line", target, line: { fill: fill2 }, merge: true };
      }
      return null;
    }
    case "line.color": {
      let color = drawingColorFromHex(text2, view.line.transparency);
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
]), one = (key, value) => {
  let edit = {};
  return edit[key] = value, edit;
};
function axisEdit(field, value) {
  let n = number(value), text2 = String(value);
  switch (field) {
    case "axis.title":
      return { title: text2 };
    case "axis.numberFormatSourceLinked":
      return { numberFormatSourceLinked: !!value };
    case "axis.baseTimeUnit":
    case "axis.majorTimeUnit":
    case "axis.minorTimeUnit": {
      let key = field.slice(5);
      return text2 === "" ? { [key]: null } : ["days", "months", "years"].includes(text2) ? { [key]: text2 } : null;
    }
    case "axis.min":
    case "axis.max": {
      let key = field === "axis.min" ? "min" : "max";
      return value === "" ? one(key, null) : n === null ? null : one(key, n);
    }
    case "axis.majorUnit":
    case "axis.minorUnit": {
      let key = field === "axis.majorUnit" ? "majorUnit" : "minorUnit";
      return value === "" ? one(key, null) : n === null || n <= 0 ? null : one(key, n);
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
      return { reverse: !!value };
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
}, SPACING = {
  "series.gapWidth": ["gapWidth", 0, 500],
  "series.overlap": ["overlap", -100, 100],
  "series.firstSliceAngle": ["firstSliceAngle", 0, 360],
  "series.holeSize": ["holeSize", 10, 90]
};
function chartFormatFieldIntent(view, target, field, value) {
  let advanced = chartAdvancedFieldIntent(view, target, field, value);
  if (advanced !== void 0) return advanced;
  if (field.startsWith("fill.") || field.startsWith("line."))
    return paintIntent(view, target, field, value);
  if (field.startsWith("axis.")) {
    if (target.kind !== "axis") return null;
    let edit = axisEdit(field, value);
    return edit && { op: "axis", axisIndex: target.axisIndex, edit };
  }
  if (field === "legend.position")
    return ["t", "b", "l", "r", "tr"].includes(String(value)) ? { op: "legend", edit: { position: String(value) } } : null;
  if (field === "legend.noOverlap") return { op: "legend", edit: { overlay: !value } };
  if (field.startsWith("labels.") && target.kind === "dataLabels") {
    let seriesIndex = target.seriesIndex, scope = seriesIndex === void 0 ? {} : { seriesIndex }, key = LABEL_SWITCHES[field];
    if (key) {
      let edit = {};
      return edit[key] = !!value, { op: "dataLabels", ...scope, edit };
    }
    return field === "labels.position" && value !== "" ? { op: "dataLabels", ...scope, edit: { position: String(value) } } : null;
  }
  let spacing = SPACING[field];
  if (spacing && target.kind === "series") {
    let n = number(value), [key, min, max] = spacing;
    if (n === null || !Number.isInteger(n) || n < min || n > max) return null;
    let edit = {};
    return edit[key] = n, { op: "groupOptions", seriesIndex: target.seriesIndex, edit };
  }
  return null;
}
var text = (key, fallback, params) => params ? { ...t(key, fallback), params } : t(key, fallback);
function axisCaption(info) {
  if (!info) return text("target.axis", "Axis");
  if (info.kind === "ser") return text("target.depthAxis", "Depth (Series) Axis");
  let value = info.kind === "val", orientation = info.vertical ? "Vertical" : "Horizontal", id = info.secondary ? `secondary${orientation}` : orientation.toLowerCase(), english = `${info.secondary ? "Secondary " : ""}${orientation} (${value ? "Value" : "Category"}) Axis`;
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
      let major = target.kind === "majorGridlines";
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
    key: chartFormatTargetKey(target),
    target,
    label: chartFormatTargetLabel(target, describe)
  }));
}
var CHART_AREA_TARGET = {
  key: "chartArea",
  target: { kind: "chartArea" },
  label: text("target.chartArea", "Chart Area")
};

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
], COMPOUNDS = [
  ["sng", "Single"],
  ["dbl", "Double"],
  ["thickThin", "Thick Thin"],
  ["thinThick", "Thin Thick"],
  ["tri", "Triple"]
], CAPS = [
  ["flat", "Flat"],
  ["sq", "Square"],
  ["rnd", "Round"]
], JOINS = [
  ["round", "Round"],
  ["bevel", "Bevel"],
  ["miter", "Miter"]
], ARROWS = [
  ["none", "None"],
  ["arrow", "Open Arrow"],
  ["triangle", "Arrow"],
  ["stealth", "Stealth Arrow"],
  ["diamond", "Diamond Arrow"],
  ["oval", "Oval Arrow"]
], choices = (prefix, list) => list.map(([value, label]) => choice(value, `${prefix}.${value}`, label));
function fillSection(view, source) {
  if (!view.support.fill)
    return;
  if (source.slots?.fill)
    return { id: "fill", title: t("section.fill", "Fill"), fields: [], slot: source.slots.fill };
  let kind = view.fill.kind, presets = source.patternPresets ?? [], support = view.support, section = {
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
  return kind === "solid" ? section.fields.push(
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
  ) : kind === "gradient" && view.fill.gradient ? section.fields.push(...gradientFields("fill", view.fill.gradient)) : kind === "pattern" && view.fill.pattern ? section.fields.push(...patternFields(view.fill.pattern, presets)) : kind === "picture" && section.fields.push(...pictureFields(view.fill.picture)), section;
}
function lineSection(view, target) {
  let isLine = !view.support.fill, line = view.line, details = view.support.lineDetails !== false, section = {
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
  return line.kind === "none" || (line.kind === "solid" ? section.fields.push(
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
  ) : line.kind === "gradient" && line.gradient && section.fields.push(...gradientFields("line", line.gradient)), section.fields.push({
    id: "line.width",
    kind: "number",
    label: t("width", "Width"),
    value: line.width ?? "",
    min: 0,
    max: 1584,
    step: 0.25,
    unit: "pt",
    auto: true
  }), details && section.fields.push({
    id: "line.compound",
    kind: "select",
    label: t("compound", "Compound type"),
    value: line.compound ?? "sng",
    choices: choices("compound", COMPOUNDS)
  }), section.fields.push(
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
  ), !details) || (section.fields.push({
    id: "line.join",
    kind: "select",
    label: t("join", "Join type"),
    value: line.join ?? "round",
    choices: choices("join", JOINS)
  }), (isLine || target.kind === "axis") && section.fields.push(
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
  )), section;
}
function fillLineSections(view, target, source = {}) {
  let fill2 = fillSection(view, source), line = view.support.line === false ? [] : [lineSection(view, target)];
  return [...fill2 ? [fill2] : [], ...line];
}

// src/chart/format-pane-axis.ts
var auto = (id, key, fallback, value, extra = {}) => ({
  id,
  kind: "number",
  label: t(key, fallback),
  value: value ?? "",
  auto: true,
  ...extra
}), TICKS = [
  ["none", "None"],
  ["in", "Inside"],
  ["out", "Outside"],
  ["cross", "Cross"]
], tickChoices = () => TICKS.map(([value, label]) => choice(value, `tick.${value}`, label));
function axisOptions(axis) {
  let value = axis.kind === "val" || axis.kind === "date", fields = [];
  if (axis.title !== void 0 && fields.push({
    id: "axis.title",
    kind: "text",
    label: t("axis.title", "Axis title"),
    value: axis.title
  }), axis.timeUnitsEditable)
    for (let [key, fallback] of [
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
  value && fields.push(
    auto("axis.min", "minimum", "Minimum", axis.min),
    auto("axis.max", "maximum", "Maximum", axis.max),
    auto("axis.majorUnit", "majorUnit", "Major unit", axis.majorUnit, { min: 0 }),
    auto("axis.minorUnit", "minorUnit", "Minor unit", axis.minorUnit, { min: 0 })
  );
  let crosses = axis.crossesAt !== void 0 ? "value" : axis.crosses ?? "autoZero";
  return fields.push({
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
  }), crosses === "value" && fields.push({
    id: "axis.crossesAt",
    kind: "number",
    label: t("crossesAt", "Axis value"),
    value: axis.crossesAt ?? 0
  }), axis.kind === "val" && (fields.push(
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
      value: !!axis.logScale
    }
  ), axis.logScale && fields.push({
    id: "axis.logBase",
    kind: "number",
    label: t("logBase", "Base"),
    value: axis.logBase ?? 10,
    min: 2,
    max: 1e3,
    step: 1
  })), fields.push({
    id: "axis.reverseOrder",
    kind: "checkbox",
    label: value ? t("reverseValues", "Values in reverse order") : t("reverseCategories", "Categories in reverse order"),
    value: axis.reverse
  }), [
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
  let type = series.chartType, sliders = !!series.sliders, fields = [];
  series.secondaryAxis !== void 0 && fields.push({
    id: "series.axis",
    kind: "radio",
    label: t("plotSeriesOn", "Plot Series On"),
    value: series.secondaryAxis ? "secondary" : "primary",
    choices: [
      choice("primary", "axis.primary", "Primary Axis"),
      choice("secondary", "axis.secondary", "Secondary Axis")
    ]
  }), type === "bar" || type === "bar3D" ? (type === "bar" && fields.push(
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
  ), fields.push(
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
  )) : type === "pie" || type === "pie3D" || type === "doughnut" ? (fields.push(
    pctField(
      "series.firstSliceAngle",
      "firstSliceAngle",
      "Angle of first slice",
      series.firstSliceAngle ?? 0,
      0,
      360,
      "\xB0"
    )
  ), type === "doughnut" && fields.push(
    pctField(
      "series.holeSize",
      "holeSize",
      "Doughnut Hole Size",
      series.holeSize ?? 50,
      10,
      90
    )
  )) : type === "ofPie" && fields.push(
    pctField("series.gapWidth", "gapWidth", "Gap Width", series.gapWidth ?? 100, 0, 500)
  );
  let section = {
    id: "seriesOptions",
    title: t("section.seriesOptions", "Series Options"),
    fields
  };
  return fields.length === 0 && (section.note = t("noSeriesOptions", "This chart type has no series spacing options")), [section];
}
function legendOptions(legend) {
  let fields = [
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
  return legend.overlaySupported !== false && fields.push({
    id: "legend.noOverlap",
    kind: "checkbox",
    label: t("legendNoOverlap", "Show the legend without overlapping the chart"),
    value: legend.overlay === false
  }), [{ id: "legendOptions", title: t("section.legendOptions", "Legend Options"), fields }];
}
function labelPositions(type) {
  return type === "pie" || type === "pie3D" || type === "ofPie" ? [
    ["ctr", "center", "Center"],
    ["inEnd", "insideEnd", "Inside End"],
    ["outEnd", "outsideEnd", "Outside End"],
    ["bestFit", "bestFit", "Best Fit"]
  ] : type === "bar" ? [
    ["ctr", "center", "Center"],
    ["inEnd", "insideEnd", "Inside End"],
    ["inBase", "insideBase", "Inside Base"],
    ["outEnd", "outsideEnd", "Outside End"]
  ] : type === "line" || type === "scatter" || type === "bubble" ? [
    ["ctr", "center", "Center"],
    ["l", "left", "Left"],
    ["r", "right", "Right"],
    ["t", "above", "Above"],
    ["b", "below", "Below"]
  ] : [];
}
function labelOptions(labels) {
  let check = (id, key, fallback, value) => ({
    id,
    kind: "checkbox",
    label: t(key, fallback),
    value: !!value
  }), fields = [
    check("labels.showSeriesName", "labelSeriesName", "Series Name", labels.showSeriesName),
    check("labels.showCategory", "labelCategoryName", "Category Name", labels.showCategory),
    check("labels.showValue", "labelValue", "Value", labels.showValue)
  ], type = labels.chartType;
  (type === "pie" || type === "pie3D" || type === "doughnut" || type === "ofPie") && fields.push(check("labels.showPercent", "labelPercentage", "Percentage", labels.showPercent)), fields.push(check("labels.showLegendKey", "labelLegendKey", "Legend key", labels.showLegendKey));
  let accepted = labels.positions, positions = labelPositions(type).filter(
    ([value]) => accepted === void 0 || accepted.includes(value)
  );
  positions.length > 0 && fields.push({
    id: "labels.position",
    kind: "radio",
    label: t("labelPosition", "Label Position"),
    value: labels.position ?? "",
    choices: positions.map(
      ([value, key, fallback]) => choice(value, `dataLabelPos.${key}`, fallback)
    )
  });
  let note = labels.seriesScoped ? t("labelsOneSeries", "Label options apply to this series only") : t("labelsAllSeries", "Label options apply to every series");
  return [{ id: "labelOptions", title: t("section.labelOptions", "Label Options"), fields, note }];
}
function optionsSections(source, target) {
  switch (target.kind) {
    case "series": {
      let view = source.seriesOptions?.(target.seriesIndex);
      return view && [...seriesOptions(view), ...chartAnalysisSections(view)];
    }
    case "axis": {
      let view = source.axisOptions?.(target.axisIndex);
      return view && axisOptions(view);
    }
    case "legend": {
      let view = source.legendOptions?.();
      return view && legendOptions(view);
    }
    case "dataLabels": {
      let view = source.labelOptions?.(target.seriesIndex);
      return view && labelOptions(view);
    }
    default:
      return;
  }
}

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
  let fill2 = text2.fill ?? { kind: "automatic" }, fillSection2 = {
    id: "textFill",
    title: t("section.textFill", "Text Fill"),
    fields: [
      {
        id: "text.fill.kind",
        kind: "radio",
        label: t("section.textFill", "Text Fill"),
        value: fill2.kind,
        choices: [
          choice("none", "fill.none", "No fill"),
          choice("solid", "fill.solid", "Solid fill"),
          choice("gradient", "fill.gradient", "Gradient fill"),
          choice("automatic", "fill.automatic", "Automatic")
        ]
      }
    ]
  };
  fill2.kind === "solid" ? fillSection2.fields.push(
    {
      id: "text.fill.color",
      kind: "color",
      label: t("color", "Color"),
      value: hexForInput(fill2.color)
    },
    transparency("text.fill.transparency", fill2.transparency)
  ) : fill2.kind === "gradient" && fill2.gradient && fillSection2.fields.push(...gradientFields("text.fill", fill2.gradient));
  let outline = text2.outline ?? { kind: "automatic" }, outlineSection = {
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
  return outline.kind === "solid" && outlineSection.fields.push(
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
  ), [fillSection2, outlineSection];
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
  return tab === "textEffects" ? [shadowSection("text.", text2.effects?.shadow), glowSection("text.", text2.effects?.glow)] : tab === "textBox" ? [textBoxSection(text2)] : textFillSections(text2);
}

// src/chart/format-pane-model.ts
function resolveChartFormatSourceTarget(source, key) {
  return (key ? source?.targets.find((option) => option.key === key) : void 0) ?? (key ? source?.resolve?.(key) : void 0) ?? source?.targets[0] ?? CHART_AREA_TARGET;
}
var hasText = (view) => view.support.text && view.text !== void 0, hasEffects = (view) => view.support.effects !== false && view.effects !== void 0;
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
  let view = source.element(target);
  if (mode === "text" && hasText(view)) return chartTextTabs();
  let tabs = [{ id: "fillLine", label: t("tab.fillLine", "Fill & Line") }];
  return hasEffects(view) && tabs.push({ id: "effects", label: t("tab.effects", "Effects") }), optionsSections(source, target) && tabs.push({ id: "options", label: optionsLabel(target) }), tabs;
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
  let resolved = resolveChartFormatSourceTarget(source, targetKey), view = source.element(resolved.target), activeMode = mode === "text" && hasText(view) ? "text" : "chart", tabs = chartFormatSourceTabs(source, resolved.target, activeMode), activeTab = tabs.some((candidate) => candidate.id === tab) ? tab : tabs[0].id, flat = !!source.flat && activeMode === "chart", sections = flat ? tabs.flatMap((entry) => tabSections(source, resolved.target, view, entry.id)) : tabSections(source, resolved.target, view, activeTab);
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
var transparency2 = (alpha) => Math.round((1 - alpha) * 100), chartGroupFormatType = (group) => group.element.replace(/Chart$/u, "");
function chartSeriesOptionsView(space, entry, seriesIndex, advanced, workbookRanges) {
  let group = entry?.group;
  if (!entry || !group) return;
  let view = { chartType: chartGroupFormatType(group) };
  for (let key of ["overlap", "gapWidth", "firstSliceAngle", "holeSize"])
    group[key] !== void 0 && (view[key] = group[key]);
  if (advanced && chartSeriesSecondaryAxisSupported(space, seriesIndex) && (view.secondaryAxis = chartSeriesOnSecondaryAxis(space, seriesIndex)), advanced && chartSeriesMarkersSupported(space, seriesIndex) && (view.marker = { ...entry.series.marker }), advanced && chartSeriesAnalysisSupported(space, seriesIndex)) {
    let trends = entry.series.trendlines ?? [], errors = (entry.series.errorBars ?? []).filter(
      (error) => (error.direction ?? "y") === "y"
    ), values = entry.series.values ?? entry.series.yValues, cached = chartSpaceRangeNumbers(space);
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
function chartEffectsView(list, resolve) {
  let view = { shadow: null, glow: null, softEdge: 0 };
  for (let effect of list?.effects ?? [])
    if (effect.kind === "outerShadow") {
      let color = effect.color && resolve(effect.color);
      view.shadow = {
        color: color?.hex ?? "#000000",
        transparency: transparency2(color?.alpha ?? 1),
        blur: (effect.blurRadiusEmu ?? 0) / 12700,
        distance: (effect.distanceEmu ?? 0) / 12700,
        angle: (effect.directionAngle ?? 0) / 6e4
      };
    } else if (effect.kind === "glow") {
      let color = effect.color && resolve(effect.color);
      view.glow = {
        color: color?.hex ?? "#4472C4",
        transparency: transparency2(color?.alpha ?? 1),
        radius: (effect.radiusEmu ?? 0) / 12700
      };
    } else effect.kind === "softEdge" && (view.softEdge = (effect.radiusEmu ?? 0) / 12700);
  return view;
}
function chartThreeDView(space, target, resolve) {
  let properties = chartTargetThreeD(space, target), color = (value) => value ? resolve(value)?.hex : void 0, view = {};
  properties.bevelTop && (view.bevelTop = {
    type: properties.bevelTop.preset,
    width: properties.bevelTop.widthEmu / 12700,
    height: properties.bevelTop.heightEmu / 12700
  }), properties.bevelBottom && (view.bevelBottom = {
    type: properties.bevelBottom.preset,
    width: properties.bevelBottom.widthEmu / 12700,
    height: properties.bevelBottom.heightEmu / 12700
  });
  let depth = color(properties.depthColor), contour = color(properties.contourColor);
  return view.depth = { size: (properties.depthEmu ?? 0) / 12700, ...depth ? { color: depth } : {} }, view.contour = {
    size: (properties.contourWidthEmu ?? 0) / 12700,
    ...contour ? { color: contour } : {}
  }, properties.material !== void 0 && (view.material = properties.material), properties.lighting !== void 0 && (view.lighting = properties.lighting), view;
}
function chartAdvancedElementView(space, target, resolve, fillView2, lineView2, threeD) {
  let result = {
    effects: chartEffectsView(chartTargetEffects(space, target), resolve)
  };
  if (threeD && (result.threeD = chartThreeDView(space, target, resolve)), chartTargetHasText(target)) {
    let properties = chartTargetTextFormatting(space, target), fill2 = fillView2(properties.fill ?? void 0), line = lineView2(properties.line ?? void 0), text2 = {
      fill: {
        ...fill2,
        kind: fill2.kind === "picture" || fill2.kind === "pattern" ? "automatic" : fill2.kind
      },
      outline: { ...line, kind: line.kind === "gradient" ? "automatic" : line.kind },
      effects: chartEffectsView(properties.effects, resolve)
    };
    properties.rotation !== void 0 && (text2.rotation = properties.rotation), properties.direction !== void 0 && (text2.direction = properties.direction), properties.anchor !== void 0 && (text2.anchor = properties.anchor), result.text = text2;
  }
  return result;
}
var vertical = (axis, space) => {
  if (axis.position) return axis.position === "l" || axis.position === "r";
  let horizontalBars = space.plotArea.groups.some((group) => group.barDirection === "bar");
  return axis.kind === "val" ? !horizontalBars : horizontalBars;
}, seriesName = (series, index) => series?.tx?.text || series?.tx?.value || `Series ${index + 1}`;
function chartSpaceTargets(space) {
  let targets = [{ kind: "chartArea" }];
  return space.title && targets.push({ kind: "title" }), space.plotArea.axes.forEach((axis, axisIndex) => {
    axis.deleted || (targets.push({ kind: "axis", axisIndex }), axis.majorGridlines && targets.push({ kind: "majorGridlines", axisIndex }), axis.minorGridlines && targets.push({ kind: "minorGridlines", axisIndex }));
  }), space.legend && targets.push({ kind: "legend" }), targets.push({ kind: "plotArea" }), space.plotArea.groups.some((group) => group.dataLabels && !group.dataLabels.deleted) && targets.push({ kind: "dataLabels" }), chartSeriesEntries(space).forEach((_, seriesIndex) => {
    targets.push({ kind: "series", seriesIndex }, { kind: "dataLabels", seriesIndex });
  }), targets;
}
function chartSpaceDescribe(space) {
  let entries = chartSeriesEntries(space);
  return {
    axis: (axisIndex) => {
      let axis = space.plotArea.axes[axisIndex];
      if (!axis) return;
      let secondary = space.plotArea.axes.slice(0, axisIndex).some((other) => other.kind === axis.kind);
      return { kind: axis.kind, vertical: vertical(axis, space), secondary };
    },
    seriesName: (seriesIndex) => seriesName(entries[seriesIndex]?.series, seriesIndex)
  };
}
var chartSpaceTargetOptions = (space) => chartFormatTargetOptions(chartSpaceTargets(space), chartSpaceDescribe(space));

// src/chart/format-pane-space.ts
var transparency3 = (alpha) => Math.round((1 - alpha) * 100);
function fillView(fill2, resolve, sources) {
  switch (fill2?.kind) {
    case "none":
      return { kind: "none" };
    case "solid": {
      let color = resolve(fill2.color);
      return color ? { kind: "solid", color: color.hex, transparency: transparency3(color.alpha) } : { kind: "solid" };
    }
    case "gradient":
      return { kind: "gradient", gradient: resolveChartGradient(fill2, resolve) };
    case "pattern":
      return {
        kind: "pattern",
        pattern: {
          preset: fill2.preset,
          foreground: fill2.foreground ? resolve(fill2.foreground)?.hex ?? "#000000" : "#000000",
          background: fill2.background ? resolve(fill2.background)?.hex ?? "#FFFFFF" : "#FFFFFF"
        }
      };
    case "picture": {
      let alpha = fill2.effects?.find((effect) => effect.kind === "alphaModFix"), src = fill2.relId ? sources?.[fill2.relId] : void 0;
      return {
        kind: "picture",
        picture: {
          ...fill2.relId ? { relId: fill2.relId } : {},
          ...src ? { src } : {},
          tile: !!fill2.layout?.tile,
          transparency: alpha?.kind === "alphaModFix" ? Math.round((1 - alpha.amount) * 100) : 0
        }
      };
    }
    default:
      return { kind: "automatic" };
  }
}
function lineView(line, resolve) {
  let paint = fillView(line?.fill, resolve);
  return {
    kind: paint.kind === "pattern" || paint.kind === "picture" ? "automatic" : paint.kind,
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
  let view = {
    kind: axis.kind,
    reverse: axis.scaling.orientation === "maxMin",
    logScale: axis.scaling.logBase !== void 0,
    numberFormat: axis.numberFormat && !axis.numberFormat.sourceLinked ? axis.numberFormat.formatCode : ""
  }, copy = (key, value) => {
    value !== void 0 && (view[key] = value);
  };
  return copy("min", axis.scaling.min), copy("max", axis.scaling.max), copy("logBase", axis.scaling.logBase), copy("majorUnit", axis.majorUnit), copy("minorUnit", axis.minorUnit), copy("crosses", axis.crosses), copy("crossesAt", axis.crossesAt), copy("displayUnits", axis.displayUnits?.builtInUnit), copy("majorTickMark", axis.majorTickMark), copy("minorTickMark", axis.minorTickMark), copy("tickLabelPosition", axis.tickLabelPosition), advanced && (view.title = axis.title?.text ?? "", axis.numberFormat && (view.numberFormatSourceLinked = axis.numberFormat.sourceLinked ?? true), axis.kind === "date" && (view.timeUnitsEditable = true, copy("baseTimeUnit", axis.baseTimeUnit), copy("majorTimeUnit", axis.majorTimeUnit), copy("minorTimeUnit", axis.minorTimeUnit))), view;
}
function chartSpaceFormatSource(space, options = {}) {
  let resolve = (color) => {
    let resolved = resolveDrawingColor(color, options.theme);
    return resolved && { hex: resolved.hex, alpha: resolved.alpha };
  }, entries = chartSeriesEntries(space), advanced = options.advanced !== false, seriesOptions2 = (seriesIndex) => chartSeriesOptionsView(
    space,
    entries[seriesIndex],
    seriesIndex,
    advanced,
    options.resolveRange
  ), element = (target) => {
    let lineTarget = target.kind === "axis" || target.kind === "majorGridlines" || target.kind === "minorGridlines" || target.kind === "series" && entries[target.seriesIndex] !== void 0 && chartGroupPaintsLine(entries[target.seriesIndex].group), shape;
    try {
      shape = chartTargetShape(space, target);
    } catch {
      shape = void 0;
    }
    return {
      ...target.kind === "series" && seriesOptions2(target.seriesIndex) ? { series: seriesOptions2(target.seriesIndex) } : {},
      ...advanced ? chartAdvancedElementView(
        space,
        target,
        resolve,
        (fill2) => fillView(fill2, resolve, space.pictureSources),
        (line) => lineView(line, resolve),
        !lineTarget
      ) : {},
      support: {
        fill: !lineTarget,
        gradient: true,
        pattern: advanced && !lineTarget,
        picture: advanced && !lineTarget && options.pictures === true,
        threeD: advanced && !lineTarget,
        text: advanced && chartTargetHasText(target),
        lineDetails: advanced,
        effects: advanced,
        secondaryAxis: target.kind === "series" && advanced && chartSeriesSecondaryAxisSupported(space, target.seriesIndex)
      },
      fill: fillView(shape?.fill, resolve, space.pictureSources),
      line: lineView(shape?.line, resolve)
    };
  }, labels = (seriesIndex) => {
    let entry = seriesIndex === void 0 ? void 0 : entries[seriesIndex];
    if (seriesIndex !== void 0 && !entry) return;
    let group = entry?.group ?? space.plotArea.groups[0], chart = group?.dataLabels, own = entry?.series.dataLabels, pick = (key) => own?.[key] ?? chart?.[key], view = { seriesScoped: entry !== void 0 }, set = (key, value) => {
      value !== void 0 && (view[key] = value);
    };
    set("chartType", group && chartGroupFormatType(group)), set("showSeriesName", pick("showSeriesName")), set("showCategory", pick("showCategoryName")), set("showValue", pick("showValue")), set("showPercent", pick("showPercent")), set("showLegendKey", pick("showLegendKey")), set("position", pick("position"));
    let edited = entry ? [entry.group] : space.plotArea.groups.filter((item) => item.kind !== "surface");
    return edited.length > 0 && (view.positions = edited.map((item) => chartLabelPositions(item.element, item.grouping)).reduce((all, own2) => all.filter((value) => own2.includes(value)))), view;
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
      let axis = space.plotArea.axes[axisIndex];
      return axis && axisView(axis, advanced);
    },
    legendOptions: () => space.legend && {
      ...space.legend.position === void 0 ? {} : { position: space.legend.position },
      overlay: space.legend.overlay ?? false
    },
    labelOptions: labels
  };
}

// src/chart/format-pane-strings-static.ts
var chartFormatStrings = (locale) => CHART_FORMAT_STRINGS[locale];
var requestChartFormatStrings = (_locale, _ready) => {
};

// src/chart/format-pane-translate.ts
var chartFormatLocale = (value) => normalizeLocale(value, CHART_FORMAT_LOCALES, "en");
function chartFormatTranslator(locale, override) {
  let shown = chartFormatLocale(locale);
  return (key, params, fallback) => {
    let own = override?.(key, params, fallback);
    return own && own !== key ? own : chartFormatStrings(shown)[key] ?? chartFormatEn[key] ?? key;
  };
}

// raw-css:src/form/range-control.css?raw
var range_control_default = `.office-range-control {
	accent-color: var(--office-accent);
}
.office-range-control:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
.office-range-control:disabled {
	opacity: 0.5;
	cursor: not-allowed;
}
`;

// raw-css:src/chart/format-pane.css?raw
var format_pane_default = `:host {
	display: block;
	box-sizing: border-box;
	min-width: 0;
	min-height: 0;
	color: var(--office-foreground);
	background: var(--office-background);
	font-family: var(--office-font);
	font-size: var(--office-font-size-sm);
	line-height: var(--office-line-height);
}
:host([hidden]) {
	display: none;
}
* {
	box-sizing: border-box;
}
.panel {
	display: flex;
	flex-direction: column;
	height: 100%;
	min-height: 0;
}
header {
	display: flex;
	flex: none;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2);
	padding: var(--office-space-2-5) var(--office-space-2-5) var(--office-space-1-5);
}
h3 {
	margin: 0;
	font-size: var(--office-font-size-md);
	font-weight: var(--office-font-weight-bold);
}
.options-row {
	display: flex;
	flex: none;
	align-items: end;
	gap: var(--office-space-1-5);
	padding: 0 var(--office-space-2-5) var(--office-space-1-5);
}
.picker {
	flex: 1;
	min-width: 0;
}
.picker > span,
.caption {
	display: block;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.picker > span {
	margin-bottom: var(--office-space-1);
}
.tabs {
	display: flex;
	flex: none;
	gap: var(--office-space-px);
	padding: 0 var(--office-space-2-5);
	overflow-x: auto;
	border-bottom: var(--office-border-width) solid var(--office-border);
}
.tabs button {
	padding: var(--office-space-1-5) var(--office-space-2);
	border: 0;
	border-bottom: var(--office-border-width-thick) solid transparent;
	border-radius: 0;
	background: transparent;
	white-space: nowrap;
}
.tabs button[aria-selected='true'] {
	border-bottom-color: var(--office-accent);
	font-weight: var(--office-font-weight-bold);
}
.content {
	display: grid;
	flex: 1;
	align-content: start;
	gap: var(--office-space-1);
	min-height: 0;
	padding: var(--office-space-1-5) var(--office-space-2-5) var(--office-space-3);
	overflow-y: auto;
}
section {
	padding-bottom: var(--office-space-1-5);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
.section-toggle {
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
	width: 100%;
	padding: var(--office-space-1-5) 0;
	border: 0;
	background: transparent;
	font-weight: var(--office-font-weight-bold);
	text-align: left;
}
.section-toggle::before {
	content: '';
	width: 0;
	height: 0;
	border-top: var(--office-space-1) solid transparent;
	border-bottom: var(--office-space-1) solid transparent;
	border-left: var(--office-space-1-5) solid currentColor;
	transition: transform 0.12s;
}
.section-toggle[aria-expanded='true']::before {
	transform: rotate(90deg);
}
.fields {
	display: grid;
	gap: var(--office-space-1-5);
	padding: var(--office-space-px) 0 var(--office-space-1) var(--office-space-3);
}
.fields[hidden] {
	display: none;
}
.radio-group {
	display: grid;
	gap: var(--office-space-1);
	margin: 0;
	padding: 0;
	border: 0;
}
.radio-group legend {
	position: absolute;
	width: var(--office-space-px);
	height: var(--office-space-px);
	overflow: hidden;
	clip: rect(0 0 0 0);
}
.choice,
.field-checkbox {
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
}
.choice .caption,
.field-checkbox .caption {
	color: inherit;
	font-size: var(--office-font-size-sm);
}
.field {
	display: grid;
	grid-template-columns: 1fr minmax(0, calc(var(--office-space-6) * 4 + var(--office-space-4))) auto;
	align-items: center;
	gap: var(--office-space-1-5);
}
.field-checkbox {
	display: flex;
}
.unit {
	min-width: var(--office-space-3-5);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.slider {
	display: grid;
	padding-right: var(--office-space-5);
}
.slider input {
	width: 100%;
}
select,
input[type='number'],
input[type='text'] {
	display: block;
	width: 100%;
	min-height: var(--office-input-height);
	padding: var(--office-space-1) var(--office-space-1-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-surface);
	color: inherit;
	font: inherit;
}
input[type='color'] {
	justify-self: start;
	width: calc(var(--office-space-5) * 2 + var(--office-space-1));
	height: var(--office-input-height);
	padding: 0;
	border: var(--office-border-width) solid var(--office-border);
	background: transparent;
}
button {
	padding: var(--office-space-1) var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-surface);
	color: inherit;
	font: inherit;
	cursor: pointer;
}
button:hover:not(:disabled) {
	background: var(--office-selected);
}
button:disabled,
input:disabled,
select:disabled {
	opacity: 0.5;
	cursor: default;
}
.text-options[aria-pressed='true'] {
	border-color: var(--office-accent);
	background: var(--office-selected);
}
.file-button {
	justify-self: start;
}
.close {
	min-width: var(--office-target-size);
	min-height: var(--office-target-size);
	border: 0;
	background: transparent;
	font-size: var(--office-font-size-xl);
	line-height: 1;
}
.note {
	margin: var(--office-space-px) 0 0;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
button:focus-visible,
input:focus-visible,
select:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (pointer: coarse), (max-width: 767px) {
	select,
	input[type='number'],
	input[type='text'],
	.close,
	.tabs button {
		min-height: var(--office-target-size-touch);
	}
	.choice,
	.field-checkbox {
		min-height: var(--office-control-height-lg);
	}
}
@media (forced-colors: active) {
	section,
	button,
	input,
	select {
		border-color: CanvasText;
	}
	.tabs button[aria-selected='true'] {
		border-bottom-color: Highlight;
	}
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.text-options[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;
function rangeControl(options) {
  return html`<input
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
    options.disabled || options.onInput(event.target.valueAsNumber);
  }}
		@change=${() => {
    options.disabled || options.onChange();
  }}
	/>`;
}

// src/chart/format-pane-fields.ts
var caption = (text2) => html`<span class="caption">${text2}</span>`;
function readValue(field, input) {
  return field.kind === "checkbox" ? !!input.checked : field.kind === "number" ? input.value.trim() === "" ? "" : Number(input.value) : input.value;
}
function radioGroup(field, ctx) {
  let tag = unsafeStatic(ctx.tags.radio);
  return html`<fieldset class="radio-group" data-chart-format-field=${field.id}
		><legend>${ctx.tr(field.label)}</legend>${field.choices.map(
    (choice2) => html`<label class="choice" title=${choice2.hint ? ctx.tr(choice2.hint) : nothing}
					>${html$1`<${tag}
					name=${`cfp-${field.id}`}
					.value=${choice2.value}
					data-chart-format-choice=${choice2.value}
					.checked=${live(choice2.value === field.value)}
					?disabled=${ctx.locked || !!choice2.disabled || !!field.disabled}
					@change=${(event) => {
      event.currentTarget.checked && ctx.change(field.id, choice2.value);
    }}
				></${tag}>`}${caption(ctx.tr(choice2.label))}</label
				>`
  )}</fieldset
	>`;
}
function fileField(field, ctx) {
  let pick = (event) => {
    let input = event.currentTarget, file = input.files?.[0];
    if (!file) return;
    let reader = new FileReader();
    reader.addEventListener("load", () => {
      typeof reader.result == "string" && ctx.change(field.id, reader.result);
    }), reader.readAsDataURL(file), input.value = "";
  };
  return html`<div
		class="field field-file"
		data-chart-format-field=${field.id}
		data-chart-format-file-set=${String(field.value)}
		>${caption(ctx.tr(field.label))}<button
			type="button"
			class="file-button"
			?disabled=${ctx.locked || !!field.disabled}
			@click=${(event) => event.currentTarget.nextElementSibling?.click()}
			>${ctx.tr(field.button)}</button
		><input type="file" accept=${field.accept} hidden @change=${pick}
	/></div>`;
}
function control(field, ctx, label) {
  let disabled = ctx.locked || !!field.disabled, commit = (event) => ctx.change(field.id, readValue(field, event.currentTarget));
  if (field.kind === "select") {
    let tag = unsafeStatic(ctx.tags.select);
    return html$1`<${tag}
			aria-label=${label}
			data-value=${field.value}
			?disabled=${disabled}
			@change=${commit}
		>${field.choices.map(
      (choice2) => html`<option
					value=${choice2.value}
					.selected=${live(choice2.value === field.value)}
					?disabled=${!!choice2.disabled}
					>${ctx.tr(choice2.label)}</option
				>`
    )}</${tag}>`;
  }
  if (field.kind === "checkbox") {
    let tag = unsafeStatic(ctx.tags.checkbox);
    return html$1`<${tag}
			aria-label=${label}
			.checked=${live(field.value)}
			?disabled=${disabled}
			@change=${commit}
		></${tag}>`;
  }
  let number2 = field.kind === "number" ? field : void 0;
  return html`<input
		type=${field.kind === "color" ? "color" : number2 ? "number" : "text"}
		aria-label=${label}
		data-value=${String(field.value)}
		min=${number2?.min ?? nothing}
		max=${number2?.max ?? nothing}
		step=${number2 ? number2.step ?? "any" : nothing}
		placeholder=${number2?.auto ? ctx.autoLabel : nothing}
		inputmode=${number2 ? "decimal" : nothing}
		?disabled=${disabled}
		@change=${commit}
	/>`;
}
function slider(field, ctx, label) {
  let value = field.value === "" ? field.min ?? 0 : field.value, last = value;
  return html`<div class="slider" data-chart-format-slider=${field.id}
		>${rangeControl({
    label,
    value,
    valueText: `${value}${field.unit ?? ""}`,
    min: field.min ?? 0,
    max: field.max ?? 100,
    ...field.step === void 0 ? {} : { step: field.step },
    disabled: ctx.locked || !!field.disabled,
    onInput: (next) => {
      last = next, ctx.preview(field.id, next, `${next}${field.unit ?? ""}`);
    },
    onChange: () => ctx.change(field.id, last)
  })}</div
	>`;
}
function fieldTemplate(field, ctx) {
  if (field.kind === "radio") return radioGroup(field, ctx);
  if (field.kind === "file") return fileField(field, ctx);
  let label = ctx.tr(field.label), title = field.hint ? ctx.tr(field.hint) : nothing;
  if (field.kind === "checkbox")
    return html`<label
			class="field field-checkbox"
			data-chart-format-field=${field.id}
			title=${title}
			>${control(field, ctx, label)}${caption(label)}</label
		>`;
  let unit = field.kind === "number" && field.unit ? html`<span class="unit">${field.unit}</span>` : nothing;
  return html`<label
			class="field field-${field.kind}"
			data-chart-format-field=${field.id}
			title=${title}
			>${caption(label)}${control(field, ctx, label)}${unit}</label
		>${field.kind === "number" && field.slider ? slider(field, ctx, label) : nothing}`;
}

// src/chart/format-pane.ts
var echo = (key) => key, OfficeUiChartFormatPane = class extends OfficeElement {
  static editEvent = "office-chart-format-edit";
  static targetEvent = "office-chart-format-target";
  static closeEvent = "office-chart-format-close";
  static controlTags = {
    select: "select",
    radio: "office-ui-radio",
    checkbox: "office-ui-checkbox"
  };
  static styles = controlStyles(range_control_default, format_pane_default);
  static properties = { disabled: flag };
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
    super(), this.disabled = false;
  }
  connectedCallback() {
    let self = this;
    for (let name of this.constructor.replayed) {
      if (!Object.prototype.hasOwnProperty.call(this, name)) continue;
      let value = self[name];
      delete self[name], self[name] = value;
    }
    super.connectedCallback();
  }
  /** What the pane reads; replaces `chartSpace`. */
  get source() {
    return this.sourceValue;
  }
  set source(value) {
    this.sourceValue = value, this.spaceValue = void 0, this.requestUpdate("source");
  }
  /** A chart part model, read through `chartSpaceFormatSource` with `theme`. */
  get chartSpace() {
    return this.spaceValue;
  }
  set chartSpace(value) {
    this.spaceValue = value, this.sourceValue = value && chartSpaceFormatSource(value, this.themeOptions()), this.requestUpdate("chartSpace");
  }
  /**
   * Offer Picture or texture fill for a `chartSpace`: set by a host that keeps the chart's
   * `pictureSources` and stores pending pictures when it saves (`embedChartSpacePictures`).
   */
  get pictures() {
    return this.picturesValue;
  }
  set pictures(value) {
    this.picturesValue = !!value, this.spaceValue && (this.chartSpace = this.spaceValue);
  }
  /** Resolves scheme colours of a `chartSpace`. */
  get theme() {
    return this.themeValue;
  }
  set theme(value) {
    this.themeValue = value, this.spaceValue && (this.chartSpace = this.spaceValue);
  }
  /** The element the pane formats (`chartArea`, `series:0`, `axis:1`, ...). */
  get target() {
    return this.targetValue;
  }
  set target(value) {
    this.targetValue = value || "chartArea", this.requestUpdate("target");
  }
  /** Translates captions: `(key, params, fallback)`, returning the key when it has none. */
  get translateLabel() {
    return this.translator;
  }
  set translateLabel(value) {
    this.translator = value ?? echo, this.captions = chartFormatTranslator(this.localeValue, this.translator), this.requestUpdate("translateLabel");
  }
  /**
   * The display locale of the pane's own captions (`en`, `fr`, `de`, `es`, `zh-CN`; any BCP 47
   * tag maps onto them). `translateLabel` still wins where it knows a key.
   */
  get locale() {
    return this.localeValue;
  }
  set locale(value) {
    this.localeValue = value || "en", this.captions = chartFormatTranslator(this.localeValue, this.translator), requestChartFormatStrings(chartFormatLocale(this.localeValue)), this.requestUpdate("locale");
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
    let source = this.sourceValue;
    return source && buildChartFormatModel(source, this.targetValue, this.paneTab, this.paneMode);
  }
  /** A committed field: its edit (with the neutral intent) goes to {@link commit}. */
  edit(field, value) {
    let source = this.sourceValue, model = this.model();
    if (this.disabled || !source || !model) {
      this.refreshValues();
      return;
    }
    let view = source.element(model.target);
    this.commit({
      target: model.targetKey,
      field,
      value,
      intent: chartFormatFieldIntent(view, model.target, field, value)
    }), this.refreshValues();
  }
  /**
   * Fires the edit event. A product subclass that applies edits itself overrides this (PowerPoint
   * maps the edit onto its own chart model); either way the pane repaints afterwards.
   */
  commit(edit) {
    emit(this, this.statics().editEvent, edit);
  }
  /** Repaints every value from the model, even the box being typed in (a refused value). */
  refreshValues() {
    this.forceSync = true, this.requestUpdate();
  }
  pickTarget(target) {
    this.targetValue = target, this.requestUpdate("target"), emit(this, this.statics().targetEvent, { target });
  }
  requestClose() {
    emit(this, this.statics().closeEvent, void 0);
  }
  toggleText() {
    this.paneMode = this.paneMode === "text" ? "chart" : "text", this.paneTab = this.paneMode === "text" ? "textFill" : "fillLine", this.requestUpdate();
  }
  onKey = (event) => {
    event.stopPropagation(), event.key === "Escape" && !event.defaultPrevented && (event.preventDefault(), this.requestClose());
  };
  preview = (id, value, text2) => {
    let field = CSS.escape(id), box = this.renderRoot.querySelector(
      `[data-chart-format-field="${field}"] input`
    );
    box && (box.value = String(value)), this.renderRoot.querySelector(`[data-chart-format-slider="${field}"] input`)?.setAttribute("aria-valuetext", text2);
  };
  section(section, ctx) {
    let open = !this.collapsed.has(section.id), toggle = () => {
      open ? this.collapsed.add(section.id) : this.collapsed.delete(section.id), this.requestUpdate();
    }, body = section.slot ? html`<slot name=${section.slot}></slot>` : html`${repeat(
      section.fields,
      (field) => field.id,
      (field) => fieldTemplate(field, ctx)
    )}${section.note ? html`<p class="note">${this.tr(section.note)}</p>` : nothing}`;
    return html`<section data-chart-format-section=${section.id}
			><button type="button" class="section-toggle" aria-expanded=${String(open)} @click=${toggle}
				>${this.tr(section.title)}</button
			><div class="fields" ?hidden=${!open}>${body}</div></section
		>`;
  }
  render() {
    let model = this.model(), closeLabel = this.label("close", "Close"), header = html`<header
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
    if (!model)
      return this.hostLabel = "", html`<div class="panel">${header}</div>`;
    this.paneTab = model.activeTab, this.paneMode = model.mode;
    let title = this.tr(model.title);
    this.hostLabel = title;
    let tags = this.statics().controlTags, picker = this.tr(model.picker), select = unsafeStatic(tags.select), ctx = {
      tags,
      tr: this.tr,
      change: (id, value) => this.edit(id, value),
      preview: this.preview,
      locked: this.disabled,
      autoLabel: this.label("automatic", "Auto")
    }, textToggle = this.sourceValue?.textOptions === false ? nothing : html`<button
						type="button"
						class="text-options"
						data-chart-format-text-options
						aria-pressed=${String(model.mode === "text")}
						title=${model.textOptions ? this.label("textOptionsHint", "Fill, outline, effects and text box of the text") : this.label("textOptionsNone", "This element has no text")}
						?disabled=${this.disabled || !model.textOptions}
						@click=${() => this.toggleText()}
						>${this.label("textOptions", "Text Options")}</button
					>`, tabs = model.tabs.length ? html`<div class="tabs" role="tablist" aria-label=${this.label("tabs", "Format categories")}
					>${model.tabs.map(
      (tab) => html`<button
								type="button"
								role="tab"
								data-chart-format-tab=${tab.id}
								aria-selected=${String(tab.id === model.activeTab)}
								tabindex=${tab.id === model.activeTab ? 0 : -1}
								@click=${() => {
        this.paneTab = tab.id, this.requestUpdate();
      }}
								>${this.tr(tab.label)}</button
							>`
    )}</div
				>` : nothing;
    return html`<div
			class="panel"
			data-chart-format-pane
			data-chart-format-mode=${model.mode}
			data-chart-format-target-key=${model.targetKey}
			@keydown=${this.onKey}
			>${header}<div class="options-row"
				><label class="picker"
					><span>${picker}</span>${html$1`<${select}
						data-chart-format-target
						aria-label=${picker}
						data-value=${model.targetKey}
						?disabled=${this.disabled}
						@change=${(event) => this.pickTarget(event.currentTarget.value)}
					>${model.targets.map(
      (option) => html`<option value=${option.key} .selected=${live(option.key === model.targetKey)}
								>${this.tr(option.label)}</option
							>`
    )}</${select}>`}</label
				>${textToggle}</div
			>${tabs}<div class="content" role="tabpanel"
				>${repeat(
      model.sections,
      (section) => section.id,
      (section) => this.section(section, ctx)
    )}</div
			></div
		>`;
  }
  updated(changed) {
    super.updated(changed), this.setAttribute("role", "complementary"), this.hostLabel ? this.setAttribute("aria-label", this.hostLabel) : this.removeAttribute("aria-label");
    let force = this.forceSync;
    this.forceSync = false;
    for (let node of this.renderRoot.querySelectorAll(
      "[data-value]"
    )) {
      let value = node.dataset.value ?? "", typing = node.matches(":focus, :focus-within") && node.value !== (this.synced.get(node) ?? value);
      node.value !== value && (force || !typing) && (node.value = value), this.synced.set(node, value);
    }
  }
}, defineChartFormatPane = definer(
  "office-ui-chart-format-pane",
  () => OfficeUiChartFormatPane,
  [defineRadio, defineCheckbox]
);

export { DEFAULT_CHART_TEXTURE, OfficeUiChartFormatPane, buildChartFormatModel, chartFormatFieldIntent, chartFormatLocale, chartFormatPaneTitle, chartFormatSourceTabs, chartFormatTargetLabel, chartFormatTargetOptions, chartFormatTranslator, chartSpaceFormatSource, chartSpaceTargetOptions, defaultPaneGradient, defineChartFormatPane, defineCheckbox, defineRadio, drawingColorFromHex, drawingGradientFrom, hexForInput, rangeControl, range_control_default, resolveChartFormatSourceTarget, translateChartFormatText };
