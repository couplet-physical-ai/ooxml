'use strict';

var chunkTQCABOK2_cjs = require('./chunk-TQCABOK2.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
var chunkLPX27W27_cjs = require('./chunk-LPX27W27.cjs');
var chunkKCPJIUXR_cjs = require('./chunk-KCPJIUXR.cjs');

// src/pptx/dom/dom.ts
function toCssPropertyName(key) {
  return key.replace(/[A-Z]/gu, (c) => `-${c.toLowerCase()}`);
}
function applyStyleMap(el, style) {
  for (const [key, value] of Object.entries(style)) {
    if (value === void 0 || value === null) {
      continue;
    }
    const property = key.startsWith("--") || key.includes("-") ? key : toCssPropertyName(key);
    el.style.setProperty(property, String(value));
  }
}
function createEl(doc, tag, className, style) {
  const el = doc.createElement(tag);
  if (className) {
    el.className = className;
  }
  if (style) {
    applyStyleMap(el, style);
  }
  return el;
}
var SVG_NS = "http://www.w3.org/2000/svg";
function createSvgEl(doc, tag, attrs) {
  const el = doc.createElementNS(SVG_NS, tag);
  if (attrs) {
    setSvgAttrs(el, attrs);
  }
  return el;
}
function setSvgAttrs(el, attrs) {
  for (const [name, value] of Object.entries(attrs)) {
    if (value !== void 0) {
      el.setAttribute(name, String(value));
    }
  }
}
function composeTransforms(first, second) {
  const a = first === void 0 ? "" : String(first);
  const b = second === void 0 ? "" : String(second);
  if (a && b) {
    return `${a} ${b}`;
  }
  return a || b || void 0;
}

// src/pptx/dom/elements/three-view-reuse.ts
var pool = null;
function collectThreeViews(root) {
  const views = /* @__PURE__ */ new Map();
  for (const view of root.querySelectorAll(chunkKCPJIUXR_cjs.THREE_VIEW_TAG)) {
    if (view.spec && !views.has(view.spec)) {
      views.set(view.spec, view);
    }
  }
  return views;
}
function withReusableThreeViews(views, render) {
  const previous = pool;
  pool = views;
  try {
    return render();
  } finally {
    pool = previous;
  }
}
function takeReusableThreeView(spec) {
  const view = pool?.get(spec) ?? null;
  if (view) {
    pool?.delete(spec);
  }
  return view;
}

// src/pptx/dom/elements/three-view.ts
function rendering3DFlagsOf(context) {
  return {
    smartArt3D: context.smartArt3D,
    surfaceChart3D: context.surfaceChart3D,
    barChart3D: context.barChart3D,
    lineChart3D: context.lineChart3D,
    areaChart3D: context.areaChart3D,
    pieChart3D: context.pieChart3D
  };
}
function mountThreeViewInto(doc, wrapper, options) {
  chunkKCPJIUXR_cjs.defineThreeViewElement(doc.defaultView?.customElements);
  const view = takeReusableThreeView(options.spec) ?? doc.createElement(chunkKCPJIUXR_cjs.THREE_VIEW_TAG);
  view.replaceChildren(...Array.from(wrapper.childNodes));
  view.spec = options.spec;
  view.interactive = options.interactive;
  view.selectedPart = options.selectedPart ?? null;
  view.textStyle = options.textStyle;
  wrapper.appendChild(view);
  return view;
}
function isChart3DEditable(element, context) {
  return element.type === "chart" && Boolean(context.interactive) && Boolean(context.onChartPointChange) && Boolean(context.selectedElementIds?.has(element.id)) && chunkPOUQZENC_cjs.canDrillDown(element);
}
function selectedChartPartOf(element, context) {
  return context.chartPartSelection?.elementId === element.id ? context.chartPartSelection.part : null;
}
function wireChartThreeViewEvents(view, element, context, badgeHost) {
  if (element.type !== "chart") {
    return;
  }
  let badge = null;
  const bridge = {
    elementId: element.id,
    chartData: element.chartData,
    canSelect: isChart3DEditable(element, context),
    selectedElementId: context.chartPartSelection?.elementId ?? null,
    // There is no "clear chart part selection" hook: an empty-space click
    // leaves the selection alone, exactly like the 2D chart.
    setSelection: (selection) => {
      if (selection) {
        view.selectedPart = selection.part;
        context.onChartPartSelect?.(element, selection.part);
      }
    },
    setDragValue: (value) => {
      if (value === null) {
        badge?.remove();
        badge = null;
        return;
      }
      if (!badge) {
        badge = badgeHost.ownerDocument.createElement("div");
        badge.className = "pptxv-chart-drag-badge";
        badgeHost.appendChild(badge);
      }
      badge.textContent = chunkLPX27W27_cjs.formatAxisValue(value);
    },
    commitChartData: (next) => context.onChartPointChange?.(element, next)
  };
  chartViewListeners.get(view)?.abort();
  const listeners = new AbortController();
  chartViewListeners.set(view, listeners);
  view.addEventListener(
    chunkTQCABOK2_cjs.THREE_VIEW_EVENTS.select,
    (event) => chunkTQCABOK2_cjs.applyChart3DSelect(bridge, event.detail.part),
    { signal: listeners.signal }
  );
  view.addEventListener(
    chunkTQCABOK2_cjs.THREE_VIEW_EVENTS.drag,
    (event) => chunkTQCABOK2_cjs.applyChart3DDrag(bridge, event.detail),
    { signal: listeners.signal }
  );
}
var chartViewListeners = /* @__PURE__ */ new WeakMap();
function applyThreeViewTextStyle(el, style) {
  for (const view of el.querySelectorAll(chunkKCPJIUXR_cjs.THREE_VIEW_TAG)) {
    view.textStyle = style;
  }
}

exports.applyStyleMap = applyStyleMap;
exports.applyThreeViewTextStyle = applyThreeViewTextStyle;
exports.collectThreeViews = collectThreeViews;
exports.composeTransforms = composeTransforms;
exports.createEl = createEl;
exports.createSvgEl = createSvgEl;
exports.isChart3DEditable = isChart3DEditable;
exports.mountThreeViewInto = mountThreeViewInto;
exports.rendering3DFlagsOf = rendering3DFlagsOf;
exports.selectedChartPartOf = selectedChartPartOf;
exports.setSvgAttrs = setSvgAttrs;
exports.takeReusableThreeView = takeReusableThreeView;
exports.wireChartThreeViewEvents = wireChartThreeViewEvents;
exports.withReusableThreeViews = withReusableThreeViews;
