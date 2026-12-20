'use strict';

var chunkSAW5MK3X_cjs = require('./chunk-SAW5MK3X.cjs');
var chunkTQCABOK2_cjs = require('./chunk-TQCABOK2.cjs');
var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');
var chunkX2UAJEJJ_cjs = require('./chunk-X2UAJEJJ.cjs');
var chunkPUUOGGFU_cjs = require('./chunk-PUUOGGFU.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
var chunkLPX27W27_cjs = require('./chunk-LPX27W27.cjs');

// src/pptx/dom/elements/chart-title-editor.ts
function createChartTitleEditor(container, onCommit) {
  let activeInput = null;
  const close = (input = activeInput) => {
    if (!input || input !== activeInput) {
      return;
    }
    activeInput = null;
    input.remove();
  };
  return (initialValue) => {
    close();
    const input = container.ownerDocument.createElement("input");
    activeInput = input;
    input.type = "text";
    input.className = "pptxv-chart-title-input";
    input.value = initialValue;
    const commit = () => {
      if (input !== activeInput) {
        return;
      }
      const value = input.value;
      close(input);
      onCommit(value);
    };
    input.addEventListener("blur", commit, { once: true });
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        commit();
      } else if (event.key === "Escape") {
        event.preventDefault();
        close(input);
      }
      event.stopPropagation();
    });
    input.addEventListener("pointerdown", (event) => event.stopPropagation());
    input.addEventListener("dblclick", (event) => event.stopPropagation());
    container.appendChild(input);
    input.focus();
    input.select();
  };
}

// src/pptx/dom/elements/chart-format-request.ts
var CHART_FORMAT_REQUEST_EVENT = "pptx-chart-format-request";

// src/pptx/dom/elements/chart-editable.ts
function attachChartEditing(container, element, context, repaint) {
  if (element.type !== "chart" || !context.interactive || !context.onChartPointChange || !chunkPOUQZENC_cjs.canDrillDown(element)) {
    return;
  }
  const chart = element;
  if (!chart.chartData) {
    return;
  }
  if (!context.selectedElementIds?.has(element.id)) {
    return;
  }
  chunkX2UAJEJJ_cjs.ensureChartInteractionStyles();
  container.classList.add(chunkX2UAJEJJ_cjs.CHART_INTERACTIVE_CLASS);
  let active = null;
  let activeMark = null;
  let selected = context.chartPartSelection?.elementId === element.id ? context.chartPartSelection.part : null;
  let badge = null;
  chunkX2UAJEJJ_cjs.applyChartPartHighlight(container, selected);
  const showBadge = (text) => {
    if (!badge) {
      badge = container.ownerDocument.createElement("div");
      badge.className = "pptxv-chart-drag-badge";
      container.appendChild(badge);
    }
    badge.textContent = text;
  };
  const clearBadge = () => {
    badge?.remove();
    badge = null;
  };
  const onKeydown = (event) => {
    if (event.key === "Escape") {
      end(false);
    }
  };
  const onMove = (event) => {
    if (activeMark) {
      const rect = container.querySelector("svg")?.getBoundingClientRect();
      if (!rect) {
        return;
      }
      const step2 = chunkYKJD2CKV_cjs.advanceChartMarkDrag(activeMark, event.clientX, event.clientY, rect);
      if (!step2) {
        return;
      }
      repaint(step2.chartData);
      chunkX2UAJEJJ_cjs.applyChartPartHighlight(container, selected);
      showBadge(chunkLPX27W27_cjs.formatAxisValue(step2.value));
      return;
    }
    if (!active) {
      return;
    }
    const height = container.querySelector("svg")?.getBoundingClientRect().height ?? 0;
    const step = chunkX2UAJEJJ_cjs.advanceChartValueDrag(active, event.clientY, height);
    if (!step) {
      return;
    }
    repaint(step.chartData);
    chunkX2UAJEJJ_cjs.applyChartPartHighlight(container, selected);
    showBadge(chunkLPX27W27_cjs.formatAxisValue(step.value));
  };
  const onUp = () => {
    if (active || activeMark) {
      end(true);
    }
  };
  function end(commit) {
    const finished = active;
    const finishedMark = activeMark;
    active = null;
    activeMark = null;
    const view = container.ownerDocument.defaultView;
    view?.removeEventListener("keydown", onKeydown);
    view?.removeEventListener("pointermove", onMove);
    view?.removeEventListener("pointerup", onUp);
    clearBadge();
    if (commit) {
      const lastData = finished?.moved ? finished.lastData : finishedMark?.moved ? finishedMark.lastData : null;
      if (lastData) {
        context.onChartPointChange?.(element, lastData);
        return;
      }
    }
    if ((finished?.moved || finishedMark?.moved) && chart.chartData) {
      repaint(chart.chartData);
      chunkX2UAJEJJ_cjs.applyChartPartHighlight(container, selected);
    }
  }
  const openTitleEditor = createChartTitleEditor(container, (value) => {
    if (chart.chartData) {
      context.onChartPointChange?.(element, chunkPUUOGGFU_cjs.withChartTitle(chart.chartData, value));
    }
  });
  const requestFormat = (event, open) => {
    container.dispatchEvent(
      new CustomEvent(CHART_FORMAT_REQUEST_EVENT, {
        bubbles: true,
        detail: {
          elementId: element.id,
          target: chunkYKJD2CKV_cjs.chartFormatTargetFromEvent(event, container, chart),
          open
        }
      })
    );
  };
  container.setAttribute(chunkYKJD2CKV_cjs.TOUCH_PRESS_ATTRIBUTE, "dblclick");
  container.addEventListener("dblclick", (event) => {
    const target = event.target;
    if (!(target instanceof Element)) {
      return;
    }
    if (target.closest("[data-chart-part='title']")) {
      event.stopPropagation();
      if (chart.chartData) {
        openTitleEditor(chart.chartData.title ?? "");
      }
      return;
    }
    event.stopPropagation();
    requestFormat(event, true);
  });
  container.addEventListener("pointerdown", (event) => {
    requestFormat(event, false);
    const part = chunkPUUOGGFU_cjs.findChartPartTarget(event.target);
    if (!part || !chart.chartData) {
      return;
    }
    event.stopPropagation();
    selected = part;
    chunkX2UAJEJJ_cjs.applyChartPartHighlight(container, selected);
    context.onChartPartSelect?.(element, part);
    const vm = chunkLPX27W27_cjs.buildChartViewModel(chart);
    let captured = false;
    const chartKind = chunkLPX27W27_cjs.resolveChartKind(chart.chartData.chartType ?? "bar");
    if (part.pointIndex !== void 0 && chartKind !== "unsupported") {
      const markGeometry = chunkPUUOGGFU_cjs.buildChartMarkDragGeometry({
        kind: chartKind,
        element: chart,
        chartData: chart.chartData,
        categoryLabels: chart.chartData.categories,
        seriesIndex: part.seriesIndex,
        pointIndex: part.pointIndex
      });
      const startedMark = chunkYKJD2CKV_cjs.beginChartMarkDrag({
        part,
        geometry: markGeometry,
        chartData: chart.chartData,
        svgWidth: vm.svgWidth,
        svgHeight: vm.svgHeight,
        clientX: event.clientX,
        clientY: event.clientY
      });
      if (startedMark) {
        activeMark = startedMark;
        captured = true;
      }
    }
    if (!captured) {
      const started = chunkX2UAJEJJ_cjs.beginChartValueDrag({
        part,
        viewModel: vm,
        chartData: chart.chartData,
        clientY: event.clientY
      });
      if (started) {
        active = started;
        captured = true;
      }
    }
    if (!captured) {
      return;
    }
    event.preventDefault();
    try {
      container.setPointerCapture?.(event.pointerId);
    } catch {
    }
    const view = container.ownerDocument.defaultView;
    view?.addEventListener("keydown", onKeydown);
    view?.addEventListener("pointermove", onMove);
    view?.addEventListener("pointerup", onUp);
  });
}

// src/pptx/dom/chart-pixel-subscriptions.ts
var subscriptions = /* @__PURE__ */ new WeakMap();
function subscribeChartPixelRepaint(container, repaint) {
  const entry = { container, unsubscribe: () => {
  } };
  entry.unsubscribe = chunkLPX27W27_cjs.subscribeBarFacePicturePixelSamples(() => {
    if (!entry.container.isConnected) {
      disposeChartPixelSubscriptions(entry.container);
      return;
    }
    repaint(entry.container);
  });
  subscriptions.set(container, entry);
}
function disposeChartPixelSubscriptions(root) {
  const dispose = (node) => {
    subscriptions.get(node)?.unsubscribe();
    subscriptions.delete(node);
  };
  dispose(root);
  for (const node of root.querySelectorAll(".pptxv-chart")) dispose(node);
}
function adoptChartPixelSubscription(from, to) {
  disposeChartPixelSubscriptions(to);
  const entry = subscriptions.get(from);
  if (entry) {
    subscriptions.delete(from);
    entry.container = to;
    subscriptions.set(to, entry);
  }
}

// src/pptx/dom/elements/chart.ts
var chartViewModelCache = /* @__PURE__ */ new WeakMap();
var renderChartElement = (element, zIndex, context) => {
  const wrapper = renderChartSvgElement(element, zIndex, context);
  const spec = wrapper ? chunkTQCABOK2_cjs.resolveChartThreeViewSpec(element, chunkSAW5MK3X_cjs.rendering3DFlagsOf(context)) : null;
  if (!wrapper || !spec) {
    return wrapper;
  }
  const view = chunkSAW5MK3X_cjs.mountThreeViewInto(context.document, wrapper, {
    spec,
    interactive: chunkSAW5MK3X_cjs.isChart3DEditable(element, context),
    selectedPart: chunkSAW5MK3X_cjs.selectedChartPartOf(element, context),
    textStyle: context.presentationStates?.get(element.id)?.textStyle
  });
  chunkSAW5MK3X_cjs.wireChartThreeViewEvents(view, element, context, wrapper);
  return wrapper;
};
var renderChartSvgElement = (element, zIndex, context) => {
  if (element.type !== "chart") {
    return null;
  }
  const doc = context.document;
  const container = chunkSAW5MK3X_cjs.createEl(
    doc,
    "div",
    "pptxv-element pptxv-chart",
    // The chart area's outer shadow and glow sit on the frame, outside the chart.
    { ...chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex), ...chunkYKJD2CKV_cjs.getFrameEffectStyle(element) }
  );
  container.dataset.elementId = element.id;
  const animationState = context.presentationStates?.get(element.id);
  const chartData = element.chartData ? chunkYKJD2CKV_cjs.resolveRevealedChartData(element.chartData, animationState) : element.chartData;
  if (!chartData || chartData.series.length === 0) {
    container.appendChild(renderChartPlaceholder(doc, chartData?.chartType ?? "bar", context.t));
    return container;
  }
  const kind = chunkLPX27W27_cjs.resolveChartKind(chartData.chartType ?? "bar");
  if (kind === "unsupported") {
    container.appendChild(renderChartPlaceholder(doc, chartData.chartType, context.t));
    return container;
  }
  const preserveAspectRatio = kind === "pie" || kind === "doughnut" || kind === "radar" || kind === "regionMap" ? "xMidYMid meet" : "none";
  const paint = (data, target = container, bypassCache = false) => {
    const palette = resolveChartPalette2(data);
    let vm;
    if (!bypassCache && !animationState) {
      const paletteKey = palette.join(",");
      const cached = chartViewModelCache.get(data);
      if (cached && cached.width === element.width && cached.height === element.height && cached.paletteKey === paletteKey) {
        vm = cached.vm;
      } else {
        const themedElement = {
          ...element,
          chartData: { ...data, colorPalette: palette }
        };
        vm = chunkLPX27W27_cjs.buildChartViewModel(themedElement);
        chartViewModelCache.set(data, {
          width: element.width,
          height: element.height,
          paletteKey,
          vm
        });
      }
    } else {
      const themedElement = {
        ...element,
        chartData: { ...data, colorPalette: palette }
      };
      vm = chunkLPX27W27_cjs.buildChartViewModel(themedElement);
    }
    target.querySelector("svg")?.remove();
    target.appendChild(
      chunkPUUOGGFU_cjs.renderChartViewModelSvg(doc, vm, preserveAspectRatio, (key) => context.t(key))
    );
  };
  paint(chartData);
  attachChartEditing(container, element, context, paint);
  subscribeChartPixelRepaint(container, (target) => paint(chartData, target, true));
  return container;
};
function resolveChartPalette2(chartData) {
  return chunkLPX27W27_cjs.resolveChartPalette(chartData);
}
function renderChartPlaceholder(doc, chartType, t) {
  const placeholder = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-placeholder pptxv-chart-placeholder", {
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    width: "100%",
    height: "100%",
    fontSize: "11px",
    color: "#475569",
    background: "#f1f5f9",
    border: "1px dashed #cbd5e1",
    boxSizing: "border-box"
  });
  placeholder.textContent = chunkYKJD2CKV_cjs.chartPlaceholderLabel(chartType, (key, params) => t(key, params));
  return placeholder;
}

exports.CHART_FORMAT_REQUEST_EVENT = CHART_FORMAT_REQUEST_EVENT;
exports.adoptChartPixelSubscription = adoptChartPixelSubscription;
exports.attachChartEditing = attachChartEditing;
exports.createChartTitleEditor = createChartTitleEditor;
exports.disposeChartPixelSubscriptions = disposeChartPixelSubscriptions;
exports.renderChartElement = renderChartElement;
exports.renderChartSvgElement = renderChartSvgElement;
exports.resolveChartPalette = resolveChartPalette2;
