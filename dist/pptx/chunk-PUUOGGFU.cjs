'use strict';

var chunkLPX27W27_cjs = require('./chunk-LPX27W27.cjs');
var chunkJKGLWPHS_cjs = require('./chunk-JKGLWPHS.cjs');

// src/pptx/render/chart-interaction-radar.ts
function buildRadarDragGeometry(element, chartData, categoryLabels, pointIndex) {
  if (chartData.chartType !== "radar") {
    return null;
  }
  const catCount = Math.max(categoryLabels.length, 1);
  if (pointIndex < 0 || pointIndex >= catCount) {
    return null;
  }
  const layout = chunkLPX27W27_cjs.computePlotLayout(element.width, element.height, chartData, false), cx = layout.plotLeft + layout.plotWidth / 2, cy = layout.plotTop + layout.plotHeight / 2, radius = Math.max(Math.min(layout.plotWidth, layout.plotHeight) / 2 - 4, 1), maxVal = Math.max(1, ...chartData.series.flatMap((s) => s.values.map((v) => Math.abs(v)))), angle = chunkLPX27W27_cjs.radarAngle(pointIndex, catCount);
  return { cx, cy, radius, maxVal, angle };
}
function resolveRadarDragValue(geometry, pointerX, pointerY) {
  const { cx, cy, radius, maxVal, angle } = geometry, dx = pointerX - cx, dy = pointerY - cy, radial = Math.max(dx * Math.cos(angle) + dy * Math.sin(angle), 0), value = radial / radius * maxVal, range = {
    span: Math.max(maxVal, value, 1)
  };
  return roundDragValue(value, range);
}

// src/pptx/render/chart-interaction-stacked.ts
function buildStackedDragGeometry(element, chartData, seriesIndex, pointIndex) {
  const grouping = chartData.grouping;
  if (grouping !== "stacked" && grouping !== "percentStacked") {
    return null;
  }
  const seriesValues = chartData.series.map((s) => s.values), draggedValues = seriesValues[seriesIndex];
  if (!draggedValues || pointIndex < 0 || pointIndex >= draggedValues.length) {
    return null;
  }
  const percent = grouping === "percentStacked", catCount = Math.max(
    chartData.categories.length,
    ...seriesValues.map((values) => values.length),
    pointIndex + 1
  ), plots = chunkLPX27W27_cjs.computeStackedSeriesPlots(seriesValues, catCount, percent), baseValue = plots[seriesIndex]?.base[pointIndex] ?? 0, otherAbsSum = seriesValues.reduce(
    (sum, values, si) => si === seriesIndex ? sum : sum + Math.abs(values[pointIndex] ?? 0),
    0
  ), layoutOpts = {
    ...chunkLPX27W27_cjs.computeLayoutOptions(chartData.axes, chartData.dataTable, chartData.series.length),
    valueLabelsAtRight: chunkLPX27W27_cjs.primaryValueLabelsAtCategoryHighEnd(chartData.axes)
  }, layout = chunkLPX27W27_cjs.computePlotLayout(element.width, element.height, chartData, true, layoutOpts), range = chunkLPX27W27_cjs.computeStackedValueRangeForAxis(
    chartData.series,
    catCount,
    chunkJKGLWPHS_cjs.primaryValueAxis(chartData.axes),
    percent,
    layout.autoPlotHeight
  );
  return {
    range,
    plotTop: layout.plotTop,
    plotBottom: layout.plotBottom,
    baseValue,
    otherAbsSum,
    percent
  };
}
function resolveStackedDragValue(geometry, pointerY) {
  const { range, plotTop, plotBottom, baseValue, otherAbsSum, percent } = geometry, pointerScalar = valueFromY(pointerY, range, plotTop, plotBottom), delta = pointerScalar - baseValue;
  if (!percent) {
    return roundDragValue(delta, range);
  }
  const sign = delta < 0 ? -1 : 1, absValue = shareToValue(Math.abs(delta) / 100, otherAbsSum), valueRange = {
    span: Math.max(otherAbsSum, absValue, 1)
  };
  return roundDragValue(sign * absValue, valueRange);
}

// src/pptx/render/chart-interaction.ts
var CHART_PART_ATTR = "data-chart-part";
var CHART_PART_SERIES_ATTR = "data-chart-series";
var CHART_PART_POINT_ATTR = "data-chart-point";
function chartPartToAttrs(part) {
  const attrs = {
    [CHART_PART_ATTR]: part.role,
    [CHART_PART_SERIES_ATTR]: String(part.seriesIndex)
  };
  if (part.pointIndex !== void 0) {
    attrs[CHART_PART_POINT_ATTR] = String(part.pointIndex);
  }
  return attrs;
}
function chartPartFromElement(el) {
  if (!el) {
    return null;
  }
  const role = el.getAttribute(CHART_PART_ATTR);
  if (role !== "dataPoint" && role !== "series") {
    return null;
  }
  const seriesIndex = Number.parseInt(el.getAttribute(CHART_PART_SERIES_ATTR) ?? "", 10);
  if (!Number.isInteger(seriesIndex) || seriesIndex < 0) {
    return null;
  }
  const pointRaw = el.getAttribute(CHART_PART_POINT_ATTR);
  if (pointRaw === null) {
    return { role, seriesIndex };
  }
  const pointIndex = Number.parseInt(pointRaw, 10);
  if (!Number.isInteger(pointIndex) || pointIndex < 0) {
    return { role, seriesIndex };
  }
  return { role, seriesIndex, pointIndex };
}
function findChartPartTarget(target) {
  if (!target || typeof target !== "object") {
    return null;
  }
  const el = target;
  if (typeof el.closest !== "function" || typeof el.getAttribute !== "function") {
    return null;
  }
  return chartPartFromElement(el.closest(`[${CHART_PART_ATTR}]`));
}
function isSameChartPart(a, b) {
  if (!a || !b) {
    return a === b;
  }
  return a.role === b.role && a.seriesIndex === b.seriesIndex && a.pointIndex === b.pointIndex;
}
function valueFromY(y, range, topY, bottomY) {
  const usable = bottomY - topY;
  if (usable === 0) {
    return range.min;
  }
  const ratio = range.reverseOrder ? (y - topY) / usable : (bottomY - y) / usable;
  if (range.logScale && range.logBase) {
    const base = range.logBase;
    const logMin = Math.log(range.min) / Math.log(base);
    const logVal = logMin + ratio * range.span;
    return base ** logVal;
  }
  return range.min + ratio * range.span;
}
function roundDragValue(value, range) {
  if (!Number.isFinite(value) || range.span <= 0) {
    return value;
  }
  const step = 10 ** (Math.floor(Math.log10(range.span)) - 2);
  const rounded = Math.round(value / step) * step;
  return Number.parseFloat(rounded.toPrecision(12));
}
function shareToValue(share, otherAbsSum) {
  const clamped = Math.min(Math.max(share, 0), 0.999999);
  if (clamped <= 0) {
    return 0;
  }
  const ratio = clamped / (1 - clamped);
  return otherAbsSum > 0 ? ratio * otherAbsSum : ratio;
}
function rangeForSeries(drag, seriesIndex) {
  const useSecondary = drag.secondaryRange !== void 0 && (drag.secondarySeriesIndexes?.includes(seriesIndex) ?? false);
  return useSecondary && drag.secondaryRange ? drag.secondaryRange : drag.range;
}
function dragValueForPart(viewY, drag, seriesIndex) {
  const range = rangeForSeries(drag, seriesIndex);
  return roundDragValue(valueFromY(viewY, range, drag.plotTop, drag.plotBottom), range);
}
function dragAnchorViewY(value, drag, seriesIndex) {
  return chunkLPX27W27_cjs.valueToY2(value, rangeForSeries(drag, seriesIndex), drag.plotTop, drag.plotBottom);
}
function withChartPointValue(chartData, seriesIndex, pointIndex, value) {
  const series = chartData.series[seriesIndex];
  if (!series || pointIndex < 0 || pointIndex >= series.values.length) {
    return chartData;
  }
  return {
    ...chartData,
    series: chartData.series.map(
      (s, i) => i === seriesIndex ? { ...s, values: s.values.map((v, j) => j === pointIndex ? value : v) } : s
    )
  };
}
function withChartTitle(chartData, title) {
  const trimmed = title.trim();
  return {
    ...chartData,
    // A multi-run title collapses to one run in its dominant style so this
    // edit does not leave another, now-stale run's text trailing the new
    // title; see `collapseChartTitleRunsForEdit`'s doc.
    ...chunkLPX27W27_cjs.collapseChartTitleRunsForEdit(chartData, trimmed),
    style: { ...chartData.style, hasTitle: trimmed.length > 0 }
  };
}
function buildChartMarkDragGeometry(params) {
  const { kind, element, chartData, categoryLabels, seriesIndex, pointIndex } = params;
  if (kind === "pie" || kind === "doughnut") {
    const geometry = buildPieDragGeometry(element, chartData, pointIndex);
    return geometry ? { kind: "pie", ...geometry } : null;
  }
  if (kind === "radar") {
    const geometry = buildRadarDragGeometry(element, chartData, categoryLabels, pointIndex);
    return geometry ? { kind: "radar", ...geometry } : null;
  }
  if (kind === "bar" || kind === "line" || kind === "area") {
    const geometry = buildStackedDragGeometry(element, chartData, seriesIndex, pointIndex);
    return geometry ? { kind: "stackedSegment", ...geometry } : null;
  }
  return null;
}
function resolveChartDragValue(geometry, pointer) {
  switch (geometry.kind) {
    case "pie":
      return resolvePieDragValue(geometry, pointer.x, pointer.y);
    case "radar":
      return resolveRadarDragValue(geometry, pointer.x, pointer.y);
    case "stackedSegment":
      return resolveStackedDragValue(geometry, pointer.y);
    default: {
      const exhaustive = geometry;
      return exhaustive;
    }
  }
}

// src/pptx/render/chart-interaction-pie.ts
var TWO_PI = Math.PI * 2;
var ANGLE_EPSILON = TWO_PI * 1e-3;
function buildPieDragGeometry(element, chartData, pointIndex) {
  if (chartData.chartType !== "pie" && chartData.chartType !== "doughnut") {
    return null;
  }
  const series = chartData.series[0];
  if (!series || pointIndex < 0 || pointIndex >= series.values.length) {
    return null;
  }
  const isDoughnut = chartData.chartType === "doughnut", { cx, cy } = chunkLPX27W27_cjs.computePieLayout(element.width, element.height, chartData, isDoughnut), startAngle = -Math.PI / 2 + (chartData.firstSliceAngle ?? 0) * Math.PI / 180;
  return { cx, cy, values: series.values, pointIndex, startAngle };
}
function resolvePieSliceShareValue(pointerAngle, leadingAngle, values, pointIndex) {
  const total = values.reduce((sum, v) => sum + Math.abs(v), 0) || 1, rawSpan = (pointerAngle - leadingAngle) % TWO_PI + TWO_PI, span = Math.min(Math.max(rawSpan % TWO_PI, ANGLE_EPSILON), TWO_PI - ANGLE_EPSILON), share = span / TWO_PI, own = values[pointIndex] ?? 0, sign = own < 0 ? -1 : 1, others = total - Math.abs(own), absValue = shareToValue(share, others), range = {
    span: Math.max(total, absValue, 1)
  };
  return roundDragValue(sign * absValue, range);
}
function resolvePieDragValue(geometry, pointerX, pointerY) {
  const { cx, cy, values, pointIndex, startAngle } = geometry, total = values.reduce((sum, v) => sum + Math.abs(v), 0) || 1, before = values.slice(0, pointIndex).reduce((sum, v) => sum + Math.abs(v), 0), leadingAngle = startAngle + before / total * TWO_PI, pointerAngle = Math.atan2(pointerY - cy, pointerX - cx);
  return resolvePieSliceShareValue(pointerAngle, leadingAngle, values, pointIndex);
}

// src/pptx/render/chart-svg-def-types.ts
function resolveChartSvgDef(def) {
  if (def.kind !== "rectPath") return def;
  return {
    kind: "pattern",
    id: def.id,
    href: def.href,
    patternUnits: "objectBoundingBox",
    patternContentUnits: "objectBoundingBox",
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    preserveAspectRatio: "none"
  };
}

// src/pptx/render/chart-view-model-dom-helpers.ts
var SVG_NS = "http://www.w3.org/2000/svg";
function setSvgAttrs(el, attrs) {
  for (const [name, value] of Object.entries(attrs)) {
    if (value !== void 0) {
      el.setAttribute(name, String(value));
    }
  }
}
function createSvgEl(doc, tag, attrs) {
  const el = doc.createElementNS(SVG_NS, tag);
  if (attrs) {
    setSvgAttrs(el, attrs);
  }
  return el;
}
function renderPatternDef(doc, input) {
  const def = resolveChartSvgDef(input);
  if (def.kind !== "pattern") {
    const gradient = def.kind === "linearGradient" ? createSvgEl(doc, "linearGradient", {
      id: def.id,
      ...def.gradientUnits ? { gradientUnits: def.gradientUnits } : {},
      x1: def.x1,
      y1: def.y1,
      x2: def.x2,
      y2: def.y2
    }) : createSvgEl(doc, "radialGradient", { id: def.id, cx: def.cx, cy: def.cy, r: def.r });
    for (const stop of def.stops) {
      gradient.appendChild(
        createSvgEl(doc, "stop", {
          offset: stop.offset,
          "stop-color": stop.color,
          "stop-opacity": stop.opacity
        })
      );
    }
    return gradient;
  }
  const pattern = createSvgEl(doc, "pattern", {
    id: def.id,
    patternUnits: def.patternUnits,
    patternContentUnits: def.patternContentUnits,
    x: def.x,
    y: def.y,
    width: def.width,
    height: def.height
  });
  pattern.appendChild(
    createSvgEl(doc, "image", {
      href: def.href,
      x: 0,
      y: 0,
      width: def.width,
      height: def.height,
      preserveAspectRatio: def.preserveAspectRatio
    })
  );
  return pattern;
}
function appendTitle(doc, el, title) {
  if (title === void 0) {
    return;
  }
  const titleEl = createSvgEl(doc, "title", {});
  titleEl.textContent = title;
  el.appendChild(titleEl);
}
function applyPartAttrs(el, part) {
  if (part) {
    setSvgAttrs(el, chartPartToAttrs(part));
  }
}

// src/pptx/render/chart-view-model-dom.ts
function renderChartViewModelSvg(doc, vm, preserveAspectRatio, translate) {
  const svg = createSvgEl(doc, "svg", {
    class: "pptxv-chart-svg",
    viewBox: `0 0 ${vm.svgWidth} ${vm.svgHeight}`,
    preserveAspectRatio
  });
  svg.style.setProperty("width", "100%");
  svg.style.setProperty("height", "100%");
  svg.style.setProperty("display", "block");
  if (vm.defs && vm.defs.length > 0) {
    const defs = createSvgEl(doc, "defs", {});
    for (const def of vm.defs) {
      defs.appendChild(renderPatternDef(doc, def));
    }
    svg.appendChild(defs);
  }
  if (vm.areaFill) {
    svg.appendChild(
      createSvgEl(doc, "rect", {
        x: 0,
        y: 0,
        width: vm.svgWidth,
        height: vm.svgHeight,
        rx: vm.areaRadius,
        fill: vm.areaFill
      })
    );
  }
  if (vm.title) {
    const title = createSvgEl(doc, "text", {
      x: vm.titleX,
      y: vm.titleY,
      "text-anchor": "middle",
      "font-size": vm.titleStyle?.fontSize ?? 12,
      "font-weight": vm.titleStyle?.fontWeight ?? 600,
      "font-family": vm.titleStyle?.fontFamily,
      fill: vm.titleStyle?.fill ?? "#1e293b",
      "data-chart-part": "title"
    });
    if (vm.titleRunSpans && vm.titleRunSpans.length > 0) {
      for (const run of vm.titleRunSpans) {
        const tspan = createSvgEl(doc, "tspan", {
          "font-size": run.fontSize,
          "font-weight": run.fontWeight,
          "font-style": run.fontStyle,
          "font-family": run.fontFamily,
          fill: run.fill
        });
        tspan.textContent = run.text;
        title.appendChild(tspan);
      }
    } else {
      title.textContent = vm.title;
    }
    svg.appendChild(title);
  }
  for (const gl of vm.gridlines) {
    svg.appendChild(renderChartLineSvg(doc, gl));
  }
  for (const gl of vm.secondaryGridlines ?? []) {
    svg.appendChild(renderChartLineSvg(doc, gl));
  }
  for (const lbl of vm.axisLabels) {
    svg.appendChild(renderChartTextSvg(doc, lbl));
  }
  for (const lbl of vm.secondaryAxisLabels ?? []) {
    svg.appendChild(renderChartTextSvg(doc, lbl));
  }
  if (vm.zeroLine) {
    svg.appendChild(renderChartLineSvg(doc, vm.zeroLine));
  }
  for (const lbl of vm.categoryLabels) {
    svg.appendChild(renderChartTextSvg(doc, lbl));
  }
  for (const prim of vm.primitives) {
    const node = renderChartPrimitiveSvg(doc, prim);
    if (node) {
      svg.appendChild(node);
    }
  }
  for (const dl of vm.dataLabels) {
    svg.appendChild(renderChartTextSvg(doc, dl));
  }
  appendChartLegendSvg(doc, svg, vm, translate);
  return svg;
}
function renderChartPrimitiveSvg(doc, prim) {
  switch (prim.kind) {
    case "rect": {
      const el = createSvgEl(doc, "rect", {
        x: prim.x,
        y: prim.y,
        width: prim.w,
        height: prim.h,
        fill: prim.fill,
        rx: prim.rx ?? 0,
        opacity: prim.opacity ?? 1
      });
      appendTitle(doc, el, prim.title);
      applyPartAttrs(el, prim.part);
      return el;
    }
    case "path": {
      const el = createSvgEl(doc, "path", {
        d: prim.d,
        fill: prim.fill,
        stroke: prim.stroke ?? "none",
        "stroke-width": prim.strokeWidth ?? 0,
        "stroke-dasharray": prim.dashArray,
        "fill-opacity": prim.opacity ?? 1
      });
      appendTitle(doc, el, prim.title);
      applyPartAttrs(el, prim.part);
      return el;
    }
    case "polyline": {
      const el = createSvgEl(doc, "polyline", {
        points: prim.points,
        stroke: prim.stroke,
        "stroke-width": prim.strokeWidth,
        "stroke-dasharray": prim.dashArray,
        fill: prim.fill,
        opacity: prim.opacity ?? 1
      });
      appendTitle(doc, el, prim.title);
      applyPartAttrs(el, prim.part);
      return el;
    }
    case "circle": {
      const el = createSvgEl(doc, "circle", {
        cx: prim.cx,
        cy: prim.cy,
        r: prim.r,
        fill: prim.fill,
        stroke: prim.stroke,
        "stroke-width": prim.strokeWidth,
        opacity: prim.opacity ?? 1
      });
      appendTitle(doc, el, prim.title);
      applyPartAttrs(el, prim.part);
      return el;
    }
    case "line":
      return renderChartLineSvg(doc, prim);
    case "polygon": {
      const el = createSvgEl(doc, "polygon", {
        points: prim.points,
        fill: prim.fill,
        stroke: prim.stroke,
        "stroke-width": prim.strokeWidth,
        opacity: prim.opacity ?? 1,
        "stroke-dasharray": prim.dashArray,
        transform: prim.transform
      });
      appendTitle(doc, el, prim.title);
      applyPartAttrs(el, prim.part);
      return el;
    }
    case "text":
      return renderChartTextSvg(doc, prim);
    // Non-visual descriptor (gradient defs); the Vue/React projectors skip
    // it in their primitive switch as well.
    case "areaGradient":
      return null;
  }
}
function renderChartLineSvg(doc, line) {
  const el = createSvgEl(doc, "line", {
    x1: line.x1,
    y1: line.y1,
    x2: line.x2,
    y2: line.y2,
    stroke: line.stroke,
    "stroke-width": line.strokeWidth,
    "stroke-dasharray": line.dashArray,
    opacity: line.opacity ?? 1,
    transform: line.transform
  });
  appendTitle(doc, el, line.title);
  return el;
}
function renderChartTextSvg(doc, text) {
  const el = createSvgEl(doc, "text", {
    x: text.x,
    y: text.y,
    "text-anchor": text.textAnchor,
    "font-size": text.fontSize,
    fill: text.fill,
    "font-weight": text.fontWeight ?? "normal",
    "font-style": text.fontStyle ?? "normal",
    "font-family": text.fontFamily,
    "dominant-baseline": text.dominantBaseline,
    opacity: text.opacity ?? 1,
    transform: text.transform
  });
  el.textContent = text.text;
  return el;
}
function appendChartLegendSvg(doc, svg, vm, translate) {
  chunkLPX27W27_cjs.computeChartLegendLayout(vm, translate).forEach((item) => {
    const g = createSvgEl(doc, "g", {
      class: "pptxv-chart-legend-item",
      transform: `translate(${item.x.toFixed(1)},${item.y.toFixed(1)})`
    }), label = createSvgEl(doc, "text", {
      x: 13,
      y: 3,
      "font-size": item.fontSize,
      fill: item.fill,
      "font-weight": item.fontWeight,
      "font-style": item.fontStyle,
      "font-family": item.fontFamily
    });
    if (item.lineSwatch) {
      for (const prim of item.lineSwatch.primitives) {
        const node = renderChartPrimitiveSvg(doc, prim);
        if (node) {
          g.appendChild(node);
        }
      }
    } else {
      g.appendChild(
        createSvgEl(doc, "rect", { x: 0, y: -7, width: 10, height: 10, rx: 2, fill: item.color })
      );
    }
    label.textContent = item.label;
    g.appendChild(label);
    svg.appendChild(g);
  });
}

exports.CHART_PART_ATTR = CHART_PART_ATTR;
exports.CHART_PART_POINT_ATTR = CHART_PART_POINT_ATTR;
exports.CHART_PART_SERIES_ATTR = CHART_PART_SERIES_ATTR;
exports.appendChartLegendSvg = appendChartLegendSvg;
exports.buildChartMarkDragGeometry = buildChartMarkDragGeometry;
exports.buildPieDragGeometry = buildPieDragGeometry;
exports.buildRadarDragGeometry = buildRadarDragGeometry;
exports.buildStackedDragGeometry = buildStackedDragGeometry;
exports.chartPartFromElement = chartPartFromElement;
exports.chartPartToAttrs = chartPartToAttrs;
exports.createSvgEl = createSvgEl;
exports.dragAnchorViewY = dragAnchorViewY;
exports.dragValueForPart = dragValueForPart;
exports.findChartPartTarget = findChartPartTarget;
exports.isSameChartPart = isSameChartPart;
exports.renderChartLineSvg = renderChartLineSvg;
exports.renderChartPrimitiveSvg = renderChartPrimitiveSvg;
exports.renderChartTextSvg = renderChartTextSvg;
exports.renderChartViewModelSvg = renderChartViewModelSvg;
exports.resolveChartDragValue = resolveChartDragValue;
exports.resolveChartSvgDef = resolveChartSvgDef;
exports.resolvePieDragValue = resolvePieDragValue;
exports.resolvePieSliceShareValue = resolvePieSliceShareValue;
exports.resolveRadarDragValue = resolveRadarDragValue;
exports.resolveStackedDragValue = resolveStackedDragValue;
exports.roundDragValue = roundDragValue;
exports.shareToValue = shareToValue;
exports.valueFromY = valueFromY;
exports.withChartPointValue = withChartPointValue;
exports.withChartTitle = withChartTitle;
