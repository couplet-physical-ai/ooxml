'use strict';

var chunkIFTSGHU2_cjs = require('./chunk-IFTSGHU2.cjs');
var chunkRAJSISPT_cjs = require('./chunk-RAJSISPT.cjs');
var chunkFMUIMOOR_cjs = require('./chunk-FMUIMOOR.cjs');
var chunk76RHZUC6_cjs = require('./chunk-76RHZUC6.cjs');
var chunkQAK4BGPO_cjs = require('./chunk-QAK4BGPO.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
var chunkJKGLWPHS_cjs = require('./chunk-JKGLWPHS.cjs');
var chunk23WEOWLT_cjs = require('./chunk-23WEOWLT.cjs');
var chunkFI2ATACZ_cjs = require('./chunk-FI2ATACZ.cjs');
var chunk3NTAMS6R_cjs = require('./chunk-3NTAMS6R.cjs');
var pptx = require('ooxml-core/pptx');
var text = require('ooxml-core/text');
var chart = require('ooxml-core/chart');
var tableStyleBuiltins = require('ooxml-core/pptx/editor/render/table-style-builtins');
var color = require('ooxml-core/color');
var smallCapsParts = require('ooxml-core/pptx/editor/render/small-caps-parts');
var tableMerge = require('ooxml-core/pptx/editor/render/table-merge');
var tableDataGridOps = require('ooxml-core/pptx/editor/render/table-data-grid-ops');
var bulletAutonum = require('ooxml-core/pptx/editor/render/bullet-autonum');
var ui = require('ooxml-core/pptx/ui');
var i18n = require('ooxml-core/i18n');
var geometry = require('ooxml-core/geometry');
var diagram = require('ooxml-core/diagram');
var drawingml = require('ooxml-core/drawingml');

var DEFAULT_SCHEME_COLOR_MAP = {
  dk1: "#000000",
  lt1: "#FFFFFF",
  dk2: "#1F497D",
  lt2: "#EEECE1",
  accent1: "#4472C4",
  accent2: "#ED7D31",
  accent3: "#A5A5A5",
  accent4: "#FFC000",
  accent5: "#5B9BD5",
  accent6: "#70AD47",
  hlink: "#0563C1",
  folHlink: "#954F72",
  tx1: "#000000",
  tx2: "#44546A",
  bg1: "#FFFFFF",
  bg2: "#E7E6E6",
  phclr: "#4472C4"
};
function applyDrawingColorTransforms(baseColor, colorNode) {
  return pptx.applyDrawingColorTransforms(baseColor, colorNode);
}
function parseDrawingColorChoice(colorNode, schemeColorOverrides) {
  return pptx.parseDrawingColorChoice(colorNode, schemeColorOverrides);
}
function parseDrawingColor(colorNode, schemeColorOverrides) {
  return pptx.parseDrawingColor(colorNode, schemeColorOverrides);
}
function parseDrawingColorOpacity(colorNode) {
  return pptx.parseDrawingColorOpacity(colorNode);
}

// src/pptx/render/image-effect-corrections.ts
function sameCorrection(live, baked) {
  if (!live || !baked) {
    return live === baked;
  }
  const keys = /* @__PURE__ */ new Set([...Object.keys(live), ...Object.keys(baked)]);
  for (const key of keys) {
    if (live[key] !== baked[key]) {
      return false;
    }
  }
  return true;
}
function renderedImageCorrections(effects) {
  const baked = effects.prerenderedCorrections;
  const isLive = (key) => Boolean(effects[key]) && !(baked && sameCorrection(effects[key], baked[key]));
  return {
    ...isLive("sharpenSoften") ? { sharpenSoften: effects.sharpenSoften } : {},
    ...isLive("brightnessContrast") ? { brightnessContrast: effects.brightnessContrast } : {},
    ...isLive("colorTemperature") ? { colorTemperature: effects.colorTemperature } : {},
    ...isLive("colorSaturation") ? { colorSaturation: effects.colorSaturation } : {}
  };
}
function clamp(v, lo, hi) {
  return v < lo ? lo : v > hi ? hi : v;
}
var NEUTRAL_COLOR_TEMP_K = 6500;
var COLOR_TEMP_RANGE_K = 5e3;
function buildColorTemperatureCss(colorTempK) {
  const diff = colorTempK - NEUTRAL_COLOR_TEMP_K;
  if (diff === 0) {
    return void 0;
  }
  const strength = clamp(Math.abs(diff) / COLOR_TEMP_RANGE_K, 0, 1);
  if (diff < 0) {
    const sepiaPct = Math.round(strength * 40);
    const hueDeg2 = Math.round(strength * 15);
    return `sepia(${sepiaPct}%) hue-rotate(-${hueDeg2}deg)`;
  }
  const hueDeg = Math.round(strength * 20);
  return `hue-rotate(${hueDeg}deg) saturate(${100 + Math.round(strength * 10)}%)`;
}
function getImageCorrectionsFilterTokens(imageEffects) {
  const tokens = [];
  const effects = renderedImageCorrections(imageEffects);
  if (effects.brightnessContrast) {
    const { bright, contrast } = effects.brightnessContrast;
    if (typeof bright === "number" && bright !== 0) {
      tokens.push(`brightness(${Math.max(0, 1 + bright / 1e5)})`);
    }
    if (typeof contrast === "number" && contrast !== 0) {
      tokens.push(`contrast(${Math.max(0, 1 + contrast / 1e5)})`);
    }
  }
  if (typeof effects.colorSaturation?.sat === "number") {
    tokens.push(`saturate(${Math.max(0, effects.colorSaturation.sat / 1e5)})`);
  }
  if (typeof effects.colorTemperature?.colorTemp === "number") {
    const temperatureCss = buildColorTemperatureCss(effects.colorTemperature.colorTemp);
    if (temperatureCss) {
      tokens.push(temperatureCss);
    }
  }
  const sharpenSoftenAmount = effects.sharpenSoften?.amount;
  if (typeof sharpenSoftenAmount === "number" && sharpenSoftenAmount < 0) {
    const strength = clamp(Math.abs(sharpenSoftenAmount) / 1e5, 0, 1);
    tokens.push(`blur(${(strength * 3).toFixed(2)}px)`);
  }
  return tokens;
}
function getImageSharpenFilterId(elementId) {
  return `sharpen-${chunk23WEOWLT_cjs.svgIdToken(elementId)}`;
}
function buildSharpenKernel(strength) {
  const edge = (-strength).toFixed(4);
  const center = (1 + 4 * strength).toFixed(4);
  return `0 ${edge} 0 ${edge} ${center} ${edge} 0 ${edge} 0`;
}
function getImageSharpenFilter(effects, elementId) {
  const amount = renderedImageCorrections(effects).sharpenSoften?.amount;
  if (typeof amount !== "number" || amount <= 0) {
    return void 0;
  }
  const strength = clamp(amount / 1e5, 0, 1);
  const id = getImageSharpenFilterId(elementId);
  const filterMarkup = `<feConvolveMatrix order="3" kernelMatrix="${buildSharpenKernel(strength)}" preserveAlpha="true"/>`;
  return { id, cssReference: `url(#${id})`, filterMarkup };
}

// src/pptx/render/chart-editor-support.ts
var EDITABLE_AXIS_ROWS = [
  { type: "valAx", label: "Value axis", labelKey: "pptx.chart.valueAxis", hasScale: true },
  { type: "dateAx", label: "Date axis", labelKey: "pptx.chart.dateAxis", hasScale: true },
  { type: "catAx", label: "Category axis", labelKey: "pptx.chart.categoryAxis", hasScale: false }
];
var GROUPING_SUPPORTED_TYPES = /* @__PURE__ */ new Set([
  "bar",
  "line",
  "area"
]);
var TRENDLINE_SUPPORTED_TYPES = /* @__PURE__ */ new Set([
  "bar",
  "line",
  "area",
  "scatter",
  "bubble"
]);
var ERROR_BAR_SUPPORTED_TYPES = /* @__PURE__ */ new Set([
  "bar",
  "line",
  "area",
  "scatter",
  "bubble"
]);
var ERROR_BAR_VALUE_TYPES = /* @__PURE__ */ new Set([
  "fixedVal",
  "percentage",
  "stdDev"
]);
var MARKER_SUPPORTED_TYPES = /* @__PURE__ */ new Set([
  "line",
  "scatter",
  "bubble",
  "radar"
]);
var COMBO_SUPPORTED_TYPES = /* @__PURE__ */ new Set([
  "bar",
  "line",
  "area",
  "combo"
]);
var EXPLOSION_SUPPORTED_TYPES = /* @__PURE__ */ new Set([
  "pie",
  "pie3D",
  "doughnut",
  "ofPie"
]);
var CHART_TYPE_OPTIONS = [
  { value: "bar", label: "Bar", labelKey: "pptx.chart.typeBar" },
  { value: "bar3D", label: "Bar (3-D)", labelKey: "pptx.chart.typeBar3D" },
  { value: "line", label: "Line", labelKey: "pptx.chart.typeLine" },
  { value: "line3D", label: "Line (3-D)", labelKey: "pptx.chart.typeLine3D" },
  { value: "pie", label: "Pie", labelKey: "pptx.chart.typePie" },
  { value: "pie3D", label: "Pie (3-D)", labelKey: "pptx.chart.typePie3D" },
  { value: "doughnut", label: "Doughnut", labelKey: "pptx.chart.typeDoughnut" },
  { value: "area", label: "Area", labelKey: "pptx.chart.typeArea" },
  { value: "area3D", label: "Area (3-D)", labelKey: "pptx.chart.typeArea3D" },
  { value: "surface", label: "Surface", labelKey: "pptx.chart.typeSurface" },
  { value: "scatter", label: "Scatter", labelKey: "pptx.chart.typeScatter" },
  { value: "bubble", label: "Bubble", labelKey: "pptx.chart.typeBubble" },
  { value: "radar", label: "Radar", labelKey: "pptx.chart.typeRadar" },
  { value: "stock", label: "Stock", labelKey: "pptx.chart.typeStock" },
  { value: "waterfall", label: "Waterfall", labelKey: "pptx.chart.typeWaterfall" },
  { value: "histogram", label: "Histogram", labelKey: "pptx.chart.typeHistogram" },
  { value: "pareto", label: "Pareto", labelKey: "pptx.chart.typePareto" },
  { value: "funnel", label: "Funnel", labelKey: "pptx.chart.typeFunnel" },
  { value: "treemap", label: "Treemap", labelKey: "pptx.chart.typeTreemap" },
  { value: "sunburst", label: "Sunburst", labelKey: "pptx.chart.typeSunburst" },
  { value: "boxWhisker", label: "Box and Whisker", labelKey: "pptx.chart.typeBoxWhisker" },
  { value: "regionMap", label: "Filled Map", labelKey: "pptx.chart.typeRegionMap" },
  { value: "combo", label: "Combo", labelKey: "pptx.chart.typeCombo" }
];
var GROUPING_OPTIONS = [
  { value: "clustered", label: "Clustered", labelKey: "pptx.chart.groupingClustered" },
  { value: "stacked", label: "Stacked", labelKey: "pptx.chart.groupingStacked" },
  {
    value: "percentStacked",
    label: "100% Stacked",
    labelKey: "pptx.chart.groupingPercentStacked"
  }
];
var LEGEND_POSITION_OPTIONS = [
  { value: "t", label: "Top", labelKey: "pptx.chart.legendTop" },
  { value: "b", label: "Bottom", labelKey: "pptx.chart.legendBottom" },
  { value: "l", label: "Left", labelKey: "pptx.chart.legendLeft" },
  { value: "r", label: "Right", labelKey: "pptx.chart.legendRight" }
];
var TICK_LABEL_POSITION_OPTIONS = [
  { value: "nextTo", label: "Next to axis", labelKey: "pptx.chart.tickNextTo" },
  { value: "high", label: "High", labelKey: "pptx.chart.tickHigh" },
  { value: "low", label: "Low", labelKey: "pptx.chart.tickLow" },
  { value: "none", label: "None", labelKey: "pptx.chart.tickNone" }
];
var DISPLAY_UNITS_OPTIONS = [
  { value: "", label: "None", labelKey: "pptx.chart.unitsNone" },
  { value: "hundreds", label: "Hundreds", labelKey: "pptx.chart.unitsHundreds" },
  { value: "thousands", label: "Thousands", labelKey: "pptx.chart.unitsThousands" },
  { value: "tenThousands", label: "Ten Thousands", labelKey: "pptx.chart.unitsTenThousands" },
  {
    value: "hundredThousands",
    label: "Hundred Thousands",
    labelKey: "pptx.chart.unitsHundredThousands"
  },
  { value: "millions", label: "Millions", labelKey: "pptx.chart.unitsMillions" },
  { value: "tenMillions", label: "Ten Millions", labelKey: "pptx.chart.unitsTenMillions" },
  {
    value: "hundredMillions",
    label: "Hundred Millions",
    labelKey: "pptx.chart.unitsHundredMillions"
  },
  { value: "billions", label: "Billions", labelKey: "pptx.chart.unitsBillions" },
  { value: "trillions", label: "Trillions", labelKey: "pptx.chart.unitsTrillions" }
];
var DATA_LABEL_CONTENT_OPTIONS = [
  { key: "showValue", label: "Value", labelKey: "pptx.chart.labelValue" },
  { key: "showCategory", label: "Category name", labelKey: "pptx.chart.labelCategory" },
  { key: "showSeriesName", label: "Series name", labelKey: "pptx.chart.labelSeriesName" },
  { key: "showPercent", label: "Percentage", labelKey: "pptx.chart.labelPercent" },
  { key: "showLegendKey", label: "Legend key", labelKey: "pptx.chart.labelLegendKey" }
];
var DATA_LABEL_POSITION_OPTIONS = [
  { value: "", label: "Default", labelKey: "pptx.chart.labelPosDefault" },
  { value: "ctr", label: "Center", labelKey: "pptx.chart.labelPosCenter" },
  { value: "inEnd", label: "Inside End", labelKey: "pptx.chart.labelPosInsideEnd" },
  { value: "inBase", label: "Inside Base", labelKey: "pptx.chart.labelPosInsideBase" },
  { value: "outEnd", label: "Outside End", labelKey: "pptx.chart.labelPosOutsideEnd" },
  { value: "bestFit", label: "Best Fit", labelKey: "pptx.chart.labelPosBestFit" },
  { value: "t", label: "Above", labelKey: "pptx.chart.labelPosAbove" },
  { value: "b", label: "Below", labelKey: "pptx.chart.labelPosBelow" },
  { value: "l", label: "Left", labelKey: "pptx.chart.labelPosLeft" },
  { value: "r", label: "Right", labelKey: "pptx.chart.labelPosRight" }
];
var TRENDLINE_TYPE_OPTIONS = [
  { value: "", label: "None", labelKey: "pptx.chart.trendlineNone" },
  { value: "linear", label: "Linear", labelKey: "pptx.chart.trendlineLinear" },
  { value: "exponential", label: "Exponential", labelKey: "pptx.chart.trendlineExponential" },
  { value: "logarithmic", label: "Logarithmic", labelKey: "pptx.chart.trendlineLogarithmic" },
  { value: "polynomial", label: "Polynomial", labelKey: "pptx.chart.trendlinePolynomial" },
  { value: "power", label: "Power", labelKey: "pptx.chart.trendlinePower" },
  { value: "movingAvg", label: "Moving Average", labelKey: "pptx.chart.trendlineMovingAvg" }
];
var ERROR_BAR_VALTYPE_OPTIONS = [
  { value: "", label: "None", labelKey: "pptx.chart.errorBarNone" },
  { value: "fixedVal", label: "Fixed value", labelKey: "pptx.chart.errorBarFixed" },
  { value: "percentage", label: "Percentage", labelKey: "pptx.chart.errorBarPercentage" },
  { value: "stdDev", label: "Standard deviation", labelKey: "pptx.chart.errorBarStdDev" },
  { value: "stdErr", label: "Standard error", labelKey: "pptx.chart.errorBarStdErr" }
];
var ERROR_BAR_TYPE_OPTIONS = [
  { value: "both", label: "Both", labelKey: "pptx.chart.errorBarBoth" },
  { value: "plus", label: "Plus", labelKey: "pptx.chart.errorBarPlus" },
  { value: "minus", label: "Minus", labelKey: "pptx.chart.errorBarMinus" }
];
var MARKER_SYMBOL_OPTIONS = [
  { value: "", label: "Auto", labelKey: "pptx.chart.markerAuto" },
  { value: "none", label: "None", labelKey: "pptx.chart.markerNone" },
  { value: "circle", label: "Circle", labelKey: "pptx.chart.markerCircle" },
  { value: "square", label: "Square", labelKey: "pptx.chart.markerSquare" },
  { value: "diamond", label: "Diamond", labelKey: "pptx.chart.markerDiamond" },
  { value: "triangle", label: "Triangle", labelKey: "pptx.chart.markerTriangle" },
  { value: "x", label: "X", labelKey: "pptx.chart.markerX" },
  { value: "star", label: "Star", labelKey: "pptx.chart.markerStar" },
  { value: "plus", label: "Plus", labelKey: "pptx.chart.markerPlus" },
  { value: "dot", label: "Dot", labelKey: "pptx.chart.markerDot" },
  { value: "dash", label: "Dash", labelKey: "pptx.chart.markerDash" }
];
var GRIDLINE_DASH_OPTIONS = [
  { value: "", label: "Default", labelKey: "pptx.chart.dashDefault" },
  { value: "solid", label: "Solid", labelKey: "pptx.chart.dashSolid" },
  { value: "dash", label: "Dash", labelKey: "pptx.chart.dashDash" },
  { value: "dot", label: "Dot", labelKey: "pptx.chart.dashDot" },
  { value: "dashDot", label: "Dash Dot", labelKey: "pptx.chart.dashDashDot" },
  { value: "lgDash", label: "Long Dash", labelKey: "pptx.chart.dashLong" }
];
var COMBO_SERIES_TYPE_OPTIONS = [
  { value: "", label: "Default", labelKey: "pptx.chart.comboDefault" },
  { value: "bar", label: "Bar", labelKey: "pptx.chart.typeBar" },
  { value: "line", label: "Line", labelKey: "pptx.chart.typeLine" },
  { value: "area", label: "Area", labelKey: "pptx.chart.typeArea" },
  { value: "scatter", label: "Scatter", labelKey: "pptx.chart.typeScatter" }
];
function patchChartData(data, patch) {
  const { chartType, ...rest } = patch;
  if (chartType === "pareto") {
    return { ...chunkJKGLWPHS_cjs.applyParetoConversion(data), ...rest };
  }
  if (chartType && chartType !== data.chartType) {
    const adapted = pptx.chartDataChangeType(data, chartType);
    return { ...adapted, ...rest };
  }
  return { ...data, ...rest, ...chartType !== void 0 ? { chartType } : {} };
}

// src/pptx/render/smartart-inline-edit.ts
function smartArtNodeSwatches(palette) {
  return [...new Set(palette)].slice(0, 6);
}
function findSmartArtNodeText(data, nodeId) {
  return data.nodes.find((n) => n.id === nodeId)?.text;
}
function shouldCommitSmartArtNodeText(data, nodeId, nextText) {
  const current2 = findSmartArtNodeText(data, nodeId);
  if (current2 === void 0) {
    return false;
  }
  return current2 !== nextText;
}
function resolveDrawingShapeNodeId(shape, shapeIndex, shapes, nodes) {
  if (shape.shapeType?.endsWith("Arrow") && !shape.text) {
    return void 0;
  }
  if (shape.id.startsWith("reflow-")) {
    const match = nodes.find((n) => shape.id.endsWith(`-${n.id}`));
    if (match) {
      return match.id;
    }
  }
  if (shapes.length === nodes.length) {
    return nodes[shapeIndex]?.id;
  }
  const text = shape.text?.trim();
  if (text) {
    const matches2 = nodes.filter((n) => n.text.trim() === text);
    if (matches2.length === 1) {
      return matches2[0].id;
    }
  }
  return void 0;
}
function computeInlineEditorRect(nodeRect, containerRect) {
  return {
    left: nodeRect.left - containerRect.left,
    top: nodeRect.top - containerRect.top,
    width: nodeRect.width,
    height: nodeRect.height
  };
}
function measureSvgViewportRect(source) {
  const graphic = source;
  if (typeof graphic.getBBox !== "function" || typeof graphic.getCTM !== "function") {
    return null;
  }
  try {
    let viewport = graphic.ownerSVGElement;
    if (!viewport) {
      return null;
    }
    let matrix = graphic.getCTM();
    if (viewport.ownerSVGElement) {
      while (viewport.ownerSVGElement) {
        viewport = viewport.ownerSVGElement;
      }
      const viewportMatrix = viewport.getCTM();
      const viewportScreen = viewport.getScreenCTM();
      const graphicScreen = graphic.getScreenCTM();
      if (!viewportMatrix || !viewportScreen || !graphicScreen) {
        return null;
      }
      matrix = viewportMatrix.multiply(viewportScreen.inverse()).multiply(graphicScreen);
    }
    if (!matrix) {
      return null;
    }
    const box = graphic.getBBox();
    const points = [
      [box.x, box.y],
      [box.x + box.width, box.y],
      [box.x, box.y + box.height],
      [box.x + box.width, box.y + box.height]
    ].map(([x, y]) => ({
      x: matrix.a * x + matrix.c * y + matrix.e,
      y: matrix.b * x + matrix.d * y + matrix.f
    }));
    if (box.width < 0 || box.height < 0 || points.some(({ x, y }) => !Number.isFinite(x) || !Number.isFinite(y))) {
      return null;
    }
    const left = Math.min(...points.map(({ x }) => x));
    const top = Math.min(...points.map(({ y }) => y));
    return {
      left,
      top,
      width: Math.max(...points.map(({ x }) => x)) - left,
      height: Math.max(...points.map(({ y }) => y)) - top
    };
  } catch {
    return null;
  }
}
function projectSmartArtViewBoxRect(nodeRect, viewBox, viewport) {
  if (![
    nodeRect.left,
    nodeRect.top,
    nodeRect.width,
    nodeRect.height,
    viewBox.width,
    viewBox.height,
    viewport.width,
    viewport.height
  ].every(Number.isFinite) || viewBox.width <= 0 || viewBox.height <= 0 || viewport.width <= 0 || viewport.height <= 0 || nodeRect.width < 0 || nodeRect.height < 0) {
    return null;
  }
  const scale = Math.min(viewport.width / viewBox.width, viewport.height / viewBox.height);
  return {
    left: (viewport.width - viewBox.width * scale) / 2 + nodeRect.left * scale,
    top: (viewport.height - viewBox.height * scale) / 2 + nodeRect.top * scale,
    width: nodeRect.width * scale,
    height: nodeRect.height * scale
  };
}
var labelKeyOf = (id) => `pptx.chart.style${id[0].toUpperCase()}${id.slice(1)}`;
function chartStylePresetPalette(id) {
  return chart.findChartStylePreset(id)?.colors();
}
function buildChartStylePresets(chartData) {
  return chart.CHART_STYLE_PRESETS.map((preset) => {
    const colors = preset.colors();
    return {
      id: preset.id,
      labelKey: labelKeyOf(preset.id),
      colors,
      applied: chart.sameChartColors(colors, chartData.colorPalette) || !chartData.colorPalette && Boolean(chartData.series?.length) && chartData.series.every(
        (series, index) => series.color?.toLowerCase() === colors[index % colors.length]?.toLowerCase()
      )
    };
  });
}
function clearDataPointFill(point) {
  const { spPr, marker, ...rest } = point;
  const nextSpPr = spPr && { ...spPr, fillColor: void 0 };
  const nextMarker = marker?.spPr && {
    ...marker,
    spPr: { ...marker.spPr, fillColor: void 0 }
  };
  return { ...rest, ...spPr && { spPr: nextSpPr }, ...nextMarker && { marker: nextMarker } };
}
function clearSeriesColor(series) {
  const { color: _color, marker, dataPoints, ...rest } = series;
  const nextMarker = marker?.spPr && { ...marker, spPr: { ...marker.spPr, fillColor: void 0 } };
  return {
    ...rest,
    ...marker && { marker: nextMarker ?? marker },
    ...dataPoints && { dataPoints: dataPoints.map(clearDataPointFill) }
  };
}
function applyChartStylePreset(chartData, presetId) {
  const preset = chart.findChartStylePreset(presetId);
  if (!preset) {
    return null;
  }
  const colors = [...preset.colors()];
  return {
    ...chartData,
    colorPalette: colors,
    style: { ...chartData.style, styleId: preset.styleId },
    series: chartData.series.map(clearSeriesColor)
  };
}

// src/pptx/render/chart-quick-action-toggles.ts
var AXIS_TYPES_WITH_TITLES = [
  "catAx",
  "valAx",
  "dateAx"
];
var DEFAULT_AXIS_TITLE_TEXT = "Axis Title";
function chartAxesVisibilityPatch(chartData, show) {
  const axes = (chartData.axes ?? []).map(
    (axis) => AXIS_TYPES_WITH_TITLES.includes(axis.axisType) ? { ...axis, deleted: !show } : axis
  );
  return { axes };
}
function chartAxesVisibilityState(chartData) {
  const relevant = (chartData.axes ?? []).filter(
    (axis) => AXIS_TYPES_WITH_TITLES.includes(axis.axisType)
  );
  return relevant.length === 0 || relevant.some((axis) => !axis.deleted);
}
function chartAxisTitlesPatch(chartData, show) {
  const axes = (chartData.axes ?? []).map((axis) => {
    if (!AXIS_TYPES_WITH_TITLES.includes(axis.axisType)) {
      return axis;
    }
    if (!show) {
      return { ...axis, titleText: void 0 };
    }
    return { ...axis, titleText: axis.titleText || DEFAULT_AXIS_TITLE_TEXT };
  });
  return { axes };
}
function chartAxisTitlesState(chartData) {
  return (chartData.axes ?? []).some(
    (axis) => AXIS_TYPES_WITH_TITLES.includes(axis.axisType) && Boolean(axis.titleText)
  );
}
function chartDataLabelsTogglePatch(style, checked) {
  const labels = style?.dataLabels;
  const anyContent = labels?.showValue === true || labels?.showCategory === true || labels?.showSeriesName === true || labels?.showPercent === true || labels?.showBubbleSize === true;
  if (checked && labels !== void 0 && !anyContent) {
    return { hasDataLabels: true, dataLabels: { ...labels, showValue: true } };
  }
  return { hasDataLabels: checked };
}
function applyChartElementToggle(chartData, key, checked) {
  switch (key) {
    case "title":
      return patchChartData(chartData, { style: { ...chartData.style, hasTitle: checked } });
    case "legend":
      return patchChartData(chartData, { style: { ...chartData.style, hasLegend: checked } });
    case "dataLabels":
      return patchChartData(chartData, {
        style: { ...chartData.style, ...chartDataLabelsTogglePatch(chartData.style, checked) }
      });
    case "gridlines":
      return patchChartData(chartData, chunkJKGLWPHS_cjs.chartGridlinesPatch(chartData, checked));
    case "axes":
      return patchChartData(chartData, chartAxesVisibilityPatch(chartData, checked));
    case "axisTitles":
      return patchChartData(chartData, chartAxisTitlesPatch(chartData, checked));
    default:
      return chartData;
  }
}

// src/pptx/render/chart-quick-actions.ts
var CHART_QUICK_ACTION_BUTTON_SIZE = 24;
var BUTTON_GAP = 6;
var OUTSIDE_GAP = 8;
var BUTTON_ORDER = [
  { id: "elements", labelKey: "pptx.chart.quickElements" },
  { id: "styles", labelKey: "pptx.chart.quickStyles" },
  { id: "filters", labelKey: "pptx.chart.quickFilters" }
];
function buildButtons(selectionBox, showFilters) {
  const x = selectionBox.x + selectionBox.width + OUTSIDE_GAP;
  return BUTTON_ORDER.filter((entry) => entry.id !== "filters" || showFilters).map((entry, i) => ({
    ...entry,
    x,
    y: selectionBox.y + i * (CHART_QUICK_ACTION_BUTTON_SIZE + BUTTON_GAP),
    size: CHART_QUICK_ACTION_BUTTON_SIZE
  }));
}
function chartElementItems(chartData) {
  const items = [
    { key: "title", labelKey: "pptx.chart.showTitle", checked: chartData.style?.hasTitle ?? false },
    {
      key: "legend",
      labelKey: "pptx.chart.showLegend",
      checked: chartData.style?.hasLegend ?? false
    },
    {
      key: "gridlines",
      labelKey: "pptx.chart.showGridlines",
      checked: chunkJKGLWPHS_cjs.chartGridlinesState(chartData)
    },
    {
      key: "dataLabels",
      labelKey: "pptx.chart.showDataLabels",
      checked: chartData.style?.hasDataLabels ?? false
    }
  ];
  if (chartData.axes && chartData.axes.length > 0) {
    items.push({
      key: "axes",
      labelKey: "pptx.chart.quickAxes",
      checked: chartAxesVisibilityState(chartData)
    });
    items.push({
      key: "axisTitles",
      labelKey: "pptx.chart.quickAxisTitles",
      checked: chartAxisTitlesState(chartData)
    });
  }
  return items;
}
function chartFilterItems(chartData) {
  const visibleSeries = chartData.series.map((series2, index) => ({
    key: `visible-${index}`,
    name: series2.name,
    visible: true,
    seriesIndex: index,
    sortKey: series2.order ?? series2.idx ?? index
  }));
  const filtered = (chartData.filteredSeries ?? []).map((entry, index) => ({
    key: `filtered-${index}`,
    name: entry.name ?? chartData.filteredSeriesTitle ?? `Series ${index + 1}`,
    visible: false,
    filteredIndex: index,
    sortKey: entry.order
  }));
  const series = [...visibleSeries, ...filtered].sort((a, b) => a.sortKey - b.sortKey).map(({ sortKey: _sortKey, ...rest }) => rest);
  return { visible: series.length > 1, series };
}
function buildChartQuickActionsDescriptor(input) {
  if (!input.isChartSelected || !input.chartData) {
    return null;
  }
  const { chartData, selectionBox } = input;
  const filters = chartFilterItems(chartData);
  return {
    buttons: buildButtons(selectionBox, filters.visible),
    elements: chartElementItems(chartData),
    filters,
    styles: { presets: buildChartStylePresets(chartData) }
  };
}

// src/pptx/render/table-cell-padding.ts
function inset(margin, border) {
  return `${Math.max(0, margin - (border ?? 0) / 2)}px`;
}
function cellPaddingCss(style) {
  const css = {};
  if (style.marginLeft !== void 0) {
    css.paddingLeft = inset(style.marginLeft, style.borderLeftWidth);
  }
  if (style.marginRight !== void 0) {
    css.paddingRight = inset(style.marginRight, style.borderRightWidth);
  }
  if (style.marginTop !== void 0) {
    css.paddingTop = inset(style.marginTop, style.borderTopWidth);
  }
  if (style.marginBottom !== void 0) {
    css.paddingBottom = inset(style.marginBottom, style.borderBottomWidth);
  }
  return css;
}

// src/pptx/render/table-style-bg-settle.ts
var TABLE_BG_SPAN_VAR = "--pptx-tblbg-span";
function tableBackgroundSlice(cell, table, layers = 1) {
  const round4 = (value) => Math.round(value * 100) / 100;
  const size = `${round4(table.width)}px ${round4(table.height)}px`;
  const position = `${round4(-cell.left)}px ${round4(-cell.top)}px`;
  return layers > 1 ? {
    size: `${"auto, ".repeat(layers - 1)}${size}`,
    position: `${"0 0, ".repeat(layers - 1)}${position}`
  } : { size, position };
}
var armed = false;
var resizeObserver;
var observedElements = /* @__PURE__ */ new WeakSet();
var scheduled = false;
function settleTableBackgrounds(root = document) {
  const pending = [];
  const tableDims = /* @__PURE__ */ new Map();
  for (const cell of root.querySelectorAll(`[style*="${TABLE_BG_SPAN_VAR}"]`)) {
    const table = cell.closest("table");
    if (!table) {
      continue;
    }
    let dims = tableDims.get(table);
    if (!dims) {
      dims = { width: table.offsetWidth, height: table.offsetHeight };
      tableDims.set(table, dims);
    }
    if (dims.width <= 0 || dims.height <= 0) {
      continue;
    }
    if (typeof ResizeObserver === "function") {
      resizeObserver ??= new ResizeObserver(schedule);
      if (!observedElements.has(cell)) {
        observedElements.add(cell);
        resizeObserver.observe(cell);
      }
      if (!observedElements.has(table)) {
        observedElements.add(table);
        resizeObserver.observe(table);
      }
    }
    const layers = Number.parseInt(cell.style.getPropertyValue(TABLE_BG_SPAN_VAR), 10) || 1;
    const { size, position } = tableBackgroundSlice(
      {
        left: cell.offsetLeft,
        top: cell.offsetTop,
        width: cell.offsetWidth,
        height: cell.offsetHeight
      },
      dims,
      layers
    );
    pending.push({ cell, size, position });
  }
  for (let i = 0; i < pending.length; i++) {
    const item4 = pending[i];
    if (item4.cell.style.backgroundSize !== item4.size) {
      item4.cell.style.backgroundSize = item4.size;
    }
    if (item4.cell.style.backgroundPosition !== item4.position) {
      item4.cell.style.backgroundPosition = item4.position;
    }
  }
  return pending.length;
}
function schedule() {
  if (scheduled) {
    return;
  }
  scheduled = true;
  const run = () => {
    scheduled = false;
    settleTableBackgrounds();
  };
  if (typeof requestAnimationFrame === "function") {
    requestAnimationFrame(run);
  } else {
    setTimeout(run, 0);
  }
}
function armTableBackgroundSettle() {
  if (armed || typeof document === "undefined") {
    return;
  }
  armed = true;
  if (typeof MutationObserver === "function") {
    new MutationObserver(schedule).observe(document.documentElement, {
      childList: true,
      subtree: true,
      characterData: true
    });
  }
  schedule();
}

// src/pptx/render/table-style-bg-span.ts
function tableCellSlice(tableData, rowIndex, cellIndex) {
  const rows = tableData.rows;
  const cols = tableData.columnWidths;
  if (rows.length === 0 || cols.length === 0) {
    return void 0;
  }
  const heights = rows.map((row) => row.height ?? 0);
  const useHeights = heights.every((h) => h > 0);
  const rowWeights = useHeights ? heights : rows.map(() => 1);
  const colTotal = cols.reduce((sum, w) => sum + w, 0);
  const rowTotal = rowWeights.reduce((sum, w) => sum + w, 0);
  if (colTotal <= 0 || rowTotal <= 0) {
    return void 0;
  }
  const before = (weights, index) => weights.slice(0, index).reduce((sum, w) => sum + w, 0);
  return {
    left: before(cols, cellIndex) / colTotal,
    top: before(rowWeights, rowIndex) / rowTotal,
    width: (cols[cellIndex] ?? 0) / colTotal,
    height: (rowWeights[rowIndex] ?? 0) / rowTotal
  };
}
function spanTableBackground(css, tableBackgroundCss, tableData, rowIndex, cellIndex) {
  const background = css.background;
  if (!tableBackgroundCss || typeof background !== "string" || !background.endsWith(tableBackgroundCss) || !tableBackgroundCss.includes("gradient(")) {
    return;
  }
  const slice = tableCellSlice(tableData, rowIndex, cellIndex);
  if (!slice || slice.width <= 0 || slice.height <= 0) {
    return;
  }
  const pct = (value) => `${Math.round(value * 1e4) / 100}%`;
  const size = `${pct(1 / slice.width)} ${pct(1 / slice.height)}`;
  const x = slice.width >= 1 ? 0 : slice.left / (1 - slice.width);
  const y = slice.height >= 1 ? 0 : slice.top / (1 - slice.height);
  const position = `${pct(x)} ${pct(y)}`;
  const layers = background.slice(0, background.length - tableBackgroundCss.length);
  const upper = layers.trim().length > 0;
  css.backgroundSize = upper ? `auto, ${size}` : size;
  css.backgroundPosition = upper ? `0% 0%, ${position}` : position;
  css.backgroundRepeat = "no-repeat";
  css[TABLE_BG_SPAN_VAR] = upper ? 2 : 1;
  armTableBackgroundSettle();
}

// src/pptx/render/table-style-cell3d.ts
function resolveTableStyleCell3D(entry, tableData, pos) {
  if (!entry) {
    return void 0;
  }
  const { rowIndex, cellIndex, rowCount, columnCount } = pos;
  let current2 = entry.wholeTblCell3D;
  const bandStartRow = tableData.firstRowHeader ? 1 : 0;
  const bandEndRow = tableData.lastRow ? rowCount - 1 : rowCount;
  if (tableData.bandedRows && rowIndex >= bandStartRow && rowIndex < bandEndRow) {
    const bandIndex = rowIndex - bandStartRow;
    const rowCycle = Math.max(tableData.bandRowCycle ?? 1, 1);
    const bandGroup = Math.floor(bandIndex / rowCycle) % 2;
    current2 = (bandGroup === 0 ? entry.band1HCell3D : entry.band2HCell3D) ?? current2;
  }
  if (tableData.bandedColumns) {
    const isFirstCol = tableData.firstCol;
    const isLastCol = tableData.lastCol;
    const colBandIndex = isFirstCol && cellIndex > 0 ? cellIndex - 1 : cellIndex;
    const skipCol = isFirstCol && cellIndex === 0 || isLastCol && cellIndex === columnCount - 1;
    if (!skipCol) {
      const colCycle = Math.max(tableData.bandColCycle ?? 1, 1);
      const colBandGroup = Math.floor(colBandIndex / colCycle) % 2;
      current2 = (colBandGroup === 0 ? entry.band1VCell3D : entry.band2VCell3D) ?? current2;
    }
  }
  const atTop = Boolean(tableData.firstRowHeader) && rowIndex === 0;
  const atBottom = Boolean(tableData.lastRow) && rowIndex === rowCount - 1;
  const atLeft = Boolean(tableData.firstCol) && cellIndex === 0;
  const atRight = Boolean(tableData.lastCol) && cellIndex === columnCount - 1;
  if (atRight) {
    current2 = entry.lastColCell3D ?? current2;
  }
  if (atLeft) {
    current2 = entry.firstColCell3D ?? current2;
  }
  if (atBottom) {
    current2 = entry.lastRowCell3D ?? current2;
  }
  if (atBottom && atRight) {
    current2 = entry.seCellCell3D ?? current2;
  }
  if (atBottom && atLeft) {
    current2 = entry.swCellCell3D ?? current2;
  }
  if (atTop) {
    current2 = entry.firstRowCell3D ?? current2;
  }
  if (atTop && atRight) {
    current2 = entry.neCellCell3D ?? current2;
  }
  if (atTop && atLeft) {
    current2 = entry.nwCellCell3D ?? current2;
  }
  return current2;
}

// src/pptx/render/table-style-image.ts
function isDisplayableImageUrl(url) {
  return url.startsWith("data:") || url.startsWith("blob:") || url.startsWith("http://") || url.startsWith("https://");
}
function cellImageFillCss(style) {
  if (style.fillMode !== "image") {
    return null;
  }
  const url = style.backgroundImageFillData ?? style.backgroundImageFillPath;
  if (!url || !isDisplayableImageUrl(url)) {
    return null;
  }
  return {
    backgroundImage: `url("${url}")`,
    backgroundSize: "cover",
    backgroundPosition: "center",
    backgroundRepeat: "no-repeat"
  };
}

// src/pptx/render/table-style-scheme.ts
var SCHEME_ALIASES = {
  tx1: "dk1",
  bg1: "lt1",
  tx2: "dk2",
  bg2: "lt2"
};
function tableSchemeColor(colorScheme, key) {
  const scheme = colorScheme;
  const own = (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0;
  return own(key) ?? (Object.hasOwn(SCHEME_ALIASES, key) ? own(SCHEME_ALIASES[key] ?? "") : void 0);
}
var SECTION_FILL_KEYS = [
  "wholeTblFill",
  "band1HFill",
  "band2HFill",
  "band1VFill",
  "band2VFill",
  "firstRowFill",
  "lastRowFill",
  "firstColFill",
  "lastColFill"
];
function styleDeclaresFills(entry) {
  if (!entry) {
    return false;
  }
  return entry.tableBackground?.fill !== void 0 || SECTION_FILL_KEYS.some((key) => entry[key] !== void 0);
}

// src/pptx/render/table-style-fill.ts
function hexToRgb(hex2) {
  const clean = hex2.replace(/^#/u, "");
  return {
    r: parseInt(clean.substring(0, 2), 16),
    g: parseInt(clean.substring(2, 4), 16),
    b: parseInt(clean.substring(4, 6), 16)
  };
}
function rgbToHex(r, g, b) {
  const clamp2 = (v) => Math.max(0, Math.min(255, Math.round(v)));
  return `#${clamp2(r).toString(16).padStart(2, "0").toUpperCase()}${clamp2(g).toString(16).padStart(2, "0").toUpperCase()}${clamp2(b).toString(16).padStart(2, "0").toUpperCase()}`;
}
function tintColor(hex2, tintFactor) {
  const { r, g, b } = hexToRgb(hex2);
  const mix2 = (c) => color.linearToSrgb255(1 - (1 - color.srgb255ToLinear(c)) * tintFactor);
  return rgbToHex(mix2(r), mix2(g), mix2(b));
}
function shadeColor(hex2, shadeFactor) {
  const { r, g, b } = hexToRgb(hex2);
  const mix2 = (c) => color.linearToSrgb255(color.srgb255ToLinear(c) * (1 - shadeFactor));
  return rgbToHex(mix2(r), mix2(g), mix2(b));
}
function applyTintShade(base, fill) {
  let color = base;
  if (fill.tint !== void 0 && fill.tint > 0) {
    color = tintColor(color, fill.tint / 1e5);
  }
  if (fill.shade !== void 0 && fill.shade > 0) {
    color = shadeColor(color, 1 - fill.shade / 1e5);
  }
  return color;
}
function resolveStyleFillColor(fill, colorScheme) {
  if (!fill) {
    return void 0;
  }
  let base;
  if (fill.schemeColor && colorScheme) {
    base = tableSchemeColor(colorScheme, fill.schemeColor);
  }
  if (!base && fill.color) {
    base = fill.color;
  }
  if (!base) {
    return void 0;
  }
  return applyTintShade(base, fill);
}
function clearBackground(css) {
  delete css.background;
  delete css.backgroundColor;
  delete css.backgroundImage;
}
function gradientCssFromFill(fill, colorScheme) {
  const gradient = fill.gradient;
  if (!gradient || gradient.stops.length === 0) {
    return void 0;
  }
  const shapeLike = {
    fillMode: "gradient",
    fillGradientType: gradient.type,
    fillGradientAngle: gradient.angle ?? 90,
    fillGradientStops: gradient.stops.map((stop) => ({
      color: resolveStyleFillColor(stop.fill, colorScheme) ?? stop.fill.color ?? "#000000",
      position: stop.position
    }))
  };
  return chunk23WEOWLT_cjs.buildGradientCss(shapeLike);
}
function applyStyleFill(fill, colorScheme, css, fallback) {
  if (fill?.noFill) {
    clearBackground(css);
    css.backgroundColor = "transparent";
    return true;
  }
  const imageUrl = fill?.image?.data ?? fill?.image?.path;
  if (imageUrl && isDisplayableImageUrl(imageUrl)) {
    clearBackground(css);
    css.backgroundImage = `url("${imageUrl}")`;
    css.backgroundSize = "cover";
    css.backgroundPosition = "center";
    css.backgroundRepeat = "no-repeat";
    return true;
  }
  if (fill?.gradient) {
    const gradientCss = gradientCssFromFill(fill, colorScheme);
    if (gradientCss) {
      clearBackground(css);
      css.background = gradientCss;
      return true;
    }
  }
  if (fill?.pattern) {
    const fg = chunk23WEOWLT_cjs.normalizeHexColor(
      resolveStyleFillColor(fill.pattern.foreground, colorScheme),
      "#000000"
    ), bg = chunk23WEOWLT_cjs.normalizeHexColor(
      resolveStyleFillColor(fill.pattern.background, colorScheme),
      "#ffffff"
    ), svg = chunk23WEOWLT_cjs.getPatternSvg(fill.pattern.preset, fg, bg);
    clearBackground(css);
    if (svg) {
      css.backgroundImage = `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
    }
    css.backgroundColor = bg;
    return true;
  }
  const resolved = resolveStyleFillColor(fill, colorScheme);
  const color = (resolved && fill?.alpha !== void 0 ? chunk23WEOWLT_cjs.colorWithOpacity(resolved, fill.alpha / 1e5) : resolved) ?? fallback;
  if (color) {
    layerSolidColor(css, color);
    return true;
  }
  return false;
}
function layerSolidColor(css, color) {
  const existing = css.background ?? css.backgroundImage ?? css.backgroundColor;
  if (typeof existing === "string" && existing && color.startsWith("rgba(")) {
    css.background = `linear-gradient(${color}, ${color}), ${existing}`;
    delete css.backgroundColor;
    delete css.backgroundImage;
    return;
  }
  clearBackground(css);
  css.backgroundColor = color;
}
function resolveFontRefIdx(idx, fontScheme) {
  if (!idx || !fontScheme) {
    return void 0;
  }
  if (idx === "minor") {
    return fontScheme.minorFont?.latin;
  }
  if (idx === "major") {
    return fontScheme.majorFont?.latin;
  }
  return void 0;
}
function applyStyleText(text, colorScheme, css, fontScheme) {
  if (!text) {
    return false;
  }
  let applied = false;
  if (text.bold) {
    css.fontWeight = 700;
    applied = true;
  }
  if (text.italic) {
    css.fontStyle = "italic";
    applied = true;
  }
  if (text.underline) {
    css.textDecorationLine = "underline";
    applied = true;
  }
  if (text.fontFace) {
    css.fontFamily = text.fontFace;
    applied = true;
  } else {
    const refFont = resolveFontRefIdx(text.fontRefIdx, fontScheme);
    if (refFont) {
      css.fontFamily = refFont;
      applied = true;
    }
  }
  if (text.fontSchemeColor && colorScheme) {
    const base = tableSchemeColor(colorScheme, text.fontSchemeColor);
    if (base) {
      let color = base;
      if (text.fontTint !== void 0 && text.fontTint > 0) {
        color = tintColor(color, text.fontTint / 1e5);
      }
      if (text.fontShade !== void 0 && text.fontShade > 0) {
        color = shadeColor(color, 1 - text.fontShade / 1e5);
      }
      css.color = color;
      applied = true;
    }
  } else if (text.fontColor) {
    css.color = text.fontColor;
    applied = true;
  }
  return applied;
}
var BEVEL_LIGHT_OFFSETS = {
  tl: { x: 1, y: 1 },
  t: { x: 0, y: 1 },
  tr: { x: -1, y: 1 },
  r: { x: -1, y: 0 },
  br: { x: -1, y: -1 },
  b: { x: 0, y: -1 },
  bl: { x: 1, y: -1 },
  l: { x: 1, y: 0 }
};
function cell3DBevelCss(cell3D) {
  const size = Math.max(cell3D.bevelHeight ?? cell3D.bevelWidth ?? 4, 1), dir = cell3D.lightRigDirection ?? "tl", off = (Object.hasOwn(BEVEL_LIGHT_OFFSETS, dir) ? BEVEL_LIGHT_OFFSETS[dir] : void 0) ?? BEVEL_LIGHT_OFFSETS.tl, highlight = `inset ${off.x * size}px ${off.y * size}px ${size}px rgba(255,255,255,0.55)`, shadow = `inset ${-off.x * size}px ${-off.y * size}px ${size}px rgba(0,0,0,0.4)`;
  return { boxShadow: `${highlight}, ${shadow}` };
}

// src/pptx/render/table-style-shadow.ts
function tableStyleShadowCss(entry) {
  const shadow = entry?.tableBackground?.shadow;
  if (!shadow) {
    return void 0;
  }
  return chunk23WEOWLT_cjs.getOuterShadowCss({
    shadowColor: shadow.color,
    shadowOpacity: shadow.opacity,
    shadowBlur: shadow.blur,
    shadowOffsetX: shadow.offsetX,
    shadowOffsetY: shadow.offsetY,
    // Marks the values as DrawingML's (blur radius, not a CSS blur length).
    outerShadowXml: {}
  });
}
var BORDER_KEYS = [
  "wholeTblBorders",
  "band1HBorders",
  "band2HBorders",
  "band1VBorders",
  "band2VBorders",
  "lastColBorders",
  "firstColBorders",
  "lastRowBorders",
  "seCellBorders",
  "swCellBorders",
  "firstRowBorders",
  "neCellBorders",
  "nwCellBorders"
];
function isLineRefOnly(border) {
  return Boolean(
    border?.lnRef && border.width === void 0 && border.dash === void 0 && border.fill === void 0 && border.color === void 0 && border.noFill === void 0
  );
}
function colorMapOf(colorScheme) {
  const map = {};
  for (const [key, value] of Object.entries(colorScheme ?? {})) {
    if (typeof value === "string" && value) {
      map[key] = value;
    }
  }
  for (const [alias, key] of Object.entries(SCHEME_ALIASES)) {
    const value = map[key];
    if (!map[alias] && value) {
      map[alias] = value;
    }
  }
  return map;
}
function resolveBorders(borders, formatScheme, colorMap) {
  const next = {};
  for (const [side, border] of Object.entries(borders)) {
    if (!isLineRefOnly(border)) {
      next[side] = border;
      continue;
    }
    const resolved = border.lnRef ? pptx.resolveTableStyleLineRef(border.lnRef, formatScheme, colorMap) : void 0;
    if (resolved) {
      next[side] = resolved;
    }
  }
  return next;
}
function hasThemeRefs(entry) {
  const background = entry.tableBackground;
  if (background?.fillRef && !background.fill) {
    return true;
  }
  if (background?.effectRef && !background.shadow) {
    return true;
  }
  return BORDER_KEYS.some((key) => Object.values(entry[key] ?? {}).some(isLineRefOnly));
}
function resolveTableStyleThemeRefs(entry, formatScheme, colorScheme) {
  if (!entry || !hasThemeRefs(entry)) {
    return entry;
  }
  const colorMap = colorMapOf(colorScheme);
  const next = { ...entry };
  const background = entry.tableBackground;
  if (background?.fillRef && !background.fill) {
    const fill = pptx.resolveTableBackgroundFillRef(background.fillRef, formatScheme, colorMap);
    if (fill) {
      next.tableBackground = { ...background, fill };
    }
  }
  if (background?.effectRef && !background.shadow) {
    const shadow = pptx.resolveTableBackgroundEffectRef(background.effectRef, formatScheme, colorMap);
    if (shadow) {
      next.tableBackground = { ...next.tableBackground ?? background, shadow };
    }
  }
  for (const key of BORDER_KEYS) {
    const borders = entry[key];
    if (borders) {
      next[key] = resolveBorders(borders, formatScheme, colorMap);
    }
  }
  return next;
}

// src/pptx/render/text-east-asian-breaks.ts
var HANGING = /* @__PURE__ */ new Set(["\u3001", "\u3002", "\uFF0C", "\uFF0E", "\uFF61", "\uFF64"]);
var NO_START = new Set([..."\uFF09\u300D\u300F\u3011\u3015\u3009\u300B\uFF3D\uFF5D\u3019\u3017\u301F\u2019\u201D"].concat([...HANGING]));
var WORD_JOINER = "\u2060";
var ZERO_WIDTH_SPACE = "\u200B";
function resolveEastAsianBreakOptions(props) {
  const hangingPunctuation = props.hangingPunctuation === true;
  const breakAnywhere = props.eaLineBreak === false;
  if (!hangingPunctuation && !breakAnywhere) {
    return void 0;
  }
  return props.latinLineBreak === true ? { hangingPunctuation, breakAnywhere, latinLineBreak: true } : { hangingPunctuation, breakAnywhere };
}
function isKoreanLanguage(language) {
  return language !== void 0 && /^ko(?:-|$)/iu.test(language);
}
function eastAsianBreaksForRun(options, language) {
  return options && !options.latinLineBreak && isKoreanLanguage(language) ? { ...options, keepHangulWords: true } : options;
}
function isHangulChar(ch) {
  const cp = ch.codePointAt(0) ?? 0;
  return cp >= 4352 && cp <= 4607 || cp >= 12592 && cp <= 12687 || cp >= 43360 && cp <= 43391 || cp >= 44032 && cp <= 55295 || cp >= 65440 && cp <= 65500;
}
function isEastAsianChar(ch) {
  const cp = ch.codePointAt(0) ?? 0;
  return cp >= 4352 && cp <= 4607 || cp >= 11904 && cp <= 40959 || cp >= 43360 && cp <= 43391 || cp >= 44032 && cp <= 55295 || cp >= 63744 && cp <= 64255 || cp >= 65072 && cp <= 65103 || cp >= 65280 && cp <= 65519 || cp >= 131072 && cp <= 262143;
}
var measureContext;
function measure(text$1, font) {
  if (measureContext === void 0) {
    try {
      measureContext = typeof document === "undefined" ? null : document.createElement("canvas").getContext("2d");
    } catch {
      measureContext = null;
    }
  }
  if (!measureContext || !font.fontSizePx) {
    return void 0;
  }
  const family2 = font.fontFamily || "sans-serif";
  measureContext.font = `${text.fontStyleShorthand(family2, font.italic)}${text.fontWeightShorthand(family2, font.bold)}${font.fontSizePx}px ${family2}`;
  const width = measureContext.measureText(text$1).width;
  return width > 0 ? width : void 0;
}
function hangSpaceWordSpacing(ch, font) {
  const size = font.fontSizePx ?? 16;
  const glyph = measure(ch, font) ?? (ch >= "\uFF61" ? size / 2 : size);
  const space = measure(" ", font) ?? size / 4;
  return `${Math.round((glyph - space) * 1e3) / 1e3}px`;
}
function breaksBetween(ch, next, options) {
  const breaksAround = (c) => isEastAsianChar(c) && !(options.keepHangulWords && isHangulChar(c));
  return options.breakAnywhere && next !== void 0 && (breaksAround(ch) || breaksAround(next)) && !/\s/u.test(ch) && !/\s/u.test(next) && !(options.hangingPunctuation && HANGING.has(next));
}
function splitEastAsianBreaks(text, options, font, next) {
  if (!options || !text) {
    return [{ text, sourceLength: text.length }];
  }
  const chars = [...text];
  const pieces = [];
  let current2 = "";
  let currentSource = 0;
  const flush = () => {
    if (current2) {
      pieces.push({ text: current2, sourceLength: currentSource });
    }
    current2 = "";
    currentSource = 0;
  };
  const following = next ? [...next][0] : void 0;
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i];
    const after = i + 1 < chars.length ? chars[i + 1] : following;
    const hangs = options.hangingPunctuation && HANGING.has(ch) && (options.breakAnywhere || after === void 0 || !NO_START.has(after));
    if (hangs) {
      current2 += WORD_JOINER;
      flush();
      pieces.push({
        text: ch,
        sourceLength: ch.length,
        style: { display: "inline-block", inlineSize: "0px" }
      });
      pieces.push({
        text: " ",
        sourceLength: 0,
        style: { wordSpacing: hangSpaceWordSpacing(ch, font) },
        hangingSpace: true
      });
      continue;
    }
    current2 += ch;
    currentSource += ch.length;
    if (breaksBetween(ch, after, options)) {
      current2 += ZERO_WIDTH_SPACE;
    }
  }
  flush();
  return pieces.length > 0 ? pieces : [{ text, sourceLength: text.length }];
}
function splitEastAsianRunPieces(pieces, options, font, next) {
  return pieces.flatMap(
    (piece, i) => splitEastAsianBreaks(piece.text, options, font, followingText(pieces, i, next)).map((part) => ({
      text: part.text,
      style: part.style ? { ...piece.style, ...part.style } : piece.style,
      sourceLength: part.sourceLength,
      ...part.hangingSpace ? { hangingSpace: part.hangingSpace } : {}
    }))
  );
}
function followingText(pieces, i, next) {
  for (let j = i + 1; j < pieces.length; j++) {
    if (pieces[j].equation) {
      return void 0;
    }
    if (pieces[j].text) {
      return pieces[j].text;
    }
  }
  return next;
}

// src/pptx/render/text-decoration.ts
var HEAVY_PX = "2px";
var EMU_PER_PX = 9525;
var UNDERLINE_DASH_TO_CSS = {
  solid: "solid",
  dot: "dotted",
  sysDot: "dotted",
  dash: "dashed",
  sysDash: "dashed",
  lgDash: "dashed",
  dashDot: "dashed",
  sysDashDot: "dashed",
  lgDashDot: "dashed",
  dashDotDot: "dotted",
  sysDashDotDot: "dotted",
  lgDashDotDot: "dotted"
};
function resolveUnderlineDecorationStyle(isDoubleStrike, underlineStyle) {
  if (isDoubleStrike) {
    return { textDecorationStyle: "double" };
  }
  if (!underlineStyle || underlineStyle === "none") {
    return void 0;
  }
  switch (underlineStyle) {
    // Single / default
    case "sng":
      return { textDecorationStyle: "solid", textDecorationThickness: "1px" };
    // `words` (ST_TextUnderlineType, ECMA-376 §20.1.10.64) is specified as
    // "underline words only", but PowerPoint draws it as one continuous
    // line under the spaces too (COM-verified, audit-text slide 12), so it
    // renders exactly like `sng`; see {@link splitsUnderlineIntoWords}.
    case "words":
      return { textDecorationStyle: "solid", textDecorationThickness: "1px" };
    // Double
    case "dbl":
      return { textDecorationStyle: "double", textDecorationThickness: "1px" };
    // Heavy (thick solid)
    case "heavy":
      return { textDecorationStyle: "solid", textDecorationThickness: HEAVY_PX };
    // Dotted
    case "dotted":
      return { textDecorationStyle: "dotted", textDecorationThickness: "1px" };
    case "dottedHeavy":
      return { textDecorationStyle: "dotted", textDecorationThickness: HEAVY_PX };
    // Dashed
    case "dash":
      return { textDecorationStyle: "dashed", textDecorationThickness: "1px" };
    case "dashHeavy":
      return { textDecorationStyle: "dashed", textDecorationThickness: HEAVY_PX };
    // Long dashed (offset to distinguish from regular dash)
    case "dashLong":
      return {
        textDecorationStyle: "dashed",
        textDecorationThickness: "1px",
        textUnderlineOffset: "3px"
      };
    case "dashLongHeavy":
      return {
        textDecorationStyle: "dashed",
        textDecorationThickness: HEAVY_PX,
        textUnderlineOffset: "3px"
      };
    // Dot-dash (CSS closest: dashed with offset)
    case "dotDash":
      return {
        textDecorationStyle: "dashed",
        textDecorationThickness: "1px",
        textUnderlineOffset: "2px"
      };
    case "dotDashHeavy":
      return {
        textDecorationStyle: "dashed",
        textDecorationThickness: HEAVY_PX,
        textUnderlineOffset: "2px"
      };
    // Dot-dot-dash (CSS closest: dotted with offset)
    case "dotDotDash":
      return {
        textDecorationStyle: "dotted",
        textDecorationThickness: "1px",
        textUnderlineOffset: "3px"
      };
    case "dotDotDashHeavy":
      return {
        textDecorationStyle: "dotted",
        textDecorationThickness: HEAVY_PX,
        textUnderlineOffset: "3px"
      };
    // Wavy
    // PowerPoint's waves are shallow: a CSS wave's amplitude grows with its
    // thickness, so the heavy/double variants stay thin rather than
    // turning into a deep zigzag (COM-verified, audit-text slide 12).
    case "wavy":
      return { textDecorationStyle: "wavy", textDecorationThickness: "1px" };
    case "wavyHeavy":
      return { textDecorationStyle: "wavy", textDecorationThickness: "1.5px" };
    case "wavyDbl":
      return {
        textDecorationStyle: "wavy",
        textDecorationThickness: "1px",
        textUnderlineOffset: "1px"
      };
    default:
      return void 0;
  }
}
function resolveUnderlineLineDecoration(underlineLine, hasUnderline) {
  if (!hasUnderline || !underlineLine) {
    return void 0;
  }
  const out = {};
  if (typeof underlineLine.widthEmu === "number" && underlineLine.widthEmu > 0) {
    const px = Math.max(1, Math.round(underlineLine.widthEmu / EMU_PER_PX));
    out.textDecorationThickness = `${px}px`;
  }
  if (underlineLine.prstDash) {
    const css = Object.hasOwn(UNDERLINE_DASH_TO_CSS, underlineLine.prstDash) ? UNDERLINE_DASH_TO_CSS[underlineLine.prstDash] : void 0;
    if (css) {
      out.textDecorationStyle = css;
    }
  }
  return Object.keys(out).length > 0 ? out : void 0;
}
function splitsUnderlineIntoWords(_style) {
  return false;
}
function splitWordsForUnderline(text) {
  if (!text) {
    return [];
  }
  const pieces = [];
  const matches2 = text.matchAll(/(\s+)|(\S+)/gu);
  for (const match of matches2) {
    if (match[1] !== void 0) {
      pieces.push({ text: match[1], underline: false });
    } else if (match[2] !== void 0) {
      pieces.push({ text: match[2], underline: true });
    }
  }
  return pieces;
}
var STEPS_PER_PX = 6;
var MAX_TRACKING_EM = 0.15;
var paintedCache = /* @__PURE__ */ new Map();
var hookInstalled = false;
var probeContext;
function installFontLoadHook() {
  if (hookInstalled || typeof document === "undefined") {
    return;
  }
  hookInstalled = true;
  chunk76RHZUC6_cjs.onFontSetChange(document.fonts, () => paintedCache.clear());
}
installFontLoadHook();
function deckFamilyOf(fontFamily) {
  const first = fontFamily?.split(",")[0]?.trim().replace(/^["']|["']$/g, "");
  return first || void 0;
}
function isFamilyPainted(ctx, family2) {
  const cached = paintedCache.get(family2);
  if (cached !== void 0) {
    return cached;
  }
  installFontLoadHook();
  const probe = "mmmmmmmmmmlliWW1234";
  const width = (font) => {
    ctx.font = font;
    return ctx.measureText(probe).width;
  };
  const painted = width(`72px "${family2}", monospace`) !== width("72px monospace") || width(`72px "${family2}", serif`) !== width("72px serif");
  paintedCache.set(family2, painted);
  return painted;
}
function isDeckFontSubstituted(fontFamily) {
  const deckFamily = deckFamilyOf(fontFamily);
  if (!deckFamily || !text.hasDesignAdvances(deckFamily)) {
    return false;
  }
  if (probeContext === void 0) {
    probeContext = typeof document === "undefined" ? null : document.createElement("canvas").getContext("2d");
  }
  return probeContext !== null && !isFamilyPainted(probeContext, deckFamily);
}
function resolveDesignTrackingPx(ctx, text$1, deckFamily, sizePx, bold, natural) {
  if (!deckFamily || !text.hasDesignAdvances(deckFamily) || isFamilyPainted(ctx, deckFamily)) {
    return void 0;
  }
  const chars = [...text$1];
  let target2 = 0;
  for (const char of chars) {
    const em = text.designTextWidthEm(char, deckFamily, bold);
    if (em === void 0) {
      return void 0;
    }
    target2 += Math.round(em * sizePx * STEPS_PER_PX) / STEPS_PER_PX;
  }
  const limit = MAX_TRACKING_EM * sizePx;
  return Math.min(limit, Math.max(-limit, (target2 - natural) / chars.length));
}
function resetDesignTrackingCache() {
  paintedCache.clear();
  probeContext = void 0;
}

// src/pptx/render/text-metric-tracking.ts
var ADVANCE_STEPS_PER_PX = 6;
var MAX_TRACKING_PX_PER_CHAR = 1 / (2 * ADVANCE_STEPS_PER_PX);
var MAX_CACHE_ENTRIES = 2e4;
var measureContext2;
var trackingCache = /* @__PURE__ */ new Map();
var fontsHookInstalled = false;
function installFontLoadHook2() {
  if (fontsHookInstalled || typeof document === "undefined") {
    return;
  }
  fontsHookInstalled = true;
  chunk76RHZUC6_cjs.onFontSetChange(document.fonts, () => {
    trackingCache = /* @__PURE__ */ new Map();
    charWidthCache.clear();
    pairKerningCache.clear();
    fontAscentCache.clear();
  });
}
installFontLoadHook2();
function getMeasureContext() {
  if (measureContext2 !== void 0) {
    return measureContext2;
  }
  if (typeof document === "undefined") {
    measureContext2 = null;
    return null;
  }
  installFontLoadHook2();
  measureContext2 = document.createElement("canvas").getContext("2d");
  return measureContext2;
}
function toCanvasFont(font) {
  const size = font.fontSizePx && font.fontSizePx > 0 ? font.fontSizePx : chunk23WEOWLT_cjs.DEFAULT_TEXT_FONT_SIZE;
  const family2 = font.fontFamily || chunk23WEOWLT_cjs.DEFAULT_FONT_FAMILY;
  return `${text.fontStyleShorthand(family2, font.italic)}${text.fontWeightShorthand(family2, font.bold)}${size}px ${family2}`;
}
var SIMPLE_ASCII_NO_LIGATURE = /^[\x20-\x7E]+$/;
var LIGATURE_PAIR = /f[filte]|st|ct/;
var MAX_CHAR_WIDTH_FONTS = 256;
var charWidthCache = /* @__PURE__ */ new Map();
var pairKerningCache = /* @__PURE__ */ new Map();
var fontAscentCache = /* @__PURE__ */ new Map();
function getCharWidthMap(canvasFont) {
  let map = charWidthCache.get(canvasFont);
  if (!map) {
    if (charWidthCache.size >= MAX_CHAR_WIDTH_FONTS) {
      charWidthCache.clear();
    }
    map = /* @__PURE__ */ new Map();
    charWidthCache.set(canvasFont, map);
  }
  return map;
}
function advancesOf(ctx, canvasFont, text, chars) {
  ctx.font = canvasFont;
  ctx.fontKerning = "none";
  if (chars.length > 1 && SIMPLE_ASCII_NO_LIGATURE.test(text) && !LIGATURE_PAIR.test(text)) {
    const map = getCharWidthMap(canvasFont);
    const advances2 = new Array(chars.length);
    let sum = 0;
    for (let i = 0; i < chars.length; i++) {
      const char = chars[i];
      let width = map.get(char);
      if (width === void 0) {
        width = ctx.measureText(char).width;
        map.set(char, width);
      }
      advances2[i] = width;
      sum += width;
    }
    const unkernedTotal = ctx.measureText(text).width;
    if (Math.abs(sum - unkernedTotal) <= 1e-6) {
      return advances2;
    }
  }
  const advances = [];
  let previous = 0;
  let prefix = "";
  for (const char of chars) {
    prefix += char;
    const width = ctx.measureText(prefix).width;
    advances.push(width - previous);
    previous = width;
  }
  return advances;
}
function resolveMetricTrackingPx(source, font) {
  if (!source) {
    return 0;
  }
  const text = font.caps ? source.toUpperCase() : source;
  const canvasFont = toCanvasFont(font);
  const key = `${canvasFont}\0${text}`;
  const cached = trackingCache.get(key);
  if (cached !== void 0) {
    return cached;
  }
  const ctx = getMeasureContext();
  if (!ctx) {
    return 0;
  }
  const chars = [...text];
  ctx.font = canvasFont;
  ctx.fontKerning = "auto";
  const natural = ctx.measureText(text).width;
  const substituted = resolveDesignTrackingPx(
    ctx,
    text,
    deckFamilyOf(font.fontFamily),
    font.fontSizePx && font.fontSizePx > 0 ? font.fontSizePx : chunk23WEOWLT_cjs.DEFAULT_TEXT_FONT_SIZE,
    font.bold === true,
    natural
  );
  if (substituted !== void 0) {
    if (trackingCache.size >= MAX_CACHE_ENTRIES) {
      trackingCache = /* @__PURE__ */ new Map();
    }
    trackingCache.set(key, substituted);
    return substituted;
  }
  if (!(natural > 0)) {
    return 0;
  }
  let powerPoint = 0;
  for (const advance of advancesOf(ctx, canvasFont, text, chars)) {
    powerPoint += Math.round(advance * ADVANCE_STEPS_PER_PX);
  }
  powerPoint /= ADVANCE_STEPS_PER_PX;
  const limit = MAX_TRACKING_PX_PER_CHAR;
  const raw = (powerPoint - natural) / chars.length;
  const tracking = Math.min(limit, Math.max(-limit, raw));
  if (trackingCache.size >= MAX_CACHE_ENTRIES) {
    trackingCache = /* @__PURE__ */ new Map();
  }
  trackingCache.set(key, tracking);
  return tracking;
}
function isBreakBoundary(previous, next) {
  const previousSpace = /\s/u.test(previous);
  const nextSpace = /\s/u.test(next);
  if (previousSpace !== nextSpace) {
    return true;
  }
  return previous === "-" && next !== "-" && !nextSpace;
}
function splitRunForMetrics(text, font) {
  const chars = [...text];
  if (chars.length < 2 || !getMeasureContext()) {
    return [{ text, tracking: resolveMetricTrackingPx(text, font) }];
  }
  const pieces = [];
  let current2 = chars[0];
  for (let i = 1; i < chars.length; i++) {
    if (isBreakBoundary(chars[i - 1], chars[i])) {
      pieces.push(current2);
      current2 = "";
    }
    current2 += chars[i];
  }
  pieces.push(current2);
  if (pieces.length === 1) {
    return [{ text, tracking: resolveMetricTrackingPx(text, font) }];
  }
  return pieces.map((piece) => ({ text: piece, tracking: resolveMetricTrackingPx(piece, font) }));
}
function resolveMetricTracking(text, font) {
  const tracking = resolveMetricTrackingPx(text, font);
  return tracking === 0 ? void 0 : `${tracking}px`;
}
function resolveTrackedTextWidth(text, font, naturalWidth) {
  if (!text) {
    return naturalWidth;
  }
  const tracking = resolveMetricTrackingPx(text, font);
  return tracking === 0 ? naturalWidth : naturalWidth + tracking * [...text].length;
}
function resetMetricTrackingCache() {
  resetDesignTrackingCache();
  trackingCache = /* @__PURE__ */ new Map();
  charWidthCache.clear();
  pairKerningCache.clear();
  fontAscentCache.clear();
  measureContext2 = void 0;
}
function resolvePairKerningPx(left, right, font) {
  const ctx = getMeasureContext();
  if (!ctx || !left || !right) {
    return 0;
  }
  const canvasFont = toCanvasFont(font);
  const key = `${canvasFont}\0${left}\0${right}`;
  const cached = pairKerningCache.get(key);
  if (cached !== void 0) {
    return cached;
  }
  ctx.font = canvasFont;
  ctx.fontKerning = "normal";
  const pair = left + right;
  const kerned = ctx.measureText(pair).width;
  ctx.fontKerning = "none";
  const delta = kerned - ctx.measureText(pair).width;
  if (pairKerningCache.size >= MAX_CACHE_ENTRIES) {
    pairKerningCache.clear();
  }
  pairKerningCache.set(key, delta);
  return delta;
}
function resolveFontAscentPx(font) {
  const ctx = getMeasureContext();
  if (!ctx) {
    return 0;
  }
  const canvasFont = toCanvasFont(font);
  const cached = fontAscentCache.get(canvasFont);
  if (cached !== void 0) {
    return cached;
  }
  ctx.font = canvasFont;
  const ascent = ctx.measureText("H").fontBoundingBoxAscent ?? 0;
  if (fontAscentCache.size >= MAX_CHAR_WIDTH_FONTS) {
    fontAscentCache.clear();
  }
  fontAscentCache.set(canvasFont, ascent);
  return ascent;
}

// src/pptx/render/text-run-spacing.ts
var PX_PER_POINT = 96 / 72;
function authoredLetterSpacingPx(style) {
  const spc = style?.characterSpacing;
  return typeof spc === "number" && spc !== 0 ? spc / 100 * PX_PER_POINT : 0;
}
function pieceLetterSpacing(authoredPx, tracking) {
  const spacing = authoredPx + tracking;
  return spacing === 0 ? void 0 : `${spacing}px`;
}
function stripUnderlineDecoration(style) {
  const next = { ...style };
  if (typeof next.textDecoration === "string") {
    const remaining = next.textDecoration.split(" ").filter((token) => token !== "underline").join(" ");
    if (remaining) {
      next.textDecoration = remaining;
    } else {
      delete next.textDecoration;
    }
  }
  delete next.textDecorationStyle;
  delete next.textDecorationThickness;
  delete next.textUnderlineOffset;
  delete next.textDecorationColor;
  return next;
}
function splitStyledRun(text, style, font, authoredPx, underlineWords = false) {
  if (typeof style.background === "string" && style.background.length > 0) {
    return [{ text, style }];
  }
  const pieces = splitRunForMetrics(text, font);
  if (pieces.length <= 1 && !underlineWords) {
    return [{ text, style }];
  }
  const out = [];
  for (const piece of pieces) {
    const spacing = pieceLetterSpacing(authoredPx, piece.tracking);
    const pieceStyle = { ...style };
    if (spacing === void 0) {
      delete pieceStyle.letterSpacing;
    } else {
      pieceStyle.letterSpacing = spacing;
    }
    if (!underlineWords) {
      out.push({ text: piece.text, style: pieceStyle });
      continue;
    }
    const words = splitWordsForUnderline(piece.text);
    if (words.length === 0) {
      out.push({ text: piece.text, style: pieceStyle });
      continue;
    }
    for (const word of words) {
      out.push({
        text: word.text,
        style: word.underline ? pieceStyle : stripUnderlineDecoration(pieceStyle)
      });
    }
  }
  return out.length > 0 ? out : [{ text, style }];
}
function cellSmallCapsStrike(run, cellCss) {
  if (run.textCaps !== "small" || !run.strikethrough || run.baseline) {
    return void 0;
  }
  const cellSize = String(cellCss?.fontSize ?? "");
  const pt = run.fontSize ?? (cellSize.endsWith("pt") ? Number.parseFloat(cellSize) : void 0);
  const font = {
    fontFamily: run.fontFamily ? pptx.getSubstituteFontFamily(run.fontFamily) : String(cellCss?.fontFamily ?? ""),
    fontSizePx: pt && pt * 4 / 3
  };
  return smallCapsParts.strikeLayer(font, resolveFontAscentPx(font), false);
}
function cellRunContent(run, cellCss) {
  return run.textCaps === "small" && run.text ? smallCapsParts.cellSmallCapsParts(
    run.text,
    run.baseline,
    run.characterSpacing,
    run.strikethrough === true && !cellSmallCapsStrike(run, cellCss)
  ) : void 0;
}
var SMALL_CAPS_RUN_ATTRIBUTE = "data-pptx-small-caps-run";
var SMALL_CAPS_PART_ATTRIBUTE = "data-pptx-caps-part";
var loaded;
var loading;
function loadSmallCapsEditor() {
  loading ??= import('./small-caps-dom-TIJ2SJUC.cjs').then((module) => loaded = module);
  return loading;
}
var tools = {
  nestSmallCaps,
  authoredLetterSpacingPx,
  partAttribute: SMALL_CAPS_PART_ATTRIBUTE,
  strikeLayer: (font, double) => smallCapsParts.strikeLayer(font, resolveFontAscentPx(font), double)
};
function fillEditorSmallCaps(span, text, font, segmentStyle, surface, track = true) {
  span.setAttribute(SMALL_CAPS_RUN_ATTRIBUTE, "");
  span.textContent = text;
  const fill = (dom) => dom.fillSmallCapsRun(span, font, segmentStyle, surface, tools, track);
  if (loaded) {
    fill(loaded);
  } else {
    void loadSmallCapsEditor().then(fill);
  }
}

// src/pptx/render/text-tracking-settle.ts
var TRACKING_PENDING_VAR = "--pptx-tracking-pending";
var armed2 = false;
var scheduled2 = false;
function trackingPendingStyle(font, authoredPx) {
  if (!isDeckFontSubstituted(font.fontFamily)) {
    return void 0;
  }
  armTrackingSettle();
  return { [TRACKING_PENDING_VAR]: String(authoredPx) };
}
function paintedFont(element) {
  const style = getComputedStyle(element);
  const fontSizePx = Number.parseFloat(style.fontSize);
  if (!style.fontFamily || !(fontSizePx > 0)) {
    return void 0;
  }
  return {
    fontFamily: style.fontFamily,
    fontSizePx,
    bold: Number.parseInt(style.fontWeight, 10) >= 600,
    italic: style.fontStyle !== "normal",
    caps: style.textTransform === "uppercase"
  };
}
function settleTracking(root = document) {
  const clearOnly = [];
  const updates = [];
  for (const element of root.querySelectorAll(`[style*="${TRACKING_PENDING_VAR}"]`)) {
    const authoredPx = Number.parseFloat(element.style.getPropertyValue(TRACKING_PENDING_VAR));
    const font = paintedFont(element);
    const text = element.textContent ?? "";
    if (!font || !text || !Number.isFinite(authoredPx)) {
      clearOnly.push(element);
      continue;
    }
    const spacing = pieceLetterSpacing(authoredPx, resolveMetricTrackingPx(text, font));
    const clearPending = !isDeckFontSubstituted(font.fontFamily);
    updates.push({ element, spacing, clearPending });
  }
  for (let i = 0; i < clearOnly.length; i++) {
    clearOnly[i].style.removeProperty(TRACKING_PENDING_VAR);
  }
  for (let i = 0; i < updates.length; i++) {
    const item4 = updates[i];
    if (item4.spacing === void 0) {
      item4.element.style.removeProperty("letter-spacing");
    } else {
      item4.element.style.letterSpacing = item4.spacing;
    }
    if (item4.clearPending) {
      item4.element.style.removeProperty(TRACKING_PENDING_VAR);
    }
  }
  return updates.length;
}
function schedule2() {
  if (scheduled2) {
    return;
  }
  scheduled2 = true;
  queueMicrotask(() => {
    scheduled2 = false;
    resetMetricTrackingCache();
    settleTracking();
  });
}
var watchedFaces = /* @__PURE__ */ new WeakSet();
function watchFace(face) {
  if (watchedFaces.has(face)) {
    return;
  }
  watchedFaces.add(face);
  face.loaded.then(schedule2, () => void 0);
}
function armTrackingSettle() {
  if (armed2 || typeof document === "undefined" || !document.fonts) {
    return;
  }
  armed2 = true;
  const fonts = document.fonts;
  fonts.forEach?.((face) => {
    if (face.status === "loading") {
      watchFace(face);
    }
  });
  fonts.addEventListener?.("loading", (event) => {
    for (const face of event.fontfaces) {
      watchFace(face);
    }
  });
  chunk76RHZUC6_cjs.onFontSetChange(fonts, schedule2);
}

// src/pptx/render/text-run-small-caps.ts
var tracker = {
  tracking: resolveMetricTrackingPx,
  pending: trackingPendingStyle,
  kerning: resolvePairKerningPx,
  ascent: resolveFontAscentPx
};
function smallCapsTextPieces(text, font, authoredPx, baseline, track = true, kern = false) {
  return smallCapsParts.smallCapsTextPieces(text, font, authoredPx, baseline, track ? tracker : void 0, kern);
}
function nestSmallCaps(pieces, font, authoredPx, baseline, lineThrough, track = true) {
  return smallCapsParts.nestSmallCaps(pieces, font, authoredPx, baseline, lineThrough, track ? tracker : void 0);
}
function nestRunSmallCaps(run, font, segmentStyle) {
  if (smallCapsParts.nestRunSmallCaps(run, font, segmentStyle, tracker)) {
    void loadSmallCapsEditor();
  }
}

// src/pptx/render/text-outline-dash.ts
var DASH_PATTERNS = {
  dot: [1, 3],
  sysDot: [1, 1],
  dash: [4, 3],
  sysDash: [3, 1],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  sysDashDot: [3, 1, 1, 1],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDashDotDot: [3, 1, 1, 1, 1, 1]
};
function dashStripe(pattern, widthPx, color) {
  const stops = [];
  let at = 0;
  pattern.forEach((len, i) => {
    const end = at + len * widthPx;
    const paint = i % 2 === 0 ? color : "transparent";
    stops.push(`${paint} ${round(at)}px ${round(end)}px`);
    at = end;
  });
  return `repeating-linear-gradient(45deg, ${stops.join(", ")})`;
}
function round(v) {
  return Math.round(v * 100) / 100;
}
function resolveTextOutlineDashCss(s, fillColor) {
  const width = s.textOutlineWidth;
  const pattern = s.textOutlineDash && Object.hasOwn(DASH_PATTERNS, s.textOutlineDash) ? DASH_PATTERNS[s.textOutlineDash] : void 0;
  if (!width || width <= 0 || !pattern) {
    return void 0;
  }
  if (s.textFillGradient || s.textFillPattern || s.textFillBlipUrl || s.highlightColor) {
    return void 0;
  }
  const strokeColor = chunk23WEOWLT_cjs.normalizeHexColor(s.textOutlineColor, fillColor ?? "#000000");
  return {
    WebkitTextStroke: `${width}px transparent`,
    WebkitTextFillColor: s.textFillNone ? "transparent" : fillColor ?? "currentColor",
    background: dashStripe(pattern, width, strokeColor),
    backgroundClip: "text",
    WebkitBackgroundClip: "text"
  };
}

// src/pptx/render/text-run-hollow.ts
function hollowTextFillStyle(s, painted = {}) {
  if (!s.textFillNone) {
    return void 0;
  }
  const hollow = {
    color: "transparent",
    WebkitTextFillColor: "transparent"
  };
  if (painted.textStroke !== void 0 && !s.textOutlineColor) {
    hollow.WebkitTextStroke = `${s.textOutlineWidth}px ${painted.color ?? "currentColor"}`;
  }
  return hollow;
}

// src/pptx/render/text-line-height.ts
var DEFAULT_LINE_HEIGHT = 1.2;
function exactPitchPoints(points) {
  const whole = Math.round(points);
  return whole > 0 ? whole : points;
}
function resolveLineHeight(textStyle, hasItalicRuns) {
  if (typeof textStyle?.lineSpacingExactPt === "number" && textStyle.lineSpacingExactPt > 0) {
    return `${exactPitchPoints(textStyle.lineSpacingExactPt)}pt`;
  }
  return proportionalLineHeight(textStyle?.lineSpacing, textStyle?.compatibleLineSpacing);
}
function proportionalLineHeight(lineSpacing, compatLineSpacing = false) {
  return typeof lineSpacing === "number" && lineSpacing > 0 ? lineSpacing * DEFAULT_LINE_HEIGHT : DEFAULT_LINE_HEIGHT;
}
function lineHeightToPx(fontSizePx, lineHeight) {
  if (typeof lineHeight === "number") {
    return fontSizePx * lineHeight;
  }
  if (typeof lineHeight === "string") {
    const match = /^([\d.]+)(pt|px)$/u.exec(lineHeight);
    if (match) {
      const value = Number.parseFloat(match[1]);
      return match[2] === "pt" ? value * (96 / 72) : value;
    }
  }
  return fontSizePx * DEFAULT_LINE_HEIGHT;
}

// src/pptx/render/text-style-helpers.ts
function toCssWritingMode(textDirection) {
  switch (textDirection) {
    case "vertical":
    case "eaVert":
    case "wordArtVertRtl":
      return "vertical-rl";
    case "vertical270":
    case "mongolianVert":
    case "wordArtVert":
      return "vertical-lr";
    default:
      return void 0;
  }
}
function toCssTextOrientation(textDirection) {
  switch (textDirection) {
    case "eaVert":
    case "mongolianVert":
      return "mixed";
    case "vertical":
    case "vertical270":
      return "sideways";
    case "wordArtVert":
    case "wordArtVertRtl":
      return "upright";
    default:
      return void 0;
  }
}
function toCssVerticalDirection(textDirection) {
  if (textDirection === "vertical270") {
    return "rtl";
  }
  return void 0;
}
function countParagraphs(segments) {
  if (!segments || segments.length === 0) {
    return 1;
  }
  let count = 1;
  for (const seg of segments) {
    if (seg.isParagraphBreak || seg.text === "\n" && !seg.isLineBreak) {
      count += 1;
    }
  }
  return count;
}
function resolveVerticalAnchorJustifyContent(vAlign, textSegments) {
  if (vAlign === "distributed" || vAlign === "justified") {
    return countParagraphs(textSegments) > 1 ? "space-between" : "center";
  }
  if (vAlign === "middle") {
    return "center";
  }
  if (vAlign === "bottom") {
    return "flex-end";
  }
  return "flex-start";
}
function isVerticalTextDirection(textDirection) {
  return textDirection === "vertical" || textDirection === "vertical270" || textDirection === "eaVert" || textDirection === "wordArtVert" || textDirection === "wordArtVertRtl" || textDirection === "mongolianVert";
}
function resolveAutoFitFontScale(textStyle) {
  const scale = textStyle?.autoFitFontScale;
  return typeof scale === "number" && scale > 0 && scale < 1 ? scale : 1;
}
function scaleFontSizeForAutoFit(fontSize, fontScale) {
  return fontScale === 1 ? fontSize : Math.round(fontSize * fontScale);
}
function computeAutoFitTextStyle(input) {
  const { textStyle: ts } = input;
  if (!ts?.autoFit) {
    return {};
  }
  const baseFontSize = ts.fontSize || input.defaultFontSize;
  const result = {};
  if (ts.autoFitMode !== "shrink" && ts.autoFitFontScale !== void 0 && ts.autoFitFontScale > 0 && ts.autoFitFontScale < 1) {
    result.fontSize = Math.max(6, scaleFontSizeForAutoFit(baseFontSize, ts.autoFitFontScale));
  }
  if (ts.autoFitMode !== "shrink" && ts.autoFitLineSpacingReduction !== void 0 && ts.autoFitLineSpacingReduction > 0) {
    result.lineHeight = proportionalLineHeight(ts.lineSpacing, ts.compatibleLineSpacing) * (1 - ts.autoFitLineSpacingReduction);
  }
  return result;
}

// src/pptx/render/text-run-style.ts
function textRunColor(color, alpha) {
  if (alpha === void 0 || !Number.isFinite(alpha) || alpha >= 1) {
    return color;
  }
  return `color-mix(in srgb, ${color} ${Math.max(0, alpha) * 100}%, transparent)`;
}
var BASELINE_FONT_SCALE = 0.65;
function resolveLetterSpacing(s, text, font) {
  return pieceLetterSpacing(authoredLetterSpacingPx(s), resolveMetricTrackingPx(text, font));
}
function resolveFontKerning(kerning, fontSizePx) {
  if (typeof kerning !== "number") {
    return void 0;
  }
  if (kerning === 0) {
    return "none";
  }
  const fontSizePt = (fontSizePx ?? 0) * (72 / 96);
  return fontSizePt >= kerning / 100 ? "normal" : "none";
}
function applyExtraRunProps(style, s, text, font) {
  const letterSpacing = resolveLetterSpacing(s, text, font);
  if (letterSpacing !== void 0) {
    style.letterSpacing = letterSpacing;
  }
  Object.assign(style, trackingPendingStyle(font, authoredLetterSpacingPx(s)));
  const fontKerning = resolveFontKerning(s.kerning, font.fontSizePx);
  if (fontKerning !== void 0) {
    style.fontKerning = fontKerning;
  }
  if (s.highlightColor) {
    style.backgroundColor = chunk23WEOWLT_cjs.normalizeHexColor(s.highlightColor, "transparent");
  }
  if (s.underlineColor) {
    style.textDecorationColor = chunk23WEOWLT_cjs.normalizeHexColor(s.underlineColor);
  }
  if (s.textOutlineWidth) {
    style.WebkitTextStroke = s.textOutlineColor ? `${s.textOutlineWidth}px ${chunk23WEOWLT_cjs.normalizeHexColor(s.textOutlineColor, "#000000")}` : `${s.textOutlineWidth}px currentColor`;
    style.paintOrder = "stroke fill";
  }
  if (s.textCaps === "all") {
    style.textTransform = "uppercase";
  } else if (s.textCaps === "small") {
    style.fontVariantCaps = "small-caps";
  }
  const fillColor = typeof style.color === "string" ? style.color : void 0;
  const hollow = hollowTextFillStyle(s, {
    color: typeof style.color === "string" ? style.color : void 0,
    textStroke: typeof style.WebkitTextStroke === "string" ? style.WebkitTextStroke : void 0
  });
  if (hollow) {
    Object.assign(style, hollow);
  }
  const dashed = resolveTextOutlineDashCss(s, fillColor);
  if (dashed) {
    Object.assign(style, dashed);
  }
}
function segmentStyleToCss(seg, fontScale = 1, context = {}) {
  const s = seg.style ?? {};
  const style = {};
  const scriptOverrideWins = Boolean(s.scriptFallbackFont && s.fontFamilyIsCascadeDefault);
  if (s.fontFamily && !scriptOverrideWins) {
    style.fontFamily = pptx.getSubstituteFontFamily(s.fontFamily, pptx.parsePanoseString(s.latinFontPanose));
  } else if (s.scriptFallbackFont) {
    style.fontFamily = pptx.getSubstituteFontFamily(s.scriptFallbackFont);
  }
  const baselineShift = typeof s.baseline === "number" && s.baseline !== 0 ? s.baseline > 0 ? "super" : "sub" : void 0;
  if (typeof s.fontSize === "number") {
    const scale = baselineShift ? BASELINE_FONT_SCALE : 1;
    style.fontSize = `${scaleFontSizeForAutoFit(s.fontSize, fontScale) * scale}px`;
  }
  if (baselineShift) {
    style.verticalAlign = baselineShift;
  }
  if (s.color) {
    style.color = textRunColor(s.color, s.colorRef?.alpha);
  } else if (s.hyperlink) {
    style.color = chunk23WEOWLT_cjs.HYPERLINK_COLOR;
  }
  const renderedFamily = typeof style.fontFamily === "string" ? style.fontFamily : context.blockFont?.fontFamily;
  style.fontWeight = text.fontWeightAttribute(renderedFamily, s.bold) ?? "normal";
  style.fontStyle = text.resolveFontItalic(renderedFamily, s.italic) ? "italic" : "normal";
  if (isKoreanLanguage(s.language)) {
    style.wordBreak = context.latinLineBreak ? "normal" : "keep-all";
  }
  const deco = [];
  if (s.underline || s.hyperlink) {
    deco.push("underline");
  }
  if (s.strikethrough) {
    deco.push("line-through");
  }
  if (deco.length > 0) {
    style.textDecoration = deco.join(" ");
    style.textDecorationSkipInk = "none";
  }
  applyExtraRunProps(
    style,
    s,
    context.text ?? seg.text ?? "",
    resolveRunFont(style, s, context.blockFont)
  );
  return style;
}
function resolveRunFont(style, s, blockFont) {
  return {
    fontFamily: style.fontFamily ?? blockFont?.fontFamily,
    fontSizePx: typeof style.fontSize === "string" ? Number.parseFloat(style.fontSize) : blockFont?.fontSizePx,
    bold: Boolean(s.bold),
    italic: Boolean(s.italic)
  };
}

// src/pptx/render/table-style.ts
function cssFontWeightNumber(value) {
  if (value === "bold") {
    return 700;
  }
  const weight = Number(value);
  return Number.isFinite(weight) && weight > 0 ? weight : 400;
}
var boldCellStyles = /* @__PURE__ */ new WeakMap();
function recordTableCellBold(cellCss, bold) {
  boldCellStyles.set(cellCss, bold);
}
function isBoldCell(cellCss) {
  const recorded = boldCellStyles.get(cellCss);
  if (recorded !== void 0) {
    return recorded;
  }
  const weight = cssFontWeightNumber(cellCss.fontWeight);
  const family2 = typeof cellCss.fontFamily === "string" ? cellCss.fontFamily : void 0;
  return weight >= 700 && weight !== text.resolveFontWeight(family2, false);
}
function cellRunStyle(run, cellCss) {
  const css = {};
  if (run.fontFamily) {
    css.fontFamily = pptx.getSubstituteFontFamily(run.fontFamily);
  }
  if (run.lineHeight !== void 0) {
    css.lineHeight = run.lineHeight;
  }
  const shift = run.baseline ? run.baseline > 0 ? "super" : "sub" : void 0;
  if (typeof run.fontSize === "number") {
    css.fontSize = `${run.fontSize * (shift ? BASELINE_FONT_SCALE : 1)}pt`;
  } else if (shift) {
    css.fontSize = `${BASELINE_FONT_SCALE * 100}%`;
  }
  if (shift) {
    css.verticalAlign = shift;
  }
  if (run.color) {
    css.color = run.color;
  }
  if (run.bold) {
    const family2 = run.fontFamily ?? cellCss?.fontFamily;
    css.fontWeight = text.fontWeightAttribute(family2, true) ?? "bold";
  } else if (run.bold === false) {
    const family2 = run.fontFamily ?? cellCss?.fontFamily;
    const weight = text.resolveFontWeight(family2, false);
    if (!cellCss || isBoldCell(cellCss) || weight !== cssFontWeightNumber(cellCss.fontWeight)) {
      css.fontWeight = weight === 400 ? "normal" : weight;
    }
  } else if (run.fontFamily && cellCss) {
    const cellWeight = cssFontWeightNumber(cellCss.fontWeight);
    const weight = text.resolveFontWeight(run.fontFamily, isBoldCell(cellCss));
    if (weight !== cellWeight) {
      css.fontWeight = weight;
    }
  }
  if (text.resolveFontItalic(run.fontFamily, run.italic)) {
    css.fontStyle = "italic";
  }
  if (run.highlightColor) {
    css.backgroundColor = chunk23WEOWLT_cjs.normalizeHexColor(run.highlightColor, "transparent");
  }
  if (run.textShadowColor) {
    const offX = run.textShadowOffsetX ?? 1;
    const offY = run.textShadowOffsetY ?? 1;
    const blur = run.textShadowBlur ?? 2;
    css.textShadow = `${offX}px ${offY}px ${blur}px ${chunk23WEOWLT_cjs.normalizeHexColor(run.textShadowColor, "#000000")}`;
  }
  const deco = [];
  if (run.underline) {
    deco.push("underline");
  }
  if (run.strikethrough) {
    deco.push("line-through");
  }
  if (deco.length > 0) {
    css.textDecoration = deco.join(" ");
  }
  const letterSpacingPx = authoredLetterSpacingPx(run);
  if (letterSpacingPx !== 0) {
    css.letterSpacing = `${letterSpacingPx}px`;
  }
  if (isKoreanLanguage(run.language)) {
    css.wordBreak = "keep-all";
  }
  if (run.textCaps === "all") {
    css.textTransform = "uppercase";
  }
  return run.textCaps === "small" ? { ...smallCapsParts.withoutLineThrough(css), ...cellSmallCapsStrike(run, cellCss) } : css;
}
function cellPatternFillCss(style) {
  if (style.fillMode !== "pattern" || !style.patternFillPreset) {
    return null;
  }
  const fg = chunk23WEOWLT_cjs.normalizeHexColor(style.patternFillForeground, "#000000");
  const bg = chunk23WEOWLT_cjs.normalizeHexColor(style.patternFillBackground, "#ffffff");
  const svgMarkup = chunk23WEOWLT_cjs.getPatternSvg(style.patternFillPreset, fg, bg);
  if (svgMarkup) {
    const encoded = encodeURIComponent(svgMarkup);
    return {
      backgroundImage: `url("data:image/svg+xml,${encoded}")`,
      backgroundColor: bg
    };
  }
  const fallback = style.patternFillBackground ?? style.backgroundColor;
  return fallback ? { backgroundColor: fallback } : null;
}
function styleEntryFor(tableData, styleCtx) {
  if (styleCtx && styleCtx.resolvedStyle !== void 0) {
    return styleCtx.resolvedStyle ?? void 0;
  }
  return resolveTableStyleThemeRefs(
    resolveTableStyleEntry(tableData.tableStyleId, styleCtx?.tableStyleMap),
    styleCtx?.formatScheme,
    styleCtx?.colorScheme
  );
}
function resolveTableStyleContext(tableData, styleCtx) {
  const base = styleCtx ?? {};
  if (!tableData || base.resolvedStyle !== void 0) {
    return base;
  }
  const entry = resolveTableStyleThemeRefs(
    resolveTableStyleEntry(tableData.tableStyleId, base.tableStyleMap),
    base.formatScheme,
    base.colorScheme
  );
  return { ...base, resolvedStyle: entry ?? null };
}
function tableContainerCss(tableData) {
  return {
    ...tableData?.rtl ? { direction: "rtl" } : {},
    ...tableData?.defaultCellFontSize ? { fontSize: `${tableData.defaultCellFontSize}pt` } : {}
  };
}
function tableFrameCss(tableData, styleCtx) {
  const boxShadow = tableData ? tableStyleShadowCss(styleEntryFor(tableData, styleCtx)) : void 0;
  return boxShadow ? { boxShadow } : {};
}
function resolveTableStyleEntry(tableStyleId, tableStyleMap) {
  if (!tableStyleId) {
    return void 0;
  }
  const direct = tableStyleMap?.[tableStyleId];
  if (direct) {
    return direct;
  }
  const normalised = tableStyleId.trim().toUpperCase();
  const withBraces = normalised.startsWith("{") ? normalised : `{${normalised}}`;
  return tableStyleMap?.[withBraces] ?? tableStyleBuiltins.getBuiltinTableStyle(withBraces);
}
function ooxmlDashToCssBorderStyle(dashVal) {
  if (!dashVal) {
    return "solid";
  }
  switch (dashVal) {
    case "dot":
    case "sysDot":
      return "dotted";
    case "dash":
    case "sysDash":
    case "lgDash":
    case "dashDot":
    case "lgDashDot":
    case "sysDashDot":
    case "lgDashDotDot":
    case "sysDashDotDot":
      return "dashed";
    default:
      return "solid";
  }
}
function cellStyleToCss(style) {
  if (!style) {
    return {};
  }
  const css = {};
  if (style.fontFamily) {
    css.fontFamily = pptx.getSubstituteFontFamily(style.fontFamily);
  }
  if (style.fontSize) {
    css.fontSize = `${style.fontSize}pt`;
  }
  if (style.bold) {
    css.fontWeight = text.fontWeightAttribute(style.fontFamily, true) ?? "bold";
  }
  if (text.resolveFontItalic(style.fontFamily, style.italic)) {
    css.fontStyle = "italic";
  }
  if (style.underline) {
    css.textDecorationLine = "underline";
  }
  if (style.color) {
    css.color = style.color;
  }
  const imageFill = cellImageFillCss(style);
  if (imageFill) {
    Object.assign(css, imageFill);
  } else if (style.gradientFillCss) {
    css.background = style.gradientFillCss;
  } else if (style.fillMode === "pattern") {
    const patternResult = cellPatternFillCss(style);
    if (patternResult) {
      if (patternResult.backgroundImage) {
        css.backgroundImage = patternResult.backgroundImage;
      }
      if (patternResult.backgroundColor) {
        css.backgroundColor = patternResult.backgroundColor;
      }
    } else {
      const fallback = style.patternFillBackground ?? style.backgroundColor;
      if (fallback) {
        css.backgroundColor = fallback;
      }
    }
  } else if (style.backgroundColor) {
    css.backgroundColor = style.backgroundColor;
  }
  if (style.align) {
    css.textAlign = style.align;
  } else if (style.anchorCtr) {
    css.textAlign = "center";
  }
  if (style.vAlign) {
    css.verticalAlign = style.vAlign;
  }
  if (style.horzOverflow === "clip") {
    css.overflowX = "hidden";
  } else if (style.horzOverflow === "overflow") {
    css.overflowX = "visible";
  }
  if (style.textDirection) {
    switch (style.textDirection) {
      case "vert":
      case "eaVert":
      case "wordArtVertRtl":
        css.writingMode = "vertical-rl";
        break;
      case "vert270":
      case "mongolianVert":
      case "wordArtVert":
        css.writingMode = "vertical-lr";
        break;
    }
    if (style.textDirection === "wordArtVert" || style.textDirection === "wordArtVertRtl") {
      css.textOrientation = "upright";
    } else if (style.textDirection === "vert" || style.textDirection === "vert270") {
      css.textOrientation = "sideways";
    } else if (css.writingMode) {
      css.textOrientation = "mixed";
    }
    if (style.textDirection === "vert270") {
      css.direction = "rtl";
    }
  }
  const borderEdges = [
    {
      prefix: "borderTop",
      width: style.borderTopWidth,
      color: style.borderTopColor,
      dash: style.borderTopDash
    },
    {
      prefix: "borderBottom",
      width: style.borderBottomWidth,
      color: style.borderBottomColor,
      dash: style.borderBottomDash
    },
    {
      prefix: "borderLeft",
      width: style.borderLeftWidth,
      color: style.borderLeftColor,
      dash: style.borderLeftDash
    },
    {
      prefix: "borderRight",
      width: style.borderRightWidth,
      color: style.borderRightColor,
      dash: style.borderRightDash
    }
  ];
  for (const edge of borderEdges) {
    if (edge.width || edge.color) {
      const w = edge.width ?? 1;
      const c = edge.color ?? style.borderColor ?? "#000000";
      const s = ooxmlDashToCssBorderStyle(edge.dash);
      css[edge.prefix] = chunkFI2ATACZ_cjs.screenBorder(w, s, c);
    }
  }
  Object.assign(css, cellPaddingCss(style));
  const textShadowParts = [];
  if (style.textShadowColor) {
    const offX = style.textShadowOffsetX ?? 1;
    const offY = style.textShadowOffsetY ?? 1;
    const blur = style.textShadowBlur ?? 0;
    textShadowParts.push(`${offX}px ${offY}px ${blur}px ${style.textShadowColor}`);
  }
  if (style.textGlowColor) {
    const radius = style.textGlowRadius ?? 2;
    textShadowParts.push(`0px 0px ${radius}px ${style.textGlowColor}`);
  }
  if (textShadowParts.length > 0) {
    css.textShadow = textShadowParts.join(", ");
  }
  if (style.cell3D) {
    Object.assign(css, cell3DBevelCss(style.cell3D));
  }
  return css;
}
function getDiagonalBorders(style, styleDiagonals) {
  const cellHasDown = Boolean(style?.borderDiagDownColor && style?.borderDiagDownWidth);
  const cellHasUp = Boolean(style?.borderDiagUpColor && style?.borderDiagUpWidth);
  const styleHasDown = Boolean(styleDiagonals?.diagDownColor && styleDiagonals?.diagDownWidth);
  const styleHasUp = Boolean(styleDiagonals?.diagUpColor && styleDiagonals?.diagUpWidth);
  if (!cellHasDown && !cellHasUp && !styleHasDown && !styleHasUp) {
    return null;
  }
  const info = {};
  if (cellHasDown) {
    info.diagDownColor = style?.borderDiagDownColor;
    info.diagDownWidth = style?.borderDiagDownWidth;
  } else if (styleHasDown) {
    info.diagDownColor = styleDiagonals?.diagDownColor;
    info.diagDownWidth = styleDiagonals?.diagDownWidth;
  }
  if (cellHasUp) {
    info.diagUpColor = style?.borderDiagUpColor;
    info.diagUpWidth = style?.borderDiagUpWidth;
  } else if (styleHasUp) {
    info.diagUpColor = styleDiagonals?.diagUpColor;
    info.diagUpWidth = styleDiagonals?.diagUpWidth;
  }
  return info;
}
function getCellDiagonalBorders(style, tableData, pos, styleCtx) {
  let styleDiagonals;
  if (tableData) {
    const entry = styleEntryFor(tableData, styleCtx);
    styleDiagonals = resolveStyleDiagonalBorders(
      entry,
      tableData,
      pos,
      (fill) => resolveStyleFillColor(fill, styleCtx?.colorScheme)
    );
  }
  return getDiagonalBorders(style, styleDiagonals);
}
function getTableCellBandStyle(tableData, rowIndex, cellIndex, rowCount, columnCount, styleCtx) {
  if (!tableData) {
    return void 0;
  }
  const styleEntry = styleEntryFor(tableData, styleCtx);
  const authoredFills = styleDeclaresFills(styleEntry);
  const colorScheme = styleCtx?.colorScheme;
  const fontScheme = styleCtx?.fontScheme;
  const resolveFill = (fill, fallback) => resolveStyleFillColor(fill, colorScheme) ?? fallback;
  const style = {};
  let applied = false;
  let hasLowerFill = false;
  const paintFill = (fill, fallback = "") => {
    if (fill?.noFill && hasLowerFill) {
      return false;
    }
    const painted = applyStyleFill(fill, colorScheme, style, fallback);
    if (painted && !fill?.noFill) {
      hasLowerFill = true;
    }
    return painted;
  };
  let tableBackgroundCss;
  if (styleEntry?.tableBackground?.fill) {
    if (paintFill(styleEntry.tableBackground.fill)) {
      applied = true;
      if (typeof style.background === "string") {
        tableBackgroundCss = style.background;
      }
    }
  }
  if (tableData.tableFill) {
    if (paintFill(tableData.tableFill)) {
      applied = true;
    }
  }
  if (styleEntry?.wholeTblFill) {
    if (paintFill(styleEntry.wholeTblFill)) {
      applied = true;
    }
  }
  if (applyStyleText(styleEntry?.wholeTblText, colorScheme, style, fontScheme)) {
    applied = true;
  }
  const bandStartRow = tableData.firstRowHeader ? 1 : 0;
  const bandEndRow = tableData.lastRow ? rowCount - 1 : rowCount;
  if (tableData.bandedRows && rowIndex >= bandStartRow && rowIndex < bandEndRow) {
    const bandIndex = rowIndex - bandStartRow;
    const rowCycle = Math.max(tableData.bandRowCycle ?? 1, 1);
    const bandGroup = Math.floor(bandIndex / rowCycle) % 2;
    if (bandGroup === 0) {
      paintFill(styleEntry?.band1HFill, authoredFills ? "" : "rgba(217, 226, 243, 0.5)");
      applyStyleText(styleEntry?.band1HText, colorScheme, style, fontScheme);
      applied = true;
    } else if (styleEntry?.band2HFill) {
      if (paintFill(styleEntry.band2HFill)) {
        applyStyleText(styleEntry.band2HText, colorScheme, style, fontScheme);
        applied = true;
      }
    }
  }
  if (tableData.bandedColumns) {
    const isFirstCol = tableData.firstCol;
    const isLastCol = tableData.lastCol;
    const colBandIndex = isFirstCol && cellIndex > 0 ? cellIndex - 1 : cellIndex;
    const skipCol = isFirstCol && cellIndex === 0 || isLastCol && cellIndex === columnCount - 1;
    if (!skipCol) {
      const colCycle = Math.max(tableData.bandColCycle ?? 1, 1);
      const colBandGroup = Math.floor(colBandIndex / colCycle) % 2;
      const canOverride = !style.backgroundColor || !tableData.bandedRows;
      if (colBandGroup === 0) {
        if (canOverride) {
          paintFill(styleEntry?.band1VFill, authoredFills ? "" : "rgba(217, 226, 243, 0.35)");
          applyStyleText(styleEntry?.band1VText, colorScheme, style, fontScheme);
          applied = true;
        }
      } else if (styleEntry?.band2VFill && canOverride) {
        if (paintFill(styleEntry.band2VFill)) {
          applyStyleText(styleEntry.band2VText, colorScheme, style, fontScheme);
          applied = true;
        }
      }
    }
  }
  const atTop = Boolean(tableData.firstRowHeader) && rowIndex === 0;
  const atBottom = Boolean(tableData.lastRow) && rowIndex === rowCount - 1;
  const atLeft = Boolean(tableData.firstCol) && cellIndex === 0;
  const atRight = Boolean(tableData.lastCol) && cellIndex === columnCount - 1;
  const applyPart = (active, fill, text, fillFallback = "") => {
    if (!active) {
      return;
    }
    if (fill || fillFallback) {
      paintFill(fill, fillFallback);
    }
    applyStyleText(text, colorScheme, style, fontScheme);
    applied = true;
  };
  if (atRight || atLeft) {
    style.fontWeight = 700;
  }
  applyPart(atRight, styleEntry?.lastColFill, styleEntry?.lastColText);
  applyPart(atLeft, styleEntry?.firstColFill, styleEntry?.firstColText);
  if (atBottom) {
    style.fontWeight = 700;
    applyPart(true, styleEntry?.lastRowFill, styleEntry?.lastRowText);
    const borderColor = resolveFill(styleEntry?.firstRowFill, "rgba(68, 114, 196, 0.7)");
    style.borderTop = `2px solid ${borderColor}`;
  }
  applyPart(atBottom && atRight, styleEntry?.seCellFill, styleEntry?.seCellText);
  applyPart(atBottom && atLeft, styleEntry?.swCellFill, styleEntry?.swCellText);
  if (atTop) {
    style.fontWeight = 700;
    paintFill(styleEntry?.firstRowFill, authoredFills ? "" : "rgba(68, 114, 196, 0.85)");
    const headerPainted = authoredFills ? Boolean(styleEntry?.firstRowFill && !styleEntry.firstRowFill.noFill) : !styleEntry?.firstRowFill?.noFill;
    if (headerPainted && !authoredFills) {
      style.color = "#ffffff";
    }
    applyStyleText(styleEntry?.firstRowText, colorScheme, style, fontScheme);
    applied = true;
  }
  applyPart(atTop && atRight, styleEntry?.neCellFill, styleEntry?.neCellText);
  applyPart(atTop && atLeft, styleEntry?.nwCellFill, styleEntry?.nwCellText);
  const styleCell3D = resolveTableStyleCell3D(styleEntry, tableData, {
    rowIndex,
    cellIndex,
    rowCount,
    columnCount
  });
  if (styleCell3D) {
    Object.assign(style, cell3DBevelCss(styleCell3D));
    applied = true;
  }
  const borderCss = resolveCellBorderCss(
    styleEntry,
    tableData,
    { rowIndex, cellIndex, rowCount, columnCount },
    (fill) => resolveStyleFillColor(fill, colorScheme)
  );
  if (borderCss) {
    Object.assign(style, borderCss);
    applied = true;
  }
  spanTableBackground(style, tableBackgroundCss, tableData, rowIndex, cellIndex);
  return applied ? style : void 0;
}

// src/pptx/render/table-style-borders.ts
function edgesFromSection(borders, regionTop, regionBottom, regionLeft, regionRight) {
  if (!borders) {
    return void 0;
  }
  return {
    top: regionTop ? borders.top ?? borders.insideH : borders.insideH,
    bottom: regionBottom ? borders.bottom ?? borders.insideH : borders.insideH,
    left: regionLeft ? borders.left ?? borders.insideV : borders.insideV,
    right: regionRight ? borders.right ?? borders.insideV : borders.insideV
  };
}
function borderToCss(border, resolve2) {
  if (!border || isLineRefOnly(border)) {
    return void 0;
  }
  if (border.noFill) {
    return "none";
  }
  const width = border.width ?? 1;
  const dash = border.compound === "dbl" && width >= 3 ? "double" : ooxmlDashToCssBorderStyle(border.dash);
  const color = border.color ?? resolve2(border.fill) ?? "#000000";
  return chunkFI2ATACZ_cjs.screenBorder(width, dash, color);
}
function collectSections(entry, tableData, pos) {
  const { rowIndex, cellIndex, rowCount, columnCount } = pos;
  const isTop = rowIndex === 0;
  const isBottom = rowIndex === rowCount - 1;
  const isLeft = cellIndex === 0;
  const isRight = cellIndex === columnCount - 1;
  const sections2 = [];
  const push = (borders, regionTop, regionBottom, regionLeft, regionRight) => {
    if (borders) {
      sections2.push({ borders, regionTop, regionBottom, regionLeft, regionRight });
    }
  };
  push(entry.wholeTblBorders, isTop, isBottom, isLeft, isRight);
  if (tableData.bandedRows) {
    const bandStartRow = tableData.firstRowHeader ? 1 : 0;
    const bandEndRow = tableData.lastRow ? rowCount - 1 : rowCount;
    if (rowIndex >= bandStartRow && rowIndex < bandEndRow) {
      const rowCycle = Math.max(tableData.bandRowCycle ?? 1, 1);
      const bandGroup = Math.floor((rowIndex - bandStartRow) / rowCycle) % 2;
      push(
        bandGroup === 0 ? entry.band1HBorders : entry.band2HBorders,
        true,
        true,
        isLeft,
        isRight
      );
    }
  }
  if (tableData.bandedColumns) {
    const colStart = tableData.firstCol ? 1 : 0;
    const colEnd = tableData.lastCol ? columnCount - 1 : columnCount;
    if (cellIndex >= colStart && cellIndex < colEnd) {
      const colCycle = Math.max(tableData.bandColCycle ?? 1, 1);
      const colGroup = Math.floor((cellIndex - colStart) / colCycle) % 2;
      push(colGroup === 0 ? entry.band1VBorders : entry.band2VBorders, isTop, isBottom, true, true);
    }
  }
  const atTop = Boolean(tableData.firstRowHeader) && isTop;
  const atBottom = Boolean(tableData.lastRow) && isBottom;
  const atLeft = Boolean(tableData.firstCol) && isLeft;
  const atRight = Boolean(tableData.lastCol) && isRight;
  if (atRight) {
    push(entry.lastColBorders, isTop, isBottom, true, true);
  }
  if (atLeft) {
    push(entry.firstColBorders, isTop, isBottom, true, true);
  }
  if (atBottom) {
    push(entry.lastRowBorders, true, true, isLeft, isRight);
  }
  if (atBottom && atRight) {
    push(entry.seCellBorders, true, true, true, true);
  }
  if (atBottom && atLeft) {
    push(entry.swCellBorders, true, true, true, true);
  }
  if (atTop) {
    push(entry.firstRowBorders, true, true, isLeft, isRight);
  }
  if (atTop && atRight) {
    push(entry.neCellBorders, true, true, true, true);
  }
  if (atTop && atLeft) {
    push(entry.nwCellBorders, true, true, true, true);
  }
  return sections2;
}
function collectLayers(entry, tableData, pos) {
  const layers = [];
  for (const section of collectSections(entry, tableData, pos)) {
    layers.push(
      edgesFromSection(
        section.borders,
        section.regionTop,
        section.regionBottom,
        section.regionLeft,
        section.regionRight
      )
    );
  }
  return layers.filter((layer) => layer !== void 0);
}
function resolveCellBorderCss(entry, tableData, pos, resolve2) {
  if (!entry) {
    return void 0;
  }
  const layers = collectLayers(entry, tableData, pos);
  if (layers.length === 0) {
    return void 0;
  }
  const pick = (edge) => {
    let winner;
    for (const layer of layers) {
      if (layer[edge]) {
        winner = layer[edge];
      }
    }
    return winner;
  };
  const css = {};
  let applied = false;
  const edges = ["top", "bottom", "left", "right"];
  for (const edge of edges) {
    const value = borderToCss(pick(edge), resolve2);
    if (value) {
      const key = `border${edge[0].toUpperCase()}${edge.slice(1)}`;
      css[key] = value;
      applied = true;
    }
  }
  return applied ? css : void 0;
}
function resolveStyleDiagonalBorders(entry, tableData, pos, resolve2) {
  if (!entry) {
    return void 0;
  }
  const sections2 = collectSections(entry, tableData, pos);
  if (sections2.length === 0) {
    return void 0;
  }
  let tl2br;
  let tr2bl;
  for (const section of sections2) {
    if (section.borders.tl2br) {
      tl2br = section.borders.tl2br;
    }
    if (section.borders.tr2bl) {
      tr2bl = section.borders.tr2bl;
    }
  }
  const info = {};
  let applied = false;
  if (tl2br && !tl2br.noFill && !isLineRefOnly(tl2br)) {
    info.diagDownColor = tl2br.color ?? resolve2(tl2br.fill) ?? "#000000";
    info.diagDownWidth = tl2br.width ?? 1;
    applied = true;
  }
  if (tr2bl && !tr2bl.noFill && !isLineRefOnly(tr2bl)) {
    info.diagUpColor = tr2bl.color ?? resolve2(tr2bl.fill) ?? "#000000";
    info.diagUpWidth = tr2bl.width ?? 1;
    applied = true;
  }
  return applied ? info : void 0;
}

// src/pptx/render/table-resize.ts
var MIN_COLUMN_PROPORTION = 0.03;
var MIN_ROW_HEIGHT = 16;
var DEFAULT_ROW_HEIGHT = 32;
var MIN_COLUMN_WIDTH_FRACTION = 0.05;
function getTableResizeScale(renderedSize, layoutSize) {
  const scale = renderedSize / layoutSize;
  return Number.isFinite(scale) && scale > 0 ? scale : 1;
}
function computeColumnBoundaries(columnWidths, rtl = false) {
  const result = [];
  let cumulative = 0;
  for (let i = 0; i < columnWidths.length - 1; i++) {
    cumulative += columnWidths[i];
    result.push((rtl ? 1 - cumulative : cumulative) * 100);
  }
  return result;
}
function computeResizedColumnWidths(initialWidths, index, deltaProportion, rtl = false) {
  if (index < 0 || index + 1 >= initialWidths.length) {
    return initialWidths;
  }
  const delta = rtl ? -deltaProportion : deltaProportion;
  const newWidths = [...initialWidths];
  newWidths[index] = Math.max(MIN_COLUMN_PROPORTION, initialWidths[index] + delta);
  newWidths[index + 1] = Math.max(MIN_COLUMN_PROPORTION, initialWidths[index + 1] - delta);
  const sum = newWidths.reduce((a, b) => a + b, 0);
  if (sum <= 0) {
    return initialWidths;
  }
  return newWidths.map((w) => w / sum);
}
function computeResizedRowHeight(initialRowHeight, deltaY) {
  return Math.round(Math.max(MIN_ROW_HEIGHT, initialRowHeight + deltaY));
}
function redistributeColumnWidth(widths, index, newFraction) {
  const oldFraction = widths[index];
  if (oldFraction === void 0) {
    return widths;
  }
  const diff = newFraction - oldFraction;
  const next = [...widths];
  next[index] = newFraction;
  const othersTotal = 1 - oldFraction;
  if (othersTotal > 0) {
    for (let j = 0; j < next.length; j++) {
      if (j !== index) {
        next[j] = Math.max(MIN_COLUMN_WIDTH_FRACTION, widths[j] - diff * (widths[j] / othersTotal));
      }
    }
  }
  const sum = next.reduce((a, b) => a + b, 0);
  return sum > 0 ? next.map((w) => w / sum) : next;
}
function evenColumnWidths(count) {
  if (count <= 0) {
    return [];
  }
  return Array.from({ length: count }, () => 1 / count);
}
function evenRowHeights(rows) {
  const count = rows.length;
  if (count === 0) {
    return rows;
  }
  const avg = Math.round(rows.reduce((s, r) => s + (r.height ?? DEFAULT_ROW_HEIGHT), 0) / count);
  return rows.map((r) => ({ ...r, height: avg }));
}

// src/pptx/render/inspector/element-geometry-fields.ts
var MIN_ELEMENT_SIZE = 1;
function geometryField(id, labelKey, min) {
  const field = {
    id,
    kind: "number",
    labelKey,
    decimals: 0,
    testId: `geometry-${id}`,
    read: (el) => el[id] ?? 0,
    write: (_el, v) => ({ [id]: Number(v) })
  };
  if (min !== void 0) field.min = min;
  return field;
}
var ELEMENT_GEOMETRY_SECTION = {
  id: "geometry",
  fields: [
    geometryField("x", "pptx.inspector.x"),
    geometryField("y", "pptx.inspector.y"),
    geometryField("width", "pptx.inspector.w", MIN_ELEMENT_SIZE),
    geometryField("height", "pptx.inspector.h", MIN_ELEMENT_SIZE),
    geometryField("rotation", "pptx.inspector.rotation")
  ]
};
var ELEMENT_GEOMETRY_SECTIONS = [
  ELEMENT_GEOMETRY_SECTION
];
var ZOOM_OPTION_FIELDS = [
  {
    id: "zoomReturn",
    kind: "toggle",
    labelKey: "pptx.graphic.zoomReturn",
    read: (zoom) => zoom.returnToParent !== false,
    write: (_zoom, value) => ({ returnToParent: value === true })
  },
  {
    id: "zoomTransparent",
    kind: "toggle",
    labelKey: "pptx.graphic.zoomTransparent",
    read: (zoom) => zoom.zoomShowBackground === false,
    write: (_zoom, value) => ({ zoomShowBackground: value !== true })
  },
  {
    id: "zoomDuration",
    kind: "number",
    labelKey: "pptx.transition.duration",
    min: 0,
    max: 6e4,
    decimals: 0,
    read: (zoom) => zoom.transitionDurationMs ?? 0,
    write: (_zoom, value) => ({ transitionDurationMs: Number(value) })
  }
];
var ZOOM_OPTIONS_SECTION = {
  id: "zoomOptions",
  labelKey: "pptx.graphic.zoomOptions",
  fields: ZOOM_OPTION_FIELDS
};
var ZOOM_GEOMETRY_SECTIONS = [
  ELEMENT_GEOMETRY_SECTION,
  ZOOM_OPTIONS_SECTION
];
function summaryTileSections(targets) {
  return targets.map((target2, index) => ({
    id: `zoomTile-${index}`,
    label: target2.title?.trim() || `#${target2.targetSlideIndex + 1}`,
    fields: ZOOM_OPTION_FIELDS.map((field) => ({
      ...field,
      read: (zoom) => field.read(zoom.summaryTargets?.[index] ?? {}),
      write: (zoom, value) => ({
        summaryTargets: zoom.summaryTargets?.map(
          (tile12, tileIndex) => tileIndex === index ? { ...tile12, ...field.write(tile12, value) } : tile12
        )
      })
    }))
  }));
}
function sizePositionSections(element) {
  if (element?.type !== "zoom") return ELEMENT_GEOMETRY_SECTIONS;
  return element.zoomType === "summary" ? [...ELEMENT_GEOMETRY_SECTIONS, ...summaryTileSections(element.summaryTargets ?? [])] : ZOOM_GEOMETRY_SECTIONS;
}
var ALT_TEXT_ELEMENT_TYPES = /* @__PURE__ */ new Set([
  "image",
  "picture",
  "table",
  "chart",
  "smartArt",
  "ole",
  "media",
  "text",
  "shape",
  "connector"
]);
var TITLE_ELEMENT_TYPES = /* @__PURE__ */ new Set([
  "table",
  "chart",
  "smartArt",
  "ole",
  "media",
  "text",
  "shape",
  "connector"
]);
function supportsAltTextField(type) {
  return ALT_TEXT_ELEMENT_TYPES.has(type);
}
function supportsTitleField(type) {
  return TITLE_ELEMENT_TYPES.has(type);
}
function readStringField(element, field) {
  const value = element[field];
  return typeof value === "string" ? value : "";
}
function getNonVisualDescriptionFields(element) {
  const showAltText = supportsAltTextField(element.type);
  const showTitle = supportsTitleField(element.type);
  return {
    showAltText,
    showTitle,
    altText: showAltText ? readStringField(element, "altText") : "",
    title: showTitle ? readStringField(element, "title") : ""
  };
}
function shouldShowAccessibilitySection(element) {
  if (pptx.isImageLikeElement(element)) {
    return false;
  }
  const fields = getNonVisualDescriptionFields(element);
  return fields.showAltText || fields.showTitle;
}

// src/pptx/render/image-artistic-presets.ts
var ARTISTIC_EFFECTS = [
  ["none", "pptx.image.effectNone", ""],
  ["blur", "pptx.image.effectBlur", "blur(4px)"],
  ["grayscale", "pptx.image.effectGrayscale", "grayscale(100%)"],
  ["sepia", "pptx.image.effectSepia", "sepia(100%)"],
  [
    "pencilSketch",
    "pptx.image.effectPencilSketch",
    "grayscale(100%) contrast(150%) brightness(80%)"
  ],
  ["lineDrawing", "pptx.image.effectLineDrawing", "grayscale(100%) contrast(150%)"],
  ["watercolorSponge", "pptx.image.effectWatercolor", "saturate(150%) blur(1px)"],
  ["paintStrokes", "pptx.image.effectPaintStrokes", "blur(3px) saturate(140%)"],
  ["glow_edges", "pptx.image.effectGlowEdges", "contrast(180%) invert(5%) brightness(110%)"],
  ["glowDiffused", "pptx.image.effectGlowDiffused", "blur(3px) brightness(120%)"],
  ["cement", "pptx.image.effectCement", "contrast(200%) brightness(60%)"],
  ["photocopy", "pptx.image.effectPhotocopy", "grayscale(100%) contrast(200%) brightness(120%)"],
  ["filmGrain", "pptx.image.effectFilmGrain", "contrast(110%) brightness(105%)"],
  ["mosaic", "pptx.image.effectMosaic", "blur(8px) contrast(105%)"],
  ["chalkSketch", "pptx.image.effectChalk", "grayscale(80%) contrast(140%) brightness(110%)"],
  ["marker", "pptx.image.effectMarker", "contrast(130%) saturate(130%)"],
  ["cutout", "pptx.image.effectCutout", "contrast(300%) brightness(120%)"],
  ["pastelsSmooth", "pptx.image.effectPastels", "blur(4px) saturate(120%)"],
  ["paint", "pptx.image.effectPaint", "blur(3px) saturate(160%) contrast(110%)"],
  ["plasticWrap", "pptx.image.effectPlasticWrap", "contrast(150%) brightness(115%) saturate(80%)"],
  ["lightScreen", "pptx.image.effectLightScreen", "brightness(130%) contrast(80%)"],
  ["sharpen", "pptx.image.effectSharpen", "contrast(160%) brightness(105%)"],
  ["texturizer", "pptx.image.effectTexturizer", "contrast(110%) brightness(105%)"],
  ["crisscrossEtching", "pptx.image.effectCrisscross", "grayscale(60%) contrast(120%)"]
];

// src/pptx/render/text-warp-presets.ts
var TEXT_WARP_PRESETS = [
  { value: "textNoShape", label: "No Transform", labelKey: "pptx.textWarp.preset.noShape" },
  { value: "textPlain", label: "Plain", labelKey: "pptx.textWarp.preset.plain" },
  { value: "textArchUp", label: "Arch Up", labelKey: "pptx.textWarp.preset.archUp" },
  { value: "textArchDown", label: "Arch Down", labelKey: "pptx.textWarp.preset.archDown" },
  { value: "textCircle", label: "Circle", labelKey: "pptx.textWarp.preset.circle" },
  { value: "textButton", label: "Button", labelKey: "pptx.textWarp.preset.button" },
  { value: "textCurveUp", label: "Curve Up", labelKey: "pptx.textWarp.preset.curveUp" },
  { value: "textCurveDown", label: "Curve Down", labelKey: "pptx.textWarp.preset.curveDown" },
  { value: "textCanUp", label: "Can Up", labelKey: "pptx.textWarp.preset.canUp" },
  { value: "textCanDown", label: "Can Down", labelKey: "pptx.textWarp.preset.canDown" },
  { value: "textWave1", label: "Wave 1", labelKey: "pptx.textWarp.preset.wave1" },
  { value: "textWave2", label: "Wave 2", labelKey: "pptx.textWarp.preset.wave2" },
  { value: "textWave4", label: "Wave 4", labelKey: "pptx.textWarp.preset.wave4" },
  { value: "textDoubleWave1", label: "Double Wave", labelKey: "pptx.textWarp.preset.doubleWave1" },
  { value: "textInflate", label: "Inflate", labelKey: "pptx.textWarp.preset.inflate" },
  { value: "textDeflate", label: "Deflate", labelKey: "pptx.textWarp.preset.deflate" },
  {
    value: "textInflateBottom",
    label: "Inflate Bottom",
    labelKey: "pptx.textWarp.preset.inflateBottom"
  },
  { value: "textInflateTop", label: "Inflate Top", labelKey: "pptx.textWarp.preset.inflateTop" },
  {
    value: "textDeflateBottom",
    label: "Deflate Bottom",
    labelKey: "pptx.textWarp.preset.deflateBottom"
  },
  { value: "textDeflateTop", label: "Deflate Top", labelKey: "pptx.textWarp.preset.deflateTop" },
  { value: "textFadeUp", label: "Fade Up", labelKey: "pptx.textWarp.preset.fadeUp" },
  { value: "textFadeDown", label: "Fade Down", labelKey: "pptx.textWarp.preset.fadeDown" },
  { value: "textFadeLeft", label: "Fade Left", labelKey: "pptx.textWarp.preset.fadeLeft" },
  { value: "textFadeRight", label: "Fade Right", labelKey: "pptx.textWarp.preset.fadeRight" },
  { value: "textSlantUp", label: "Slant Up", labelKey: "pptx.textWarp.preset.slantUp" },
  { value: "textSlantDown", label: "Slant Down", labelKey: "pptx.textWarp.preset.slantDown" },
  { value: "textCascadeUp", label: "Cascade Up", labelKey: "pptx.textWarp.preset.cascadeUp" },
  { value: "textCascadeDown", label: "Cascade Down", labelKey: "pptx.textWarp.preset.cascadeDown" },
  { value: "textTriangle", label: "Triangle", labelKey: "pptx.textWarp.preset.triangle" },
  {
    value: "textTriangleInverted",
    label: "Triangle Inverted",
    labelKey: "pptx.textWarp.preset.triangleInverted"
  },
  { value: "textChevron", label: "Chevron", labelKey: "pptx.textWarp.preset.chevron" },
  {
    value: "textChevronInverted",
    label: "Chevron Inverted",
    labelKey: "pptx.textWarp.preset.chevronInverted"
  },
  { value: "textRingInside", label: "Ring Inside", labelKey: "pptx.textWarp.preset.ringInside" },
  { value: "textRingOutside", label: "Ring Outside", labelKey: "pptx.textWarp.preset.ringOutside" },
  { value: "textStop", label: "Stop", labelKey: "pptx.textWarp.preset.stop" },
  { value: "textArchUpPour", label: "Arch Up Pour", labelKey: "pptx.textWarp.preset.archUpPour" },
  {
    value: "textArchDownPour",
    label: "Arch Down Pour",
    labelKey: "pptx.textWarp.preset.archDownPour"
  },
  { value: "textCirclePour", label: "Circle Pour", labelKey: "pptx.textWarp.preset.circlePour" },
  { value: "textButtonPour", label: "Button Pour", labelKey: "pptx.textWarp.preset.buttonPour" }
];
function warpPreviewPath(preset) {
  const w = 40;
  const h = 20;
  switch (preset) {
    case "textNoShape":
    case "textPlain":
      return `M 2,${h / 2} L ${w - 2},${h / 2}`;
    case "textArchUp":
    case "textArchUpPour":
      return `M 2,${h - 2} A ${w / 2 - 2},${h - 4} 0 0,1 ${w - 2},${h - 2}`;
    case "textArchDown":
    case "textArchDownPour":
      return `M 2,2 A ${w / 2 - 2},${h - 4} 0 0,0 ${w - 2},2`;
    case "textCircle":
    case "textCirclePour":
      return `M ${w / 2},2 A ${w / 2 - 2},${h / 2 - 2} 0 1,1 ${w / 2},${h - 2} A ${w / 2 - 2},${h / 2 - 2} 0 1,1 ${w / 2},2`;
    case "textButton":
    case "textButtonPour":
      return `M 2,${h / 2} Q ${w / 2},2 ${w - 2},${h / 2}`;
    case "textCurveUp":
      return `M 2,${h - 4} Q ${w / 2},2 ${w - 2},${h - 4}`;
    case "textCurveDown":
      return `M 2,4 Q ${w / 2},${h - 2} ${w - 2},4`;
    case "textWave1":
      return `M 2,${h / 2} C ${w / 3},${h / 2 - 6} ${2 * w / 3},${h / 2 + 6} ${w - 2},${h / 2}`;
    case "textWave2":
      return `M 2,${h / 2} C ${w / 3},${h / 2 + 6} ${2 * w / 3},${h / 2 - 6} ${w - 2},${h / 2}`;
    case "textWave4":
    case "textDoubleWave1":
      return `M 2,${h / 2} C ${w / 4},${h / 2 - 5} ${w / 2},${h / 2 + 5} ${w / 2},${h / 2} C ${w / 2},${h / 2 - 5} ${3 * w / 4},${h / 2 + 5} ${w - 2},${h / 2}`;
    case "textInflate":
    case "textInflateBottom":
    case "textInflateTop":
      return `M 2,${h / 2} Q ${w / 2},2 ${w - 2},${h / 2}`;
    case "textDeflate":
    case "textDeflateBottom":
    case "textDeflateTop":
      return `M 2,${h / 2} Q ${w / 2},${h - 2} ${w - 2},${h / 2}`;
    case "textSlantUp":
      return `M 2,${h - 4} L ${w - 2},4`;
    case "textSlantDown":
      return `M 2,4 L ${w - 2},${h - 4}`;
    case "textCascadeUp":
      return `M 2,${h - 4} L ${w - 2},4`;
    case "textCascadeDown":
      return `M 2,4 L ${w - 2},${h - 4}`;
    case "textFadeUp":
      return `M ${w / 4},${h - 2} L ${w / 2},2 L ${3 * w / 4},${h - 2}`;
    case "textFadeDown":
      return `M ${w / 4},2 L ${w / 2},${h - 2} L ${3 * w / 4},2`;
    case "textFadeLeft":
      return `M 2,${h / 2} L ${w - 2},2 L ${w - 2},${h - 2} Z`;
    case "textFadeRight":
      return `M 2,2 L ${w - 2},${h / 2} L 2,${h - 2} Z`;
    case "textTriangle":
    case "textTriangleInverted":
      return `M ${w / 2},2 L ${w - 2},${h - 2} L 2,${h - 2} Z`;
    case "textChevron":
    case "textChevronInverted":
      return `M 2,2 L ${w / 2},${h - 2} L ${w - 2},2`;
    case "textRingInside":
    case "textRingOutside":
      return `M ${w / 2},2 A ${w / 2 - 2},${h / 2 - 2} 0 1,1 ${w / 2},${h - 2} A ${w / 2 - 2},${h / 2 - 2} 0 1,1 ${w / 2},2`;
    case "textStop":
      return `M ${w * 0.2},2 L ${w * 0.8},2 L ${w - 2},${h * 0.3} L ${w - 2},${h * 0.7} L ${w * 0.8},${h - 2} L ${w * 0.2},${h - 2} L 2,${h * 0.7} L 2,${h * 0.3} Z`;
    case "textCanUp":
    case "textCanDown":
      return `M 2,${h - 2} A ${w / 2 - 2},4 0 0,1 ${w - 2},${h - 2}`;
    default:
      return `M 2,${h / 2} L ${w - 2},${h / 2}`;
  }
}
function quickStyleSwatchCss(quickStyle) {
  const { style } = quickStyle;
  return {
    background: style.fillGradient || style.fillColor || "transparent",
    boxShadow: style.shadowColor ? `${style.shadowOffsetX ?? 2}px ${style.shadowOffsetY ?? 2}px ${style.shadowBlur ?? 4}px ${color.colorWithOpacity(style.shadowColor, style.shadowOpacity)}` : void 0,
    border: style.strokeColor ? `${style.strokeWidth ?? 1}px solid ${style.strokeColor}` : void 0
  };
}
function quickStyleSwatchStyleAttr(quickStyle) {
  const css = quickStyleSwatchCss(quickStyle);
  const parts = [`background:${css.background}`];
  if (css.boxShadow) {
    parts.push(`box-shadow:${css.boxShadow}`);
  }
  if (css.border) {
    parts.push(`border:${css.border}`);
  }
  return parts.join(";");
}
function shapeQuickStylePatch(el, style) {
  const base = pptx.hasShapeProperties(el) ? el.shapeStyle ?? {} : {};
  return { shapeStyle: { ...base, ...style } };
}
function shapeQuickStyleLabel(quickStyle, translate) {
  return i18n.translateOr(translate, quickStyle.labelKey, quickStyle.name);
}
var SHAPE_QUICK_STYLES = [
  // Row 1: Solid fills (theme-inspired palette)
  {
    name: "Blue Fill",
    labelKey: "pptx.shape.quickStylePreset.blueFill",
    style: { fillMode: "solid", fillColor: "#4472C4", strokeColor: "#2F5597", strokeWidth: 1 }
  },
  {
    name: "Orange Fill",
    labelKey: "pptx.shape.quickStylePreset.orangeFill",
    style: { fillMode: "solid", fillColor: "#ED7D31", strokeColor: "#C55A11", strokeWidth: 1 }
  },
  {
    name: "Grey Fill",
    labelKey: "pptx.shape.quickStylePreset.greyFill",
    style: { fillMode: "solid", fillColor: "#A5A5A5", strokeColor: "#7F7F7F", strokeWidth: 1 }
  },
  {
    name: "Gold Fill",
    labelKey: "pptx.shape.quickStylePreset.goldFill",
    style: { fillMode: "solid", fillColor: "#FFC000", strokeColor: "#BF9000", strokeWidth: 1 }
  },
  {
    name: "Green Fill",
    labelKey: "pptx.shape.quickStylePreset.greenFill",
    style: { fillMode: "solid", fillColor: "#70AD47", strokeColor: "#548235", strokeWidth: 1 }
  },
  {
    name: "Teal Fill",
    labelKey: "pptx.shape.quickStylePreset.tealFill",
    style: { fillMode: "solid", fillColor: "#5B9BD5", strokeColor: "#2E75B6", strokeWidth: 1 }
  },
  // Row 2: Outline-only styles
  {
    name: "Blue Outline",
    labelKey: "pptx.shape.quickStylePreset.blueOutline",
    style: { fillMode: "none", fillColor: "transparent", strokeColor: "#4472C4", strokeWidth: 2 }
  },
  {
    name: "Orange Outline",
    labelKey: "pptx.shape.quickStylePreset.orangeOutline",
    style: { fillMode: "none", fillColor: "transparent", strokeColor: "#ED7D31", strokeWidth: 2 }
  },
  {
    name: "Grey Outline",
    labelKey: "pptx.shape.quickStylePreset.greyOutline",
    style: { fillMode: "none", fillColor: "transparent", strokeColor: "#A5A5A5", strokeWidth: 2 }
  },
  {
    name: "Gold Outline",
    labelKey: "pptx.shape.quickStylePreset.goldOutline",
    style: { fillMode: "none", fillColor: "transparent", strokeColor: "#FFC000", strokeWidth: 2 }
  },
  {
    name: "Green Outline",
    labelKey: "pptx.shape.quickStylePreset.greenOutline",
    style: { fillMode: "none", fillColor: "transparent", strokeColor: "#70AD47", strokeWidth: 2 }
  },
  {
    name: "Teal Outline",
    labelKey: "pptx.shape.quickStylePreset.tealOutline",
    style: { fillMode: "none", fillColor: "transparent", strokeColor: "#5B9BD5", strokeWidth: 2 }
  },
  // Row 3: Fills with shadow
  {
    name: "Blue Shadow",
    labelKey: "pptx.shape.quickStylePreset.blueShadow",
    style: {
      fillMode: "solid",
      fillColor: "#4472C4",
      strokeWidth: 0,
      shadowColor: "#000000",
      shadowOpacity: 0.35,
      shadowBlur: 6,
      shadowOffsetX: 2,
      shadowOffsetY: 2
    }
  },
  {
    name: "Orange Shadow",
    labelKey: "pptx.shape.quickStylePreset.orangeShadow",
    style: {
      fillMode: "solid",
      fillColor: "#ED7D31",
      strokeWidth: 0,
      shadowColor: "#000000",
      shadowOpacity: 0.35,
      shadowBlur: 6,
      shadowOffsetX: 2,
      shadowOffsetY: 2
    }
  },
  {
    name: "Dark Fill",
    labelKey: "pptx.shape.quickStylePreset.darkFill",
    style: {
      fillMode: "solid",
      fillColor: "#2F5597",
      strokeWidth: 0,
      shadowColor: "#000000",
      shadowOpacity: 0.4,
      shadowBlur: 8,
      shadowOffsetX: 3,
      shadowOffsetY: 3
    }
  },
  {
    name: "Dark Orange",
    labelKey: "pptx.shape.quickStylePreset.darkOrange",
    style: {
      fillMode: "solid",
      fillColor: "#C55A11",
      strokeWidth: 0,
      shadowColor: "#000000",
      shadowOpacity: 0.4,
      shadowBlur: 8,
      shadowOffsetX: 3,
      shadowOffsetY: 3
    }
  },
  {
    name: "Dark Green",
    labelKey: "pptx.shape.quickStylePreset.darkGreen",
    style: {
      fillMode: "solid",
      fillColor: "#548235",
      strokeWidth: 0,
      shadowColor: "#000000",
      shadowOpacity: 0.4,
      shadowBlur: 8,
      shadowOffsetX: 3,
      shadowOffsetY: 3
    }
  },
  {
    name: "White Fill",
    labelKey: "pptx.shape.quickStylePreset.whiteFill",
    style: {
      fillMode: "solid",
      fillColor: "#FFFFFF",
      strokeColor: "#D9D9D9",
      strokeWidth: 1,
      shadowColor: "#000000",
      shadowOpacity: 0.2,
      shadowBlur: 4,
      shadowOffsetX: 1,
      shadowOffsetY: 1
    }
  }
];

// src/ribbon/shape-thumbnail-path.ts
var SHAPE_THUMB_VIEW_BOX = "-1 -1 20 20";
var paths = /* @__PURE__ */ new Map();
function shapeThumbnailPathWith(evaluate, preset) {
  const cached = paths.get(preset);
  if (cached !== void 0) return cached;
  const path = evaluate(preset, 18, 18)?.svgPath ?? "";
  paths.set(preset, path);
  return path;
}
function shapeThumbnailPath(preset) {
  return shapeThumbnailPathWith(geometry.evaluatePresetShape, preset);
}

// src/pptx/render/edit-points/edit-points-bezier.ts
function lerp(a, b, t) {
  return { x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t };
}
function cubicPointAt(c, t) {
  const u = 1 - t;
  const a = u * u * u;
  const b = 3 * u * u * t;
  const d = 3 * u * t * t;
  const e = t * t * t;
  return {
    x: a * c.p0.x + b * c.p1.x + d * c.p2.x + e * c.p3.x,
    y: a * c.p0.y + b * c.p1.y + d * c.p2.y + e * c.p3.y
  };
}
function splitCubic(c, t) {
  const p01 = lerp(c.p0, c.p1, t);
  const p12 = lerp(c.p1, c.p2, t);
  const p23 = lerp(c.p2, c.p3, t);
  const p012 = lerp(p01, p12, t);
  const p123 = lerp(p12, p23, t);
  const mid = lerp(p012, p123, t);
  return [
    { p0: c.p0, p1: p01, p2: p012, p3: mid },
    { p0: mid, p1: p123, p2: p23, p3: c.p3 }
  ];
}
function extremaParams(a, b, c, d) {
  const qa = -a + 3 * b - 3 * c + d;
  const qb = 2 * (a - 2 * b + c);
  const qc = b - a;
  const out = [];
  if (Math.abs(qa) < 1e-12) {
    if (Math.abs(qb) > 1e-12) {
      out.push(-qc / qb);
    }
  } else {
    const disc = qb * qb - 4 * qa * qc;
    if (disc >= 0) {
      const root = Math.sqrt(disc);
      out.push((-qb + root) / (2 * qa), (-qb - root) / (2 * qa));
    }
  }
  return out.filter((t) => t > 0 && t < 1);
}
function cubicBounds(c) {
  const ts = [
    0,
    1,
    ...extremaParams(c.p0.x, c.p1.x, c.p2.x, c.p3.x),
    ...extremaParams(c.p0.y, c.p1.y, c.p2.y, c.p3.y)
  ];
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const t of ts) {
    const p = cubicPointAt(c, t);
    minX = Math.min(minX, p.x);
    minY = Math.min(minY, p.y);
    maxX = Math.max(maxX, p.x);
    maxY = Math.max(maxY, p.y);
  }
  return { minX, minY, maxX, maxY };
}
function nearestCubicParam(c, target2) {
  const dist = (t) => {
    const p = cubicPointAt(c, t);
    return (p.x - target2.x) ** 2 + (p.y - target2.y) ** 2;
  };
  const samples = 32;
  let best = 0;
  let bestDist = Infinity;
  for (let i = 0; i <= samples; i++) {
    const t = i / samples;
    const d = dist(t);
    if (d < bestDist) {
      bestDist = d;
      best = t;
    }
  }
  let step = 1 / samples;
  for (let round4 = 0; round4 < 12; round4++) {
    step /= 2;
    for (const t of [best - step, best + step]) {
      if (t >= 0 && t <= 1) {
        const d = dist(t);
        if (d < bestDist) {
          bestDist = d;
          best = t;
        }
      }
    }
  }
  return best;
}
function nearestLineParam(a, b, target2) {
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const len = dx * dx + dy * dy;
  if (len === 0) {
    return 0;
  }
  return Math.min(1, Math.max(0, ((target2.x - a.x) * dx + (target2.y - a.y) * dy) / len));
}
function quadToCubicControls(p0, q, p2) {
  return {
    c1: { x: p0.x + 2 / 3 * (q.x - p0.x), y: p0.y + 2 / 3 * (q.y - p0.y) },
    c2: { x: p2.x + 2 / 3 * (q.x - p2.x), y: p2.y + 2 / 3 * (q.y - p2.y) }
  };
}
function ellipseArcToCubics(cx, cy, rx, ry, startRad, sweepRad) {
  if (rx <= 0 || ry <= 0 || sweepRad === 0 || !Number.isFinite(sweepRad)) {
    return [];
  }
  const pieces = Math.max(1, Math.ceil(Math.abs(sweepRad) / (Math.PI / 2) - 1e-9));
  const delta = sweepRad / pieces;
  const k = 4 / 3 * Math.tan(delta / 4);
  const out = [];
  let a = startRad;
  for (let i = 0; i < pieces; i++) {
    const b = a + delta;
    const cosA = Math.cos(a);
    const sinA = Math.sin(a);
    const cosB = Math.cos(b);
    const sinB = Math.sin(b);
    out.push({
      c1: { x: cx + rx * (cosA - k * sinA), y: cy + ry * (sinA + k * cosA) },
      c2: { x: cx + rx * (cosB + k * sinB), y: cy + ry * (sinB - k * cosB) },
      end: { x: cx + rx * cosB, y: cy + ry * sinB }
    });
    a = b;
  }
  return out;
}
function svgArcToCubics(from, rxIn, ryIn, xAxisRotationDeg, largeArc, sweep, to) {
  if (from.x === to.x && from.y === to.y) {
    return [];
  }
  let rx = Math.abs(rxIn);
  let ry = Math.abs(ryIn);
  if (rx === 0 || ry === 0) {
    return [{ c1: from, c2: to, end: to }];
  }
  const phi = xAxisRotationDeg * Math.PI / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);
  const dx = (from.x - to.x) / 2;
  const dy = (from.y - to.y) / 2;
  const x1p = cosPhi * dx + sinPhi * dy;
  const y1p = -sinPhi * dx + cosPhi * dy;
  const lambda = x1p * x1p / (rx * rx) + y1p * y1p / (ry * ry);
  if (lambda > 1) {
    const s = Math.sqrt(lambda);
    rx *= s;
    ry *= s;
  }
  const num10 = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
  const den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
  let coef = den === 0 ? 0 : Math.sqrt(Math.max(0, num10 / den));
  if (largeArc === sweep) {
    coef = -coef;
  }
  const cxp = coef * rx * y1p / ry;
  const cyp = -coef * ry * x1p / rx;
  const cx = cosPhi * cxp - sinPhi * cyp + (from.x + to.x) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (from.y + to.y) / 2;
  const angle = (ux, uy, vx, vy) => Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
  const theta1 = angle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
  let dTheta = angle((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
  if (!sweep && dTheta > 0) {
    dTheta -= 2 * Math.PI;
  } else if (sweep && dTheta < 0) {
    dTheta += 2 * Math.PI;
  }
  const unrotated = ellipseArcToCubics(0, 0, rx, ry, theta1, dTheta);
  const place = (p) => ({
    x: cosPhi * p.x - sinPhi * p.y + cx,
    y: sinPhi * p.x + cosPhi * p.y + cy
  });
  const pieces = unrotated.map((piece) => ({
    c1: place(piece.c1),
    c2: place(piece.c2),
    end: place(piece.end)
  }));
  if (pieces.length > 0) {
    pieces[pieces.length - 1].end = { x: to.x, y: to.y };
  }
  return pieces;
}

// src/pptx/render/edit-points/edit-points-frame.ts
function editFrameFromElement(element) {
  return {
    x: element.x,
    y: element.y,
    width: Math.max(element.width, 0),
    height: Math.max(element.height, 0),
    rotation: Number.isFinite(element.rotation) ? element.rotation ?? 0 : 0,
    flipH: element.flipHorizontal === true,
    flipV: element.flipVertical === true
  };
}
function rotationTrig(frame) {
  const rad = frame.rotation * Math.PI / 180;
  return { cos: Math.cos(rad), sin: Math.sin(rad) };
}
function applyLinear(frame, dx, dy) {
  const fx = frame.flipH ? -dx : dx;
  const fy = frame.flipV ? -dy : dy;
  const { cos, sin } = rotationTrig(frame);
  return { x: fx * cos - fy * sin, y: fx * sin + fy * cos };
}
function applyInverseLinear(frame, dx, dy) {
  const { cos, sin } = rotationTrig(frame);
  const rx = dx * cos + dy * sin;
  const ry = -dx * sin + dy * cos;
  return { x: frame.flipH ? -rx : rx, y: frame.flipV ? -ry : ry };
}
function editLocalToSlide(frame, point) {
  const cx = frame.width / 2;
  const cy = frame.height / 2;
  const v = applyLinear(frame, point.x - cx, point.y - cy);
  return { x: frame.x + cx + v.x, y: frame.y + cy + v.y };
}
function editSlideToLocal(frame, point) {
  const cx = frame.width / 2;
  const cy = frame.height / 2;
  const v = applyInverseLinear(frame, point.x - (frame.x + cx), point.y - (frame.y + cy));
  return { x: cx + v.x, y: cy + v.y };
}
function reanchorEditFrame(frame, bounds) {
  const width = bounds.maxX - bounds.minX;
  const height = bounds.maxY - bounds.minY;
  const shift = applyLinear(
    frame,
    (bounds.minX + bounds.maxX) / 2 - frame.width / 2,
    (bounds.minY + bounds.maxY) / 2 - frame.height / 2
  );
  const centreX = frame.x + frame.width / 2 + shift.x;
  const centreY = frame.y + frame.height / 2 + shift.y;
  return { x: centreX - width / 2, y: centreY - height / 2, width, height };
}

// src/pptx/render/edit-points/edit-points-export.ts
var EDIT_POINTS_PATH_SCALE = 9525;
var MIN_EXTENT_PX = 1;
function editGeometryBounds(geometry) {
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  const grow = (p) => {
    minX = Math.min(minX, p.x);
    minY = Math.min(minY, p.y);
    maxX = Math.max(maxX, p.x);
    maxY = Math.max(maxY, p.y);
  };
  for (const sub of geometry.subpaths) {
    sub.nodes.forEach(grow);
    sub.segments.forEach((seg, i) => {
      if (seg.kind !== "curve") {
        return;
      }
      const b = cubicBounds({
        p0: sub.nodes[i],
        p1: seg.c1,
        p2: seg.c2,
        p3: sub.nodes[(i + 1) % sub.nodes.length]
      });
      grow({ x: b.minX, y: b.minY });
      grow({ x: b.maxX, y: b.maxY });
    });
  }
  if (!Number.isFinite(minX)) {
    return void 0;
  }
  return { minX, minY, maxX, maxY };
}
function fmt(value) {
  return String(Math.round(value * 1e3) / 1e3);
}
function editGeometryToPaths(geometry, ox, oy, width, height, scale = EDIT_POINTS_PATH_SCALE) {
  const pt = (p) => ({
    x: Math.round((p.x - ox) * scale),
    y: Math.round((p.y - oy) * scale)
  });
  const svg = [];
  const pathW = Math.round(width * scale);
  const pathH = Math.round(height * scale);
  const paths2 = geometry.subpaths.map((sub) => {
    const segments = [];
    const start = pt(sub.nodes[0]);
    segments.push({ type: "moveTo", pt: start });
    svg.push(`M ${fmt(start.x)} ${fmt(start.y)}`);
    sub.segments.forEach((seg, i) => {
      if (sub.closed && seg.kind === "line" && i === sub.segments.length - 1) {
        return;
      }
      const end = pt(sub.nodes[(i + 1) % sub.nodes.length]);
      if (seg.kind === "line") {
        segments.push({ type: "lineTo", pt: end });
        svg.push(`L ${fmt(end.x)} ${fmt(end.y)}`);
      } else {
        const c1 = pt(seg.c1);
        const c2 = pt(seg.c2);
        segments.push({ type: "cubicBezTo", pts: [c1, c2, end] });
        svg.push(
          `C ${fmt(c1.x)} ${fmt(c1.y)} ${fmt(c2.x)} ${fmt(c2.y)} ${fmt(end.x)} ${fmt(end.y)}`
        );
      }
    });
    if (sub.closed) {
      segments.push({ type: "close" });
      svg.push("Z");
    }
    return {
      width: pathW,
      height: pathH,
      segments,
      ...sub.fillMode ? { fillMode: sub.fillMode } : {},
      ...sub.stroke !== void 0 ? { stroke: sub.stroke } : {}
    };
  });
  return { paths: paths2, svg: svg.join(" ") };
}
function editGeometryToElementPatch(geometry, frame) {
  const raw = editGeometryBounds(geometry);
  if (!raw || geometry.subpaths.length === 0) {
    return void 0;
  }
  const bounds = { ...raw };
  if (bounds.maxX - bounds.minX < MIN_EXTENT_PX) {
    const mid = (bounds.minX + bounds.maxX) / 2;
    bounds.minX = mid - MIN_EXTENT_PX / 2;
    bounds.maxX = mid + MIN_EXTENT_PX / 2;
  }
  if (bounds.maxY - bounds.minY < MIN_EXTENT_PX) {
    const mid = (bounds.minY + bounds.maxY) / 2;
    bounds.minY = mid - MIN_EXTENT_PX / 2;
    bounds.maxY = mid + MIN_EXTENT_PX / 2;
  }
  const box = reanchorEditFrame(frame, bounds);
  const { paths: paths2, svg } = editGeometryToPaths(
    geometry,
    bounds.minX,
    bounds.minY,
    box.width,
    box.height
  );
  return {
    x: box.x,
    y: box.y,
    width: box.width,
    height: box.height,
    shapeType: "custom",
    shapeAdjustments: void 0,
    pathData: svg,
    pathWidth: paths2[0].width,
    pathHeight: paths2[0].height,
    customGeometryPaths: paths2,
    customGeometryRawData: void 0,
    customGeometryAdjustHandlesXY: void 0,
    customGeometryAdjustHandlesPolar: void 0,
    customGeometryConnectionSites: void 0,
    customGeometryTextRect: geometry.textRect ? {
      l: String(Math.round((geometry.textRect.l - bounds.minX) * EDIT_POINTS_PATH_SCALE)),
      t: String(Math.round((geometry.textRect.t - bounds.minY) * EDIT_POINTS_PATH_SCALE)),
      r: String(Math.round((geometry.textRect.r - bounds.minX) * EDIT_POINTS_PATH_SCALE)),
      b: String(Math.round((geometry.textRect.b - bounds.minY) * EDIT_POINTS_PATH_SCALE))
    } : void 0
  };
}

// src/pptx/render/edit-points/edit-points-pen.ts
var EDIT_POINT_COINCIDENT_EPSILON = 0.01;
function samePoint(a, b) {
  return Math.abs(a.x - b.x) <= EDIT_POINT_COINCIDENT_EPSILON && Math.abs(a.y - b.y) <= EDIT_POINT_COINCIDENT_EPSILON;
}
var EditGeometryPen = class {
  subpaths = [];
  current = null;
  startPoint = { x: 0, y: 0 };
  pen = { x: 0, y: 0 };
  fillMode;
  stroke;
  /** Paint flags applied to every sub-path started from now on. */
  setPaint(fillMode, stroke) {
    this.fillMode = fillMode;
    this.stroke = stroke;
  }
  /** The current pen position. */
  get position() {
    return this.pen;
  }
  moveTo(point) {
    this.current = {
      nodes: [{ x: point.x, y: point.y, type: "corner" }],
      segments: [],
      closed: false,
      ...this.fillMode !== void 0 ? { fillMode: this.fillMode } : {},
      ...this.stroke !== void 0 ? { stroke: this.stroke } : {}
    };
    this.subpaths.push(this.current);
    this.startPoint = { x: point.x, y: point.y };
    this.pen = { x: point.x, y: point.y };
  }
  ensureOpen() {
    if (!this.current || this.current.closed) {
      this.moveTo(this.pen);
    }
    return this.current;
  }
  lineTo(point) {
    this.push({ kind: "line" }, point);
  }
  curveTo(c1, c2, point) {
    this.push({ kind: "curve", c1: { ...c1 }, c2: { ...c2 } }, point);
  }
  push(segment, point) {
    const sub = this.ensureOpen();
    sub.segments.push(segment);
    sub.nodes.push({ x: point.x, y: point.y, type: "corner" });
    this.pen = { x: point.x, y: point.y };
  }
  close() {
    const sub = this.current;
    if (!sub || sub.closed) {
      return;
    }
    const first = sub.nodes[0];
    const last = sub.nodes[sub.nodes.length - 1];
    if (sub.nodes.length > 1 && samePoint(first, last)) {
      sub.nodes.pop();
    } else {
      sub.segments.push({ kind: "line" });
    }
    sub.closed = true;
    this.pen = { ...this.startPoint };
  }
  /** The finished geometry, with lone `moveTo`s dropped and node types inferred. */
  finish() {
    const subpaths = this.subpaths.filter(
      (sub) => sub.nodes.length >= 2 || sub.closed && sub.segments.length > 0
    );
    for (const sub of subpaths) {
      inferNodeTypes(sub);
    }
    return { subpaths };
  }
};
function incomingSegmentIndex(sub, node) {
  if (node > 0) {
    return node - 1;
  }
  return sub.closed ? sub.segments.length - 1 : void 0;
}
function outgoingSegmentIndex(sub, node) {
  if (node < sub.segments.length) {
    return node;
  }
  return void 0;
}
function inferNodeTypes(sub) {
  sub.nodes.forEach((node, index) => {
    node.type = classifyNode(sub, index, node);
  });
}
function classifyNode(sub, index, node) {
  const inIdx = incomingSegmentIndex(sub, index);
  const outIdx = outgoingSegmentIndex(sub, index);
  const inSeg = inIdx === void 0 ? void 0 : sub.segments[inIdx];
  const outSeg = outIdx === void 0 ? void 0 : sub.segments[outIdx];
  if (inSeg?.kind !== "curve" || outSeg?.kind !== "curve") {
    return "corner";
  }
  const ax = inSeg.c2.x - node.x;
  const ay = inSeg.c2.y - node.y;
  const bx = outSeg.c1.x - node.x;
  const by = outSeg.c1.y - node.y;
  const la = Math.hypot(ax, ay);
  const lb = Math.hypot(bx, by);
  if (la < 1e-6 || lb < 1e-6) {
    return "corner";
  }
  const cross = (ax * by - ay * bx) / (la * lb);
  const dot = (ax * bx + ay * by) / (la * lb);
  if (Math.abs(cross) > 0.01 || dot > -0.99) {
    return "corner";
  }
  return Math.abs(la - lb) <= Math.max(0.5, 0.02 * Math.max(la, lb)) ? "smooth" : "straight";
}
var FREEFORM_TOOL_IDS = ["freeformShape", "curve"];
var FREEFORM_TOOL_LABEL_KEYS = {
  freeformShape: "pptx.shapePresets.freeformShape",
  curve: "pptx.shapePresets.curve"
};
var FREEFORM_FREEHAND_TOLERANCE_PX = 1;
var FREEFORM_TOOL_STYLE = {
  fillColor: "#4472c4",
  strokeColor: "#2f528f",
  strokeWidth: 1,
  openStrokeColor: "#4472c4",
  openStrokeWidth: 1.5
};
var SLIDE_FRAME = {
  x: 0,
  y: 0,
  width: 0,
  height: 0,
  rotation: 0,
  flipH: false,
  flipV: false
};
var DEDUPE_PX = 1;
function dedupe(points) {
  const out = [];
  for (const p of points) {
    const last = out[out.length - 1];
    if (last && Math.hypot(p.x - last.x, p.y - last.y) < DEDUPE_PX) {
      if (!p.freehand) {
        last.freehand = false;
      }
      continue;
    }
    out.push({ ...p });
  }
  return out;
}
function simplifyFreeformVertices(points) {
  const input = dedupe(points);
  const out = [];
  let run = [];
  const flush = () => {
    if (run.length > 0) {
      const kept = run.length > 2 ? pptx.douglasPeucker(run, FREEFORM_FREEHAND_TOLERANCE_PX) : run;
      out.push(...kept.slice(out.length > 0 ? 1 : 0).map((p) => ({ x: p.x, y: p.y })));
      run = [];
    }
  };
  for (const p of input) {
    if (p.freehand) {
      if (run.length === 0 && out.length > 0) {
        run.push(out[out.length - 1]);
      }
      run.push({ x: p.x, y: p.y });
    } else {
      flush();
      out.push({ x: p.x, y: p.y });
    }
  }
  flush();
  return out;
}
function catmullRom(p0, p1, p2, p3) {
  return {
    c1: { x: p1.x + (p2.x - p0.x) / 6, y: p1.y + (p2.y - p0.y) / 6 },
    c2: { x: p2.x - (p3.x - p1.x) / 6, y: p2.y - (p3.y - p1.y) / 6 }
  };
}
function buildFreeformToolGeometry(tool, vertices, closed) {
  const points = tool === "curve" ? dedupe(vertices) : simplifyFreeformVertices(vertices);
  if (points.length < 2) {
    return void 0;
  }
  const isClosed = closed && points.length >= 3;
  const pen = new EditGeometryPen();
  pen.moveTo(points[0]);
  if (tool === "freeformShape") {
    for (let i = 1; i < points.length; i++) {
      pen.lineTo(points[i]);
    }
  } else {
    const n = points.length;
    const at = (i) => isClosed ? points[(i + n) % n] : points[Math.max(0, Math.min(n - 1, i))];
    const spans = isClosed ? n : n - 1;
    for (let i = 0; i < spans; i++) {
      const { c1, c2 } = catmullRom(at(i - 1), at(i), at(i + 1), at(i + 2));
      pen.curveTo(c1, c2, at(i + 1));
    }
  }
  if (isClosed) {
    pen.close();
  }
  return pen.finish();
}
function buildFreeformToolElement(tool, vertices, closed, id = pptx.createEditorId("shape")) {
  const geometry = buildFreeformToolGeometry(tool, vertices, closed);
  const patch = geometry ? editGeometryToElementPatch(geometry, SLIDE_FRAME) : void 0;
  if (!geometry || !patch) {
    return void 0;
  }
  const isClosed = geometry.subpaths.every((sub) => sub.closed);
  return {
    ...patch,
    id,
    type: "shape",
    name: tool === "curve" ? "Curve" : "Freeform",
    shapeStyle: isClosed ? {
      fillColor: FREEFORM_TOOL_STYLE.fillColor,
      strokeColor: FREEFORM_TOOL_STYLE.strokeColor,
      strokeWidth: FREEFORM_TOOL_STYLE.strokeWidth
    } : {
      fillColor: "transparent",
      strokeColor: FREEFORM_TOOL_STYLE.openStrokeColor,
      strokeWidth: FREEFORM_TOOL_STYLE.openStrokeWidth
    }
  };
}
var RECENT_SHAPES_KEY = "pptx-ui.shapes.recent";
var RECENT_SHAPES_MAX = 8;
var RECENT_SHAPES_HEADING_KEY = "pptx.shapes.category.recent";
var FREEFORM_ART = {
  freeformShape: "M2 14 L5 4 L9 10 L13 2 L16 8 L15 16 Z",
  curve: "M2 15 C5 0 9 20 16 3",
  scribble: "M2 12 C3 4 5 4 6 10 S9 16 10 9 S13 3 16 7"
};
var FREEFORM_FALLBACK = {
  freeformShape: "Freeform: Shape",
  curve: "Curve",
  scribble: "Freeform: Scribble"
};
var insertToken = (preset) => preset === "straightConnector1" ? "connector" : preset;
function freeformItem(tool) {
  const known = tool !== "scribble";
  return {
    id: `freeform:${tool}`,
    labelKey: known ? FREEFORM_TOOL_LABEL_KEYS[tool] : "pptx.shapes.name.freeformScribble",
    fallback: FREEFORM_FALLBACK[tool] ?? tool,
    path: FREEFORM_ART[tool] ?? "",
    action: known ? { kind: "freeform", value: tool } : { kind: "unsupported" }
  };
}
function presetItem(preset, name) {
  return {
    id: preset,
    labelKey: geometry.shapeGalleryNameKey(preset),
    fallback: name,
    path: shapeThumbnailPath(preset),
    action: preset.startsWith("actionButton") ? { kind: "actionButton", value: preset } : { kind: "shape", value: insertToken(preset) }
  };
}
var CATEGORY_SECTIONS = geometry.SHAPE_GALLERY_CATEGORIES.map(
  (category) => {
    const items = category.shapes.map((shape) => presetItem(shape.preset, shape.name));
    if (category.id === "lines") {
      items.splice(
        4,
        0,
        freeformItem("freeformShape"),
        freeformItem("curve"),
        freeformItem("scribble")
      );
    }
    return {
      id: category.id,
      headingKey: geometry.shapeGalleryCategoryKey(category.id),
      heading: category.name,
      items
    };
  }
);
var ITEMS_BY_ID = new Map(
  CATEGORY_SECTIONS.flatMap((section) => section.items).map((item4) => [item4.id, item4])
);
var SHAPE_GALLERY_ITEMS = [...ITEMS_BY_ID.values()];
function shapeGalleryItem(id) {
  return ITEMS_BY_ID.get(id);
}
function shapeGalleryItemForValue(value) {
  return ITEMS_BY_ID.get(value) ?? ITEMS_BY_ID.get(value === "connector" ? "straightConnector1" : "");
}
function readRecentShapes() {
  try {
    const parsed = JSON.parse(globalThis.localStorage?.getItem(RECENT_SHAPES_KEY) ?? "[]");
    return Array.isArray(parsed) ? parsed.filter((id) => typeof id === "string" && ITEMS_BY_ID.has(id)).slice(0, RECENT_SHAPES_MAX) : [];
  } catch {
    return [];
  }
}
function pushRecentShape(idOrValue) {
  const item4 = shapeGalleryItemForValue(idOrValue);
  if (!item4 || item4.action.kind === "unsupported") {
    return;
  }
  const next = [item4.id, ...readRecentShapes().filter((id) => id !== item4.id)].slice(
    0,
    RECENT_SHAPES_MAX
  );
  try {
    globalThis.localStorage?.setItem(RECENT_SHAPES_KEY, JSON.stringify(next));
  } catch {
  }
}
function shapeGallerySections(recent = readRecentShapes()) {
  const items = recent.map((id) => ITEMS_BY_ID.get(id)).filter((item4) => item4 !== void 0);
  return items.length ? [
    {
      id: "recent",
      headingKey: RECENT_SHAPES_HEADING_KEY,
      heading: "Recently Used Shapes",
      items
    },
    ...CATEGORY_SECTIONS
  ] : CATEGORY_SECTIONS;
}

// src/pptx/render/ribbon-drawing-arrange.ts
var ALIGN = {
  left: ["pptx.ribbon.alignLeft", "Align Left", "home.arrange.align-left"],
  centerH: ["pptx.ribbon.alignCenter", "Align Center", "home.arrange.align-center"],
  right: ["pptx.ribbon.alignRight", "Align Right", "home.arrange.align-right"],
  top: ["pptx.ribbon.alignTop", "Align Top", "home.arrange.align-top"],
  middle: ["pptx.ribbon.alignMiddle", "Align Middle", "home.arrange.align-middle"],
  bottom: ["pptx.ribbon.alignBottom", "Align Bottom", "home.arrange.align-bottom"]
};
var item = (value, labelKey, fallback, control, action, separator = false) => ({
  value,
  labelKey,
  fallback,
  ...action && { action },
  separator,
  attrs: { "data-ribbon-control": control }
});
var legacy = (name) => `home.arrange.${name}`;
var HOME_DRAWING_ARRANGE_ITEMS = [
  item("forward", "pptx.contextMenu.bringForward", "Bring Forward", legacy("bringForward")),
  item("backward", "pptx.contextMenu.sendBackward", "Send Backward", legacy("sendBackward")),
  item("front", "pptx.contextMenu.bringToFront", "Bring to Front", legacy("bringToFront")),
  item("back", "pptx.contextMenu.sendToBack", "Send to Back", legacy("sendToBack")),
  item("group", "pptx.ribbon.group", "Group", legacy("group"), "group", true),
  item("ungroup", "pptx.ribbon.ungroup", "Ungroup", legacy("ungroup"), "ungroup"),
  item(
    "position",
    "pptx.arrange.positionSize",
    "Position & Size",
    "home.drawing.positionSize",
    "position",
    true
  ),
  ...Object.entries(ALIGN).map(
    ([edge, [key, label, id]]) => item(edge, key, label, id, "align", edge === "left")
  ),
  item(
    "distribute-horizontal",
    "pptx.arrange.distributeHorizontal",
    "Distribute Horizontally",
    legacy("distribute-horizontal"),
    "distribute"
  ),
  item(
    "distribute-vertical",
    "pptx.arrange.distributeVertical",
    "Distribute Vertically",
    legacy("distribute-vertical"),
    "distribute"
  ),
  item(
    "rotate-right",
    "pptx.pictureFormat.rotateRight",
    "Rotate Right 90\xB0",
    "home.drawing.rotateRight",
    "rotation",
    true
  ),
  item(
    "rotate-left",
    "pptx.pictureFormat.rotateLeft",
    "Rotate Left 90\xB0",
    "home.drawing.rotateLeft",
    "rotation"
  ),
  item(
    "flip-horizontal",
    "pptx.arrange.flipHorizontally",
    "Flip Horizontally",
    legacy("flipHorizontal"),
    "flip"
  ),
  item(
    "flip-vertical",
    "pptx.arrange.flipVertically",
    "Flip Vertically",
    legacy("flipVertical"),
    "flip"
  ),
  item(
    "selectionPane",
    "pptx.selectionPane.title",
    "Selection Pane",
    "home.drawing.selectionPane",
    "selectionPane",
    true
  )
];
var NEEDS_OBJECT = ["pptx.insert.needsSelection", "Select an object first."];
var LOCKED = ["pptx.arrange.objectLocked", "A selected object is locked."];
var HEADINGS = {
  order: { groupKey: "pptx.arrange.orderObjects", group: "Order Objects" },
  group: { groupKey: "pptx.arrange.groupObjects", group: "Group Objects" },
  position: { groupKey: "pptx.arrange.positionObjects", group: "Position Objects" }
};
function disabledReason(action, input, rotationTarget) {
  if (action === "selectionPane") return;
  if (action === "position") return input.selectedCount === 0 ? NEEDS_OBJECT : void 0;
  if (!input.canEdit) return ["pptx.draw.readOnly", "Editing is unavailable."];
  switch (action) {
    case "group":
      if (input.selectedCount < 2)
        return ["pptx.arrange.needsGroupSelection", "Select two or more objects to group."];
      return input.canGroup ? void 0 : LOCKED;
    case "ungroup":
      if (input.selectedCount !== 1 || input.selectedElement?.type !== "group")
        return ["pptx.arrange.needsUngroupSelection", "Select a grouped object to ungroup."];
      return chunkPOUQZENC_cjs.canInteractWithElement(input.selectedElement, "group") ? void 0 : LOCKED;
    case "distribute":
      return input.selectedCount < 3 ? ["pptx.arrange.needsDistributeSelection", "Select three or more objects to distribute."] : void 0;
    case "rotation":
      if (!rotationTarget)
        return ["pptx.arrange.needsRotateSelection", "Select an object to rotate."];
      return chunkPOUQZENC_cjs.canInteractWithElement(rotationTarget, "rotate") ? void 0 : LOCKED;
    default:
      return input.selectedCount === 0 ? NEEDS_OBJECT : void 0;
  }
}
function drawingArrangeItems(input) {
  const rotationTarget = input?.actions.rotation?.().element;
  return HOME_DRAWING_ARRANGE_ITEMS.filter(
    ({ action }) => !action || Boolean(input?.actions[action])
  ).map(({ action, ...item4 }) => {
    const heading = !action ? "order" : action === "group" || action === "ungroup" ? "group" : "position";
    const row = { ...item4, ...HEADINGS[heading] };
    if (!input) return row;
    const reason = disabledReason(action, input, rotationTarget);
    return reason ? { ...row, disabled: true, descriptionKey: reason[0], description: reason[1] } : row;
  });
}
function runDrawingArrange(value, actions) {
  switch (value) {
    case "left":
    case "centerH":
    case "right":
    case "top":
    case "middle":
    case "bottom":
      actions.align?.(value);
      return true;
    case "distribute-horizontal":
    case "distribute-vertical":
      actions.distribute?.(value === "distribute-horizontal" ? "horizontal" : "vertical");
      return true;
    case "flip-horizontal":
    case "flip-vertical":
      actions.flip?.(value === "flip-horizontal" ? "horizontal" : "vertical");
      return true;
    case "rotate-right":
    case "rotate-left": {
      const target2 = actions.rotation?.();
      const element = target2?.element;
      if (target2 && element && chunkPOUQZENC_cjs.canInteractWithElement(element, "rotate")) {
        target2.patch(element.id, quarterTurnPatch(element, value === "rotate-right"));
      }
      return true;
    }
    case "group":
      actions.group?.();
      return true;
    case "ungroup":
      actions.ungroup?.();
      return true;
    case "position":
      actions.position?.();
      return true;
    case "selectionPane":
      actions.selectionPane?.();
      return true;
    default:
      return false;
  }
}
function flipArrangeSelection(elements, selectedIds, axis, patch) {
  const selected = new Set(selectedIds);
  for (const element of elements) {
    if (!selected.has(element.id)) continue;
    patch(
      element.id,
      axis === "horizontal" ? { flipHorizontal: !element.flipHorizontal } : { flipVertical: !element.flipVertical }
    );
  }
}
function quarterTurnPatch(element, clockwise) {
  const delta = clockwise ? 90 : -90;
  return { rotation: (((element.rotation ?? 0) + delta) % 360 + 360) % 360 };
}
function tableLayoutCells(state) {
  if (!state) {
    return [];
  }
  if (state.selectedCells && state.selectedCells.length > 0) {
    return state.selectedCells.map(({ row, col }) => ({ row, column: col }));
  }
  return [{ row: state.rowIndex, column: state.columnIndex }];
}
function selectionBounds(cells) {
  if (cells.length === 0) {
    return null;
  }
  return {
    minRow: Math.min(...cells.map((c) => c.row)),
    maxRow: Math.max(...cells.map((c) => c.row)),
    minColumn: Math.min(...cells.map((c) => c.column)),
    maxColumn: Math.max(...cells.map((c) => c.column))
  };
}
function elementResult(before, after) {
  if (after === before || !after.tableData) {
    return null;
  }
  const patch = { tableData: after.tableData };
  if (after.rawXml !== before.rawXml) {
    patch.rawXml = after.rawXml;
  }
  return { kind: "element", elementId: before.id, patch };
}
function dataResult(element, next, syncMerges = false) {
  if (!next || next === element.tableData) {
    return null;
  }
  const patch = { tableData: next };
  const rawXml = syncMerges ? pptx.updateMergeAttrsInRawXml(element, next) : void 0;
  if (rawXml) {
    patch.rawXml = rawXml;
  }
  return { kind: "element", elementId: element.id, patch };
}
var asCoords = (cells) => cells.map((c) => ({ row: c.row, col: c.column }));
function insertNextToSelection(element, cells, side) {
  const data = element.tableData;
  if (!data) {
    return null;
  }
  const bounds = selectionBounds(cells);
  const lastRow = data.rows.length - 1;
  const lastColumn = data.columnWidths.length - 1;
  switch (side) {
    case "above":
      return elementResult(element, tableDataGridOps.insertTableElementRow(element, bounds?.minRow ?? 0, "above"));
    case "below":
      return elementResult(
        element,
        tableDataGridOps.insertTableElementRow(element, bounds?.maxRow ?? lastRow, "below")
      );
    case "left":
      return elementResult(
        element,
        tableDataGridOps.insertTableElementColumn(element, bounds?.minColumn ?? 0, "left")
      );
    case "right":
      return elementResult(
        element,
        tableDataGridOps.insertTableElementColumn(element, bounds?.maxColumn ?? lastColumn, "right")
      );
  }
}
function deleteSelected(element, cells, axis) {
  const bounds = selectionBounds(cells);
  if (!bounds) {
    return null;
  }
  let next = element;
  const from = axis === "row" ? bounds.minRow : bounds.minColumn;
  const to = axis === "row" ? bounds.maxRow : bounds.maxColumn;
  for (let index = to; index >= from; index -= 1) {
    next = axis === "row" ? tableDataGridOps.removeTableElementRow(next, index) : tableDataGridOps.removeTableElementColumn(next, index);
  }
  return elementResult(element, next);
}
function canMergeSelection(data, cells) {
  return cells.length > 1 && tableMerge.canMergeCells(asCoords(cells), data);
}
function canSplitSelection(data, cells) {
  return cells.some((c) => tableMerge.canSplitCell(c.row, c.column, data));
}
function mergeSelection(element, cells) {
  const data = element.tableData;
  if (!data || !canMergeSelection(data, cells)) {
    return null;
  }
  return dataResult(element, tableMerge.mergeCells(asCoords(cells), data), true);
}
function splitSelection(element, cells) {
  let data = element.tableData;
  if (!data) {
    return null;
  }
  for (const cell of cells) {
    if (tableMerge.canSplitCell(cell.row, cell.column, data)) {
      data = tableMerge.splitCell(cell.row, cell.column, data);
    }
  }
  return dataResult(element, data, true);
}
function distribute(element, cells, axis) {
  const data = element.tableData;
  if (!data) {
    return null;
  }
  const bounds = selectionBounds(cells);
  if (axis === "row") {
    const spans2 = bounds !== null && bounds.maxRow > bounds.minRow;
    const from2 = spans2 ? bounds.minRow : 0;
    const to2 = spans2 ? bounds.maxRow : data.rows.length - 1;
    const evened = evenRowHeights(data.rows.slice(from2, to2 + 1));
    const rows = data.rows.map(
      (row, index) => index >= from2 && index <= to2 ? evened[index - from2] ?? row : row
    );
    return dataResult(element, { ...data, rows });
  }
  const count = data.columnWidths.length;
  const spans = bounds !== null && bounds.maxColumn > bounds.minColumn;
  const from = spans ? bounds.minColumn : 0;
  const to = spans ? bounds.maxColumn : count - 1;
  if (from === 0 && to === count - 1) {
    return dataResult(element, { ...data, columnWidths: evenColumnWidths(count) });
  }
  const slice = data.columnWidths.slice(from, to + 1);
  const share = slice.reduce((sum, width) => sum + width, 0) / slice.length;
  return dataResult(element, {
    ...data,
    columnWidths: data.columnWidths.map(
      (width, index) => index >= from && index <= to ? share : width
    )
  });
}
function styleCells(element, cells, patch, clear = []) {
  const data = element.tableData;
  if (!data) {
    return null;
  }
  const keys = new Set(cells.map((c) => `${c.row}:${c.column}`));
  const all2 = keys.size === 0;
  const restyle = (style) => {
    const next = { ...style, ...patch };
    for (const key of clear) {
      delete next[key];
    }
    return next;
  };
  return dataResult(element, {
    ...data,
    rows: data.rows.map((row, r) => ({
      ...row,
      cells: row.cells.map(
        (cell, c) => all2 || keys.has(`${r}:${c}`) ? { ...cell, style: restyle(cell.style) } : cell
      )
    }))
  });
}
function mapCellStyles(element, restyle) {
  const data = element.tableData;
  if (!data) {
    return null;
  }
  return dataResult(element, {
    ...data,
    rows: data.rows.map((row, r) => ({
      ...row,
      cells: row.cells.map((cell, c) => {
        const style = restyle(r, c, cell.style);
        return style ? { ...cell, style } : cell;
      })
    }))
  });
}

// src/pptx/render/ribbon-galleries/tile-svg-cache.ts
var LIMIT = 2048;
var cache = /* @__PURE__ */ new Map();
function cachedTileSvg(key, paint) {
  const known = cache.get(key);
  if (known !== void 0) {
    return known;
  }
  const svg = paint();
  if (cache.size >= LIMIT) {
    cache.clear();
  }
  cache.set(key, svg);
  return svg;
}
function num(value) {
  return String(Math.round(value * 100) / 100);
}
function svgId(raw) {
  return raw.replace(/[^\w-]/gu, "_");
}
function paintDefs(paint, id) {
  if (!paint) {
    return { defs: "", fill: "none" };
  }
  if (paint.stops && paint.stops.length > 1) {
    const rad = (paint.angle ?? 90) % 360 * Math.PI / 180;
    const x = Math.cos(rad) / 2;
    const y = Math.sin(rad) / 2;
    const stops = paint.stops.map(
      (s) => `<stop offset="${num(s.position)}%" stop-color="${chunkRAJSISPT_cjs.safeColor(s.color, "#000000")}"${s.opacity !== void 0 && s.opacity < 1 ? ` stop-opacity="${num(s.opacity)}"` : ""}/>`
    ).join("");
    const defs = `<linearGradient id="${id}" x1="${num(0.5 - x)}" y1="${num(0.5 - y)}" x2="${num(0.5 + x)}" y2="${num(0.5 + y)}">${stops}</linearGradient>`;
    return { defs, fill: `url(#${id})` };
  }
  return { defs: "", fill: chunkRAJSISPT_cjs.safeColor(paint.color) };
}
function filterDefs(effects, id) {
  if (!effects) {
    return { defs: "", attr: "" };
  }
  const parts = [];
  if (effects.glow) {
    const g = effects.glow;
    parts.push(
      `<feMorphology in="SourceAlpha" operator="dilate" radius="${num(g.radius / 2)}" result="gd"/>`,
      `<feGaussianBlur in="gd" stdDeviation="${num(g.radius / 2)}" result="gb"/>`,
      `<feFlood flood-color="${chunkRAJSISPT_cjs.safeColor(g.color, "#000000")}" flood-opacity="${num(g.opacity)}"/>`,
      '<feComposite in2="gb" operator="in" result="glow"/>'
    );
  }
  if (effects.shadow && !effects.shadow.inner) {
    const s = effects.shadow;
    parts.push(diagram.svgDropShadowElement(s, { number: num, color: chunkRAJSISPT_cjs.safeColor }));
  }
  if (effects.softEdge) {
    parts.push(
      `<feGaussianBlur in="SourceGraphic" stdDeviation="${num(effects.softEdge / 2)}" result="soft"/>`
    );
  }
  if (parts.length === 0) {
    return { defs: "", attr: "" };
  }
  const merge = [];
  if (effects.glow) {
    merge.push('<feMergeNode in="glow"/>');
  }
  merge.push(
    `<feMergeNode in="${effects.shadow && !effects.shadow.inner ? "shadow" : effects.softEdge ? "soft" : "SourceGraphic"}"/>`
  );
  const defs = `<filter id="${id}" x="-50%" y="-50%" width="200%" height="200%">${parts.join("")}<feMerge>${merge.join("")}</feMerge></filter>`;
  return { defs, attr: ` filter="url(#${id})"` };
}
function shapeTileSvg(spec) {
  return cachedTileSvg(`shape:${JSON.stringify(spec)}`, () => paintShapeTile(spec));
}
function paintShapeTile(spec) {
  const id = svgId(spec.id);
  const inset2 = spec.inset ?? 6;
  const w = spec.width - inset2 * 2;
  const h = spec.height - inset2 * 2 - (spec.effects?.reflection ? h3(spec) : 0);
  const paint = paintDefs(spec.fill, `${id}-f`);
  const filter = filterDefs(spec.effects, `${id}-x`);
  const stroke = spec.stroke && spec.stroke.width > 0 ? ` stroke="${chunkRAJSISPT_cjs.safeColor(spec.stroke.color, "#000000")}" stroke-width="${num(Math.min(spec.stroke.width, 6))}"${spec.stroke.opacity !== void 0 && spec.stroke.opacity < 1 ? ` stroke-opacity="${num(spec.stroke.opacity)}"` : ""}${spec.stroke.dash ? ` stroke-dasharray="${spec.stroke.dash}"` : ""}` : "";
  const fillOpacity = spec.fill?.opacity !== void 0 && spec.fill.opacity < 1 ? ` fill-opacity="${num(spec.fill.opacity)}"` : "";
  const shape = geometryMarkup(
    spec.geometry,
    inset2,
    inset2,
    w,
    h,
    `fill="${paint.fill}"${fillOpacity}${stroke}${filter.attr}`
  );
  let body = shape;
  if (spec.effects?.reflection) {
    const r = spec.effects.reflection;
    const gy = inset2 + h + r.distance;
    body += `<g opacity="${num(r.startOpacity)}" transform="translate(0 ${num(gy * 2)}) scale(1 -1)" mask="url(#${id}-m)">${geometryMarkup(spec.geometry, inset2, inset2, w, h, `fill="${paint.fill}"${stroke}`)}</g>`;
    paint.defs += `<linearGradient id="${id}-mg" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff"/><stop offset="${num(r.endPosition)}" stop-color="#fff" stop-opacity="0"/></linearGradient><mask id="${id}-m"><rect x="0" y="${num(gy)}" width="${spec.width}" height="${num(h)}" fill="url(#${id}-mg)"/></mask>`;
  }
  if (spec.effects?.shadow?.inner) {
    const s = spec.effects.shadow;
    body += geometryMarkup(
      spec.geometry,
      inset2 + s.dx / 2,
      inset2 + s.dy / 2,
      w - Math.abs(s.dx),
      h - Math.abs(s.dy),
      `fill="none" stroke="${chunkRAJSISPT_cjs.safeColor(s.color, "#000000")}" stroke-opacity="${num(s.opacity / 2)}" stroke-width="${num(Math.max(1, s.blur / 2))}"`
    );
  }
  if (spec.text) {
    body += `<text x="${num(inset2 + w / 2)}" y="${num(inset2 + h / 2)}" text-anchor="middle" dominant-baseline="central" font-family="Calibri, Arial, sans-serif" font-size="${num(Math.min(h * 0.55, 14))}" fill="${chunkRAJSISPT_cjs.safeColor(spec.text.color, "#000000")}">${chunkRAJSISPT_cjs.escapeSvgText(spec.text.value)}</text>`;
  }
  return chunkRAJSISPT_cjs.renderSvgPreview(spec.width, spec.height, paint.defs + filter.defs, body);
}
function h3(spec) {
  return Math.round((spec.height - (spec.inset ?? 6) * 2) * 0.3);
}
function geometryMarkup(geometry, x, y, w, h, attrs) {
  if (geometry === "ellipse") {
    return `<ellipse cx="${num(x + w / 2)}" cy="${num(y + h / 2)}" rx="${num(w / 2)}" ry="${num(h / 2)}" ${attrs}/>`;
  }
  const r = geometry === "roundRect" ? Math.min(w, h) * 0.18 : 1.5;
  return `<rect x="${num(x)}" y="${num(y)}" width="${num(w)}" height="${num(h)}" rx="${num(r)}" ${attrs}/>`;
}
function tileSpecFromShapeStyle(id, style, size, textColor) {
  const fill = style.fillMode === "none" ? void 0 : style.fillMode === "gradient" && style.fillGradientStops?.length ? {
    stops: style.fillGradientStops,
    angle: style.fillGradientAngle,
    opacity: style.fillOpacity
  } : { color: style.fillColor, opacity: style.fillOpacity };
  const strokeWidthPx = style.strokeWidth ?? 0;
  return {
    id,
    ...size,
    fill,
    stroke: style.strokeColor && style.strokeColor !== "transparent" && strokeWidthPx > 0 ? {
      color: style.strokeColor,
      width: Math.max(1, strokeWidthPx),
      opacity: style.strokeOpacity
    } : void 0,
    effects: style.shadowColor ? {
      shadow: {
        color: style.shadowColor,
        opacity: style.shadowOpacity ?? 0.4,
        blur: Math.min(style.shadowBlur ?? 4, 6),
        dx: Math.max(-3, Math.min(3, style.shadowOffsetX ?? 0)),
        dy: Math.max(-3, Math.min(3, style.shadowOffsetY ?? 2))
      }
    } : void 0,
    text: textColor ? { value: "Abc", color: textColor } : void 0
  };
}

// src/pptx/render/ribbon-galleries/picture-adjust-tile-svg.ts
var PICTURE_ADJUST_TILE = { width: 56, height: 44 };
function safeCss(css) {
  return /^[\w\s().,%+-]*$/u.test(css) ? css : "";
}
function hexChannels(color) {
  const hex2 = chunkRAJSISPT_cjs.safeColor(color, "#000000").replace("#", "");
  const n = Number.parseInt(hex2.length === 6 ? hex2 : "000000", 16);
  return [(n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255];
}
function filterDefs2(id, preview) {
  const lum = "0.2126 0.7152 0.0722 0 0 0.2126 0.7152 0.0722 0 0 0.2126 0.7152 0.0722 0 0 0 0 0 1 0";
  if (preview.duotone) {
    const [dark, light] = [hexChannels(preview.duotone[0]), hexChannels(preview.duotone[1])];
    const table = (i) => `${dark[i].toFixed(3)} ${light[i].toFixed(3)}`;
    return `<filter id="${id}" color-interpolation-filters="sRGB"><feColorMatrix type="matrix" values="${lum}"/><feComponentTransfer><feFuncR type="table" tableValues="${table(0)}"/><feFuncG type="table" tableValues="${table(1)}"/><feFuncB type="table" tableValues="${table(2)}"/></feComponentTransfer></filter>`;
  }
  if (typeof preview.threshold === "number") {
    const t = Math.max(0, Math.min(100, preview.threshold)) / 100;
    const intercept = (-100 * t).toFixed(2);
    return `<filter id="${id}" color-interpolation-filters="sRGB"><feColorMatrix type="matrix" values="${lum}"/><feComponentTransfer><feFuncR type="linear" slope="100" intercept="${intercept}"/><feFuncG type="linear" slope="100" intercept="${intercept}"/><feFuncB type="linear" slope="100" intercept="${intercept}"/></feComponentTransfer></filter>`;
  }
  return "";
}
function pictureAdjustTileSvg(key, preview) {
  const { width: w, height: h } = PICTURE_ADJUST_TILE;
  const id = `padj-${svgId(key)}`;
  const filter = filterDefs2(`${id}-f`, preview);
  const css = preview.css ? safeCss(preview.css) : "";
  const filterAttr = filter ? ` filter="url(#${id}-f)"` : "";
  const styleAttr = css ? ` style="filter:${css}"` : "";
  const defs = `<clipPath id="${id}-c"><rect x="2" y="2" width="${w - 4}" height="${h - 4}" rx="2"/></clipPath><linearGradient id="${id}-s" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#5fa8ef"/><stop offset="1" stop-color="#cfe8ff"/></linearGradient>${filter}`;
  const photo = `<g clip-path="url(#${id}-c)"><g${filterAttr}${styleAttr}><rect x="2" y="2" width="${w - 4}" height="${h - 4}" fill="url(#${id}-s)"/><circle cx="${w - 15}" cy="13" r="5" fill="#ffd23f"/><path d="M2 ${h - 14} Q18 ${h - 26} 32 ${h - 16} T${w - 2} ${h - 14} V${h - 2} H2 Z" fill="#3f9b4a"/><path d="M2 ${h - 8} Q22 ${h - 18} ${w - 2} ${h - 7} V${h - 2} H2 Z" fill="#2a7a38"/><rect x="14" y="${h - 20}" width="10" height="8" fill="#d9534f"/><path d="M12 ${h - 20} L19 ${h - 26} L26 ${h - 20} Z" fill="#7a3b2e"/></g></g>`;
  const frame = `<rect x="1.5" y="1.5" width="${w - 3}" height="${h - 3}" rx="2.5" fill="none" stroke="#8a8886" stroke-width="1"/>`;
  return chunkRAJSISPT_cjs.renderSvgPreview(w, h, defs, photo + frame);
}

// src/pptx/render/ribbon-galleries/picture-adjust-gallery.ts
function isPictureElement(element) {
  return element?.type === "image" || element?.type === "picture" || element?.type === "media" && (!element.rawXml || Boolean(element.rawXml["p:nvPicPr"]));
}
function pictureEffects(element) {
  return element.imageEffects ?? {};
}
function mergeImageEffects(effects, changes) {
  const merged = { ...effects, ...changes };
  for (const key of Object.keys(merged)) {
    if (merged[key] === void 0) {
      delete merged[key];
    }
  }
  return merged;
}
function sameHex(a, b) {
  return (a ?? "").replace("#", "").toUpperCase() === b.replace("#", "").toUpperCase();
}
function toSection(galleryId, section, element) {
  const effects = element ? pictureEffects(element) : {};
  const out = {
    id: section.id,
    ...section.titleKey && { titleKey: section.titleKey },
    ...section.title && { title: section.title },
    columns: section.columns,
    tileWidth: PICTURE_ADJUST_TILE.width,
    tileHeight: PICTURE_ADJUST_TILE.height,
    items: section.presets.map((preset) => ({
      id: preset.id,
      labelKey: preset.labelKey,
      ...preset.labelParams && { labelParams: preset.labelParams },
      label: preset.label,
      previewSvg: pictureAdjustTileSvg(`${galleryId}-${preset.id}`, preset.preview),
      ...preset.preview.css && { previewFilter: preset.preview.css },
      applied: element !== null && preset.applied(effects)
    }))
  };
  return out;
}
function adjustGalleryModule(id, labelKey, label, sectionsFor) {
  return {
    build(ctx) {
      const element = isPictureElement(ctx.element) ? ctx.element : null;
      return {
        id,
        labelKey,
        label,
        disabled: element === null,
        sections: sectionsFor(ctx).map((section) => toSection(id, section, element))
      };
    },
    apply(itemId, ctx) {
      const element = ctx.element;
      if (!isPictureElement(element)) {
        return null;
      }
      const preset = sectionsFor(ctx).flatMap((section) => section.presets).find((candidate) => candidate.id === itemId);
      if (!preset) {
        return null;
      }
      const effects = pictureEffects(element);
      return {
        kind: "element",
        elementId: element.id,
        patch: {
          imageEffects: mergeImageEffects(effects, preset.changes(effects))
        }
      };
    }
  };
}

// src/pptx/render/ribbon-galleries/picture-artistic-gallery.ts
var KEY = "pptx.gallery.pictureArtisticEffects";
var NOT_ARTISTIC = /* @__PURE__ */ new Set(["grayscale", "sepia", "sharpen"]);
var IRREGULAR_A14 = {
  mosaic: "artisticMosiaicBubbles",
  glow_edges: "artisticGlowEdges",
  paint: "artisticPaintBrush"
};
function isSameArtisticEffect(stored, name) {
  if (!stored) {
    return false;
  }
  const a14 = IRREGULAR_A14[name] ?? `artistic${name.charAt(0).toUpperCase()}${name.slice(1)}`;
  return stored === name || stored === a14;
}
function artisticPreset(name, labelKey, css) {
  const none = name === "none";
  return {
    id: none ? "artisticNone" : name,
    labelKey,
    label: name,
    changes: (fx) => none ? { artisticEffect: void 0, artisticParams: void 0, artisticRadius: void 0 } : isSameArtisticEffect(fx.artisticEffect, name) ? {} : { artisticEffect: name, artisticParams: void 0, artisticRadius: void 0 },
    applied: (fx) => none ? !fx.artisticEffect : isSameArtisticEffect(fx.artisticEffect, name),
    preview: { css }
  };
}
var PICTURE_ARTISTIC_EFFECT_NAMES = ARTISTIC_EFFECTS.map(
  ([name]) => name
).filter((name) => !NOT_ARTISTIC.has(name));
function pictureArtisticSections() {
  return [
    {
      id: "effects",
      columns: 4,
      presets: ARTISTIC_EFFECTS.filter(([name]) => !NOT_ARTISTIC.has(name)).map(
        ([name, labelKey, css]) => artisticPreset(name, labelKey, css)
      )
    }
  ];
}
var PICTURE_ARTISTIC_EFFECTS_GALLERY = adjustGalleryModule(
  "pictureArtisticEffects",
  `${KEY}.title`,
  "Artistic Effects",
  pictureArtisticSections
);

// src/pptx/render/ribbon-galleries/picture-adjust-catalog.ts
var SHARPEN_SOFTEN_PERCENTS = [-50, -25, 0, 25, 50];
var BRIGHTNESS_CONTRAST_STEPS = [-40, -20, 0, 20, 40];
var SATURATION_PERCENTS = [0, 33, 66, 100, 133, 166, 200, 300, 400];
var TEMPERATURES_K = [4700, 5300, 5900, 6500, 7200, 8e3, 8800, 9600, 10600];
var NEUTRAL_SATURATION_PERCENT = 100;
var NEUTRAL_TEMPERATURE_K = 6500;
var BI_LEVEL_THRESHOLDS = [25, 50, 75];
var WASHOUT_LUM = { bright: 70, contrast: -70 };
var SEPIA_DUOTONE = { color1: "#000000", color2: "#D9C3A5" };
var RECOLOR_ACCENTS = [
  { key: "accent1", fallback: "#156082" },
  { key: "accent2", fallback: "#E97132" },
  { key: "accent3", fallback: "#196B24" },
  { key: "accent4", fallback: "#0F9ED5" },
  { key: "accent5", fallback: "#A02B93" },
  { key: "accent6", fallback: "#4EA72E" }
];
function signedPercent(value) {
  return value > 0 ? `+${value}` : String(value);
}
function parseHex(color) {
  const match = /^#?([0-9a-f]{6})$/iu.exec(color.trim());
  if (!match) {
    return null;
  }
  const n = Number.parseInt(match[1], 16);
  return [n >> 16 & 255, n >> 8 & 255, n & 255];
}
function mixHex(color, target2, amount) {
  const a = parseHex(color);
  const b = parseHex(target2);
  if (!a || !b) {
    return color;
  }
  const channel = (i) => Math.round(a[i] + (b[i] - a[i]) * amount).toString(16).padStart(2, "0");
  return `#${channel(0)}${channel(1)}${channel(2)}`.toUpperCase();
}
function accentDuotone(accentHex2, variant) {
  return variant === "dark" ? { color1: "#000000", color2: accentHex2.toUpperCase() } : { color1: mixHex(accentHex2, "#000000", 0.45), color2: "#FFFFFF" };
}
function resolveAccentHex(themeColorMap, slot) {
  const value = themeColorMap?.[slot.key];
  return value && parseHex(value) ? `#${value.replace("#", "")}`.toUpperCase() : slot.fallback;
}

// src/pptx/render/ribbon-galleries/picture-color-gallery.ts
var KEY2 = "pptx.gallery.pictureColor";
function saturationPreset(percent) {
  const sat = percent * 1e3;
  const normal = percent === NEUTRAL_SATURATION_PERCENT;
  return {
    id: normal ? "saturationNormal" : `saturation${percent}`,
    labelKey: normal ? `${KEY2}.saturationNormal` : `${KEY2}.saturation`,
    ...!normal && { labelParams: { amount: percent } },
    label: normal ? "Saturation: 100% (Normal)" : `Saturation: ${percent}%`,
    changes: () => ({ colorSaturation: normal ? void 0 : { sat } }),
    applied: (fx) => (fx.colorSaturation?.sat ?? NEUTRAL_SATURATION_PERCENT * 1e3) === sat,
    preview: { css: getImageCorrectionsFilterTokens({ colorSaturation: { sat } }).join(" ") }
  };
}
function tonePreset(kelvin) {
  const normal = kelvin === NEUTRAL_TEMPERATURE_K;
  return {
    id: normal ? "toneNormal" : `tone${kelvin}`,
    labelKey: normal ? `${KEY2}.toneNormal` : `${KEY2}.tone`,
    ...!normal && { labelParams: { kelvin } },
    label: normal ? "Temperature: 6500 K (Normal)" : `Temperature: ${kelvin} K`,
    changes: () => ({ colorTemperature: normal ? void 0 : { colorTemp: kelvin } }),
    applied: (fx) => (fx.colorTemperature?.colorTemp ?? NEUTRAL_TEMPERATURE_K) === kelvin,
    preview: {
      css: getImageCorrectionsFilterTokens({ colorTemperature: { colorTemp: kelvin } }).join(" ")
    }
  };
}
var isWashout = (fx) => fx.lum?.bright === WASHOUT_LUM.bright && fx.lum?.contrast === WASHOUT_LUM.contrast;
function recolorReset(fx) {
  return {
    grayscale: void 0,
    grayscaleRawXml: void 0,
    duotone: void 0,
    biLevel: void 0,
    biLevelRawXml: void 0,
    colorWash: void 0,
    ...isWashout(fx) && { lum: void 0 }
  };
}
function duotonePreset(id, labelKey, label, colors, labelParams) {
  return {
    id,
    labelKey,
    ...labelParams && { labelParams },
    label,
    changes: (fx) => ({ ...recolorReset(fx), duotone: { ...colors } }),
    applied: (fx) => sameHex(fx.duotone?.color1, colors.color1) && sameHex(fx.duotone?.color2, colors.color2),
    preview: { duotone: [colors.color1, colors.color2] }
  };
}
function recolorPresets(themeColorMap) {
  const none = {
    id: "recolorNone",
    labelKey: `${KEY2}.recolorNone`,
    label: "No Recolor",
    changes: recolorReset,
    applied: (fx) => !fx.grayscale && !fx.duotone && typeof fx.biLevel !== "number" && !isWashout(fx),
    preview: {}
  };
  const grayscale = {
    id: "recolorGrayscale",
    labelKey: `${KEY2}.recolorGrayscale`,
    label: "Grayscale",
    changes: (fx) => ({ ...recolorReset(fx), grayscale: true }),
    applied: (fx) => Boolean(fx.grayscale),
    preview: { css: "grayscale(100%)" }
  };
  const washout = {
    id: "recolorWashout",
    labelKey: `${KEY2}.recolorWashout`,
    label: "Washout",
    changes: (fx) => ({ ...recolorReset(fx), lum: { ...WASHOUT_LUM } }),
    applied: isWashout,
    preview: { css: "brightness(1.7) contrast(0.3)" }
  };
  const biLevels = BI_LEVEL_THRESHOLDS.map((percent) => ({
    id: `recolorBlackWhite${percent}`,
    labelKey: `${KEY2}.recolorBlackWhite`,
    labelParams: { amount: percent },
    label: `Black and White: ${percent}%`,
    changes: (fx) => ({ ...recolorReset(fx), biLevel: percent }),
    applied: (fx) => fx.biLevel === percent,
    preview: { threshold: percent }
  }));
  const accents = RECOLOR_ACCENTS.flatMap((slot, index) => {
    const hex2 = resolveAccentHex(themeColorMap, slot);
    const n = index + 1;
    return ["dark", "light"].map(
      (variant) => duotonePreset(
        `recolorAccent${n}${variant === "dark" ? "Dark" : "Light"}`,
        `${KEY2}.recolorAccent${variant === "dark" ? "Dark" : "Light"}`,
        `Accent ${n}, ${variant === "dark" ? "Dark" : "Light"}`,
        accentDuotone(hex2, variant),
        { n }
      )
    );
  });
  return [
    none,
    grayscale,
    duotonePreset("recolorSepia", `${KEY2}.recolorSepia`, "Sepia", { ...SEPIA_DUOTONE }),
    washout,
    ...biLevels,
    ...accents
  ];
}
function pictureColorSections(ctx) {
  return [
    {
      id: "saturation",
      titleKey: `${KEY2}.saturationTitle`,
      title: "Color Saturation",
      columns: 3,
      presets: SATURATION_PERCENTS.map(saturationPreset)
    },
    {
      id: "tone",
      titleKey: `${KEY2}.toneTitle`,
      title: "Color Tone",
      columns: 3,
      presets: TEMPERATURES_K.map(tonePreset)
    },
    {
      id: "recolor",
      titleKey: `${KEY2}.recolorTitle`,
      title: "Recolor",
      columns: 4,
      presets: recolorPresets(ctx.themeColorMap)
    }
  ];
}
var PICTURE_COLOR_GALLERY = adjustGalleryModule(
  "pictureColor",
  `${KEY2}.title`,
  "Color",
  pictureColorSections
);

// src/pptx/render/ribbon-galleries/picture-corrections-gallery.ts
var KEY3 = "pptx.gallery.pictureCorrections";
function sharpenPreset(percent) {
  const amount = percent * 1e3;
  const abs = Math.abs(percent);
  const id = percent < 0 ? `soften${abs}` : percent > 0 ? `sharpen${abs}` : "sharpenNormal";
  const css = percent < 0 ? getImageCorrectionsFilterTokens({ sharpenSoften: { amount } }).join(" ") : (
    // A sharpen is an SVG convolution at render time; a contrast lift previews it.
    percent > 0 ? `contrast(${1 + percent / 200})` : ""
  );
  return {
    id,
    labelKey: percent === 0 ? `${KEY3}.sharpenNormal` : `${KEY3}.${percent < 0 ? "soften" : "sharpen"}`,
    ...percent !== 0 && { labelParams: { amount: abs } },
    label: percent === 0 ? "Sharpen: 0% (Normal)" : `${percent < 0 ? "Soften" : "Sharpen"}: ${abs}%`,
    changes: () => ({ sharpenSoften: percent === 0 ? void 0 : { amount } }),
    applied: (fx) => (fx.sharpenSoften?.amount ?? 0) === amount,
    preview: { css }
  };
}
function brightnessContrastPreset(brightness, contrast) {
  const bright = brightness * 1e3;
  const cont = contrast * 1e3;
  const normal = brightness === 0 && contrast === 0;
  return {
    id: normal ? "bcNormal" : `bc_b${brightness}_c${contrast}`,
    labelKey: normal ? `${KEY3}.brightnessContrastNormal` : `${KEY3}.brightnessContrast`,
    ...!normal && {
      labelParams: { brightness: signedPercent(brightness), contrast: signedPercent(contrast) }
    },
    label: normal ? "Brightness: 0% Contrast: 0% (Normal)" : `Brightness: ${signedPercent(brightness)}% Contrast: ${signedPercent(contrast)}%`,
    changes: () => ({
      brightnessContrast: normal ? void 0 : { ...bright !== 0 && { bright }, ...cont !== 0 && { contrast: cont } }
    }),
    applied: (fx) => (fx.brightnessContrast?.bright ?? 0) === bright && (fx.brightnessContrast?.contrast ?? 0) === cont,
    preview: {
      css: getImageCorrectionsFilterTokens({
        brightnessContrast: { bright, contrast: cont }
      }).join(" ")
    }
  };
}
function pictureCorrectionsSections() {
  return [
    {
      id: "sharpenSoften",
      titleKey: `${KEY3}.sharpenSoften`,
      title: "Sharpen/Soften",
      columns: 5,
      presets: SHARPEN_SOFTEN_PERCENTS.map(sharpenPreset)
    },
    {
      id: "brightnessContrast",
      titleKey: `${KEY3}.brightnessContrastTitle`,
      title: "Brightness/Contrast",
      columns: 5,
      presets: BRIGHTNESS_CONTRAST_STEPS.flatMap(
        (brightness) => BRIGHTNESS_CONTRAST_STEPS.map((contrast) => brightnessContrastPreset(brightness, contrast))
      )
    }
  ];
}
var PICTURE_CORRECTIONS_GALLERY = adjustGalleryModule(
  "pictureCorrections",
  `${KEY3}.title`,
  "Corrections",
  pictureCorrectionsSections
);
function keepsAcrossStylePick(key) {
  return key.startsWith("connector");
}
function shapeStyleWithoutFormatting(element) {
  const base = {};
  if (!pptx.hasShapeProperties(element) || !element.shapeStyle) {
    return base;
  }
  for (const [key, value] of Object.entries(element.shapeStyle)) {
    if (keepsAcrossStylePick(key)) {
      base[key] = value;
    }
  }
  return base;
}
function runInheritsColor(style) {
  return style.authoredRunStyle === void 0 || style.authoredRunStyle.color === void 0;
}
function recolorInheritedText(element, color) {
  if (!color) {
    return {};
  }
  const patch = {};
  const segments = element.textSegments;
  if (segments?.length) {
    patch.textSegments = segments.map((segment) => {
      if (!runInheritsColor(segment.style)) {
        return segment;
      }
      const inherited = segment.style.inheritedRunStyle;
      return {
        ...segment,
        style: {
          ...segment.style,
          color,
          colorRef: void 0,
          colorXml: void 0,
          ...inherited && { inheritedRunStyle: { ...inherited, color } }
        }
      };
    });
  }
  const textStyle = element.textStyle;
  if (textStyle && !segments?.length) {
    patch.textStyle = { ...textStyle, color, colorRef: void 0, colorXml: void 0 };
  }
  return patch;
}
function replaceElementInList(elements, elementId, replacements) {
  const index = elements.findIndex((element) => element.id === elementId);
  if (index < 0) {
    return null;
  }
  return [...elements.slice(0, index), ...replacements, ...elements.slice(index + 1)];
}
var TILE = { width: 34, height: 22 };
function quickStyleId(preset) {
  return preset.labelKey.slice(preset.labelKey.lastIndexOf(".") + 1);
}
function buildQuickStylesGallery(disabled = false) {
  return {
    id: "quickStyles",
    labelKey: "pptx.shape.quickStyles",
    label: "Quick Styles",
    disabled,
    sections: [
      {
        id: "presets",
        columns: 6,
        tileWidth: TILE.width,
        tileHeight: TILE.height,
        items: SHAPE_QUICK_STYLES.map((preset) => {
          const id = quickStyleId(preset);
          return {
            id,
            labelKey: preset.labelKey,
            label: preset.name,
            previewSvg: shapeTileSvg({
              ...tileSpecFromShapeStyle(`quick-${id}`, preset.style, TILE),
              inset: 4
            }),
            applied: false
          };
        })
      }
    ]
  };
}
function quickStyleShapeStyle(itemId) {
  return SHAPE_QUICK_STYLES.find((preset) => quickStyleId(preset) === itemId)?.style;
}
function styledElement(element) {
  return element && pptx.hasShapeProperties(element) ? element : void 0;
}
var QUICK_STYLES_GALLERY = {
  build(ctx) {
    return buildQuickStylesGallery(!styledElement(ctx.element));
  },
  apply(itemId, ctx) {
    const element = styledElement(ctx.element);
    const style = quickStyleShapeStyle(itemId);
    return element && style ? { kind: "element", elementId: element.id, patch: shapeQuickStylePatch(element, style) } : null;
  }
};
function styleRef(idx, color) {
  const scheme = { "@_val": color.value };
  for (const { name, value } of color.transforms) scheme[`a:${name}`] = { "@_val": value };
  return { "@_idx": String(idx), "a:schemeClr": scheme };
}
function themeShapeStyleXml(row, column) {
  const style = drawingml.themeShapeStyle(row, column);
  if (!style) throw new RangeError("Unknown theme style row");
  return {
    "a:lnRef": styleRef(style.line.idx, style.line.color),
    "a:fillRef": styleRef(style.fill.idx, style.fill.color),
    "a:effectRef": styleRef(style.effect.idx, style.effect.color),
    "a:fontRef": styleRef(style.font.idx, style.font.color)
  };
}

// src/pptx/render/ribbon-galleries/table-border-pen.ts
var DEFAULT_TABLE_BORDER_PEN = Object.freeze({
  dash: "solid",
  weight: 1,
  color: "#000000"
});
var TABLE_PEN_DASHES = [
  { dash: "solid", label: "Solid" },
  { dash: "sysDot", label: "Round Dot" },
  { dash: "sysDash", label: "Square Dot" },
  { dash: "dash", label: "Dash" },
  { dash: "dashDot", label: "Dash Dot" },
  { dash: "lgDash", label: "Long Dash" },
  { dash: "lgDashDot", label: "Long Dash Dot" },
  { dash: "lgDashDotDot", label: "Long Dash Dot Dot" }
];
var TABLE_PEN_WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
var HEX = /^#[0-9a-f]{6}$/iu;
function normalisePen(pen) {
  const dash = TABLE_PEN_DASHES.some((entry) => entry.dash === pen.dash) ? pen.dash : DEFAULT_TABLE_BORDER_PEN.dash;
  const weight = Number.isFinite(pen.weight) && pen.weight > 0 && pen.weight <= 1584 ? pen.weight : DEFAULT_TABLE_BORDER_PEN.weight;
  const color = HEX.test(pen.color) ? pen.color.toLowerCase() : DEFAULT_TABLE_BORDER_PEN.color;
  return { dash, weight, color, ...pen.colorRef && { colorRef: { ...pen.colorRef } } };
}
function createTableBorderPen(initial = DEFAULT_TABLE_BORDER_PEN) {
  let pen = normalisePen(initial);
  const listeners = /* @__PURE__ */ new Set();
  return {
    get: () => pen,
    set(next) {
      pen = normalisePen(next);
      for (const listener of [...listeners]) listener();
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    }
  };
}
function tablePenOf(ctx) {
  return ctx.tablePen?.get() ?? DEFAULT_TABLE_BORDER_PEN;
}
function penWeightText(weight) {
  const whole = Math.floor(weight);
  const fraction = { 0.25: "\xBC", 0.5: "\xBD", 0.75: "\xBE" }[weight - whole] ?? "";
  if (!fraction) return String(weight);
  return whole === 0 ? fraction : `${whole}${fraction}`;
}
function penWidthPx(weight) {
  return weight * 96 / 72;
}
function penDashArray(dash) {
  return {
    solid: void 0,
    sysDot: "0.01 2",
    sysDash: "1 1",
    dash: "4 3",
    dashDot: "4 3 1 3",
    lgDash: "8 3",
    lgDashDot: "8 3 1 3",
    lgDashDotDot: "8 3 1 3 1 3"
  }[dash];
}
function textElement(element) {
  return element && pptx.hasTextProperties(element) ? element : void 0;
}
function tile(preset) {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20" viewBox="0 0 40 20" aria-hidden="true"><path d="${warpPreviewPath(preset)}" stroke="currentColor" stroke-width="1.5" fill="none"/></svg>`;
}
function buildTextWarpGallery(current2, disabled = false) {
  const applied = current2 ?? "textNoShape";
  return {
    id: "textWarp",
    labelKey: "pptx.textWarp.title",
    label: "Text Warp",
    disabled,
    sections: [
      {
        id: "presets",
        columns: 5,
        tileWidth: 40,
        tileHeight: 20,
        items: TEXT_WARP_PRESETS.map((preset) => ({
          id: preset.value,
          labelKey: preset.labelKey,
          label: preset.label,
          previewSvg: tile(preset.value),
          applied: preset.value === applied
        }))
      }
    ]
  };
}
function textWarpStyle(itemId) {
  const preset = TEXT_WARP_PRESETS.find((entry) => entry.value === itemId)?.value;
  return preset ? { textWarpPreset: preset === "textNoShape" ? void 0 : preset } : void 0;
}
var TEXT_WARP_GALLERY = {
  build(ctx) {
    const element = textElement(ctx.element);
    return buildTextWarpGallery(element?.textStyle?.textWarpPreset, !element);
  },
  apply(itemId, ctx) {
    const element = textElement(ctx.element);
    const style = textWarpStyle(itemId);
    return element && style ? {
      kind: "element",
      elementId: element.id,
      patch: { textStyle: { ...element.textStyle, ...style } }
    } : null;
  }
};
var ENTRIES = [
  { id: "top", label: "Top", anchor: "top", centred: false },
  { id: "middle", label: "Middle", anchor: "middle", centred: false },
  { id: "bottom", label: "Bottom", anchor: "bottom", centred: false },
  { id: "topCentered", label: "Top Centered", anchor: "top", centred: true },
  { id: "middleCentered", label: "Middle Centered", anchor: "middle", centred: true },
  { id: "bottomCentered", label: "Bottom Centered", anchor: "bottom", centred: true }
];
var BAR_Y = { top: 7, middle: 13, bottom: 19 };
function tile2(entry) {
  const y = BAR_Y[entry.anchor];
  const x = entry.centred ? 10 : 8;
  const w = entry.centred ? 16 : 20;
  const bars = `<rect x="${x}" y="${y}" width="${w}" height="2" fill="currentColor"/><rect x="${x + (entry.centred ? 3 : 0)}" y="${y + 4}" width="${w - 6}" height="2" fill="currentColor"/>`;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="0 0 36 30" role="img" aria-hidden="true"><rect x="4.5" y="3.5" width="27" height="23" fill="none" stroke="currentColor" opacity="0.5"/>${bars}</svg>`;
}
function current(ctx) {
  const element = ctx.element;
  if (element?.type === "table" && element.tableData) {
    const first = ctx.selectedTableCells?.[0];
    const data = element.tableData;
    const cell = data.rows[first?.row ?? 0]?.cells[first?.column ?? 0];
    const anchor2 = cell?.style?.vAlign;
    return {
      anchor: anchor2 === "middle" || anchor2 === "bottom" ? anchor2 : "top",
      centred: Boolean(cell?.style?.anchorCtr)
    };
  }
  const style = element && pptx.hasTextProperties(element) ? element.textStyle : void 0;
  const anchor = style?.vAlign;
  return {
    anchor: anchor === "middle" || anchor === "bottom" ? anchor : "top",
    centred: Boolean(style?.anchorCenter)
  };
}
function target(ctx) {
  const element = ctx.element;
  return element && (element.type === "table" || pptx.hasTextProperties(element)) ? element : null;
}
var ALIGN_TEXT_GALLERY = {
  build(ctx) {
    const now = current(ctx);
    return {
      id: "alignText",
      labelKey: "pptx.gallery.alignText.title",
      label: "Align Text",
      disabled: target(ctx) === null,
      sections: [
        {
          id: "anchor",
          columns: 3,
          tileWidth: 36,
          tileHeight: 30,
          items: ENTRIES.map((entry) => ({
            id: entry.id,
            labelKey: `pptx.gallery.alignText.${entry.id}`,
            label: entry.label,
            previewSvg: tile2(entry),
            applied: entry.anchor === now.anchor && entry.centred === now.centred
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = target(ctx);
    const entry = ENTRIES.find((candidate) => candidate.id === itemId);
    if (!element || !entry) {
      return null;
    }
    if (element.type === "table") {
      const cells = ctx.selectedTableCells ?? [];
      return entry.centred ? styleCells(element, cells, { vAlign: entry.anchor, anchorCtr: true }) : styleCells(element, cells, { vAlign: entry.anchor }, ["anchorCtr"]);
    }
    return {
      kind: "element",
      elementId: element.id,
      patch: chunkQAK4BGPO_cjs.textStylePatch(element, { vAlign: entry.anchor, anchorCenter: entry.centred })
    };
  }
};
function baseInfo(info) {
  const next = { ...info };
  for (const key of [
    "none",
    "char",
    "autoNumType",
    "imageRelId",
    "imageDataUrl",
    "imageBlipFillXml",
    "fontInherit",
    "fontFamily",
    "fontPanose",
    "fontPitchFamily",
    "fontCharset"
  ]) {
    delete next[key];
  }
  return next;
}
function markerText(info, trailingSpace) {
  if (info.autoNumType) {
    const n = Math.max(1, (info.autoNumStartAt ?? 1) + (info.paragraphIndex ?? 0));
    return `${bulletAutonum.formatAutoNumber(info.autoNumType, n)}${trailingSpace ? " " : ""}`;
  }
  return `${info.char ?? ""} `;
}
function remark(patch, edit) {
  if (!patch.textSegments) {
    return patch;
  }
  const textSegments = patch.textSegments.map((segment) => {
    if (!segment.bulletInfo || !chunkIFTSGHU2_cjs.isBulletMarkerSegment(segment)) {
      return segment;
    }
    const info = edit(segment.bulletInfo);
    return { ...segment, bulletInfo: info, text: markerText(info, segment.text.endsWith(" ")) };
  });
  return { ...patch, textSegments };
}
function applyBulletLibrary(element, spec) {
  if (!spec) {
    return chunkIFTSGHU2_cjs.setElementBullets(element, "none");
  }
  return remark(chunkIFTSGHU2_cjs.setElementBullets(element, "bullet"), (info) => ({
    ...baseInfo(info),
    char: spec.char,
    fontFamily: spec.font.typeface,
    fontPanose: spec.font.panose,
    fontPitchFamily: spec.font.pitchFamily,
    fontCharset: spec.font.charset
  }));
}
function applyNumberingLibrary(element, scheme) {
  if (!scheme) {
    return chunkIFTSGHU2_cjs.setElementBullets(element, "none");
  }
  return remark(chunkIFTSGHU2_cjs.setElementBullets(element, "numbered"), (info) => ({
    ...baseInfo(info),
    autoNumType: scheme,
    autoNumStartAt: info.autoNumStartAt ?? 1,
    paragraphIndex: info.paragraphIndex
  }));
}
function paragraphInfos(element) {
  return chunkIFTSGHU2_cjs.splitBulletParagraphs(chunkIFTSGHU2_cjs.resolveBulletSegments(element)).filter((paragraph) => paragraph.segments.length > 0).map((paragraph) => paragraph.segments[0].bulletInfo);
}
function hasBulletLibrary(element, spec) {
  if (!pptx.hasTextProperties(element)) {
    return false;
  }
  const kind = chunkIFTSGHU2_cjs.elementBulletKind(element);
  if (!spec) {
    return kind === "none";
  }
  return kind === "bullet" && paragraphInfos(element).every(
    (info) => info?.char === spec.char && (info.fontFamily ?? "").toLowerCase() === spec.font.typeface.toLowerCase()
  );
}
function hasNumberingLibrary(element, scheme) {
  if (!pptx.hasTextProperties(element)) {
    return false;
  }
  const kind = chunkIFTSGHU2_cjs.elementBulletKind(element);
  if (!scheme) {
    return kind === "none";
  }
  return kind === "numbered" && paragraphInfos(element).every((info) => info?.autoNumType === scheme);
}

// src/pptx/render/ribbon-galleries/list-library-catalog.ts
var ARIAL = {
  typeface: "Arial",
  panose: "020B0604020202020204",
  pitchFamily: 34,
  charset: 0
};
var COURIER_NEW = {
  typeface: "Courier New",
  panose: "02070309020205020404",
  pitchFamily: 49,
  charset: 0
};
var WINGDINGS = {
  typeface: "Wingdings",
  panose: "05000000000000000000",
  pitchFamily: 2,
  charset: 2
};
var BULLET_LIBRARY = [
  { key: "filledRound", label: "Filled Round Bullets", char: "\u2022", font: ARIAL, preview: "\u2022" },
  { key: "hollowRound", label: "Hollow Round Bullets", char: "o", font: COURIER_NEW, preview: "o" },
  {
    key: "filledSquare",
    label: "Filled Square Bullets",
    char: "\xA7",
    font: WINGDINGS,
    preview: "\u25AA"
  },
  {
    key: "hollowSquare",
    label: "Hollow Square Bullets",
    char: "q",
    font: WINGDINGS,
    preview: "\u2751"
  },
  { key: "star", label: "Star Bullets", char: "v", font: WINGDINGS, preview: "\u2756" },
  { key: "arrow", label: "Arrow Bullets", char: "\xD8", font: WINGDINGS, preview: "\u27A2" },
  { key: "checkmark", label: "Checkmark Bullets", char: "\xFC", font: WINGDINGS, preview: "\u2714" }
];
var NUMBERING_LIBRARY = [
  { type: "arabicPeriod", label: "1. 2. 3." },
  { type: "arabicParenR", label: "1) 2) 3)" },
  { type: "romanUcPeriod", label: "I. II. III." },
  { type: "alphaUcPeriod", label: "A. B. C." },
  { type: "alphaLcParenR", label: "a) b) c)" },
  { type: "alphaLcPeriod", label: "a. b. c." },
  { type: "romanLcPeriod", label: "i. ii. iii." }
];

// src/pptx/render/ribbon-galleries/list-preview-svg.ts
var LIST_TILE = { width: 64, height: 64 };
function listTileSvg(markers, noneLabel = "None") {
  const { width, height } = LIST_TILE;
  const frame = `<rect x="0.5" y="0.5" width="${width - 1}" height="${height - 1}" fill="#ffffff" stroke="#c8c8c8"/>`;
  if (!markers) {
    return chunkRAJSISPT_cjs.renderSvgPreview(
      width,
      height,
      "",
      `${frame}<text x="${width / 2}" y="${height / 2}" text-anchor="middle" dominant-baseline="central" font-family="Calibri, Arial, sans-serif" font-size="12" fill="#404040">${chunkRAJSISPT_cjs.escapeSvgText(noneLabel)}</text>`
    );
  }
  const lines = markers.map((marker, index) => {
    const y = 16 + index * 16;
    return `<text x="17" y="${y}" text-anchor="end" dominant-baseline="central" font-family="Segoe UI Symbol, Arial, sans-serif" font-size="10" fill="#202020">${chunkRAJSISPT_cjs.escapeSvgText(marker)}</text><rect x="21" y="${y - 1.5}" width="${width - 29}" height="3" fill="#a6a6a6"/>`;
  }).join("");
  return chunkRAJSISPT_cjs.renderSvgPreview(width, height, "", frame + lines);
}

// src/pptx/render/ribbon-galleries/bullets-gallery.ts
function textElement2(ctx) {
  return ctx.element && pptx.hasTextProperties(ctx.element) ? ctx.element : null;
}
function build(ctx) {
  const element = textElement2(ctx);
  const none = {
    id: "none",
    labelKey: "pptx.gallery.bullets.none",
    label: "None",
    previewSvg: listTileSvg(null),
    applied: element !== null && hasBulletLibrary(element, null)
  };
  return {
    id: "bullets",
    labelKey: "pptx.gallery.bullets.title",
    label: "Bullets",
    disabled: element === null,
    sections: [
      {
        id: "library",
        titleKey: "pptx.gallery.bullets.library",
        title: "Bullet Library",
        columns: 4,
        tileWidth: LIST_TILE.width,
        tileHeight: LIST_TILE.height,
        items: [
          none,
          ...BULLET_LIBRARY.map((spec) => ({
            id: spec.key,
            labelKey: `pptx.gallery.bullets.${spec.key}`,
            label: spec.label,
            previewSvg: listTileSvg([spec.preview, spec.preview, spec.preview]),
            applied: element !== null && hasBulletLibrary(element, spec)
          }))
        ]
      }
    ]
  };
}
function apply(itemId, ctx) {
  const element = textElement2(ctx);
  const spec = BULLET_LIBRARY.find((candidate) => candidate.key === itemId);
  if (!element || !spec && itemId !== "none") {
    return null;
  }
  return {
    kind: "element",
    elementId: element.id,
    patch: applyBulletLibrary(element, spec ?? null)
  };
}
var BULLETS_GALLERY = { build, apply };

// src/ribbon/color-preview.ts
var num2 = (value) => String(Math.round(value * 100) / 100);
function swatchStripSvg(colors, size) {
  const w = size.width / Math.max(colors.length, 1);
  const body = colors.map(
    (color, i) => `<rect x="${num2(i * w)}" y="0" width="${num2(w)}" height="${size.height}" fill="${chunkRAJSISPT_cjs.safeColor(color, "#808080")}"/>`
  ).join("");
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, "", body);
}

// src/chart/gallery-tiles.ts
function num3(value) {
  return String(Math.round(value * 100) / 100);
}
var HEIGHTS = [0.55, 0.8, 0.4, 0.95, 0.7, 0.5];
function columnChartTileSvg(colors, size) {
  const series = colors.slice(0, 4);
  const pad = 4;
  const plotW = size.width - pad * 2;
  const plotH = size.height - pad * 2;
  const groupW = plotW / 3;
  const barW = groupW * 0.8 / Math.max(series.length, 1);
  const bars = [];
  for (let g = 0; g < 3; g++) {
    series.forEach((color, s) => {
      const h = plotH * (HEIGHTS[(g + s * 2) % HEIGHTS.length] ?? 0.5);
      const x = pad + g * groupW + groupW * 0.1 + s * barW;
      bars.push(
        `<rect x="${num3(x)}" y="${num3(pad + plotH - h)}" width="${num3(barW * 0.9)}" height="${num3(h)}" fill="${chunkRAJSISPT_cjs.safeColor(color, "#808080")}"/>`
      );
    });
  }
  const axis = `<line x1="${pad}" y1="${num3(pad + plotH)}" x2="${num3(pad + plotW)}" y2="${num3(pad + plotH)}" stroke="#A6A6A6" stroke-width="0.75"/>`;
  const bg = `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`;
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, "", bg + bars.join("") + axis);
}
var INK = "#7F7F7F";
var ACCENT = "#4472C4";
function chartLayoutTileSvg(sketch, size) {
  const parts = [
    `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`
  ];
  let top = 3;
  let bottom = size.height - 3;
  let left = 3;
  let right = size.width - 3;
  const bar = (x, y, w2, h, color = INK) => parts.push(
    `<rect x="${num3(x)}" y="${num3(y)}" width="${num3(w2)}" height="${num3(h)}" fill="${color}"/>`
  );
  if (sketch.title) {
    bar(size.width * 0.3, top, size.width * 0.4, 3);
    top += 6;
  }
  if (sketch.legend === "t") {
    bar(size.width * 0.35, top, size.width * 0.3, 2, ACCENT);
    top += 5;
  } else if (sketch.legend === "b" && !sketch.dataTable) {
    bar(size.width * 0.35, bottom - 2, size.width * 0.3, 2, ACCENT);
    bottom -= 5;
  } else if (sketch.legend === "r") {
    bar(right - 6, (top + bottom) / 2 - 5, 6, 10, ACCENT);
    right -= 9;
  } else if (sketch.legend === "l") {
    bar(left, (top + bottom) / 2 - 5, 6, 10, ACCENT);
    left += 9;
  }
  if (sketch.dataTable) {
    const rows = 3;
    for (let r = 0; r < rows; r++) {
      parts.push(
        `<rect x="${num3(left + 4)}" y="${num3(bottom - (rows - r) * 3)}" width="${num3(right - left - 4)}" height="3" fill="none" stroke="${INK}" stroke-width="0.5"/>`
      );
    }
    bottom -= rows * 3 + 2;
  }
  if (sketch.catAxisTitle) {
    bar((left + right) / 2 - 6, bottom - 2, 12, 2);
    bottom -= 4;
  }
  if (sketch.valAxisTitle) {
    bar(left, (top + bottom) / 2 - 6, 2, 12);
    left += 4;
  }
  if (sketch.valueAxis) {
    left += 3;
  }
  const plotH = bottom - top;
  if (sketch.majorGridlines || sketch.minorGridlines) {
    const lines = sketch.minorGridlines ? 6 : 3;
    for (let i = 0; i < lines; i++) {
      const y = top + plotH * i / lines;
      parts.push(
        `<line x1="${num3(left)}" y1="${num3(y)}" x2="${num3(right)}" y2="${num3(y)}" stroke="#D9D9D9" stroke-width="${sketch.minorGridlines && i % 2 ? "0.4" : "0.7"}"/>`
      );
    }
  }
  const heights = [0.5, 0.8, 0.65];
  const w = (right - left) / 7;
  heights.forEach((h, i) => {
    const x = left + w * (1 + i * 2);
    bar(x, bottom - plotH * h, w, plotH * h, ACCENT);
    if (sketch.dataLabels) {
      bar(x + w * 0.2, bottom - plotH * h - 2.5, w * 0.6, 1.5);
    }
  });
  parts.push(
    `<line x1="${num3(left)}" y1="${num3(bottom)}" x2="${num3(right)}" y2="${num3(bottom)}" stroke="${INK}" stroke-width="0.6"/>`
  );
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, "", parts.join(""));
}

// src/chart/design-galleries.ts
var CHART_STYLE_TILE = { width: 60, height: 44 };
var CHART_COLOR_TILE = { width: 96, height: 14 };
var CHART_LAYOUT_TILE = { width: 56, height: 44 };
function chartStyleGallerySection(appliedId) {
  return {
    id: "styles",
    columns: 6,
    tileWidth: CHART_STYLE_TILE.width,
    tileHeight: CHART_STYLE_TILE.height,
    items: chart.CHART_STYLE_PRESETS.map((preset) => ({
      id: preset.id,
      label: preset.label,
      labelTemplate: preset.label,
      previewSvg: columnChartTileSvg(preset.colors(), CHART_STYLE_TILE),
      applied: preset.id === appliedId
    }))
  };
}
var COLOR_GROUPS = [
  ["colorful", "Colorful", "Colorful Palette {n}"],
  ["monochromatic", "Monochromatic", "Monochromatic Palette {n}"]
];
function colorItem(palette, scheme, template, appliedId) {
  const count = palette.group === "colorful" ? Math.max(palette.base.length, 6) : 6;
  return {
    id: String(palette.id),
    label: template.replace("{n}", String(palette.index)),
    labelTemplate: template,
    labelParams: { n: palette.index },
    previewSvg: swatchStripSvg(chart.chartPaletteColors(palette, count, scheme), CHART_COLOR_TILE),
    applied: palette.id === appliedId
  };
}
function chartColorGallerySections(scheme, appliedId) {
  return COLOR_GROUPS.map(([group, title, template]) => ({
    id: group,
    title,
    columns: 1,
    tileWidth: CHART_COLOR_TILE.width,
    tileHeight: CHART_COLOR_TILE.height,
    items: chart.CHART_COLOR_PALETTES.filter((palette) => palette.group === group).map(
      (palette) => colorItem(palette, scheme, template, appliedId)
    )
  }));
}
function chartQuickLayoutGallerySection(appliedN) {
  return {
    id: "layouts",
    columns: 4,
    tileWidth: CHART_LAYOUT_TILE.width,
    tileHeight: CHART_LAYOUT_TILE.height,
    items: chart.CHART_QUICK_LAYOUTS.map((layout) => ({
      id: `layout${layout.n}`,
      label: `Layout ${layout.n}`,
      labelTemplate: "Layout {n}",
      labelParams: { n: layout.n },
      previewSvg: chartLayoutTileSvg(layout, CHART_LAYOUT_TILE),
      applied: layout.n === appliedN
    }))
  };
}
function chartQuickLayoutItemNumber(id) {
  const match = /^layout(\d+)$/u.exec(id);
  const n = match ? Number(match[1]) : NaN;
  return chart.CHART_QUICK_LAYOUTS.some((layout) => layout.n === n) ? n : void 0;
}

// src/pptx/render/ribbon-galleries/chart-colors-gallery.ts
function chartDataOf(element) {
  return element?.type === "chart" ? element.chartData : void 0;
}
function coloursByPoint(chartData) {
  return Boolean(chartData.varyColors) && chartData.series.length <= 1;
}
function applyChartColorPalette(chartData, palette, ctx) {
  const scheme = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
  const cleared = chartData.series.map(clearSeriesColor);
  if (coloursByPoint(chartData)) {
    const count = Math.max(chartData.categories.length, 1);
    return {
      ...chartData,
      series: cleared,
      colorPalette: chart.chartPaletteColors(palette, count, scheme),
      colorMethod: "cycle"
    };
  }
  const colors = chart.chartPaletteColors(palette, cleared.length, scheme);
  const base = palette.meth === "withinLinear" ? [chart.chartPaletteColors(palette, 1, scheme)[0]] : palette.meth === "cycle" ? chart.chartPaletteColors(palette, Math.max(palette.base.length, colors.length), scheme) : colors;
  return {
    ...chartData,
    series: cleared.map((series, i) => ({ ...series, color: colors[i] })),
    colorPalette: base.length ? base : colors,
    colorMethod: palette.meth === "withinLinear" ? "withinLinear" : "cycle"
  };
}
function appliedPaletteId(chartData, ctx) {
  const scheme = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
  const byPoint = coloursByPoint(chartData);
  const current2 = byPoint ? chartData.colorPalette : chartData.series.map((series) => series.color?.toUpperCase());
  if (!current2?.length || current2.some((color) => !color)) {
    return void 0;
  }
  return chart.CHART_COLOR_PALETTES.find((palette) => {
    const expected = chart.chartPaletteColors(palette, current2.length, scheme);
    return expected.every((color, i) => color === current2[i]?.toUpperCase());
  })?.id;
}
var CHART_COLORS_GALLERY = {
  build(ctx) {
    const chartData = chartDataOf(ctx.element);
    const appliedId = chartData ? appliedPaletteId(chartData, ctx) : void 0;
    const sections2 = chartColorGallerySections(chunkRAJSISPT_cjs.galleryColorScheme(ctx), appliedId).map(
      (section) => ({
        id: section.id,
        titleKey: `pptx.gallery.chartColors.section.${section.id}`,
        title: section.title,
        columns: section.columns,
        tileWidth: section.tileWidth,
        tileHeight: section.tileHeight,
        items: section.items.map((entry) => ({
          id: entry.id,
          labelKey: `pptx.gallery.chartColors.${section.id}`,
          labelParams: entry.labelParams,
          label: entry.label,
          previewSvg: entry.previewSvg,
          applied: entry.applied
        }))
      })
    );
    return {
      id: "chartColors",
      labelKey: "pptx.gallery.chartColors.title",
      label: "Change Colors",
      disabled: !chartData || chartData.series.length === 0,
      sections: sections2
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const chartData = chartDataOf(element);
    const palette = chart.findChartColorPalette(Number(itemId));
    if (!element || !chartData || !palette || chartData.series.length === 0) {
      return null;
    }
    return {
      kind: "element",
      elementId: element.id,
      patch: {
        chartData: applyChartColorPalette(chartData, palette, ctx)
      }
    };
  }
};
var LAYOUT_CHART_TYPES = /* @__PURE__ */ new Set(["bar", "bar3D", "line", "line3D", "area", "area3D"]);
function chartDataOf2(element) {
  return element?.type === "chart" && LAYOUT_CHART_TYPES.has(element.chartData?.chartType ?? "") ? element.chartData : void 0;
}
function isCategoryAxis(axis) {
  return axis.axisType === "catAx" || axis.axisType === "dateAx";
}
function axisTitle(current2, show) {
  return show ? current2 || chart.CHART_QUICK_LAYOUT_AXIS_TITLE : void 0;
}
function applyChartQuickLayout(chartData, layout) {
  const withGrid = patchChartData(chartData, chunkJKGLWPHS_cjs.chartGridlinesPatch(chartData, layout.majorGridlines));
  const axes = (withGrid.axes ?? []).map((axis) => {
    if (axis.axisType === "valAx") {
      return {
        ...axis,
        titleText: axisTitle(axis.titleText, layout.valAxisTitle),
        minorGridlines: layout.minorGridlines,
        deleted: !layout.valueAxis
      };
    }
    if (isCategoryAxis(axis)) {
      return {
        ...axis,
        titleText: axisTitle(axis.titleText, layout.catAxisTitle),
        majorGridlines: false,
        deleted: false
      };
    }
    return axis;
  });
  const style = {
    ...withGrid.style,
    hasTitle: layout.title,
    hasLegend: layout.legend !== null,
    ...layout.legend && { legendPosition: layout.legend },
    ...chartDataLabelsTogglePatch(withGrid.style, layout.dataLabels)
  };
  if (layout.dataLabels) {
    style.dataLabels = { ...style.dataLabels, showValue: true, position: "outEnd" };
  }
  const dataTable = layout.dataTable ? {
    ...chartData.dataTable,
    showHorzBorder: true,
    showVertBorder: true,
    showOutline: true,
    showKeys: true
  } : null;
  const isBar = chartData.chartType === "bar" || chartData.chartType === "bar3D";
  return {
    ...withGrid,
    axes,
    style,
    dataTable,
    ...isBar && { barGapWidth: layout.gapWidth, barOverlap: layout.overlap }
  };
}
function matchesLayout(chartData, layout) {
  const style = chartData.style ?? {};
  const axes = chartData.axes ?? [];
  const valAxis = axes.find((axis) => axis.axisType === "valAx");
  const catAxis = axes.find(isCategoryAxis);
  const legend = style.hasLegend ? style.legendPosition ?? "r" : null;
  const isBar = chartData.chartType === "bar" || chartData.chartType === "bar3D";
  const barMatches = !isBar || (chartData.barGapWidth ?? 150) === layout.gapWidth && (chartData.barOverlap ?? 0) === layout.overlap;
  return barMatches && Boolean(style.hasTitle) === layout.title && legend === layout.legend && Boolean(style.hasDataLabels) === layout.dataLabels && Boolean(chartData.dataTable) === layout.dataTable && Boolean(catAxis?.titleText) === layout.catAxisTitle && Boolean(valAxis?.titleText) === layout.valAxisTitle && chunkJKGLWPHS_cjs.chartGridlinesState(chartData) === layout.majorGridlines && Boolean(valAxis?.minorGridlines) === layout.minorGridlines && !valAxis?.deleted === layout.valueAxis;
}
var CHART_QUICK_LAYOUT_GALLERY = {
  build(ctx) {
    const chartData = chartDataOf2(ctx.element);
    const applied = chartData ? chart.CHART_QUICK_LAYOUTS.find((layout) => matchesLayout(chartData, layout))?.n : void 0;
    const section = chartQuickLayoutGallerySection(applied);
    return {
      id: "chartQuickLayout",
      labelKey: "pptx.gallery.chartQuickLayout.title",
      label: "Quick Layout",
      disabled: !chartData,
      sections: [
        {
          id: section.id,
          columns: section.columns,
          tileWidth: section.tileWidth,
          tileHeight: section.tileHeight,
          items: section.items.map((item4) => ({
            id: item4.id,
            labelKey: "pptx.gallery.chartQuickLayout.layout",
            labelParams: item4.labelParams,
            label: item4.label,
            previewSvg: item4.previewSvg,
            applied: item4.applied
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const chartData = chartDataOf2(element);
    const n = chartQuickLayoutItemNumber(itemId);
    const layout = chart.CHART_QUICK_LAYOUTS.find((entry) => entry.n === n);
    if (!element || !chartData || !layout) {
      return null;
    }
    return {
      kind: "element",
      elementId: element.id,
      patch: { chartData: applyChartQuickLayout(chartData, layout) }
    };
  }
};

// src/pptx/render/ribbon-galleries/chart-styles-gallery.ts
function chartDataOf3(element) {
  return element?.type === "chart" ? element.chartData : void 0;
}
function applyChartStyleGalleryPreset(chartData, presetId) {
  const next = applyChartStylePreset(chartData, presetId);
  if (!next?.colorPalette?.length || chartData.varyColors) {
    return next;
  }
  const palette = next.colorPalette;
  return {
    ...next,
    series: next.series.map((series, i) => ({ ...series, color: palette[i % palette.length] }))
  };
}
var CHART_STYLES_GALLERY = {
  build(ctx) {
    const chartData = chartDataOf3(ctx.element);
    const presets = buildChartStylePresets(chartData ?? { colorPalette: void 0 });
    const section = chartStyleGallerySection(presets.find((preset) => preset.applied)?.id);
    return {
      id: "chartStyles",
      labelKey: "pptx.gallery.chartStyles.title",
      label: "Chart Styles",
      disabled: !chartData,
      sections: [
        {
          ...section,
          items: section.items.map((item4, i) => ({
            id: item4.id,
            labelKey: presets[i].labelKey,
            label: item4.label,
            previewSvg: item4.previewSvg,
            applied: presets[i].applied
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const chartData = chartDataOf3(element);
    const next = chartData ? applyChartStyleGalleryPreset(chartData, itemId) : null;
    if (!element || !next) {
      return null;
    }
    return {
      kind: "element",
      elementId: element.id,
      patch: { chartData: next }
    };
  }
};

// src/pptx/render/ribbon-galleries/table-select-gallery.ts
var ENTRIES2 = [
  { id: "cell", label: "Select Cell", icon: "M5 5h10v10H5z" },
  { id: "column", label: "Select Column", icon: "M3 3h14v14H3zM8 3v14M13 3v14M8 3h5v14H8z" },
  { id: "row", label: "Select Row", icon: "M3 3h14v14H3zM3 8h14M3 13h14M3 8v5h14V8z" },
  { id: "table", label: "Select Table", icon: "M3 3h14v14H3zM3 8h14M3 13h14M8 3v14M13 3v14" }
];
function tile3(path) {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="-8 -5 36 30" role="img" aria-hidden="true"><path d="${path}" fill="none" stroke="currentColor" stroke-width="1.2"/></svg>`;
}
function anchorOf(ctx) {
  return ctx.selectedTableCells?.[0] ?? { row: 0, column: 0 };
}
var TABLE_SELECT_GALLERY = {
  build(ctx) {
    return {
      id: "tableSelect",
      labelKey: "pptx.gallery.tableLayout.select",
      label: "Select",
      disabled: ctx.element?.type !== "table" || !ctx.element.tableData,
      sections: [
        {
          id: "scope",
          columns: 1,
          tileWidth: 36,
          tileHeight: 30,
          list: true,
          items: ENTRIES2.map((entry) => ({
            id: entry.id,
            labelKey: `pptx.gallery.tableLayout.select.${entry.id}`,
            label: entry.label,
            previewSvg: tile3(entry.icon),
            applied: false
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const scope = ENTRIES2.find((entry) => entry.id === itemId)?.id;
    if (element?.type !== "table" || !element.tableData || !scope) {
      return null;
    }
    const data = element.tableData;
    const lastRow = data.rows.length - 1;
    const lastColumn = (data.rows[0]?.cells.length ?? 0) - 1;
    if (lastRow < 0 || lastColumn < 0) {
      return null;
    }
    const at = anchorOf(ctx);
    const row = Math.min(Math.max(at.row, 0), lastRow);
    const column = Math.min(Math.max(at.column, 0), lastColumn);
    const [r0, c0, r1, c1] = {
      cell: [row, column, row, column],
      column: [0, column, lastRow, column],
      row: [row, 0, row, lastColumn],
      table: [0, 0, lastRow, lastColumn]
    }[scope];
    const cells = tableMerge.rectToCells(tableMerge.computeSelectionRect(r0, c0, r1, c1, data));
    return {
      kind: "tableSelection",
      elementId: element.id,
      rowIndex: r0,
      columnIndex: c0,
      ...cells.length > 1 && { selectedCells: cells }
    };
  }
};
function textElement3(ctx) {
  return ctx.element && pptx.hasTextProperties(ctx.element) ? ctx.element : null;
}
function build2(ctx) {
  const element = textElement3(ctx);
  const none = {
    id: "none",
    labelKey: "pptx.gallery.numbering.none",
    label: "None",
    previewSvg: listTileSvg(null),
    applied: element !== null && hasNumberingLibrary(element, null)
  };
  return {
    id: "numbering",
    labelKey: "pptx.gallery.numbering.title",
    label: "Numbering",
    disabled: element === null,
    sections: [
      {
        id: "library",
        titleKey: "pptx.gallery.numbering.library",
        title: "Numbering Library",
        columns: 4,
        tileWidth: LIST_TILE.width,
        tileHeight: LIST_TILE.height,
        items: [
          none,
          ...NUMBERING_LIBRARY.map(({ type, label }) => ({
            id: type,
            labelKey: `pptx.gallery.numbering.${type}`,
            label: `Numbered ${label}`,
            previewSvg: listTileSvg([1, 2, 3].map((n) => bulletAutonum.formatAutoNumber(type, n))),
            applied: element !== null && hasNumberingLibrary(element, type)
          }))
        ]
      }
    ]
  };
}
function apply2(itemId, ctx) {
  const element = textElement3(ctx);
  const known = NUMBERING_LIBRARY.some(({ type }) => type === itemId);
  if (!element || !known && itemId !== "none") {
    return null;
  }
  return {
    kind: "element",
    elementId: element.id,
    patch: applyNumberingLibrary(element, known ? itemId : null)
  };
}
var NUMBERING_GALLERY = { build: build2, apply: apply2 };

// src/pptx/render/ribbon-galleries/gallery-colour-sections.ts
var TILE2 = 16;
var HEX2 = /^#[0-9a-f]{6}$/iu;
var MORE_COLORS_ID = "moreColors";
var EYEDROPPER_ID = "eyedropper";
function colourTile(hex2) {
  const fill = HEX2.test(hex2) ? hex2 : "#000000";
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${TILE2}" height="${TILE2}" viewBox="0 0 16 16" role="img" aria-hidden="true"><rect x="0.5" y="0.5" width="15" height="15" fill="${fill}" stroke="currentColor" stroke-opacity="0.35"/></svg>`;
}
function themeColumns(ctx) {
  return ui.buildThemeColorSwatchGrid(ctx.themeColorMap).filter(
    (column) => column.variants.length === 5 && column.variants.every((swatch) => swatch.variant)
  );
}
function themeEntries(columns) {
  const entries2 = columns.map((column) => ({
    id: `theme-${column.scheme}`,
    swatch: column.base
  }));
  for (let step = 0; step < 5; step++) {
    for (const column of columns) {
      const swatch = column.variants[step];
      if (swatch?.variant) {
        entries2.push({
          id: `theme-${column.scheme}-${swatch.variant.kind}-${swatch.variant.percent}`,
          swatch
        });
      }
    }
  }
  return entries2;
}
function themeItem(entry, applied) {
  const { ref, variant, hex: hex2, label } = entry.swatch;
  const columnKey = ui.THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS[ref.scheme] ?? "";
  const columnLabel = label.split(",")[0] ?? label;
  if (!variant) {
    return { id: entry.id, labelKey: columnKey, label, previewSvg: colourTile(hex2), applied };
  }
  return {
    id: entry.id,
    labelKey: ui.THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS[variant.kind],
    labelParams: { percent: variant.percent },
    labelParamKeys: { color: { key: columnKey, fallback: columnLabel } },
    label,
    previewSvg: colourTile(hex2),
    applied
  };
}
function sameRef(a, b) {
  return a !== void 0 && a.scheme === b.scheme && a.lumMod === b.lumMod && a.lumOff === b.lumOff && a.tint === void 0 && a.shade === void 0;
}
function recentColours(ctx) {
  const seen = /* @__PURE__ */ new Set();
  for (const color of ctx.recentColors ?? []) {
    const hex2 = color.trim().toLowerCase();
    if (HEX2.test(hex2)) seen.add(hex2);
  }
  return [...seen];
}
function colourGallerySections(ctx, current2) {
  const hex2 = current2?.hex?.toLowerCase();
  const plain = current2 !== void 0 && current2.ref === void 0;
  const sections2 = [];
  const columns = themeColumns(ctx);
  if (columns.length > 0) {
    sections2.push({
      id: "theme",
      titleKey: "pptx.colorPicker.themeColors",
      title: "Theme Colors",
      columns: columns.length,
      tileWidth: TILE2,
      tileHeight: TILE2,
      items: themeEntries(columns).map(
        (entry) => themeItem(entry, current2 !== void 0 && sameRef(current2.ref, entry.swatch.ref))
      )
    });
  }
  const standardHit = plain && chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.some((swatch) => swatch.hex === hex2);
  sections2.push({
    id: "standard",
    titleKey: "pptx.colorPicker.standardColors",
    title: "Standard Colors",
    columns: chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.length,
    tileWidth: TILE2,
    tileHeight: TILE2,
    items: chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.map((swatch) => ({
      id: `standard-${swatch.id}`,
      labelKey: swatch.labelKey,
      label: swatch.label,
      previewSvg: colourTile(swatch.hex),
      applied: plain && hex2 === swatch.hex
    }))
  });
  const recent = recentColourSection(ctx, plain && !standardHit ? hex2 : void 0);
  if (recent) sections2.push(recent);
  return sections2;
}
function recentColourSection(ctx, active) {
  const recent = recentColours(ctx);
  if (recent.length === 0) return void 0;
  return {
    id: "recent",
    titleKey: "pptx.colorPicker.recentColors",
    title: "Recent Colors",
    columns: chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.length,
    tileWidth: TILE2,
    tileHeight: TILE2,
    items: recent.map((color) => ({
      id: `recent-${color.slice(1)}`,
      labelKey: "pptx.colorPicker.recentColor",
      labelParams: { hex: color.toUpperCase() },
      label: `Recent ${color.toUpperCase()}`,
      previewSvg: colourTile(color),
      applied: active === color
    }))
  };
}
function colourGalleryFooter(moreLabelKey, moreLabel, value) {
  const start = value && HEX2.test(value) ? value.toLowerCase() : void 0;
  return [
    {
      id: MORE_COLORS_ID,
      labelKey: moreLabelKey,
      label: moreLabel,
      input: "color",
      ...start && { value: start }
    },
    {
      id: EYEDROPPER_ID,
      labelKey: "pptx.ribbon.eyedropper",
      label: "Eyedropper",
      input: "eyedropper"
    }
  ];
}
function resolveColourGalleryPick(itemId, ctx, action) {
  if (itemId === MORE_COLORS_ID || itemId === EYEDROPPER_ID) {
    const hex2 = action?.trim().toLowerCase();
    if (!hex2 || !HEX2.test(hex2)) return void 0;
    ctx.rememberColor?.(hex2);
    return { hex: hex2 };
  }
  const standard = chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.find((swatch) => `standard-${swatch.id}` === itemId);
  if (standard) return { hex: standard.hex };
  if (itemId.startsWith("recent-")) {
    const hex2 = `#${itemId.slice("recent-".length)}`.toLowerCase();
    return recentColours(ctx).includes(hex2) ? { hex: hex2 } : void 0;
  }
  const theme = themeEntries(themeColumns(ctx)).find((entry) => entry.id === itemId);
  return theme ? { hex: theme.swatch.hex, ref: { ...theme.swatch.ref } } : void 0;
}

// src/pptx/render/ribbon-galleries/graphics-fill-gallery.ts
var STANDARD = [
  ["black", "#000000"],
  ["white", "#ffffff"],
  ["red", "#ff0000"],
  ["green", "#00b050"],
  ["blue", "#0070c0"]
];
function eligible(element) {
  return (element?.type === "image" || element?.type === "picture") && Boolean(element.svgData || element.svgPath);
}
var gallery = adjustGalleryModule(
  "graphicsFill",
  "pptx.gallery.graphicsFill",
  "Graphics Fill",
  (ctx) => {
    const swatch = (id, labelKey, label, color) => ({
      id,
      labelKey,
      label,
      changes: () => ({ clrRepl: { color } }),
      applied: (effects) => sameHex(effects.clrRepl?.color, color),
      preview: { duotone: [color, color] }
    });
    const presets = STANDARD.map(
      ([name, color]) => swatch(name, `pptx.colorPicker.standard.${name}`, name, color)
    );
    const theme = Array.from({ length: 6 }, (_, i) => {
      const id = `accent${i + 1}`;
      const color = ctx.themeColorMap?.[id];
      return color && /^#[a-f\d]{6}$/i.test(color) ? [swatch(id, `pptx.themeColor.${id}`, `Accent ${i + 1}`, color)] : [];
    }).flat();
    return [
      {
        id: "fill",
        columns: 6,
        presets: [
          {
            id: "original",
            labelKey: "pptx.gallery.pictureColor.recolorNone",
            label: "No Recolor",
            changes: () => ({ clrRepl: void 0 }),
            applied: (effects) => !effects.clrRepl,
            preview: {}
          },
          ...presets,
          ...theme
        ]
      }
    ];
  }
);
var GRAPHICS_FILL_GALLERY = {
  build(ctx) {
    const view = gallery.build(ctx);
    if (!ctx.element || !eligible(ctx.element)) return { ...view, disabled: true, sections: [] };
    const current2 = pictureEffects(ctx.element).clrRepl?.color;
    const presetApplied = view.sections.some(
      (section) => section.items.some((item4) => item4.applied)
    );
    const recent = recentColourSection(ctx, presetApplied ? void 0 : current2?.toLowerCase());
    return {
      ...view,
      sections: recent ? [...view.sections, recent] : view.sections,
      footer: colourGalleryFooter(
        "pptx.gallery.tableDesign.shading.moreColors",
        "More Fill Colors...",
        current2
      )
    };
  },
  apply(id, ctx, action) {
    if (!ctx.element || !eligible(ctx.element)) return null;
    if (id !== MORE_COLORS_ID && id !== EYEDROPPER_ID && !id.startsWith("recent-"))
      return gallery.apply(id, ctx);
    const picked = resolveColourGalleryPick(id, ctx, action);
    if (!picked) return null;
    return {
      kind: "element",
      elementId: ctx.element.id,
      patch: {
        imageEffects: mergeImageEffects(pictureEffects(ctx.element), {
          clrRepl: { color: picked.hex }
        })
      }
    };
  }
};
function presetShapeSections(current2) {
  const selected = geometry.normalizeStShapeType(current2);
  return shapeGallerySections([]).map(({ id, heading, headingKey, items }) => ({
    id,
    title: heading,
    titleKey: headingKey,
    columns: 8,
    tileWidth: 26,
    tileHeight: 26,
    items: items.filter(({ action }) => action.kind === "shape" || action.kind === "actionButton").map(({ id: id2, labelKey, fallback, path }) => ({
      id: id2,
      labelKey,
      label: fallback,
      previewSvg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${SHAPE_THUMB_VIEW_BOX}" width="26" height="26"><path d="${path}" fill="none" stroke="currentColor"/></svg>`,
      applied: id2 === selected
    }))
  }));
}
function pictureTarget(element) {
  return isPictureElement(element) && chunkPOUQZENC_cjs.canInteractWithElement(element, "changeShapeType") && !(element.type !== "media" && "liveFeed" in element && element.liveFeed);
}
var CROP_TO_SHAPE_GALLERY = {
  build({ element }) {
    const media = element?.type === "media";
    return {
      id: "cropToShape",
      labelKey: media ? "pptx.mediaRibbon.changeShape" : "pptx.mediaRibbon.cropToShape",
      label: media ? "Change Shape" : "Crop to Shape",
      disabled: !pictureTarget(element),
      sections: presetShapeSections(
        element?.type === "media" || element?.type === "picture" || element?.type === "image" ? element.shapeType ?? "rect" : void 0
      )
    };
  },
  apply(shapeType, { element }) {
    const item4 = shapeGalleryItem(shapeType);
    if (!pictureTarget(element) || item4?.action.kind !== "shape" && item4?.action.kind !== "actionButton")
      return null;
    const patch = {
      shapeType,
      shapeAdjustments: void 0,
      pathData: void 0,
      customGeometryPaths: void 0,
      customGeometryRawData: void 0,
      ...element.type !== "media" && { cropShape: pptx.cropShapeForPresetGeometry(shapeType) }
    };
    return { kind: "element", elementId: element.id, patch };
  }
};

// src/ribbon/picture-style-tile-svg.ts
var PICTURE_STYLE_TILE = { width: 64, height: 52 };
function num4(value) {
  return String(Math.round(value * 100) / 100);
}
function geometryPath(geom, x, y, w, h) {
  const r = Math.min(w, h);
  const box = (d) => d.replace(/\s+/gu, " ").trim();
  switch (geom) {
    case "ellipse":
      return box(
        `M${num4(x)} ${num4(y + h / 2)} A${num4(w / 2)} ${num4(h / 2)} 0 1 0 ${num4(x + w)} ${num4(y + h / 2)}
				A${num4(w / 2)} ${num4(h / 2)} 0 1 0 ${num4(x)} ${num4(y + h / 2)} Z`
      );
    case "roundRect": {
      const c = r * 0.14;
      return box(
        `M${num4(x + c)} ${num4(y)} H${num4(x + w - c)} Q${num4(x + w)} ${num4(y)} ${num4(x + w)} ${num4(y + c)}
				V${num4(y + h - c)} Q${num4(x + w)} ${num4(y + h)} ${num4(x + w - c)} ${num4(y + h)} H${num4(x + c)}
				Q${num4(x)} ${num4(y + h)} ${num4(x)} ${num4(y + h - c)} V${num4(y + c)} Q${num4(x)} ${num4(y)} ${num4(x + c)} ${num4(y)} Z`
      );
    }
    case "round2DiagRect": {
      const c = r * 0.17;
      return box(
        `M${num4(x + c)} ${num4(y)} H${num4(x + w)} V${num4(y + h - c)} Q${num4(x + w)} ${num4(y + h)} ${num4(x + w - c)} ${num4(y + h)}
				H${num4(x)} V${num4(y + c)} Q${num4(x)} ${num4(y)} ${num4(x + c)} ${num4(y)} Z`
      );
    }
    case "snip2DiagRect": {
      const c = r * 0.17;
      return box(
        `M${num4(x)} ${num4(y)} H${num4(x + w - c)} L${num4(x + w)} ${num4(y + c)} V${num4(y + h)} H${num4(x + c)} L${num4(x)} ${num4(y + h - c)} Z`
      );
    }
    default:
      return `M${num4(x)} ${num4(y)} H${num4(x + w)} V${num4(y + h)} H${num4(x)} Z`;
  }
}
function tiltTransform(spec, cx, cy) {
  const scene = spec.scene;
  if (!scene) {
    return "";
  }
  const rev = scene.rot?.[2] ?? 0;
  if (scene.camera === "orthographicFront") {
    return rev ? ` transform="rotate(${num4(rev / 6e4)} ${num4(cx)} ${num4(cy)})"` : "";
  }
  const lon = scene.rot?.[1] ?? 0;
  const skew = lon > 108e5 ? 8 : lon > 0 ? -8 : 0;
  const lat = scene.rot?.[0] ?? 0;
  const squash = lat > 108e5 ? 0.9 : 1;
  return ` transform="translate(${num4(cx)} ${num4(cy)}) skewY(${skew}) scale(1 ${squash}) translate(${num4(-cx)} ${num4(-cy)})"`;
}
function pictureStyleTileSvg(spec) {
  const id = `gps-${spec.key.replace(/[^\w-]/gu, "_")}`;
  const { width, height } = PICTURE_STYLE_TILE;
  const reflect = spec.reflection !== void 0;
  const pad = 9;
  const x = pad;
  const y = 6;
  const w = width - pad * 2;
  const h = height - y * 2 - (reflect ? 10 : 0);
  const outline = geometryPath(spec.geom, x, y, w, h);
  const stroke = spec.line ? Math.max(1, Math.min(6, spec.line.w / 190500 * 4)) : 0;
  let defs = `<clipPath id="${id}-c"><path d="${outline}"/></clipPath><linearGradient id="${id}-s" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#7ec3ef"/><stop offset="1" stop-color="#d7eefb"/></linearGradient>`;
  let filter = "";
  if (spec.outer) {
    const alpha = /alpha:(\d+)/u.exec(spec.outer.color);
    const opacity = alpha ? Number(alpha[1]) / 1e5 : 1;
    const rad = (spec.outer.dir ?? 0) / 6e4 * Math.PI / 180;
    const dist = Math.min(3, (spec.outer.dist ?? 0) / 38100);
    defs += `<filter id="${id}-f" x="-40%" y="-40%" width="180%" height="180%"><feDropShadow dx="${num4(Math.cos(rad) * dist)}" dy="${num4(Math.sin(rad) * dist)}" stdDeviation="${num4(Math.min(3, spec.outer.blur / 63500))}" flood-color="#000000" flood-opacity="${num4(Math.min(0.8, opacity + 0.2))}"/></filter>`;
    filter = ` filter="url(#${id}-f)"`;
  } else if (spec.softEdge !== void 0) {
    defs += `<filter id="${id}-f" x="-20%" y="-20%" width="140%" height="140%"><feGaussianBlur stdDeviation="2"/></filter>`;
    filter = ` filter="url(#${id}-f)"`;
  }
  const photo = `<g clip-path="url(#${id}-c)"><rect x="${x}" y="${y}" width="${w}" height="${num4(h)}" fill="url(#${id}-s)"/><circle cx="${num4(x + w * 0.72)}" cy="${num4(y + h * 0.3)}" r="${num4(h * 0.13)}" fill="#ffd54a"/><path d="M${x} ${num4(y + h)} L${num4(x + w * 0.35)} ${num4(y + h * 0.5)} L${num4(x + w * 0.6)} ${num4(y + h * 0.75)} L${num4(x + w * 0.78)} ${num4(y + h * 0.55)} L${num4(x + w)} ${num4(y + h * 0.8)} V${num4(y + h)} Z" fill="#4c9a4a"/></g>`;
  const frame = spec.line ? `<path d="${outline}" fill="none" stroke="${chunkRAJSISPT_cjs.safeColor(spec.line.color, "#000000")}" stroke-width="${num4(stroke)}"${spec.line.cmpd ? ` stroke-opacity="0.9"` : ""}/>${spec.line.cmpd ? `<path d="${geometryPath(spec.geom, x + stroke, y + stroke, w - stroke * 2, h - stroke * 2)}" fill="none" stroke="${chunkRAJSISPT_cjs.safeColor(spec.line.color, "#000000")}" stroke-width="0.8"/>` : ""}` : "";
  const bevel = spec.sp3d ? `<path d="${outline}" fill="none" stroke="#ffffff" stroke-opacity="0.45" stroke-width="1" transform="translate(-0.5 -0.5)"/>` : "";
  const body = `${photo}${frame}${bevel}`;
  let out = `<g${tiltTransform(spec, width / 2, y + h / 2)}><g${filter}>${body}</g>`;
  if (reflect) {
    const gy = y + h + 1;
    defs += `<linearGradient id="${id}-rg" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff" stop-opacity="${num4((spec.reflection?.stA ?? 3e4) / 1e5 + 0.2)}"/><stop offset="0.6" stop-color="#fff" stop-opacity="0"/></linearGradient><mask id="${id}-m"><rect x="0" y="${num4(gy)}" width="${width}" height="${num4(h)}" fill="url(#${id}-rg)"/></mask>`;
    out += `<g mask="url(#${id}-m)"><g transform="translate(0 ${num4(gy * 2)}) scale(1 -1)">${body}</g></g>`;
  }
  out += "</g>";
  return chunkRAJSISPT_cjs.renderSvgPreview(width, height, defs, out);
}
function colorSpecXml(spec) {
  const { kind, value, transforms } = drawingml.galleryDrawingColor(spec);
  const node = { "@_val": value };
  for (const transform of transforms) node[`a:${transform.name}`] = { "@_val": transform.value };
  const wrapper = {};
  wrapper[kind === "srgb" ? "a:srgbClr" : "a:schemeClr"] = node;
  return wrapper;
}
function colorSpecOpacity(spec) {
  const match = /\balpha:(\d+)/u.exec(spec);
  return match ? Number(match[1]) / 1e5 : void 0;
}
function resolveColorSpec(spec, themeColorMap) {
  const xml = colorSpecXml(spec);
  const overrides = { ...themeColorMap };
  const hex2 = parseDrawingColorChoice(xml, overrides) ?? "#000000";
  const ref = pptx.themeColorRefFromColorChoice(xml);
  const opacity = colorSpecOpacity(spec);
  return { hex: hex2, xml, ...ref && { ref }, ...opacity !== void 0 && { opacity } };
}

// src/pptx/render/ribbon-galleries/picture-styles-patch.ts
var EMU_PER_PX2 = 9525;
function round2(value) {
  return Math.round(value * 100) / 100;
}
function outerShadowStyle(spec) {
  const { hex: hex2, opacity } = resolveColorSpec(spec.color, void 0);
  const colorXml = colorSpecXml(spec.color);
  const angle = (spec.dir ?? 0) / 6e4;
  const out = {
    shadowColor: hex2,
    shadowBlur: spec.blur / EMU_PER_PX2,
    shadowAngle: angle,
    shadowRotateWithShape: false,
    outerShadowXml: colorXml,
    outerShadowOriginalColor: hex2,
    ...opacity !== void 0 && { shadowOpacity: opacity, outerShadowOriginalOpacity: opacity },
    ...spec.sx !== void 0 && { shadowScaleX: spec.sx },
    ...spec.sy !== void 0 && { shadowScaleY: spec.sy },
    ...spec.kx !== void 0 && { shadowSkewX: spec.kx },
    ...spec.ky !== void 0 && { shadowSkewY: spec.ky },
    ...spec.algn && { shadowAlignment: spec.algn }
  };
  const dist = (spec.dist ?? 0) / EMU_PER_PX2;
  const rad = angle * Math.PI / 180;
  out.shadowDistance = dist;
  out.shadowOffsetX = round2(Math.cos(rad) * dist);
  out.shadowOffsetY = round2(Math.sin(rad) * dist);
  return out;
}
function shape3dStyle(sp3d) {
  return {
    bevelTopType: sp3d.bevelPrst ?? "circle",
    ...sp3d.bevelW !== void 0 && { bevelTopWidth: sp3d.bevelW },
    bevelTopHeight: sp3d.bevelH,
    ...sp3d.contourW !== void 0 && { contourWidth: sp3d.contourW },
    ...sp3d.contourClr && { contourColor: sp3d.contourClr },
    ...sp3d.material && { presetMaterial: sp3d.material },
    ...sp3d.extrusionH !== void 0 && { extrusionHeight: sp3d.extrusionH },
    ...sp3d.extrusionClr && { extrusionColor: sp3d.extrusionClr }
  };
}
function lineStyle(spec) {
  const line = spec.line;
  if (!line) {
    return { strokeFillMode: "none", strokeWidth: 0, strokeColor: "transparent" };
  }
  return {
    strokeWidth: line.w / EMU_PER_PX2,
    strokeFillMode: "solid",
    strokeColor: line.color,
    strokeColorXml: colorSpecXml(line.color),
    lineCap: line.cap,
    ...line.dash && { strokeDash: "solid" },
    ...line.miter && { lineJoin: "miter", miterLimit: 8e5 },
    ...line.cmpd && { compoundLine: line.cmpd }
  };
}
function pictureStyleShapeStyle(spec, element) {
  const style = {
    ...shapeStyleWithoutFormatting(element),
    effectListXml: {},
    styleMatrixReset: true
  };
  if (spec.fill) {
    const fill = resolveColorSpec(spec.fill, void 0);
    Object.assign(style, { fillMode: "solid", fillColor: fill.hex, fillColorXml: fill.xml });
  }
  Object.assign(style, lineStyle(spec));
  if (spec.outer) {
    Object.assign(style, outerShadowStyle(spec.outer));
  }
  if (spec.innerBlur !== void 0) {
    Object.assign(style, {
      innerShadowColor: "#000000",
      innerShadowBlur: spec.innerBlur / EMU_PER_PX2,
      innerShadowXml: colorSpecXml("#000000"),
      innerShadowOriginalColor: "#000000"
    });
  }
  if (spec.reflection) {
    Object.assign(style, {
      reflectionBlurRadius: drawingml.PICTURE_REFLECTION_BLUR_EMU / EMU_PER_PX2,
      reflectionStartOpacity: spec.reflection.stA / 1e5,
      reflectionEndPosition: spec.reflection.endPos / 1e5,
      reflectionDirection: 90,
      reflectionDistance: drawingml.PICTURE_REFLECTION_DISTANCE_EMU / EMU_PER_PX2,
      reflectionScaleY: -1e5,
      reflectionAlignment: "bl",
      reflectionRotateWithShape: false
    });
  }
  if (spec.softEdge !== void 0) {
    style.softEdgeRadius = spec.softEdge / EMU_PER_PX2;
  }
  if (spec.scene) {
    style.scene3d = drawingml.pictureStyleScene3D(spec.scene);
  }
  if (spec.sp3d) {
    style.shape3d = shape3dStyle(spec.sp3d);
  }
  return style;
}
function pictureStylePatch(spec, element) {
  return {
    shapeType: spec.geom,
    shapeAdjustments: spec.adj ? { ...spec.adj } : void 0,
    cropShape: pptx.cropShapeForPresetGeometry(spec.geom),
    pathData: void 0,
    customGeometryPaths: void 0,
    customGeometryRawData: void 0,
    shapeStyle: pictureStyleShapeStyle(spec, element)
  };
}

// src/pptx/render/ribbon-galleries/picture-styles-gallery.ts
var KEY4 = "pptx.gallery.pictureStyles";
var EMU_PER_PX3 = 9525;
function near(value, expected, tolerance = 0.05) {
  return Math.abs((value ?? 0) - expected) <= tolerance;
}
function pictureStyleMatches(spec, element) {
  const shapeType = element.shapeType ?? "rect";
  if (pptx.getShapeType(shapeType) !== pptx.getShapeType(spec.geom)) {
    return false;
  }
  const style = element.shapeStyle ?? {};
  const hasLine = style.strokeFillMode !== "none" && (style.strokeWidth ?? 0) > 0;
  if (spec.line) {
    if (!hasLine || !near(style.strokeWidth, spec.line.w / EMU_PER_PX3) || (style.strokeColor ?? "").toUpperCase() !== spec.line.color || (style.compoundLine ?? void 0) !== spec.line.cmpd) {
      return false;
    }
  } else if (hasLine) {
    return false;
  }
  return near(style.shadowBlur, (spec.outer?.blur ?? 0) / EMU_PER_PX3) && near(style.innerShadowBlur, (spec.innerBlur ?? 0) / EMU_PER_PX3) && near(style.reflectionStartOpacity, (spec.reflection?.stA ?? 0) / 1e5, 5e-3) && near(style.softEdgeRadius, (spec.softEdge ?? 0) / EMU_PER_PX3) && near(style.shape3d?.bevelTopHeight, spec.sp3d?.bevelH ?? 0, 1) && (style.scene3d?.cameraPreset ?? void 0) === spec.scene?.camera;
}
function build3(ctx) {
  const element = isPictureElement(ctx.element) ? ctx.element : null;
  return {
    id: "pictureStyles",
    labelKey: `${KEY4}.title`,
    label: "Picture Styles",
    disabled: element === null,
    sections: [
      {
        id: "styles",
        columns: 7,
        tileWidth: PICTURE_STYLE_TILE.width,
        tileHeight: PICTURE_STYLE_TILE.height,
        items: drawingml.PICTURE_STYLES.map((spec) => ({
          id: spec.key,
          labelKey: `${KEY4}.${spec.key}`,
          label: spec.label,
          previewSvg: pictureStyleTileSvg(spec),
          applied: element !== null && pictureStyleMatches(spec, element)
        }))
      }
    ]
  };
}
function apply3(itemId, ctx) {
  const element = ctx.element;
  if (!isPictureElement(element)) {
    return null;
  }
  const spec = drawingml.PICTURE_STYLES.find((candidate) => candidate.key === itemId);
  if (!spec) {
    return null;
  }
  return { kind: "element", elementId: element.id, patch: pictureStylePatch(spec, element) };
}
var PICTURE_STYLES_GALLERY = { build: build3, apply: apply3 };
var EMU_PER_PX4 = 9525;
var EMU_PER_PT = 12700;
var FAMILY_KEYS = {
  shadow: /^(shadow|outerShadow|innerShadow|presetShadow)/u,
  reflection: /^reflection/u,
  glow: /^glow/u,
  softEdge: /^softEdge/u
};
var FAMILY_NODES = {
  shadow: ["outerShdw", "innerShdw", "prstShdw"],
  reflection: ["reflection"],
  glow: ["glow"],
  softEdge: ["softEdge"]
};
function localName(key) {
  return key.split(":").at(-1) ?? key;
}
function withoutListFamily(style, family2) {
  const next = {};
  for (const [key, value] of Object.entries(style)) {
    if (!FAMILY_KEYS[family2].test(key) && !(family2 === "shadow" && key === "shadows")) {
      next[key] = value;
    }
  }
  const list = {};
  for (const [key, value] of Object.entries(style.effectListXml ?? {})) {
    if (!FAMILY_NODES[family2].includes(localName(key))) {
      list[key] = value;
    }
  }
  next.effectListXml = list;
  return next;
}
function prstBlack(alpha) {
  return {
    "a:prstClr": {
      "@_val": "black",
      ...alpha !== void 0 && { "a:alpha": { "@_val": String(alpha) } }
    }
  };
}
function shadowOffsets(distEmu, dir) {
  const rad = dir / 6e4 * Math.PI / 180;
  const dist = distEmu / EMU_PER_PX4;
  return { x: Math.cos(rad) * dist, y: Math.sin(rad) * dist };
}
function withShadowPreset(style, spec) {
  const next = withoutListFamily(style, "shadow");
  if (!spec) {
    return next;
  }
  const opacity = spec.alpha !== void 0 ? spec.alpha / 1e5 : 1;
  const { x, y } = shadowOffsets(spec.distEmu, spec.dir);
  const colorXml = prstBlack(spec.alpha);
  if (spec.kind === "inner") {
    return {
      ...next,
      innerShadowColor: "#000000",
      innerShadowOpacity: opacity,
      innerShadowBlur: spec.blurEmu / EMU_PER_PX4,
      innerShadowOffsetX: x,
      innerShadowOffsetY: y,
      innerShadowXml: colorXml,
      innerShadowOriginalColor: "#000000",
      innerShadowOriginalOpacity: opacity
    };
  }
  return {
    ...next,
    shadowColor: "#000000",
    shadowOpacity: opacity,
    shadowBlur: spec.blurEmu / EMU_PER_PX4,
    shadowAngle: spec.dir / 6e4,
    shadowDistance: spec.distEmu / EMU_PER_PX4,
    shadowOffsetX: x,
    shadowOffsetY: y,
    ...spec.sx !== void 0 && { shadowScaleX: spec.sx },
    ...spec.sy !== void 0 && { shadowScaleY: spec.sy },
    ...spec.kx !== void 0 && { shadowSkewX: spec.kx },
    ...spec.algn && { shadowAlignment: spec.algn },
    outerShadowXml: colorXml,
    outerShadowOriginalColor: "#000000",
    outerShadowOriginalOpacity: opacity
  };
}
function withReflectionPreset(style, spec) {
  const next = withoutListFamily(style, "reflection");
  if (!spec) {
    return next;
  }
  return {
    ...next,
    reflectionBlurRadius: drawingml.REFLECTION_BLUR_EMU / EMU_PER_PX4,
    reflectionStartOpacity: spec.stA / 1e5,
    reflectionEndOpacity: spec.endA / 1e5,
    reflectionEndPosition: spec.endPos / 1e5,
    ...spec.distEmu > 0 && { reflectionDistance: spec.distEmu / EMU_PER_PX4 },
    reflectionDirection: 90,
    reflectionScaleY: -1e5,
    reflectionAlignment: "bl",
    reflectionRotateWithShape: false
  };
}
function withGlow(style, glow) {
  const next = withoutListFamily(style, "glow");
  if (!glow) {
    return next;
  }
  const opacity = drawingml.GLOW_ALPHA / 1e5;
  return {
    ...next,
    glowColor: glow.hex,
    glowRadius: glow.sizePt * EMU_PER_PT / EMU_PER_PX4,
    glowOpacity: opacity,
    glowXml: {
      "a:schemeClr": { "@_val": glow.scheme, "a:alpha": { "@_val": String(drawingml.GLOW_ALPHA) } }
    },
    glowOriginalColor: glow.hex,
    glowOriginalOpacity: opacity
  };
}
function withSoftEdge(style, sizePt) {
  const next = withoutListFamily(style, "softEdge");
  return sizePt ? { ...next, softEdgeRadius: sizePt * EMU_PER_PT / EMU_PER_PX4 } : next;
}
function withBevel(style, preset) {
  const shape3d2 = { ...style.shape3d };
  delete shape3d2.bevelTopType;
  delete shape3d2.bevelTopWidth;
  delete shape3d2.bevelTopHeight;
  if (preset) {
    shape3d2.bevelTopType = preset;
  }
  const next = { ...style, shape3d: Object.keys(shape3d2).length ? shape3d2 : void 0 };
  if (preset && !style.scene3d?.cameraPreset) {
    next.scene3d = {
      ...style.scene3d,
      cameraPreset: "orthographicFront",
      ...drawingml.DEFAULT_SCENE_LIGHT_RIG
    };
  }
  return next;
}
function withRotation(style, preset) {
  const scene = { ...style.scene3d };
  delete scene.cameraRotX;
  delete scene.cameraRotY;
  delete scene.cameraRotZ;
  if (!preset) {
    return style.shape3d?.bevelTopType ? { ...style, scene3d: { ...scene, cameraPreset: "orthographicFront" } } : { ...style, scene3d: void 0 };
  }
  return {
    ...style,
    scene3d: {
      ...drawingml.DEFAULT_SCENE_LIGHT_RIG,
      ...scene,
      cameraPreset: preset
    }
  };
}

// src/pptx/render/ribbon-galleries/shape-effects-entries.ts
var EFFECT_TILE = { width: 48, height: 40 };
var KEY5 = "pptx.gallery.shapeEffects";
function near2(a, b, tolerance = 0.05) {
  return a !== void 0 && Math.abs(a - b) <= tolerance;
}
function sameAngle(a, b) {
  return a !== void 0 && Math.abs(((a - b) % 360 + 540) % 360 - 180) < 0.5;
}
function hasColor(value) {
  return Boolean(value) && value !== "transparent";
}
function accentHex(scheme, ctx) {
  const overrides = { ...ctx.themeColorMap };
  return parseDrawingColorChoice({ "a:schemeClr": { "@_val": scheme } }, overrides) ?? "#4472C4";
}
function shadowMatches(style, spec) {
  const dist = spec.distEmu / EMU_PER_PX4;
  const blur = spec.blurEmu / EMU_PER_PX4;
  const angle = spec.dir / 6e4;
  if (spec.kind === "inner") {
    const x = style.innerShadowOffsetX ?? 0;
    const y = style.innerShadowOffsetY ?? 0;
    return hasColor(style.innerShadowColor) && near2(style.innerShadowBlur, blur) && near2(Math.hypot(x, y), dist) && (dist === 0 || sameAngle(Math.atan2(y, x) * 180 / Math.PI, angle));
  }
  const sx = style.shadowOffsetX ?? 0;
  const sy = style.shadowOffsetY ?? 0;
  const d = style.shadowDistance ?? Math.hypot(sx, sy);
  const a = style.shadowAngle ?? Math.atan2(sy, sx) * 180 / Math.PI;
  return hasColor(style.shadowColor) && !style.presetShadowName && near2(style.shadowBlur, blur) && near2(d, dist) && (dist === 0 || sameAngle(a, angle)) && (style.shadowScaleX ?? 1e5) === (spec.sx ?? 1e5) && (style.shadowScaleY ?? 1e5) === (spec.sy ?? 1e5) && (style.shadowSkewX ?? 0) === (spec.kx ?? 0);
}
function tileEffects(spec) {
  const { x, y } = shadowOffsets(spec.distEmu, spec.dir);
  const clamp2 = (v) => Math.max(-4, Math.min(4, v * 0.6));
  return {
    shadow: {
      color: "#000000",
      opacity: Math.min(0.8, (spec.alpha ?? 1e5) / 1e5 + 0.25),
      blur: Math.min(6, spec.blurEmu / EMU_PER_PX4 / 1.5),
      dx: clamp2(x),
      dy: clamp2(y) + (spec.sy !== void 0 && spec.sy < 0 ? 3 : 0),
      inner: spec.kind === "inner"
    }
  };
}
function tile4(id, color, effects, fill = true) {
  return shapeTileSvg({
    id: `gse-${id}`,
    ...EFFECT_TILE,
    inset: 9,
    fill: fill ? { color } : void 0,
    stroke: fill ? void 0 : { color, width: 1 },
    effects
  });
}
function noneEntry(id, key, label, color, edit, matches2) {
  return { id, labelKey: `${KEY5}.${key}`, label, edit, matches: matches2, preview: () => tile4(id, color) };
}
function shadowEntries(group, specs, color) {
  return specs.map((spec) => {
    const id = `shadow-${group}-${spec.key}`;
    return {
      id,
      labelKey: `${KEY5}.${spec.key}`,
      label: spec.label,
      edit: (style) => withShadowPreset(style, spec),
      matches: (style) => shadowMatches(style, spec),
      preview: () => tile4(id, color, tileEffects(spec))
    };
  });
}
function reflectionEntry(spec, color) {
  const id = `reflection-${spec.key}`;
  return {
    id,
    labelKey: `${KEY5}.${spec.key}`,
    label: spec.label,
    edit: (style) => withReflectionPreset(style, spec),
    matches: (style) => near2(style.reflectionStartOpacity, spec.stA / 1e5, 5e-3) && near2(style.reflectionEndPosition, spec.endPos / 1e5, 5e-3) && near2(style.reflectionDistance ?? 0, spec.distEmu / EMU_PER_PX4),
    preview: () => tile4(id, color, {
      reflection: {
        startOpacity: spec.stA / 1e5,
        endPosition: spec.endPos / 1e5,
        distance: spec.distEmu / EMU_PER_PT / 2
      }
    })
  };
}
function hasReflection(style) {
  return [style.reflectionBlurRadius, style.reflectionStartOpacity, style.reflectionDistance].some(
    (value) => typeof value === "number" && value > 0
  );
}

// src/pptx/render/ribbon-galleries/effect-tile-svg.ts
function num5(value) {
  return String(Math.round(value * 100) / 100);
}
var BEVEL_PROFILES = {
  circle: { rim: 0.3 },
  relaxedInset: { rim: 0.14 },
  cross: { rim: 0.22, double: true },
  coolSlant: { rim: 0.34 },
  angle: { rim: 0.18 },
  softRound: { rim: 0.36 },
  convex: { rim: 0.26 },
  slope: { rim: 0.4 },
  divot: { rim: 0.2, inverted: true },
  riblet: { rim: 0.12, double: true },
  hardEdge: { rim: 0.1 },
  artDeco: { rim: 0.24, double: true }
};
function bevelTileSvg(id, preset, color, size) {
  return cachedTileSvg(
    `bevel:${id}|${preset}|${color}|${size.width}x${size.height}`,
    () => paintBevelTile(id, preset, color, size)
  );
}
function paintBevelTile(id, preset, color, size) {
  const sid = svgId(id);
  const profile = BEVEL_PROFILES[preset] ?? { rim: 0.2 };
  const inset2 = 6;
  const w = size.width - inset2 * 2;
  const h = size.height - inset2 * 2;
  const rim = Math.min(w, h) * profile.rim * 0.5;
  const [lit, dark] = profile.inverted ? ["#000000", "#ffffff"] : ["#ffffff", "#000000"];
  const fill = chunkRAJSISPT_cjs.safeColor(color, "#4472c4");
  const defs = `<linearGradient id="${sid}-l" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="${lit}" stop-opacity="0.65"/><stop offset="0.5" stop-color="${lit}" stop-opacity="0"/><stop offset="0.5" stop-color="${dark}" stop-opacity="0"/><stop offset="1" stop-color="${dark}" stop-opacity="0.45"/></linearGradient>`;
  const ring = (d) => `<rect x="${num5(inset2 + d)}" y="${num5(inset2 + d)}" width="${num5(w - d * 2)}" height="${num5(h - d * 2)}" fill="none" stroke="url(#${sid}-l)" stroke-width="${num5(rim)}"/>`;
  let body = `<rect x="${inset2}" y="${inset2}" width="${num5(w)}" height="${num5(h)}" fill="${fill}"/>`;
  body += ring(rim / 2);
  if (profile.double) {
    body += ring(rim * 1.6);
  }
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, defs, body);
}
function cameraMatrix(preset) {
  const lower = preset.toLowerCase();
  const sign = lower.includes("right") ? -1 : 1;
  if (lower.startsWith("isometric")) {
    if (lower.includes("top") || lower.includes("bottom")) {
      return [0.8, lower.includes("bottom") ? -0.35 : 0.35, 0.45, 0.6];
    }
    return [0.75, 0.35 * sign, 0, 0.8];
  }
  if (lower.startsWith("oblique")) {
    return [0.8, 0, lower.includes("left") ? -0.3 : 0.3, 0.8];
  }
  if (lower.includes("above") || lower.includes("below")) {
    return [0.9, 0, 0, 0.55];
  }
  if (lower.includes("left") || lower.includes("right")) {
    return [0.65, 0.18 * sign, 0, 0.85];
  }
  return [0.8, 0, 0, 0.8];
}
function rotationTileSvg(preset, color, size) {
  return cachedTileSvg(
    `rotation:${preset}|${color}|${size.width}x${size.height}`,
    () => paintRotationTile(preset, color, size)
  );
}
function paintRotationTile(preset, color, size) {
  const [a, b, c, d] = cameraMatrix(preset);
  const cx = size.width / 2;
  const cy = size.height / 2;
  const half = Math.min(size.width, size.height) / 2 - 6;
  const corners = [
    [-1, -1],
    [1, -1],
    [1, 1],
    [-1, 1]
  ].map(([x, y]) => `${num5(cx + (a * x + c * y) * half)},${num5(cy + (b * x + d * y) * half)}`);
  const fill = chunkRAJSISPT_cjs.safeColor(color, "#4472c4");
  return chunkRAJSISPT_cjs.renderSvgPreview(
    size.width,
    size.height,
    "",
    `<polygon points="${corners.join(" ")}" fill="${fill}" stroke="#000000" stroke-opacity="0.25" stroke-width="1"/>`
  );
}
function glowEntries(ctx, base) {
  return drawingml.GLOW_SIZES_PT.flatMap(
    (sizePt) => drawingml.GLOW_ACCENTS.map((scheme, index) => {
      const hex2 = accentHex(scheme, ctx);
      const radius = sizePt * EMU_PER_PT / EMU_PER_PX4;
      const id = `glow-${sizePt}-${index + 1}`;
      return {
        id,
        labelKey: `${KEY5}.glowVariation`,
        labelParams: { size: sizePt, accent: index + 1 },
        label: `Glow: ${sizePt} pt; Accent ${index + 1}`,
        edit: (style) => withGlow(style, { sizePt, scheme, hex: hex2 }),
        matches: (style) => near2(style.glowRadius, radius, 0.1) && style.glowColor?.toLowerCase() === hex2.toLowerCase(),
        preview: () => tile4(id, base, { glow: { color: hex2, opacity: 0.6, radius: Math.min(5, sizePt / 3) } })
      };
    })
  );
}
function softEdgeEntries(base) {
  return drawingml.SOFT_EDGE_SIZES_PT.map((sizePt) => {
    const id = `softEdge-${String(sizePt).replace(".", "_")}`;
    return {
      id,
      labelKey: `${KEY5}.softEdgePoints`,
      labelParams: { size: sizePt },
      label: `${sizePt} Point`,
      edit: (style) => withSoftEdge(style, sizePt),
      matches: (style) => near2(style.softEdgeRadius, sizePt * EMU_PER_PT / EMU_PER_PX4, 0.1),
      preview: () => tile4(id, base, { softEdge: Math.min(6, 1 + sizePt / 6) })
    };
  });
}
function bevelEntries(base) {
  return drawingml.BEVEL_PRESETS.map(({ preset, label }) => {
    const id = `bevel-${preset}`;
    return {
      id,
      labelKey: `${KEY5}.bevel.${preset}`,
      label,
      edit: (style) => withBevel(style, preset),
      matches: (style) => (style.shape3d?.bevelTopType ?? "") === preset,
      preview: () => bevelTileSvg(`gse-${id}`, preset, base, EFFECT_TILE)
    };
  });
}
function rotationSections(base) {
  return drawingml.ROTATION_GROUPS.map((group) => ({
    id: `rotation-${group.key}`,
    title: group.label,
    columns: 4,
    entries: group.cameras.map(({ preset, label }) => ({
      id: `rotation-${preset}`,
      labelKey: `${KEY5}.camera.${preset}`,
      label,
      edit: (style) => withRotation(style, preset),
      matches: (style) => style.scene3d?.cameraPreset === preset,
      preview: () => rotationTileSvg(preset, base, EFFECT_TILE)
    }))
  }));
}
var NONE_ENTRIES = [
  [
    "shadow",
    "Shadow",
    3,
    "noShadow",
    "No Shadow",
    (s) => withShadowPreset(s, null),
    (s) => !hasColor(s.shadowColor) && !hasColor(s.innerShadowColor) && !s.presetShadowName
  ],
  [
    "reflection",
    "Reflection",
    3,
    "noReflection",
    "No Reflection",
    (s) => withReflectionPreset(s, null),
    (s) => !hasReflection(s)
  ],
  [
    "glow",
    "Glow",
    6,
    "noGlow",
    "No Glow",
    (s) => withGlow(s, null),
    (s) => !hasColor(s.glowColor) || !s.glowRadius
  ],
  [
    "softEdge",
    "Soft Edges",
    3,
    "noSoftEdges",
    "No Soft Edges",
    (s) => withSoftEdge(s, null),
    (s) => !s.softEdgeRadius
  ],
  [
    "bevel",
    "Bevel",
    4,
    "noBevel",
    "No Bevel",
    (s) => withBevel(s, null),
    (s) => !s.shape3d?.bevelTopType
  ],
  [
    "rotation",
    "3-D Rotation",
    4,
    "noRotation",
    "No Rotation",
    (s) => withRotation(s, null),
    (s) => !s.scene3d?.cameraPreset || s.scene3d.cameraPreset === "orthographicFront"
  ]
];
function shapeEffectSections(ctx) {
  const base = accentHex("accent1", ctx);
  const none = new Map(
    NONE_ENTRIES.map(([id, title, columns, key, label, edit, matches2]) => [
      id,
      { id, title, columns, entries: [noneEntry(`${id}-none`, key, label, base, edit, matches2)] }
    ])
  );
  const section = (id, title, columns, entries2) => ({
    id,
    title,
    columns,
    entries: entries2
  });
  const noneSection = (id) => none.get(id);
  return [
    noneSection("shadow"),
    section("shadow-outer", "Outer", 3, shadowEntries("outer", drawingml.SHADOW_OUTER_PRESETS, base)),
    section("shadow-inner", "Inner", 3, shadowEntries("inner", drawingml.SHADOW_INNER_PRESETS, base)),
    section(
      "shadow-perspective",
      "Perspective",
      3,
      shadowEntries("perspective", drawingml.SHADOW_PERSPECTIVE_PRESETS, base)
    ),
    noneSection("reflection"),
    section(
      "reflection-variations",
      "Reflection Variations",
      3,
      drawingml.REFLECTION_PRESETS.map((spec) => reflectionEntry(spec, base))
    ),
    noneSection("glow"),
    section("glow-variations", "Glow Variations", 6, glowEntries(ctx, base)),
    noneSection("softEdge"),
    section("softEdge-variations", "Soft Edge Variations", 3, softEdgeEntries(base)),
    noneSection("bevel"),
    section("bevel-variations", "Bevel Variations", 4, bevelEntries(base)),
    noneSection("rotation"),
    ...rotationSections(base)
  ];
}

// src/pptx/render/ribbon-galleries/shape-effects-gallery.ts
function findEntry(itemId, ctx) {
  for (const section of shapeEffectSections(ctx)) {
    const entry = section.entries.find((candidate) => candidate.id === itemId);
    if (entry) {
      return entry;
    }
  }
  return void 0;
}
function build4(ctx) {
  const element = ctx.element;
  const style = element && hasEffectStyle(element) ? element.shapeStyle ?? {} : void 0;
  return {
    id: "shapeEffects",
    labelKey: "pptx.gallery.shapeEffects.title",
    label: "Shape Effects",
    disabled: style === void 0,
    sections: shapeEffectSections(ctx).map((section) => ({
      id: section.id,
      titleKey: `pptx.gallery.shapeEffects.section.${section.id}`,
      title: section.title,
      columns: section.columns,
      tileWidth: EFFECT_TILE.width,
      tileHeight: EFFECT_TILE.height,
      items: section.entries.map((entry) => ({
        id: entry.id,
        labelKey: entry.labelKey,
        ...entry.labelParams && { labelParams: entry.labelParams },
        label: entry.label,
        previewSvg: entry.preview(),
        applied: style !== void 0 && entry.matches(style)
      }))
    }))
  };
}
function apply4(itemId, ctx) {
  const element = ctx.element;
  if (!element || !hasEffectStyle(element)) {
    return null;
  }
  const entry = findEntry(itemId, ctx);
  if (!entry) {
    return null;
  }
  return {
    kind: "element",
    elementId: element.id,
    patch: { shapeStyle: entry.edit(element.shapeStyle ?? {}) }
  };
}
function hasEffectStyle(element) {
  return pptx.hasShapeProperties(element) || element.type === "media" && isPictureElement(element);
}
var SHAPE_EFFECTS_GALLERY = { build: build4, apply: apply4 };

// src/pptx/render/ribbon-galleries/style-matrix-fallback.ts
var LINE_WIDTH_PX = [0, 12700 / 9525, 19050 / 9525, 25400 / 9525];
function idxOf(node) {
  return Number.parseInt(String(node?.["@_idx"] ?? "0"), 10) || 0;
}
function fallbackResolveStyleMatrix(styleXml2, colorMap) {
  const overrides = { ...colorMap };
  const color = (node) => parseDrawingColorChoice(node, overrides);
  const fillRef = styleXml2["a:fillRef"];
  const lnRef = styleXml2["a:lnRef"];
  const effectRef = styleXml2["a:effectRef"];
  const style = {};
  const fillIdx = idxOf(fillRef);
  if (fillIdx === 0) {
    Object.assign(style, { fillMode: "none", fillColor: "transparent", fillOpacity: 0 });
  } else {
    Object.assign(style, { fillMode: "solid", fillColor: color(fillRef), fillRefIdx: fillIdx });
  }
  const lnIdx = idxOf(lnRef);
  if (lnIdx === 0) {
    Object.assign(style, { strokeColor: "transparent", strokeWidth: 0 });
  } else {
    Object.assign(style, {
      strokeColor: color(lnRef),
      strokeWidth: LINE_WIDTH_PX[Math.min(lnIdx, 3)],
      lnRefIdx: lnIdx
    });
  }
  const effectIdx = idxOf(effectRef);
  if (effectIdx > 0) {
    style.effectRefIdx = effectIdx;
  }
  if (effectIdx === 3) {
    Object.assign(style, {
      shadowColor: "#000000",
      shadowOpacity: 0.63,
      shadowBlur: 57150 / 9525,
      shadowOffsetX: 0,
      shadowOffsetY: 19050 / 9525
    });
  }
  const fontRef = styleXml2["a:fontRef"];
  if (fontRef) {
    style.fontRefIdx = String(fontRef["@_idx"] ?? "minor");
  }
  return { shapeStyle: style, fontColor: color(fontRef) };
}

// src/pptx/render/ribbon-galleries/shape-styles-gallery.ts
var TILE3 = { width: 44, height: 32 };
var COLUMN_LABEL_KEYS = {
  dk1: "pptx.themeColor.dark1",
  accent1: "pptx.themeColor.accent1",
  accent2: "pptx.themeColor.accent2",
  accent3: "pptx.themeColor.accent3",
  accent4: "pptx.themeColor.accent4",
  accent5: "pptx.themeColor.accent5",
  accent6: "pptx.themeColor.accent6"
};
var COLUMN_LABELS = {
  dk1: "Dark 1",
  accent1: "Accent 1",
  accent2: "Accent 2",
  accent3: "Accent 3",
  accent4: "Accent 4",
  accent5: "Accent 5",
  accent6: "Accent 6"
};
function resolveTheme(xml, ctx) {
  return ctx.resolveStyleMatrix?.(xml) ?? fallbackResolveStyleMatrix(xml, ctx.themeColorMap);
}
function schemeHex(ref, ctx) {
  const transforms = { "@_val": ref.scheme };
  for (const key of ["lumMod", "lumOff", "shade", "tint"]) {
    if (ref[key] !== void 0) {
      transforms[`a:${key}`] = { "@_val": String(Math.round((ref[key] ?? 0) * 1e5)) };
    }
  }
  const overrides = { ...ctx.themeColorMap };
  return parseDrawingColorChoice({ "a:schemeClr": transforms }, overrides) ?? "#000000";
}
function presetStyle(spec, column, ctx) {
  const scheme = column;
  const style = {};
  if (spec.fill.kind === "none") {
    Object.assign(style, { fillMode: "none", fillColor: "transparent", fillOpacity: 0 });
  } else if (spec.fill.kind === "solid") {
    const ref = {
      scheme,
      ...spec.fill.alpha && { alpha: spec.fill.alpha / 1e5 }
    };
    Object.assign(style, {
      fillMode: "solid",
      fillColor: schemeHex(ref, ctx),
      fillColorRef: ref,
      fillOpacity: spec.fill.alpha ? spec.fill.alpha / 1e5 : 1
    });
  } else {
    const stops = spec.fill.stops.map((stop) => {
      const ref = {
        scheme,
        lumMod: stop.lumMod / 1e5,
        ...stop.lumOff && { lumOff: stop.lumOff / 1e5 }
      };
      return { color: schemeHex(ref, ctx), position: stop.position / 1e3, colorRef: ref };
    });
    Object.assign(style, {
      fillMode: "gradient",
      fillColor: stops[0].color,
      fillGradientStops: stops,
      fillGradientAngle: spec.fill.angle / 6e4,
      fillGradientType: "linear"
    });
  }
  if (spec.lineWidthEmu > 0) {
    Object.assign(style, {
      strokeColor: schemeHex({ scheme }, ctx),
      strokeColorRef: { scheme },
      strokeWidth: spec.lineWidthEmu / 9525
    });
  } else {
    Object.assign(style, { strokeColor: "transparent", strokeWidth: 0 });
  }
  return style;
}
var ZERO_SCRGB = { "a:scrgbClr": { "@_r": "0", "@_g": "0", "@_b": "0" } };
var PRESET_ZERO_REFS = {
  lnRefIdx: 0,
  lnRefColorXml: ZERO_SCRGB,
  fillRefIdx: 0,
  fillRefColorXml: ZERO_SCRGB,
  effectRefIdx: 0,
  effectRefColorXml: ZERO_SCRGB
};
function resolveItem(id, ctx) {
  const parsed = drawingml.parseShapeStylePick(id);
  if (!parsed) {
    return null;
  }
  if (parsed.block === "theme") {
    return resolveTheme(themeShapeStyleXml(parsed.row, parsed.column), ctx);
  }
  const spec = drawingml.SHAPE_PRESET_ROWS[parsed.row];
  const fontScheme = spec.font === "col" ? parsed.column : "lt1";
  return {
    shapeStyle: {
      ...presetStyle(spec, parsed.column, ctx),
      ...PRESET_ZERO_REFS,
      fontRefIdx: "minor",
      fontRefColorXml: { "a:schemeClr": { "@_val": fontScheme } },
      styleMatrixReset: true
    },
    fontColor: schemeHex({ scheme: fontScheme }, ctx)
  };
}
function styleMatches(element, style) {
  if (!element || !pptx.hasShapeProperties(element) || !element.shapeStyle) {
    return false;
  }
  const current2 = element.shapeStyle;
  if ((style.fillRefIdx ?? 0) > 0 || (style.lnRefIdx ?? 0) > 0) {
    return current2.fillRefIdx === style.fillRefIdx && current2.lnRefIdx === style.lnRefIdx && current2.effectRefIdx === style.effectRefIdx && current2.fillColor?.toLowerCase() === style.fillColor?.toLowerCase() && current2.strokeColor?.toLowerCase() === style.strokeColor?.toLowerCase();
  }
  return current2.fillMode === style.fillMode && current2.fillColor?.toLowerCase() === style.fillColor?.toLowerCase() && (current2.strokeWidth ?? 0) === (style.strokeWidth ?? 0);
}
function item2(block, row, rowIndex, col, ctx) {
  const id = `${block}-${rowIndex}-${col}`;
  const column = drawingml.SHAPE_STYLE_COLUMNS[col];
  const resolved = resolveItem(id, ctx);
  const style = resolved?.shapeStyle ?? {};
  return {
    id,
    labelKey: `pptx.gallery.shapeStyles.${row.key}`,
    labelParams: { color: COLUMN_LABELS[column] },
    labelParamKeys: { color: { key: COLUMN_LABEL_KEYS[column], fallback: COLUMN_LABELS[column] } },
    label: `${row.label} - ${COLUMN_LABELS[column]}`,
    previewSvg: shapeTileSvg(tileSpecFromShapeStyle(`gss-${id}`, style, TILE3, resolved?.fontColor)),
    applied: styleMatches(ctx.element, style)
  };
}
function buildShapeStylesGallery(ctx) {
  const block = (kind, rows) => rows.flatMap((row, r) => drawingml.SHAPE_STYLE_COLUMNS.map((_, c) => item2(kind, row, r, c, ctx)));
  return {
    id: "shapeStyles",
    labelKey: "pptx.gallery.shapeStyles.title",
    label: "Shape Styles",
    disabled: !ctx.element || !pptx.hasShapeProperties(ctx.element),
    sections: [
      {
        id: "theme",
        titleKey: "pptx.gallery.shapeStyles.themeStyles",
        title: "Theme Styles",
        columns: 7,
        tileWidth: TILE3.width,
        tileHeight: TILE3.height,
        items: block("theme", drawingml.SHAPE_THEME_STYLE_ROWS)
      },
      {
        id: "presets",
        titleKey: "pptx.gallery.shapeStyles.presets",
        title: "Presets",
        columns: 7,
        tileWidth: TILE3.width,
        tileHeight: TILE3.height,
        items: block("preset", drawingml.SHAPE_PRESET_STYLE_ROWS)
      }
    ]
  };
}
function applyShapeStylesItem(itemId, ctx) {
  const element = ctx.element;
  if (!element || !pptx.hasShapeProperties(element)) {
    return null;
  }
  const resolved = resolveItem(itemId, ctx);
  if (!resolved) {
    return null;
  }
  const shapeStyle = {
    ...shapeStyleWithoutFormatting(element),
    ...resolved.shapeStyle
  };
  return {
    kind: "element",
    elementId: element.id,
    patch: {
      shapeStyle,
      ...recolorInheritedText(element, resolved.fontColor)
    }
  };
}

// src/smartart/definition-tiles.ts
var DEFAULTS = {
  dk1: "#000000",
  lt1: "#FFFFFF",
  dk2: "#44546A",
  lt2: "#E7E6E6",
  accent1: "#4472C4",
  accent2: "#ED7D31",
  accent3: "#A5A5A5",
  accent4: "#FFC000",
  accent5: "#5B9BD5",
  accent6: "#70AD47"
};
var round3 = (value) => String(Math.round(value * 100) / 100);
function rgb(color) {
  const hex2 = color.replace("#", "");
  const full = hex2.length === 3 ? [...hex2].map((c) => c + c).join("") : hex2.slice(0, 6);
  const value = Number.parseInt(full, 16);
  return Number.isNaN(value) ? [68, 114, 196] : [value >> 16, value >> 8 & 255, value & 255];
}
var hex = (channels) => `#${channels.map(
  (c) => Math.round(Math.min(255, Math.max(0, c))).toString(16).padStart(2, "0")
).join("")}`;
function toned(color, tone = 0) {
  const channels = rgb(color);
  return hex(channels.map((c) => tone < 0 ? c * (1 + tone) : c + (255 - c) * tone));
}
function mix(a, b, t) {
  const [x, y] = [rgb(a), rgb(b)];
  return hex(x.map((c, i) => c + ((y[i] ?? c) - c) * t));
}
var resolve = (theme, name) => chunkRAJSISPT_cjs.safeColor(theme[name] ?? DEFAULTS[name], DEFAULTS.accent1);
function smartArtDefinitionFills(entry, theme, count = 3) {
  const { fills, tones, mode } = entry.preview;
  const colors = fills.map((name, i) => toned(resolve(theme, name), tones?.[i]));
  if (!colors.length) return [resolve(theme, "accent1")];
  return Array.from({ length: Math.max(1, count) }, (_, i) => {
    if (mode === "span" && colors.length > 1) {
      const at = (count > 1 ? i / (count - 1) : 0) * (colors.length - 1);
      const low = Math.floor(at);
      return mix(colors[low], colors[Math.min(low + 1, colors.length - 1)], at - low);
    }
    return mode === "cycle" ? colors[i % colors.length] : colors[Math.min(i, colors.length - 1)];
  });
}
function tile5(id, look, size) {
  const safeId = `sad-${id}`.replace(/[^\w-]/gu, "_");
  const pad = 4;
  const gap = 4;
  const w = (size.width - pad * 2 - gap * 2) / 3;
  const h = size.height * 0.46;
  const y = (size.height - h) / 2;
  let defs = "";
  let filter = "";
  if (look.effect > 0) {
    const k = Math.min(look.effect, 3);
    defs += `<filter id="${safeId}-s" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="0" dy="${round3(0.5 * k)}" stdDeviation="${round3(0.4 * k)}" flood-color="#000000" flood-opacity="${round3(0.15 + 0.1 * k)}"/></filter>`;
    filter = ` filter="url(#${safeId}-s)"`;
  }
  if (look.bevel)
    defs += `<linearGradient id="${safeId}-b" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFFFFF" stop-opacity="0.45"/><stop offset="0.5" stop-color="#FFFFFF" stop-opacity="0"/><stop offset="1" stop-color="#000000" stop-opacity="0.2"/></linearGradient>`;
  const boxes = [0, 1, 2].map((i) => {
    const x = pad + i * (w + gap);
    const fill = chunkRAJSISPT_cjs.safeColor(look.fills[i % look.fills.length], DEFAULTS.accent1);
    const attrs = `x="${round3(x)}" y="${round3(y)}" width="${round3(w)}" height="${round3(h)}" rx="${round3(Math.min(w, h) * 0.12)}"`;
    const body = `<rect ${attrs} fill="${fill}" fill-opacity="${round3(look.opacity)}" stroke="${chunkRAJSISPT_cjs.safeColor(look.line, "#FFFFFF")}" stroke-width="${round3(look.lineWidth)}"${filter}/>`;
    return look.bevel ? `${body}<rect ${attrs} fill="url(#${safeId}-b)"/>` : body;
  });
  const group = look.spatial ? `<g transform="translate(0 ${round3(size.height * 0.08)}) skewY(-6)">${boxes.join("")}</g>` : boxes.join("");
  const bg = `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`;
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, defs, bg + group);
}
function smartArtColorDefinitionTileSvg(entry, theme, size) {
  const line = resolve(theme, entry.preview.line);
  const outlined = entry.preview.line !== "lt1";
  return tile5(
    entry.id,
    {
      fills: smartArtDefinitionFills(entry, theme),
      line,
      lineWidth: outlined ? 1.5 : 0.75,
      opacity: entry.preview.transparent ? 0.6 : 1,
      effect: 0,
      bevel: false,
      spatial: false
    },
    size
  );
}
function smartArtStyleDefinitionTileSvg(entry, accent, size) {
  const { line, effect, bevel, camera } = entry.preview;
  return tile5(
    entry.id,
    {
      fills: [chunkRAJSISPT_cjs.safeColor(accent, DEFAULTS.accent1)],
      line: "#FFFFFF",
      lineWidth: line >= 3 ? 1.75 : line > 0 ? 0.75 : 0,
      opacity: 1,
      effect,
      bevel: bevel === true,
      spatial: camera !== void 0
    },
    size
  );
}

// src/pptx/render/ribbon-galleries/smartart-color-patch.ts
function smartArtColorPatch(data, fillColors, uniqueId) {
  const original = data.colorTransform;
  const roles = original?.roleColors ?? Object.fromEntries(
    (original?.labels ?? [{ name: "node0" }, { name: "node1" }]).map((label) => [
      label.name,
      { fill: [], line: [] }
    ])
  );
  const roleColors = Object.fromEntries(
    Object.entries(roles).map(([name, colors]) => [
      name,
      /^node\d+$/u.test(name) ? { ...colors, fill: [...fillColors] } : colors
    ])
  );
  const flat = chunkRAJSISPT_cjs.flattenNodes(data.nodes);
  const shapes = data.drawingShapes;
  return {
    colorTransformDirty: true,
    colorTransform: {
      ...original,
      uniqueId,
      fillColors: [...fillColors],
      lineColors: original?.lineColors ?? [],
      roleColors,
      fillInterpolation: { method: "cycle" },
      labels: original?.labels?.map(
        (label) => /^node\d+$/u.test(label.name) ? { ...label, fill: { ...label.fill, method: "cycle" } } : label
      )
    },
    drawingDirty: Boolean(shapes?.length),
    drawingShapes: shapes?.map((shape, index) => {
      const nodeId = resolveDrawingShapeNodeId(shape, index, shapes, data.nodes);
      const nodeIndex = flat.findIndex((node) => node.id === nodeId);
      return nodeIndex < 0 ? shape : {
        ...shape,
        fillColor: fillColors[nodeIndex % fillColors.length],
        fillGradientStops: void 0,
        fillGradientType: void 0,
        fillGradientAngle: void 0
      };
    })
  };
}
var COLORS = "pptx.gallery.smartArtColors";
var STYLES = "pptx.gallery.smartArtStyles";
var COLOR_VARIANTS = [
  "coloredOutline",
  "coloredFill",
  "gradientRange",
  "gradientLoop",
  "transparentGradientRange"
];
var MAIN_SCHEME = {
  accent0_1: "dark1Outline",
  accent0_2: "dark2Outline",
  accent0_3: "dark2Fill"
};
var STYLE_KEYS = {
  simple1: "simpleFill",
  simple2: "whiteOutline",
  simple3: "subtleEffect",
  simple4: "moderateEffect",
  simple5: "intenseEffect",
  "3d1": "polished",
  "3d2": "inset",
  "3d3": "cartoon",
  "3d4": "powder",
  "3d5": "brickScene",
  "3d6": "flatScene",
  "3d7": "metallicScene",
  "3d8": "sunsetScene",
  "3d9": "birdsEyeScene"
};
function smartArtColorLabel(entry) {
  const main = MAIN_SCHEME[entry.id];
  if (main) return { labelKey: `${COLORS}.${main}` };
  if (entry.id === "colorful1") return { labelKey: `${COLORS}.colorful1` };
  const range = /^colorful(\d)$/u.exec(entry.id);
  if (range)
    return {
      labelKey: `${COLORS}.colorfulRange`,
      labelParams: { from: Number(range[1]), to: Number(range[1]) + 1 }
    };
  const accent = /^accent(\d)_(\d)$/u.exec(entry.id);
  const variant = accent ? COLOR_VARIANTS[Number(accent[2]) - 1] : void 0;
  return variant ? { labelKey: `${COLORS}.${variant}`, labelParams: { accent: Number(accent[1]) } } : { labelKey: `${COLORS}.${entry.id}` };
}
var smartArtStyleLabelKey = (entry) => `${STYLES}.${STYLE_KEYS[entry.id] ?? entry.id}`;
var smartArtColorSectionKey = (id) => `${COLORS}.section.${id}`;
var smartArtStyleSectionKey = (id) => `${STYLES}.section.${id === "3D" ? "threeD" : "bestMatch"}`;
var uniqueIdOf = (xml) => xml ? /\buniqueId="([^"]+)"/u.exec(xml)?.[1] : void 0;
function appliedSmartArtColor(data) {
  const modelId = data.colorScheme && diagram.DIAGRAM_NATIVE_COLOR_FOR_SCHEME[data.colorScheme];
  return diagram.appliedDiagramNativeId("colors", uniqueIdOf(data.builtinColorsXml)) ?? (data.colorTransformDirty ? modelId : void 0) ?? diagram.appliedDiagramNativeId("colors", data.colorTransform?.uniqueId) ?? modelId;
}
function appliedSmartArtStyle(data) {
  return diagram.appliedDiagramNativeId("style", uniqueIdOf(data.builtinQuickStyleXml)) ?? diagram.appliedDiagramNativeId("style", data.quickStyle?.uniqueId) ?? (data.style ? diagram.DIAGRAM_NATIVE_STYLE_FOR_INTENSITY[data.style] : void 0);
}
var nativeColorOf = (itemId) => diagram.findDiagramNativeColor(diagram.appliedDiagramNativeId("colors", `colors/${itemId}`));
var nativeStyleOf = (itemId) => diagram.findDiagramNativeStyle(diagram.appliedDiagramNativeId("style", `style/${itemId}`));
function modelColorScheme(entry) {
  return Object.keys(diagram.DIAGRAM_NATIVE_COLOR_FOR_SCHEME).find(
    (scheme) => diagram.DIAGRAM_NATIVE_COLOR_FOR_SCHEME[scheme] === entry.id
  );
}
function modelStyleIntensity(entry) {
  const exact = Object.keys(diagram.DIAGRAM_NATIVE_STYLE_FOR_INTENSITY).find(
    (style) => diagram.DIAGRAM_NATIVE_STYLE_FOR_INTENSITY[style] === entry.id
  );
  if (exact) return exact;
  return entry.preview.effect >= 3 ? "intense" : entry.preview.effect >= 2 ? "moderate" : "flat";
}
function builtinDefinitionXml(kind, uniqueId) {
  const library = chunkRAJSISPT_cjs.smartArtBuiltinLayouts();
  return library?.findBuiltinSmartArtStyleDefinition(kind, uniqueId) ? library.loadBuiltinSmartArtStyleDefinitionXml(kind, uniqueId) : void 0;
}

// src/pptx/render/ribbon-galleries/smartart-colors-gallery.ts
var TILE4 = { width: 56, height: 36 };
var SMARTART_COLORS_GALLERY = {
  build(ctx) {
    const element = ctx.element;
    const data = element?.type === "smartArt" ? element.smartArtData : void 0;
    const scheme = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
    const fills = data?.colorTransform?.fillColors?.map((color) => color.toLowerCase());
    const matched = fills?.length ? diagram.DIAGRAM_NATIVE_COLOR_ENTRIES.find(
      (entry) => entry.preview.fills.length === fills.length && smartArtDefinitionFills(entry, { ...scheme }, fills.length).every(
        (color, index) => color.toLowerCase() === fills[index]
      )
    )?.id : void 0;
    const current2 = data ? appliedSmartArtColor(data) ?? matched ?? (fills?.length ? void 0 : "colorful1") : void 0;
    const sections2 = diagram.DIAGRAM_NATIVE_COLOR_SECTIONS.map((section) => ({
      id: section.id,
      titleKey: smartArtColorSectionKey(section.id),
      title: section.title,
      columns: 5,
      tileWidth: TILE4.width,
      tileHeight: TILE4.height,
      items: diagram.DIAGRAM_NATIVE_COLOR_ENTRIES.filter((entry) => entry.category === section.id).map(
        (entry) => {
          const { labelKey, labelParams } = smartArtColorLabel(entry);
          return {
            id: entry.id,
            labelKey,
            ...labelParams && { labelParams },
            label: entry.name,
            previewSvg: smartArtColorDefinitionTileSvg(entry, { ...scheme }, TILE4),
            applied: current2 === entry.id
          };
        }
      )
    }));
    return {
      id: "smartArtColors",
      labelKey: "pptx.gallery.smartArtColors.title",
      label: "Change Colors",
      disabled: !data,
      sections: sections2
    };
  },
  apply(itemId, ctx) {
    const entry = nativeColorOf(itemId);
    const data = ctx.element?.type === "smartArt" ? ctx.element.smartArtData : void 0;
    if (!entry || !data) return null;
    const fills = smartArtDefinitionFills(
      entry,
      { ...chunkRAJSISPT_cjs.galleryColorScheme(ctx) },
      Math.max(1, chunkRAJSISPT_cjs.flattenNodes(data.nodes).length)
    );
    const xml = builtinDefinitionXml("colors", entry.uniqueId);
    const patch = chunkRAJSISPT_cjs.smartArtElementPatch(ctx.element, {
      colorScheme: modelColorScheme(entry),
      ...smartArtColorPatch(data, fills, entry.uniqueId),
      // Until the SmartArt library has loaded, save merges the fills into the existing part.
      builtinColorsXml: xml
    });
    return patch ? { kind: "element", ...patch } : null;
  }
};
var NEEDS_NODE = {
  key: "pptx.gallery.smartArtCommand.needsNode",
  text: "The SmartArt hierarchy does not allow this command for the current selection."
};
var SMARTART_NODE_COMMANDS = [
  ["promote", "smartArtPromote"],
  ["demote", "smartArtDemote"],
  ["moveUp", "smartArtMoveUp"],
  ["moveDown", "smartArtMoveDown"]
];
function topLevelIds(data) {
  const ids = new Set(data.nodes.map((node) => node.id));
  return data.nodes.filter((node) => !node.parentId || !ids.has(node.parentId)).map((node) => node.id);
}
function lastTopLevelId(data) {
  return topLevelIds(data).at(-1);
}
function selectedNodeId(data, ctx) {
  const id = ctx.selectedSmartArtNodeId;
  if (!id) {
    return void 0;
  }
  return data.nodes.some((node) => node.id === id) ? id : void 0;
}
function resolveNodeOpTarget(data, ctx, op, searchFromEnd) {
  const explicit = selectedNodeId(data, ctx);
  if (explicit) {
    return op(data, explicit) !== data ? explicit : void 0;
  }
  const nodes = data.nodes;
  if (searchFromEnd) {
    for (let i = nodes.length - 1; i >= 0; i -= 1) {
      const node = nodes[i];
      if (node && op(data, node.id) !== data) {
        return node.id;
      }
    }
    return void 0;
  }
  for (const node of nodes) {
    if (op(data, node.id) !== data) {
      return node.id;
    }
  }
  return void 0;
}
function viaData(element, next, current2) {
  if (!next || next === current2) {
    return null;
  }
  const patch = chunkRAJSISPT_cjs.smartArtElementPatch(element, next);
  return patch ? { kind: "element", ...patch } : null;
}
var SPECS = [
  {
    id: "smartArtAddShape",
    labelKey: "pptx.gallery.smartArtCommand.addShape",
    label: "Add Shape",
    iconPath: "M3 4h14v12H3zM10 7v6M7 10h6",
    run: (data, ctx) => viaData(
      ctx.element,
      pptx.addSmartArtNode(data, "", selectedNodeId(data, ctx) ?? lastTopLevelId(data)),
      data
    )
  },
  {
    id: "smartArtAddShapeBefore",
    labelKey: "pptx.gallery.smartArtCommand.addShapeBefore",
    label: "Add Shape Before",
    iconPath: "M8 4h9v12H8zM4 10h6M4 10l2-2M4 10l2 2",
    run: (data, ctx) => viaData(
      ctx.element,
      pptx.addSmartArtNodeBefore(data, "", selectedNodeId(data, ctx) ?? topLevelIds(data)[0]),
      data
    )
  },
  {
    id: "smartArtAddShapeAbove",
    labelKey: "pptx.gallery.smartArtCommand.addShapeAbove",
    label: "Add Shape Above",
    iconPath: "M5 3h10v5H5zM5 12h10v5H5zM10 8v4",
    run: (data, ctx) => {
      const target2 = selectedNodeId(data, ctx) ?? lastTopLevelId(data);
      return target2 ? viaData(ctx.element, pptx.addSmartArtNodeAbove(data, target2, ""), data) : null;
    }
  },
  {
    id: "smartArtAddBullet",
    labelKey: "pptx.gallery.smartArtCommand.addBullet",
    label: "Add Bullet",
    iconPath: "M4 6h.01M8 6h8M4 10h.01M8 10h8M4 14h.01M8 14h8",
    run: (data, ctx) => viaData(
      ctx.element,
      pptx.addSmartArtNodeAsChild(data, selectedNodeId(data, ctx) ?? lastTopLevelId(data), ""),
      data
    )
  },
  {
    id: "smartArtTextPane",
    labelKey: "pptx.gallery.smartArtCommand.textPane",
    label: "Text Pane",
    iconPath: "M3 3.5h14v13H3zM7 3.5v13M10 7h5M10 10h5",
    run: () => ({ kind: "command", command: "smartArtTextPane" })
  },
  {
    id: "smartArtPromote",
    labelKey: "pptx.gallery.smartArtCommand.promote",
    label: "Promote",
    iconPath: "M16 10H5M8 6.5 4.5 10 8 13.5",
    disabledHint: NEEDS_NODE,
    isDisabled: (data, ctx) => !resolveNodeOpTarget(data, ctx, pptx.promoteSmartArtNode, true),
    run: (data, ctx) => {
      const target2 = resolveNodeOpTarget(data, ctx, pptx.promoteSmartArtNode, true);
      return target2 ? viaData(ctx.element, pptx.promoteSmartArtNode(data, target2), data) : null;
    }
  },
  {
    id: "smartArtDemote",
    labelKey: "pptx.gallery.smartArtCommand.demote",
    label: "Demote",
    iconPath: "M4 10h11M12 6.5l3.5 3.5-3.5 3.5",
    disabledHint: NEEDS_NODE,
    isDisabled: (data, ctx) => !resolveNodeOpTarget(data, ctx, pptx.demoteSmartArtNode, true),
    run: (data, ctx) => {
      const target2 = resolveNodeOpTarget(data, ctx, pptx.demoteSmartArtNode, true);
      return target2 ? viaData(ctx.element, pptx.demoteSmartArtNode(data, target2), data) : null;
    }
  },
  {
    id: "smartArtRightToLeft",
    labelKey: "pptx.gallery.smartArtCommand.rightToLeft",
    label: "Right to Left",
    iconPath: "M4 7h12M13 4l3 3-3 3M16 13H4M7 10l-3 3 3 3",
    run: (data, ctx) => {
      const nextDirection = data.presLayoutVars?.direction === "rev" ? "norm" : "rev";
      const next = {
        ...data,
        presLayoutVars: { ...data.presLayoutVars, direction: nextDirection },
        ...data.drawingShapes && data.drawingShapes.length > 0 ? { drawingShapes: [] } : {},
        drawingDirty: true
      };
      return viaData(ctx.element, next, data);
    }
  },
  {
    id: "smartArtMoveUp",
    labelKey: "pptx.gallery.smartArtCommand.moveUp",
    label: "Move Up",
    iconPath: "M10 16V5M6.5 8 10 4.5 13.5 8",
    disabledHint: NEEDS_NODE,
    isDisabled: (data, ctx) => !resolveNodeOpTarget(data, ctx, (d, id) => pptx.reorderSmartArtNode(d, id, -1), true),
    run: (data, ctx) => {
      const target2 = resolveNodeOpTarget(
        data,
        ctx,
        (d, id) => pptx.reorderSmartArtNode(d, id, -1),
        true
      );
      return target2 ? viaData(ctx.element, pptx.reorderSmartArtNode(data, target2, -1), data) : null;
    }
  },
  {
    id: "smartArtMoveDown",
    labelKey: "pptx.gallery.smartArtCommand.moveDown",
    label: "Move Down",
    iconPath: "M10 4v11M6.5 12 10 15.5 13.5 12",
    disabledHint: NEEDS_NODE,
    isDisabled: (data, ctx) => !resolveNodeOpTarget(data, ctx, (d, id) => pptx.reorderSmartArtNode(d, id, 1), false),
    run: (data, ctx) => {
      const target2 = resolveNodeOpTarget(
        data,
        ctx,
        (d, id) => pptx.reorderSmartArtNode(d, id, 1),
        false
      );
      return target2 ? viaData(ctx.element, pptx.reorderSmartArtNode(data, target2, 1), data) : null;
    }
  },
  {
    id: "smartArtResetGraphic",
    labelKey: "pptx.gallery.smartArtCommand.resetGraphic",
    label: "Reset Graphic",
    iconPath: "M4 10a6 6 0 1 0 2-4.5M4 3.5V7h3.5",
    large: true,
    run: (data, ctx) => {
      const element = ctx.element;
      if (element?.type !== "smartArt") return null;
      return {
        kind: "element",
        elementId: element.id,
        patch: {
          smartArtData: pptx.resetSmartArtFormatting(data, element, ctx.themeColorMap)
        }
      };
    }
  },
  {
    id: "smartArtConvert",
    labelKey: "pptx.gallery.smartArtCommand.convert",
    label: "Convert",
    iconPath: "M4 6h8l-2-2M16 14H8l2 2M4 6v3M16 14v-3",
    large: true,
    isDisabled: (data) => data.nodes.length === 0,
    run: (data, ctx) => {
      const element = ctx.element;
      if (element?.type !== "smartArt") {
        return null;
      }
      const elements = pptx.decomposeSmartArt(
        data,
        { x: element.x, y: element.y, width: element.width, height: element.height },
        ctx.themeColorMap ? { ...ctx.themeColorMap } : void 0
      );
      if (!elements || elements.length === 0) {
        return null;
      }
      return { kind: "replaceElement", elementId: element.id, elements };
    }
  }
];
function moduleFor(spec) {
  return {
    build(ctx) {
      const data = ctx.element?.type === "smartArt" ? ctx.element.smartArtData : void 0;
      const disabled = !data || Boolean(spec.isDisabled?.(data, ctx));
      const hint = disabled && data ? spec.disabledHint : void 0;
      return {
        id: spec.id,
        labelKey: spec.labelKey,
        label: spec.label,
        disabled,
        command: {
          iconPath: spec.iconPath,
          large: spec.large,
          hintKey: hint?.key,
          hint: hint?.text
        },
        sections: [
          {
            id: "command",
            columns: 1,
            tileWidth: 0,
            tileHeight: 0,
            items: [
              {
                id: "run",
                labelKey: spec.labelKey,
                label: spec.label,
                previewSvg: "",
                applied: false
              }
            ]
          }
        ]
      };
    },
    apply(itemId, ctx) {
      const data = ctx.element?.type === "smartArt" ? ctx.element.smartArtData : void 0;
      if (itemId !== "run" || !data || spec.isDisabled?.(data, ctx)) {
        return null;
      }
      return spec.run(data, ctx);
    }
  };
}
var SMARTART_COMMAND_MODULES = Object.fromEntries(
  SPECS.map((spec) => [spec.id, moduleFor(spec)])
);
function shape3d(values) {
  const { z, ...rest } = values;
  return { ...rest, ...z !== void 0 ? { positionZ: z } : {} };
}
function text3d(values) {
  const { z: _z, contourWidth: _contour, ...rest } = values;
  return rest;
}
function without3d(value) {
  const { scene3d: _scene, shape3d: _shape, text3d: _text, ...rest } = value;
  return rest;
}
function smartArtQuickStyle3dPreview(data, quickStyleXml) {
  const parsed = diagram.diagramQuickStyle3d(quickStyleXml);
  const picked = new Map(parsed.labels.map((label) => [label.name, label]));
  const labels = (data.quickStyle?.labels ?? []).map(without3d);
  for (const name of picked.keys())
    if (!labels.some((label) => label.name === name)) labels.push({ name });
  const styled = labels.map((label) => {
    const source = picked.get(label.name);
    if (!source) return label;
    return {
      ...label,
      ...source.scene ? { scene3d: source.scene } : {},
      ...source.shape ? { shape3d: shape3d(source.shape) } : {},
      ...source.text ? { text3d: text3d(source.text) } : {}
    };
  });
  const quickStyle = {
    ...without3d({ ...data.quickStyle }),
    labels: styled,
    ...parsed.scene ? { scene3d: parsed.scene } : {}
  };
  const shapes = data.drawingShapes;
  const drawingShapes = shapes?.length ? pptx.applySmartArtQuickStyle3d(shapes.map(without3d), { nodes: data.nodes, quickStyle }) : shapes;
  return { quickStyle, ...drawingShapes ? { drawingShapes } : {} };
}

// src/pptx/render/ribbon-galleries/smartart-styles-gallery.ts
var TILE5 = { width: 56, height: 36 };
var SMARTART_STYLES_GALLERY = {
  build(ctx) {
    const element = ctx.element;
    const data = element?.type === "smartArt" ? element.smartArtData : void 0;
    const intensity = data?.quickStyle?.effectIntensity;
    const current2 = data ? appliedSmartArtStyle(data) ?? (intensity === "intense" ? "simple5" : intensity === "moderate" ? "simple4" : "simple1") : void 0;
    const accent1 = chunkRAJSISPT_cjs.galleryColorScheme(ctx).accent1;
    return {
      id: "smartArtStyles",
      labelKey: "pptx.gallery.smartArtStyles.title",
      label: "SmartArt Styles",
      disabled: !data,
      sections: diagram.DIAGRAM_NATIVE_STYLE_SECTIONS.map((section) => ({
        id: section.id === "3D" ? "threeD" : "bestMatch",
        titleKey: smartArtStyleSectionKey(section.id),
        title: section.title,
        columns: 5,
        tileWidth: TILE5.width,
        tileHeight: TILE5.height,
        items: diagram.DIAGRAM_NATIVE_STYLE_ENTRIES.filter((entry) => entry.category === section.id).map(
          (entry) => ({
            id: entry.id,
            labelKey: smartArtStyleLabelKey(entry),
            label: entry.name,
            previewSvg: smartArtStyleDefinitionTileSvg(entry, accent1, TILE5),
            applied: current2 === entry.id
          })
        )
      }))
    };
  },
  apply(itemId, ctx) {
    const entry = nativeStyleOf(itemId);
    if (!entry) return null;
    const xml = builtinDefinitionXml("style", entry.uniqueId);
    const data = ctx.element?.type === "smartArt" ? ctx.element.smartArtData : void 0;
    const patch = chunkRAJSISPT_cjs.smartArtElementPatch(ctx.element, {
      style: modelStyleIntensity(entry),
      builtinQuickStyleXml: xml,
      // The pick's own 3D, so a 3-D style shows in the editor before the deck is reopened.
      ...xml && data ? smartArtQuickStyle3dPreview(data, xml) : {}
    });
    return patch ? { kind: "element", ...patch } : null;
  }
};

// src/pptx/render/ribbon-galleries/table-border-entries.ts
var OUTSIDE = [
  "outsideTop",
  "outsideBottom",
  "outsideLeft",
  "outsideRight"
];
var INSIDE = ["insideH", "insideV"];
var BORDER_ENTRIES = [
  { id: "bottomBorder", label: "Bottom Border", edges: ["outsideBottom"], path: "M2 18h16" },
  { id: "topBorder", label: "Top Border", edges: ["outsideTop"], path: "M2 2h16" },
  { id: "leftBorder", label: "Left Border", edges: ["outsideLeft"], path: "M2 2v16" },
  { id: "rightBorder", label: "Right Border", edges: ["outsideRight"], path: "M18 2v16" },
  { id: "noBorder", label: "No Border", edges: [...OUTSIDE, ...INSIDE], path: "" },
  {
    id: "allBorders",
    label: "All Borders",
    edges: [...OUTSIDE, ...INSIDE],
    path: "M2 2h16v16H2zM2 10h16M10 2v16"
  },
  { id: "outsideBorders", label: "Outside Borders", edges: OUTSIDE, path: "M2 2h16v16H2z" },
  { id: "insideBorders", label: "Inside Borders", edges: INSIDE, path: "M2 10h16M10 2v16" },
  {
    id: "insideHorizontalBorder",
    label: "Inside Horizontal Border",
    edges: ["insideH"],
    path: "M2 10h16"
  },
  {
    id: "insideVerticalBorder",
    label: "Inside Vertical Border",
    edges: ["insideV"],
    path: "M10 2v16"
  },
  {
    id: "diagonalDownBorder",
    label: "Diagonal Down Border",
    edges: [],
    diagonal: "Down",
    path: "M2 2l16 16"
  },
  {
    id: "diagonalUpBorder",
    label: "Diagonal Up Border",
    edges: [],
    diagonal: "Up",
    path: "M2 18L18 2"
  }
];
function borderTile(entry) {
  const grid = '<path d="M2 2h16v16H2zM2 10h16M10 2v16" fill="none" stroke="currentColor" stroke-opacity="0.35" stroke-dasharray="1 1.5"/>';
  const path = BORDER_ENTRIES.find((candidate) => candidate.id === entry.id)?.path;
  const line = path ? `<path d="${path}" fill="none" stroke="currentColor" stroke-width="1.6"/>` : "";
  return `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 20 20" role="img" aria-hidden="true">${grid}${line}</svg>`;
}

// src/pptx/render/ribbon-galleries/table-borders-gallery.ts
var NONE = { width: 0, color: "transparent", dash: "solid" };
function penLine(pen) {
  return { width: penWidthPx(pen.weight), color: pen.color, dash: pen.dash };
}
var EDGE_KEYS = {
  Top: {
    width: "borderTopWidth",
    color: "borderTopColor",
    dash: "borderTopDash",
    segments: "borderTopDashSegments"
  },
  Bottom: {
    width: "borderBottomWidth",
    color: "borderBottomColor",
    dash: "borderBottomDash",
    segments: "borderBottomDashSegments"
  },
  Left: {
    width: "borderLeftWidth",
    color: "borderLeftColor",
    dash: "borderLeftDash",
    segments: "borderLeftDashSegments"
  },
  Right: {
    width: "borderRightWidth",
    color: "borderRightColor",
    dash: "borderRightDash",
    segments: "borderRightDashSegments"
  }
};
var DIAGONAL_KEYS = {
  Down: { width: "borderDiagDownWidth", color: "borderDiagDownColor" },
  Up: { width: "borderDiagUpWidth", color: "borderDiagUpColor" }
};
function withEdge(style, side, line) {
  const keys = EDGE_KEYS[side];
  const next = { ...style };
  next[keys.width] = line.width;
  next[keys.color] = line.color;
  next[keys.dash] = line.dash;
  delete next[keys.segments];
  return next;
}
function drawn(style, side) {
  const keys = EDGE_KEYS[side];
  const width = style?.[keys.width];
  const color = style?.[keys.color];
  return typeof width === "number" && width > 0 && color !== void 0 && color !== "transparent";
}
function diagonalDrawn(style, diagonal) {
  const width = style?.[DIAGONAL_KEYS[diagonal].width];
  return typeof width === "number" && width > 0;
}
function edgesFor(entry, range, row, column, line) {
  const has = (edge) => entry.edges.includes(edge);
  const inRows = row >= range.minRow && row <= range.maxRow;
  const inColumns = column >= range.minColumn && column <= range.maxColumn;
  const out = [];
  if (inRows && inColumns) {
    const top = row === range.minRow ? has("outsideTop") : has("insideH");
    const bottom = row === range.maxRow ? has("outsideBottom") : has("insideH");
    const left = column === range.minColumn ? has("outsideLeft") : has("insideV");
    const right = column === range.maxColumn ? has("outsideRight") : has("insideV");
    if (top) out.push(["Top", line]);
    if (bottom) out.push(["Bottom", line]);
    if (left) out.push(["Left", line]);
    if (right) out.push(["Right", line]);
    return out;
  }
  if (inColumns && row === range.minRow - 1 && has("outsideTop")) out.push(["Bottom", line]);
  if (inColumns && row === range.maxRow + 1 && has("outsideBottom")) out.push(["Top", line]);
  if (inRows && column === range.minColumn - 1 && has("outsideLeft")) out.push(["Right", line]);
  if (inRows && column === range.maxColumn + 1 && has("outsideRight")) out.push(["Left", line]);
  return out;
}
function restyleFor(entry, range, line, remove) {
  const clear = remove || entry.id === "noBorder";
  const drawWith = clear ? NONE : line;
  return (row, column, style) => {
    let next;
    for (const [side, edgeLine] of edgesFor(entry, range, row, column, drawWith)) {
      next = withEdge(next ?? { ...style }, side, edgeLine);
    }
    const inRange = row >= range.minRow && row <= range.maxRow && column >= range.minColumn && column <= range.maxColumn;
    if (inRange && entry.diagonal && !clear) {
      const keys = DIAGONAL_KEYS[entry.diagonal];
      next = { ...next ?? style };
      next[keys.width] = line.width;
      next[keys.color] = line.color;
    }
    const diagonals = entry.id === "noBorder" ? ["Down", "Up"] : clear && entry.diagonal ? [entry.diagonal] : [];
    if (inRange && diagonals.length > 0) {
      next = { ...next ?? style };
      for (const diagonal of diagonals) {
        delete next[DIAGONAL_KEYS[diagonal].width];
        delete next[DIAGONAL_KEYS[diagonal].color];
      }
    }
    return next;
  };
}
function carries(entry, range, ctx) {
  const data = ctx.element?.type === "table" ? ctx.element.tableData : void 0;
  if (!data || entry.id === "noBorder") return false;
  let checked = 0;
  for (let row = range.minRow; row <= range.maxRow; row++) {
    for (let column = range.minColumn; column <= range.maxColumn; column++) {
      const style = data.rows[row]?.cells[column]?.style;
      if (entry.diagonal) {
        if (!diagonalDrawn(style, entry.diagonal)) return false;
        checked++;
        continue;
      }
      for (const [side] of edgesFor(entry, range, row, column, NONE)) {
        if (!drawn(style, side)) return false;
        checked++;
      }
    }
  }
  return checked > 0;
}
function tableRange(ctx) {
  const data = ctx.element?.type === "table" ? ctx.element.tableData : void 0;
  if (!data || data.rows.length === 0) {
    return null;
  }
  const selected = selectionBounds(ctx.selectedTableCells ?? []);
  if (selected) {
    return selected;
  }
  const columns = Math.max(...data.rows.map((row) => row.cells.length));
  return { minRow: 0, maxRow: data.rows.length - 1, minColumn: 0, maxColumn: columns - 1 };
}
var TABLE_BORDERS_GALLERY = {
  build(ctx) {
    const range = tableRange(ctx);
    return {
      id: "tableBorders",
      labelKey: "pptx.gallery.tableDesign.borders",
      label: "Borders",
      disabled: ctx.element?.type !== "table",
      sections: [
        {
          id: "borders",
          list: true,
          columns: 1,
          tileWidth: 20,
          tileHeight: 20,
          items: BORDER_ENTRIES.map((entry) => ({
            id: entry.id,
            labelKey: `pptx.gallery.tableDesign.border.${entry.id}`,
            label: entry.label,
            previewSvg: borderTile(entry),
            applied: range !== null && carries(entry, range, ctx)
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const entry = BORDER_ENTRIES.find((candidate) => candidate.id === itemId);
    const range = tableRange(ctx);
    if (element?.type !== "table" || !entry || !range) {
      return null;
    }
    const remove = carries(entry, range, ctx);
    return mapCellStyles(element, restyleFor(entry, range, penLine(tablePenOf(ctx)), remove));
  }
};

// src/pptx/render/ribbon-galleries/table-pen-galleries.ts
var LINE_WIDTH = 72;
var LINE_HEIGHT = 12;
function lineTile(dash, weight) {
  const stroke = Math.min(Math.max(weight * 1.6, 1), 10).toFixed(2);
  const unit = Number(stroke);
  const pattern = penDashArray(dash);
  const dashes = pattern ? ` stroke-dasharray="${pattern.split(" ").map((part) => (Number(part) * unit).toFixed(2)).join(" ")}"` : "";
  const cap = dash === "sysDot" ? "round" : "butt";
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${LINE_WIDTH}" height="${LINE_HEIGHT}" viewBox="0 0 ${LINE_WIDTH} ${LINE_HEIGHT}" role="img" aria-hidden="true"><line x1="2" y1="6" x2="70" y2="6" stroke="currentColor" stroke-width="${stroke}" stroke-linecap="${cap}"${dashes}/></svg>`;
}
function setPen(ctx, pen) {
  ctx.tablePen?.set(pen);
  return null;
}
function penGallery(build7, apply6) {
  const module = {
    build(ctx) {
      const store = ctx.tablePen;
      return {
        ...build7(ctx, tablePenOf(ctx)),
        disabled: ctx.element?.type !== "table",
        ...store && {
          live: {
            subscribe: (listener) => store.subscribe(listener),
            rebuild: () => module.build(ctx)
          }
        }
      };
    },
    apply: apply6
  };
  return module;
}
function header(id, key, label) {
  return { id, labelKey: `pptx.gallery.tableDesign.${key}`, label };
}
var TABLE_PEN_STYLE_GALLERY = penGallery(
  (_ctx, pen) => ({
    ...header("tablePenStyle", "penStyle", "Pen Style"),
    sections: [
      {
        id: "dashes",
        list: true,
        columns: 1,
        tileWidth: LINE_WIDTH,
        tileHeight: LINE_HEIGHT,
        items: TABLE_PEN_DASHES.map(({ dash, label }) => ({
          id: dash,
          labelKey: `pptx.gallery.tableDesign.dash.${dash}`,
          label,
          previewSvg: lineTile(dash, 1),
          applied: pen.dash === dash
        }))
      }
    ]
  }),
  (itemId, ctx) => {
    const entry = TABLE_PEN_DASHES.find((candidate) => candidate.dash === itemId);
    return entry ? setPen(ctx, { ...tablePenOf(ctx), dash: entry.dash }) : null;
  }
);
var TABLE_PEN_WEIGHT_GALLERY = penGallery(
  (_ctx, pen) => ({
    ...header("tablePenWeight", "penWeight", "Pen Weight"),
    sections: [
      {
        id: "weights",
        list: true,
        columns: 1,
        tileWidth: LINE_WIDTH,
        tileHeight: LINE_HEIGHT,
        items: TABLE_PEN_WEIGHTS.map((weight) => ({
          id: String(weight),
          labelKey: "pptx.gallery.tableDesign.penWeight.value",
          labelParams: { weight: penWeightText(weight) },
          label: `${penWeightText(weight)} pt`,
          previewSvg: lineTile("solid", weight),
          applied: pen.weight === weight
        }))
      }
    ]
  }),
  (itemId, ctx) => {
    const weight = TABLE_PEN_WEIGHTS.find((candidate) => String(candidate) === itemId);
    return weight === void 0 ? null : setPen(ctx, { ...tablePenOf(ctx), weight });
  }
);
var TABLE_PEN_COLOR_GALLERY = penGallery(
  (ctx, pen) => ({
    ...header("tablePenColor", "penColor", "Pen Color"),
    sections: colourGallerySections(ctx, { hex: pen.color, ref: pen.colorRef }),
    footer: colourGalleryFooter(
      "pptx.gallery.tableDesign.pen.moreColors",
      "More Colors...",
      pen.color
    )
  }),
  (itemId, ctx, action) => {
    const pick = resolveColourGalleryPick(itemId, ctx, action);
    if (!pick) return null;
    const { colorRef: _previous, ...pen } = tablePenOf(ctx);
    return setPen(ctx, { ...pen, color: pick.hex, ...pick.ref && { colorRef: pick.ref } });
  }
);

// src/pptx/render/ribbon-galleries/table-shading-gallery.ts
var NO_FILL = "noFill";
var FILL_KEYS = [
  "backgroundColor",
  "backgroundColorXml",
  "backgroundColorRef",
  "fillMode",
  "gradientFillStops",
  "gradientFillAngle",
  "gradientFillType",
  "gradientFillPathType",
  "gradientFillFocalPoint",
  "gradientFillFillToRect",
  "gradientFillCss",
  "patternFillPreset",
  "patternFillForeground",
  "patternFillBackground",
  "backgroundImageFillPath",
  "backgroundImageFillData"
];
function currentStyle(ctx) {
  const element = ctx.element;
  if (element?.type !== "table" || !element.tableData) {
    return void 0;
  }
  const first = (ctx.selectedTableCells ?? [])[0];
  const cell = first ? element.tableData.rows[first.row]?.cells[first.column] : element.tableData.rows[0]?.cells[0];
  return cell?.style;
}
function solid(style) {
  return style?.backgroundColor !== void 0 && (style.fillMode === void 0 || style.fillMode === "solid");
}
function fillCells(element, cells, fill) {
  return styleCells(
    element,
    cells,
    fill,
    FILL_KEYS.filter((key) => !(key in fill))
  );
}
var TABLE_SHADING_GALLERY = {
  build(ctx) {
    const style = currentStyle(ctx);
    const current2 = solid(style) ? { hex: style?.backgroundColor, ref: style?.backgroundColorRef } : void 0;
    return {
      id: "tableShading",
      labelKey: "pptx.gallery.tableDesign.shading",
      label: "Shading",
      disabled: ctx.element?.type !== "table",
      sections: colourGallerySections(ctx, current2),
      footer: [
        { id: NO_FILL, labelKey: "pptx.gallery.tableDesign.shading.noFill", label: "No Fill" },
        ...colourGalleryFooter(
          "pptx.gallery.tableDesign.shading.moreColors",
          "More Fill Colors...",
          current2?.hex
        )
      ]
    };
  },
  apply(itemId, ctx, action) {
    const element = ctx.element;
    if (element?.type !== "table") {
      return null;
    }
    const cells = ctx.selectedTableCells ?? [];
    if (itemId === NO_FILL) {
      return fillCells(element, cells, { fillMode: "none" });
    }
    const pick = resolveColourGalleryPick(itemId, ctx, action);
    if (!pick) {
      return null;
    }
    return fillCells(element, cells, {
      fillMode: "solid",
      backgroundColor: pick.hex,
      ...pick.ref && { backgroundColorRef: pick.ref }
    });
  }
};

// src/pptx/render/ribbon-galleries/table-cell-margins-gallery.ts
var TWENTIETH_INCH = 4.8;
var TENTH_INCH = 9.6;
var all = (value) => ({
  marginLeft: value,
  marginRight: value,
  marginTop: value,
  marginBottom: value
});
var ENTRIES3 = [
  { id: "normal", label: "Normal", margins: void 0 },
  { id: "none", label: "None", margins: all(0) },
  { id: "narrow", label: "Narrow", margins: all(TWENTIETH_INCH) },
  { id: "wide", label: "Wide", margins: all(TENTH_INCH) }
];
var KEYS = ["marginLeft", "marginRight", "marginTop", "marginBottom"];
function tile6(entry) {
  const inset2 = entry.id === "none" ? 2 : entry.id === "narrow" ? 4 : entry.id === "wide" ? 8 : 6;
  const insetY = entry.id === "normal" ? 4 : inset2;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="0 0 36 30" role="img" aria-hidden="true"><rect x="1.5" y="1.5" width="33" height="27" fill="none" stroke="currentColor"/><rect x="${1.5 + inset2}" y="${1.5 + insetY}" width="${33 - 2 * inset2}" height="${27 - 2 * insetY}" fill="currentColor" opacity="0.35"/></svg>`;
}
function currentStyle2(ctx) {
  const element = ctx.element;
  if (element?.type !== "table" || !element.tableData) {
    return void 0;
  }
  const first = (ctx.selectedTableCells ?? [])[0];
  const cell = first ? element.tableData.rows[first.row]?.cells[first.column] : element.tableData.rows[0]?.cells[0];
  return cell?.style;
}
function matches(entry, style) {
  return KEYS.every((key) => {
    const value = style?.[key];
    const wanted = entry.margins?.[key];
    return wanted === void 0 ? value === void 0 : value !== void 0 && Math.abs(value - wanted) < 0.01;
  });
}
var TABLE_CELL_MARGINS_GALLERY = {
  build(ctx) {
    const style = currentStyle2(ctx);
    return {
      id: "tableCellMargins",
      labelKey: "pptx.gallery.tableLayout.cellMargins",
      label: "Cell Margins",
      disabled: ctx.element?.type !== "table",
      sections: [
        {
          id: "margins",
          columns: 4,
          tileWidth: 36,
          tileHeight: 30,
          items: ENTRIES3.map((entry) => ({
            id: entry.id,
            labelKey: `pptx.gallery.tableLayout.margins.${entry.id}`,
            label: entry.label,
            previewSvg: tile6(entry),
            applied: matches(entry, style)
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const entry = ENTRIES3.find((candidate) => candidate.id === itemId);
    if (element?.type !== "table" || !entry) {
      return null;
    }
    const cells = ctx.selectedTableCells ?? [];
    return entry.margins ? styleCells(element, cells, entry.margins) : styleCells(element, cells, {}, [...KEYS]);
  }
};

// src/pptx/render/ribbon-galleries/table-layout-commands.ts
var NEEDS_CELLS = {
  key: "pptx.gallery.tableLayout.needsCells",
  text: "Select cells in the table to use this command"
};
var NO_VIEW_OPTIONS = {
  key: "pptx.gallery.tableLayout.noViewOptions",
  text: "This viewer does not keep table view options"
};
var IN_INSPECTOR = {
  key: "pptx.gallery.tableLayout.inInspector",
  text: "Set this in the Inspector while the table is selected"
};
var IN_HOME = {
  key: "pptx.gallery.tableLayout.inHome",
  text: "Use Home > Arrange"
};
var hasCells = (t) => t.cells.length > 0;
var align = (key) => {
  return (t) => styleCells(t.element, t.cells, { align: key });
};
var valign = (key) => {
  return (t) => styleCells(t.element, t.cells, { vAlign: key });
};
var SPECS2 = [
  {
    id: "tableViewGridlines",
    key: "viewGridlines",
    label: "View Gridlines",
    iconPath: "M3 3h14v14H3zM3 10h14M10 3v14",
    unavailable: NO_VIEW_OPTIONS,
    toggle: true
  },
  {
    id: "tableDeleteRows",
    key: "deleteRows",
    label: "Delete Rows",
    iconPath: "M3 5h14v4H3zM3 13h14M7 15l6 3M13 15l-6 3",
    enabled: hasCells,
    run: (t) => deleteSelected(t.element, t.cells, "row")
  },
  {
    id: "tableDeleteColumns",
    key: "deleteColumns",
    label: "Delete Columns",
    iconPath: "M5 3h4v14H5zM13 3v14M15 7l3 6M18 7l-3 6",
    enabled: hasCells,
    run: (t) => deleteSelected(t.element, t.cells, "column")
  },
  {
    id: "tableInsertAbove",
    key: "insertAbove",
    label: "Insert Above",
    iconPath: "M3 9h14v8H3zM3 13h14M10 2v5M7.5 4.5h5",
    run: (t) => insertNextToSelection(t.element, t.cells, "above")
  },
  {
    id: "tableInsertBelow",
    key: "insertBelow",
    label: "Insert Below",
    iconPath: "M3 3h14v8H3zM3 7h14M10 13v5M7.5 15.5h5",
    run: (t) => insertNextToSelection(t.element, t.cells, "below")
  },
  {
    id: "tableInsertLeft",
    key: "insertLeft",
    label: "Insert Left",
    iconPath: "M9 3h8v14H9zM13 3v14M2 10h5M4.5 7.5v5",
    run: (t) => insertNextToSelection(t.element, t.cells, "left")
  },
  {
    id: "tableInsertRight",
    key: "insertRight",
    label: "Insert Right",
    iconPath: "M3 3h8v14H3zM7 3v14M13 10h5M15.5 7.5v5",
    run: (t) => insertNextToSelection(t.element, t.cells, "right")
  },
  {
    id: "tableMergeCells",
    key: "mergeCells",
    label: "Merge Cells",
    iconPath: "M3 4h14v12H3zM3 10h4M13 10h4M7 8l3 2-3 2M13 8l-3 2 3 2",
    large: true,
    enabled: (t) => canMergeSelection(t.data, t.cells),
    run: (t) => mergeSelection(t.element, t.cells)
  },
  {
    id: "tableSplitCells",
    key: "splitCells",
    label: "Split Cells",
    iconPath: "M3 4h14v12H3zM10 4v12M7 8 4 10l3 2M13 8l3 2-3 2",
    large: true,
    enabled: (t) => canSplitSelection(t.data, t.cells),
    run: (t) => splitSelection(t.element, t.cells)
  },
  {
    id: "tableDistributeRows",
    key: "distributeRows",
    label: "Distribute Rows",
    iconPath: "M3 3h14M3 10h14M3 17h14M10 4.5v3M10 12.5v3",
    run: (t) => distribute(t.element, t.cells, "row")
  },
  {
    id: "tableDistributeColumns",
    key: "distributeColumns",
    label: "Distribute Columns",
    iconPath: "M3 3v14M10 3v14M17 3v14M4.5 10h3M12.5 10h3",
    run: (t) => distribute(t.element, t.cells, "column")
  },
  {
    id: "tableAlignLeft",
    key: "alignLeft",
    label: "Align Left",
    iconPath: "M3 5h14M3 9h9M3 13h14M3 17h9",
    run: align("left")
  },
  {
    id: "tableAlignCenter",
    key: "alignCenter",
    label: "Center",
    iconPath: "M3 5h14M5.5 9h9M3 13h14M5.5 17h9",
    run: align("center")
  },
  {
    id: "tableAlignRight",
    key: "alignRight",
    label: "Align Right",
    iconPath: "M3 5h14M8 9h9M3 13h14M8 17h9",
    run: align("right")
  },
  {
    id: "tableAlignTop",
    key: "alignTop",
    label: "Align Top",
    iconPath: "M3 3h14M6 6h8v6H6z",
    run: valign("top")
  },
  {
    id: "tableAlignMiddle",
    key: "alignMiddle",
    label: "Center Vertically",
    iconPath: "M3 10h2M15 10h2M6 5h8v10H6z",
    run: valign("middle")
  },
  {
    id: "tableAlignBottom",
    key: "alignBottom",
    label: "Align Bottom",
    iconPath: "M3 17h14M6 14h8V8H6z",
    run: valign("bottom")
  },
  {
    id: "tableSize",
    key: "tableSize",
    label: "Table Size",
    iconPath: "M4 4h12v12H4zM2 10h2M16 10h2M10 2v2M10 16v2",
    large: true,
    unavailable: IN_INSPECTOR
  },
  {
    id: "tableArrange",
    key: "arrange",
    label: "Arrange",
    iconPath: "M3 3h9v9H3zM8 8h9v9H8z",
    large: true,
    unavailable: IN_HOME
  }
];
function targetsOf(ctx) {
  const element = ctx.element;
  if (element?.type !== "table" || !element.tableData) {
    return null;
  }
  return { element, data: element.tableData, cells: ctx.selectedTableCells ?? [] };
}
function moduleFor2(spec) {
  const labelKey = `pptx.gallery.tableLayout.${spec.key}`;
  const store = (ctx) => spec.toggle ? ctx.tableView : void 0;
  const module = {
    build(ctx) {
      const targets = targetsOf(ctx);
      const gated = targets !== null && spec.enabled !== void 0 && !spec.enabled(targets);
      const view = store(ctx);
      const unavailable = spec.toggle ? view ? void 0 : spec.unavailable : spec.unavailable;
      const hint = unavailable ?? (gated ? NEEDS_CELLS : void 0);
      return {
        id: spec.id,
        labelKey,
        label: spec.label,
        disabled: !targets || gated || Boolean(unavailable),
        command: {
          iconPath: spec.iconPath,
          large: spec.large,
          hintKey: hint?.key,
          hint: hint?.text,
          ...view && { pressed: view.gridlines() }
        },
        ...view && {
          live: {
            subscribe: (listener) => view.subscribe(listener),
            rebuild: () => module.build(ctx)
          }
        },
        sections: [
          {
            id: "command",
            columns: 1,
            tileWidth: 0,
            tileHeight: 0,
            items: [{ id: "run", labelKey, label: spec.label, previewSvg: "", applied: false }]
          }
        ]
      };
    },
    apply(itemId, ctx) {
      const targets = targetsOf(ctx);
      const view = store(ctx);
      if (itemId === "run" && targets && view) {
        view.setGridlines(!view.gridlines());
        return null;
      }
      if (itemId !== "run" || !targets || spec.unavailable || !spec.run) {
        return null;
      }
      if (spec.enabled && !spec.enabled(targets)) {
        return null;
      }
      return spec.run(targets);
    }
  };
  return module;
}
var TABLE_LAYOUT_COMMAND_MODULES = Object.fromEntries(
  SPECS2.map((spec) => [spec.id, moduleFor2(spec)])
);
var NAME_PATTERN = /^(Themed|Light|Medium|Dark) Style (\d)(?: - Accent (\d)(?:\/Accent (\d))?)?$/u;
function tableStyleLabel(name) {
  if (name === "No Style, No Grid") {
    return { labelKey: "pptx.gallery.tableStyles.noStyleNoGrid" };
  }
  if (name === "No Style, Table Grid") {
    return { labelKey: "pptx.gallery.tableStyles.noStyleTableGrid" };
  }
  const match = NAME_PATTERN.exec(name);
  if (!match) {
    return { labelKey: "pptx.gallery.tableStyles.named", labelParams: { name } };
  }
  const family2 = match[1].toLowerCase();
  const n = Number(match[2]);
  if (match[4]) {
    return {
      labelKey: `pptx.gallery.tableStyles.${family2}AccentPair`,
      labelParams: { n, a: Number(match[3]), b: Number(match[4]) }
    };
  }
  if (match[3]) {
    return {
      labelKey: `pptx.gallery.tableStyles.${family2}Accent`,
      labelParams: { n, accent: Number(match[3]) }
    };
  }
  return { labelKey: `pptx.gallery.tableStyles.${family2}`, labelParams: { n } };
}
function familyRow(base, neutral) {
  const names = neutral ? [neutral] : [];
  for (let accent = 1; accent <= 6; accent++) {
    names.push(`${base} - Accent ${accent}`);
  }
  return names;
}
var SECTION_ROWS = [
  {
    id: "bestMatch",
    title: "Best Match for Document",
    names: [
      ...familyRow("Themed Style 1", "No Style, No Grid"),
      ...familyRow("Themed Style 2", "No Style, Table Grid")
    ]
  },
  {
    id: "light",
    title: "Light",
    names: [1, 2, 3].flatMap((n) => familyRow(`Light Style ${n}`, `Light Style ${n}`))
  },
  {
    id: "medium",
    title: "Medium",
    names: [1, 2, 3, 4].flatMap((n) => familyRow(`Medium Style ${n}`, `Medium Style ${n}`))
  },
  {
    id: "dark",
    title: "Dark",
    names: [
      ...familyRow("Dark Style 1", "Dark Style 1"),
      "Dark Style 2",
      "Dark Style 2 - Accent 1/Accent 2",
      "Dark Style 2 - Accent 3/Accent 4",
      "Dark Style 2 - Accent 5/Accent 6"
    ]
  }
];
var sections;
function tableStyleGallerySections() {
  if (sections) {
    return sections;
  }
  const byName = /* @__PURE__ */ new Map();
  for (const [id, entry] of Object.entries(tableStyleBuiltins.builtinTableStyleMap())) {
    if (entry.styleName) {
      byName.set(entry.styleName, id);
    }
  }
  sections = SECTION_ROWS.map((row) => ({
    id: row.id,
    title: row.title,
    entries: row.names.flatMap((name) => {
      const id = byName.get(name);
      return id ? [{ id, name, ...tableStyleLabel(name) }] : [];
    })
  }));
  return sections;
}
function normaliseTableStyleId(id) {
  if (!id) {
    return void 0;
  }
  const upper = id.trim().toUpperCase();
  return upper.startsWith("{") ? upper : `{${upper}}`;
}

// src/pptx/render/ribbon-galleries/table-style-tile-svg.ts
var ROWS = 5;
var COLS = 5;
var DEFAULT_OPTIONS = { firstRowHeader: true, bandedRows: true };
function tableStyleTileOptions(tableData) {
  return {
    firstRowHeader: Boolean(tableData.firstRowHeader),
    lastRow: Boolean(tableData.lastRow),
    firstCol: Boolean(tableData.firstCol),
    lastCol: Boolean(tableData.lastCol),
    bandedRows: Boolean(tableData.bandedRows),
    bandedColumns: Boolean(tableData.bandedColumns)
  };
}
function num6(value) {
  return String(Math.round(value * 100) / 100);
}
function cellFill(css) {
  const bg = css.backgroundColor;
  if (typeof bg === "string" && bg !== "transparent") {
    return chunkRAJSISPT_cjs.safeColor(bg);
  }
  const layered = css.background;
  if (typeof layered === "string") {
    const match = /rgba?\([^)]*\)|#[0-9a-f]{6}/iu.exec(layered);
    return match ? chunkRAJSISPT_cjs.safeColor(match[0]) : "none";
  }
  return "none";
}
function tileBorderStroke(value) {
  if (typeof value !== "string" || value === "none") {
    return null;
  }
  const match = /^(?:max\()?([\d.]+)px(?:,\s*var\([^)]*\)\))?\s+\w+\s+(.+)$/u.exec(value.trim());
  if (!match) {
    return null;
  }
  const color = chunkRAJSISPT_cjs.safeColor(match[2], "none");
  return color === "none" || Number(match[1]) <= 0 ? null : { width: Math.min(Math.max(Number(match[1]) / 2, 0.5), 2), color };
}
function tableStyleTileSvg(styleId, colorScheme, size, options = DEFAULT_OPTIONS, formatScheme) {
  const tableData = {
    rows: [],
    columnWidths: [],
    ...options,
    tableStyleId: styleId
  };
  const inset2 = 2;
  const cw = (size.width - inset2 * 2) / COLS;
  const rh = (size.height - inset2 * 2) / ROWS;
  const fills = [];
  const lines = [];
  const edge = (x1, y1, x2, y2, value) => {
    const stroke = tileBorderStroke(value);
    if (stroke) {
      lines.push(
        `<line x1="${num6(x1)}" y1="${num6(y1)}" x2="${num6(x2)}" y2="${num6(y2)}" stroke="${stroke.color}" stroke-width="${num6(stroke.width)}"/>`
      );
    }
  };
  const styleCtx = resolveTableStyleContext(tableData, { colorScheme, formatScheme });
  for (let r = 0; r < ROWS; r++) {
    for (let c = 0; c < COLS; c++) {
      const css = getTableCellBandStyle(tableData, r, c, ROWS, COLS, styleCtx) ?? {};
      const x = inset2 + c * cw;
      const y = inset2 + r * rh;
      const fill = cellFill(css);
      if (fill !== "none") {
        fills.push(
          `<rect x="${num6(x)}" y="${num6(y)}" width="${num6(cw)}" height="${num6(rh)}" fill="${fill}"/>`
        );
      }
      const text = chunkRAJSISPT_cjs.safeColor(typeof css.color === "string" ? css.color : void 0, "#000000");
      const bold = css.fontWeight === 700;
      fills.push(
        `<rect x="${num6(x + cw * 0.25)}" y="${num6(y + rh * 0.42)}" width="${num6(cw * 0.5)}" height="${num6(Math.max(rh * 0.16, 0.8))}" fill="${text}" opacity="${bold ? "0.9" : "0.55"}"/>`
      );
      edge(x, y, x + cw, y, css.borderTop);
      edge(x, y + rh, x + cw, y + rh, css.borderBottom);
      edge(x, y, x, y + rh, css.borderLeft);
      edge(x + cw, y, x + cw, y + rh, css.borderRight);
    }
  }
  const background = `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`;
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, "", background + fills.join("") + lines.join(""));
}

// src/pptx/render/ribbon-galleries/table-styles-gallery.ts
var TILE6 = { width: 60, height: 44 };
var CLEARED_CELL_KEYS = [
  "backgroundColor",
  "backgroundColorXml",
  "backgroundColorRef",
  "fillMode",
  "gradientFillStops",
  "gradientFillAngle",
  "gradientFillType",
  "gradientFillPathType",
  "gradientFillFocalPoint",
  "gradientFillFillToRect",
  "gradientFillCss",
  "patternFillPreset",
  "patternFillForeground",
  "patternFillBackground",
  "backgroundImageFillPath",
  "backgroundImageFillData",
  "borderColor",
  "borderTopWidth",
  "borderBottomWidth",
  "borderLeftWidth",
  "borderRightWidth",
  "borderTopColor",
  "borderBottomColor",
  "borderLeftColor",
  "borderRightColor",
  "borderDiagDownColor",
  "borderDiagDownWidth",
  "borderDiagUpColor",
  "borderDiagUpWidth",
  "borderDash",
  "borderTopDash",
  "borderBottomDash",
  "borderLeftDash",
  "borderRightDash",
  "cell3D"
];
function tableDataOf(element) {
  return element?.type === "table" ? element.tableData : void 0;
}
function withoutCellFormatting(style) {
  if (!style) {
    return void 0;
  }
  const next = { ...style };
  for (const key of CLEARED_CELL_KEYS) {
    delete next[key];
  }
  return Object.keys(next).length > 0 ? next : void 0;
}
function applyTableStyleToData(tableData, styleId) {
  return {
    ...tableData,
    tableStyleId: styleId,
    clearDirectCellFormatting: true,
    rows: tableData.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => {
        const { style, ...rest } = cell;
        const nextStyle = withoutCellFormatting(style);
        return nextStyle ? { ...rest, style: nextStyle } : rest;
      })
    }))
  };
}
function build5(ctx) {
  const tableData = tableDataOf(ctx.element);
  const current2 = normaliseTableStyleId(tableData?.tableStyleId);
  const colorScheme = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
  const options = tableData ? tableStyleTileOptions(tableData) : void 0;
  return {
    id: "tableStyles",
    labelKey: "pptx.gallery.tableStyles.title",
    label: "Table Styles",
    disabled: !tableData,
    sections: tableStyleGallerySections().map((section) => ({
      id: section.id,
      titleKey: `pptx.gallery.tableStyles.section.${section.id}`,
      title: section.title,
      columns: 7,
      tileWidth: TILE6.width,
      tileHeight: TILE6.height,
      items: section.entries.map((entry) => ({
        id: entry.id,
        labelKey: entry.labelKey,
        ...entry.labelParams && { labelParams: entry.labelParams },
        label: entry.name,
        previewSvg: tableStyleTileSvg(
          entry.id,
          colorScheme,
          TILE6,
          options,
          ctx.theme?.formatScheme
        ),
        applied: current2 === entry.id
      }))
    }))
  };
}
function isGalleryStyle(id) {
  return tableStyleGallerySections().some(
    (section) => section.entries.some((entry) => entry.id === id)
  );
}
var TABLE_STYLES_GALLERY = {
  build: build5,
  apply(itemId, ctx) {
    const element = ctx.element;
    const tableData = tableDataOf(element);
    const styleId = normaliseTableStyleId(itemId);
    if (!element || !tableData || !styleId || !isGalleryStyle(styleId)) {
      return null;
    }
    return {
      kind: "element",
      elementId: element.id,
      patch: { tableData: applyTableStyleToData(tableData, styleId) }
    };
  }
};

// src/pptx/render/ribbon-galleries/table-text-direction-gallery.ts
var ENTRIES4 = [
  { id: "horizontal", label: "Horizontal", vert: void 0, transform: "" },
  { id: "rotate90", label: "Rotate all text 90\xB0", vert: "vert", transform: "rotate(90 18 15)" },
  {
    id: "rotate270",
    label: "Rotate all text 270\xB0",
    vert: "vert270",
    transform: "rotate(-90 18 15)"
  },
  { id: "stacked", label: "Stacked", vert: "wordArtVert", transform: "" }
];
function tile7(entry) {
  const body = entry.id === "stacked" ? '<text x="18" y="9" font-size="9" text-anchor="middle" fill="currentColor">A</text><text x="18" y="18" font-size="9" text-anchor="middle" fill="currentColor">b</text><text x="18" y="27" font-size="9" text-anchor="middle" fill="currentColor">c</text>' : `<text x="18" y="19" font-size="11" text-anchor="middle" fill="currentColor"${entry.transform ? ` transform="${entry.transform}"` : ""}>Abc</text>`;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="0 0 36 30" role="img" aria-hidden="true">${body}</svg>`;
}
function currentDirection(ctx) {
  const element = ctx.element;
  if (element?.type !== "table" || !element.tableData) {
    return void 0;
  }
  const cells = ctx.selectedTableCells ?? [];
  const first = cells[0];
  const cell = first ? element.tableData.rows[first.row]?.cells[first.column] : element.tableData.rows[0]?.cells[0];
  return cell?.style?.textDirection;
}
var TABLE_TEXT_DIRECTION_GALLERY = {
  build(ctx) {
    const current2 = currentDirection(ctx);
    return {
      id: "tableTextDirection",
      labelKey: "pptx.gallery.tableLayout.textDirection",
      label: "Text Direction",
      disabled: ctx.element?.type !== "table",
      sections: [
        {
          id: "direction",
          columns: 4,
          tileWidth: 36,
          tileHeight: 30,
          items: ENTRIES4.map((entry) => ({
            id: entry.id,
            labelKey: `pptx.gallery.tableLayout.direction.${entry.id}`,
            label: entry.label,
            previewSvg: tile7(entry),
            applied: entry.vert === current2
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    const entry = ENTRIES4.find((candidate) => candidate.id === itemId);
    if (element?.type !== "table" || !entry) {
      return null;
    }
    const cells = ctx.selectedTableCells ?? [];
    return entry.vert ? styleCells(element, cells, { textDirection: entry.vert }) : styleCells(element, cells, {}, ["textDirection"]);
  }
};

// src/pptx/render/ribbon-galleries/theme-color-schemes-data.ts
var PACKED_ROWS = [
  ["Office", "000000 FFFFFF 0E2841 E8E8E8 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D"],
  [
    "Office 2013 - 2022",
    "000000 FFFFFF 44546A E7E6E6 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72"
  ],
  [
    "Office 2007 - 2010",
    "000000 FFFFFF 1F497D EEECE1 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080"
  ],
  [
    "Grayscale",
    "000000 FFFFFF 000000 F8F8F8 DDDDDD B2B2B2 969696 808080 5F5F5F 4D4D4D 5F5F5F 919191"
  ],
  [
    "Blue Warm",
    "000000 FFFFFF 242852 ACCBF9 4A66AC 629DD1 297FD5 7F8FA9 5AA2AE 9D90A0 9454C3 3EBBF0"
  ],
  ["Blue", "000000 FFFFFF 17406D DBEFF9 0F6FC6 009DD9 0BD0D9 10CF9B 7CCA62 A5C249 F49100 85DFD0"],
  [
    "Blue II",
    "000000 FFFFFF 335B74 DFE3E5 1CADE4 2683C6 27CED7 42BA97 3E8853 62A39F 6EAC1C B26B02"
  ],
  [
    "Blue Green",
    "000000 FFFFFF 373545 CEDBE6 3494BA 58B6C0 75BDA7 7A8C8E 84ACB6 2683C6 6B9F25 9F6715"
  ],
  ["Green", "000000 FFFFFF 455F51 E3DED1 549E39 8AB833 C0CF3A 029676 4AB5C4 0989B1 6B9F25 BA6906"],
  [
    "Green Yellow",
    "000000 FFFFFF 455F51 E2DFCC 99CB38 63A537 37A76F 44C1A3 4EB3CF 51C3F9 EE7B08 977B2D"
  ],
  ["Yellow", "000000 FFFFFF 39302A E5DEDB FFCA08 F8931D CE8D3E EC7016 E64823 9C6A6A 2998E3 7F723D"],
  [
    "Yellow Orange",
    "000000 FFFFFF 4E3B30 FBEEC9 F0A22E A5644E B58B80 C3986D A19574 C17529 AD1F1F FFC42F"
  ],
  ["Orange", "000000 FFFFFF 637052 CCDDEA E48312 BD582C 865640 9B8357 C2BC80 94A088 2998E3 8C8C8C"],
  [
    "Orange Red",
    "000000 FFFFFF 696464 E9E5DC D34817 9B2D1F A28E6A 956251 918485 855D5D CC9900 96A9A9"
  ],
  [
    "Red Orange",
    "000000 FFFFFF 505046 EEECE1 E84C22 FFBD47 B64926 FF8427 CC9900 B22600 CC9900 666699"
  ],
  ["Red", "000000 FFFFFF 323232 E5C243 A5300F D55816 E19825 B19C7D 7F5F52 B27D49 6B9F25 B26B02"],
  [
    "Red Violet",
    "000000 FFFFFF 454551 D8D9DC E32D91 C830CC 4EA6DC 4775E7 8971E1 D54773 6B9F25 8C8C8C"
  ],
  ["Violet", "000000 FFFFFF 373545 DCD8DC AD84C6 8784C7 5D739A 6997AF 84ACB6 6F8183 69A020 8C8C8C"],
  [
    "Violet II",
    "000000 FFFFFF 632E62 EAE5EB 92278F 9B57D3 755DD9 665EB8 45A5ED 5982DB 0066FF 666699"
  ],
  ["Median", "000000 FFFFFF 775F55 EBDDC3 94B6D2 DD8047 A5AB81 D8B25C 7BA79D 968C8C F7B615 704404"],
  ["Paper", "000000 FFFFFF 444D26 FEFAC9 A5B592 F3A447 E7BC29 D092A7 9C85C0 809EC2 8E58B6 7F6F6F"],
  [
    "Marquee",
    "000000 FFFFFF 5E5E5E DDDDDD 418AB3 A6B727 F69200 838383 FEC306 DF5327 F59E00 B2B2B2"
  ],
  [
    "Slipstream",
    "000000 FFFFFF 212745 B4DCFA 4E67C8 5ECCF3 A7EA52 5DCEAF FF8021 F14124 56C7AA 59A8D1"
  ],
  ["Aspect", "000000 FFFFFF 323232 E3DED1 F07F09 9F2936 1B587C 4E8542 604878 C19859 6B9F25 B26B02"]
];
var THEME_COLOR_SCHEME_ROWS = PACKED_ROWS.map(([name, hexes]) => [name, ...hexes.split(" ")]);

// src/pptx/render/ribbon-galleries/theme-colors-gallery.ts
var TILE7 = { width: 96, height: 14 };
var CURRENT_ID = "current";
var SCHEME_LABEL_KEY = "pptx.gallery.themeColors.scheme";
var entries;
function builtinThemeColorSchemes() {
  entries ??= THEME_COLOR_SCHEME_ROWS.map(([name, ...hexes]) => {
    const colorScheme = {};
    chunkRAJSISPT_cjs.THEME_COLOR_KEYS.forEach((key, i) => {
      colorScheme[key] = `#${hexes[i]}`;
    });
    return { name, colorScheme };
  });
  return entries;
}
function swatches(scheme) {
  return [
    scheme.dk2,
    scheme.lt2,
    scheme.accent1,
    scheme.accent2,
    scheme.accent3,
    scheme.accent4,
    scheme.accent5,
    scheme.accent6
  ];
}
function deckScheme(ctx) {
  return ctx.theme?.colorScheme || ctx.themeColorMap ? chunkRAJSISPT_cjs.galleryColorScheme(ctx) : void 0;
}
function tile8(id, name, scheme, applied, labelKey = SCHEME_LABEL_KEY) {
  return {
    id,
    labelKey,
    labelParams: { name },
    // A built-in scheme's name is a word the dictionary translates ("Blue Warm"); the current
    // deck's tile has a key of its own.
    ...labelKey === SCHEME_LABEL_KEY && {
      labelParamKeys: {
        name: { key: `pptx.gallery.themeColors.name.${chunkRAJSISPT_cjs.schemeSlug(name)}`, fallback: name }
      }
    },
    label: name,
    previewSvg: swatchStripSvg(swatches(scheme), TILE7),
    applied
  };
}
var THEME_COLORS_GALLERY = {
  build(ctx) {
    const current2 = deckScheme(ctx);
    const builtins = builtinThemeColorSchemes();
    const matched = builtins.some((entry) => chunkRAJSISPT_cjs.colorSchemesEqual(entry.colorScheme, current2));
    const items = builtins.map(
      (entry) => tile8(
        chunkRAJSISPT_cjs.schemeSlug(entry.name),
        entry.name,
        entry.colorScheme,
        chunkRAJSISPT_cjs.colorSchemesEqual(entry.colorScheme, current2)
      )
    );
    if (current2 && !matched) {
      items.unshift(
        tile8(CURRENT_ID, "Current Colors", current2, true, "pptx.gallery.themeColors.current")
      );
    }
    return {
      id: "themeColors",
      labelKey: "pptx.gallery.themeColors.title",
      label: "Colors",
      disabled: false,
      previewable: true,
      sections: [
        {
          id: "office",
          titleKey: "pptx.gallery.themeColors.section.office",
          title: "Office",
          columns: 1,
          tileWidth: TILE7.width,
          tileHeight: TILE7.height,
          items
        }
      ]
    };
  },
  apply(itemId, ctx) {
    if (itemId === CURRENT_ID) {
      const current2 = deckScheme(ctx);
      return current2 ? { kind: "themeColorScheme", colorScheme: current2, name: "Custom" } : null;
    }
    const entry = builtinThemeColorSchemes().find(
      (candidate) => chunkRAJSISPT_cjs.schemeSlug(candidate.name) === itemId
    );
    return entry ? { kind: "themeColorScheme", colorScheme: { ...entry.colorScheme }, name: entry.name } : null;
  }
};
var TILE8 = { width: 52, height: 36 };
var LABEL_KEY = "pptx.gallery.themeBackgrounds.style";
function num7(value) {
  return String(Math.round(value * 100) / 100);
}
function presetSlot(preset) {
  if (preset.dark) {
    return preset.scheme === "bg1" ? "dk1" : "dk2";
  }
  return preset.scheme === "bg1" ? "lt1" : "lt2";
}
function bgRefXml(preset) {
  return {
    "a:fillRef": {
      "@_idx": String(preset.idx),
      "a:schemeClr": { "@_val": presetSlot(preset) }
    }
  };
}
function backgroundPaint(id, style, fallback) {
  const stops = style?.fillGradientStops ?? [];
  if (style?.fillMode === "gradient" && stops.length > 1) {
    const body = stops.map(
      (stop) => `<stop offset="${num7(stop.position)}%" stop-color="${chunkRAJSISPT_cjs.safeColor(stop.color, fallback)}"/>`
    ).join("");
    if (style.fillGradientType === "radial") {
      return {
        defs: `<radialGradient id="${id}" cx="50%" cy="50%" r="75%">${body}</radialGradient>`,
        fill: `url(#${id})`
      };
    }
    const rad = (style.fillGradientAngle ?? 90) % 360 * Math.PI / 180;
    const x = Math.cos(rad) / 2;
    const y = Math.sin(rad) / 2;
    return {
      defs: `<linearGradient id="${id}" x1="${num7(0.5 - x)}" y1="${num7(0.5 - y)}" x2="${num7(0.5 + x)}" y2="${num7(0.5 + y)}">${body}</linearGradient>`,
      fill: `url(#${id})`
    };
  }
  return { defs: "", fill: chunkRAJSISPT_cjs.safeColor(style?.fillColor, fallback) };
}
function backgroundStyleTileSvg(preset, ctx) {
  const scheme = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
  const slot = presetSlot(preset);
  const fallback = scheme[slot];
  const resolved = ctx.resolveStyleMatrix?.(bgRefXml(preset));
  const id = svgId(`bg-style-${preset.index}`);
  const paint = backgroundPaint(`${id}-f`, resolved?.shapeStyle, fallback);
  const text = chunkRAJSISPT_cjs.safeColor(preset.dark ? scheme.lt1 : scheme.dk1, "#000000");
  const body = `<rect x="0.5" y="0.5" width="${TILE8.width - 1}" height="${TILE8.height - 1}" fill="${paint.fill}" stroke="#C8C8C8"/><rect x="6" y="9" width="26" height="4" fill="${text}" opacity="0.85"/><rect x="6" y="18" width="38" height="2.5" fill="${text}" opacity="0.5"/><rect x="6" y="24" width="30" height="2.5" fill="${text}" opacity="0.5"/>`;
  return chunkRAJSISPT_cjs.renderSvgPreview(TILE8.width, TILE8.height, paint.defs, body);
}
function activePreset(ctx) {
  const ref = ctx.activeSlide?.backgroundStyleRef;
  if (ref?.kind !== "preset") {
    return void 0;
  }
  const dark = ctx.activeSlide?.clrMapOverride?.["bg1"] === "dk1";
  return pptx.BACKGROUND_STYLE_PRESETS.find(
    (preset) => preset.idx === ref.idx && preset.scheme === ref.scheme && preset.dark === dark
  );
}
function tile9(preset, ctx, active) {
  return {
    id: String(preset.index),
    labelKey: LABEL_KEY,
    labelParams: { number: preset.index },
    label: `Style ${preset.index}`,
    previewSvg: backgroundStyleTileSvg(preset, ctx),
    applied: active?.index === preset.index,
    actions: [
      {
        id: "all",
        labelKey: "pptx.gallery.themeBackgrounds.applyAll",
        label: "Apply to All Slides"
      },
      {
        id: "selected",
        labelKey: "pptx.gallery.themeBackgrounds.applySelected",
        label: "Apply to Selected Slides"
      }
    ]
  };
}
var THEME_BACKGROUNDS_GALLERY = {
  build(ctx) {
    const active = activePreset(ctx);
    return {
      id: "themeBackgrounds",
      labelKey: "pptx.gallery.themeBackgrounds.title",
      label: "Background Styles",
      disabled: false,
      previewable: true,
      sections: [
        {
          id: "styles",
          columns: 4,
          tileWidth: TILE8.width,
          tileHeight: TILE8.height,
          items: pptx.BACKGROUND_STYLE_PRESETS.map((preset) => tile9(preset, ctx, active))
        }
      ],
      footer: [
        {
          id: "formatBackground",
          labelKey: "pptx.gallery.themeBackgrounds.formatBackground",
          label: "Format Background..."
        }
      ]
    };
  },
  apply(itemId, _ctx, action) {
    if (itemId === "formatBackground") {
      return { kind: "command", command: "formatBackground" };
    }
    const index = Number.parseInt(itemId, 10);
    if (!pptx.BACKGROUND_STYLE_PRESETS.some((preset) => preset.index === index)) {
      return null;
    }
    return {
      kind: "backgroundStyle",
      styleIndex: index,
      scope: action === "selected" ? "selected" : "all"
    };
  }
};
var TILE9 = { width: 76, height: 42 };
var SCHEME_LABEL_KEY2 = "pptx.gallery.themeEffects.scheme";
var CELLS = [0, 1, 2];
function num8(value) {
  return String(Math.round(value * 100) / 100);
}
function styleXml(idx, accent) {
  const colour = (extra) => ({ "a:schemeClr": { "@_val": accent, ...extra } });
  return {
    "a:lnRef": { "@_idx": String(idx), ...colour() },
    "a:fillRef": { "@_idx": String(idx), ...colour() },
    "a:effectRef": { "@_idx": String(idx), ...colour() }
  };
}
function sampleShape(id, style, x, size) {
  const gradient = style.fillMode === "gradient" && (style.fillGradientStops?.length ?? 0) > 1;
  const fillId = `${svgId(id)}-f`;
  const paint = paintDefs(
    style.fillMode === "none" ? void 0 : gradient ? {
      stops: style.fillGradientStops.map((stop) => ({
        color: stop.color,
        position: stop.position
      })),
      angle: style.fillGradientAngle ?? 90
    } : { color: style.fillColor, opacity: style.fillOpacity },
    fillId
  );
  const strokeWidth = Math.min(Math.max(style.strokeWidth ?? 0, 0), 4);
  const stroke = strokeWidth > 0 && style.strokeColor && style.strokeColor !== "transparent" ? ` stroke="${chunkRAJSISPT_cjs.safeColor(style.strokeColor, "#000000")}" stroke-width="${num8(Math.max(1, strokeWidth))}"` : "";
  let defs = paint.defs;
  let filter = "";
  if (style.shadowColor) {
    const shadowId = `${svgId(id)}-s`;
    const dx = Math.max(-3, Math.min(3, style.shadowOffsetX ?? 0));
    const dy = Math.max(-3, Math.min(3, style.shadowOffsetY ?? 2));
    const blur = Math.min(style.shadowBlur ?? 3, 4) / 2;
    defs += `<filter id="${shadowId}" x="-30%" y="-30%" width="160%" height="170%"><feDropShadow dx="${num8(dx)}" dy="${num8(dy)}" stdDeviation="${num8(blur)}" flood-color="${chunkRAJSISPT_cjs.safeColor(style.shadowColor, "#000000")}" flood-opacity="${num8(style.shadowOpacity ?? 0.4)}"/></filter>`;
    filter = ` filter="url(#${shadowId})"`;
  }
  const fillOpacity = !gradient && style.fillOpacity !== void 0 && style.fillOpacity < 1 ? ` fill-opacity="${num8(style.fillOpacity)}"` : "";
  const rect = `<rect x="${num8(x)}" y="${num8(TILE9.height / 2 - size / 2 - 2)}" width="${num8(size)}" height="${num8(size)}" rx="3" fill="${paint.fill}"${fillOpacity}${stroke}${filter}/>`;
  return `${defs ? `<defs>${defs}</defs>` : ""}${rect}`;
}
function effectSchemeTileSvg(schemeId, ctx, accent = "accent1") {
  const size = 15;
  const gap = (TILE9.width - size * 3) / 4;
  const accentHex2 = chunkRAJSISPT_cjs.galleryColorScheme(ctx)[accent] ?? "#4472C4";
  const body = CELLS.map((index) => {
    const resolved = ctx.resolveStyleMatrix?.(
      styleXml(index + 1, accent),
      schemeId
    );
    const style = resolved?.shapeStyle ?? {
      fillMode: "solid",
      fillColor: accentHex2,
      strokeColor: accentHex2,
      strokeWidth: 1
    };
    return sampleShape(`${schemeId ?? "deck"}-${index}`, style, gap + index * (size + gap), size);
  }).join("");
  return chunkRAJSISPT_cjs.renderSvgPreview(TILE9.width, TILE9.height, "", body);
}
function item3(id, name, ctx, applied) {
  return {
    id,
    labelKey: SCHEME_LABEL_KEY2,
    labelParams: { name },
    label: `Effects: ${name}`,
    previewSvg: effectSchemeTileSvg(id, ctx),
    applied
  };
}
var THEME_EFFECTS_GALLERY = {
  build(ctx) {
    const active = pptx.findThemeEffectSchemeByName(ctx.theme?.formatScheme?.name);
    return {
      id: "themeEffects",
      labelKey: "pptx.gallery.themeEffects.title",
      label: "Effects",
      disabled: false,
      previewable: true,
      sections: [
        {
          id: "builtIn",
          titleKey: "pptx.gallery.themeEffects.section.builtIn",
          title: "Built-in",
          columns: 3,
          tileWidth: TILE9.width,
          tileHeight: TILE9.height,
          items: pptx.THEME_EFFECT_SCHEMES.map(
            (scheme) => item3(scheme.id, scheme.name, ctx, scheme.id === active?.id)
          )
        }
      ]
    };
  },
  apply(itemId) {
    const scheme = pptx.THEME_EFFECT_SCHEMES.find((candidate) => candidate.id === itemId);
    return scheme ? { kind: "themeEffects", schemeId: scheme.id, name: scheme.name } : null;
  }
};

// src/pptx/render/ribbon-galleries/themes-gallery.ts
var TILE10 = { width: 88, height: 50 };
var CURRENT_ID2 = "current";
var ACCENTS = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
function themeTileSvg(scheme, headingFont, size = TILE10) {
  const face = chunkRAJSISPT_cjs.escapeSvgText((headingFont ?? "Calibri").replace(/[;{}<>]/gu, ""));
  const swatchWidth = TILE10.width / 6;
  const swatches2 = ACCENTS.map(
    (key, index) => `<rect x="${(index * swatchWidth).toFixed(2)}" y="${TILE10.height - 8}" width="${swatchWidth.toFixed(2)}" height="8" fill="${chunkRAJSISPT_cjs.safeColor(scheme[key], "#808080")}"/>`
  ).join("");
  const body = `<rect x="0.5" y="0.5" width="${TILE10.width - 1}" height="${TILE10.height - 1}" fill="${chunkRAJSISPT_cjs.safeColor(scheme.lt1, "#FFFFFF")}" stroke="#C8C8C8"/><rect x="0" y="0" width="${TILE10.width}" height="5" fill="${chunkRAJSISPT_cjs.safeColor(scheme.accent1, "#808080")}"/><text x="8" y="31" font-family="${face}, Calibri, Arial, sans-serif" font-size="22" fill="${chunkRAJSISPT_cjs.safeColor(scheme.dk2, "#000000")}">Aa</text><rect x="48" y="20" width="32" height="3" fill="${chunkRAJSISPT_cjs.safeColor(scheme.dk1, "#000000")}" opacity="0.55"/><rect x="48" y="27" width="24" height="3" fill="${chunkRAJSISPT_cjs.safeColor(scheme.dk1, "#000000")}" opacity="0.35"/>` + swatches2;
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, "", body, TILE10);
}
function tile10(preset, applied) {
  return {
    id: preset.id,
    labelKey: "pptx.gallery.themes.theme",
    labelParams: { name: preset.name },
    label: `Theme: ${preset.name}`,
    previewSvg: themeTileSvg(preset.colorScheme, preset.fontScheme.majorFont?.latin),
    applied
  };
}
function currentFonts(ctx) {
  return ctx.theme?.fontScheme;
}
var THEMES_GALLERY = {
  build(ctx) {
    const active = chunk3NTAMS6R_cjs.activeGalleryThemePreset(ctx.theme);
    const items = chunk3NTAMS6R_cjs.GALLERY_THEME_PRESETS.map((preset) => tile10(preset, preset.id === active?.id));
    if (ctx.theme) {
      const scheme = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
      items.unshift({
        id: CURRENT_ID2,
        labelKey: "pptx.gallery.themes.current",
        label: "Current theme",
        previewSvg: themeTileSvg(scheme, currentFonts(ctx)?.majorFont?.latin),
        applied: !active
      });
    }
    return {
      id: "themes",
      labelKey: "pptx.gallery.themes.title",
      label: "Themes",
      disabled: false,
      previewable: true,
      inlineCount: 3,
      sections: [
        {
          id: "builtIn",
          titleKey: "pptx.gallery.themes.section.builtIn",
          title: "Built-in",
          columns: 4,
          tileWidth: TILE10.width,
          tileHeight: TILE10.height,
          items
        }
      ]
    };
  },
  apply(itemId) {
    return fromPreset(chunk3NTAMS6R_cjs.GALLERY_THEME_PRESETS.find((candidate) => candidate.id === itemId));
  }
};
function fromPreset(preset) {
  return preset ? {
    kind: "theme",
    colorScheme: { ...preset.colorScheme },
    fontScheme: structuredClone(preset.fontScheme),
    name: preset.name
  } : null;
}

// src/pptx/render/ribbon-galleries/theme-variants-gallery.ts
var ACCENTS2 = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
var TILE11 = { width: 52, height: 30 };
function shiftAccents(scheme, by) {
  const next = { ...scheme };
  ACCENTS2.forEach((key, index) => {
    next[key] = scheme[ACCENTS2[(index + by) % ACCENTS2.length]];
  });
  return next;
}
function themeVariants(base) {
  return [
    {
      id: "original",
      labelKey: "pptx.gallery.themeVariants.original",
      label: "Variant 1: Original colors",
      scheme: { ...base }
    },
    {
      id: "inverted",
      labelKey: "pptx.gallery.themeVariants.inverted",
      label: "Variant 2: Light and dark inverted",
      scheme: { ...base, dk1: base.lt1, lt1: base.dk1, dk2: base.lt2, lt2: base.dk2 }
    },
    {
      id: "shiftTwo",
      labelKey: "pptx.gallery.themeVariants.shiftTwo",
      label: "Variant 3: Accent colors shifted by two",
      scheme: shiftAccents(base, 2)
    },
    {
      id: "shiftFour",
      labelKey: "pptx.gallery.themeVariants.shiftFour",
      label: "Variant 4: Accent colors shifted by four",
      scheme: shiftAccents(base, 4)
    }
  ];
}
function variantBase(ctx) {
  const current2 = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
  const preset = chunk3NTAMS6R_cjs.GALLERY_THEME_PRESETS.find(
    (candidate) => themeVariants(candidate.colorScheme).some(
      (variant) => chunkRAJSISPT_cjs.colorSchemesEqual(variant.scheme, current2)
    )
  );
  return preset?.colorScheme ?? current2;
}
function realVariants(ctx) {
  return ctx.themeVariants ?? [];
}
function tileScheme(variant) {
  const preset = variant.backgroundStyleIndex ? pptx.backgroundStylePreset(variant.backgroundStyleIndex) : void 0;
  const scheme = variant.colorScheme;
  return preset?.dark ? { ...scheme, dk1: scheme.lt1, lt1: scheme.dk1, dk2: scheme.lt2, lt2: scheme.dk2 } : scheme;
}
function buildReal(ctx, variants) {
  const current2 = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
  return {
    id: "themeVariants",
    labelKey: "pptx.gallery.themeVariants.title",
    label: "Variants",
    disabled: false,
    previewable: true,
    inlineCount: 4,
    sections: [
      {
        id: "variants",
        titleKey: "pptx.gallery.themeVariants.section.theme",
        title: "Variants of this theme",
        columns: 4,
        tileWidth: TILE11.width,
        tileHeight: TILE11.height,
        items: variants.map((variant, index) => ({
          id: `real-${index}`,
          labelKey: "pptx.gallery.themeVariants.real",
          labelParams: { number: index + 1, name: variant.name },
          label: `Variant ${index + 1}: ${variant.name}`,
          previewSvg: themeTileSvg(
            tileScheme(variant),
            variant.fontScheme.majorFont?.latin ?? ctx.theme?.fontScheme?.majorFont?.latin,
            TILE11
          ),
          applied: chunkRAJSISPT_cjs.colorSchemesEqual(variant.colorScheme, current2)
        }))
      }
    ]
  };
}
var THEME_VARIANTS_GALLERY = {
  build(ctx) {
    const real = realVariants(ctx);
    if (real.length > 0) {
      return buildReal(ctx, real);
    }
    const current2 = chunkRAJSISPT_cjs.galleryColorScheme(ctx);
    const heading = ctx.theme?.fontScheme?.majorFont?.latin;
    return {
      id: "themeVariants",
      labelKey: "pptx.gallery.themeVariants.title",
      label: "Variants",
      disabled: false,
      previewable: true,
      inlineCount: 4,
      sections: [
        {
          id: "variants",
          // This theme has no variants of its own: say these four are worked out from its colours.
          titleKey: "pptx.gallery.themeVariants.section.computed",
          title: "Computed from the theme colors",
          columns: 4,
          tileWidth: TILE11.width,
          tileHeight: TILE11.height,
          items: themeVariants(variantBase(ctx)).map((variant) => ({
            id: variant.id,
            labelKey: variant.labelKey,
            label: variant.label,
            previewSvg: themeTileSvg(variant.scheme, heading, TILE11),
            applied: chunkRAJSISPT_cjs.colorSchemesEqual(variant.scheme, current2)
          }))
        }
      ]
    };
  },
  apply(itemId, ctx) {
    const real = /^real-(\d+)$/u.exec(itemId);
    if (real) {
      const variant2 = realVariants(ctx)[Number(real[1])];
      return variant2 ? realVariantResult(variant2, ctx) : null;
    }
    const variant = themeVariants(variantBase(ctx)).find((candidate) => candidate.id === itemId);
    return variant ? {
      kind: "themeColorScheme",
      colorScheme: variant.scheme,
      name: ctx.theme?.name ?? "Custom"
    } : null;
  }
};
function realVariantResult(variant, ctx) {
  const name = ctx.theme?.name ?? variant.name;
  return {
    kind: "sequence",
    steps: [
      {
        kind: "theme",
        colorScheme: { ...variant.colorScheme },
        fontScheme: structuredClone(variant.fontScheme),
        name
      },
      ...variant.formatSchemeXml ? [{ kind: "themeEffects", fmtSchemeXml: variant.formatSchemeXml, name }] : [],
      ...variant.backgroundStyleIndex ? [
        {
          kind: "backgroundStyle",
          styleIndex: variant.backgroundStyleIndex,
          scope: "all"
        }
      ] : []
    ]
  };
}

// src/pptx/render/ribbon-galleries/theme-font-schemes-data.ts
var THEME_FONT_SCHEME_ROWS = [
  ["Office", "Aptos Display", "Aptos"],
  ["Office 2013 - 2022", "Calibri Light", "Calibri"],
  ["Office 2007 - 2010", "Cambria", "Calibri"],
  ["Arial", "Arial", "Arial"],
  ["Arial Black-Arial", "Arial Black", "Arial"],
  ["Arial-Times New Roman", "Arial", "Times New Roman"],
  ["Calibri", "Calibri", "Calibri"],
  ["Calibri Light-Constantia", "Calibri Light", "Constantia"],
  ["Calibri-Cambria", "Calibri", "Cambria"],
  ["Cambria", "Cambria", "Cambria"],
  ["Candara", "Candara", "Candara"],
  ["Century Gothic", "Century Gothic", "Century Gothic"],
  ["Century Gothic-Palatino Linotype", "Century Gothic", "Palatino Linotype"],
  ["Century Schoolbook", "Century Schoolbook", "Century Schoolbook"],
  ["Consolas-Verdana", "Consolas", "Verdana"],
  ["Constantia-Franklin Gothic Book", "Constantia", "Franklin Gothic Book"],
  ["Corbel", "Corbel", "Corbel"],
  ["Franklin Gothic", "Franklin Gothic Medium", "Franklin Gothic Book"],
  ["Garamond", "Garamond", "Garamond"],
  ["Garamond-TrebuchetMs", "Garamond", "Trebuchet MS"],
  ["Georgia", "Georgia", "Georgia"],
  ["Gill Sans MT", "Gill Sans MT", "Gill Sans MT"],
  ["Times New Roman-Arial", "Times New Roman", "Arial"],
  ["TrebuchetMs", "Trebuchet MS", "Trebuchet MS"],
  ["Tw Cen MT", "Tw Cen MT", "Tw Cen MT"],
  ["Tw Cen MT-Rockwell", "Tw Cen MT", "Rockwell"]
];

// src/pptx/render/ribbon-galleries/theme-fonts-gallery.ts
var TILE12 = { width: 150, height: 36 };
var CURRENT_ID3 = "current";
function family(face) {
  return `${chunkRAJSISPT_cjs.escapeSvgText(face.replace(/[;{}<>]/gu, ""))}, Calibri, Arial, sans-serif`;
}
function fontSchemeTileSvg(major, minor) {
  const body = [
    `<rect x="0" y="0" width="${TILE12.width}" height="${TILE12.height}" fill="#FFFFFF"/>`,
    `<text x="4" y="26" font-family="${family(major)}" font-size="22" fill="#000000">Aa</text>`,
    `<text x="38" y="15" font-family="${family(major)}" font-size="11" fill="#000000">${chunkRAJSISPT_cjs.escapeSvgText(major)}</text>`,
    `<text x="38" y="29" font-family="${family(minor)}" font-size="10" fill="#404040">${chunkRAJSISPT_cjs.escapeSvgText(minor)}</text>`
  ].join(" ");
  return chunkRAJSISPT_cjs.renderSvgPreview(TILE12.width, TILE12.height, "", body);
}
function sameFace(a, b) {
  return Boolean(a && b && a.trim().toLowerCase() === b.trim().toLowerCase());
}
function deckFonts(ctx) {
  const major = ctx.theme?.fontScheme?.majorFont?.latin;
  const minor = ctx.theme?.fontScheme?.minorFont?.latin;
  return major && minor ? { major, minor } : void 0;
}
var OFFICE_FONT_SCHEMES = /* @__PURE__ */ new Set([
  "Office",
  "Office 2013 - 2022",
  "Office 2007 - 2010"
]);
function tile11(id, name, major, minor, applied, key = "pptx.gallery.themeFonts.scheme") {
  return {
    id,
    // The name starts with the text the tile shows (WCAG 2.5.3); the tooltip names the scheme
    // first, as PowerPoint's does.
    labelKey: `${key}Name`,
    titleKey: key,
    labelParams: { name, major, minor },
    ...OFFICE_FONT_SCHEMES.has(name) && {
      labelParamKeys: {
        name: { key: `pptx.gallery.themeFonts.name.${chunkRAJSISPT_cjs.schemeSlug(name)}`, fallback: name }
      }
    },
    label: `Aa ${major} / ${minor}: ${name}`,
    title: `${name}: ${major} / ${minor}`,
    previewSvg: fontSchemeTileSvg(major, minor),
    applied
  };
}
function schemeOf(major, minor) {
  return { majorFont: { latin: major }, minorFont: { latin: minor } };
}
var THEME_FONTS_GALLERY = {
  build(ctx) {
    const current2 = deckFonts(ctx);
    const matches2 = (major, minor) => Boolean(current2 && sameFace(current2.major, major) && sameFace(current2.minor, minor));
    const items = THEME_FONT_SCHEME_ROWS.map(
      ([name, major, minor]) => tile11(chunkRAJSISPT_cjs.schemeSlug(name), name, major, minor, matches2(major, minor))
    );
    if (current2 && !items.some((item4) => item4.applied)) {
      items.unshift(
        tile11(
          CURRENT_ID3,
          "Current Fonts",
          current2.major,
          current2.minor,
          true,
          "pptx.gallery.themeFonts.current"
        )
      );
    }
    return {
      id: "themeFonts",
      labelKey: "pptx.gallery.themeFonts.title",
      label: "Fonts",
      disabled: false,
      previewable: true,
      sections: [
        {
          id: "office",
          titleKey: "pptx.gallery.themeFonts.section.office",
          title: "Office",
          columns: 1,
          tileWidth: TILE12.width,
          tileHeight: TILE12.height,
          items
        }
      ]
    };
  },
  apply(itemId, ctx) {
    if (itemId === CURRENT_ID3) {
      const current2 = deckFonts(ctx);
      return current2 ? {
        kind: "themeFontScheme",
        fontScheme: schemeOf(current2.major, current2.minor),
        name: "Custom"
      } : null;
    }
    const row = THEME_FONT_SCHEME_ROWS.find(([name]) => chunkRAJSISPT_cjs.schemeSlug(name) === itemId);
    return row ? { kind: "themeFontScheme", fontScheme: schemeOf(row[1], row[2]), name: row[0] } : null;
  }
};

// src/pptx/render/ribbon-galleries/wordart-preview-svg.ts
function num9(value) {
  return String(Math.round(value * 100) / 100);
}
function paintOf(style) {
  if (style.textFillNone) {
    return void 0;
  }
  if (style.textFillGradientStops?.length) {
    return {
      stops: style.textFillGradientStops.map((stop) => ({
        color: stop.color,
        position: stop.position,
        opacity: stop.opacity
      })),
      angle: style.textFillGradientAngle
    };
  }
  return { color: style.color ?? "#000000" };
}
function effectFilter(style, id) {
  const parts = [];
  const merge = [];
  if (style.textGlowColor) {
    const r = Math.min(3, (style.textGlowRadius ?? 4) / 2);
    parts.push(
      `<feMorphology in="SourceAlpha" operator="dilate" radius="${num9(r / 2)}" result="gd"/>`,
      `<feGaussianBlur in="gd" stdDeviation="${num9(r / 2)}" result="gb"/>`,
      `<feFlood flood-color="${chunkRAJSISPT_cjs.safeColor(style.textGlowColor, "#000000")}" flood-opacity="${num9(Math.min(0.8, (style.textGlowOpacity ?? 0.4) + 0.2))}"/>`,
      '<feComposite in2="gb" operator="in" result="glow"/>'
    );
    merge.push('<feMergeNode in="glow"/>');
  }
  if (style.textShadowColor) {
    const clamp2 = (v) => Math.max(-2, Math.min(2, (v ?? 0) / 2));
    parts.push(
      `<feDropShadow dx="${num9(clamp2(style.textShadowOffsetX))}" dy="${num9(clamp2(style.textShadowOffsetY))}" stdDeviation="${num9(Math.min(1.5, (style.textShadowBlur ?? 2) / 4))}" flood-color="${chunkRAJSISPT_cjs.safeColor(style.textShadowColor, "#000000")}" flood-opacity="${num9(style.textShadowOpacity ?? 1)}" result="shadow"/>`
    );
    merge.push('<feMergeNode in="shadow"/>');
  } else {
    merge.push('<feMergeNode in="SourceGraphic"/>');
  }
  if (parts.length === 0) {
    return { defs: "", attr: "" };
  }
  return {
    defs: `<filter id="${id}" x="-30%" y="-30%" width="160%" height="160%">${parts.join("")}<feMerge>${merge.join("")}</feMerge></filter>`,
    attr: ` filter="url(#${id})"`
  };
}
function wordArtTileSvg(rawId, style, size) {
  const id = svgId(rawId);
  const paint = paintDefs(paintOf(style), `${id}-f`);
  const filter = effectFilter(style, `${id}-x`);
  const stroke = style.textOutlineColor && (style.textOutlineWidth ?? 1) > 0 ? ` stroke="${chunkRAJSISPT_cjs.safeColor(style.textOutlineColor, "#000000")}" stroke-width="${num9(Math.min(1.2, Math.max(0.4, (style.textOutlineWidth ?? 1) / 2)))}"` : "";
  const fontSize = Math.round(size.height * 0.46);
  const baseline = style.textReflection ? size.height * 0.56 : size.height * 0.66;
  const text = (attrs) => `<text x="${num9(size.width / 2)}" y="${num9(baseline)}" text-anchor="middle" font-family="Calibri, Arial, sans-serif" font-size="${fontSize}"${style.bold ? ' font-weight="bold"' : ""} fill="${paint.fill}"${stroke}${attrs}>${style.textCaps === "all" ? "ABC" : "Abc"}</text>`;
  let body = text(filter.attr);
  if (style.textReflection) {
    body += `<g opacity="${num9(Math.min(0.5, style.textReflectionStartOpacity ?? 0.4))}" transform="translate(0 ${num9(baseline * 2 + 2)}) scale(1 -1)">${text("")}</g>`;
  }
  return chunkRAJSISPT_cjs.renderSvgPreview(size.width, size.height, paint.defs + filter.defs, body);
}
var EMU_PER_PX5 = 9525;
var WORDART_RUN_KEYS = [
  "textFillNone",
  "color",
  "colorXml",
  "colorRef",
  "textFillGradient",
  "textFillGradientStops",
  "textFillGradientAngle",
  "textFillGradientType",
  "textFillPattern",
  "textFillPatternForeground",
  "textFillPatternBackground",
  "textFillBlipXml",
  "textFillBlipUrl",
  "textFillBlipMode",
  "textOutlineWidth",
  "textOutlineColor",
  "textOutlineDash",
  "textShadowColor",
  "textShadowBlur",
  "textShadowOffsetX",
  "textShadowOffsetY",
  "textShadowOpacity",
  "textInnerShadowColor",
  "textInnerShadowOpacity",
  "textInnerShadowBlur",
  "textInnerShadowOffsetX",
  "textInnerShadowOffsetY",
  "textInnerShadowColorXml",
  "textInnerShadowColorRef",
  "textPresetShadowName",
  "textPresetShadowColor",
  "textPresetShadowOpacity",
  "textPresetShadowDistance",
  "textPresetShadowDirection",
  "textGlowColor",
  "textGlowRadius",
  "textGlowOpacity",
  "textGlowColorXml",
  "textGlowColorRef",
  "textReflection",
  "textReflectionBlur",
  "textReflectionStartOpacity",
  "textReflectionEndOpacity",
  "textReflectionEndPosition",
  "textReflectionOffset",
  "textReflectionDirection",
  "textReflectionFadeDirection",
  "textReflectionScaleX",
  "textReflectionScaleY",
  "textReflectionSkewX",
  "textReflectionSkewY",
  "textReflectionRotation",
  "textReflectionAlignment",
  "textEffectsExplicitNone",
  "characterSpacing",
  "textCaps",
  "textCapsExplicitNone"
];
function firstColor(paint) {
  return typeof paint === "string" ? paint : paint.stops[0]?.[1] ?? "#000000";
}
function fillFields(paint, colors) {
  if (paint === "none") {
    return { textFillNone: true };
  }
  if (typeof paint === "string") {
    const c = resolveColorSpec(paint, colors);
    return {
      textFillNone: false,
      color: c.hex,
      colorXml: c.xml,
      ...c.ref && { colorRef: c.ref }
    };
  }
  const stops = paint.stops.map(([pos, spec]) => {
    const c = resolveColorSpec(spec, colors);
    return {
      color: c.hex,
      position: pos / 1e3,
      ...c.opacity !== void 0 && { opacity: c.opacity }
    };
  });
  const angle = paint.ang / 6e4;
  return {
    textFillNone: false,
    textFillGradient: `linear-gradient(${pptx.ooxmlGradientAngleToCssDegrees(angle)}deg, ${stops.map((s) => `${s.color} ${s.position}%`).join(", ")})`,
    textFillGradientStops: stops,
    textFillGradientAngle: angle,
    textFillGradientType: "linear"
  };
}
function offsets([, dist, dir]) {
  const rad = dir / 6e4 * Math.PI / 180;
  return { x: Math.cos(rad) * dist / EMU_PER_PX5, y: Math.sin(rad) * dist / EMU_PER_PX5 };
}
function effectFields(spec, colors) {
  const out = {};
  if (spec.outer) {
    const c = resolveColorSpec(spec.outer[3], colors);
    const { x, y } = offsets(spec.outer);
    Object.assign(out, {
      textShadowColor: c.hex,
      textShadowBlur: spec.outer[0] / EMU_PER_PX5,
      textShadowOffsetX: x,
      textShadowOffsetY: y,
      ...c.opacity !== void 0 && { textShadowOpacity: c.opacity }
    });
  }
  if (spec.inner) {
    const c = resolveColorSpec(spec.inner[3], colors);
    const { x, y } = offsets(spec.inner);
    Object.assign(out, {
      textInnerShadowColor: c.hex,
      textInnerShadowBlur: spec.inner[0] / EMU_PER_PX5,
      textInnerShadowOffsetX: x,
      textInnerShadowOffsetY: y,
      textInnerShadowColorXml: c.xml,
      ...c.ref && { textInnerShadowColorRef: c.ref },
      ...c.opacity !== void 0 && { textInnerShadowOpacity: c.opacity }
    });
  }
  if (spec.glow) {
    const c = resolveColorSpec(spec.glow[1], colors);
    Object.assign(out, {
      textGlowColor: c.hex,
      textGlowRadius: spec.glow[0] / EMU_PER_PX5,
      textGlowColorXml: c.xml,
      ...c.ref && { textGlowColorRef: c.ref },
      ...c.opacity !== void 0 && { textGlowOpacity: c.opacity }
    });
  }
  if (spec.reflection) {
    const r = spec.reflection;
    Object.assign(out, {
      textReflection: true,
      textReflectionBlur: r.blur / EMU_PER_PX5,
      textReflectionStartOpacity: r.stA / 1e5,
      textReflectionEndPosition: r.endPos / 1e5,
      textReflectionOffset: r.dist / EMU_PER_PX5,
      textReflectionDirection: 90,
      textReflectionScaleY: -1e5,
      ...r.algn && { textReflectionAlignment: r.algn }
    });
  }
  return out;
}
function wordArtRunStyle(spec, colors) {
  const run = Object.fromEntries(
    WORDART_RUN_KEYS.map((key) => [key, void 0])
  );
  Object.assign(run, fillFields(spec.fill, colors), effectFields(spec, colors));
  if (spec.ln?.w !== void 0) {
    run.textOutlineWidth = spec.ln.w / EMU_PER_PX5;
  }
  if (spec.ln?.fill) {
    run.textOutlineColor = resolveColorSpec(firstColor(spec.ln.fill), colors).hex;
  }
  if (spec.b) {
    run.bold = true;
  }
  if (spec.spc) {
    run.characterSpacing = spec.spc;
  }
  if (spec.caps) {
    run.textCaps = "all";
  }
  return run;
}
function wordArtBodyStyle(spec) {
  const body = spec.body3d;
  if (!body) {
    return { text3d: void 0, textBodyScene3d: void 0 };
  }
  return {
    text3d: {
      ...body.extrusionH !== void 0 && { extrusionHeight: body.extrusionH },
      ...body.material && { presetMaterial: body.material },
      bevelTopType: body.bevel.prst ?? "circle",
      bevelTopWidth: body.bevel.w,
      bevelTopHeight: body.bevel.h
    },
    textBodyScene3d: {
      cameraPreset: "orthographicFront",
      lightRigType: body.rig,
      lightRigDirection: body.rigDir,
      ...body.rev !== void 0 && { lightRigRotX: 0, lightRigRotY: 0, lightRigRotZ: body.rev }
    }
  };
}

// src/pptx/render/ribbon-galleries/wordart-style-spec.ts
var LIN = 54e5;
function grad(ang, ...stops) {
  return { stops, ang };
}

// src/pptx/render/ribbon-galleries/wordart-styles-catalog.ts
var mirror = (c) => grad(
  LIN,
  [0, `${c} tint:40000 satMod:250000`],
  [9e3, `${c} tint:52000 satMod:300000`],
  [5e4, `${c} shade:20000 satMod:300000`],
  [79e3, `${c} tint:52000 satMod:300000`],
  [1e5, `${c} tint:40000 satMod:250000`]
);
var WORDART_FLAT_STYLES = [
  {
    label: "Fill: Background 2; Outline: Text 2; Shadow",
    b: true,
    ln: { w: 12700, fill: "tx2 satMod:155000" },
    fill: "bg2 tint:85000 satMod:155000",
    outer: [41275, 20320, 18e5, "#000000 alpha:40000"]
  },
  {
    label: "Fill: None; Outline: Accent 2; Shadow",
    b: true,
    ln: { w: 18e3, fill: "accent2 satMod:140000" },
    fill: "none",
    outer: [25500, 23e3, 702e4, "#000000 alpha:50000"]
  },
  {
    label: "Fill: White; Outline: White; Shadow",
    ln: { w: 18415, fill: "#FFFFFF" },
    fill: "#FFFFFF",
    outer: [63500, 0, 36e5, "#000000 alpha:70000"]
  },
  {
    label: "Fill: White; Outline: Accent 1; Shadow",
    ln: { w: 10160, fill: "accent1" },
    fill: "#FFFFFF",
    outer: [38100, 32e3, 54e5, "#000000 alpha:30000"]
  },
  {
    label: "Fill: Accent 3; Outline: Text 2; Shadow",
    b: true,
    ln: { w: 19050, fill: "tx2 tint:1000" },
    fill: "accent3",
    outer: [5e4, 50800, 75e5, "#000000 shade:5000 alpha:35000"]
  },
  {
    label: "Fill: Accent 1, Transparent; Outline: Accent 1; Shadow",
    b: true,
    spc: 100,
    ln: { w: 18e3, fill: "accent1 satMod:200000 tint:72000" },
    fill: "accent1 satMod:280000 tint:100000 alpha:5700",
    outer: [25e3, 2e4, 1602e4, "accent1 satMod:200000 shade:1000 alpha:60000"]
  },
  {
    label: "Fill: Accent 6, Light; Outline: Accent 6; Glow",
    b: true,
    spc: 50,
    ln: { w: 12700, fill: "accent6 satMod:120000 shade:80000" },
    fill: "accent6 tint:1000",
    glow: [53100, "accent6 satMod:180000 alpha:30000"]
  },
  {
    label: "Fill: Accent 1, Light; Inner Shadow",
    b: true,
    spc: 50,
    ln: { w: 13500, fill: "accent1 shade:2500 alpha:6500" },
    fill: "accent1 tint:3000 alpha:95000",
    inner: [50900, 38500, 135e5, "#000000 alpha:60000"]
  },
  {
    label: "Fill: Accent 1, Light; Outline: Accent 1; Inner Shadow",
    b: true,
    ln: { w: 900, fill: "accent1 satMod:190000 alpha:55000" },
    fill: "accent1 satMod:200000 tint:3000",
    inner: [101600, 76200, 54e5, "accent1 satMod:190000 tint:100000 alpha:74000"]
  },
  {
    label: "Fill: Accent 3, Semitransparent; Outline: Accent 3, Light; Inner Shadow",
    b: true,
    spc: 200,
    ln: { w: 29210, fill: "accent3 tint:10000" },
    fill: "accent3 satMod:200000 alpha:50000",
    inner: [50800, 50800, 81e5, "#7D7D7D alpha:73000"]
  },
  {
    label: "Fill: White; Gradient Outline: Accent 1; Shadow",
    b: true,
    ln: {
      w: 31550,
      fill: grad(
        LIN,
        [25e3, "accent1 shade:25000 satMod:190000"],
        [8e4, "accent1 tint:75000 satMod:190000"]
      )
    },
    fill: "#FFFFFF",
    outer: [41275, 12700, 12e6, "#000000 alpha:40000"]
  },
  {
    label: "Fill: Accent 6, Light; Gradient Outline: Accent 6; Shadow",
    b: true,
    ln: {
      w: 31550,
      fill: grad(
        LIN,
        [7e4, "accent6 shade:50000 satMod:190000"],
        [0, "accent6 tint:77000 satMod:180000"]
      )
    },
    fill: "accent6 tint:15000 satMod:200000",
    outer: [50800, 4e4, 54e5, "#000000 shade:5000 satMod:120000 alpha:33000"]
  },
  {
    label: "Gradient Fill: Gray; Outline: Gray",
    b: true,
    ln: { w: 10541, fill: "#7D7D7D tint:100000 shade:100000 satMod:110000" },
    fill: mirror("#FFFFFF")
  },
  {
    label: "Gradient Fill: Accent 1; Outline: Accent 1",
    b: true,
    ln: { w: 10541, fill: "accent1 shade:88000 satMod:110000" },
    fill: mirror("accent1")
  },
  {
    label: "Gradient Fill: Accent 2; Double Outline: Accent 2; Shadow",
    b: true,
    ln: { w: 24500, cmpd: "dbl", fill: "accent2 shade:85000 satMod:155000" },
    fill: grad(
      LIN,
      [1e4, "accent2 tint:10000 satMod:155000"],
      [6e4, "accent2 tint:30000 satMod:155000"],
      [1e5, "accent2 tint:73000 satMod:155000"]
    ),
    outer: [38100, 38100, 702e4, "#000000 alpha:35000"]
  },
  {
    label: "Gradient Fill: Accent 1; Outline: Accent 1, Light; Glow",
    b: true,
    spc: 300,
    ln: { w: 11430, fill: "accent1 tint:10000" },
    fill: grad(
      LIN,
      [1e4, "accent1 tint:83000 shade:100000 satMod:200000"],
      [75e3, "accent1 tint:100000 shade:50000 satMod:150000"]
    ),
    glow: [45500, "accent1 satMod:220000 alpha:35000"]
  },
  {
    label: "Gradient Fill: Accent 6; Inner Shadow",
    b: true,
    ln: { w: 1905 },
    fill: grad(
      LIN,
      [0, "accent6 shade:20000 satMod:200000"],
      [78e3, "accent6 tint:90000 shade:89000 satMod:220000"],
      [1e5, "accent6 tint:12000 satMod:255000"]
    ),
    inner: [69850, 43180, 54e5, "#000000 alpha:65000"]
  },
  {
    label: "Gradient Fill: Black; Outline: White; Shadow",
    b: true,
    ln: { w: 17780, fill: "#FFFFFF" },
    fill: grad(
      LIN,
      [0, "#000000 tint:92000 shade:100000 satMod:150000"],
      [49e3, "#000000 tint:89000 shade:90000 satMod:150000"],
      [5e4, "#000000 tint:100000 shade:75000 satMod:150000"],
      [95e3, "#000000 shade:47000 satMod:150000"],
      [1e5, "#000000 shade:39000 satMod:150000"]
    ),
    outer: [50800, 0, 0, "#000000"]
  },
  {
    label: "Gradient Fill: Accent 1; Outline: Accent 1, Light; Shadow",
    b: true,
    ln: { w: 17780, fill: "accent1 tint:3000" },
    fill: grad(
      LIN,
      [1e4, "accent1 tint:63000 sat:105000"],
      [9e4, "accent1 shade:50000 satMod:100000"]
    ),
    outer: [55e3, 50800, 54e5, "#000000 alpha:33000"]
  },
  {
    label: "Gradient Fill: Accent 4; Outline: Accent 4; Reflection",
    b: true,
    caps: true,
    ln: { w: 9e3, fill: "accent4 shade:50000 satMod:120000" },
    fill: grad(
      LIN,
      [0, "accent4 shade:20000 satMod:245000"],
      [43e3, "accent4 satMod:255000"],
      [48e3, "accent4 shade:85000 satMod:255000"],
      [1e5, "accent4 shade:20000 satMod:245000"]
    ),
    reflection: { blur: 12700, stA: 28e3, endPos: 45e3, dist: 1e3, algn: "bl" }
  },
  {
    label: "Fill: White; Shadow",
    b: true,
    spc: 150,
    ln: { w: 11430 },
    fill: "#F8F8F8",
    outer: [25400, 0, 0, "#000000 alpha:43000"]
  }
];

// src/pptx/render/ribbon-galleries/wordart-styles-catalog-3d.ts
var WORDART_BEVEL_STYLES = [
  {
    label: "Fill: Background 1, Dark; Metal Bevel",
    b: true,
    ln: { w: 50800 },
    fill: "bg1 shade:50000",
    body3d: {
      rig: "balanced",
      rigDir: "t",
      rev: 21e5,
      extrusionH: 57150,
      material: "metal",
      bevel: { w: 38100, h: 25400 },
      contour: "bg2"
    }
  },
  {
    label: "Gradient Fill: Accent 2; Bevel; Shadow",
    b: true,
    ln: { w: 11430 },
    fill: grad(
      LIN,
      [0, "accent2 tint:70000 satMod:245000"],
      [75e3, "accent2 tint:90000 shade:60000 satMod:240000"],
      [1e5, "accent2 tint:100000 shade:50000 satMod:240000"]
    ),
    outer: [50800, 39e3, 546e4, "#000000 alpha:38000"],
    body3d: {
      rig: "flat",
      rigDir: "tl",
      rev: 66e5,
      extrusionH: 25400,
      contourW: 8890,
      bevel: { w: 38100, h: 31750 },
      contour: "accent2 shade:75000"
    }
  },
  {
    label: "Fill: Accent 3; Powder Bevel",
    b: true,
    ln: {},
    fill: "accent3",
    body3d: {
      rig: "flat",
      rigDir: "t",
      rev: 189e5,
      extrusionH: 31750,
      contourW: 6350,
      material: "powder",
      bevel: { prst: "angle", w: 19050, h: 19050 },
      contour: "accent3 tint:100000 shade:100000 satMod:100000 hueMod:100000"
    }
  },
  {
    label: "Fill: Accent 1; Plastic Bevel; Reflection",
    b: true,
    caps: true,
    ln: {},
    fill: "accent1",
    outer: [19685, 12700, 54e5, "accent1 satMod:130000 alpha:60000"],
    reflection: { blur: 1e4, stA: 55e3, endPos: 48e3, dist: 500, algn: "bl" },
    body3d: {
      rig: "brightRoom",
      rigDir: "t",
      contourW: 6350,
      material: "plastic",
      bevel: { prst: "angle", w: 20320, h: 20320 },
      contour: "accent1 tint:100000 shade:100000 hueMod:100000 satMod:100000"
    }
  },
  {
    label: "Fill: Accent 5, Light; Clear Bevel",
    b: true,
    ln: {},
    fill: "accent5 tint:50000 satMod:180000",
    body3d: {
      rig: "flat",
      rigDir: "tl",
      contourW: 19050,
      material: "clear",
      bevel: { w: 50800, h: 50800 },
      contour: "accent5 tint:70000 satMod:180000 alpha:70000"
    }
  },
  {
    label: "Gradient Fill: Accent 6; Bevel; Shadow",
    b: true,
    ln: { w: 11430 },
    fill: grad(
      LIN,
      [0, "accent6 tint:90000 satMod:120000"],
      [25e3, "accent6 tint:93000 satMod:120000"],
      [5e4, "accent6 shade:89000 satMod:110000"],
      [75e3, "accent6 tint:93000 satMod:120000"],
      [1e5, "accent6 tint:90000 satMod:120000"]
    ),
    outer: [8e4, 4e4, 504e4, "#000000 alpha:30000"],
    body3d: {
      rig: "glow",
      rigDir: "tl",
      rev: 54e5,
      contourW: 12700,
      bevel: { w: 25400, h: 25400 },
      contour: "accent6 shade:73000"
    }
  },
  {
    label: "Gradient Fill: Accent 2; Matte Art Deco Bevel; Shadow",
    b: true,
    spc: 50,
    ln: { w: 11430 },
    fill: grad(
      LIN,
      [25e3, "accent2 satMod:155000"],
      [1e5, "accent2 shade:45000 satMod:165000"]
    ),
    outer: [76200, 50800, 54e5, "#000000 alpha:65000"],
    body3d: {
      rig: "soft",
      rigDir: "tl",
      rev: 0,
      contourW: 25400,
      material: "matte",
      bevel: { prst: "artDeco", w: 25400, h: 55880 },
      contour: "accent2 tint:20000"
    }
  },
  {
    label: "Gradient Fill: Accent 4; Soft Edge Bevel; Shadow",
    b: true,
    ln: {},
    fill: grad(
      LIN,
      [0, "accent4 tint:70000 satMod:200000"],
      [4e4, "accent4 tint:90000 satMod:130000"],
      [5e4, "accent4 tint:90000 satMod:130000"],
      [68e3, "accent4 tint:90000 satMod:130000"],
      [1e5, "accent4 tint:70000 satMod:200000"]
    ),
    outer: [88e3, 50800, 504e4, "accent4 tint:80000 satMod:250000 alpha:45000"],
    body3d: {
      rig: "glow",
      rigDir: "t",
      rev: 36e5,
      material: "softEdge",
      bevel: { w: 29210, h: 16510 },
      contour: "accent4 alpha:95000"
    }
  },
  {
    label: "Gradient Fill: Accent 1; Metal Bevel; Reflection",
    b: true,
    caps: true,
    ln: { w: 0 },
    fill: grad(
      LIN,
      [0, "accent1 tint:75000 shade:75000 satMod:170000"],
      [49e3, "accent1 tint:88000 shade:65000 satMod:172000"],
      [5e4, "accent1 shade:65000 satMod:130000"],
      [92e3, "accent1 shade:50000 satMod:120000"],
      [1e5, "accent1 shade:48000 satMod:120000"]
    ),
    reflection: { blur: 12700, stA: 5e4, endPos: 5e4, dist: 5e3 },
    body3d: {
      rig: "contrasting",
      rigDir: "t",
      rev: 45e5,
      contourW: 6350,
      material: "metal",
      bevel: { prst: "relaxedInset", w: 127e3, h: 31750 },
      contour: "accent1 shade:75000"
    }
  }
];

// src/pptx/render/ribbon-galleries/wordart-styles-gallery.ts
var WORDART_STYLES = [
  ...WORDART_FLAT_STYLES,
  ...WORDART_BEVEL_STYLES
];
var TILE13 = { width: 44, height: 44 };
function styleIndex(itemId) {
  const match = /^wordArt-(\d+)$/u.exec(itemId);
  const index = match ? Number(match[1]) : Number.NaN;
  return index >= 0 && index < WORDART_STYLES.length ? index : void 0;
}
function isTextRun(segment) {
  return !segment.isParagraphBreak && !segment.isLineBreak && segment.text.length > 0;
}
function near3(a, b) {
  return (a ?? 0) === (b ?? 0) || Math.abs((a ?? 0) - (b ?? 0)) < 0.05;
}
function same(a, b) {
  return (a ?? "").toLowerCase() === (b ?? "").toLowerCase();
}
function runMatches(style, run) {
  const stops = (s) => (s.textFillGradientStops ?? []).map((x) => x.color);
  return Boolean(style.textFillNone) === Boolean(run.textFillNone) && (run.textFillGradientStops ? same(stops(style).join(), stops(run).join()) : run.textFillNone || same(style.color, run.color)) && near3(style.textOutlineWidth, run.textOutlineWidth) && same(style.textOutlineColor, run.textOutlineColor) && same(style.textShadowColor, run.textShadowColor) && near3(style.textShadowBlur, run.textShadowBlur) && same(style.textInnerShadowColor, run.textInnerShadowColor) && same(style.textGlowColor, run.textGlowColor) && Boolean(style.textReflection) === Boolean(run.textReflection);
}
function segmentsOf(element) {
  return pptx.hasTextProperties(element) ? element.textSegments ?? [] : [];
}
function build6(ctx) {
  const element = ctx.element && pptx.hasTextProperties(ctx.element) ? ctx.element : null;
  const runs = element ? segmentsOf(element).filter(isTextRun) : [];
  return {
    id: "wordArtStyles",
    labelKey: "pptx.gallery.wordArtStyles.title",
    label: "WordArt Styles",
    disabled: element === null,
    sections: [
      {
        id: "styles",
        columns: 5,
        tileWidth: TILE13.width,
        tileHeight: TILE13.height,
        items: WORDART_STYLES.map((spec, index) => {
          const run = wordArtRunStyle(spec, ctx.themeColorMap);
          return {
            id: `wordArt-${index}`,
            labelKey: `pptx.gallery.wordArtStyles.style${index}`,
            label: spec.label,
            previewSvg: wordArtTileSvg(`gwa-${index}`, run, TILE13),
            applied: runs.length > 0 && runs.every((segment) => runMatches(segment.style, run))
          };
        })
      }
    ]
  };
}
function apply5(itemId, ctx) {
  const element = ctx.element;
  const index = styleIndex(itemId);
  if (!element || !pptx.hasTextProperties(element) || index === void 0) {
    return null;
  }
  const spec = WORDART_STYLES[index];
  const run = wordArtRunStyle(spec, ctx.themeColorMap);
  const segments = element.textSegments;
  const patch = {
    // The element style carries the runs too: the writer collapses uniform
    // runs and writes them from `textStyle`.
    textStyle: { ...element.textStyle, ...run, ...wordArtBodyStyle(spec) }
  };
  if (segments?.length) {
    patch.textSegments = segments.map((segment) => ({
      ...segment,
      style: { ...segment.style, ...run }
    }));
  }
  return { kind: "element", elementId: element.id, patch };
}
var WORDART_STYLES_GALLERY = { build: build6, apply: apply5 };

// src/pptx/render/ribbon-galleries/gallery-registry.ts
var MODULES = {
  shapeStyles: { build: buildShapeStylesGallery, apply: applyShapeStylesItem },
  shapeEffects: SHAPE_EFFECTS_GALLERY,
  wordArtStyles: WORDART_STYLES_GALLERY,
  textWarp: TEXT_WARP_GALLERY,
  quickStyles: QUICK_STYLES_GALLERY,
  pictureStyles: PICTURE_STYLES_GALLERY,
  cropToShape: CROP_TO_SHAPE_GALLERY,
  pictureCorrections: PICTURE_CORRECTIONS_GALLERY,
  pictureColor: PICTURE_COLOR_GALLERY,
  graphicsFill: GRAPHICS_FILL_GALLERY,
  pictureArtisticEffects: PICTURE_ARTISTIC_EFFECTS_GALLERY,
  bullets: BULLETS_GALLERY,
  alignText: ALIGN_TEXT_GALLERY,
  numbering: NUMBERING_GALLERY,
  tableStyles: TABLE_STYLES_GALLERY,
  ...TABLE_LAYOUT_COMMAND_MODULES,
  tableSelect: TABLE_SELECT_GALLERY,
  tableTextDirection: TABLE_TEXT_DIRECTION_GALLERY,
  tableCellMargins: TABLE_CELL_MARGINS_GALLERY,
  tableShading: TABLE_SHADING_GALLERY,
  tableBorders: TABLE_BORDERS_GALLERY,
  tablePenStyle: TABLE_PEN_STYLE_GALLERY,
  tablePenWeight: TABLE_PEN_WEIGHT_GALLERY,
  tablePenColor: TABLE_PEN_COLOR_GALLERY,
  chartStyles: CHART_STYLES_GALLERY,
  chartColors: CHART_COLORS_GALLERY,
  chartQuickLayout: CHART_QUICK_LAYOUT_GALLERY,
  smartArtStyles: SMARTART_STYLES_GALLERY,
  smartArtColors: SMARTART_COLORS_GALLERY,
  smartArtLayouts: chunkRAJSISPT_cjs.SMARTART_LAYOUTS_GALLERY,
  ...SMARTART_COMMAND_MODULES,
  themes: THEMES_GALLERY,
  themeVariants: THEME_VARIANTS_GALLERY,
  themeColors: THEME_COLORS_GALLERY,
  themeFonts: THEME_FONTS_GALLERY,
  themeEffects: THEME_EFFECTS_GALLERY,
  themeBackgrounds: THEME_BACKGROUNDS_GALLERY
};
var RIBBON_GALLERY_IDS = Object.keys(MODULES);
function buildRibbonGallery(id, ctx) {
  return MODULES[id].build(ctx);
}
function applyRibbonGalleryItem(id, itemId, ctx, action) {
  return MODULES[id].apply(itemId, ctx, action);
}

Object.defineProperty(exports, "fontStyleShorthand", {
  enumerable: true,
  get: function () { return text.fontStyleShorthand; }
});
Object.defineProperty(exports, "fontWeightAttribute", {
  enumerable: true,
  get: function () { return text.fontWeightAttribute; }
});
Object.defineProperty(exports, "fontWeightShorthand", {
  enumerable: true,
  get: function () { return text.fontWeightShorthand; }
});
Object.defineProperty(exports, "parseFontWeightName", {
  enumerable: true,
  get: function () { return text.parseFontWeightName; }
});
Object.defineProperty(exports, "resolveFontItalic", {
  enumerable: true,
  get: function () { return text.resolveFontItalic; }
});
Object.defineProperty(exports, "resolveFontWeight", {
  enumerable: true,
  get: function () { return text.resolveFontWeight; }
});
Object.defineProperty(exports, "resolveGoogleFontsFace", {
  enumerable: true,
  get: function () { return text.resolveGoogleFontsFace; }
});
Object.defineProperty(exports, "lineThroughStyle", {
  enumerable: true,
  get: function () { return smallCapsParts.lineThroughStyle; }
});
Object.defineProperty(exports, "withoutLineThrough", {
  enumerable: true,
  get: function () { return smallCapsParts.withoutLineThrough; }
});
Object.defineProperty(exports, "canMergeCells", {
  enumerable: true,
  get: function () { return tableMerge.canMergeCells; }
});
Object.defineProperty(exports, "canSplitCell", {
  enumerable: true,
  get: function () { return tableMerge.canSplitCell; }
});
Object.defineProperty(exports, "computeBoundingRect", {
  enumerable: true,
  get: function () { return tableMerge.computeBoundingRect; }
});
Object.defineProperty(exports, "computeSelectionRect", {
  enumerable: true,
  get: function () { return tableMerge.computeSelectionRect; }
});
Object.defineProperty(exports, "expandRectForExistingMerges", {
  enumerable: true,
  get: function () { return tableMerge.expandRectForExistingMerges; }
});
Object.defineProperty(exports, "isCellInRect", {
  enumerable: true,
  get: function () { return tableMerge.isCellInRect; }
});
Object.defineProperty(exports, "mergeCells", {
  enumerable: true,
  get: function () { return tableMerge.mergeCells; }
});
Object.defineProperty(exports, "rectToCells", {
  enumerable: true,
  get: function () { return tableMerge.rectToCells; }
});
Object.defineProperty(exports, "splitCell", {
  enumerable: true,
  get: function () { return tableMerge.splitCell; }
});
Object.defineProperty(exports, "appendTableElementColumn", {
  enumerable: true,
  get: function () { return tableDataGridOps.appendTableElementColumn; }
});
Object.defineProperty(exports, "appendTableElementRow", {
  enumerable: true,
  get: function () { return tableDataGridOps.appendTableElementRow; }
});
Object.defineProperty(exports, "insertTableElementColumn", {
  enumerable: true,
  get: function () { return tableDataGridOps.insertTableElementColumn; }
});
Object.defineProperty(exports, "insertTableElementRow", {
  enumerable: true,
  get: function () { return tableDataGridOps.insertTableElementRow; }
});
Object.defineProperty(exports, "removeLastTableElementColumn", {
  enumerable: true,
  get: function () { return tableDataGridOps.removeLastTableElementColumn; }
});
Object.defineProperty(exports, "removeLastTableElementRow", {
  enumerable: true,
  get: function () { return tableDataGridOps.removeLastTableElementRow; }
});
Object.defineProperty(exports, "removeTableElementColumn", {
  enumerable: true,
  get: function () { return tableDataGridOps.removeTableElementColumn; }
});
Object.defineProperty(exports, "removeTableElementRow", {
  enumerable: true,
  get: function () { return tableDataGridOps.removeTableElementRow; }
});
Object.defineProperty(exports, "setTableElementCellText", {
  enumerable: true,
  get: function () { return tableDataGridOps.setTableElementCellText; }
});
Object.defineProperty(exports, "TEXT_AUTONUMBER_SCHEMES", {
  enumerable: true,
  get: function () { return bulletAutonum.TEXT_AUTONUMBER_SCHEMES; }
});
Object.defineProperty(exports, "alphaLabel", {
  enumerable: true,
  get: function () { return bulletAutonum.alphaLabel; }
});
Object.defineProperty(exports, "formatAutoNumber", {
  enumerable: true,
  get: function () { return bulletAutonum.formatAutoNumber; }
});
Object.defineProperty(exports, "romanNumeral", {
  enumerable: true,
  get: function () { return bulletAutonum.romanNumeral; }
});
Object.defineProperty(exports, "THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS", {
  enumerable: true,
  get: function () { return ui.THEME_COLOR_SWATCH_COLUMN_LABEL_KEYS; }
});
Object.defineProperty(exports, "THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS", {
  enumerable: true,
  get: function () { return ui.THEME_COLOR_SWATCH_VARIANT_LABEL_KEYS; }
});
Object.defineProperty(exports, "buildThemeColorSwatchGrid", {
  enumerable: true,
  get: function () { return ui.buildThemeColorSwatchGrid; }
});
Object.defineProperty(exports, "describeThemeColorSwatch", {
  enumerable: true,
  get: function () { return ui.describeThemeColorSwatch; }
});
Object.defineProperty(exports, "themeColorVariantOfRef", {
  enumerable: true,
  get: function () { return ui.themeColorVariantOfRef; }
});
Object.defineProperty(exports, "themeColorVariantToRef", {
  enumerable: true,
  get: function () { return ui.themeColorVariantToRef; }
});
Object.defineProperty(exports, "themeColorVariantsForLuminance", {
  enumerable: true,
  get: function () { return ui.themeColorVariantsForLuminance; }
});
exports.ARTISTIC_EFFECTS = ARTISTIC_EFFECTS;
exports.BASELINE_FONT_SCALE = BASELINE_FONT_SCALE;
exports.BI_LEVEL_THRESHOLDS = BI_LEVEL_THRESHOLDS;
exports.BRIGHTNESS_CONTRAST_STEPS = BRIGHTNESS_CONTRAST_STEPS;
exports.CHART_QUICK_ACTION_BUTTON_SIZE = CHART_QUICK_ACTION_BUTTON_SIZE;
exports.CHART_TYPE_OPTIONS = CHART_TYPE_OPTIONS;
exports.COMBO_SERIES_TYPE_OPTIONS = COMBO_SERIES_TYPE_OPTIONS;
exports.COMBO_SUPPORTED_TYPES = COMBO_SUPPORTED_TYPES;
exports.DATA_LABEL_CONTENT_OPTIONS = DATA_LABEL_CONTENT_OPTIONS;
exports.DATA_LABEL_POSITION_OPTIONS = DATA_LABEL_POSITION_OPTIONS;
exports.DEFAULT_LINE_HEIGHT = DEFAULT_LINE_HEIGHT;
exports.DEFAULT_ROW_HEIGHT = DEFAULT_ROW_HEIGHT;
exports.DEFAULT_SCHEME_COLOR_MAP = DEFAULT_SCHEME_COLOR_MAP;
exports.DEFAULT_TABLE_BORDER_PEN = DEFAULT_TABLE_BORDER_PEN;
exports.DISPLAY_UNITS_OPTIONS = DISPLAY_UNITS_OPTIONS;
exports.EDITABLE_AXIS_ROWS = EDITABLE_AXIS_ROWS;
exports.EDIT_POINTS_PATH_SCALE = EDIT_POINTS_PATH_SCALE;
exports.EDIT_POINT_COINCIDENT_EPSILON = EDIT_POINT_COINCIDENT_EPSILON;
exports.ELEMENT_GEOMETRY_SECTION = ELEMENT_GEOMETRY_SECTION;
exports.ELEMENT_GEOMETRY_SECTIONS = ELEMENT_GEOMETRY_SECTIONS;
exports.ERROR_BAR_SUPPORTED_TYPES = ERROR_BAR_SUPPORTED_TYPES;
exports.ERROR_BAR_TYPE_OPTIONS = ERROR_BAR_TYPE_OPTIONS;
exports.ERROR_BAR_VALTYPE_OPTIONS = ERROR_BAR_VALTYPE_OPTIONS;
exports.ERROR_BAR_VALUE_TYPES = ERROR_BAR_VALUE_TYPES;
exports.EXPLOSION_SUPPORTED_TYPES = EXPLOSION_SUPPORTED_TYPES;
exports.EditGeometryPen = EditGeometryPen;
exports.FREEFORM_FREEHAND_TOLERANCE_PX = FREEFORM_FREEHAND_TOLERANCE_PX;
exports.FREEFORM_TOOL_IDS = FREEFORM_TOOL_IDS;
exports.FREEFORM_TOOL_LABEL_KEYS = FREEFORM_TOOL_LABEL_KEYS;
exports.FREEFORM_TOOL_STYLE = FREEFORM_TOOL_STYLE;
exports.GRIDLINE_DASH_OPTIONS = GRIDLINE_DASH_OPTIONS;
exports.GROUPING_OPTIONS = GROUPING_OPTIONS;
exports.GROUPING_SUPPORTED_TYPES = GROUPING_SUPPORTED_TYPES;
exports.HOME_DRAWING_ARRANGE_ITEMS = HOME_DRAWING_ARRANGE_ITEMS;
exports.LEGEND_POSITION_OPTIONS = LEGEND_POSITION_OPTIONS;
exports.MARKER_SUPPORTED_TYPES = MARKER_SUPPORTED_TYPES;
exports.MARKER_SYMBOL_OPTIONS = MARKER_SYMBOL_OPTIONS;
exports.MIN_COLUMN_PROPORTION = MIN_COLUMN_PROPORTION;
exports.MIN_COLUMN_WIDTH_FRACTION = MIN_COLUMN_WIDTH_FRACTION;
exports.MIN_ELEMENT_SIZE = MIN_ELEMENT_SIZE;
exports.MIN_ROW_HEIGHT = MIN_ROW_HEIGHT;
exports.NEUTRAL_SATURATION_PERCENT = NEUTRAL_SATURATION_PERCENT;
exports.NEUTRAL_TEMPERATURE_K = NEUTRAL_TEMPERATURE_K;
exports.PICTURE_ADJUST_TILE = PICTURE_ADJUST_TILE;
exports.PICTURE_ARTISTIC_EFFECTS_GALLERY = PICTURE_ARTISTIC_EFFECTS_GALLERY;
exports.PICTURE_ARTISTIC_EFFECT_NAMES = PICTURE_ARTISTIC_EFFECT_NAMES;
exports.PICTURE_COLOR_GALLERY = PICTURE_COLOR_GALLERY;
exports.PICTURE_CORRECTIONS_GALLERY = PICTURE_CORRECTIONS_GALLERY;
exports.RECENT_SHAPES_HEADING_KEY = RECENT_SHAPES_HEADING_KEY;
exports.RECENT_SHAPES_KEY = RECENT_SHAPES_KEY;
exports.RECENT_SHAPES_MAX = RECENT_SHAPES_MAX;
exports.RECOLOR_ACCENTS = RECOLOR_ACCENTS;
exports.RIBBON_GALLERY_IDS = RIBBON_GALLERY_IDS;
exports.SATURATION_PERCENTS = SATURATION_PERCENTS;
exports.SEPIA_DUOTONE = SEPIA_DUOTONE;
exports.SHAPE_GALLERY_ITEMS = SHAPE_GALLERY_ITEMS;
exports.SHAPE_QUICK_STYLES = SHAPE_QUICK_STYLES;
exports.SHAPE_THUMB_VIEW_BOX = SHAPE_THUMB_VIEW_BOX;
exports.SHARPEN_SOFTEN_PERCENTS = SHARPEN_SOFTEN_PERCENTS;
exports.SMALL_CAPS_PART_ATTRIBUTE = SMALL_CAPS_PART_ATTRIBUTE;
exports.SMALL_CAPS_RUN_ATTRIBUTE = SMALL_CAPS_RUN_ATTRIBUTE;
exports.SMARTART_NODE_COMMANDS = SMARTART_NODE_COMMANDS;
exports.TABLE_PEN_DASHES = TABLE_PEN_DASHES;
exports.TABLE_PEN_WEIGHTS = TABLE_PEN_WEIGHTS;
exports.TEMPERATURES_K = TEMPERATURES_K;
exports.TEXT_WARP_PRESETS = TEXT_WARP_PRESETS;
exports.TICK_LABEL_POSITION_OPTIONS = TICK_LABEL_POSITION_OPTIONS;
exports.TRACKING_PENDING_VAR = TRACKING_PENDING_VAR;
exports.TRENDLINE_SUPPORTED_TYPES = TRENDLINE_SUPPORTED_TYPES;
exports.TRENDLINE_TYPE_OPTIONS = TRENDLINE_TYPE_OPTIONS;
exports.WASHOUT_LUM = WASHOUT_LUM;
exports.WORDART_STYLES = WORDART_STYLES;
exports.ZOOM_OPTIONS_SECTION = ZOOM_OPTIONS_SECTION;
exports.accentDuotone = accentDuotone;
exports.adjustGalleryModule = adjustGalleryModule;
exports.appliedSmartArtColor = appliedSmartArtColor;
exports.applyChartElementToggle = applyChartElementToggle;
exports.applyChartStylePreset = applyChartStylePreset;
exports.applyDrawingColorTransforms = applyDrawingColorTransforms;
exports.applyRibbonGalleryItem = applyRibbonGalleryItem;
exports.armTrackingSettle = armTrackingSettle;
exports.authoredLetterSpacingPx = authoredLetterSpacingPx;
exports.buildChartQuickActionsDescriptor = buildChartQuickActionsDescriptor;
exports.buildChartStylePresets = buildChartStylePresets;
exports.buildFreeformToolElement = buildFreeformToolElement;
exports.buildFreeformToolGeometry = buildFreeformToolGeometry;
exports.buildQuickStylesGallery = buildQuickStylesGallery;
exports.buildRibbonGallery = buildRibbonGallery;
exports.buildTextWarpGallery = buildTextWarpGallery;
exports.cell3DBevelCss = cell3DBevelCss;
exports.cellImageFillCss = cellImageFillCss;
exports.cellPatternFillCss = cellPatternFillCss;
exports.cellRunContent = cellRunContent;
exports.cellRunStyle = cellRunStyle;
exports.cellStyleToCss = cellStyleToCss;
exports.chartAxesVisibilityPatch = chartAxesVisibilityPatch;
exports.chartAxesVisibilityState = chartAxesVisibilityState;
exports.chartAxisTitlesPatch = chartAxisTitlesPatch;
exports.chartAxisTitlesState = chartAxisTitlesState;
exports.chartDataLabelsTogglePatch = chartDataLabelsTogglePatch;
exports.chartElementItems = chartElementItems;
exports.chartFilterItems = chartFilterItems;
exports.chartStylePresetPalette = chartStylePresetPalette;
exports.clearSeriesColor = clearSeriesColor;
exports.computeAutoFitTextStyle = computeAutoFitTextStyle;
exports.computeColumnBoundaries = computeColumnBoundaries;
exports.computeInlineEditorRect = computeInlineEditorRect;
exports.computeResizedColumnWidths = computeResizedColumnWidths;
exports.computeResizedRowHeight = computeResizedRowHeight;
exports.createTableBorderPen = createTableBorderPen;
exports.cssFontWeightNumber = cssFontWeightNumber;
exports.cubicBounds = cubicBounds;
exports.cubicPointAt = cubicPointAt;
exports.drawingArrangeItems = drawingArrangeItems;
exports.eastAsianBreaksForRun = eastAsianBreaksForRun;
exports.editFrameFromElement = editFrameFromElement;
exports.editGeometryBounds = editGeometryBounds;
exports.editGeometryToElementPatch = editGeometryToElementPatch;
exports.editGeometryToPaths = editGeometryToPaths;
exports.editLocalToSlide = editLocalToSlide;
exports.editSlideToLocal = editSlideToLocal;
exports.ellipseArcToCubics = ellipseArcToCubics;
exports.evenColumnWidths = evenColumnWidths;
exports.evenRowHeights = evenRowHeights;
exports.exactPitchPoints = exactPitchPoints;
exports.fillEditorSmallCaps = fillEditorSmallCaps;
exports.findSmartArtNodeText = findSmartArtNodeText;
exports.flipArrangeSelection = flipArrangeSelection;
exports.followingText = followingText;
exports.getCellDiagonalBorders = getCellDiagonalBorders;
exports.getDiagonalBorders = getDiagonalBorders;
exports.getImageCorrectionsFilterTokens = getImageCorrectionsFilterTokens;
exports.getImageSharpenFilter = getImageSharpenFilter;
exports.getImageSharpenFilterId = getImageSharpenFilterId;
exports.getNonVisualDescriptionFields = getNonVisualDescriptionFields;
exports.getTableCellBandStyle = getTableCellBandStyle;
exports.getTableResizeScale = getTableResizeScale;
exports.hollowTextFillStyle = hollowTextFillStyle;
exports.incomingSegmentIndex = incomingSegmentIndex;
exports.inferNodeTypes = inferNodeTypes;
exports.isEastAsianChar = isEastAsianChar;
exports.isKoreanLanguage = isKoreanLanguage;
exports.isPictureElement = isPictureElement;
exports.isSameArtisticEffect = isSameArtisticEffect;
exports.isVerticalTextDirection = isVerticalTextDirection;
exports.lineHeightToPx = lineHeightToPx;
exports.measureSvgViewportRect = measureSvgViewportRect;
exports.mergeImageEffects = mergeImageEffects;
exports.mixHex = mixHex;
exports.modelColorScheme = modelColorScheme;
exports.nearestCubicParam = nearestCubicParam;
exports.nearestLineParam = nearestLineParam;
exports.nestRunSmallCaps = nestRunSmallCaps;
exports.nestSmallCaps = nestSmallCaps;
exports.ooxmlDashToCssBorderStyle = ooxmlDashToCssBorderStyle;
exports.outgoingSegmentIndex = outgoingSegmentIndex;
exports.paintDefs = paintDefs;
exports.parseDrawingColor = parseDrawingColor;
exports.parseDrawingColorChoice = parseDrawingColorChoice;
exports.parseDrawingColorOpacity = parseDrawingColorOpacity;
exports.patchChartData = patchChartData;
exports.pictureAdjustTileSvg = pictureAdjustTileSvg;
exports.pictureArtisticSections = pictureArtisticSections;
exports.pictureColorSections = pictureColorSections;
exports.pictureCorrectionsSections = pictureCorrectionsSections;
exports.pictureEffects = pictureEffects;
exports.pieceLetterSpacing = pieceLetterSpacing;
exports.presetShapeSections = presetShapeSections;
exports.projectSmartArtViewBoxRect = projectSmartArtViewBoxRect;
exports.proportionalLineHeight = proportionalLineHeight;
exports.pushRecentShape = pushRecentShape;
exports.quadToCubicControls = quadToCubicControls;
exports.quarterTurnPatch = quarterTurnPatch;
exports.quickStyleShapeStyle = quickStyleShapeStyle;
exports.quickStyleSwatchCss = quickStyleSwatchCss;
exports.quickStyleSwatchStyleAttr = quickStyleSwatchStyleAttr;
exports.readRecentShapes = readRecentShapes;
exports.reanchorEditFrame = reanchorEditFrame;
exports.recolorInheritedText = recolorInheritedText;
exports.recordTableCellBold = recordTableCellBold;
exports.redistributeColumnWidth = redistributeColumnWidth;
exports.renderedImageCorrections = renderedImageCorrections;
exports.replaceElementInList = replaceElementInList;
exports.resetDesignTrackingCache = resetDesignTrackingCache;
exports.resetMetricTrackingCache = resetMetricTrackingCache;
exports.resolveAccentHex = resolveAccentHex;
exports.resolveAutoFitFontScale = resolveAutoFitFontScale;
exports.resolveDrawingShapeNodeId = resolveDrawingShapeNodeId;
exports.resolveEastAsianBreakOptions = resolveEastAsianBreakOptions;
exports.resolveFontAscentPx = resolveFontAscentPx;
exports.resolveFontKerning = resolveFontKerning;
exports.resolveFontRefIdx = resolveFontRefIdx;
exports.resolveLineHeight = resolveLineHeight;
exports.resolveMetricTracking = resolveMetricTracking;
exports.resolveMetricTrackingPx = resolveMetricTrackingPx;
exports.resolvePairKerningPx = resolvePairKerningPx;
exports.resolveRunFont = resolveRunFont;
exports.resolveStyleDiagonalBorders = resolveStyleDiagonalBorders;
exports.resolveTableStyleCell3D = resolveTableStyleCell3D;
exports.resolveTableStyleContext = resolveTableStyleContext;
exports.resolveTableStyleEntry = resolveTableStyleEntry;
exports.resolveTextOutlineDashCss = resolveTextOutlineDashCss;
exports.resolveTrackedTextWidth = resolveTrackedTextWidth;
exports.resolveUnderlineDecorationStyle = resolveUnderlineDecorationStyle;
exports.resolveUnderlineLineDecoration = resolveUnderlineLineDecoration;
exports.resolveVerticalAnchorJustifyContent = resolveVerticalAnchorJustifyContent;
exports.runDrawingArrange = runDrawingArrange;
exports.sameHex = sameHex;
exports.scaleFontSizeForAutoFit = scaleFontSizeForAutoFit;
exports.segmentStyleToCss = segmentStyleToCss;
exports.settleTracking = settleTracking;
exports.shapeGalleryItem = shapeGalleryItem;
exports.shapeGalleryItemForValue = shapeGalleryItemForValue;
exports.shapeGallerySections = shapeGallerySections;
exports.shapeQuickStyleLabel = shapeQuickStyleLabel;
exports.shapeQuickStylePatch = shapeQuickStylePatch;
exports.shapeStyleWithoutFormatting = shapeStyleWithoutFormatting;
exports.shapeThumbnailPath = shapeThumbnailPath;
exports.shapeTileSvg = shapeTileSvg;
exports.shouldCommitSmartArtNodeText = shouldCommitSmartArtNodeText;
exports.shouldShowAccessibilitySection = shouldShowAccessibilitySection;
exports.signedPercent = signedPercent;
exports.simplifyFreeformVertices = simplifyFreeformVertices;
exports.sizePositionSections = sizePositionSections;
exports.smallCapsTextPieces = smallCapsTextPieces;
exports.smartArtColorLabel = smartArtColorLabel;
exports.smartArtColorPatch = smartArtColorPatch;
exports.smartArtNodeSwatches = smartArtNodeSwatches;
exports.splitCubic = splitCubic;
exports.splitEastAsianBreaks = splitEastAsianBreaks;
exports.splitEastAsianRunPieces = splitEastAsianRunPieces;
exports.splitRunForMetrics = splitRunForMetrics;
exports.splitStyledRun = splitStyledRun;
exports.splitWordsForUnderline = splitWordsForUnderline;
exports.splitsUnderlineIntoWords = splitsUnderlineIntoWords;
exports.stripUnderlineDecoration = stripUnderlineDecoration;
exports.supportsAltTextField = supportsAltTextField;
exports.supportsTitleField = supportsTitleField;
exports.svgArcToCubics = svgArcToCubics;
exports.svgId = svgId;
exports.tableContainerCss = tableContainerCss;
exports.tableFrameCss = tableFrameCss;
exports.tableLayoutCells = tableLayoutCells;
exports.textRunColor = textRunColor;
exports.textWarpStyle = textWarpStyle;
exports.themeShapeStyleXml = themeShapeStyleXml;
exports.tileSpecFromShapeStyle = tileSpecFromShapeStyle;
exports.toCssTextOrientation = toCssTextOrientation;
exports.toCssVerticalDirection = toCssVerticalDirection;
exports.toCssWritingMode = toCssWritingMode;
exports.trackingPendingStyle = trackingPendingStyle;
exports.warpPreviewPath = warpPreviewPath;
exports.wordArtBodyStyle = wordArtBodyStyle;
exports.wordArtRunStyle = wordArtRunStyle;
exports.wordArtTileSvg = wordArtTileSvg;
