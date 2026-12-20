'use strict';

var chunkJKGLWPHS_cjs = require('./chunk-JKGLWPHS.cjs');
var chunkJUW2EXXO_cjs = require('./chunk-JUW2EXXO.cjs');
var chunk23WEOWLT_cjs = require('./chunk-23WEOWLT.cjs');
var pptx = require('ooxml-core/pptx');
var chart = require('ooxml-core/chart');
var regionMap = require('ooxml-core/chart/region-map');

var CHART_PX_PER_PT = 4 / 3;
function chartFontPx(sizePt) {
  return sizePt * CHART_PX_PER_PT;
}
var DEFAULT_CHART_TEXT_PX = chartFontPx(10);
var DEFAULT_CHART_DATA_LABEL_PX = chartFontPx(9);
function isGenericFamily(name) {
  return /^(?:serif|sans-serif|monospace|cursive|fantasy|system-ui|ui-[a-z-]+|emoji|math|fangsong)$/iu.test(
    name.trim()
  );
}
function chartTextFontFamily(style) {
  const faces = [style?.fontFamily?.trim(), style?.eastAsiaFontFamily?.trim()].filter(
    (face) => face !== void 0 && face !== "" && !face.startsWith("+")
  );
  const [first] = faces;
  if (first === void 0) {
    return void 0;
  }
  const named = [];
  const generic = [];
  for (const face of faces) {
    named.push(face);
    for (const substitute of pptx.getSubstituteFonts(face)) {
      (isGenericFamily(substitute) ? generic : named).push(substitute);
    }
  }
  return pptx.buildFontFamilyString(first, [...named.slice(1), ...generic]);
}

// src/pptx/render/chart-overlays-axis-titles.ts
var AXIS_TITLE_COLOR = "#475569";
function computeAxisTitlePrimitives(chartData, layout) {
  const out = [];
  const axes = chartData.axes;
  if (!axes || axes.length === 0) {
    return out;
  }
  const titleFontPx = (axis) => axis.fontSize !== void 0 ? chartFontPx(axis.fontSize) : DEFAULT_CHART_TEXT_PX;
  const catAxis = axes.find((a) => a.axisType === "catAx" && a.axPos !== "r" && a.titleText);
  if (catAxis?.titleText) {
    const xTitle = {
      kind: "text",
      x: layout.plotLeft + layout.plotWidth / 2,
      y: layout.plotBottom + 22,
      text: catAxis.titleText,
      fontSize: titleFontPx(catAxis),
      fill: AXIS_TITLE_COLOR,
      textAnchor: "middle",
      fontWeight: "bold"
    };
    out.push(xTitle);
  }
  const valAxis = axes.find((a) => a.axisType === "valAx" && a.axPos !== "r" && a.titleText) ?? axes.find((a) => a.axisType === "valAx" && a.titleText);
  if (valAxis?.titleText) {
    const yx = 12;
    const yy = layout.plotTop + layout.plotHeight / 2;
    const yTitle = {
      kind: "text",
      x: yx,
      y: yy,
      text: valAxis.titleText,
      fontSize: titleFontPx(valAxis),
      fill: AXIS_TITLE_COLOR,
      textAnchor: "middle",
      fontWeight: "bold",
      transform: `rotate(-90, ${yx}, ${yy})`
    };
    out.push(yTitle);
  }
  return out;
}

// src/pptx/render/chart-legend-placement.ts
var KNOWN_SIDES = /* @__PURE__ */ new Set(["b", "t", "l", "r"]);
function resolveLegendPlacement(legendPos) {
  if (legendPos === "tr") {
    return { side: "r", overlaysPlot: true };
  }
  const side = legendPos !== void 0 && KNOWN_SIDES.has(legendPos) ? legendPos : "b";
  return { side, overlaysPlot: false };
}
function reserveLegendSpace(legendPos, rect) {
  const placement = resolveLegendPlacement(legendPos);
  if (placement.overlaysPlot) {
    return rect;
  }
  if (placement.side === "b") {
    return { ...rect, plotBottom: rect.plotBottom - 20 };
  }
  if (placement.side === "t") {
    return { ...rect, plotTop: rect.plotTop + 20 };
  }
  if (placement.side === "r") {
    return { ...rect, plotRight: rect.plotRight - 80 };
  }
  if (placement.side === "l") {
    return { ...rect, plotLeft: rect.plotLeft + 80 };
  }
  return rect;
}
function buildMarkerPrimitive(input) {
  return chart.buildMarkerPrimitive(input);
}

// src/pptx/render/chart-datapoint-style.ts
function findDataPoint(series, pointIndex) {
  return series.dataPoints?.find((p) => p.idx === pointIndex);
}
function resolveDataPointFill(series, pointIndex, fallbackColor) {
  const point = findDataPoint(series, pointIndex);
  return point?.spPr?.fillColor ?? series.color ?? fallbackColor;
}
function resolveVaryColorFill(series, pointIndex, paletteColor3) {
  return findDataPoint(series, pointIndex)?.spPr?.fillColor ?? paletteColor3;
}
function resolveDataPointExplosion(series, pointIndex) {
  const point = findDataPoint(series, pointIndex);
  return point?.explosion ?? series.explosion ?? 0;
}
function resolveDataPointMarker(series, pointIndex, seriesPosition = 0) {
  const point = findDataPoint(series, pointIndex)?.marker;
  const hasMarker = point !== void 0 || series.marker !== void 0;
  const rawSymbol = point?.symbol ?? series.marker?.symbol;
  const symbol = hasMarker && (rawSymbol === void 0 || rawSymbol === "auto") ? chart.automaticMarkerSymbol(series.idx ?? seriesPosition) : rawSymbol;
  return {
    symbol,
    size: point?.size ?? series.marker?.size,
    fill: point?.spPr?.fillColor ?? series.marker?.spPr?.fillColor,
    stroke: point?.spPr?.strokeColor ?? series.marker?.spPr?.strokeColor,
    strokeWidth: point?.spPr?.strokeWidth ?? series.marker?.spPr?.strokeWidth
  };
}
function upsertDataPoint(dataPoints, point) {
  const next = [...dataPoints ?? []];
  const position = next.findIndex((candidate) => candidate.idx === point.idx);
  if (position >= 0) {
    next[position] = point;
  } else {
    next.push(point);
  }
  return next;
}

// src/pptx/render/connector-dash.ts
function buildDashArray(dash, strokeWidth, customDashSegments, lineCap) {
  const segments = customDashSegments && customDashSegments.length > 0 ? customDashSegments.map((seg) => ({ dash: seg.dash, space: seg.space })) : void 0;
  const dashType = segments ? "custom" : chunk23WEOWLT_cjs.normalizeStrokeDashType(dash);
  return chunk23WEOWLT_cjs.getSvgStrokeDasharray(dashType, strokeWidth, segments, lineCap);
}
function connectorSquareCapPath(d, style, strokeWidth, hasMarkersOrStrands) {
  if (hasMarkersOrStrands || style?.lineCap !== "sq" || !style.strokeDash) return void 0;
  if (chunk23WEOWLT_cjs.normalizeStrokeDashType(style.strokeDash) === "solid") return void 0;
  const out = chunk23WEOWLT_cjs.squareCapDashedPathData(
    d,
    Math.max(strokeWidth, 1),
    style.strokeDash,
    style.lineCap,
    style.customDashSegments
  );
  return out === d ? void 0 : out;
}

// src/pptx/render/chart-legend-swatch.ts
var LEGEND_LINE_SWATCH_WIDTH = 2;
var LEGEND_MARKER_RADIUS = 3;
var SWATCH_CENTER_Y = -2;
var SWATCH_WIDTH = 10;
function resolveLegendSwatchKind(kind) {
  return kind === "line" || kind === "scatter" ? "line" : "rect";
}
function buildLineLegendSwatch(series, color, seriesPosition = 0) {
  const resolved = resolveDataPointMarker(series, -1, seriesPosition), primitives = [];
  if (!series.lineNoFill) {
    const dashArray2 = buildDashArray(series.lineDashStyle, LEGEND_LINE_SWATCH_WIDTH);
    primitives.push({
      kind: "line",
      x1: 0,
      y1: SWATCH_CENTER_Y,
      x2: SWATCH_WIDTH,
      y2: SWATCH_CENTER_Y,
      stroke: color,
      strokeWidth: LEGEND_LINE_SWATCH_WIDTH,
      ...dashArray2 ? { dashArray: dashArray2 } : {}
    });
  }
  const marker = buildMarkerPrimitive({
    symbol: resolved.symbol,
    // Deliberately ignore the series' authored size (see doc comment above).
    size: void 0,
    cx: SWATCH_WIDTH / 2,
    cy: SWATCH_CENTER_Y,
    fill: resolved.fill ?? color,
    defaultRadius: LEGEND_MARKER_RADIUS,
    ...chart.markerOutline(resolved)
  });
  if (marker) {
    primitives.push(marker);
  }
  return { primitives };
}
function buildTrendlineLegendSwatch(color, strokeWidth, dashArray2) {
  return {
    primitives: [
      {
        kind: "line",
        x1: 0,
        y1: SWATCH_CENTER_Y,
        x2: SWATCH_WIDTH,
        y2: SWATCH_CENTER_Y,
        stroke: color,
        strokeWidth,
        dashArray: dashArray2
      }
    ]
  };
}

// src/pptx/render/chart-trendline-defaults.ts
var DEFAULT_TRENDLINE_WIDTH = 1.5;
var DEFAULT_TRENDLINE_DASH = "sysDot";
function resolveChartPalette(chartData) {
  if (chartData.colorPalette && chartData.colorPalette.length > 0) {
    return [...chartData.colorPalette];
  }
  return [...chart.getChartStylePalette(chartData.style?.styleId, chartData.themeAccentColors)];
}
function withResolvedPalette(chartData) {
  return chartData.colorPalette && chartData.colorPalette.length > 0 ? chartData : { ...chartData, colorPalette: resolveChartPalette(chartData) };
}

// src/pptx/render/chart-style-defaults.ts
var DEFAULT_LABEL_COLOR = "#334155";
var DEFAULT_TITLE_TEXT_PX = 12;
function sizePx(entry, fallbackPx) {
  return entry?.fontSize !== void 0 ? chartFontPx(entry.fontSize) : fallbackPx;
}
function colorOr(entry, fallback) {
  return entry?.color ?? fallback;
}
function resolveChartStyleDefaults(chartData) {
  const def = chartData?.chartStyleDefinition;
  const axisEntry = def?.categoryAxis ?? def?.valueAxis ?? def?.axisTitle;
  return {
    bodyTextPx: sizePx(axisEntry, DEFAULT_CHART_TEXT_PX),
    dataLabelTextPx: sizePx(def?.dataLabel, DEFAULT_CHART_DATA_LABEL_PX),
    legendTextPx: sizePx(def?.legend, DEFAULT_CHART_TEXT_PX),
    titleTextPx: sizePx(def?.title, DEFAULT_TITLE_TEXT_PX),
    axisTextColor: colorOr(axisEntry, DEFAULT_LABEL_COLOR),
    dataLabelTextColor: colorOr(def?.dataLabel, DEFAULT_LABEL_COLOR),
    legendTextColor: colorOr(def?.legend, DEFAULT_LABEL_COLOR),
    titleTextColor: colorOr(def?.title, DEFAULT_LABEL_COLOR),
    gridlineColor: def?.gridlineMajor?.lineColor ?? def?.gridlineMinor?.lineColor,
    chartAreaFillColor: def?.chartArea?.fillColor,
    plotAreaFillColor: def?.plotArea?.fillColor,
    seriesLineWidthPt: def?.dataPointLine?.lineWidth ?? def?.dataPoint?.lineWidth
  };
}

// src/pptx/render/chart-text-defaults.ts
function resolveChartTextStyle(chartData, ...levels) {
  const style = {};
  for (const level of [chartData?.style?.textStyle, ...levels]) {
    for (const [key, value] of Object.entries(level ?? {})) {
      if (value !== void 0) {
        Object.assign(style, { [key]: value });
      }
    }
  }
  return Object.keys(style).length > 0 ? style : void 0;
}
function withChartTextDefaults(chartData) {
  const axes = chartData.axes;
  if (!axes?.length || !chartData.style?.textStyle && !axes.some((a) => a.eastAsiaFontFamily)) {
    return chartData;
  }
  return {
    ...chartData,
    axes: axes.map((axis) => {
      const text = resolveChartTextStyle(chartData, {
        fontFamily: axis.fontFamily,
        eastAsiaFontFamily: axis.eastAsiaFontFamily,
        fontSize: axis.fontSize,
        bold: axis.fontBold,
        color: axis.fontColor
      });
      const fontFamily = chartTextFontFamily(text);
      return {
        ...axis,
        ...fontFamily ? { fontFamily } : {},
        ...text?.fontSize !== void 0 ? { fontSize: text.fontSize } : {},
        ...text?.bold !== void 0 ? { fontBold: text.bold } : {},
        ...text?.color ? { fontColor: text.color } : {}
      };
    })
  };
}

// src/pptx/render/chart-title-style.ts
var DEFAULT_TITLE_FONT_WEIGHT = 600;
var DEFAULT_TITLE_FILL = "#1e293b";
function titleBaselineFor(fontSizePx) {
  return Math.round((fontSizePx * 0.8 + 8) * 100) / 100;
}
function fitTitleBand(vm, fontSizePx) {
  const target = titleBaselineFor(fontSizePx);
  if (vm.title === void 0 || vm.titleY >= target) {
    return { titleY: vm.titleY, legendY: vm.legendY };
  }
  const delta = target - vm.titleY;
  const topLegend = vm.legend.length > 0 && vm.legendY <= target + 4;
  return { titleY: target, legendY: topLegend ? vm.legendY + delta : vm.legendY };
}
function resolveChartTitleTextStyle(chartData) {
  const style = chartData?.style;
  const defaults = resolveChartStyleDefaults(chartData);
  const hasStylePartTitle = chartData?.chartStyleDefinition?.title !== void 0;
  const fontSize = style?.titleFontSize !== void 0 ? chartFontPx(style.titleFontSize) : defaults.titleTextPx;
  const bold = style?.titleFontBold ?? chartData?.chartStyleDefinition?.title?.bold;
  const fontWeight = bold === void 0 ? DEFAULT_TITLE_FONT_WEIGHT : bold ? 700 : 400;
  const fill = style?.titleFontColor ?? (hasStylePartTitle ? defaults.titleTextColor : DEFAULT_TITLE_FILL);
  const fontFamily = chartTextFontFamily(
    resolveChartTextStyle(chartData, {
      fontFamily: style?.titleFontFamily?.trim() || void 0,
      eastAsiaFontFamily: style?.titleEastAsiaFontFamily
    })
  );
  return fontFamily ? { fontSize, fontWeight, fill, fontFamily } : { fontSize, fontWeight, fill };
}

// src/pptx/render/chart-title-runs.ts
function resolveChartTitleRunSpans(chartData) {
  const runs = chartData?.titleRuns;
  if (!runs || runs.length === 0) {
    return void 0;
  }
  const base = resolveChartTitleTextStyle(chartData);
  return runs.map((run) => ({
    text: runs.length === 1 ? chartData?.title ?? run.text : run.text,
    fontSize: run.fontSize !== void 0 ? chartFontPx(run.fontSize) : base.fontSize,
    fontWeight: run.bold !== void 0 ? run.bold ? 700 : 400 : base.fontWeight,
    ...run.italic ? { fontStyle: "italic" } : {},
    fill: run.color ?? base.fill,
    ...base.fontFamily ? { fontFamily: base.fontFamily } : {}
  }));
}
function dominantRunStyle(runs) {
  let best = runs[0];
  for (const run of runs.slice(1)) {
    if (run.text.length > best.text.length) {
      best = run;
    }
  }
  const { bold, italic, fontSize, color } = best;
  return {
    ...bold !== void 0 ? { bold } : {},
    ...italic !== void 0 ? { italic } : {},
    ...fontSize !== void 0 ? { fontSize } : {},
    ...color !== void 0 ? { color } : {}
  };
}
function collapseChartTitleRunsForEdit(chartData, newText) {
  const runs = chartData?.titleRuns;
  if (!runs || runs.length <= 1) {
    return { title: newText };
  }
  return { title: newText, titleRuns: [{ ...dominantRunStyle(runs), text: newText }] };
}

// src/pptx/render/chart-title-band.ts
var CHART_TITLE_TOP_INSET_PX = 10.8 * CHART_PX_PER_PT;
var TITLE_BOTTOM_INSET_PX = 3.6 * CHART_PX_PER_PT;
var TITLE_ASCENT = 0.95;
var TITLE_DESCENT = 0.25;
var TITLE_LINE_HEIGHT = 1.2;
var LEGACY_CHART_TITLE_BAND_PX = 20;
function chartTitleBand(fontSizePx, lines = 1) {
  const size = Number.isFinite(fontSizePx) && fontSizePx > 0 ? fontSizePx : 12;
  const lineCount = Number.isFinite(lines) && lines >= 1 ? Math.floor(lines) : 1;
  const baselineY = CHART_TITLE_TOP_INSET_PX + size * TITLE_ASCENT;
  const lastBaseline = baselineY + (lineCount - 1) * size * TITLE_LINE_HEIGHT;
  return {
    baselineY,
    bandHeight: lastBaseline + size * TITLE_DESCENT + TITLE_BOTTOM_INSET_PX
  };
}
function chartTitleFontPx(chartData) {
  const base = resolveChartTitleTextStyle(chartData).fontSize;
  const runs = resolveChartTitleRunSpans(chartData) ?? [];
  return runs.reduce((max, run) => Math.max(max, run.fontSize), base);
}
function chartTitleBandFor(chartData) {
  if (!chartData?.style?.hasTitle) {
    return void 0;
  }
  return chartTitleBand(chartTitleFontPx(chartData));
}
function chartTitleReservePx(chartData) {
  return chartTitleBandFor(chartData)?.bandHeight ?? 0;
}
function withChartTitleBand(vm, chartData) {
  const band2 = chartTitleBandFor(chartData);
  if (!band2 || vm.title === void 0) {
    return vm;
  }
  const placement = resolveLegendPlacement(chartData.style?.legendPosition ?? "b");
  const topLegend = chartData.style?.hasLegend && placement.side === "t" && !placement.overlaysPlot;
  return {
    ...vm,
    titleY: band2.baselineY,
    ...topLegend ? { legendY: vm.legendY + band2.bandHeight - LEGACY_CHART_TITLE_BAND_PX } : {}
  };
}

// src/pptx/render/chart-helpers.ts
function seriesColor(series, index, styleId, colorPalette) {
  const explicit = series.color ?? series.marker?.spPr?.fillColor;
  if (explicit) {
    return explicit;
  }
  if (colorPalette && colorPalette.length > 0) {
    return colorPalette[index % colorPalette.length];
  }
  const palette = chart.getChartStylePalette(styleId);
  return palette[index % palette.length];
}
function paletteColor(index, styleId, colorPalette) {
  if (colorPalette && colorPalette.length > 0) {
    return colorPalette[index % colorPalette.length];
  }
  const palette = chart.getChartStylePalette(styleId);
  return palette[index % palette.length];
}
var computeValueRange = chart.computeAxisValueRange;
function valueToY(val, range, topY, bottomY) {
  const usable = bottomY - topY;
  let ratio;
  if (range.logScale && range.logBase) {
    const base = range.logBase;
    const clampedVal = Math.max(val, range.min);
    const logVal = Math.log(clampedVal) / Math.log(base);
    const logMin = Math.log(range.min) / Math.log(base);
    ratio = (logVal - logMin) / range.span;
  } else {
    ratio = (val - range.min) / range.span;
  }
  return range.reverseOrder ? topY + ratio * usable : bottomY - ratio * usable;
}
var formatAxisValue = chart.formatCompactAxisValue;
function computeLayout(elementWidth, elementHeight, style, hasAxes, legendPos, options) {
  const svgWidth = Math.max(1, elementWidth);
  const svgHeight = Math.max(1, elementHeight);
  let plotLeft = hasAxes ? 48 : 8;
  let plotTop = 8;
  let plotRight = svgWidth - 8;
  let plotBottom = svgHeight - (hasAxes ? 24 : 8);
  if (style?.hasTitle) {
    plotTop += chartTitleBand(
      style.titleFontSize !== void 0 ? chartFontPx(style.titleFontSize) : 12
    ).bandHeight;
  }
  if (style?.hasLegend) {
    ({ plotLeft, plotTop, plotRight, plotBottom } = reserveLegendSpace(legendPos, {
      plotLeft,
      plotTop,
      plotRight,
      plotBottom
    }));
  }
  if (options?.hasSecondaryValueAxis) {
    plotRight -= 40;
  }
  if (options?.hasSecondaryCategoryAxis) {
    plotTop += 16;
  }
  if (options?.hasDataTable) {
    const rowCount = options.dataTableRowCount ?? 1;
    plotBottom -= 14 + rowCount * 14;
  }
  const pw = Math.max(plotRight - plotLeft, 1);
  const ph = Math.max(plotBottom - plotTop, 1);
  return {
    plotLeft,
    plotTop,
    plotRight: plotLeft + pw,
    plotBottom: plotTop + ph,
    plotWidth: pw,
    plotHeight: ph,
    svgWidth,
    svgHeight
  };
}
function getPrimaryValueAxis(axes) {
  if (!axes) {
    return void 0;
  }
  return axes.find((a) => a.axisType === "valAx" && a.axPos !== "r") ?? axes.find((a) => a.axisType === "valAx");
}
function resolveCategoryLabels(chartData) {
  if (chartData.categories.length > 0) {
    return chartData.categories;
  }
  const longest = chartData.series.reduce((max, s) => Math.max(max, s.values.length), 0);
  return Array.from({ length: longest }, (_, i) => String(i + 1));
}
var DEFAULT_PALETTE = chart.DEFAULT_CHART_PALETTE;
function paletteColor2(index, colorPalette) {
  const pal = colorPalette && colorPalette.length > 0 ? colorPalette : DEFAULT_PALETTE;
  return pal[index % pal.length];
}
function seriesColor2(series, index, colorPalette) {
  return series.color ?? series.marker?.spPr?.fillColor ?? paletteColor2(index, colorPalette);
}
var computeValueRange2 = chart.computeAxisValueRange;
var computeStackedValueRange = chart.computeAxisStackedValueRange;
function valueToY2(val, range, topY, bottomY) {
  const usable = bottomY - topY;
  let ratio;
  if (range.logScale && range.logBase) {
    const base = range.logBase, clampedVal = Math.max(val, range.min), logVal = Math.log(clampedVal) / Math.log(base), logMin = Math.log(range.min) / Math.log(base);
    ratio = (logVal - logMin) / range.span;
  } else {
    ratio = (val - range.min) / range.span;
  }
  return range.reverseOrder ? topY + ratio * usable : bottomY - ratio * usable;
}
function formatAxisValue2(val, formatCode) {
  const formatted = chart.formatChartNumber(val, formatCode);
  if (formatted !== void 0) {
    return formatted;
  }
  if (Math.abs(val) >= 1e6) {
    return `${(val / 1e6).toFixed(1)}M`;
  }
  if (Math.abs(val) >= 1e3) {
    return `${(val / 1e3).toFixed(1)}K`;
  }
  if (Number.isInteger(val)) {
    return String(val);
  }
  return val.toFixed(1);
}
function buildMarkTooltip(seriesName, categoryLabel, value, numberFormat) {
  const label = [seriesName, categoryLabel].filter((part) => Boolean(part && part.length > 0)).join(", "), formatted = formatAxisValue2(value, numberFormat);
  return label.length > 0 ? `${label}: ${formatted}` : formatted;
}

// src/pptx/render/chart-legend-build.ts
var TRENDLINE_LEGEND_PREFIX = {
  linear: "Linear",
  exponential: "Expon.",
  logarithmic: "Log.",
  power: "Power",
  polynomial: "Poly.",
  movingAvg: "Moving Average"
};
function resolveLegendAnchorPosition(svgWidth, svgHeight, plotTop, legendPos) {
  let legendX = svgWidth / 2, legendY = svgHeight - 8, legendAnchor = "middle";
  const side = resolveLegendPlacement(legendPos).side;
  if (side === "r") {
    legendX = svgWidth - 75;
    legendY = plotTop;
    legendAnchor = "start";
  } else if (side === "l") {
    legendX = 4;
    legendY = plotTop;
    legendAnchor = "start";
  } else if (side === "t") {
    legendY = 28;
  }
  return { legendX, legendY, legendAnchor };
}
function buildLegend(series, colorPalette, svgWidth, legendPos, svgHeight, plotTop, swatchKind = "rect") {
  const legend = series.map((s, i) => {
    const color = seriesColor2(s, i, colorPalette), kind = Array.isArray(swatchKind) ? swatchKind[i] ?? "rect" : swatchKind;
    return {
      color,
      label: s.name,
      ...kind === "line" ? { lineSwatch: buildLineLegendSwatch(s, color, i) } : {}
    };
  });
  series.forEach((s, i) => {
    if (!s.trendlines || s.trendlines.length === 0) {
      return;
    }
    const fallbackColor = seriesColor2(s, i, colorPalette);
    s.trendlines.forEach((tl) => {
      const color = tl.color ?? fallbackColor;
      const strokeWidth = tl.lineWidth ?? DEFAULT_TRENDLINE_WIDTH;
      legend.push({
        color,
        label: tl.name ?? `${TRENDLINE_LEGEND_PREFIX[tl.trendlineType]} (${s.name})`,
        lineSwatch: buildTrendlineLegendSwatch(
          color,
          strokeWidth,
          buildDashArray(tl.lineDashStyle ?? DEFAULT_TRENDLINE_DASH, strokeWidth)
        )
      });
    });
  });
  const { legendX, legendY, legendAnchor } = resolveLegendAnchorPosition(
    svgWidth,
    svgHeight,
    plotTop,
    legendPos
  );
  return { legend, legendX, legendY, legendAnchor };
}

// src/pptx/render/chart-view-model-bars.ts
function computeBarRects(series, catCount, layout, range, colorPalette) {
  const rects = [], seriesCount = Math.max(series.length, 1), barGroupWidth = layout.plotWidth / Math.max(catCount, 1), { singleBarWidth, clusterWidth } = chart.clusteredBarGeometry(barGroupWidth, seriesCount, {}), groupOffset = (barGroupWidth - clusterWidth) / 2;
  for (let ci = 0; ci < catCount; ci++) {
    for (let si = 0; si < series.length; si++) {
      const val = series[si].values[ci] ?? 0, x = layout.plotLeft + barGroupWidth * ci + groupOffset + singleBarWidth * si, zeroY = valueToY2(0, range, layout.plotTop, layout.plotBottom), valY = valueToY2(val, range, layout.plotTop, layout.plotBottom), y = Math.min(zeroY, valY), h = Math.max(Math.abs(zeroY - valY), 1);
      rects.push({
        x,
        y,
        w: singleBarWidth,
        h,
        fill: seriesColor2(series[si], si, colorPalette)
      });
    }
  }
  return rects;
}
function stackedBarWidth(slotWidth, gapWidth) {
  return chart.clusteredBarGeometry(slotWidth, 1, gapWidth === void 0 ? {} : { barGapWidth: gapWidth }).singleBarWidth;
}
function clipStackedSegment(base, value, range) {
  const low = Math.max(Math.min(base, base + value), range.min), high = Math.min(Math.max(base, base + value), range.max);
  return high > low ? { low, high } : void 0;
}
function stackedSegmentExtent(baseCoord, tipCoord, minSize) {
  const size = Math.max(Math.abs(tipCoord - baseCoord), minSize);
  return { start: tipCoord < baseCoord ? baseCoord - size : baseCoord, size };
}
function computeStackedBarRects(series, catCount, layout, range, colorPalette, gapWidth) {
  const rects = [], slot = layout.plotWidth / Math.max(catCount, 1), barW = stackedBarWidth(slot, gapWidth), barOffset = (slot - barW) / 2;
  for (let ci = 0; ci < catCount; ci++) {
    let posTotal = 0, negTotal = 0;
    for (let si = 0; si < series.length; si++) {
      const val = series[si].values[ci] ?? 0;
      if (val === 0) {
        continue;
      }
      const base = val > 0 ? posTotal : negTotal;
      if (val > 0) {
        posTotal += val;
      } else {
        negTotal += val;
      }
      const segment = clipStackedSegment(base, val, range);
      if (!segment) {
        continue;
      }
      const baseY = valueToY2(
        val > 0 ? segment.low : segment.high,
        range,
        layout.plotTop,
        layout.plotBottom
      ), tipY = valueToY2(
        val > 0 ? segment.high : segment.low,
        range,
        layout.plotTop,
        layout.plotBottom
      ), { start, size } = stackedSegmentExtent(baseY, tipY, 1);
      rects.push({
        x: layout.plotLeft + slot * ci + barOffset,
        y: start,
        w: barW,
        h: size,
        fill: seriesColor2(series[si], si, colorPalette),
        seriesIndex: si,
        pointIndex: ci
      });
    }
  }
  return rects;
}
function computeLinePoints(values, catCount, layout, range) {
  const n = Math.max(catCount, 2);
  return values.map((val, i) => {
    const nx = n > 1 ? i / (n - 1) : 0, x = layout.plotLeft + layout.plotWidth * nx, y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    return { x, y };
  });
}
function linePointsToSvgString(points) {
  return points.map((p) => `${p.x.toFixed(2)},${p.y.toFixed(2)}`).join(" ");
}

// src/pptx/render/chart-legend-layout.ts
var LEGEND_ITEM_WIDTH = 80;
var LEGEND_ITEM_HEIGHT = 14;
var DEFAULT_LEGEND_FONT_SIZE = 9;
var DEFAULT_LEGEND_TEXT_COLOR = "#475569";
function legendLabel(entry, translate) {
  if (!entry.labelKey || !translate) {
    return entry.label;
  }
  const value = translate(entry.labelKey);
  return value && value !== entry.labelKey ? value : entry.label;
}
function computeChartLegendLayout(vm, translate) {
  const vertical = vm.legendAnchor === "start";
  return vm.legend.map((entry, i) => {
    const x = vertical ? vm.legendX : vm.legendX - vm.legend.length * LEGEND_ITEM_WIDTH / 2 + i * LEGEND_ITEM_WIDTH, y = vertical ? vm.legendY + i * LEGEND_ITEM_HEIGHT : vm.legendY, textStyle = entry.textStyle;
    return {
      x,
      y,
      color: entry.color,
      label: legendLabel(entry, translate),
      fontSize: textStyle?.fontSize !== void 0 ? chartFontPx(textStyle.fontSize) : DEFAULT_LEGEND_FONT_SIZE,
      fill: textStyle?.color ?? DEFAULT_LEGEND_TEXT_COLOR,
      fontWeight: textStyle?.bold ? "bold" : "normal",
      fontStyle: textStyle?.italic ? "italic" : "normal",
      fontFamily: chartTextFontFamily(textStyle),
      ...entry.lineSwatch ? { lineSwatch: entry.lineSwatch } : {}
    };
  });
}
var r4 = (v) => Math.round(v * 1e4) / 1e4;
var attr = (value) => value.replace(/[<>&"]/gu, "");
var serial = 0;
function resetPaintIds() {
  serial = 0;
}
var nextId = (prefix) => `${prefix}${++serial}`;
function stopsMarkup(stops) {
  return stops.map(
    (stop) => `<stop offset="${r4(stop.offset)}" stop-color="${attr(stop.color)}"${stop.opacity !== void 0 && stop.opacity < 1 ? ` stop-opacity="${r4(stop.opacity)}"` : ""}/>`
  ).join("");
}
function gradientPaint(gradient, box) {
  const id = nextId("pg");
  const def = chart.buildChartGradientDef(id, gradient, { width: box.w, height: box.h });
  if (def.kind === "linearGradient") {
    const x = (u) => r4(box.x + u * box.w);
    const y = (v) => r4(box.y + v * box.h);
    return {
      defs: `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${x(def.x1)}" y1="${y(def.y1)}" x2="${x(def.x2)}" y2="${y(def.y2)}">${stopsMarkup(def.stops)}</linearGradient>`,
      paint: `url(#${id})`
    };
  }
  if (def.kind === "radialGradient") {
    return {
      defs: `<radialGradient id="${id}" cx="${r4(def.cx)}" cy="${r4(def.cy)}" r="${r4(def.r)}"${def.gradientTransform ? ` gradientTransform="${def.gradientTransform}"` : ""}>${stopsMarkup(def.stops)}</radialGradient>`,
      paint: `url(#${id})`
    };
  }
  return {
    defs: `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${r4(box.x)}" y="${r4(box.y)}" width="${r4(box.w)}" height="${r4(box.h)}"><image href="${attr(def.href)}" width="${r4(box.w)}" height="${r4(box.h)}" preserveAspectRatio="none"/></pattern>`,
    paint: `url(#${id})`
  };
}
function patternPaint(pattern) {
  const tile = chunk23WEOWLT_cjs.getPatternTile(pattern.preset, pattern.foreground, pattern.background);
  if (!tile) {
    return void 0;
  }
  const id = nextId("pp");
  return {
    defs: `<pattern id="${id}" patternUnits="userSpaceOnUse" width="${tile.w}" height="${tile.h}">${tile.inner}</pattern>`,
    paint: `url(#${id})`
  };
}
var PICTURE_TILE_PX = 48;
function picturePaint(src, box, tile) {
  const id = nextId("pi");
  const w = tile ? PICTURE_TILE_PX : box.w;
  const h = tile ? PICTURE_TILE_PX : box.h;
  return {
    defs: `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${r4(box.x)}" y="${r4(box.y)}" width="${r4(w)}" height="${r4(h)}"><image href="${attr(src)}" width="${r4(w)}" height="${r4(h)}" preserveAspectRatio="${tile ? "xMidYMid slice" : "none"}"/></pattern>`,
    paint: `url(#${id})`
  };
}

// src/pptx/render/chart-format/chart-format-effects-svg.ts
var r2 = (v) => Math.round(v * 100) / 100;
var ptToPx = (pt) => pt * CHART_PX_PER_PT;
var opacityOf = (transparency) => Math.max(0, Math.min(1, 1 - (transparency ?? 0) / 100));
function safeColor(color, fallback = "#000000") {
  return color && /^#[0-9a-f]{3,8}$/iu.test(color) ? color : fallback;
}
var esc = (value) => value.replace(/[<>&"]/gu, "");
function shapeMarkup(shape, paint) {
  const fill = paint.fill ?? "none";
  const stroke = paint.stroke ? ` stroke="${paint.stroke}" stroke-width="${r2(paint.strokeWidth ?? 1)}" stroke-linejoin="round"` : "";
  switch (shape.kind) {
    case "rect":
      return `<rect x="${r2(shape.x)}" y="${r2(shape.y)}" width="${r2(shape.w)}" height="${r2(shape.h)}"${shape.rx ? ` rx="${r2(shape.rx)}"` : ""} fill="${fill}"${stroke}/>`;
    case "circle":
      return `<circle cx="${r2(shape.cx)}" cy="${r2(shape.cy)}" r="${r2(shape.r)}" fill="${fill}"${stroke}/>`;
    case "path":
      return `<path d="${esc(shape.d)}" fill="${shape.filled ? fill : "none"}"${stroke}/>`;
    default: {
      const tag = shape.closed ? "polygon" : "polyline";
      return `<${tag} points="${esc(shape.points)}" fill="${shape.filled ? fill : "none"}"${stroke}/>`;
    }
  }
}
var isOutline = (shape) => (shape.kind === "path" || shape.kind === "poly") && !shape.filled;
var serial2 = 0;
var uid = (prefix) => `${prefix}${++serial2}`;
function resetEffectIds() {
  serial2 = 0;
  resetPaintIds();
}
function shadowMarkup(shapes, shadow) {
  const id = uid("s");
  const blur = ptToPx(shadow.blur) / 2;
  const dist = ptToPx(shadow.distance);
  const rad = shadow.angle * Math.PI / 180;
  const color = safeColor(shadow.color);
  const body = shapes.map(
    (shape) => shapeMarkup(
      shape,
      isOutline(shape) ? {
        stroke: color,
        strokeWidth: shape.kind !== "rect" && shape.kind !== "circle" ? shape.strokeWidth ?? 1 : 1
      } : { fill: color }
    )
  ).join("");
  return `<filter id="${id}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="${r2(blur)}"/></filter><g filter="url(#${id})" opacity="${r2(opacityOf(shadow.transparency))}" transform="translate(${r2(dist * Math.cos(rad))} ${r2(dist * Math.sin(rad))})">${body}</g>`;
}
function glowMarkup(shapes, glow) {
  const id = uid("g");
  const radius = ptToPx(glow.radius);
  const color = safeColor(glow.color, "#FFFFFF");
  const body = shapes.map(
    (shape) => shapeMarkup(shape, {
      ...isOutline(shape) ? {} : { fill: color },
      stroke: color,
      strokeWidth: radius + (isOutline(shape) && shape.kind !== "rect" && shape.kind !== "circle" ? shape.strokeWidth ?? 1 : 0)
    })
  ).join("");
  return `<filter id="${id}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="${r2(radius / 3)}"/></filter><g filter="url(#${id})" opacity="${r2(opacityOf(glow.transparency))}">${body}</g>`;
}
function softEdgeMarkup(shapes, softEdge, inner) {
  const id = uid("m");
  const blurId = uid("b");
  const r = ptToPx(softEdge);
  const mask = shapes.map((shape) => shapeMarkup(shape, { fill: "white", stroke: "black", strokeWidth: r })).join("");
  return `<filter id="${blurId}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="${r2(r / 4)}"/></filter><mask id="${id}" maskUnits="userSpaceOnUse"><g filter="url(#${blurId})">${mask}</g></mask><g mask="url(#${id})">${inner}</g>`;
}
function effectsBehind(shapes, effects) {
  if (!effects || shapes.length === 0) {
    return "";
  }
  return (effects.shadow ? shadowMarkup(shapes, effects.shadow) : "") + (effects.glow && effects.glow.radius > 0 ? glowMarkup(shapes, effects.glow) : "");
}
function paintedShapes(shapes, paint, softEdge) {
  const inner = shapes.map(paint).join("");
  return softEdge && softEdge > 0 ? softEdgeMarkup(shapes, softEdge, inner) : inner;
}
function fillPaintOf(fill, box, fallbackFill) {
  switch (fill?.kind) {
    case "solid":
      return {
        defs: "",
        paint: safeColor(fill.color, fallbackFill ?? "#FFFFFF"),
        opacity: opacityOf(fill.transparency)
      };
    case "gradient": {
      if (!fill.gradient || fill.gradient.stops.length < 2) return void 0;
      const server = gradientPaint(fill.gradient, box);
      return { ...server, opacity: 1 };
    }
    case "pattern": {
      const server = fill.pattern ? patternPaint(fill.pattern) : void 0;
      return server ? { ...server, opacity: 1 } : void 0;
    }
    case "picture": {
      const src = fill.picture?.src;
      if (!src) return void 0;
      const server = picturePaint(src, box, Boolean(fill.picture?.tile));
      return { ...server, opacity: opacityOf(fill.picture?.transparency) };
    }
    case "none":
      return void 0;
    default:
      return fallbackFill ? { defs: "", paint: fallbackFill, opacity: 1 } : void 0;
  }
}
function linePaintOf(line2, box) {
  if (line2?.kind === "solid") {
    return { defs: "", paint: safeColor(line2.color), opacity: opacityOf(line2.transparency) };
  }
  if (line2?.kind === "gradient" && line2.gradient && line2.gradient.stops.length >= 2) {
    return { ...gradientPaint(line2.gradient, box), opacity: opacityOf(line2.transparency) };
  }
  return void 0;
}
function compoundStrokes(compound) {
  switch (compound) {
    case "dbl":
      return [
        [1 / 3, -1 / 3],
        [1 / 3, 1 / 3]
      ];
    case "thickThin":
      return [
        [0.6, -0.2],
        [0.2, 0.4]
      ];
    case "thinThick":
      return [
        [0.2, -0.4],
        [0.6, 0.2]
      ];
    case "tri":
      return [
        [0.2, -0.4],
        [0.2, 0],
        [0.2, 0.4]
      ];
    default:
      return [[1, 0]];
  }
}
function boxMarkup(box, fill, line2, effects, fallbackFill) {
  const shape = { kind: "rect", ...box };
  const paint = fillPaintOf(fill, box, fallbackFill);
  const body = paint ? paint.defs + paintedShapes(
    [shape],
    (s) => shapeMarkup(s, { fill: paint.paint }).replace(
      "/>",
      ` fill-opacity="${r2(paint.opacity)}"/>`
    ),
    effects?.softEdge
  ) : "";
  const stroke = linePaintOf(line2, box);
  const width = ptToPx(line2?.width ?? 0.75);
  const border = stroke ? stroke.defs + compoundStrokes(line2?.compound).map(
    ([share, offset]) => shapeMarkup(
      {
        kind: "rect",
        x: box.x - offset * width,
        y: box.y - offset * width,
        w: box.w + 2 * offset * width,
        h: box.h + 2 * offset * width,
        ...box.rx ? { rx: box.rx } : {}
      },
      { stroke: stroke.paint, strokeWidth: width * share }
    ).replace("/>", ` stroke-opacity="${r2(stroke.opacity)}"/>`)
  ).join("") : "";
  const casting = paint || border ? effectsBehind([shape], effects) : "";
  return casting + body + border;
}
function svgDataUrl(width, height, body) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${r2(width)}" height="${r2(height)}" viewBox="0 0 ${r2(width)} ${r2(height)}">${body}</svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

// src/pptx/render/chart-format/chart-format-3d-svg.ts
var r22 = (v) => Math.round(v * 100) / 100;
var MATERIAL = {
  warmMatte: [0.45, 0.3],
  matte: [0.35, 0.25],
  plastic: [0.55, 0.3],
  metal: [0.7, 0.45],
  dkEdge: [0.35, 0.55],
  softEdge: [0.3, 0.2],
  flat: [0.12, 0.08],
  softmetal: [0.55, 0.35],
  clear: [0.3, 0.15],
  powder: [0.3, 0.2],
  translucentPowder: [0.25, 0.15],
  legacyMatte: [0.35, 0.25],
  legacyPlastic: [0.55, 0.3],
  legacyMetal: [0.7, 0.45],
  legacyWireframe: [0.1, 0.1]
};
var LIGHTING = { harsh: 1.3, soft: 0.7, flat: 0.35, flood: 1.1 };
var HARD = /* @__PURE__ */ new Set(["angle", "slope", "hardEdge", "artDeco", "cross", "divot", "riblet"]);
var serial3 = 0;
function resetBevelIds() {
  serial3 = 0;
}
function band(id, rect, side, size, color, opacity, hard) {
  const vertical = side === "top" || side === "bottom";
  const [x1, y1, x2, y2] = side === "top" ? [0, 0, 0, 1] : side === "bottom" ? [0, 1, 0, 0] : side === "left" ? [0, 0, 1, 0] : [1, 0, 0, 0];
  const stops = hard ? `<stop offset="0" stop-color="${color}" stop-opacity="${r22(opacity)}"/><stop offset="0.85" stop-color="${color}" stop-opacity="${r22(opacity * 0.8)}"/><stop offset="1" stop-color="${color}" stop-opacity="0"/>` : `<stop offset="0" stop-color="${color}" stop-opacity="${r22(opacity)}"/><stop offset="1" stop-color="${color}" stop-opacity="0"/>`;
  const bx = side === "right" ? rect.x + rect.w - size : rect.x;
  const by = side === "bottom" ? rect.y + rect.h - size : rect.y;
  const bw = vertical ? rect.w : size;
  const bh = vertical ? size : rect.h;
  return `<linearGradient id="${id}" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}">${stops}</linearGradient><rect x="${r22(bx)}" y="${r22(by)}" width="${r22(bw)}" height="${r22(bh)}" fill="url(#${id})"/>`;
}
function bevelMarkup(rects, threeD) {
  if (!threeD) {
    return "";
  }
  const bevel = threeD.bevelTop ?? void 0;
  const contour = threeD.contour && threeD.contour.size > 0 ? threeD.contour : void 0;
  if (!bevel && !contour) {
    return "";
  }
  const materialName = threeD.material ?? "warmMatte";
  const [light, dark] = (Object.hasOwn(MATERIAL, materialName) ? MATERIAL[materialName] : void 0) ?? MATERIAL.warmMatte;
  const lightingName = threeD.lighting ?? "threePt";
  const scale = (Object.hasOwn(LIGHTING, lightingName) ? LIGHTING[lightingName] : void 0) ?? 1;
  const hard = bevel ? HARD.has(bevel.type) : false;
  return rects.filter((rect) => rect.w > 0 && rect.h > 0).map((rect) => {
    let out = "";
    if (bevel && bevel.width > 0) {
      const size = Math.min(ptToPx(bevel.width), rect.w / 2, rect.h / 2);
      const strength = Math.min(
        1,
        (bevel.height > 0 ? 0.6 + Math.min(bevel.height, 12) / 30 : 0.6) * scale
      );
      const id = () => `bv${++serial3}`;
      out += band(id(), rect, "top", size, "#FFFFFF", light * strength, hard) + band(id(), rect, "left", size, "#FFFFFF", light * strength * 0.6, hard) + band(id(), rect, "bottom", size, "#000000", dark * strength, hard) + band(id(), rect, "right", size, "#000000", dark * strength * 0.6, hard);
    }
    if (contour) {
      const width = ptToPx(contour.size);
      out += `<rect x="${r22(rect.x - width / 2)}" y="${r22(rect.y - width / 2)}" width="${r22(rect.w + width)}" height="${r22(rect.h + width)}" fill="none" stroke="${safeColor(contour.color, "#FFFFFF")}" stroke-width="${r22(width)}"/>`;
    }
    return out;
  }).join("");
}

// src/pptx/render/chart-format/chart-format-geometry.ts
function chartTextBox(text, pad = 3) {
  const width = Math.max(4, text.text.length * text.fontSize * 0.58);
  const left = text.textAnchor === "start" ? text.x : text.textAnchor === "end" ? text.x - width : text.x - width / 2;
  const middle = text.dominantBaseline === "middle" || text.dominantBaseline === "central";
  const top = middle ? text.y - text.fontSize / 2 : text.y - text.fontSize;
  return {
    left: left - pad,
    top: top - pad,
    right: left + width + pad,
    bottom: top + text.fontSize + pad
  };
}
function chartPlotBounds(vm) {
  const lines = [...vm.gridlines, ...vm.secondaryGridlines ?? []];
  const xs = lines.flatMap((l) => [l.x1, l.x2]);
  const ys = lines.flatMap((l) => [l.y1, l.y2]);
  for (const prim of vm.primitives) {
    if (prim.kind === "rect" && prim.part) {
      xs.push(prim.x, prim.x + prim.w);
      ys.push(prim.y, prim.y + prim.h);
    } else if (prim.kind === "circle" && prim.part) {
      xs.push(prim.cx - prim.r, prim.cx + prim.r);
      ys.push(prim.cy - prim.r, prim.cy + prim.r);
    }
  }
  if (xs.length === 0) {
    return void 0;
  }
  return {
    left: Math.min(...xs),
    right: Math.max(...xs),
    top: Math.min(...ys),
    bottom: Math.max(...ys)
  };
}
function chartAxisIndex(data, types, nth = 0) {
  let seen = 0;
  const axes = data.axes ?? [];
  for (let i = 0; i < axes.length; i++) {
    if (!axes[i].deleted && types.includes(axes[i].axisType)) {
      if (seen === nth) {
        return i;
      }
      seen++;
    }
  }
  return -1;
}

// src/pptx/render/chart-format/chart-format-render-lines.ts
var r23 = (v) => Math.round(v * 100) / 100;
function needsLineDecoration(line2) {
  return Boolean(
    line2 && (line2.kind === "gradient" || line2.compound && line2.compound !== "sng" || line2.beginArrow && line2.beginArrow !== "none" || line2.endArrow && line2.endArrow !== "none")
  );
}
function arrowHead(type, tip, ux, uy, width, paint) {
  const length = Math.max(6, width * 3);
  const half = Math.max(3, width * 1.5);
  const px = -uy;
  const py = ux;
  const at = (along, across) => `${r23(tip.x + ux * along + px * across)},${r23(tip.y + uy * along + py * across)}`;
  switch (type) {
    case "triangle":
      return `<polygon points="${at(0, 0)} ${at(-length, half)} ${at(-length, -half)}" fill="${paint}"/>`;
    case "stealth":
      return `<polygon points="${at(0, 0)} ${at(-length, half)} ${at(-length * 0.6, 0)} ${at(-length, -half)}" fill="${paint}"/>`;
    case "arrow":
      return `<polyline points="${at(-length, half)} ${at(0, 0)} ${at(-length, -half)}" fill="none" stroke="${paint}" stroke-width="${r23(width)}" stroke-linejoin="miter"/>`;
    case "diamond":
      return `<polygon points="${at(half, 0)} ${at(0, half)} ${at(-half, 0)} ${at(0, -half)}" fill="${paint}"/>`;
    case "oval":
      return `<circle cx="${r23(tip.x)}" cy="${r23(tip.y)}" r="${r23(half)}" fill="${paint}"/>`;
    default:
      return "";
  }
}
function inset(type, width) {
  return type === "triangle" || type === "stealth" ? Math.max(6, width * 3) * 0.7 : 0;
}
function decoratedLineMarkup(from, to, line2, fallbackColor, fallbackWidth) {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  if (length === 0) return "";
  const ux = (to.x - from.x) / length;
  const uy = (to.y - from.y) / length;
  const width = line2.width !== void 0 ? ptToPx(line2.width) : fallbackWidth;
  const box = {
    x: Math.min(from.x, to.x),
    y: Math.min(from.y, to.y),
    w: Math.max(Math.abs(to.x - from.x), 0.01),
    h: Math.max(Math.abs(to.y - from.y), 0.01)
  };
  const stroke = linePaintOf(line2, box) ?? { defs: "", paint: fallbackColor, opacity: 1 };
  const head = inset(line2.beginArrow, width);
  const tail = inset(line2.endArrow, width);
  const a = { x: from.x + ux * head, y: from.y + uy * head };
  const b = { x: to.x - ux * tail, y: to.y - uy * tail };
  const strokes = compoundStrokes(line2.compound).map(([share, offset]) => {
    const ox = -uy * offset * width;
    const oy = ux * offset * width;
    return `<line x1="${r23(a.x + ox)}" y1="${r23(a.y + oy)}" x2="${r23(b.x + ox)}" y2="${r23(b.y + oy)}" stroke="${stroke.paint}" stroke-width="${r23(width * share)}"/>`;
  }).join("");
  const heads = (line2.beginArrow ? arrowHead(line2.beginArrow, from, -ux, -uy, width, stroke.paint) : "") + (line2.endArrow ? arrowHead(line2.endArrow, to, ux, uy, width, stroke.paint) : "");
  return `${stroke.defs}<g opacity="${r23(stroke.opacity)}">${strokes}${heads}</g>`;
}
var isTagged = (prim) => prim.kind === "line" && typeof prim.axisLine === "number";
function untag(prim, hide) {
  if (!isTagged(prim)) return prim;
  const { axisLine: _tag, ...rest } = prim;
  return hide ? { ...rest, opacity: 0 } : rest;
}
function decorateAxisLines(vm, data) {
  const decorated = /* @__PURE__ */ new Map();
  (data?.axes ?? []).forEach((axis, index) => {
    const format = data?.elementFormats?.[`axis:${index}`];
    if (axis.axisId !== void 0 && format && !format.reset && needsLineDecoration(format.line)) {
      decorated.set(axis.axisId, format.line);
    }
  });
  const lists = [vm.gridlines, vm.secondaryGridlines ?? [], vm.primitives];
  if (!lists.some((list) => list.some(isTagged))) {
    return { vm, markup: "" };
  }
  let markup = "";
  for (const list of lists) {
    for (const prim of list) {
      if (!isTagged(prim)) continue;
      const line2 = decorated.get(prim.axisLine);
      if (!line2) continue;
      const axis = data?.axes?.find((candidate) => candidate.axisId === prim.axisLine);
      const vertical = prim.x1 === prim.x2;
      const reversed = axis?.orientation === "maxMin";
      const low = vertical ? { x: prim.x1, y: Math.max(prim.y1, prim.y2) } : { x: Math.min(prim.x1, prim.x2), y: prim.y1 };
      const high = vertical ? { x: prim.x1, y: Math.min(prim.y1, prim.y2) } : { x: Math.max(prim.x1, prim.x2), y: prim.y1 };
      const [from, to] = reversed ? [high, low] : [low, high];
      markup += decoratedLineMarkup(from, to, line2, prim.stroke, prim.strokeWidth);
    }
  }
  const hidden = (prim) => isTagged(prim) && decorated.has(prim.axisLine);
  const next = {
    ...vm,
    gridlines: vm.gridlines.map((line2) => untag(line2, hidden(line2))),
    primitives: vm.primitives.map((prim) => untag(prim, hidden(prim))),
    ...vm.secondaryGridlines ? { secondaryGridlines: vm.secondaryGridlines.map((line2) => untag(line2, hidden(line2))) } : {}
  };
  return { vm: next, markup };
}

// src/pptx/render/chart-format/chart-format-render-series.ts
var HEX = /^#[0-9a-f]{6}$/iu;
function imageRect(images, suffix, body) {
  const id = images.idFor(suffix);
  images.defs.push({
    kind: "pattern",
    id,
    href: svgDataUrl(images.width, images.height, body),
    patternUnits: "userSpaceOnUse",
    x: 0,
    y: 0,
    width: images.width,
    height: images.height
  });
  return { kind: "rect", x: 0, y: 0, w: images.width, h: images.height, fill: `url(#${id})` };
}
function shapeOf(prim) {
  switch (prim.kind) {
    case "rect":
      return {
        kind: "rect",
        x: prim.x,
        y: prim.y,
        w: prim.w,
        h: prim.h,
        ...prim.rx ? { rx: prim.rx } : {}
      };
    case "circle":
      return { kind: "circle", cx: prim.cx, cy: prim.cy, r: prim.r };
    case "path":
      return {
        kind: "path",
        d: prim.d,
        filled: prim.fill !== "none",
        strokeWidth: prim.strokeWidth ?? 1
      };
    case "polyline":
      return {
        kind: "poly",
        points: prim.points,
        closed: false,
        filled: false,
        strokeWidth: prim.strokeWidth
      };
    case "polygon":
      return {
        kind: "poly",
        points: prim.points,
        closed: true,
        filled: prim.fill !== "none",
        strokeWidth: prim.strokeWidth
      };
    default:
      return void 0;
  }
}
var isFilled = (prim) => (prim.kind === "rect" || prim.kind === "circle" || prim.kind === "path" || prim.kind === "polygon") && prim.fill !== "none";
var isStroked = (prim) => prim.kind === "polyline" || prim.kind === "path" && prim.fill === "none";
function patternDef(images, si, pattern) {
  const tile = chunk23WEOWLT_cjs.getPatternTile(pattern.preset, pattern.foreground, pattern.background);
  if (!tile) return void 0;
  const id = images.idFor(`pt${si}`);
  images.defs.push({
    kind: "pattern",
    id,
    href: svgDataUrl(tile.w, tile.h, tile.inner),
    patternUnits: "userSpaceOnUse",
    x: 0,
    y: 0,
    width: tile.w,
    height: tile.h
  });
  return `url(#${id})`;
}
function withBevel(primitives, mine, threeD, images, si) {
  const rects = primitives.filter((prim) => mine(prim) && prim.kind === "rect");
  resetBevelIds();
  const body = bevelMarkup(rects, threeD);
  if (!body) return primitives;
  let last = -1;
  primitives.forEach((prim, i) => {
    if (mine(prim)) last = i;
  });
  return [
    ...primitives.slice(0, last + 1),
    imageRect(images, `b${si}`, body),
    ...primitives.slice(last + 1)
  ];
}
function applySeriesFormats(vm, data, images) {
  let primitives = vm.primitives;
  const legendFills = /* @__PURE__ */ new Map();
  data.series.forEach((series, si) => {
    const format = data.elementFormats?.[`series:${si}`];
    if (!format || format.reset) return;
    const fillOpacity = format.fill?.kind === "solid" ? opacityOf(format.fill.transparency) : 1;
    const lineOpacity = format.line?.kind === "solid" ? opacityOf(format.line.transparency) : 1;
    const mine = (prim) => "part" in prim && prim.part?.seriesIndex === si;
    if (fillOpacity < 1 || lineOpacity < 1) {
      primitives = primitives.map((prim) => {
        if (!mine(prim)) return prim;
        const factor = isFilled(prim) ? fillOpacity : isStroked(prim) ? lineOpacity : 1;
        return factor < 1 ? {
          ...prim,
          opacity: (prim.opacity ?? 1) * factor
        } : prim;
      });
    }
    if (format.fill?.kind === "pattern" && format.fill.pattern) {
      const paint = patternDef(images, si, format.fill.pattern);
      if (paint) {
        primitives = primitives.map(
          (prim) => mine(prim) && isFilled(prim) ? { ...prim, fill: paint } : prim
        );
        if (vm.legend[si]?.label === series.name) legendFills.set(si, paint);
      }
    }
    if (format.threeD) {
      primitives = withBevel(primitives, mine, format.threeD, images, si);
    }
    const effects = format.effects;
    const soft = effects?.softEdge && effects.softEdge > 0 ? effects.softEdge : 0;
    if (!effects || !effects.shadow && !(effects.glow && effects.glow.radius > 0) && !soft)
      return;
    const marks = primitives.filter(mine);
    const shapes = marks.map(shapeOf).filter((s) => Boolean(s));
    if (shapes.length === 0) return;
    resetEffectIds();
    const softMarks = soft ? marks.filter((m) => isFilled(m) && HEX.test(m.fill)) : [];
    const softBody = softMarks.length ? paintedShapes(
      softMarks.map((m) => shapeOf(m)),
      (shape, index) => shapeMarkup(shape, { fill: softMarks[index].fill }),
      soft
    ) : "";
    const body = effectsBehind(shapes, effects) + softBody;
    if (!body) return;
    const first = primitives.findIndex(mine);
    const image = imageRect(images, `s${si}`, body);
    const hidden = new Set(softMarks);
    primitives = [
      ...primitives.slice(0, first),
      image,
      ...primitives.slice(first).map((prim) => hidden.has(prim) ? { ...prim, opacity: 0 } : prim)
    ];
  });
  return { primitives, legendFills };
}

// src/pptx/render/chart-format/chart-format-render-labels.ts
var HEX2 = /^#[0-9a-f]{6}$/iu;
var paints = (fill, ownGradient) => fill?.kind === "solid" || fill?.kind === "pattern" || fill?.kind === "picture" || fill?.kind === "gradient" && ownGradient;
function withOpacity(color, opacity) {
  if (opacity >= 1 || !HEX2.test(color)) {
    return color;
  }
  const n = Number.parseInt(color.slice(1), 16);
  return `rgba(${n >> 16 & 255}, ${n >> 8 & 255}, ${n & 255}, ${Math.round(opacity * 1e3) / 1e3})`;
}
function labelShapeFrom(format, current) {
  const fill = format?.fill;
  const line2 = format?.line;
  if (fill?.kind !== "solid" && line2?.kind !== "solid") {
    return current;
  }
  const next = { ...current };
  if (fill?.kind === "solid" && fill.color) {
    next.fillColor = withOpacity(safeColor(fill.color), opacityOf(fill.transparency));
  } else if (fill?.kind === "none") {
    next.fillColor = "none";
  }
  if (line2?.kind === "solid" && line2.color) {
    next.strokeColor = withOpacity(safeColor(line2.color), opacityOf(line2.transparency));
    if (line2.width !== void 0) next.strokeWidth = line2.width;
  } else if (line2?.kind === "none") {
    next.strokeColor = "none";
  }
  return next;
}
function withElementFormatLabelBoxes(data) {
  const formats = data.elementFormats;
  if (!formats) {
    return data;
  }
  const chartWide = formats.dataLabels;
  const withShape = (opts, format) => {
    const shape = labelShapeFrom(format, opts?.labelShape);
    return shape === opts?.labelShape ? opts : { ...opts, labelShape: shape };
  };
  const style = data.style?.dataLabels ? { ...data.style, dataLabels: withShape(data.style.dataLabels, chartWide) } : data.style;
  let changed = style !== data.style;
  const series = data.series.map((s, i) => {
    const format = formats[`dataLabels:${i}`] ?? chartWide;
    if (!s.dataLabelOptions || !format) return s;
    const opts = withShape(s.dataLabelOptions, format);
    if (opts === s.dataLabelOptions) return s;
    changed = true;
    return { ...s, dataLabelOptions: opts };
  });
  return changed ? { ...data, ...style ? { style } : {}, series } : data;
}
function dataLabelEffectsMarkup(vm, data) {
  const format = data.elementFormats?.dataLabels;
  const effects = format && !format.reset ? format.effects : void 0;
  if (!effects || !effects.shadow && !(effects.glow && effects.glow.radius > 0)) return "";
  const boxed = paints(format?.fill, true) || format?.line?.kind === "solid";
  if (!boxed || vm.dataLabels.length === 0) return "";
  const shapes = vm.dataLabels.map((label) => {
    const box = chartTextBox(label, 2);
    return {
      kind: "rect",
      x: box.left,
      y: box.top,
      w: box.right - box.left,
      h: box.bottom - box.top
    };
  });
  return effectsBehind(shapes, effects);
}
function withLabelTextEffects(data) {
  const format = data.elementFormats?.dataLabels;
  const effects = format && !format.reset ? format.effects : void 0;
  if (!effects || paints(format?.fill, true) || format?.line?.kind === "solid") return data;
  if (!effects.shadow && !(effects.glow && effects.glow.radius > 0)) return data;
  const text = format?.text ?? {};
  return {
    ...data,
    elementFormats: {
      ...data.elementFormats,
      dataLabels: {
        ...format,
        text: {
          ...text,
          effects: {
            ...effects.shadow ? { shadow: effects.shadow } : {},
            ...effects.glow ? { glow: effects.glow } : {},
            ...text.effects
          }
        }
      }
    }
  };
}

// src/pptx/render/chart-format/chart-format-render-text.ts
var r24 = (v) => Math.round(v * 100) / 100;
var esc2 = (value) => value.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/>/gu, "&gt;").replace(/"/gu, "&quot;");
var serial4 = 0;
var uid2 = (prefix) => `${prefix}t${++serial4}`;
function effectiveTextFormat(data, key) {
  const formats = data.elementFormats;
  const own = formats?.[key];
  const base = formats?.chartArea;
  const pick = (record) => record && !record.reset ? record.text : void 0;
  const ownText = pick(own);
  const baseText = key === "chartArea" ? void 0 : pick(base);
  if (!ownText && !baseText) return void 0;
  return {
    ...baseText,
    ...ownText,
    ...baseText?.effects || ownText?.effects ? { effects: { ...baseText?.effects, ...ownText?.effects } } : {}
  };
}
function drawsBody(text) {
  return text.fill?.kind === "gradient" || text.outline?.kind === "solid";
}
function hasEffects(text) {
  return Boolean(text.effects?.shadow || text.effects?.glow && text.effects.glow.radius > 0);
}
function textAttrs(node) {
  return [
    `x="${r24(node.x)}"`,
    `y="${r24(node.y)}"`,
    `font-size="${r24(node.fontSize)}"`,
    node.fontFamily ? `font-family="${esc2(node.fontFamily)}"` : 'font-family="Calibri, Arial, sans-serif"',
    node.fontWeight ? `font-weight="${node.fontWeight}"` : "",
    node.fontStyle ? `font-style="${node.fontStyle}"` : "",
    `text-anchor="${node.textAnchor}"`,
    node.dominantBaseline ? `dominant-baseline="${node.dominantBaseline}"` : "",
    node.transform ? `transform="${esc2(node.transform)}"` : ""
  ].filter(Boolean).join(" ");
}
function textMarkup(runs, text) {
  let out = "";
  const shadow = text.effects?.shadow ?? void 0;
  const glow = text.effects?.glow && text.effects.glow.radius > 0 ? text.effects.glow : void 0;
  for (const { node, fill } of runs) {
    const label = esc2(node.text);
    const attrs = textAttrs(node);
    if (shadow) {
      const id = uid2("s");
      const dist = ptToPx(shadow.distance);
      const rad = shadow.angle * Math.PI / 180;
      out += `<filter id="${id}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="${r24(ptToPx(shadow.blur) / 2)}"/></filter><g filter="url(#${id})" opacity="${r24(opacityOf(shadow.transparency))}" transform="translate(${r24(dist * Math.cos(rad))} ${r24(dist * Math.sin(rad))})"><text ${attrs} fill="${safeColor(shadow.color)}">${label}</text></g>`;
    }
    if (glow) {
      const id = uid2("g");
      const radius = ptToPx(glow.radius);
      const color = safeColor(glow.color, "#FFFFFF");
      out += `<filter id="${id}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="${r24(radius / 3)}"/></filter><g filter="url(#${id})" opacity="${r24(opacityOf(glow.transparency))}"><text ${attrs} fill="${color}" stroke="${color}" stroke-width="${r24(radius)}" stroke-linejoin="round">${label}</text></g>`;
    }
    if (drawsBody(text)) {
      const box = chartTextBox(node, 0);
      const paint = text.fill?.kind === "gradient" && text.fill.gradient ? gradientPaint(text.fill.gradient, {
        x: box.left,
        y: box.top,
        w: box.right - box.left,
        h: box.bottom - box.top
      }) : void 0;
      const bodyFill = text.fill?.kind === "none" ? "none" : paint ? paint.paint : text.fill?.kind === "solid" ? safeColor(text.fill.color, fill) : fill;
      const fillOpacity = text.fill?.kind === "solid" ? ` fill-opacity="${r24(opacityOf(text.fill.transparency))}"` : "";
      const outline = text.outline?.kind === "solid" ? ` stroke="${safeColor(text.outline.color)}" stroke-width="${r24(ptToPx(text.outline.width ?? 0.75))}" stroke-opacity="${r24(opacityOf(text.outline.transparency))}" stroke-linejoin="round"` : "";
      out += `${paint?.defs ?? ""}<text ${attrs} fill="${bodyFill}"${fillOpacity}${outline}>${label}</text>`;
    }
  }
  return out;
}
function restyle(node, text) {
  let next = node;
  if (drawsBody(text)) {
    next = { ...next, opacity: 0 };
  } else if (text.fill?.kind === "none") {
    next = { ...next, opacity: 0 };
  } else if (text.fill?.kind === "solid" && (text.fill.transparency ?? 0) > 0) {
    next = { ...next, opacity: (node.opacity ?? 1) * opacityOf(text.fill.transparency) };
  }
  return next;
}
function rotated(node, text, vertical) {
  const angle = text.direction === "vert" ? 90 : text.direction === "vert270" ? -90 : text.rotation !== void 0 && text.rotation !== null && text.rotation !== 0 ? text.rotation : void 0;
  if (angle === void 0) return node;
  const anchor = vertical ? node.textAnchor : angle < 0 ? "end" : "start";
  return {
    ...node,
    textAnchor: anchor,
    transform: `rotate(${r24(angle)}, ${r24(node.x)}, ${r24(node.y)})`
  };
}
function applyTextFormats(vm, data) {
  if (!data.elementFormats) return { vm, markup: "" };
  serial4 = 0;
  let next = vm;
  let markup = "";
  const axisLists = [
    [chartAxisIndex(data, ["catAx", "dateAx"]), "categoryLabels", data.barDirection === "bar"],
    [chartAxisIndex(data, ["valAx"]), "axisLabels", data.barDirection !== "bar"],
    [chartAxisIndex(data, ["valAx"], 1), "secondaryAxisLabels", true]
  ];
  for (const [index, field, vertical] of axisLists) {
    const texts = next[field];
    const text = index >= 0 ? effectiveTextFormat(data, `axis:${index}`) : void 0;
    if (!text || !texts?.length) continue;
    const placed = texts.map((node) => rotated(node, text, vertical));
    if (drawsBody(text) || hasEffects(text)) {
      markup += textMarkup(
        placed.map((node) => ({ node, fill: node.fill })),
        text
      );
    }
    next = { ...next, [field]: placed.map((node) => restyle(node, text)) };
  }
  const labels = effectiveTextFormat(data, "dataLabels");
  if (labels && next.dataLabels.length > 0) {
    if (drawsBody(labels) || hasEffects(labels)) {
      markup += textMarkup(
        next.dataLabels.map((node) => ({ node, fill: node.fill })),
        labels
      );
    }
    next = { ...next, dataLabels: next.dataLabels.map((node) => restyle(node, labels)) };
  }
  const legend = effectiveTextFormat(data, "legend");
  if (legend && next.legend.length > 0 && data.style?.hasLegend !== false) {
    const items = computeChartLegendLayout(next);
    if (drawsBody(legend) || hasEffects(legend)) {
      markup += textMarkup(
        items.map((item) => ({
          node: {
            kind: "text",
            x: item.x + 13,
            y: item.y + 3,
            text: item.label,
            fontSize: item.fontSize,
            fill: item.fill,
            textAnchor: "start",
            ...item.fontFamily ? { fontFamily: item.fontFamily } : {},
            fontWeight: item.fontWeight === "bold" ? "bold" : "normal"
          },
          fill: item.fill
        })),
        legend
      );
    }
    if (drawsBody(legend) || legend.fill?.kind === "none") {
      next = {
        ...next,
        legend: next.legend.map((entry) => ({
          ...entry,
          textStyle: { ...entry.textStyle, color: "transparent" }
        }))
      };
    }
  }
  const title = effectiveTextFormat(data, "title");
  if (title && next.title) {
    const style = next.titleStyle;
    const run = next.titleRunSpans?.[0];
    const fontSize = run?.fontSize ?? style?.fontSize ?? 12;
    const fontWeight = run?.fontWeight ?? style?.fontWeight ?? 400;
    const fontFamily = run?.fontFamily ?? style?.fontFamily;
    const node = {
      kind: "text",
      x: next.titleX,
      y: next.titleY,
      text: next.titleRunSpans?.length ? next.titleRunSpans.map((span) => span.text).join("") : next.title,
      fontSize,
      fill: run?.fill ?? style?.fill ?? "#000000",
      textAnchor: "middle",
      fontWeight: fontWeight >= 600 ? "bold" : "normal",
      ...fontFamily ? { fontFamily } : {}
    };
    if (drawsBody(title) || hasEffects(title)) {
      markup += textMarkup([{ node, fill: node.fill }], title);
    }
    if (drawsBody(title) || title.fill?.kind === "none") {
      next = {
        ...next,
        ...style ? { titleStyle: { ...style, fill: "transparent" } } : {},
        ...next.titleRunSpans ? {
          titleRunSpans: next.titleRunSpans.map((span) => ({
            ...span,
            fill: "transparent"
          }))
        } : {}
      };
    }
  }
  return { vm: next, markup };
}

// src/pptx/render/chart-format/chart-format-render.ts
var HEX3 = /^#[0-9a-f]{6}$/iu;
var hasBox = (format, ownGradient = true) => Boolean(
  format && !format.reset && (paints(format.fill, ownGradient) || format.line?.kind === "solid" || format.line?.kind === "gradient" || format.effects?.shadow || format.effects?.glow && format.effects.glow.radius > 0 || format.threeD?.bevelTop || format.threeD?.contour)
);
var boxFill = (fill, ownGradient) => fill?.kind === "gradient" && !ownGradient ? void 0 : fill;
function union(boxes, pad) {
  if (boxes.length === 0) return void 0;
  const left = Math.min(...boxes.map((b) => b.left)) - pad;
  const top = Math.min(...boxes.map((b) => b.top)) - pad;
  const right = Math.max(...boxes.map((b) => b.right)) + pad;
  const bottom = Math.max(...boxes.map((b) => b.bottom)) + pad;
  return { x: left, y: top, w: right - left, h: bottom - top };
}
var textBoxes = (texts) => (texts ?? []).filter((t) => !t.transform).map((t) => chartTextBox(t, 2));
function boxLayer(box, format, ownGradient = true) {
  resetBevelIds();
  return boxMarkup(box, boxFill(format.fill, ownGradient), format.line, format.effects) + bevelMarkup([box], format.threeD);
}
function backgroundMarkup(vm, data) {
  const f = data.elementFormats ?? {};
  const layers = [];
  const plot = f.plotArea;
  const plotBox = hasBox(plot, false) || (plot?.effects?.softEdge ?? 0) > 0 ? chartPlotBounds(vm) : void 0;
  if (plot && plotBox) {
    layers.push(
      boxLayer(
        {
          x: plotBox.left,
          y: plotBox.top,
          w: plotBox.right - plotBox.left,
          h: plotBox.bottom - plotBox.top
        },
        plot,
        false
      )
    );
  }
  const axisSources = [
    [chartAxisIndex(data, ["catAx", "dateAx"]), vm.categoryLabels],
    [chartAxisIndex(data, ["valAx"]), vm.axisLabels],
    [chartAxisIndex(data, ["valAx"], 1), vm.secondaryAxisLabels]
  ];
  for (const [index, texts] of axisSources) {
    const format = index >= 0 ? f[`axis:${index}`] : void 0;
    if (format && !format.reset && paints(format.fill, true)) {
      const box = union(textBoxes(texts), 2);
      if (box) layers.push(boxMarkup(box, format.fill, void 0, format.effects));
    }
  }
  const legend = f.legend;
  if (hasBox(legend) && data.style?.hasLegend !== false && vm.legend.length > 0) {
    const items = computeChartLegendLayout(vm).map((item) => ({
      left: item.x,
      top: item.y - 8,
      right: item.x + 14 + item.label.length * item.fontSize * 0.58,
      bottom: item.y + 5
    }));
    const box = union(items, 4);
    if (box) layers.push(boxLayer(box, legend));
  }
  const title = f.title;
  if (hasBox(title) && vm.title) {
    const size = vm.titleStyle?.fontSize ?? 12;
    const box = union(
      [
        chartTextBox(
          {
            x: vm.titleX,
            y: vm.titleY,
            text: vm.title,
            fontSize: size,
            textAnchor: "middle"
          },
          3
        )
      ],
      3
    );
    if (box) layers.push(boxLayer(box, title));
  }
  const area = f.chartArea && !f.chartArea.reset ? f.chartArea : void 0;
  const areaPaints = area?.fill?.kind === "pattern" || area?.fill?.kind === "picture";
  const areaSpecial = area && (area.fill?.kind === "solid" && (area.fill.transparency ?? 0) > 0 || areaPaints || (area.effects?.softEdge ?? 0) > 0 || area.threeD?.bevelTop || area.threeD?.contour);
  if (layers.length === 0 && !areaSpecial) {
    return void 0;
  }
  const frame = {
    x: 0,
    y: 0,
    w: vm.svgWidth,
    h: vm.svgHeight,
    ...vm.areaRadius ? { rx: vm.areaRadius } : {}
  };
  const base = vm.areaFill && HEX3.test(vm.areaFill) ? vm.areaFill : void 0;
  resetBevelIds();
  const areaLayer = base || areaPaints ? boxMarkup(
    frame,
    areaPaints ? area.fill : area?.fill?.kind === "solid" ? { ...area.fill, color: base } : void 0,
    void 0,
    area?.effects?.softEdge ? { softEdge: area.effects.softEdge } : void 0,
    base
  ) + bevelMarkup([frame], area?.threeD) : "";
  return areaLayer + layers.join("");
}
function applyChartElementFormats(vm, data, elementId) {
  const lines = decorateAxisLines(vm, data);
  if (!data.elementFormats) {
    return lines.vm;
  }
  const images = {
    defs: [],
    idFor: (suffix) => chunk23WEOWLT_cjs.svgIdToken(`${elementId}-fmt-${suffix}`),
    width: vm.svgWidth,
    height: vm.svgHeight
  };
  const series = applySeriesFormats(lines.vm, data, images);
  let next = series.primitives === lines.vm.primitives ? lines.vm : { ...lines.vm, primitives: series.primitives };
  if (series.legendFills.size > 0) {
    next = {
      ...next,
      legend: next.legend.map((entry, i) => {
        const fill = series.legendFills.get(i);
        return fill ? { ...entry, color: fill } : entry;
      })
    };
  }
  resetEffectIds();
  if (lines.markup) {
    next = { ...next, primitives: [imageRect(images, "ax", lines.markup), ...next.primitives] };
  }
  resetEffectIds();
  const text = applyTextFormats(next, withLabelTextEffects(data));
  next = text.vm;
  resetEffectIds();
  const overlay = dataLabelEffectsMarkup(next, data) + text.markup;
  if (overlay) {
    next = { ...next, primitives: [...next.primitives, imageRect(images, "tx", overlay)] };
  }
  resetEffectIds();
  const background = backgroundMarkup(next, data);
  if (background) {
    const gradientArea = Boolean(next.areaFill && !HEX3.test(next.areaFill));
    const rect = imageRect(images, "bg", background);
    next = gradientArea ? { ...next, primitives: [rect, ...next.primitives] } : { ...next, areaFill: rect.fill };
  }
  return images.defs.length > 0 ? { ...next, defs: [...next.defs ?? [], ...images.defs] } : next;
}

// src/pptx/render/chart-3d-surfaces.ts
function primitivesBounds(prims) {
  let minX = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  let found = false;
  const consider = (x, y) => {
    minX = Math.min(minX, x);
    maxX = Math.max(maxX, x);
    minY = Math.min(minY, y);
    maxY = Math.max(maxY, y);
    found = true;
  };
  for (const prim of prims) {
    if (prim.kind === "rect") {
      consider(prim.x, prim.y);
      consider(prim.x + prim.w, prim.y + prim.h);
    } else if (prim.kind === "polygon" || prim.kind === "polyline") {
      for (const pair of prim.points.trim().split(/\s+/u)) {
        const [x, y] = pair.split(",").map(Number);
        if (Number.isFinite(x) && Number.isFinite(y)) {
          consider(x, y);
        }
      }
    }
  }
  return found ? { minX, maxX, minY, maxY } : void 0;
}
function panel(points, surface) {
  const fillColor = surface?.spPr?.fillColor;
  if (!fillColor) {
    return void 0;
  }
  return {
    kind: "polygon",
    points: points.map(([x, y]) => `${x.toFixed(2)},${y.toFixed(2)}`).join(" "),
    fill: fillColor,
    stroke: surface.spPr?.strokeColor ?? "none",
    strokeWidth: surface.spPr?.strokeWidth ?? 0
  };
}
function build3DSurfacePanels(prims, surfaces, depth) {
  const bounds = primitivesBounds(prims);
  if (!bounds) {
    return [];
  }
  const { minX, maxX, minY, maxY } = bounds;
  const { dx, dy } = depth;
  const backWall = panel(
    [
      [minX + dx, minY + dy],
      [maxX + dx, minY + dy],
      [maxX + dx, maxY + dy],
      [minX + dx, maxY + dy]
    ],
    surfaces.backWall
  );
  const floor = panel(
    [
      [minX, maxY],
      [maxX, maxY],
      [maxX + dx, maxY + dy],
      [minX + dx, maxY + dy]
    ],
    surfaces.floor
  );
  const sideWall = panel(
    [
      [maxX, minY],
      [maxX + dx, minY + dy],
      [maxX + dx, maxY + dy],
      [maxX, maxY]
    ],
    surfaces.sideWall
  );
  return [backWall, floor, sideWall].filter((p) => p !== void 0);
}

// src/pptx/render/render-cache.ts
var epoch = 0;
function getPptxRenderCacheEpoch() {
  return epoch;
}
function invalidatePptxRenderCacheEpoch() {
  epoch++;
}

// src/pptx/render/chart-bar3d-face-picture-sample.ts
var CACHE_MAX = 128;
var cacheEpoch = 0;
var cacheBytes = 0;
var reservedBytes = 0;
var COLOR_BYTES = 7 * 2;
var sampleCache = /* @__PURE__ */ new Map();
var inFlight = /* @__PURE__ */ new Map();
var listeners = /* @__PURE__ */ new Set();
var sampleVersion = 0;
function rememberSample(imageUrl, color) {
  if (sampleCache.has(imageUrl) || sampleCache.size + inFlight.size >= CACHE_MAX) return;
  const keyBytes = imageUrl.length * 2;
  const remaining = chunk23WEOWLT_cjs.RENDER_CACHE_MAX_BYTES - cacheBytes - reservedBytes;
  if (keyBytes > remaining) return;
  const retained = keyBytes + (color?.length ?? 0) * 2 <= remaining ? color : void 0;
  sampleCache.set(imageUrl, retained);
  cacheBytes += keyBytes + (retained?.length ?? 0) * 2;
}
function getCachedBarFacePicturePixelColor(imageUrl) {
  return sampleCache.get(imageUrl);
}
function subscribeBarFacePicturePixelSamples(listener) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}
function notifyBarFacePicturePixelListeners() {
  sampleVersion += 1;
  for (const listener of listeners) {
    listener();
  }
}
function getBarFacePicturePixelSampleVersion() {
  return sampleVersion;
}
function hexChannel(value) {
  return Math.max(0, Math.min(255, Math.round(value))).toString(16).padStart(2, "0");
}
function decodeFirstPixelColor(imageUrl) {
  if (typeof Image === "undefined" || typeof document === "undefined") {
    return Promise.resolve(void 0);
  }
  return new Promise((resolve2) => {
    const img = new Image();
    img.crossOrigin = "anonymous";
    img.onload = () => {
      try {
        const canvas = document.createElement("canvas");
        canvas.width = 1;
        canvas.height = 1;
        const ctx = canvas.getContext("2d");
        if (!ctx) {
          resolve2(void 0);
          return;
        }
        ctx.drawImage(img, 0, 0, 1, 1, 0, 0, 1, 1);
        const [r, g, b, a] = ctx.getImageData(0, 0, 1, 1).data;
        resolve2(a === 0 ? void 0 : `#${hexChannel(r)}${hexChannel(g)}${hexChannel(b)}`);
      } catch {
        resolve2(void 0);
      }
    };
    img.onerror = () => resolve2(void 0);
    img.src = imageUrl;
  });
}
function ensureBarFacePicturePixelSampled(imageUrl, sampler = decodeFirstPixelColor) {
  if (sampleCache.has(imageUrl) || inFlight.has(imageUrl)) return;
  const reservation = imageUrl.length * 2 + COLOR_BYTES;
  if (sampleCache.size + inFlight.size >= CACHE_MAX || cacheBytes + reservedBytes + reservation > chunk23WEOWLT_cjs.RENDER_CACHE_MAX_BYTES)
    return;
  const epoch2 = cacheEpoch;
  reservedBytes += reservation;
  const pending = Promise.resolve().then(() => sampler(imageUrl)).catch(() => void 0).then((color) => {
    if (epoch2 !== cacheEpoch || inFlight.get(imageUrl) !== pending) return;
    inFlight.delete(imageUrl);
    reservedBytes -= reservation;
    rememberSample(imageUrl, color);
    notifyBarFacePicturePixelListeners();
  });
  inFlight.set(imageUrl, pending);
}
function trySampleFirstPixelColorSync(imageUrl) {
  const parsed = pptx.parseDataUrlToBytes(imageUrl);
  if (!parsed) {
    return void 0;
  }
  try {
    return pptx.sampleFirstPixelColorFromBytes(parsed.bytes);
  } catch {
    return void 0;
  }
}
function resolveBarFacePicturePixelColor(imageUrl) {
  const cached = getCachedBarFacePicturePixelColor(imageUrl);
  if (cached !== void 0) {
    return cached;
  }
  if (sampleCache.has(imageUrl) || inFlight.has(imageUrl)) {
    return void 0;
  }
  const sync = trySampleFirstPixelColorSync(imageUrl);
  if (sync !== void 0) {
    rememberSample(imageUrl, sync);
    return sync;
  }
  ensureBarFacePicturePixelSampled(imageUrl);
  return void 0;
}
function clearBarFacePicturePixelCache() {
  cacheEpoch++;
  sampleCache.clear();
  inFlight.clear();
  cacheBytes = 0;
  reservedBytes = 0;
}
function resetBarFacePicturePixelCacheForTests() {
  clearBarFacePicturePixelCache();
  listeners.clear();
  sampleVersion = 0;
}

// src/pptx/render/chart-datapoint-picture-resolve.ts
var DEFAULT_PICTURE_FORMAT = "stretch";
function resolveActiveDataPointPicture(series, pointIndex) {
  const point = findDataPoint(series, pointIndex);
  const pointPicture = point?.picture?.imageUrl ? point.picture : point?.impliedPicture?.imageUrl ? point.impliedPicture : void 0;
  if (pointPicture) {
    return pointPicture;
  }
  if (series.picture?.imageUrl) {
    return series.picture;
  }
  return series.impliedPicture?.imageUrl ? series.impliedPicture : void 0;
}
function resolveBarFaceTargets(picture) {
  if (!picture) {
    return { front: false, side: false, end: false };
  }
  const { applyToFront, applyToSides, applyToEnd } = picture;
  if (applyToFront === void 0 && applyToSides === void 0 && applyToEnd === void 0) {
    return { front: true, side: true, end: true };
  }
  return { front: applyToFront ?? false, side: applyToSides ?? false, end: applyToEnd ?? false };
}
function resolveDataPointPictureFill(series, pointIndex, seriesIndex, face) {
  const picture = resolveActiveDataPointPicture(series, pointIndex);
  if (!picture?.imageUrl) {
    return void 0;
  }
  if (face) {
    const targets = resolveBarFaceTargets(picture);
    const targeted = face === "front" ? targets.front : face === "side" ? targets.side : targets.end;
    if (!targeted) {
      return void 0;
    }
  }
  const format = picture.pictureFormat ?? DEFAULT_PICTURE_FORMAT;
  return {
    patternId: `chart-dpt-pic-${seriesIndex}-${pointIndex}${face && face !== "front" ? `-${face}` : ""}`,
    imageUrl: picture.imageUrl,
    format,
    ...format !== "stretch" && picture.pictureStackUnit !== void 0 ? { tileHeightPx: chartFontPx(picture.pictureStackUnit) } : {},
    ...picture.opacity !== void 0 ? { opacity: picture.opacity } : {}
  };
}

// src/pptx/render/chart-picture-pattern-def.ts
function polygonBoundingBox(points) {
  const coords = points.trim().split(/\s+/u).map((pair) => pair.split(",").map(Number));
  const xs = coords.map(([x]) => x);
  const ys = coords.map(([, y]) => y);
  const minX = Math.min(...xs);
  const minY = Math.min(...ys);
  const maxX = Math.max(...xs);
  const maxY = Math.max(...ys);
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY };
}
function buildPictureFillPatternDef(id, href, format, box, tileHeightPx) {
  const stretch = format === "stretch";
  return {
    kind: "pattern",
    id,
    href,
    patternUnits: "userSpaceOnUse",
    x: box.x,
    y: box.y,
    width: box.w,
    height: stretch ? box.h : tileHeightPx ?? box.h,
    preserveAspectRatio: stretch ? "none" : "xMidYMid slice"
  };
}

// src/pptx/render/chart-bar3d-face-picture.ts
function resolveUntargetedBarFaceFill(face, baseColor) {
  return face === "end" ? chart.tint(baseColor, 0.22) : chart.shade(baseColor, 0.25);
}
function resolveExtrusionFaceFill(facePoints, face, resolvedColor, rect, picture, defs) {
  const fallback = resolveUntargetedBarFaceFill(face, resolvedColor);
  if (!picture || !rect.part || rect.part.pointIndex === void 0) {
    return fallback;
  }
  const series = picture.series[rect.part.seriesIndex];
  if (!series) {
    return fallback;
  }
  const resolved = resolveDataPointPictureFill(
    series,
    rect.part.pointIndex,
    rect.part.seriesIndex,
    face
  );
  if (resolved) {
    const patternId = chunk23WEOWLT_cjs.svgIdToken(`${picture.elementId}-${resolved.patternId}`);
    defs.push(
      buildPictureFillPatternDef(
        patternId,
        resolved.imageUrl,
        resolved.format,
        polygonBoundingBox(facePoints),
        resolved.tileHeightPx
      )
    );
    return `url(#${patternId})`;
  }
  const activePicture = resolveActiveDataPointPicture(series, rect.part.pointIndex);
  if (!activePicture?.imageUrl) {
    return fallback;
  }
  const sampled = resolveBarFacePicturePixelColor(activePicture.imageUrl);
  if (sampled !== void 0) {
    return resolveUntargetedBarFaceFill(face, sampled);
  }
  return fallback;
}

// src/pptx/render/chart-bar3d-series-depth.ts
function seriesDepthFactor(seriesIndex, seriesCount) {
  if (seriesCount <= 1) {
    return 1;
  }
  return (seriesIndex + 1) / seriesCount;
}
function scaleDepthVector(depth, factor) {
  return { dx: depth.dx * factor, dy: depth.dy * factor, magnitude: depth.magnitude * factor };
}
function computeSeriesDepth(depth, seriesIndex, seriesCount) {
  return scaleDepthVector(depth, seriesDepthFactor(seriesIndex, seriesCount));
}
function sortSeriesBackToFront(seriesIndexes, seriesCount) {
  return [...seriesIndexes].sort(
    (a, b) => seriesDepthFactor(b, seriesCount) - seriesDepthFactor(a, seriesCount)
  );
}

// src/pptx/render/chart-3d-depth.ts
var DEFAULT_ROT_X = 15;
var DEFAULT_ROT_Y = 20;
var MIN_DEPTH_PX = 5;
var MAX_DEPTH_PX = 22;
function computeDepthVector(view3D) {
  const rotX = view3D?.rotX ?? DEFAULT_ROT_X;
  const rotY = view3D?.rotY ?? DEFAULT_ROT_Y;
  const depthScale = Math.min(Math.max((view3D?.depthPercent ?? 100) / 100, 0.4), 2);
  const magnitude = Math.min(Math.max(13 * depthScale, MIN_DEPTH_PX), MAX_DEPTH_PX);
  const rx = rotX * Math.PI / 180;
  const ry = rotY * Math.PI / 180;
  return {
    dx: Math.sin(ry) * magnitude,
    dy: -Math.sin(rx) * magnitude,
    magnitude
  };
}
function barExtrusion(rect, depth, picture) {
  const { x, y, w, h, fill } = rect;
  const { dx, dy } = depth;
  const defs = [];
  const topPoints = `${x},${y} ${x + w},${y} ${x + w + dx},${y + dy} ${x + dx},${y + dy}`;
  const topFace = {
    kind: "polygon",
    points: topPoints,
    fill: resolveExtrusionFaceFill(topPoints, "end", fill, rect, picture, defs),
    stroke: "none",
    strokeWidth: 0
  };
  const sidePoints = `${x + w},${y} ${x + w},${y + h} ${x + w + dx},${y + h + dy} ${x + w + dx},${y + dy}`;
  const sideFace = {
    kind: "polygon",
    points: sidePoints,
    fill: resolveExtrusionFaceFill(sidePoints, "side", fill, rect, picture, defs),
    stroke: "none",
    strokeWidth: 0
  };
  return { polygons: [topFace, sideFace], defs };
}
function ribbonExtrusion(prims, depth) {
  const out = [];
  for (const prim of prims) {
    if (prim.kind === "polyline") {
      const pl = prim;
      out.push({
        ...pl,
        points: shiftPoints(pl.points, depth.dx, depth.dy),
        stroke: chart.shade(pl.stroke, 0.3),
        fill: "none",
        part: void 0
      });
    } else if (prim.kind === "polygon") {
      const pg = prim;
      out.push({
        ...pg,
        points: shiftPoints(pg.points, depth.dx, depth.dy),
        fill: chart.shade(pg.fill === "none" ? "#888888" : pg.fill, 0.3),
        part: void 0
      });
    }
  }
  return out;
}
function shiftPoints(points, dx, dy) {
  return points.trim().split(/\s+/u).map((pair) => {
    const [px, py] = pair.split(",").map(Number);
    return `${px + dx},${py + dy}`;
  }).join(" ");
}
function applyChart3DDepth(vm, chartType, view3D, surfaces, grouping, picture) {
  const depth = computeDepthVector(view3D);
  let extrusion = [];
  const extrusionDefs = [];
  if (chartType === "bar3D") {
    const bars = vm.primitives.filter(
      (p) => p.kind === "rect" && p.part?.role === "dataPoint"
    );
    const extrudeBar = (rect, barDepth) => {
      const { polygons, defs } = barExtrusion(rect, barDepth, picture);
      extrusionDefs.push(...defs);
      return polygons;
    };
    if (grouping === "stacked" || grouping === "percentStacked") {
      extrusion = bars.flatMap((r) => extrudeBar(r, depth));
    } else {
      const seriesIndexes = [...new Set(bars.map((r) => r.part?.seriesIndex ?? 0))];
      const seriesCount = seriesIndexes.length;
      extrusion = sortSeriesBackToFront(seriesIndexes, seriesCount).flatMap((seriesIndex) => {
        const seriesDepth = computeSeriesDepth(depth, seriesIndex, seriesCount);
        return bars.filter((r) => (r.part?.seriesIndex ?? 0) === seriesIndex).flatMap((r) => extrudeBar(r, seriesDepth));
      });
    }
  } else if (chartType === "line3D" || chartType === "area3D") {
    extrusion = ribbonExtrusion(vm.primitives, depth);
  } else {
    return vm;
  }
  const panels = surfaces ? build3DSurfacePanels(vm.primitives, surfaces, depth) : [];
  if (extrusion.length === 0 && panels.length === 0) {
    return vm;
  }
  return {
    ...vm,
    primitives: [...panels, ...extrusion, ...vm.primitives],
    ...extrusionDefs.length > 0 ? { defs: [...vm.defs ?? [], ...extrusionDefs] } : {}
  };
}

// src/pptx/render/chart-area-fill.ts
var DEFAULT_CHART_AREA_FILL = "#0f172a11";
function resolve(fill, fallback) {
  if (fill === "none") {
    return void 0;
  }
  return fill ?? fallback;
}
function chartAreaFill(chartData) {
  return resolve(chartData?.style?.chartAreaFill, void 0);
}
function plotAreaFill(chartData) {
  return resolve(chartData?.style?.plotAreaFill, void 0);
}
var ROUNDED_CORNERS_RADIUS_PX = 8;
function chartAreaCornerRadius(chartData) {
  return chartData?.roundedCorners === true ? ROUNDED_CORNERS_RADIUS_PX : void 0;
}
var autoTitleInput = (chartData) => ({
  chartType: chartData.chartType,
  seriesNames: chartData.series.map((series) => series.name ?? ""),
  title: chartData.title,
  hasTitle: chartData.style?.hasTitle,
  autoTitleDeleted: chartData.chartChrome?.autoTitleDeleted
});
function withAutoTitle(chartData) {
  return chart.impliesAutoTitle(autoTitleInput(chartData)) ? { ...chartData, style: { ...chartData.style, hasTitle: true } } : chartData;
}
function resolveChartTitleText(chartData) {
  return chart.resolveAutoTitleText(autoTitleInput(chartData));
}

// src/pptx/render/chart-axis.ts
var DISPLAY_UNIT_DIVISORS = {
  hundreds: 100,
  thousands: 1e3,
  tenThousands: 1e4,
  hundredThousands: 1e5,
  millions: 1e6,
  tenMillions: 1e7,
  hundredMillions: 1e8,
  billions: 1e9,
  trillions: 1e12
};
var DISPLAY_UNIT_LABELS = {
  hundreds: "Hundreds",
  thousands: "Thousands",
  tenThousands: "Ten Thousands",
  hundredThousands: "Hundred Thousands",
  millions: "Millions",
  tenMillions: "Ten Millions",
  hundredMillions: "Hundred Millions",
  billions: "Billions",
  trillions: "Trillions"
};
function getDisplayUnitDivisor(unit, customValue) {
  if (!unit) {
    return 1;
  }
  if (unit === "custom" && customValue) {
    return customValue;
  }
  return DISPLAY_UNIT_DIVISORS[unit] ?? 1;
}
function getDisplayUnitLabel(unit, customLabel) {
  if (typeof customLabel === "string") {
    return customLabel;
  }
  if (customLabel === null) {
    return "";
  }
  if (customLabel?.text) {
    return customLabel.text;
  }
  if (!unit || unit === "custom") {
    return "";
  }
  return DISPLAY_UNIT_LABELS[unit] ?? "";
}
function formatAxisValueWithUnits(value, axis) {
  if (!axis?.displayUnits) {
    return String(value);
  }
  const divisor = getDisplayUnitDivisor(axis.displayUnits, axis.displayUnitsValue);
  return String(Number((value / divisor).toPrecision(10)));
}
function unitsCaptionOffset(tickLabels) {
  const widest = tickLabels.reduce(
    (w, label) => Math.max(w, label.text.length * (label.fontSize ?? 9) * 0.55),
    0
  );
  return Math.max(24, widest + 14);
}
function hasSecondaryValueAxis(axes) {
  if (!axes) {
    return false;
  }
  return axes.some((a) => a.axisType === "valAx" && a.axPos === "r");
}
function categoryAxes(axes) {
  return axes?.filter((a) => a.axisType === "catAx" || a.axisType === "dateAx") ?? [];
}
function hasSecondaryCategoryAxis(axes) {
  const cats = categoryAxes(axes);
  return cats.length > 1 && cats.some((a) => a.axPos === "t");
}
function isPrimaryCategoryAxisAtTop(axes) {
  const cats = categoryAxes(axes);
  if (cats.length === 0) {
    return false;
  }
  const primary = cats.find((a) => a.axPos !== "t") ?? cats[0];
  return primary.axPos === "t";
}
function isPrimaryCategoryAxisReversed(axes) {
  const cats = categoryAxes(axes);
  const primary = cats.find((a) => a.axPos !== "t") ?? cats[0];
  return primary?.orientation === "maxMin";
}
function primaryValueLabelsAtCategoryHighEnd(axes) {
  const value = axes?.find((a) => a.axisType === "valAx" && a.axPos !== "r") ?? axes?.find((a) => a.axisType === "valAx");
  return !!value && value.tickLblPos !== "none" && !value.deleted && chart.valueTickLabelsAtCategoryHighEnd(value.tickLblPos, isPrimaryCategoryAxisReversed(axes));
}
function getSecondaryValueAxis(axes) {
  if (!axes) {
    return void 0;
  }
  return axes.find((a) => a.axisType === "valAx" && a.axPos === "r");
}
function getSecondaryCategoryAxis(axes) {
  if (!axes) {
    return void 0;
  }
  return axes.find((a) => (a.axisType === "catAx" || a.axisType === "dateAx") && a.axPos === "t");
}
function computeLayoutOptions(axes, dataTable, seriesCount) {
  return {
    hasSecondaryValueAxis: hasSecondaryValueAxis(axes),
    hasSecondaryCategoryAxis: hasSecondaryCategoryAxis(axes),
    categoryAxisAtTop: isPrimaryCategoryAxisAtTop(axes),
    hasDataTable: Boolean(dataTable),
    dataTableRowCount: dataTable ? seriesCount : void 0
  };
}
function getSecondaryValueAxisId(axes) {
  const ax = getSecondaryValueAxis(axes);
  return ax?.axisId;
}
function getPrimaryValueAxisId(axes) {
  if (!axes) {
    return void 0;
  }
  const primary = axes.find((a) => a.axisType === "valAx" && a.axPos === "l");
  return primary?.axisId ?? axes.find((a) => a.axisType === "valAx")?.axisId;
}
function isSeriesOnSecondaryAxis(series, axes) {
  if (!axes) {
    return false;
  }
  const secAxisId = getSecondaryValueAxisId(axes);
  if (secAxisId === void 0) {
    return false;
  }
  if (series.axisId !== void 0) {
    return series.axisId === secAxisId;
  }
  return false;
}
function splitSeriesByAxis(series, axes) {
  const primary = [];
  const secondary = [];
  for (let i = 0; i < series.length; i++) {
    if (isSeriesOnSecondaryAxis(series[i], axes)) {
      secondary.push({ series: series[i], index: i });
    } else {
      primary.push({ series: series[i], index: i });
    }
  }
  return { primary, secondary };
}
function computeDataTableHeight(dataTable, seriesCount) {
  if (!dataTable) {
    return 0;
  }
  const rowCount = Math.max(seriesCount, 1);
  return 14 + rowCount * 14;
}
function manualLayoutOf(chartData, region) {
  const layout = chartData?.layouts?.[region];
  return chart.hasManualLayoutFields(layout) ? layout : void 0;
}
var CHART_TITLE_FONT_PX = 12;
var TITLE_GLYPH_ADVANCE = 0.6;
var LEGEND_ITEM_WIDTH2 = 80;
var LEGEND_ITEM_HEIGHT2 = 14;
function manualTitleAnchor(layout, frame, title, auto) {
  const textWidth = Math.max(title.length * CHART_TITLE_FONT_PX * TITLE_GLYPH_ADVANCE, 1);
  const autoRect = {
    x: auto.x - textWidth / 2,
    y: auto.y - CHART_TITLE_FONT_PX,
    width: textWidth,
    height: CHART_TITLE_FONT_PX * 1.4
  };
  const rect = chart.resolveManualLayoutRect(layout, frame, autoRect);
  if (!rect) {
    return void 0;
  }
  return { x: rect.x + rect.width / 2, y: rect.y + CHART_TITLE_FONT_PX };
}
function manualLegendAnchor(layout, frame, entryCount, vertical, auto) {
  const count = Math.max(entryCount, 1);
  const autoRect = vertical ? { x: auto.x, y: auto.y, width: LEGEND_ITEM_WIDTH2, height: count * LEGEND_ITEM_HEIGHT2 } : {
    x: auto.x - count * LEGEND_ITEM_WIDTH2 / 2,
    y: auto.y - LEGEND_ITEM_HEIGHT2 / 2,
    width: count * LEGEND_ITEM_WIDTH2,
    height: LEGEND_ITEM_HEIGHT2
  };
  const rect = chart.resolveManualLayoutRect(layout, frame, autoRect);
  if (!rect) {
    return void 0;
  }
  return vertical ? { x: rect.x, y: rect.y } : { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
}
function chartFrameToViewOffset(frame, view) {
  return { x: (frame.width - view.svgWidth) / 2, y: (frame.height - view.svgHeight) / 2 };
}

// src/pptx/render/chart-data-label-anchor.ts
function findPointLabel(series, pointIndex) {
  return series.dataLabels?.find((label) => label.idx === pointIndex);
}
function resolveLabelPosition(chartData, series, pointIndex) {
  return findPointLabel(series, pointIndex)?.position ?? series.dataLabelOptions?.position ?? chartData.style?.dataLabels?.position;
}
function resolveBarLabelAnchor(position, rect, value, orientation) {
  const positive = value >= 0;
  if (orientation === "vertical") {
    const midX = rect.x + rect.width / 2;
    switch (position) {
      case "ctr":
        return {
          x: midX,
          y: rect.y + rect.height / 2,
          textAnchor: "middle",
          dominantBaseline: "central"
        };
      case "inBase":
        return {
          x: midX,
          y: positive ? rect.y + rect.height - 4 : rect.y + 10,
          textAnchor: "middle"
        };
      case "inEnd":
        return {
          x: midX,
          y: positive ? rect.y + 10 : rect.y + rect.height - 4,
          textAnchor: "middle"
        };
      default:
        return {
          x: midX,
          y: positive ? rect.y - 4 : rect.y + rect.height + 10,
          textAnchor: "middle"
        };
    }
  }
  const midY = rect.y + rect.height / 2;
  switch (position) {
    case "ctr":
      return {
        x: rect.x + rect.width / 2,
        y: midY,
        textAnchor: "middle",
        dominantBaseline: "central"
      };
    case "inBase":
      return {
        x: positive ? rect.x + 4 : rect.x + rect.width - 4,
        y: midY,
        textAnchor: positive ? "start" : "end",
        dominantBaseline: "central"
      };
    case "inEnd":
      return {
        x: positive ? rect.x + rect.width - 4 : rect.x + 4,
        y: midY,
        textAnchor: positive ? "end" : "start",
        dominantBaseline: "central"
      };
    default:
      return {
        x: positive ? rect.x + rect.width + 4 : rect.x - 4,
        y: midY,
        textAnchor: positive ? "start" : "end",
        dominantBaseline: "central"
      };
  }
}
function resolveMarkerLabelAnchor(position, point, offset = 7) {
  switch (position) {
    case "ctr":
      return { x: point.x, y: point.y, textAnchor: "middle", dominantBaseline: "central" };
    case "b":
      return { x: point.x, y: point.y + offset + 4, textAnchor: "middle" };
    case "l":
      return {
        x: point.x - offset - 3,
        y: point.y,
        textAnchor: "end",
        dominantBaseline: "central"
      };
    case "r":
      return {
        x: point.x + offset + 3,
        y: point.y,
        textAnchor: "start",
        dominantBaseline: "central"
      };
    default:
      return { x: point.x, y: point.y - offset, textAnchor: "middle" };
  }
}
function resolveBarLabelPlacement(chartData, series, pointIndex, rect, value, orientation, frame, defaultPosition) {
  const point = findPointLabel(series, pointIndex), position = point?.position ?? series.dataLabelOptions?.position ?? chartData.style?.dataLabels?.position ?? defaultPosition, anchor = resolveBarLabelAnchor(position, rect, value, orientation), shifted = chart.applyLabelManualLayout(point?.layout, frame, anchor);
  return { ...anchor, x: shifted.x, y: shifted.y };
}
function resolveMarkerLabelPlacement(chartData, series, pointIndex, point, frame, offset = 7, defaultPosition) {
  const override = findPointLabel(series, pointIndex), position = override?.position ?? series.dataLabelOptions?.position ?? chartData.style?.dataLabels?.position ?? defaultPosition, anchor = resolveMarkerLabelAnchor(position, point, offset), shifted = chart.applyLabelManualLayout(override?.layout, frame, anchor);
  return { ...anchor, x: shifted.x, y: shifted.y };
}

// src/pptx/render/chart-label-measure.ts
var PX_PER_PT = 4 / 3;
var DATA_LABEL_PAD_X = 3 * PX_PER_PT;
var DATA_LABEL_PAD_Y = 1.5 * PX_PER_PT;
var DATA_LABEL_LINE_HEIGHT = 1.2207;
var ASCENT = 0.952;
var injected;
var canvasContext;
function setChartTextMeasurer(measurer) {
  injected = measurer;
}
function canvasFontFamily(fontFamily) {
  if (!fontFamily) {
    return "sans-serif";
  }
  return fontFamily.includes('"') ? `${fontFamily}, sans-serif` : `"${fontFamily}", sans-serif`;
}
function canvasMeasure(text, font) {
  if (canvasContext === void 0) {
    try {
      canvasContext = typeof document === "undefined" ? null : document.createElement("canvas").getContext("2d");
    } catch {
      canvasContext = null;
    }
  }
  if (!canvasContext) {
    return void 0;
  }
  const style = font.fontStyle === "italic" ? "italic " : "";
  const weight = font.fontWeight === "bold" ? "bold " : "";
  canvasContext.font = `${style}${weight}${font.fontSize}px ${canvasFontFamily(font.fontFamily)}`;
  const width = canvasContext.measureText(text).width;
  return Number.isFinite(width) && width > 0 ? width : void 0;
}
function estimateChartTextWidth(text, fontSize) {
  return text.length * fontSize * 0.52;
}
function measureChartTextWidth(text, font) {
  if (!text) {
    return 0;
  }
  const measured = injected ? injected(text, font) : canvasMeasure(text, font);
  return measured ?? estimateChartTextWidth(text, font.fontSize);
}
function dataLabelBoxSize(label) {
  const lines = label.text.split("\n");
  const font = {
    fontSize: label.fontSize,
    ...label.fontFamily ? { fontFamily: label.fontFamily } : {},
    ...label.fontWeight ? { fontWeight: label.fontWeight } : {},
    ...label.fontStyle ? { fontStyle: label.fontStyle } : {}
  };
  const textWidth = Math.max(...lines.map((line2) => measureChartTextWidth(line2, font)));
  return {
    w: textWidth + DATA_LABEL_PAD_X * 2,
    h: lines.length * label.fontSize * DATA_LABEL_LINE_HEIGHT + DATA_LABEL_PAD_Y * 2
  };
}
function dataLabelBox(label) {
  const { w, h } = dataLabelBoxSize(label);
  const x = label.textAnchor === "middle" ? label.x - w / 2 : label.textAnchor === "end" ? label.x - w + DATA_LABEL_PAD_X : label.x - DATA_LABEL_PAD_X;
  const centred = label.dominantBaseline === "central" || label.dominantBaseline === "middle";
  const y = centred ? label.y - h / 2 : label.y - label.fontSize * ASCENT - DATA_LABEL_PAD_Y;
  return { x, y, w, h };
}

// src/pptx/render/chart-data-label-callout.ts
var r25 = (v) => Math.round(v * 100) / 100;
function calloutPoints(box, target) {
  const { x, y, w, h } = box;
  const corners = [
    [x, y],
    [x + w, y],
    [x + w, y + h],
    [x, y + h]
  ];
  if (!target) {
    return corners.map(([px, py]) => `${r25(px)},${r25(py)}`).join(" ");
  }
  const below = target.y > y + h;
  const above = target.y < y;
  const base = Math.max(6, Math.min(w, h) * 0.5);
  const cx = Math.min(Math.max(target.x, x + base), x + w - base);
  const cy = Math.min(Math.max(target.y, y + base / 2), y + h - base / 2);
  const pts = [];
  if (below) {
    pts.push(
      corners[0],
      corners[1],
      corners[2],
      [cx + base / 2, y + h],
      [target.x, target.y],
      [cx - base / 2, y + h],
      corners[3]
    );
  } else if (above) {
    pts.push(
      corners[0],
      [cx - base / 2, y],
      [target.x, target.y],
      [cx + base / 2, y],
      corners[1],
      corners[2],
      corners[3]
    );
  } else if (target.x > x + w) {
    pts.push(
      corners[0],
      corners[1],
      [x + w, cy - base / 4],
      [target.x, target.y],
      [x + w, cy + base / 4],
      corners[2],
      corners[3]
    );
  } else {
    pts.push(
      corners[0],
      corners[1],
      corners[2],
      corners[3],
      [x, cy + base / 4],
      [target.x, target.y],
      [x, cy - base / 4]
    );
  }
  return pts.map(([px, py]) => `${r25(px)},${r25(py)}`).join(" ");
}
function calloutLabelLift(chartData, series, fontSize, moved) {
  const opts = series.dataLabelOptions ?? chartData.style?.dataLabels;
  const callout = opts?.calloutShape?.toLowerCase().includes("callout") === true;
  return callout && !moved ? Math.round(fontSize * 1.6) : 0;
}
function buildDataLabelDecorations(chartData, series, label, target, moved) {
  const opts = series.dataLabelOptions ?? chartData.style?.dataLabels;
  const shape = opts?.labelShape;
  const callout = opts?.calloutShape?.toLowerCase().includes("callout") === true;
  const leader = moved && (opts?.extLeaderLines ?? opts?.showLeaderLines) === true;
  if (!shape && !callout && !leader) {
    return [];
  }
  const box = dataLabelBox(label);
  const out = leader ? [leaderLine(box, target, opts)] : [];
  if (shape || callout) {
    const pointer = callout && !contains(box, target) ? target : void 0;
    out.push({
      kind: "polygon",
      points: calloutPoints(box, pointer),
      fill: shape?.fillColor ?? "none",
      stroke: shape?.strokeColor ?? "none",
      // An `a:ln` with no `@w` is PowerPoint's hairline default, not "no line".
      strokeWidth: shape?.strokeWidth ?? (shape?.strokeColor ? 1 : 0)
    });
  }
  return out;
}
function buildPointLabelDecorations(chartData, series, pointIndex, label, target) {
  const moved = Boolean(findPointLabel(series, pointIndex)?.layout);
  return buildDataLabelDecorations(chartData, series, label, target, moved);
}
function contains(box, p) {
  return p.x >= box.x && p.x <= box.x + box.w && p.y >= box.y && p.y <= box.y + box.h;
}
var LEADER_STUB = 5;
function leaderLine(box, target, opts) {
  let from;
  let elbow;
  if (target.x < box.x || target.x > box.x + box.w) {
    const x = target.x < box.x ? box.x : box.x + box.w;
    const dir = target.x < box.x ? -1 : 1;
    from = [x, box.y + box.h / 2];
    elbow = [x + dir * LEADER_STUB, box.y + box.h / 2];
  } else {
    const y = target.y > box.y + box.h ? box.y + box.h : box.y;
    const dir = target.y > box.y + box.h ? 1 : -1;
    from = [box.x + box.w / 2, y];
    elbow = [box.x + box.w / 2, y + dir * LEADER_STUB];
  }
  return {
    kind: "polyline",
    points: [from, elbow, [target.x, target.y]].map(([x, y]) => `${r25(x)},${r25(y)}`).join(" "),
    fill: "none",
    stroke: opts?.leaderLineStyle?.strokeColor ?? "#A6A6A6",
    strokeWidth: opts?.leaderLineStyle?.strokeWidth ?? 1
  };
}
function pushPointLabel(dataLabels, boxes, chartData, series, pointIndex, target, label) {
  dataLabels.push(label);
  boxes.push(...buildPointLabelDecorations(chartData, series, pointIndex, label, target));
}
function resolveDataLabelContent(chartData, series, pointIndex) {
  const chartLevel = chartData.style?.dataLabels;
  const seriesLevel = series.dataLabelOptions;
  const point = series.dataLabels?.find((label) => label.idx === pointIndex);
  const flags = chart.resolveDataLabelFlags({
    point: point && {
      showValue: point.showVal,
      showCategory: point.showCatName,
      showSeriesName: point.showSerName,
      showPercent: point.showPercent,
      showBubbleSize: point.showBubbleSize,
      separator: point.separator
    },
    series: seriesLevel,
    chart: chartLevel,
    // Labels switched on by one series' own `c:dLbls` (no chart-level group) must not leak onto
    // its sibling series that declare nothing.
    siblingOwnsLabels: chartLevel === void 0 && seriesLevel === void 0 && chartData.series.some((other) => other !== series && other.dataLabelOptions !== void 0)
  });
  const rangeGroup = seriesLevel?.dataLabelsRange !== void 0 ? seriesLevel : chartLevel?.dataLabelsRange !== void 0 ? chartLevel : void 0;
  const rangeText = rangeGroup?.showDataLabelsRange !== false ? rangeGroup?.dataLabelsRange?.cache[pointIndex] : void 0;
  return {
    ...flags,
    deleted: point?.deleted === true,
    ...point?.text !== void 0 ? { customText: point.text } : rangeText !== void 0 ? { customText: rangeText } : {}
  };
}
function buildDataLabelText(params) {
  const { chartData, series, pointIndex, value, percentBase } = params;
  const content = resolveDataLabelContent(chartData, series, pointIndex);
  if (content.deleted) {
    return void 0;
  }
  if (content.customText !== void 0) {
    return { text: content.customText };
  }
  const point = series.dataLabels?.find((label) => label.idx === pointIndex);
  const seriesLevelOptions = series.dataLabelOptions;
  const chartLevelOptions = chartData.style?.dataLabels;
  const numberFormat = point?.numberFormat ?? seriesLevelOptions?.numberFormat ?? chartLevelOptions?.numberFormat ?? series.numberFormat;
  return chart.composeDataLabelText({
    flags: content,
    seriesName: series.name,
    category: chartData.categories[pointIndex],
    value,
    numberFormat,
    percentBase: percentBase ?? series.values.reduce((total, entry) => total + Math.abs(entry), 0),
    bubbleSize: series.bubbleSizes?.[pointIndex],
    formatValue: (v, format) => formatAxisValue2(v, format),
    formatBubbleSize: (size) => formatAxisValue2(size, series.numberFormat)
  });
}
function resolveDataLabelTextStyle(chartData, series, pointIndex) {
  const point = series.dataLabels?.find((label) => label.idx === pointIndex);
  const rich = point?.text !== void 0 ? point.richTextStyle : void 0;
  return resolveChartTextStyle(
    chartData,
    chartData.style?.dataLabels?.txPr,
    series.dataLabelOptions?.txPr,
    point?.txPr,
    rich
  );
}
function dataLabelFontOverride(style) {
  if (!style) {
    return {};
  }
  const fontFamily = chartTextFontFamily(style);
  return {
    ...fontFamily ? { fontFamily } : {},
    ...style.fontSize !== void 0 ? { fontSize: chartFontPx(style.fontSize) } : {},
    ...style.bold !== void 0 ? { fontWeight: style.bold ? "bold" : "normal" } : {},
    ...style.italic !== void 0 ? { fontStyle: style.italic ? "italic" : "normal" } : {},
    ...style.color ? { fill: style.color } : {}
  };
}
var DEFAULT_COLOR = "#64748b";
function chartAxisTextStyle(axis, defaultFontSizePx = DEFAULT_CHART_TEXT_PX) {
  return {
    fontSize: axis?.fontSize !== void 0 ? chartFontPx(axis.fontSize) : defaultFontSizePx,
    fill: axis?.fontColor ?? DEFAULT_COLOR,
    ...axis?.fontBold !== void 0 ? { fontWeight: axis.fontBold ? "bold" : "normal" } : {},
    ...axis?.fontFamily ? { fontFamily: axis.fontFamily } : {}
  };
}
function unitsLabelTextStyle(axis, baseStyle) {
  const label = axis?.displayUnitsLabel;
  if (typeof label !== "object" || label === null) {
    return baseStyle;
  }
  const { fontFamily, fontSize, fontBold, fontColor } = label;
  return {
    ...baseStyle,
    ...fontSize !== void 0 ? { fontSize: chartFontPx(fontSize) } : {},
    ...fontColor ? { fill: fontColor } : {},
    ...fontBold !== void 0 ? { fontWeight: fontBold ? "bold" : "normal" } : {},
    ...fontFamily ? { fontFamily } : {}
  };
}
function isNoLine(shape) {
  return shape?.lineNoFill === true && shape.strokeColor === void 0;
}
function chartLineStyle(shape, fallbackColor = DEFAULT_COLOR, fallbackWidth = 1) {
  const strokeWidth = shape?.strokeWidth ?? fallbackWidth;
  return {
    stroke: shape?.strokeColor ?? fallbackColor,
    strokeWidth,
    ...chart.chartLineDashArray(shape?.strokeDashStyle, strokeWidth) ? { dashArray: chart.chartLineDashArray(shape?.strokeDashStyle, strokeWidth) } : {}
  };
}

// src/pptx/render/chart-axis-primitives.ts
function buildVerticalTickMark(axisX, y, placement, side, length, shape) {
  if (!placement || placement === "none" || isNoLine(shape)) {
    return void 0;
  }
  const inward = side === "left" ? 1 : -1;
  const startOffset = placement === "cross" ? -inward * length : 0;
  const endOffset = placement === "out" ? -inward * length : inward * length;
  return {
    kind: "line",
    x1: axisX + startOffset,
    y1: y,
    x2: axisX + endOffset,
    y2: y,
    ...chartLineStyle(shape)
  };
}
function buildVerticalAxisLine(axis, axisX, layout) {
  return axis?.spPr && !isNoLine(axis.spPr) ? {
    kind: "line",
    x1: axisX,
    y1: layout.plotTop,
    x2: axisX,
    y2: layout.plotBottom,
    ...chartLineStyle(axis.spPr),
    ...axis.axisId !== void 0 ? { axisLine: axis.axisId } : {}
  } : void 0;
}
function buildStyledGridline(y, layout, shape, fallbackColor, fallbackWidth, fallbackDash, opacity) {
  const style = chartLineStyle(shape, fallbackColor, fallbackWidth);
  return {
    kind: "line",
    x1: layout.plotLeft,
    y1: y,
    x2: layout.plotRight,
    y2: y,
    ...style,
    ...(shape ? style.dashArray : fallbackDash) ? { dashArray: shape ? style.dashArray : fallbackDash } : {},
    ...opacity !== void 0 ? { opacity } : {}
  };
}
function buildVerticalStyledGridline(x, layout, shape, fallbackColor, fallbackWidth, fallbackDash, opacity) {
  const style = chartLineStyle(shape, fallbackColor, fallbackWidth);
  return {
    kind: "line",
    x1: x,
    y1: layout.plotTop,
    x2: x,
    y2: layout.plotBottom,
    ...style,
    ...(shape ? style.dashArray : fallbackDash) ? { dashArray: shape ? style.dashArray : fallbackDash } : {},
    ...{}
  };
}

// src/pptx/render/chart-category-position.ts
function categoryX(displayIndex, count, layout, spacing) {
  if (spacing === "bar") {
    return layout.plotLeft + layout.plotWidth / Math.max(count, 1) * (displayIndex + 0.5);
  }
  return count > 1 ? layout.plotLeft + layout.plotWidth / (count - 1) * displayIndex : layout.plotLeft + layout.plotWidth / 2;
}

// src/pptx/render/chart-category-labels.ts
function groupedLabels(values) {
  const groups = [];
  values.forEach((text, index) => {
    const previous = groups[groups.length - 1];
    if (previous?.text === text) {
      previous.end = index;
    } else {
      groups.push({ text, start: index, end: index });
    }
  });
  return groups;
}
function buildMultiLevelCategoryLabels(categoryLabels, categoryLevels, sourceIndices, layout, spacing, axis, labelY, labelsAbove, offset) {
  const sourceLevels = categoryLevels?.length ? categoryLevels : [categoryLabels];
  const levels = axis?.noMultiLevelLabels ? sourceLevels.slice(0, 1) : sourceLevels;
  const skip = Math.max(1, axis?.tickLabelSkip ?? 1);
  const textAnchor = axis?.labelAlignment === "l" ? "start" : axis?.labelAlignment === "r" ? "end" : "middle";
  const direction = labelsAbove ? -1 : 1;
  const fontPx = axis?.fontSize !== void 0 ? chartFontPx(axis.fontSize) : DEFAULT_CHART_TEXT_PX;
  const bandHeight = Math.max(fontPx, 8) + 4;
  const baselineShift = labelsAbove ? -0.2 * fontPx : 0.8 * fontPx;
  return levels.flatMap((level, levelIndex) => {
    const values = sourceIndices.map((sourceIndex) => level[sourceIndex] ?? "");
    return groupedLabels(values).flatMap((group) => {
      if (!group.text || group.start % skip !== 0) {
        return [];
      }
      const startX = categoryX(group.start, sourceIndices.length, layout, spacing);
      const endX = categoryX(group.end, sourceIndices.length, layout, spacing);
      return [
        {
          kind: "text",
          x: (startX + endX) / 2,
          y: labelY + direction * (offset + levelIndex * bandHeight) + baselineShift,
          text: group.text,
          textAnchor,
          ...chartAxisTextStyle(axis)
        }
      ];
    });
  });
}

// src/pptx/render/chart-category-axis.ts
function primaryCategoryAxis(axes) {
  const categoryAxes2 = axes?.filter(
    (axis) => axis.axisType === "catAx" || axis.axisType === "dateAx"
  );
  return categoryAxes2?.find((axis) => axis.axPos !== "t") ?? categoryAxes2?.[0];
}
function tickLine(x, y, placement, topAxis, length, axis) {
  if (!placement || placement === "none" || isNoLine(axis.spPr)) {
    return void 0;
  }
  const inward = topAxis ? length : -length;
  const outward = -inward;
  const [start, end] = placement === "cross" ? [-length, length] : placement === "in" ? [0, inward] : [0, outward];
  return {
    kind: "line",
    x1: x,
    y1: y + start,
    x2: x,
    y2: y + end,
    ...chartLineStyle(axis.spPr)
  };
}
function buildTickMarks(axis, sourceCount, layout, spacing, axisY) {
  if (!axis || axis.deleted) {
    return [];
  }
  const result = [];
  const topAxis = axis.axPos === "t";
  const y = axisY ?? (topAxis ? layout.plotTop : layout.plotBottom);
  if (axis.spPr && !isNoLine(axis.spPr)) {
    result.push({
      kind: "line",
      x1: layout.plotLeft,
      y1: y,
      x2: layout.plotRight,
      y2: y,
      ...chartLineStyle(axis.spPr),
      ...axis.axisId !== void 0 ? { axisLine: axis.axisId } : {}
    });
  }
  const majorSkip = Math.max(1, axis.tickMarkSkip ?? 1);
  for (let displayIndex = 0; displayIndex < sourceCount; displayIndex += majorSkip) {
    const x = categoryX(displayIndex, sourceCount, layout, spacing);
    const major = tickLine(x, y, axis.majorTickMark, topAxis, 4, axis);
    if (major) {
      result.push(major);
    }
    if (axis.minorTickMark !== void 0 && displayIndex + majorSkip < sourceCount) {
      const nextX = categoryX(displayIndex + majorSkip, sourceCount, layout, spacing);
      const minor = tickLine((x + nextX) / 2, y, axis.minorTickMark, topAxis, 2.5, axis);
      if (minor) {
        result.push(minor);
      }
    }
  }
  return result;
}
function buildCategoryAxisPlan(categoryLabels, layout, spacing, axes, selectedAxis, axisY, categoryLevels) {
  const axis = selectedAxis ?? primaryCategoryAxis(axes);
  const sourceIndices = categoryLabels.map((_label, index) => index);
  if (axis?.orientation === "maxMin") {
    sourceIndices.reverse();
  }
  if (axis?.deleted || axis?.tickLblPos === "none") {
    return {
      axis,
      sourceIndices,
      labels: [],
      tickMarks: buildTickMarks(axis, sourceIndices.length, layout, spacing, axisY)
    };
  }
  const topAxis = axis?.axPos === "t";
  const high = axis?.tickLblPos === "high";
  const low = axis?.tickLblPos === "low";
  const labelsAbove = high || !low && topAxis;
  const offset = 4 + 8 * ((axis?.labelOffset ?? 100) / 100);
  const labelY = high ? layout.plotTop : low ? layout.plotBottom : axisY ?? (topAxis ? layout.plotTop : layout.plotBottom);
  const labels = buildMultiLevelCategoryLabels(
    categoryLabels,
    categoryLevels,
    sourceIndices,
    layout,
    spacing,
    axis,
    labelY,
    labelsAbove,
    offset
  );
  return {
    axis,
    sourceIndices,
    labels,
    tickMarks: buildTickMarks(axis, sourceIndices.length, layout, spacing, axisY)
  };
}
function chartDataInCategoryOrder(chartData, sourceIndices) {
  if (sourceIndices.every((sourceIndex, displayIndex) => sourceIndex === displayIndex)) {
    return chartData;
  }
  return {
    ...chartData,
    categories: sourceIndices.map((sourceIndex) => chartData.categories[sourceIndex] ?? ""),
    categoryLevels: chartData.categoryLevels?.map(
      (level) => sourceIndices.map((sourceIndex) => level[sourceIndex] ?? "")
    ),
    series: chartData.series.map((series) => ({
      ...series,
      values: sourceIndices.map((sourceIndex) => series.values[sourceIndex] ?? 0),
      errBars: series.errBars?.map((errorBars) => ({
        ...errorBars,
        customPlus: errorBars.customPlus ? sourceIndices.map((sourceIndex) => errorBars.customPlus?.[sourceIndex] ?? 0) : void 0,
        customMinus: errorBars.customMinus ? sourceIndices.map((sourceIndex) => errorBars.customMinus?.[sourceIndex] ?? 0) : void 0
      }))
    }))
  };
}

// src/pptx/render/chart-scatter-x-axis.ts
var GRIDLINE_COLOR = "#e2e8f0";
var TICK_COUNT = 5;
var MAJOR_TICK_LENGTH = 4;
function findScatterXAxis(axes) {
  return axes?.find((axis) => axis.axisType === "valAx" && axis.axPos === "b") ?? axes?.find((axis) => axis.axisType === "valAx" && axis.axPos !== "l");
}
function buildScatterXAxisPlan(chartData, layout) {
  const xAxis = findScatterXAxis(chartData.axes);
  const perSeriesX = chartData.series.map((series) => seriesXValues(chartData, series));
  const hasFiniteX = perSeriesX.some((values) => values?.some((value) => Number.isFinite(value)));
  if (!hasFiniteX) {
    return { range: void 0, gridlines: [], labels: [], toPixelX: (value) => value };
  }
  const pseudoSeries = chartData.series.map((series, index) => ({
    ...series,
    values: [...perSeriesX[index] ?? []]
  }));
  const range = chart.computeValueRangeForAxis(pseudoSeries, xAxis, layout.plotWidth);
  const toPixelX = (value) => valueToY2(value, range, layout.plotRight, layout.plotLeft);
  const showGridlines = chunkJKGLWPHS_cjs.axisShowsMajorGridlines(xAxis) && !isNoLine(xAxis?.majorGridlinesSpPr);
  const gridlines = [];
  const labels = [];
  const textStyle = chartAxisTextStyle(xAxis, DEFAULT_CHART_TEXT_PX);
  for (const tickValue of chart.generateAxisTicks(range, xAxis, TICK_COUNT)) {
    const x = toPixelX(tickValue);
    if (showGridlines) {
      gridlines.push(
        buildVerticalStyledGridline(
          x,
          layout,
          xAxis?.majorGridlinesSpPr,
          GRIDLINE_COLOR,
          1,
          void 0)
      );
    }
    const tick = xAxis && tickLine(x, layout.plotBottom, xAxis.majorTickMark, false, MAJOR_TICK_LENGTH, xAxis);
    if (tick) {
      gridlines.push(tick);
    }
    if (xAxis?.tickLblPos !== "none") {
      labels.push({
        kind: "text",
        x,
        y: layout.plotBottom + 12,
        text: formatAxisValue2(tickValue, xAxis?.numFmt?.formatCode),
        textAnchor: "middle",
        ...textStyle
      });
    }
  }
  return { range, gridlines, labels, toPixelX };
}

// src/pptx/render/chart-cartesian-plots.ts
function elementFrame(layout) {
  return { width: layout.svgWidth, height: layout.svgHeight };
}
function xyMarkTooltip(seriesName, xVal, yVal, numberFormat) {
  const y = formatAxisValue2(yVal, numberFormat), coords = xVal !== void 0 ? `(${formatAxisValue2(xVal)}, ${y})` : y;
  return seriesName.length > 0 ? `${seriesName}: ${coords}` : coords;
}
function pushMarker(out, series, pointIndex, cx, cy, fill, defaultRadius, part, opacity, title, seriesPosition = part.seriesIndex ?? 0) {
  const marker = resolveDataPointMarker(series, pointIndex, seriesPosition), m = buildMarkerPrimitive({
    symbol: marker.symbol,
    size: marker.size,
    cx,
    cy,
    // A marker fill (series or per-point) wins over the plot fill, which is
    // what the line/area body is drawn with.
    fill: marker.fill ?? fill,
    defaultRadius,
    part,
    ...chart.markerOutline(marker)
  });
  if (!m) {
    return;
  }
  if (opacity !== void 0) {
    m.opacity = opacity;
  }
  if (title !== void 0) {
    m.title = title;
  }
  out.push(m);
}
function scatterDrawsLine(chartData, series) {
  if (series.lineNoFill === true) {
    return false;
  }
  const style = chartData.scatterStyle;
  return style === "line" || style === "lineMarker" || style === "smooth" || style === "smoothMarker";
}
function buildScatter(chartData, layout, range) {
  const primitives = [], dataLabels = [], labelBoxes = [], showLabels = chartData.style?.hasDataLabels, allIndices = chartData.series.flatMap((s) => s.values.map((_, i) => i)), maxXIndex = Math.max(1, ...allIndices), perSeriesX = chartData.series.map((series) => seriesXValues(chartData, series)), xDomain = buildScatterXAxisPlan(chartData, layout).range, smoothStyle = chartData.scatterStyle === "smooth" || chartData.scatterStyle === "smoothMarker";
  for (let si = 0; si < chartData.series.length; si++) {
    const series = chartData.series[si], c = seriesColor2(series, si, chartData.colorPalette), dots = computeScatterDots(series.values, maxXIndex, layout, range, perSeriesX[si], xDomain);
    if (scatterDrawsLine(chartData, series) && dots.length >= 2) {
      const points = dots.map((dot) => ({ x: dot.cx, y: dot.cy })), seriesPart = { role: "series", seriesIndex: si };
      primitives.push(
        series.smooth ?? smoothStyle ? {
          kind: "path",
          d: chart.smoothLinePath(points),
          stroke: c,
          strokeWidth: 2.4,
          fill: "none",
          part: seriesPart
        } : {
          kind: "polyline",
          points: linePointsToSvgString(points),
          stroke: c,
          strokeWidth: 2.4,
          fill: "none",
          part: seriesPart
        }
      );
    }
    dots.forEach((dot, vi) => {
      const part = { role: "dataPoint", seriesIndex: si, pointIndex: vi };
      pushMarker(
        primitives,
        series,
        vi,
        dot.cx,
        dot.cy,
        resolveDataPointFill(series, vi, c) ?? c,
        4,
        part,
        0.85,
        xyMarkTooltip(
          series.name,
          perSeriesX[si]?.[vi],
          series.values[vi] ?? 0,
          series.numberFormat
        )
      );
    });
    if (showLabels) {
      series.values.forEach((val, vi) => {
        const dot = dots[vi], label = buildDataLabelText({ chartData, series, pointIndex: vi, value: val });
        if (!dot || label === void 0) {
          return;
        }
        const target = { x: dot.cx, y: dot.cy }, anchor = resolveMarkerLabelPlacement(
          chartData,
          series,
          vi,
          target,
          elementFrame(layout),
          6,
          "r"
        );
        pushPointLabel(dataLabels, labelBoxes, chartData, series, vi, target, {
          kind: "text",
          x: anchor.x,
          y: anchor.y,
          text: label.text,
          fontSize: DEFAULT_CHART_DATA_LABEL_PX,
          fill: label.color ?? "#334155",
          textAnchor: anchor.textAnchor,
          ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
          ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, vi))
        });
      });
    }
  }
  return { primitives: [...primitives, ...labelBoxes], dataLabels };
}

// src/pptx/render/chart-plot-clip.ts
var EPSILON = 1e-6;
function plotBand(layout) {
  return {
    top: Math.min(layout.plotTop, layout.plotBottom),
    bottom: Math.max(layout.plotTop, layout.plotBottom)
  };
}
function insideBand(point, band2) {
  return point.y >= band2.top - EPSILON && point.y <= band2.bottom + EPSILON;
}
function clipSegment(a, b, band2) {
  const dy = b.y - a.y;
  if (Math.abs(dy) < EPSILON) {
    return insideBand(a, band2) ? [a, b] : void 0;
  }
  const tTop = (band2.top - a.y) / dy, tBottom = (band2.bottom - a.y) / dy, low = Math.max(0, Math.min(tTop, tBottom)), high = Math.min(1, Math.max(tTop, tBottom));
  if (high - low < EPSILON) {
    return void 0;
  }
  const at = (t) => t <= 0 ? a : t >= 1 ? b : { x: a.x + (b.x - a.x) * t, y: a.y + dy * t };
  return [insideBand(a, band2) ? a : at(low), insideBand(b, band2) ? b : at(high)];
}
function clipPolylineToBand(points, band2) {
  if (points.every((point) => insideBand(point, band2))) {
    return points.length >= 2 ? [[...points]] : [];
  }
  const runs = [];
  let run = [];
  const flush = () => {
    if (run.length >= 2) {
      runs.push(run);
    }
    run = [];
  };
  for (let i = 0; i + 1 < points.length; i++) {
    const clipped = clipSegment(points[i], points[i + 1], band2);
    if (!clipped) {
      flush();
      continue;
    }
    const [start, end] = clipped;
    if (run[run.length - 1] !== start) {
      flush();
      run.push(start);
    }
    run.push(end);
    if (end !== points[i + 1]) {
      flush();
    }
  }
  flush();
  return runs;
}
function crossAt(a, b, y) {
  const t = (y - a.y) / (b.y - a.y);
  return { x: a.x + (b.x - a.x) * t, y };
}
function clipPolygonEdge(polygon, keep, y) {
  const out = [];
  for (let i = 0; i < polygon.length; i++) {
    const current = polygon[i], previous = polygon[(i + polygon.length - 1) % polygon.length];
    if (keep(current)) {
      if (!keep(previous)) {
        out.push(crossAt(previous, current, y));
      }
      out.push(current);
    } else if (keep(previous)) {
      out.push(crossAt(previous, current, y));
    }
  }
  return out;
}
function clipPolygonToBand(polygon, band2) {
  if (polygon.every((point) => insideBand(point, band2))) {
    return [...polygon];
  }
  const top = clipPolygonEdge(polygon, (point) => point.y >= band2.top - EPSILON, band2.top);
  return clipPolygonEdge(top, (point) => point.y <= band2.bottom + EPSILON, band2.bottom);
}
function visibleSpanCentre(y1, y2, band2) {
  const low = Math.max(Math.min(y1, y2), band2.top), high = Math.min(Math.max(y1, y2), band2.bottom);
  if (high < low - EPSILON) {
    return void 0;
  }
  return (low + high) / 2;
}
function clippedSeriesLine(points, smooth, style, band2) {
  if (points.every((point) => insideBand(point, band2))) {
    return [
      smooth ? { kind: "path", d: chart.smoothLinePath(points), ...style } : { kind: "polyline", points: linePointsToSvgString(points), ...style }
    ];
  }
  if (smooth) {
    const runs = clipPolylineToBand(chart.sampleSmoothLine(points), band2);
    return runs.length > 0 ? [{ kind: "path", d: chart.polylineRunsPath(runs), ...style }] : [];
  }
  return clipPolylineToBand(points, band2).map((run) => ({
    kind: "polyline",
    points: linePointsToSvgString(run),
    ...style
  }));
}

// src/pptx/render/chart-cartesian-area.ts
function buildAreas(chartData, catCount, layout, range, sourceIndices, xPositions, stacking = "clustered") {
  const primitives = [], dataLabels = [], labelBoxes = [], showLabels = chartData.style?.hasDataLabels, isStackedMode = stacking !== "clustered", isPercent = stacking === "percentStacked", baselineY = valueToY2(0, range, layout.plotTop, layout.plotBottom), band2 = plotBand(layout), allDisplayValues = chartData.series.map(
    (series) => series.values.length === 0 ? void 0 : sourceIndices.map((sourceIndex) => series.values[sourceIndex] ?? 0)
  ), stackedPlots = isStackedMode ? chart.computeStackedSeriesPlots(
    allDisplayValues.map((values) => values ?? []),
    catCount,
    isPercent
  ) : void 0;
  for (let si = 0; si < chartData.series.length; si++) {
    const series = chartData.series[si], displayValues = allDisplayValues[si];
    if (!displayValues) {
      continue;
    }
    const plot = stackedPlots?.[si], topValues = plot ? plot.cumulative : displayValues, pts = computeLinePoints(topValues, catCount, layout, range).map((point, index) => ({
      ...point,
      x: xPositions?.[index] ?? point.x
    })), c = seriesColor2(series, si, chartData.colorPalette), firstPt = pts[0], lastPt = pts[pts.length - 1], fillPolygon = plot ? [
      ...pts,
      ...computeLinePoints(plot.base, catCount, layout, range).map((point, index) => ({ ...point, x: xPositions?.[index] ?? point.x })).reverse()
    ] : firstPt && lastPt ? [{ x: firstPt.x, y: baselineY }, ...pts, { x: lastPt.x, y: baselineY }] : [], clippedFill = clipPolygonToBand(fillPolygon, band2);
    if (clippedFill.length > 0) {
      primitives.push({
        kind: "polyline",
        points: linePointsToSvgString(clippedFill),
        stroke: "none",
        strokeWidth: 0,
        fill: c,
        ...plot ? {} : { opacity: 0.25 },
        part: { role: "series", seriesIndex: si }
      });
    }
    primitives.push(
      ...clippedSeriesLine(
        pts,
        false,
        { stroke: c, strokeWidth: 2, fill: "none", part: { role: "series", seriesIndex: si } },
        band2
      )
    );
    pts.forEach((pt, displayIndex) => {
      if (!insideBand(pt, band2)) {
        return;
      }
      const idx = sourceIndices[displayIndex] ?? displayIndex, part = { role: "dataPoint", seriesIndex: si, pointIndex: idx };
      pushMarker(
        primitives,
        series,
        idx,
        pt.x,
        pt.y,
        resolveDataPointFill(series, idx, c) ?? c,
        2,
        part,
        void 0,
        buildMarkTooltip(
          series.name,
          chartData.categories[idx],
          series.values[idx] ?? 0,
          series.numberFormat
        )
      );
    });
    if (showLabels) {
      const labelValues = plot ? plot.own : displayValues;
      labelValues.forEach((val, displayIndex) => {
        const pt = pts[displayIndex];
        if (!pt) {
          return;
        }
        if (isPercent) {
          if (val === 0) {
            return;
          }
          const baseVal = plot?.base[displayIndex] ?? 0, topVal = plot?.cumulative[displayIndex] ?? val, centreY = visibleSpanCentre(
            valueToY2(baseVal, range, layout.plotTop, layout.plotBottom),
            valueToY2(topVal, range, layout.plotTop, layout.plotBottom),
            band2
          );
          if (centreY === void 0) {
            return;
          }
          dataLabels.push({
            kind: "text",
            x: pt.x,
            y: centreY,
            text: `${Math.round(val)}%`,
            fontSize: DEFAULT_CHART_DATA_LABEL_PX,
            fill: "#ffffff",
            textAnchor: "middle",
            dominantBaseline: "central",
            fontWeight: "bold",
            ...dataLabelFontOverride(
              resolveDataLabelTextStyle(
                chartData,
                series,
                sourceIndices[displayIndex] ?? displayIndex
              )
            )
          });
          return;
        }
        const pointIndex = sourceIndices[displayIndex] ?? displayIndex, label = buildDataLabelText({ chartData, series, pointIndex, value: val });
        if (label === void 0) {
          return;
        }
        const bandBase = plot ? valueToY2(plot.base[displayIndex] ?? 0, range, layout.plotTop, layout.plotBottom) : baselineY, midY = visibleSpanCentre(pt.y, bandBase, band2);
        if (midY === void 0) {
          return;
        }
        const mid = { x: pt.x, y: midY }, anchor = resolveMarkerLabelPlacement(
          chartData,
          series,
          pointIndex,
          mid,
          { width: layout.svgWidth, height: layout.svgHeight },
          6,
          "ctr"
        );
        pushPointLabel(dataLabels, labelBoxes, chartData, series, pointIndex, mid, {
          kind: "text",
          x: anchor.x,
          y: anchor.y,
          text: label.text,
          fontSize: DEFAULT_CHART_DATA_LABEL_PX,
          fill: label.color ?? "#334155",
          textAnchor: anchor.textAnchor,
          ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
          ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, pointIndex))
        });
      });
    }
  }
  return { primitives: [...primitives, ...labelBoxes], dataLabels };
}

// src/pptx/render/chart-axis-crossing.ts
function clamp(value, min, max) {
  return Math.min(Math.max(value, min), max);
}
function horizontalAxisY(valueAxis, range, layout, fallback) {
  if (valueAxis?.crosses === "max") {
    return layout.plotTop;
  }
  if (valueAxis?.crosses === "min") {
    return layout.plotBottom;
  }
  const crossingValue = valueAxis?.crossesAt ?? 0;
  if (valueAxis?.crossesAt !== void 0 || valueAxis?.crosses === "autoZero") {
    return valueToY2(
      clamp(crossingValue, range.min, range.max),
      range,
      layout.plotTop,
      layout.plotBottom
    );
  }
  return fallback === "top" ? layout.plotTop : layout.plotBottom;
}
function verticalAxisX(categoryAxis, categoryCount, layout, fallback, dateValues) {
  if (categoryAxis?.crosses === "max") {
    return layout.plotRight;
  }
  if (categoryAxis?.crosses === "min") {
    return layout.plotLeft;
  }
  if (categoryAxis?.crossesAt !== void 0) {
    if (categoryAxis.axisType === "dateAx" && dateValues?.length) {
      const min = categoryAxis.min ?? Math.min(...dateValues);
      const max = categoryAxis.max ?? Math.max(...dateValues);
      const ratio2 = max === min ? 0.5 : (clamp(categoryAxis.crossesAt, min, max) - min) / (max - min);
      return layout.plotLeft + ratio2 * layout.plotWidth;
    }
    const index = clamp(categoryAxis.crossesAt - 1, 0, Math.max(categoryCount - 1, 0));
    const ratio = categoryCount <= 1 ? 0.5 : index / (categoryCount - 1);
    return layout.plotLeft + ratio * layout.plotWidth;
  }
  return fallback === "right" ? layout.plotRight : layout.plotLeft;
}
var GRIDLINE_COLOR2 = "#e2e8f0";
var SECONDARY_GRID_COLOR = "#e2e8f0";
var TICK_COUNT2 = 5;
var MAJOR_TICK_LENGTH2 = 4;
var MINOR_TICK_LENGTH = 2.5;
function valueAxisLabelPlacement(layout, position, defaultSide, axisX, categoriesReversed = false) {
  if (defaultSide === "left") {
    if (chart.valueTickLabelsAtCategoryHighEnd(position, categoriesReversed)) {
      return { x: layout.plotRight + 4, textAnchor: "start" };
    }
    return position === "low" ? { x: layout.plotLeft - 4, textAnchor: "end" } : { x: axisX - 4, textAnchor: "end" };
  }
  if (!position || position === "nextTo") {
    return { x: axisX + 4, textAnchor: "start" };
  }
  const side = position === "low" ? "left" : "right";
  return side === "left" ? { x: layout.plotLeft - 4, textAnchor: "end" } : { x: layout.plotRight + 4, textAnchor: "start" };
}
function formatTick(val, axis) {
  if (axis?.displayUnits) {
    return formatAxisValueWithUnits(val, axis);
  }
  return formatAxisValue2(val, axis?.numFmt?.formatCode);
}
function buildPrimaryAxis(range, layout, axis, axisX = layout.plotLeft, showMajorGridlines = true, categoriesReversed = false) {
  const gridlines = [];
  const axisLabels = [];
  const tickVals = chart.generateAxisTicks(range, axis, TICK_COUNT2);
  const minorTickVals = chart.generateMinorAxisTicks(range, axis);
  const axisLine = buildVerticalAxisLine(axis, axisX, layout);
  const drawMajorGridlines = showMajorGridlines && !isNoLine(axis?.majorGridlinesSpPr);
  if (axisLine) {
    gridlines.push(axisLine);
  }
  if (axis?.minorGridlines && !isNoLine(axis.minorGridlinesSpPr)) {
    for (const val of minorTickVals) {
      const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
      gridlines.push(
        buildStyledGridline(y, layout, axis.minorGridlinesSpPr, GRIDLINE_COLOR2, 0.5, "1 2", 0.5)
      );
    }
  }
  for (const val of minorTickVals) {
    const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    const tick = buildVerticalTickMark(
      axisX,
      y,
      axis?.minorTickMark,
      "left",
      MINOR_TICK_LENGTH,
      axis?.spPr
    );
    if (tick) {
      gridlines.push(tick);
    }
  }
  for (const val of tickVals) {
    const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    if (drawMajorGridlines) {
      gridlines.push(
        buildStyledGridline(
          y,
          layout,
          axis?.majorGridlinesSpPr,
          GRIDLINE_COLOR2,
          1,
          void 0,
          void 0
        )
      );
    }
    const tick = buildVerticalTickMark(
      axisX,
      y,
      axis?.majorTickMark,
      "left",
      MAJOR_TICK_LENGTH2,
      axis?.spPr
    );
    if (tick) {
      gridlines.push(tick);
    }
    if (axis?.tickLblPos !== "none") {
      axisLabels.push({
        kind: "text",
        ...valueAxisLabelPlacement(layout, axis?.tickLblPos, "left", axisX, categoriesReversed),
        y,
        text: formatTick(val, axis),
        ...chartAxisTextStyle(axis),
        dominantBaseline: "central"
      });
    }
  }
  if (axis?.displayUnits) {
    const unitLabel = getDisplayUnitLabel(axis.displayUnits, axis.displayUnitsLabel);
    if (unitLabel) {
      const style = unitsLabelTextStyle(axis, chartAxisTextStyle(axis));
      const labelX = Math.max(
        layout.plotLeft - unitsCaptionOffset(axisLabels),
        style.fontSize ?? 12
      );
      axisLabels.push({
        kind: "text",
        x: labelX,
        y: layout.plotTop,
        text: unitLabel,
        ...style,
        textAnchor: "end",
        transform: `rotate(-90, ${labelX}, ${layout.plotTop})`
      });
    }
  }
  return { gridlines, axisLabels };
}
function buildSecondaryAxis(range, layout, axis, axisX = layout.plotRight, showMajorGridlines = true) {
  const gridlines = [];
  const axisLabels = [];
  const textStyle = chartAxisTextStyle(axis);
  const captionStyle = chartAxisTextStyle(axis);
  const axisLine = buildVerticalAxisLine(axis, axisX, layout);
  const drawMajorGridlines = showMajorGridlines && !isNoLine(axis?.majorGridlinesSpPr);
  if (axisLine) {
    gridlines.push(axisLine);
  }
  const tickValues = chart.generateAxisTicks(range, axis, TICK_COUNT2 - 1);
  const minorTickValues = chart.generateMinorAxisTicks(range, axis);
  if (axis?.minorGridlines && !isNoLine(axis.minorGridlinesSpPr)) {
    for (const val of minorTickValues) {
      const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
      gridlines.push(
        buildStyledGridline(
          y,
          layout,
          axis.minorGridlinesSpPr,
          SECONDARY_GRID_COLOR,
          0.5,
          "1 2",
          0.35
        )
      );
    }
  }
  for (const val of minorTickValues) {
    const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    const tick = buildVerticalTickMark(
      axisX,
      y,
      axis?.minorTickMark,
      "right",
      MINOR_TICK_LENGTH,
      axis?.spPr
    );
    if (tick) {
      gridlines.push(tick);
    }
  }
  for (const val of tickValues) {
    const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    if (drawMajorGridlines) {
      gridlines.push(
        buildStyledGridline(
          y,
          layout,
          axis?.majorGridlinesSpPr,
          SECONDARY_GRID_COLOR,
          0.5,
          "2 3",
          0.5
        )
      );
    }
    const tick = buildVerticalTickMark(
      axisX,
      y,
      axis?.majorTickMark,
      "right",
      MAJOR_TICK_LENGTH2,
      axis?.spPr
    );
    if (tick) {
      gridlines.push(tick);
    }
    if (axis?.tickLblPos !== "none") {
      axisLabels.push({
        kind: "text",
        ...valueAxisLabelPlacement(layout, axis?.tickLblPos, "right", axisX),
        y,
        text: formatTick(val, axis),
        ...textStyle,
        dominantBaseline: "central"
      });
    }
  }
  if (axis?.titleText) {
    const titleX = layout.plotRight + 36;
    const midY = (layout.plotTop + layout.plotBottom) / 2;
    axisLabels.push({
      kind: "text",
      x: titleX,
      y: midY,
      text: axis.titleText,
      ...captionStyle,
      textAnchor: "middle",
      transform: `rotate(-90, ${titleX}, ${midY})`
    });
  }
  if (axis?.displayUnits) {
    const unitLabel = getDisplayUnitLabel(axis.displayUnits, axis.displayUnitsLabel);
    if (unitLabel) {
      const labelX = layout.plotRight + (axis.titleText ? 52 : 36);
      const midY = (layout.plotTop + layout.plotBottom) / 2;
      axisLabels.push({
        kind: "text",
        x: labelX,
        y: midY,
        text: unitLabel,
        ...unitsLabelTextStyle(axis, captionStyle),
        textAnchor: "middle",
        transform: `rotate(-90, ${labelX}, ${midY})`
      });
    }
  }
  return { gridlines, axisLabels };
}

// src/pptx/render/chart-cartesian-axes.ts
function hasRicherAxisFeatures(chartData) {
  return Boolean(
    chartData.dataTable || // A reversed category axis moves the value labels' end (`valueAxisLabelPlacement`).
    isPrimaryCategoryAxisReversed(chartData.axes) || chartData.axes?.some(
      (axis) => axis.crosses !== void 0 || axis.crossesAt !== void 0 || axis.crossBetween !== void 0 || axis.axisType === "valAx" && Boolean(
        axis.logScale || axis.displayUnits || // A `c:numFmt` is only honoured on the `buildPrimaryAxis`
        // path; the fast path has no axis to read it from. The two
        // agree tick-for-tick when no log scale or display unit is
        // in play, so routing a formatted axis here costs nothing.
        axis.numFmt?.formatCode || axis.axPos === "r" || axis.orientation === "maxMin" || axis.majorUnit !== void 0 || axis.minorUnit !== void 0 || axis.minorGridlines || axis.majorTickMark !== void 0 || axis.minorTickMark !== void 0 || axis.tickLblPos !== void 0
      )
    )
  );
}
function buildCartesianAxes(chartData, layout, primaryRange, secondaryRange, categoryCount) {
  const showMajorGridlines = chunkJKGLWPHS_cjs.shouldRenderMajorGridlines(chartData);
  if (!hasRicherAxisFeatures(chartData)) {
    const { gridlines, axisLabels } = buildGridlinesAndLabels(
      primaryRange,
      layout,
      showMajorGridlines,
      chartAxisTextStyle(chartData.axes?.find((axis) => axis.axisType === "valAx"))
    );
    return { gridlines, axisLabels, secondaryGridlines: void 0, secondaryAxisLabels: void 0 };
  }
  const primaryAxis = chartData.axes?.find((axis) => axis.axisType === "valAx" && axis.axPos !== "r") ?? chartData.axes?.find((axis) => axis.axisType === "valAx");
  const categoryAxisFor = (axisId) => chartData.axes?.find(
    (axis) => (axis.axisType === "catAx" || axis.axisType === "dateAx") && axis.axisId === axisId
  );
  const axisX = (axisId, fallback) => verticalAxisX(
    categoryAxisFor(axisId),
    categoryCount,
    layout,
    fallback,
    chartData.dateCategories?.values
  );
  const primary = buildPrimaryAxis(
    primaryRange,
    layout,
    primaryAxis,
    axisX(primaryAxis?.crossAxisId, "left"),
    showMajorGridlines,
    isPrimaryCategoryAxisReversed(chartData.axes)
  );
  if (!secondaryRange) {
    return { ...primary, secondaryGridlines: void 0, secondaryAxisLabels: void 0 };
  }
  const secondaryAxis = getSecondaryValueAxis(chartData.axes);
  const secondary = buildSecondaryAxis(
    secondaryRange,
    layout,
    secondaryAxis,
    axisX(secondaryAxis?.crossAxisId, "right"),
    chunkJKGLWPHS_cjs.axisShowsMajorGridlines(secondaryAxis)
  );
  return {
    ...primary,
    secondaryGridlines: secondary.gridlines,
    secondaryAxisLabels: secondary.axisLabels
  };
}

// src/pptx/render/chart-bar-point-lookups.ts
function indexChartBarPoints(series) {
  let bySeries;
  series.forEach(({ dataPoints }, seriesIndex) => {
    if (!dataPoints || dataPoints.length < 2) return;
    const indexed = /* @__PURE__ */ new Map();
    for (const point of dataPoints) {
      if (!Number.isNaN(point.idx) && !indexed.has(point.idx)) indexed.set(point.idx, point);
    }
    (bySeries ??= [])[seriesIndex] = indexed;
  });
  return bySeries;
}

// src/pptx/render/chart-cartesian-percent-stacked.ts
function categoryTotals(series, catCount) {
  return Array.from(
    { length: catCount },
    (_, ci) => series.reduce((sum, s) => sum + Math.abs(s.values[ci] ?? 0), 0)
  );
}
function buildPercentStackedBars(chartData, catCount, layout, primaryRange, sourceIndices, invertNegativeFill2) {
  const primitives = [], dataLabels = [], series = chartData.series, palette = chartData.colorPalette, showLabels = chartData.style?.hasDataLabels, barGroupWidth = layout.plotWidth / Math.max(catCount, 1), barW = stackedBarWidth(barGroupWidth, chartData.barGapWidth), barOffset = (barGroupWidth - barW) / 2, displaySeries = series.map((entry) => ({
    ...entry,
    values: sourceIndices.map((sourceIndex) => entry.values[sourceIndex] ?? 0)
  })), totals = categoryTotals(displaySeries, catCount);
  for (let ci = 0; ci < catCount; ci++) {
    let posRunning = 0, negRunning = 0;
    const catTotal = totals[ci] || 1;
    for (let si = 0; si < series.length; si++) {
      const sourceIndex = sourceIndices[ci] ?? ci, rawVal = series[si].values[sourceIndex] ?? 0, val = catTotal > 0 ? rawVal / catTotal * 100 : 0, base = val < 0 ? negRunning : posRunning;
      if (val < 0) {
        negRunning += val;
      } else {
        posRunning += val;
      }
      const segment = clipStackedSegment(base, val, primaryRange);
      if (!segment) {
        continue;
      }
      const x = layout.plotLeft + barGroupWidth * ci + barOffset, toY = (value) => valueToY2(value, primaryRange, layout.plotTop, layout.plotBottom), { start: y, size: h } = val < 0 ? stackedSegmentExtent(toY(segment.high), toY(segment.low), 0.5) : stackedSegmentExtent(toY(segment.low), toY(segment.high), 0.5), pctBaseFill = resolveDataPointFill(series[si], sourceIndex, paletteColor2(si, palette)) ?? seriesColor2(series[si], si, palette);
      primitives.push({
        kind: "rect",
        x,
        y,
        w: barW,
        h,
        fill: invertNegativeFill2(series[si], sourceIndex, rawVal, pctBaseFill),
        part: { role: "dataPoint", seriesIndex: si, pointIndex: sourceIndex },
        title: buildMarkTooltip(
          series[si].name,
          chartData.categories[sourceIndex],
          rawVal,
          series[si].numberFormat
        )
      });
      if (showLabels && Math.abs(val) > 0) {
        dataLabels.push({
          kind: "text",
          x: x + barW / 2,
          y: y + h / 2 + 3,
          text: `${Math.round(val)}%`,
          fontSize: DEFAULT_CHART_DATA_LABEL_PX,
          fill: "#ffffff",
          textAnchor: "middle",
          fontWeight: "bold",
          ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series[si], sourceIndex))
        });
      }
    }
  }
  return { primitives, dataLabels };
}

// src/pptx/render/chart-cartesian-stacked-labels.ts
function pushStackedBarLabels(chartData, series, sourceIndices, rects, layout, dataLabels) {
  for (const rect of rects) {
    const entry = rect.seriesIndex === void 0 ? void 0 : series[rect.seriesIndex];
    if (!entry || rect.pointIndex === void 0) {
      continue;
    }
    const sourceIndex = sourceIndices[rect.pointIndex] ?? rect.pointIndex, val = entry.values[sourceIndex] ?? 0, label = buildDataLabelText({ chartData, series: entry, pointIndex: sourceIndex, value: val });
    if (label === void 0) {
      continue;
    }
    const anchor = resolveBarLabelPlacement(
      chartData,
      entry,
      sourceIndex,
      { x: rect.x, y: rect.y, width: rect.w, height: rect.h },
      val,
      "vertical",
      { width: layout.svgWidth, height: layout.svgHeight },
      "ctr"
    );
    dataLabels.push({
      kind: "text",
      x: anchor.x,
      y: anchor.y,
      text: label.text,
      fontSize: DEFAULT_CHART_DATA_LABEL_PX,
      fill: label.color ?? "#334155",
      textAnchor: anchor.textAnchor,
      ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
      ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, entry, sourceIndex))
    });
  }
}

// src/pptx/render/chart-cartesian-bars.ts
function blendToWhite(color) {
  const match = /^#?([0-9a-f]{6})$/iu.exec(color.trim());
  if (!match) {
    return color;
  }
  const value = Number.parseInt(match[1], 16), mix = (channel) => Math.round(channel + (255 - channel) * 0.5), r = mix(value >> 16 & 255), g = mix(value >> 8 & 255), b = mix(value & 255);
  return `#${(r << 16 | g << 8 | b).toString(16).padStart(6, "0").toUpperCase()}`;
}
function invertNegativeFill(series, pointIndex, value, baseFill, resolvedPoint) {
  if (value >= 0) {
    return baseFill;
  }
  const point = resolvedPoint === void 0 ? series.dataPoints?.find((p) => p.idx === pointIndex) : resolvedPoint, invert = point?.invertIfNegative ?? series.invertIfNegative ?? false;
  return invert ? blendToWhite(baseFill) : baseFill;
}
function buildBars(chartData, catCount, layout, primaryRange, secondaryRange, secondaryIdx, grouping, sourceIndices) {
  const primitives = [], dataLabels = [], labelBoxes = [], series = chartData.series, palette = chartData.colorPalette, showLabels = chartData.style?.hasDataLabels, varyColorsSingle = chartData.varyColors === true && series.length === 1;
  if (grouping === "clustered") {
    const barGroupWidth = layout.plotWidth / Math.max(catCount, 1), split = secondaryRange !== void 0 && secondaryIdx.size > 0 && secondaryIdx.size < series.length, groups = split ? [
      series.map((_, i) => i).filter((i) => !secondaryIdx.has(i)),
      series.map((_, i) => i).filter((i) => secondaryIdx.has(i))
    ] : [series.map((_, i) => i)], slots = /* @__PURE__ */ new Map();
    const geometry = groups.map((members) => {
      members.forEach((si, slot) => slots.set(si, slot));
      const g = chart.clusteredBarGeometry(barGroupWidth, Math.max(members.length, 1), chartData);
      return { ...g, groupOffset: (barGroupWidth - g.clusterWidth) / 2 };
    });
    const order = groups.flat();
    const geometryOf = (si) => geometry[split && secondaryIdx.has(si) ? 1 : 0], indexedPoints = indexChartBarPoints(series);
    for (let displayIndex = 0; displayIndex < catCount; displayIndex++) {
      const sourceIndex = sourceIndices[displayIndex] ?? displayIndex;
      for (const si of order) {
        const { singleBarWidth, step, groupOffset } = geometryOf(si);
        const entry = series[si], val = entry.values[sourceIndex] ?? 0, x = layout.plotLeft + barGroupWidth * displayIndex + groupOffset + step * (slots.get(si) ?? si), activeRange = secondaryIdx.has(si) && secondaryRange ? secondaryRange : primaryRange, zeroY = valueToY2(0, activeRange, layout.plotTop, layout.plotBottom), valY = valueToY2(val, activeRange, layout.plotTop, layout.plotBottom), y = Math.min(zeroY, valY), h = Math.max(Math.abs(zeroY - valY), 1), pointIndex = indexedPoints?.[si], point = pointIndex ? pointIndex.get(sourceIndex) : entry.dataPoints?.find((item) => item.idx === sourceIndex), baseFill = point?.spPr?.fillColor ?? (varyColorsSingle ? paletteColor2(sourceIndex, palette) : entry.color ?? paletteColor2(si, palette) ?? seriesColor2(entry, si, palette));
        primitives.push({
          kind: "rect",
          x,
          y,
          w: singleBarWidth,
          h,
          fill: invertNegativeFill(entry, sourceIndex, val, baseFill, point ?? null),
          rx: 1,
          part: { role: "dataPoint", seriesIndex: si, pointIndex: sourceIndex },
          title: buildMarkTooltip(
            series[si].name,
            chartData.categories[sourceIndex],
            val,
            series[si].numberFormat
          )
        });
        if (showLabels) {
          const label = buildDataLabelText({
            chartData,
            series: series[si],
            pointIndex: sourceIndex,
            value: val
          });
          if (label !== void 0) {
            const anchor = resolveBarLabelPlacement(
              chartData,
              series[si],
              sourceIndex,
              { x, y, width: singleBarWidth, height: h },
              val,
              "vertical",
              { width: layout.svgWidth, height: layout.svgHeight }
            );
            const moved = Boolean(findPointLabel(series[si], sourceIndex)?.layout);
            const lift = calloutLabelLift(
              chartData,
              series[si],
              DEFAULT_CHART_DATA_LABEL_PX,
              moved
            );
            const text = {
              kind: "text",
              x: anchor.x,
              y: anchor.y - lift,
              text: label.text,
              fontSize: DEFAULT_CHART_DATA_LABEL_PX,
              fill: label.color ?? "#334155",
              textAnchor: anchor.textAnchor,
              ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
              ...dataLabelFontOverride(
                resolveDataLabelTextStyle(chartData, series[si], sourceIndex)
              )
            };
            dataLabels.push(text);
            labelBoxes.push(
              ...buildDataLabelDecorations(
                chartData,
                series[si],
                text,
                { x: x + singleBarWidth / 2, y: val >= 0 ? y : y + h },
                moved
              )
            );
          }
        }
      }
    }
    return { primitives: [...primitives, ...labelBoxes], dataLabels };
  }
  if (grouping === "stacked") {
    const displaySeries = series.map((entry) => ({
      ...entry,
      values: sourceIndices.map((sourceIndex) => entry.values[sourceIndex] ?? 0)
    })), rects = computeStackedBarRects(
      displaySeries,
      catCount,
      layout,
      primaryRange,
      palette,
      chartData.barGapWidth
    );
    for (const r of rects) {
      let fill = r.fill, part, title;
      if (r.seriesIndex !== void 0 && r.pointIndex !== void 0) {
        const sourcePointIndex = sourceIndices[r.pointIndex] ?? r.pointIndex;
        fill = resolveDataPointFill(series[r.seriesIndex], sourcePointIndex, r.fill) ?? r.fill;
        const value = series[r.seriesIndex].values[sourcePointIndex] ?? 0;
        fill = invertNegativeFill(series[r.seriesIndex], sourcePointIndex, value, fill);
        part = { role: "dataPoint", seriesIndex: r.seriesIndex, pointIndex: sourcePointIndex };
        title = buildMarkTooltip(
          series[r.seriesIndex].name,
          chartData.categories[sourcePointIndex],
          value,
          series[r.seriesIndex].numberFormat
        );
      }
      primitives.push({ kind: "rect", x: r.x, y: r.y, w: r.w, h: r.h, fill, rx: 1, part, title });
    }
    if (showLabels) {
      pushStackedBarLabels(chartData, series, sourceIndices, rects, layout, dataLabels);
    }
    return { primitives, dataLabels };
  }
  return buildPercentStackedBars(
    chartData,
    catCount,
    layout,
    primaryRange,
    sourceIndices,
    invertNegativeFill
  );
}
function buildBubbles(chartData, layout, range) {
  const primitives = [], dataLabels = [], labelBoxes = [], showLabels = chartData.style?.hasDataLabels, allIndices = chartData.series.flatMap((s) => s.values.map((_, i) => i)), maxXIndex = Math.max(1, ...allIndices), perSeriesX = chartData.series.map((series) => seriesXValues(chartData, series)), xDomain = buildScatterXAxisPlan(chartData, layout).range, allSizes = chartData.series.flatMap((series) => series.bubbleSizes ?? []), maxBubble = chart.maxBubbleSize(allSizes), medianRadius = chart.medianBubbleRadius(layout.plotWidth, layout.plotHeight), radiusOptions = {
    bubbleScale: chartData.bubbleOptions?.bubbleScale,
    sizeRepresents: chartData.bubbleOptions?.sizeRepresents ?? "area"
  }, showNegativeBubbles = chartData.bubbleOptions?.showNegativeBubbles === true;
  for (let si = 0; si < chartData.series.length; si++) {
    const series = chartData.series[si], c = seriesColor2(series, si, chartData.colorPalette), dots = computeScatterDots(series.values, maxXIndex, layout, range, perSeriesX[si], xDomain);
    dots.forEach((dot, vi) => {
      const size = series.bubbleSizes?.[vi];
      if (size !== void 0 && size < 0 && !showNegativeBubbles) {
        return;
      }
      const r = chart.computeBubbleRadius(size, maxBubble, medianRadius, radiusOptions), label = size !== void 0 ? `${xyMarkTooltip(series.name, perSeriesX[si]?.[vi], series.values[vi] ?? 0, series.numberFormat)}, size ${formatAxisValue2(size)}` : xyMarkTooltip(
        series.name,
        perSeriesX[si]?.[vi],
        series.values[vi] ?? 0,
        series.numberFormat
      );
      primitives.push({
        kind: "circle",
        cx: dot.cx,
        cy: dot.cy,
        r,
        fill: resolveDataPointFill(series, vi, c) ?? c,
        opacity: 0.6,
        part: { role: "dataPoint", seriesIndex: si, pointIndex: vi },
        title: label
      });
    });
    if (showLabels) {
      series.values.forEach((val, vi) => {
        const dot = dots[vi], size = series.bubbleSizes?.[vi];
        if (size !== void 0 && size < 0 && !showNegativeBubbles) {
          return;
        }
        const label = buildDataLabelText({ chartData, series, pointIndex: vi, value: val });
        if (!dot || label === void 0) {
          return;
        }
        const target = { x: dot.cx, y: dot.cy }, r = chart.computeBubbleRadius(size, maxBubble, medianRadius, radiusOptions), anchor = resolveMarkerLabelPlacement(
          chartData,
          series,
          vi,
          target,
          elementFrame(layout),
          r + 3,
          "r"
        );
        pushPointLabel(dataLabels, labelBoxes, chartData, series, vi, target, {
          kind: "text",
          x: anchor.x,
          y: anchor.y,
          text: label.text,
          fontSize: DEFAULT_CHART_DATA_LABEL_PX,
          fill: label.color ?? "#334155",
          textAnchor: anchor.textAnchor,
          ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
          ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, vi))
        });
      });
    }
  }
  return { primitives: [...primitives, ...labelBoxes], dataLabels };
}

// src/pptx/render/chart-series-line-style.ts
var DEFAULT_LINE_STROKE_WIDTH = 2.4;
function seriesLineStroke(chartData, series) {
  const strokeWidth = series.lineWidth !== void 0 ? series.lineWidth * CHART_PX_PER_PT : resolveChartStyleDefaults(chartData).seriesLineWidthPt ?? DEFAULT_LINE_STROKE_WIDTH;
  const dashArray2 = buildDashArray(series.lineDashStyle, strokeWidth);
  return { strokeWidth, ...dashArray2 ? { dashArray: dashArray2 } : {} };
}

// src/pptx/render/chart-cartesian-line-area.ts
function buildLines(chartData, catCount, layout, primaryRange, secondaryRange, secondaryIdx, sourceIndices, xPositions, stacking = "clustered") {
  const primitives = [], dataLabels = [], labelBoxes = [], showLabels = chartData.style?.hasDataLabels, isStackedMode = stacking !== "clustered", isPercent = stacking === "percentStacked", band2 = plotBand(layout), resolved = chartData.series.map((series) => {
    if (series.values.length === 0) {
      return void 0;
    }
    const rawValues = sourceIndices.map((sourceIndex) => series.values[sourceIndex] ?? 0), displayBlanks = sourceIndices.map((sourceIndex) => series.blanks?.[sourceIndex] ?? false), { values: displayValues, visible } = chart.resolveBlankDisplay(
      rawValues,
      displayBlanks,
      chartData.chartChrome?.dispBlanksAs
    );
    return { displayValues, visible };
  }), stackedPlots = isStackedMode ? chart.computeStackedSeriesPlots(
    resolved.map((entry) => entry?.displayValues ?? []),
    catCount,
    isPercent
  ) : void 0;
  for (let si = 0; si < chartData.series.length; si++) {
    const series = chartData.series[si], entry = resolved[si];
    if (!entry) {
      continue;
    }
    const { displayValues, visible } = entry, activeRange = isStackedMode ? primaryRange : secondaryIdx.has(si) && secondaryRange ? secondaryRange : primaryRange, lineStroke = seriesLineStroke(chartData, series), plotValues = stackedPlots ? stackedPlots[si].cumulative : displayValues, pts = computeLinePoints(plotValues, catCount, layout, activeRange).map((point, index) => ({
      ...point,
      x: xPositions?.[index] ?? point.x
    })), c = seriesColor2(series, si, chartData.colorPalette), seriesPart = { role: "series", seriesIndex: si }, allVisible = visible.every(Boolean);
    for (const run of allVisible ? [pts] : chart.visibleRuns(visible).map((r) => r.map((i) => pts[i]))) {
      if (!allVisible && run.length < 2) {
        continue;
      }
      primitives.push(
        ...clippedSeriesLine(
          run,
          allVisible && Boolean(series.smooth),
          { stroke: c, ...lineStroke, fill: "none", part: seriesPart },
          band2
        )
      );
    }
    pts.forEach((pt, displayIndex) => {
      if (!visible[displayIndex] || !insideBand(pt, band2)) {
        return;
      }
      const idx = sourceIndices[displayIndex] ?? displayIndex, part = { role: "dataPoint", seriesIndex: si, pointIndex: idx };
      pushMarker(
        primitives,
        series,
        idx,
        pt.x,
        pt.y,
        resolveDataPointFill(series, idx, c) ?? c,
        2.5,
        part,
        void 0,
        buildMarkTooltip(
          series.name,
          chartData.categories[idx],
          series.values[idx] ?? 0,
          series.numberFormat
        )
      );
    });
    if (showLabels) {
      const labelValues = stackedPlots ? stackedPlots[si].own : displayValues;
      labelValues.forEach((val, displayIndex) => {
        const pt = pts[displayIndex];
        if (!pt || !visible[displayIndex] || !insideBand(pt, band2)) {
          return;
        }
        if (isPercent) {
          if (val === 0) {
            return;
          }
          dataLabels.push({
            kind: "text",
            x: pt.x,
            y: pt.y - 7,
            text: `${Math.round(val)}%`,
            fontSize: DEFAULT_CHART_DATA_LABEL_PX,
            fill: "#334155",
            textAnchor: "middle",
            ...dataLabelFontOverride(
              resolveDataLabelTextStyle(
                chartData,
                series,
                sourceIndices[displayIndex] ?? displayIndex
              )
            )
          });
          return;
        }
        const pointIndex = sourceIndices[displayIndex] ?? displayIndex, label = buildDataLabelText({ chartData, series, pointIndex, value: val });
        if (label === void 0) {
          return;
        }
        const anchor = resolveMarkerLabelPlacement(
          chartData,
          series,
          pointIndex,
          pt,
          { width: layout.svgWidth, height: layout.svgHeight },
          7,
          "r"
        );
        pushPointLabel(dataLabels, labelBoxes, chartData, series, pointIndex, pt, {
          kind: "text",
          x: anchor.x,
          y: anchor.y,
          text: label.text,
          fontSize: DEFAULT_CHART_DATA_LABEL_PX,
          fill: label.color ?? "#334155",
          textAnchor: anchor.textAnchor,
          ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
          ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, pointIndex))
        });
      });
    }
  }
  return { primitives: [...primitives, ...labelBoxes], dataLabels };
}
function resolveDataTableMetrics(chartData) {
  const table = chartData.dataTable;
  if (!table) {
    return void 0;
  }
  const sizePt = resolveChartTextStyle(chartData, table.txPr)?.fontSize;
  const fontSize = sizePt !== void 0 ? chartFontPx(sizePt) : resolveChartStyleDefaults(chartData).bodyTextPx;
  return chart.chartDataTableMetrics(
    fontSize,
    chartData.series.map((s) => s.name ?? ""),
    table.showKeys !== false
  );
}
function labelsBesideTable(chartData, axis) {
  return chartData.dataTable ? [] : axis.labels;
}

// src/pptx/render/chart-data-table-render.ts
var DATA_TABLE_ROW_H = 14;
var DATA_TABLE_HEADER_H = 14;
var DATA_TABLE_KEY_W = 40;
var DATA_TABLE_PADDING = 4;
var DEFAULT_BORDER_COLOR = "#D9D9D9";
var DEFAULT_TEXT_COLOR = "#595959";
function computeDataTablePrimitives(chartData, layout, colorPalette) {
  const table = chartData.dataTable;
  const metrics = resolveDataTableMetrics(chartData);
  const categories = chartData.categories;
  const series = chartData.series;
  if (!table || !metrics || categories.length === 0 && series.length === 0) {
    return [];
  }
  const out = [];
  const showH = table.showHorzBorder !== false;
  const showV = table.showVertBorder !== false;
  const showO = table.showOutline !== false;
  const showK = table.showKeys !== false;
  const stroke = table.spPr?.strokeColor ?? DEFAULT_BORDER_COLOR;
  const strokeWidth = table.spPr?.strokeWidth ?? 1;
  const textStyle = resolveChartTextStyle(chartData, table.txPr);
  const text = {
    fontSize: metrics.fontSize,
    fill: textStyle?.color ?? DEFAULT_TEXT_COLOR,
    fontFamily: chartTextFontFamily(textStyle),
    fontStyle: textStyle?.italic ? "italic" : "normal",
    fontWeight: textStyle?.bold ? "bold" : "normal",
    dominantBaseline: "central"
  };
  const { rowH, keyW } = metrics;
  const catCount = Math.max(categories.length, 1);
  const cellW = layout.plotWidth / catCount;
  const top = layout.plotBottom;
  const bottom = top + metrics.height;
  const left = layout.plotLeft - keyW;
  const right = layout.plotLeft + layout.plotWidth;
  const line2 = (x1, y1, x2, y2) => ({
    kind: "line",
    x1,
    y1,
    x2,
    y2,
    stroke,
    strokeWidth
  });
  const label = (x, y, value, anchor) => ({
    kind: "text",
    x,
    y,
    text: value,
    textAnchor: anchor,
    ...text
  });
  if (table.spPr?.fillColor) {
    out.push({
      kind: "rect",
      x: left,
      y: top,
      w: right - left,
      h: bottom - top,
      fill: table.spPr.fillColor
    });
  }
  if (showO) {
    out.push(line2(layout.plotLeft, top, right, top));
    out.push(line2(right, top, right, bottom));
    out.push(line2(right, bottom, left, bottom));
    out.push(line2(left, bottom, left, top + rowH));
    out.push(line2(left, top + rowH, layout.plotLeft, top + rowH));
    out.push(line2(layout.plotLeft, top, layout.plotLeft, top + rowH));
  }
  categories.forEach((cat, ci) => {
    out.push(label(layout.plotLeft + ci * cellW + cellW / 2, top + rowH / 2, cat, "middle"));
    if (showV && ci > 0) {
      const x = layout.plotLeft + ci * cellW;
      out.push(line2(x, top, x, bottom));
    }
  });
  if (showV) {
    out.push(line2(layout.plotLeft, top, layout.plotLeft, bottom));
  }
  series.forEach((s, si) => {
    const rowTop = top + rowH * (si + 1);
    const cy = rowTop + rowH / 2;
    if (showH) {
      out.push(line2(left, rowTop, right, rowTop));
    }
    if (showK) {
      const swatch = Math.max(6, Math.round(metrics.fontSize * 0.55));
      out.push({
        kind: "rect",
        x: left + DATA_TABLE_PADDING,
        y: cy - swatch / 2,
        w: swatch,
        h: swatch,
        fill: seriesColor2(s, si, colorPalette)
      });
    }
    const keyInset = showK ? Math.max(6, Math.round(metrics.fontSize * 0.55)) + 3 : 0;
    out.push(label(left + DATA_TABLE_PADDING + keyInset, cy, s.name, "start"));
    categories.forEach((_cat, ci) => {
      const val = s.values[ci];
      const x = layout.plotLeft + ci * cellW + cellW / 2;
      out.push(label(x, cy, val !== void 0 ? formatAxisValue2(val) : "", "middle"));
    });
  });
  return out;
}

// src/pptx/render/chart-helper-lines.ts
function categoryX2(index, catCount, layout, options) {
  const explicit = options.xPositions?.[index];
  if (explicit !== void 0) {
    return explicit;
  }
  if (options.mode === "bar") {
    const slot = layout.plotWidth / Math.max(catCount, 1);
    return layout.plotLeft + slot * index + slot / 2;
  }
  const maxIdx = Math.max(catCount - 1, 1);
  return layout.plotLeft + index / maxIdx * layout.plotWidth;
}
function dashFor(dashStyle) {
  if (!dashStyle || dashStyle === "solid") {
    return void 0;
  }
  return dashStyle === "dot" || dashStyle === "sysDot" ? "1 2" : "4 3";
}
function computeDropLinePrimitives(chartData, layout, range, catCount, options) {
  const style = chartData.dropLines;
  if (!style) {
    return [];
  }
  const baselineY = valueToY2(range.min, range, layout.plotTop, layout.plotBottom);
  const dashArray2 = dashFor(style.dashStyle);
  const out = [];
  for (const series of chartData.series) {
    series.values.forEach((val, vi) => {
      const x = categoryX2(vi, catCount, layout, options);
      out.push({
        kind: "line",
        x1: x,
        y1: valueToY2(val, range, layout.plotTop, layout.plotBottom),
        x2: x,
        y2: baselineY,
        stroke: style.color ?? "#94a3b8",
        strokeWidth: style.width ?? 0.8,
        dashArray: dashArray2
      });
    });
  }
  return out;
}
function computeHiLowLinePrimitives(chartData, layout, range, catCount, options) {
  const style = chartData.hiLowLines;
  if (!style || chartData.series.length < 2) {
    return [];
  }
  const dashArray2 = dashFor(style.dashStyle);
  const out = [];
  for (let vi = 0; vi < catCount; vi++) {
    let high = Number.NEGATIVE_INFINITY;
    let low = Number.POSITIVE_INFINITY;
    for (const series of chartData.series) {
      const v = series.values[vi];
      if (v !== void 0) {
        high = Math.max(high, v);
        low = Math.min(low, v);
      }
    }
    if (!Number.isFinite(high) || !Number.isFinite(low)) {
      continue;
    }
    const x = categoryX2(vi, catCount, layout, options);
    out.push({
      kind: "line",
      x1: x,
      y1: valueToY2(high, range, layout.plotTop, layout.plotBottom),
      x2: x,
      y2: valueToY2(low, range, layout.plotTop, layout.plotBottom),
      stroke: style.color ?? "#334155",
      strokeWidth: style.width ?? 1,
      dashArray: dashArray2
    });
  }
  return out;
}
function computeUpDownBarPrimitives(chartData, layout, range, catCount, options) {
  const bars = chartData.upDownBars;
  if (!bars || chartData.series.length < 2) {
    return [];
  }
  const first = chartData.series[0];
  const last = chartData.series[chartData.series.length - 1];
  const slot = layout.plotWidth / Math.max(catCount, 1);
  const gapWidth = bars.gapWidth ?? 150;
  const barW = Math.max(slot / (1 + Math.max(gapWidth, 0) / 100), 1);
  const upFill = bars.upBars?.fillColor ?? "#e2e8f0";
  const downFill = bars.downBars?.fillColor ?? "#334155";
  const out = [];
  for (let vi = 0; vi < catCount; vi++) {
    const firstVal = first.values[vi];
    const lastVal = last.values[vi];
    if (firstVal === void 0 || lastVal === void 0) {
      continue;
    }
    const firstY = valueToY2(firstVal, range, layout.plotTop, layout.plotBottom);
    const lastY = valueToY2(lastVal, range, layout.plotTop, layout.plotBottom);
    const x = categoryX2(vi, catCount, layout, options) - barW / 2;
    out.push({
      kind: "rect",
      x,
      y: Math.min(firstY, lastY),
      w: barW,
      h: Math.max(Math.abs(firstY - lastY), 1),
      fill: lastVal >= firstVal ? upFill : downFill
    });
  }
  return out;
}
function computeHelperLinePrimitives(chartData, layout, range, catCount, options) {
  return [
    ...computeUpDownBarPrimitives(chartData, layout, range, catCount, options),
    ...computeDropLinePrimitives(chartData, layout, range, catCount, options),
    ...computeHiLowLinePrimitives(chartData, layout, range, catCount, options)
  ];
}
function primaryDateAxis(chartData) {
  return chartData.axes?.find((axis) => axis.axisType === "dateAx" && axis.axPos !== "t") ?? chartData.axes?.find((axis) => axis.axisType === "dateAx");
}
function serialToX(serial5, min, max, layout) {
  const ratio = max === min ? 0.5 : (serial5 - min) / (max - min);
  return layout.plotLeft + ratio * layout.plotWidth;
}
function tickLine2(x, y, axis, minor) {
  const placement = minor ? axis.minorTickMark : axis.majorTickMark;
  if (!placement || placement === "none" || isNoLine(axis.spPr)) {
    return void 0;
  }
  const length = minor ? 2.5 : 4;
  const direction = axis.axPos === "t" ? 1 : -1;
  const inward = direction * length;
  const outward = -inward;
  const [start, end] = placement === "cross" ? [-length, length] : placement === "in" ? [0, inward] : [0, outward];
  return {
    kind: "line",
    x1: x,
    y1: y + start,
    x2: x,
    y2: y + end,
    ...chartLineStyle(axis.spPr)
  };
}
function buildDateAxisPlan(chartData, layout, selectedAxis, axisY) {
  const dates = chartData.dateCategories;
  const axis = selectedAxis ?? primaryDateAxis(chartData);
  if (!dates || !axis || dates.values.length === 0) {
    return void 0;
  }
  const indexed = dates.values.map((value, index) => ({ value, index })).sort((a, b) => a.value - b.value);
  const dataMin = indexed[0]?.value ?? 0;
  const dataMax = indexed[indexed.length - 1]?.value ?? dataMin;
  const min = axis.min ?? dataMin;
  const max = axis.max ?? dataMax;
  const visible = indexed.filter(({ value }) => value >= min && value <= max);
  if (axis.orientation === "maxMin") {
    visible.reverse();
  }
  const sourceIndices = visible.map(({ index }) => index);
  const xPositions = visible.map(({ value }) => {
    const x = serialToX(value, min, max, layout);
    return axis.orientation === "maxMin" ? layout.plotLeft + layout.plotWidth - (x - layout.plotLeft) : x;
  });
  const unit = axis.majorTimeUnit ?? axis.baseTimeUnit ?? "days";
  const ticks = chart.calendarTicks(
    min,
    max,
    dates.date1904 ?? false,
    unit,
    Math.max(1, axis.majorUnit ?? 1)
  );
  const y = axisY ?? (axis.axPos === "t" ? layout.plotTop : layout.plotBottom);
  const offset = 4 + 8 * ((axis.labelOffset ?? 100) / 100);
  const labelsAbove = axis.tickLblPos === "high" || axis.tickLblPos !== "low" && axis.axPos === "t";
  const labelY = axis.tickLblPos === "high" ? layout.plotTop : axis.tickLblPos === "low" ? layout.plotBottom : y;
  const labelSkip = Math.max(1, axis.tickLabelSkip ?? 1);
  const labels = axis.deleted || axis.tickLblPos === "none" ? [] : ticks.flatMap((serial5, index) => {
    if (index % labelSkip !== 0) {
      return [];
    }
    let x = serialToX(serial5, min, max, layout);
    if (axis.orientation === "maxMin") {
      x = layout.plotLeft + layout.plotWidth - (x - layout.plotLeft);
    }
    return [
      {
        kind: "text",
        x,
        y: labelsAbove ? labelY - offset : labelY + offset,
        text: chart.formatDate(
          chart.excelSerialToDate(serial5, dates.date1904),
          unit,
          axis.numFmt?.formatCode ?? dates.formatCode
        ),
        ...chartAxisTextStyle(axis),
        textAnchor: "middle"
      }
    ];
  });
  const tickMarks = axis.deleted ? [] : ticks.flatMap((serial5, index) => {
    if (index % Math.max(1, axis.tickMarkSkip ?? 1) !== 0) {
      return [];
    }
    let x = serialToX(serial5, min, max, layout);
    if (axis.orientation === "maxMin") {
      x = layout.plotLeft + layout.plotWidth - (x - layout.plotLeft);
    }
    const line2 = tickLine2(x, y, axis, false);
    return line2 ? [line2] : [];
  });
  if (!axis.deleted && axis.spPr && !isNoLine(axis.spPr)) {
    tickMarks.unshift({
      kind: "line",
      x1: layout.plotLeft,
      y1: y,
      x2: layout.plotRight,
      y2: y,
      ...chartLineStyle(axis.spPr),
      ...axis.axisId !== void 0 ? { axisLine: axis.axisId } : {}
    });
  }
  if (!axis.deleted && axis.minorTickMark && axis.minorTickMark !== "none") {
    const minorUnit = axis.minorTimeUnit ?? axis.baseTimeUnit ?? unit;
    for (const serial5 of chart.calendarTicks(
      min,
      max,
      dates.date1904 ?? false,
      minorUnit,
      Math.max(1, axis.minorUnit ?? 1)
    )) {
      let x = serialToX(serial5, min, max, layout);
      if (axis.orientation === "maxMin") {
        x = layout.plotLeft + layout.plotWidth - (x - layout.plotLeft);
      }
      const line2 = tickLine2(x, y, axis, true);
      if (line2) {
        tickMarks.push(line2);
      }
    }
  }
  return { sourceIndices, xPositions, labels, tickMarks };
}

// src/pptx/render/chart-horizontal-axis.ts
function buildCartesianHorizontalAxis(chartData, categoryLabels, layout, kind, primaryRange, secondaryRange) {
  let catAxisStyle = kind === "line" || kind === "area" || kind === "scatter" || kind === "bubble" ? "line" : "bar";
  const horizontalAxes = chartData.axes?.filter(
    (axis) => axis.axisType === "catAx" || axis.axisType === "dateAx"
  );
  const primaryAxis = horizontalAxes?.find((axis) => axis.axPos !== "t") ?? horizontalAxes?.[0];
  const secondaryAxis = horizontalAxes?.find((axis) => axis.axPos === "t" && axis !== primaryAxis);
  const linkedValueAxis = (axis) => chartData.axes?.find(
    (candidate) => candidate.axisType === "valAx" && candidate.axisId === axis?.crossAxisId
  );
  const primaryValueAxis2 = linkedValueAxis(primaryAxis);
  if (primaryValueAxis2?.crossBetween === "between") {
    catAxisStyle = "bar";
  } else if (primaryValueAxis2?.crossBetween === "midCat") {
    catAxisStyle = "line";
  }
  const rangeAndY = (axis) => {
    const valueAxis = linkedValueAxis(axis);
    const range = valueAxis?.axPos === "r" && secondaryRange ? secondaryRange : primaryRange;
    return horizontalAxisY(valueAxis, range, layout, axis?.axPos === "t" ? "top" : "bottom");
  };
  const supportsDateScale = kind === "line" || kind === "area" || kind === "combo" || kind === "stock";
  const datePlan = supportsDateScale && primaryAxis?.axisType === "dateAx" ? buildDateAxisPlan(chartData, layout, primaryAxis, rangeAndY(primaryAxis)) : void 0;
  const categoryPlan = kind === "scatter" || kind === "bubble" || datePlan ? void 0 : buildCategoryAxisPlan(
    categoryLabels,
    layout,
    catAxisStyle,
    chartData.axes,
    primaryAxis,
    rangeAndY(primaryAxis),
    chartData.categoryLevels
  );
  const secondaryPlan = secondaryAxis ? secondaryAxis.axisType === "dateAx" ? buildDateAxisPlan(chartData, layout, secondaryAxis, rangeAndY(secondaryAxis)) : buildCategoryAxisPlan(
    categoryLabels,
    layout,
    linkedValueAxis(secondaryAxis)?.crossBetween === "between" ? "bar" : "line",
    chartData.axes,
    secondaryAxis,
    rangeAndY(secondaryAxis),
    chartData.categoryLevels
  ) : void 0;
  const sourceIndices = datePlan?.sourceIndices ?? categoryPlan?.sourceIndices ?? categoryLabels.map((_label, index) => index);
  return {
    catAxisStyle,
    sourceIndices,
    xPositions: datePlan?.xPositions ?? categoryPlan?.sourceIndices.map(
      (_sourceIndex, displayIndex) => categoryX(displayIndex, categoryPlan.sourceIndices.length, layout, catAxisStyle)
    ),
    labels: [
      ...datePlan?.labels ?? categoryPlan?.labels ?? buildCategoryLabels(categoryLabels, layout, catAxisStyle),
      ...secondaryPlan?.labels ?? []
    ],
    tickMarks: [
      ...datePlan?.tickMarks ?? categoryPlan?.tickMarks ?? [],
      ...secondaryPlan?.tickMarks ?? []
    ],
    displayChartData: datePlan || categoryPlan ? chartDataInCategoryOrder(chartData, sourceIndices) : chartData
  };
}

// src/pptx/render/chart-horizontal-bars-helpers.ts
function valueToX(val, range, leftX, rightX) {
  const usable = rightX - leftX;
  let ratio;
  if (range.logScale && range.logBase) {
    const base = range.logBase, clampedVal = Math.max(val, range.min), logVal = Math.log(clampedVal) / Math.log(base), logMin = Math.log(range.min) / Math.log(base);
    ratio = (logVal - logMin) / range.span;
  } else {
    ratio = (val - range.min) / range.span;
  }
  return range.reverseOrder ? rightX - ratio * usable : leftX + ratio * usable;
}
function buildTransposedValueAxis(range, layout, axis, showMajorGridlines = true, labelsAtTop = false) {
  const gridlines = [], axisLabels = [], drawGridlines = showMajorGridlines && !isNoLine(axis?.majorGridlinesSpPr);
  for (const val of axisTickValues(range)) {
    const x = valueToX(val, range, layout.plotLeft, layout.plotRight);
    if (drawGridlines) {
      gridlines.push(
        buildVerticalStyledGridline(
          x,
          layout,
          axis?.majorGridlinesSpPr,
          GRIDLINE_COLOR3,
          1,
          void 0)
      );
    }
    axisLabels.push({
      kind: "text",
      x,
      y: labelsAtTop ? layout.plotTop - 6 : layout.plotBottom + 12,
      text: formatAxisValue2(val),
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: AXIS_LABEL_COLOR,
      textAnchor: "middle"
    });
  }
  return { gridlines, axisLabels };
}
function buildSideCategoryLabels(categoryLabels, layout, reversed = false) {
  const catCount = Math.max(categoryLabels.length, 1), band2 = layout.plotHeight / catCount;
  return categoryLabels.map((label, i) => ({
    kind: "text",
    x: layout.plotLeft - 4,
    y: reversed ? layout.plotTop + band2 * (i + 0.5) : layout.plotBottom - band2 * (i + 0.5),
    text: label,
    fontSize: DEFAULT_CHART_TEXT_PX,
    fill: AXIS_LABEL_COLOR,
    textAnchor: "end",
    dominantBaseline: "central"
  }));
}
function widestCategoryLabelWidth(categoryLabels, fontSize) {
  return categoryLabels.reduce(
    (max, label) => Math.max(max, chunkJUW2EXXO_cjs.estimateTextWidth(label, fontSize)),
    0
  );
}
function categoryTotals2(series, catCount) {
  return Array.from(
    { length: catCount },
    (_, ci) => series.reduce((sum, s) => sum + Math.abs(s.values[ci] ?? 0), 0)
  );
}
function barFill(chartData, series, seriesIndex, pointIndex) {
  const palette = chartData.colorPalette;
  if (chartData.varyColors === true && chartData.series.length === 1) {
    return resolveVaryColorFill(series, pointIndex, paletteColor2(pointIndex, palette));
  }
  return resolveDataPointFill(series, pointIndex, paletteColor2(seriesIndex, palette)) ?? seriesColor2(series, seriesIndex, palette);
}

// src/pptx/render/chart-horizontal-bars.ts
function buildHorizontalBarViewModel(element, chartData, categoryLabels) {
  const reversed = isPrimaryCategoryAxisReversed(chartData.axes), valueLabelsAtTop = primaryValueLabelsAtCategoryHighEnd(chartData.axes), layout = computePlotLayout(element.width, element.height, chartData, true, {
    leftCategoryLabelWidth: widestCategoryLabelWidth(categoryLabels, DEFAULT_CHART_TEXT_PX),
    categoryAxisAtTop: valueLabelsAtTop
  }), rowY = (top, height) => reversed ? top : layout.plotTop + layout.plotBottom - top - height, catCount = Math.max(categoryLabels.length, 1), series = chartData.series, grouping = chartData.grouping ?? "clustered", isStacked = grouping === "stacked" || grouping === "percentStacked", isPercent = grouping === "percentStacked", valueAxis = chunkJKGLWPHS_cjs.primaryValueAxis(chartData.axes), range = isStacked ? chart.computeStackedValueRangeForAxis(series, catCount, valueAxis, isPercent, layout.plotWidth) : chart.computeValueRangeForChart(series, chartData.axes, layout.plotWidth), { gridlines, axisLabels } = buildTransposedValueAxis(
    range,
    layout,
    valueAxis,
    chunkJKGLWPHS_cjs.shouldRenderMajorGridlines(chartData),
    valueLabelsAtTop
  ), zeroX = valueToX(0, range, layout.plotLeft, layout.plotRight), zeroLine = range.min < 0 && range.max > 0 ? {
    kind: "line",
    x1: zeroX,
    y1: layout.plotTop,
    x2: zeroX,
    y2: layout.plotBottom,
    stroke: ZERO_LINE_COLOR,
    strokeWidth: 1
  } : void 0, primitives = [], dataLabels = [], showLabels = chartData.style?.hasDataLabels, band2 = layout.plotHeight / catCount;
  if (!isStacked) {
    const seriesCount = Math.max(series.length, 1), {
      singleBarWidth: singleBarHeight,
      step,
      clusterWidth: clusterHeight
    } = chart.clusteredBarGeometry(band2, seriesCount, chartData), groupOffset = (band2 - clusterHeight) / 2;
    for (let ci = 0; ci < catCount; ci++) {
      for (let si = 0; si < series.length; si++) {
        const val = series[si].values[ci] ?? 0, y = rowY(layout.plotTop + band2 * ci + groupOffset + step * si, singleBarHeight), valX = valueToX(val, range, layout.plotLeft, layout.plotRight), x = Math.min(zeroX, valX), w = Math.max(Math.abs(valX - zeroX), 1);
        primitives.push({
          kind: "rect",
          x,
          y,
          w,
          h: singleBarHeight,
          fill: barFill(chartData, series[si], si, ci),
          rx: 1,
          part: { role: "dataPoint", seriesIndex: si, pointIndex: ci },
          title: buildMarkTooltip(
            series[si].name,
            categoryLabels[ci],
            val,
            series[si].numberFormat
          )
        });
        if (showLabels) {
          const anchor = resolveBarLabelPlacement(
            chartData,
            series[si],
            ci,
            { x, y, width: w, height: singleBarHeight },
            val,
            "horizontal",
            { width: layout.svgWidth, height: layout.svgHeight }
          );
          dataLabels.push({
            kind: "text",
            x: anchor.x,
            y: anchor.y,
            text: formatAxisValue2(val, series[si].numberFormat),
            fontSize: DEFAULT_CHART_DATA_LABEL_PX,
            fill: "#334155",
            textAnchor: anchor.textAnchor,
            dominantBaseline: "central",
            ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series[si], ci))
          });
        }
      }
    }
  } else {
    const totals = isPercent ? categoryTotals2(series, catCount) : [], barH = stackedBarWidth(band2, chartData.barGapWidth), barOffset = (band2 - barH) / 2;
    for (let ci = 0; ci < catCount; ci++) {
      let posRunning = 0, negRunning = 0;
      const catTotal = isPercent ? totals[ci] || 1 : 1;
      for (let si = 0; si < series.length; si++) {
        const rawVal = series[si].values[ci] ?? 0, val = isPercent ? rawVal / catTotal * 100 : rawVal;
        if (val === 0) {
          continue;
        }
        const isNeg = val < 0, base = isNeg ? negRunning : posRunning;
        if (isNeg) {
          negRunning += val;
        } else {
          posRunning += val;
        }
        const segment = clipStackedSegment(base, val, range);
        if (!segment) {
          continue;
        }
        const y = rowY(layout.plotTop + band2 * ci + barOffset, barH), { start: x, size: w } = stackedSegmentExtent(
          valueToX(isNeg ? segment.high : segment.low, range, layout.plotLeft, layout.plotRight),
          valueToX(isNeg ? segment.low : segment.high, range, layout.plotLeft, layout.plotRight),
          0.5
        );
        primitives.push({
          kind: "rect",
          x,
          y,
          w,
          h: barH,
          fill: barFill(chartData, series[si], si, ci),
          rx: 1,
          part: { role: "dataPoint", seriesIndex: si, pointIndex: ci },
          title: buildMarkTooltip(
            series[si].name,
            categoryLabels[ci],
            rawVal,
            series[si].numberFormat
          )
        });
        if (showLabels && Math.abs(val) > 0) {
          if (isPercent) {
            dataLabels.push({
              kind: "text",
              x: x + w / 2,
              y: y + barH / 2,
              text: `${Math.round(val)}%`,
              fontSize: DEFAULT_CHART_DATA_LABEL_PX,
              fill: "#ffffff",
              textAnchor: "middle",
              dominantBaseline: "central",
              fontWeight: "bold",
              ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series[si], ci))
            });
          } else {
            const anchor = resolveBarLabelPlacement(
              chartData,
              series[si],
              ci,
              { x, y, width: w, height: barH },
              rawVal,
              "horizontal",
              { width: layout.svgWidth, height: layout.svgHeight },
              // A stacked segment's label is centred unless c:dLblPos says otherwise.
              "ctr"
            );
            dataLabels.push({
              kind: "text",
              x: anchor.x,
              y: anchor.y,
              text: formatAxisValue2(rawVal, series[si].numberFormat),
              fontSize: DEFAULT_CHART_DATA_LABEL_PX,
              fill: "#334155",
              textAnchor: anchor.textAnchor,
              dominantBaseline: "central",
              ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series[si], ci))
            });
          }
        }
      }
    }
  }
  const legendPos = chartData.style?.legendPosition ?? "b", { legend, legendX, legendY, legendAnchor } = buildLegend(
    series,
    chartData.colorPalette,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop
  );
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title: resolveChartTitleText(chartData),
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines,
    axisLabels,
    zeroLine,
    categoryLabels: buildSideCategoryLabels(categoryLabels, layout, reversed),
    primitives,
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor
  };
}

// src/pptx/render/chart-cartesian.ts
function buildCartesianViewModel(element, chartData, categoryLabels, kind) {
  if (kind === "bar" && chartData.barDirection === "bar") {
    return buildHorizontalBarViewModel(element, chartData, categoryLabels);
  }
  const seriesCount = chartData.series.length;
  const layoutOpts = {
    ...computeLayoutOptions(chartData.axes, chartData.dataTable, seriesCount),
    valueLabelsAtRight: primaryValueLabelsAtCategoryHighEnd(chartData.axes)
  };
  const layout = computePlotLayout(element.width, element.height, chartData, true, layoutOpts);
  const catCount = Math.max(categoryLabels.length, 1);
  const isStacked = (kind === "bar" || kind === "line" || kind === "area") && (chartData.grouping === "stacked" || chartData.grouping === "percentStacked");
  const isPercent = isStacked && chartData.grouping === "percentStacked";
  const { secondary } = splitSeriesByAxis(chartData.series, chartData.axes);
  const secondaryIdx = new Set(secondary.map((e) => e.index));
  const useSecondary = !isStacked && secondaryIdx.size > 0;
  const primaryPlotSeries = useSecondary ? chartData.series.filter((_s, i) => !secondaryIdx.has(i)) : chartData.series;
  const secondaryPlotSeries = useSecondary ? chartData.series.filter((_s, i) => secondaryIdx.has(i)) : [];
  const primaryRange = isStacked ? chart.computeStackedValueRangeForAxis(
    chartData.series,
    catCount,
    chunkJKGLWPHS_cjs.primaryValueAxis(chartData.axes),
    isPercent,
    layout.autoPlotHeight
  ) : chart.computeValueRangeForChart(
    primaryPlotSeries.length > 0 ? primaryPlotSeries : chartData.series,
    chartData.axes,
    layout.autoPlotHeight
  );
  const secondaryRange = useSecondary && secondaryPlotSeries.length > 0 ? chart.computeValueRangeForAxis(
    secondaryPlotSeries,
    chartData.axes?.find((axis) => axis.axisType === "valAx" && axis.axPos === "r"),
    layout.autoPlotHeight
  ) : void 0;
  const axisRes = buildCartesianAxes(chartData, layout, primaryRange, secondaryRange, catCount);
  const scatterXAxis = kind === "scatter" || kind === "bubble" ? buildScatterXAxisPlan(chartData, layout) : void 0;
  const zeroLine = primaryRange.logScale ? void 0 : buildZeroLine(primaryRange, layout);
  const horizontalAxis = buildCartesianHorizontalAxis(
    chartData,
    categoryLabels,
    layout,
    kind,
    primaryRange,
    secondaryRange
  );
  const { catAxisStyle, sourceIndices, displayChartData } = horizontalAxis;
  const legendPos = chartData.style?.legendPosition ?? "b";
  const { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop,
    resolveLegendSwatchKind(kind)
  );
  let plot;
  if (kind === "bar") {
    plot = buildBars(
      chartData,
      catCount,
      layout,
      primaryRange,
      secondaryRange,
      secondaryIdx,
      isStacked ? isPercent ? "percentStacked" : "stacked" : "clustered",
      sourceIndices
    );
  } else if (kind === "line") {
    plot = buildLines(
      chartData,
      catCount,
      layout,
      primaryRange,
      secondaryRange,
      secondaryIdx,
      sourceIndices,
      horizontalAxis.xPositions,
      isStacked ? isPercent ? "percentStacked" : "stacked" : "clustered"
    );
  } else if (kind === "area") {
    plot = buildAreas(
      chartData,
      catCount,
      layout,
      primaryRange,
      sourceIndices,
      horizontalAxis.xPositions,
      isStacked ? isPercent ? "percentStacked" : "stacked" : "clustered"
    );
  } else if (kind === "scatter") {
    plot = buildScatter(chartData, layout, primaryRange);
  } else {
    plot = buildBubbles(chartData, layout, primaryRange);
  }
  const helperLines = kind === "line" || kind === "area" ? computeHelperLinePrimitives(chartData, layout, primaryRange, catCount, {
    mode: "line",
    xPositions: horizontalAxis.xPositions
  }) : [];
  const primitives = [
    ...helperLines,
    ...plot.primitives,
    ...horizontalAxis.tickMarks
  ];
  const overlays = [
    ...computeTrendlinePrimitives(
      displayChartData,
      catCount,
      layout,
      primaryRange,
      catAxisStyle,
      chartData.colorPalette
    ),
    ...computeErrorBarPrimitives(displayChartData, catCount, layout, primaryRange, catAxisStyle, {
      scatterXRange: scatterXAxis?.range
    }),
    ...computeAxisTitlePrimitives(chartData, layout)
  ];
  const dataTablePrims = computeDataTablePrimitives(
    displayChartData,
    layout,
    chartData.colorPalette
  );
  primitives.push(...overlays, ...dataTablePrims);
  const title = resolveChartTitleText(chartData);
  const valueDrag = isStacked ? void 0 : {
    range: primaryRange,
    secondaryRange,
    secondarySeriesIndexes: useSecondary ? [...secondaryIdx] : void 0,
    plotTop: layout.plotTop,
    plotBottom: layout.plotBottom
  };
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines: scatterXAxis?.range ? [...axisRes.gridlines, ...scatterXAxis.gridlines] : axisRes.gridlines,
    axisLabels: axisRes.axisLabels,
    zeroLine,
    categoryLabels: scatterXAxis?.range ? scatterXAxis.labels : horizontalAxis.labels,
    primitives,
    dataLabels: plot.dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor,
    secondaryGridlines: axisRes.secondaryGridlines,
    secondaryAxisLabels: axisRes.secondaryAxisLabels,
    overlays: overlays.length > 0 ? overlays : void 0,
    dataTable: dataTablePrims.length > 0 ? dataTablePrims : void 0,
    valueDrag
  };
}

// src/pptx/render/chart-stock-close-label.ts
function buildStockCloseLabel(chartData, closeSeries, sourceIndex, close, x, closeY, frame) {
  const label = buildDataLabelText({
    chartData,
    series: closeSeries,
    pointIndex: sourceIndex,
    value: close
  });
  if (label === void 0) {
    return void 0;
  }
  const anchor = resolveMarkerLabelPlacement(
    chartData,
    closeSeries,
    sourceIndex,
    { x, y: closeY },
    frame,
    6,
    "r"
  );
  return {
    kind: "text",
    x: anchor.x,
    y: anchor.y,
    text: label.text,
    fontSize: DEFAULT_CHART_DATA_LABEL_PX,
    fill: label.color ?? "#334155",
    textAnchor: anchor.textAnchor,
    ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
    ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, closeSeries, sourceIndex))
  };
}

// src/pptx/render/chart-stock-candles.ts
function computeStockCandlePrimitives(seriesSet, chartData, layout, range, catCount, sourceIndices, xPositions) {
  const { open, high, low, close, closeIndex } = seriesSet;
  const primitives = [];
  const barGroupWidth = layout.plotWidth / Math.max(catCount, 1);
  const wickColor = chartData.hiLowLines?.color ?? chart.STOCK_DEFAULT_WICK_COLOR;
  const wickWidth = chartData.hiLowLines?.width ?? 1;
  const closeColor = seriesColor(
    close,
    closeIndex,
    chartData.style?.styleId,
    chartData.colorPalette
  );
  const upDownBars = chartData.upDownBars;
  for (let displayIndex = 0; displayIndex < catCount; displayIndex++) {
    const sourceIndex = sourceIndices[displayIndex] ?? displayIndex;
    const candle = chart.stockCandle({
      x: xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2,
      band: barGroupWidth,
      high: high.values[sourceIndex],
      low: low.values[sourceIndex],
      close: close.values[sourceIndex],
      open: open?.values[sourceIndex],
      hasOpen: open !== void 0,
      y: (value) => valueToY2(value, range, layout.plotTop, layout.plotBottom)
    });
    if (!candle) {
      continue;
    }
    primitives.push({
      kind: "line",
      x1: candle.wick.x,
      y1: candle.wick.y1,
      x2: candle.wick.x,
      y2: candle.wick.y2,
      stroke: wickColor,
      strokeWidth: wickWidth
    });
    if (candle.body) {
      const barProps = candle.body.up ? upDownBars?.upBars : upDownBars?.downBars;
      primitives.push({
        kind: "rect",
        x: candle.body.x,
        y: candle.body.y,
        w: candle.body.w,
        h: candle.body.h,
        fill: barProps?.fillColor ?? (candle.body.up ? chart.STOCK_DEFAULT_UP_FILL : chart.STOCK_DEFAULT_DOWN_FILL),
        part: { role: "dataPoint", seriesIndex: closeIndex, pointIndex: sourceIndex }
      });
    } else if (candle.tick) {
      primitives.push({
        kind: "line",
        x1: candle.tick.x1,
        y1: candle.tick.y,
        x2: candle.tick.x2,
        y2: candle.tick.y,
        stroke: closeColor,
        strokeWidth: chart.STOCK_TICK_WIDTH
      });
    }
  }
  return primitives;
}
function findComboStockSeries(series) {
  return series.map((s, index) => ({ series: s, index })).filter((entry) => entry.series.seriesChartType === "stock");
}
function computeComboStockOverlay(stockEntries, chartData, layout, range, catCount, sourceIndices, xPositions) {
  if (stockEntries.length < 3) {
    return { primitives: [], dataLabels: [] };
  }
  const hasFour = stockEntries.length >= 4;
  const open = hasFour ? stockEntries[0].series : void 0;
  const high = stockEntries[hasFour ? 1 : 0].series;
  const low = stockEntries[hasFour ? 2 : 1].series;
  const closeEntry = stockEntries[stockEntries.length - 1];
  const primitives = computeStockCandlePrimitives(
    { open, high, low, close: closeEntry.series, closeIndex: closeEntry.index },
    chartData,
    layout,
    range,
    catCount,
    sourceIndices,
    xPositions
  );
  const dataLabels = [];
  if (chartData.style?.hasDataLabels) {
    const barGroupWidth = layout.plotWidth / Math.max(catCount, 1);
    for (let displayIndex = 0; displayIndex < catCount; displayIndex++) {
      const sourceIndex = sourceIndices[displayIndex] ?? displayIndex;
      const close = closeEntry.series.values[sourceIndex];
      if (close === void 0) {
        continue;
      }
      const cx = xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2;
      const closeY = valueToY2(close, range, layout.plotTop, layout.plotBottom);
      const label = buildStockCloseLabel(
        chartData,
        closeEntry.series,
        sourceIndex,
        close,
        cx,
        closeY,
        {
          width: layout.svgWidth,
          height: layout.svgHeight
        }
      );
      if (label) {
        dataLabels.push(label);
      }
    }
  }
  return { primitives, dataLabels };
}

// src/pptx/render/chart-combo-series.ts
function comboDataLabel(chartData, series, pointIndex, value, anchor) {
  const label = buildDataLabelText({ chartData, series, pointIndex, value });
  if (label === void 0) {
    return void 0;
  }
  return {
    kind: "text",
    x: anchor.x,
    y: anchor.y,
    text: label.text,
    fontSize: DEFAULT_CHART_DATA_LABEL_PX,
    fill: label.color ?? "#334155",
    textAnchor: anchor.textAnchor,
    ...anchor.dominantBaseline ? { dominantBaseline: anchor.dominantBaseline } : {},
    ...dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, pointIndex))
  };
}
function appendLineSeries(series, seriesIndex, chartData, layout, range, barGroupWidth, sourceIndices, primitives, dataLabels, xPositions) {
  if (series.values.length === 0) {
    return;
  }
  const fill = seriesColor2(series, seriesIndex, chartData.colorPalette);
  const { values, visible } = chart.resolveBlankDisplay(
    sourceIndices.map((sourceIndex) => series.values[sourceIndex] ?? 0),
    sourceIndices.map((sourceIndex) => series.blanks?.[sourceIndex] ?? false),
    chartData.chartChrome?.dispBlanksAs
  );
  const points = sourceIndices.map((sourceIndex, displayIndex) => {
    const value = values[displayIndex] ?? 0;
    return {
      x: xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2,
      y: valueToY2(value, range, layout.plotTop, layout.plotBottom),
      sourceIndex,
      value
    };
  });
  const shown = points.filter((_point, displayIndex) => visible[displayIndex]);
  if (!series.lineNoFill) {
    const allVisible = visible.every(Boolean);
    for (const run of allVisible ? [points] : chart.visibleRuns(visible).map((indices) => indices.map((index) => points[index]))) {
      if (!allVisible && run.length < 2) {
        continue;
      }
      primitives.push({
        kind: "polyline",
        points: run.map((point) => `${point.x.toFixed(2)},${point.y.toFixed(2)}`).join(" "),
        stroke: fill,
        fill: "none",
        ...seriesLineStroke(chartData, series)
      });
    }
  }
  for (const point of shown) {
    pushMarker(primitives, series, point.sourceIndex, point.x, point.y, fill, 2.5, {
      role: "dataPoint",
      seriesIndex,
      pointIndex: point.sourceIndex
    });
  }
  if (!chartData.style?.hasDataLabels) {
    return;
  }
  shown.forEach((point) => {
    const anchor = resolveMarkerLabelPlacement(
      chartData,
      series,
      point.sourceIndex,
      point,
      { width: layout.svgWidth, height: layout.svgHeight },
      7
    );
    const label = comboDataLabel(chartData, series, point.sourceIndex, point.value, anchor);
    if (label) {
      dataLabels.push(label);
    }
  });
}
function appendAreaSeries(series, seriesIndex, chartData, layout, range, barGroupWidth, sourceIndices, primitives, dataLabels, xPositions) {
  if (series.values.length === 0) {
    return;
  }
  const fill = seriesColor2(series, seriesIndex, chartData.colorPalette);
  const baselineY = valueToY2(0, range, layout.plotTop, layout.plotBottom);
  const points = sourceIndices.map((sourceIndex, displayIndex) => {
    const value = series.values[sourceIndex] ?? 0;
    return {
      x: xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2,
      y: valueToY2(value, range, layout.plotTop, layout.plotBottom),
      sourceIndex,
      value
    };
  });
  const firstPt = points[0];
  const lastPt = points[points.length - 1];
  const lineStr = points.map((point) => `${point.x.toFixed(2)},${point.y.toFixed(2)}`).join(" ");
  if (firstPt && lastPt) {
    primitives.push({
      kind: "polyline",
      points: `${firstPt.x.toFixed(2)},${baselineY.toFixed(2)} ${lineStr} ${lastPt.x.toFixed(2)},${baselineY.toFixed(2)}`,
      stroke: "none",
      strokeWidth: 0,
      fill,
      opacity: 0.25,
      part: { role: "series", seriesIndex }
    });
  }
  primitives.push({
    kind: "polyline",
    points: lineStr,
    stroke: fill,
    strokeWidth: 2,
    fill: "none",
    part: { role: "series", seriesIndex }
  });
  primitives.push(
    ...points.map(
      (point) => ({
        kind: "circle",
        cx: point.x,
        cy: point.y,
        r: 2.5,
        fill,
        part: { role: "dataPoint", seriesIndex, pointIndex: point.sourceIndex }
      })
    )
  );
  if (!chartData.style?.hasDataLabels) {
    return;
  }
  points.forEach((point) => {
    const anchor = resolveMarkerLabelPlacement(
      chartData,
      series,
      point.sourceIndex,
      point,
      { width: layout.svgWidth, height: layout.svgHeight },
      7
    );
    const label = comboDataLabel(chartData, series, point.sourceIndex, point.value, anchor);
    if (label) {
      dataLabels.push(label);
    }
  });
}

// src/pptx/render/chart-combo-classify.ts
function classifyComboSeries(series, index) {
  const type = series.seriesChartType;
  if (type === "bar" || type === "bar3D") {
    return "bar";
  }
  if (type === "area" || type === "area3D") {
    return "area";
  }
  if (type === void 0) {
    return index === 0 ? "bar" : "line";
  }
  return "line";
}
function groupComboSeriesIndices(series) {
  const barIndices = [];
  const lineIndices = [];
  const areaIndices = [];
  series.forEach((entry, index) => {
    const kind = classifyComboSeries(entry, index);
    const target = kind === "bar" ? barIndices : kind === "area" ? areaIndices : lineIndices;
    target.push(index);
  });
  return { barIndices, lineIndices, areaIndices };
}
function computeComboBarCluster(barIndices, chartData, catCount, layout, primaryRange, secondaryRange, secondaryIndexes, sourceIndices, xPositions) {
  if (barIndices.length === 0) {
    return [];
  }
  const seriesCount = barIndices.length, barGroupWidth = layout.plotWidth / Math.max(catCount, 1), { singleBarWidth, step, clusterWidth } = chart.clusteredBarGeometry(
    barGroupWidth,
    seriesCount,
    chartData
  ), rects = [];
  for (let displayIndex = 0; displayIndex < catCount; displayIndex++) {
    const sourceIndex = sourceIndices[displayIndex] ?? displayIndex, center = xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2, clusterLeft = center - clusterWidth / 2;
    barIndices.forEach((originalIndex, si) => {
      const series = chartData.series[originalIndex], value = series.values[sourceIndex] ?? 0, range = secondaryIndexes.has(originalIndex) && secondaryRange ? secondaryRange : primaryRange, zeroY = valueToY2(0, range, layout.plotTop, layout.plotBottom), valY = valueToY2(value, range, layout.plotTop, layout.plotBottom), part = {
        role: "dataPoint",
        seriesIndex: originalIndex,
        pointIndex: sourceIndex
      };
      rects.push({
        kind: "rect",
        x: clusterLeft + step * si,
        y: Math.min(zeroY, valY),
        w: singleBarWidth,
        h: Math.max(Math.abs(zeroY - valY), 1),
        fill: seriesColor2(series, originalIndex, chartData.colorPalette),
        rx: 1,
        part
      });
    });
  }
  return rects;
}
function appendComboBarClusterLabels(barIndices, chartData, layout, catCount, primaryRange, secondaryRange, secondaryIndexes, sourceIndices, labels, xPositions) {
  if (!chartData.style?.hasDataLabels || barIndices.length === 0) {
    return;
  }
  const seriesCount = barIndices.length, barGroupWidth = layout.plotWidth / Math.max(catCount, 1), { singleBarWidth, step, clusterWidth } = chart.clusteredBarGeometry(
    barGroupWidth,
    seriesCount,
    chartData
  );
  for (let displayIndex = 0; displayIndex < catCount; displayIndex++) {
    const sourceIndex = sourceIndices[displayIndex] ?? displayIndex, center = xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2, clusterLeft = center - clusterWidth / 2;
    barIndices.forEach((originalIndex, si) => {
      const series = chartData.series[originalIndex], value = series.values[sourceIndex] ?? 0, range = secondaryIndexes.has(originalIndex) && secondaryRange ? secondaryRange : primaryRange, zeroY = valueToY2(0, range, layout.plotTop, layout.plotBottom), valY = valueToY2(value, range, layout.plotTop, layout.plotBottom), x = clusterLeft + step * si, barY = Math.min(zeroY, valY), barH = Math.max(Math.abs(zeroY - valY), 1), anchor = resolveBarLabelPlacement(
        chartData,
        series,
        sourceIndex,
        { x, y: barY, width: singleBarWidth, height: barH },
        value,
        "vertical",
        { width: layout.svgWidth, height: layout.svgHeight }
      );
      const label = comboDataLabel(chartData, series, sourceIndex, value, anchor);
      if (label) {
        labels.push(label);
      }
    });
  }
}

// src/pptx/render/chart-combo.ts
function rangeForSeries(index, primaryRange, secondaryRange, secondaryIndexes) {
  return secondaryRange && secondaryIndexes.has(index) ? secondaryRange : primaryRange;
}
function buildComboViewModel(element, chartData, categoryLabels) {
  const layoutOptions = computeLayoutOptions(
    chartData.axes,
    chartData.dataTable,
    chartData.series.length
  );
  const layout = computePlotLayout(
    element.width,
    element.height,
    chartData,
    true,
    layoutOptions
  );
  const catCount = Math.max(categoryLabels.length, 1);
  const { primary, secondary } = splitSeriesByAxis(chartData.series, chartData.axes);
  const secondaryIndexes = new Set(secondary.map((entry) => entry.index));
  const primarySeries = primary.length > 0 ? primary.map((entry) => entry.series) : chartData.series;
  const primaryAxisId = getPrimaryValueAxisId(chartData.axes);
  const primaryAxis = chartData.axes?.find((axis) => axis.axisId === primaryAxisId);
  const secondaryAxisFormatting = getSecondaryValueAxis(chartData.axes);
  const primaryRange = chart.computeValueRangeForAxis(primarySeries, primaryAxis, layout.autoPlotHeight);
  const secondaryRange = secondary.length > 0 ? chart.computeValueRangeForAxis(
    secondary.map((entry) => entry.series),
    secondaryAxisFormatting,
    layout.autoPlotHeight
  ) : void 0;
  const primaryCategoryAxis2 = chartData.axes?.find(
    (axis) => (axis.axisType === "catAx" || axis.axisType === "dateAx") && axis.axisId === primaryAxis?.crossAxisId
  );
  const primaryAxisX = verticalAxisX(
    primaryCategoryAxis2,
    catCount,
    layout,
    "left",
    chartData.dateCategories?.values
  );
  const showMajorGridlines = chunkJKGLWPHS_cjs.shouldRenderMajorGridlines(chartData);
  const primaryRendered = primaryCategoryAxis2?.crosses !== void 0 || primaryCategoryAxis2?.crossesAt !== void 0 ? buildPrimaryAxis(primaryRange, layout, primaryAxis, primaryAxisX, showMajorGridlines) : buildGridlinesAndLabels(primaryRange, layout, showMajorGridlines);
  const { gridlines, axisLabels } = primaryRendered;
  const secondaryCategoryAxis = chartData.axes?.find(
    (axis) => (axis.axisType === "catAx" || axis.axisType === "dateAx") && axis.axisId === secondaryAxisFormatting?.crossAxisId
  );
  const secondaryAxis = secondaryRange ? buildSecondaryAxis(
    secondaryRange,
    layout,
    secondaryAxisFormatting,
    verticalAxisX(
      secondaryCategoryAxis,
      catCount,
      layout,
      "right",
      chartData.dateCategories?.values
    ),
    chunkJKGLWPHS_cjs.axisShowsMajorGridlines(secondaryAxisFormatting)
  ) : void 0;
  const zeroLine = primaryRange.logScale ? void 0 : buildZeroLine(primaryRange, layout);
  const horizontalAxis = buildCartesianHorizontalAxis(
    chartData,
    categoryLabels,
    layout,
    "combo",
    primaryRange,
    secondaryRange
  );
  const sourceIndices = horizontalAxis.sourceIndices;
  const legendPos = chartData.style?.legendPosition ?? "b";
  const { barIndices, lineIndices, areaIndices } = groupComboSeriesIndices(chartData.series);
  const barIndexSet = new Set(barIndices);
  const areaIndexSet = new Set(areaIndices);
  const comboSwatchKinds = chartData.series.map(
    (_s, i) => barIndexSet.has(i) || areaIndexSet.has(i) ? "rect" : "line"
  );
  const { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop,
    comboSwatchKinds
  );
  const primitives = [];
  const dataLabels = [];
  const stockEntries = findComboStockSeries(chartData.series);
  const isStockCombo = stockEntries.length >= 3;
  const stockIndexes = new Set(stockEntries.map((entry) => entry.index));
  if (!isStockCombo) {
    const helperOpts = { mode: "line", xPositions: horizontalAxis.xPositions };
    primitives.push(
      ...computeHelperLinePrimitives(chartData, layout, primaryRange, catCount, helperOpts)
    );
  }
  primitives.push(
    ...computeComboBarCluster(
      barIndices,
      chartData,
      catCount,
      layout,
      primaryRange,
      secondaryRange,
      secondaryIndexes,
      sourceIndices,
      horizontalAxis.xPositions
    )
  );
  appendComboBarClusterLabels(
    barIndices,
    chartData,
    layout,
    catCount,
    primaryRange,
    secondaryRange,
    secondaryIndexes,
    sourceIndices,
    dataLabels,
    horizontalAxis.xPositions
  );
  const barGroupWidth = layout.plotWidth / catCount;
  for (const seriesIndex of areaIndices) {
    const series = chartData.series[seriesIndex];
    const range = rangeForSeries(seriesIndex, primaryRange, secondaryRange, secondaryIndexes);
    appendAreaSeries(
      series,
      seriesIndex,
      chartData,
      layout,
      range,
      barGroupWidth,
      sourceIndices,
      primitives,
      dataLabels,
      horizontalAxis.xPositions
    );
  }
  for (const seriesIndex of lineIndices) {
    if (stockIndexes.has(seriesIndex)) {
      continue;
    }
    const series = chartData.series[seriesIndex];
    const range = rangeForSeries(seriesIndex, primaryRange, secondaryRange, secondaryIndexes);
    appendLineSeries(
      series,
      seriesIndex,
      chartData,
      layout,
      range,
      barGroupWidth,
      sourceIndices,
      primitives,
      dataLabels,
      horizontalAxis.xPositions
    );
  }
  if (isStockCombo) {
    const closeIndex = stockEntries[stockEntries.length - 1].index;
    const stockRange = rangeForSeries(closeIndex, primaryRange, secondaryRange, secondaryIndexes);
    const overlay = computeComboStockOverlay(
      stockEntries,
      chartData,
      layout,
      stockRange,
      catCount,
      sourceIndices,
      horizontalAxis.xPositions
    );
    primitives.push(...overlay.primitives);
    dataLabels.push(...overlay.dataLabels);
  }
  primitives.push(...horizontalAxis.tickMarks);
  const displayChartData = horizontalAxis.displayChartData;
  const overlays = [
    ...computeErrorBarPrimitives(displayChartData, catCount, layout, primaryRange, "line", {
      xPositions: horizontalAxis.xPositions,
      seriesRanges: chartData.series.map(
        (_series, index) => rangeForSeries(index, primaryRange, secondaryRange, secondaryIndexes)
      ),
      seriesModes: chartData.series.map(
        (_series, index) => barIndexSet.has(index) ? "bar" : "line"
      )
    }),
    ...computeTrendlinePrimitives(
      displayChartData,
      catCount,
      layout,
      primaryRange,
      "bar",
      chartData.colorPalette
    ),
    ...computeAxisTitlePrimitives(chartData, layout)
  ];
  const dataTablePrimitives = computeDataTablePrimitives(
    displayChartData,
    layout,
    chartData.colorPalette
  );
  primitives.push(...overlays, ...dataTablePrimitives);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title: resolveChartTitleText(chartData),
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines,
    axisLabels,
    zeroLine,
    categoryLabels: horizontalAxis.labels,
    primitives,
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor,
    secondaryGridlines: secondaryAxis?.gridlines,
    secondaryAxisLabels: secondaryAxis?.axisLabels,
    overlays: overlays.length > 0 ? overlays : void 0,
    dataTable: dataTablePrimitives.length > 0 ? dataTablePrimitives : void 0
  };
}

// src/pptx/render/chart-combo-stock.ts
function buildStockViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(
    element.width,
    element.height,
    chartData,
    true,
    computeLayoutOptions(chartData.axes, chartData.dataTable, chartData.series.length)
  );
  const catCount = Math.max(categoryLabels.length, 1);
  const range = chart.computeValueRangeForChart(
    chartData.series,
    chartData.axes,
    layout.plotHeight
  );
  const valueAxis = chartData.axes?.find((axis) => axis.axisType === "valAx" && axis.axPos !== "r");
  const categoryAxis = chartData.axes?.find(
    (axis) => (axis.axisType === "catAx" || axis.axisType === "dateAx") && axis.axisId === valueAxis?.crossAxisId
  );
  const showMajorGridlines = chunkJKGLWPHS_cjs.shouldRenderMajorGridlines(chartData);
  const renderedAxis = categoryAxis?.crosses !== void 0 || categoryAxis?.crossesAt !== void 0 ? buildPrimaryAxis(
    range,
    layout,
    valueAxis,
    verticalAxisX(categoryAxis, catCount, layout, "left", chartData.dateCategories?.values),
    showMajorGridlines
  ) : buildGridlinesAndLabels(range, layout, showMajorGridlines);
  const { gridlines, axisLabels } = renderedAxis;
  const zeroLine = buildZeroLine(range, layout);
  const horizontalAxis = buildCartesianHorizontalAxis(
    chartData,
    categoryLabels,
    layout,
    "stock",
    range
  );
  const sourceIndices = horizontalAxis.sourceIndices;
  const legendPos = chartData.style?.legendPosition ?? "b";
  const { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop
  );
  const hasFour = chartData.series.length >= 4;
  const openSeries = hasFour ? chartData.series[0] : void 0;
  const highSeries = chartData.series[hasFour ? 1 : 0];
  const lowSeries = chartData.series[hasFour ? 2 : 1];
  const closeSeries = chartData.series[hasFour ? 3 : 2];
  const primitives = [];
  const dataLabels = [];
  primitives.push(
    ...computeDropLinePrimitives(chartData, layout, range, catCount, {
      mode: "bar",
      xPositions: horizontalAxis.xPositions
    })
  );
  if (highSeries && lowSeries && closeSeries) {
    const closeIndex = hasFour ? 3 : 2;
    primitives.push(
      ...computeStockCandlePrimitives(
        { open: openSeries, high: highSeries, low: lowSeries, close: closeSeries, closeIndex },
        chartData,
        layout,
        range,
        catCount,
        sourceIndices,
        horizontalAxis.xPositions
      )
    );
    if (chartData.style?.hasDataLabels) {
      const barGroupWidth = layout.plotWidth / catCount;
      for (let displayIndex = 0; displayIndex < catCount; displayIndex++) {
        const sourceIndex = sourceIndices[displayIndex] ?? displayIndex;
        const close = closeSeries.values[sourceIndex];
        if (close === void 0) {
          continue;
        }
        const cx = horizontalAxis.xPositions?.[displayIndex] ?? layout.plotLeft + barGroupWidth * displayIndex + barGroupWidth / 2;
        const closeY = valueToY2(close, range, layout.plotTop, layout.plotBottom);
        const closeLabel = buildStockCloseLabel(
          chartData,
          closeSeries,
          sourceIndex,
          close,
          cx,
          closeY,
          {
            width: layout.svgWidth,
            height: layout.svgHeight
          }
        );
        if (closeLabel) {
          dataLabels.push(closeLabel);
        }
      }
    }
  }
  primitives.push(...horizontalAxis.tickMarks);
  const displayChartData = horizontalAxis.displayChartData;
  const overlays = [
    ...computeTrendlinePrimitives(
      displayChartData,
      catCount,
      layout,
      range,
      "bar",
      chartData.colorPalette
    ),
    ...computeErrorBarPrimitives(displayChartData, catCount, layout, range, "bar", {
      xPositions: horizontalAxis.xPositions
    }),
    ...computeAxisTitlePrimitives(chartData, layout)
  ];
  const dataTablePrimitives = computeDataTablePrimitives(
    displayChartData,
    layout,
    chartData.colorPalette
  );
  primitives.push(...overlays, ...dataTablePrimitives);
  const title = resolveChartTitleText(chartData);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines,
    axisLabels,
    zeroLine,
    categoryLabels: horizontalAxis.labels,
    primitives,
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor,
    overlays: overlays.length > 0 ? overlays : void 0,
    dataTable: dataTablePrimitives.length > 0 ? dataTablePrimitives : void 0
  };
}

// src/pptx/render/chart-datapoint-picture-fills.ts
function applyDataPointPictureFills(chartData, elementId, primitives) {
  const face = chartData.chartType === "bar3D" ? "front" : void 0;
  const defs = [];
  const next = primitives.map((primitive) => {
    if (primitive.kind !== "rect" || !primitive.part || primitive.part.role !== "dataPoint" || primitive.part.pointIndex === void 0) {
      return primitive;
    }
    const series = chartData.series[primitive.part.seriesIndex];
    if (!series) {
      return primitive;
    }
    const resolved = resolveDataPointPictureFill(
      series,
      primitive.part.pointIndex,
      primitive.part.seriesIndex,
      face
    );
    if (!resolved) {
      return primitive;
    }
    const patternId = chunk23WEOWLT_cjs.svgIdToken(`${elementId}-${resolved.patternId}`);
    defs.push(
      buildPictureFillPatternDef(
        patternId,
        resolved.imageUrl,
        resolved.format,
        primitive,
        resolved.tileHeightPx
      )
    );
    return {
      ...primitive,
      fill: `url(#${patternId})`,
      ...resolved.opacity !== void 0 ? { opacity: resolved.opacity } : {}
    };
  });
  return { primitives: next, defs };
}

// src/pptx/render/chart-cx-axis-units.ts
function findValueAxis(axes) {
  return axes?.find((axis) => axis.axisType === "valAx");
}
function buildValueAxisGridlinesAndLabels(range, layout, axis, showMajorGridlines = true) {
  const base = buildGridlinesAndLabels(range, layout, showMajorGridlines);
  if (!axis?.displayUnits) {
    return base;
  }
  const ticks = axisTickValues(range);
  const axisLabels = base.axisLabels.map((label, index) => {
    const val = ticks[index];
    return val === void 0 ? label : { ...label, text: formatAxisValueWithUnits(val, axis) };
  });
  const unitLabel = getDisplayUnitLabel(axis.displayUnits, axis.displayUnitsLabel);
  if (unitLabel) {
    const labelX = layout.plotLeft - 36;
    const midY = (layout.plotTop + layout.plotBottom) / 2;
    axisLabels.push({
      kind: "text",
      x: labelX,
      y: midY,
      text: unitLabel,
      ...unitsLabelTextStyle(axis, chartAxisTextStyle(axis)),
      textAnchor: "middle",
      transform: `rotate(-90, ${labelX}, ${midY})`
    });
  }
  return { gridlines: base.gridlines, axisLabels };
}

// src/pptx/render/chart-distribution-range.ts
function distributionRange(series) {
  const all = series.flatMap((item) => item.values);
  const min = Math.min(...all, 0);
  const max = Math.max(...all, 1);
  return { min, max, span: Math.max(max - min, 1) };
}

// src/pptx/render/chart-box-whisker.ts
var WHISKER_COLOR = "#64748b";
var MEDIAN_COLOR = "#1e293b";
function computeBoxWhiskerGeometry(chartData, rawCategories, layout, range, colorPalette) {
  const { uniqueCategories, rowIndexesByCategory } = chart.groupRowsByCategory(rawCategories);
  const catCount = Math.max(uniqueCategories.length, 1);
  const seriesCount = Math.max(chartData.series.length, 1);
  const groupWidth = layout.plotWidth / catCount;
  const slotWidth = groupWidth / seriesCount;
  const boxW = slotWidth * 0.7;
  const output = [];
  uniqueCategories.forEach((category, categoryIndex) => {
    const rows = rowIndexesByCategory.get(category) ?? [];
    chartData.series.forEach((series, seriesIndex) => {
      const observations = rows.map((row) => ({ row, value: series.values[row] })).filter((item) => item.value !== void 0);
      const values = observations.map((item) => item.value);
      const options = series.boxWhiskerOptions;
      const distribution = chart.boxWhiskerDistribution(
        values,
        options?.quartileMethod ?? "exclusive",
        options !== void 0
      );
      if (!distribution) return;
      const { stats, whiskerMin, whiskerMax, mean } = distribution;
      const boxX = layout.plotLeft + groupWidth * categoryIndex + slotWidth * seriesIndex + (slotWidth - boxW) / 2;
      output.push({
        stats,
        boxX,
        boxW,
        xMid: boxX + boxW / 2,
        yMin: valueToY2(whiskerMin, range, layout.plotTop, layout.plotBottom),
        yMax: valueToY2(whiskerMax, range, layout.plotTop, layout.plotBottom),
        yQ1: valueToY2(stats.q1, range, layout.plotTop, layout.plotBottom),
        yQ3: valueToY2(stats.q3, range, layout.plotTop, layout.plotBottom),
        yMed: valueToY2(stats.median, range, layout.plotTop, layout.plotBottom),
        yMean: valueToY2(mean, range, layout.plotTop, layout.plotBottom),
        fill: seriesColor2(series, seriesIndex, colorPalette),
        seriesIndex,
        categoryIndex,
        options,
        points: observations.map((item, index) => ({
          x: boxX + boxW * (0.2 + 0.6 * (index + 1) / (observations.length + 1)),
          y: valueToY2(item.value, range, layout.plotTop, layout.plotBottom),
          seriesIndex,
          rowIndex: item.row,
          outlier: item.value < whiskerMin || item.value > whiskerMax
        }))
      });
    });
  });
  return output;
}
function whiskerPrimitives(geometry) {
  const g = geometry;
  return [
    {
      kind: "line",
      x1: g.xMid,
      y1: g.yMax,
      x2: g.xMid,
      y2: g.yQ3,
      stroke: WHISKER_COLOR,
      strokeWidth: 1
    },
    {
      kind: "line",
      x1: g.xMid,
      y1: g.yQ1,
      x2: g.xMid,
      y2: g.yMin,
      stroke: WHISKER_COLOR,
      strokeWidth: 1
    },
    {
      kind: "line",
      x1: g.boxX + g.boxW * 0.25,
      y1: g.yMax,
      x2: g.boxX + g.boxW * 0.75,
      y2: g.yMax,
      stroke: WHISKER_COLOR,
      strokeWidth: 1
    },
    {
      kind: "line",
      x1: g.boxX + g.boxW * 0.25,
      y1: g.yMin,
      x2: g.boxX + g.boxW * 0.75,
      y2: g.yMin,
      stroke: WHISKER_COLOR,
      strokeWidth: 1
    },
    {
      kind: "rect",
      x: g.boxX,
      y: Math.min(g.yQ1, g.yQ3),
      w: g.boxW,
      h: Math.abs(g.yQ1 - g.yQ3),
      fill: g.fill,
      rx: 1,
      opacity: 0.8,
      part: { role: "dataPoint", seriesIndex: g.seriesIndex, pointIndex: g.categoryIndex }
    },
    {
      kind: "line",
      x1: g.boxX,
      y1: g.yMed,
      x2: g.boxX + g.boxW,
      y2: g.yMed,
      stroke: MEDIAN_COLOR,
      strokeWidth: 2
    }
  ];
}
function optionPrimitives(geometry) {
  const options = geometry.options;
  const output = [];
  if (options?.showMeanLine) {
    output.push({
      kind: "line",
      x1: geometry.boxX,
      y1: geometry.yMean,
      x2: geometry.boxX + geometry.boxW,
      y2: geometry.yMean,
      stroke: "#0f766e",
      strokeWidth: 1.5
    });
  }
  if (options?.showMeanMarker !== false) {
    output.push({
      kind: "path",
      d: chart.boxMeanMarkerPath(geometry.xMid, geometry.yMean),
      fill: "none",
      stroke: "#0f766e",
      strokeWidth: 1.5
    });
  }
  for (const point of geometry.points) {
    if (point.outlier && !options?.showOutlierPoints || !point.outlier && !options?.showInnerPoints) {
      continue;
    }
    output.push({
      kind: "circle",
      cx: point.x,
      cy: point.y,
      r: 2.25,
      fill: point.outlier ? "#dc2626" : MEDIAN_COLOR,
      part: { role: "dataPoint", seriesIndex: point.seriesIndex, pointIndex: point.rowIndex }
    });
  }
  return output;
}
function buildBoxWhiskerViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, true);
  const range = distributionRange(chartData.series);
  const geometries = computeBoxWhiskerGeometry(
    chartData,
    categoryLabels,
    layout,
    range,
    chartData.colorPalette
  );
  const primitives = geometries.flatMap((geometry) => [
    ...whiskerPrimitives(geometry),
    ...optionPrimitives(geometry)
  ]);
  const { gridlines, axisLabels } = buildValueAxisGridlinesAndLabels(
    range,
    layout,
    findValueAxis(chartData.axes)
  );
  const { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    chartData.style?.legendPosition ?? "b",
    layout.svgHeight,
    layout.plotTop
  );
  const { uniqueCategories } = chart.groupRowsByCategory(categoryLabels);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title: resolveChartTitleText(chartData),
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines,
    axisLabels,
    zeroLine: buildZeroLine(range, layout),
    categoryLabels: buildCategoryLabels(uniqueCategories, layout, "bar"),
    primitives,
    dataLabels: [],
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor
  };
}
function computeHistogramBins(values, options) {
  return chart.computeHistogramBins(values, options, formatAxisValue2);
}

// src/pptx/render/chart-pareto.ts
function buildParetoPrimitives(entries, layout, series, seriesIndex) {
  const total = entries.reduce((sum, entry) => sum + Math.max(entry.value, 0), 0);
  if (total <= 0) {
    return [];
  }
  let cumulative = 0;
  const points = entries.map((entry, displayIndex) => {
    cumulative += Math.max(entry.value, 0);
    const percentage = displayIndex === entries.length - 1 ? 100 : cumulative / total * 100;
    return {
      x: layout.plotLeft + layout.plotWidth * (displayIndex + 0.5) / entries.length,
      y: layout.plotBottom - layout.plotHeight * percentage / 100,
      pointIndex: entry.sourcePointIndex
    };
  });
  const color = series.color ?? "#ED7D31";
  return [
    {
      kind: "polyline",
      points: points.map((point) => `${point.x},${point.y}`).join(" "),
      stroke: color,
      strokeWidth: 2,
      fill: "none",
      part: { role: "series", seriesIndex }
    },
    ...points.map(
      (point) => ({
        kind: "circle",
        cx: point.x,
        cy: point.y,
        r: 2.5,
        fill: color,
        part: { role: "dataPoint", seriesIndex, pointIndex: point.pointIndex }
      })
    )
  ];
}
function buildParetoAxis(layout) {
  const axis = buildSecondaryAxis({ min: 0, max: 100, span: 100 }, layout, {
    axisType: "valAx",
    axPos: "r",
    majorUnit: 20,
    majorTickMark: "out"
  });
  return {
    secondaryGridlines: axis.gridlines,
    secondaryAxisLabels: axis.axisLabels.map((label) => ({
      ...label,
      text: `${label.text}%`
    }))
  };
}

// src/pptx/render/chart-histogram.ts
var DATA_LABEL_COLOR = "#334155";
function computeHistogramBars(values, catCount, layout, range, seriesColorOverride, colorPalette) {
  const count = Math.max(catCount, values.length, 1);
  const barWidth = layout.plotWidth / count;
  const fill = seriesColorOverride ?? paletteColor2(0, colorPalette);
  return values.map((val, pointIndex) => {
    const zeroY = valueToY2(0, range, layout.plotTop, layout.plotBottom);
    const valY = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    return {
      x: layout.plotLeft + barWidth * pointIndex,
      y: Math.min(zeroY, valY),
      w: Math.max(barWidth - 0.5, 1),
      h: Math.max(Math.abs(zeroY - valY), 1),
      fill,
      pointIndex
    };
  });
}
function buildHistogramViewModel(element, chartData, categoryLabels) {
  const paretoIndex = chartData.series.findIndex(
    (item) => item.histogramOptions?.layout === "pareto"
  );
  const layout = computePlotLayout(element.width, element.height, chartData, true, {
    hasSecondaryValueAxis: paretoIndex >= 0
  });
  const histogramIndex = Math.max(
    chartData.series.findIndex((series2) => series2.histogramOptions?.layout !== "pareto"),
    0
  );
  const series = chartData.series[histogramIndex];
  const options = series?.histogramOptions;
  const bins = options?.aggregateByCategory ? chart.aggregateByCategory(series?.values ?? [], categoryLabels) : options?.layout === "histogram" ? computeHistogramBins(series?.values ?? [], options) : void 0;
  const baseEntries = (bins?.map((bin) => ({ value: bin.value, label: bin.label })) ?? (series?.values ?? []).map((value, index) => ({
    value,
    label: categoryLabels[index] ?? ""
  }))).map((entry, sourcePointIndex) => ({ ...entry, sourcePointIndex }));
  const entries = paretoIndex >= 0 ? chunkJKGLWPHS_cjs.orderParetoEntries(baseEntries) : baseEntries;
  const values = entries.map((entry) => entry.value);
  const labels = entries.map((entry) => entry.label);
  const range = distributionRange([{ name: series?.name ?? "", values }]);
  const bars = computeHistogramBars(
    values,
    labels.length,
    layout,
    range,
    series?.color,
    chartData.colorPalette
  );
  const primitives = bars.map(
    (bar, displayIndex) => ({
      kind: "rect",
      x: bar.x,
      y: bar.y,
      w: bar.w,
      h: bar.h,
      fill: bar.fill,
      opacity: 0.85,
      ...bins ? {} : {
        part: {
          role: "dataPoint",
          seriesIndex: histogramIndex,
          pointIndex: entries[displayIndex]?.sourcePointIndex ?? displayIndex
        }
      }
    })
  );
  if (paretoIndex >= 0) {
    primitives.push(
      ...buildParetoPrimitives(entries, layout, chartData.series[paretoIndex], paretoIndex)
    );
  }
  const dataLabels = chartData.style?.hasDataLabels ? bars.map((bar, index) => ({
    kind: "text",
    x: bar.x + bar.w / 2,
    y: bar.y - 4,
    text: formatAxisValue2(values[index]),
    fontSize: DEFAULT_CHART_DATA_LABEL_PX,
    fill: DATA_LABEL_COLOR,
    textAnchor: "middle",
    ...series ? dataLabelFontOverride(
      resolveDataLabelTextStyle(
        chartData,
        series,
        entries[index]?.sourcePointIndex ?? index
      )
    ) : {}
  })) : [];
  const { gridlines, axisLabels } = buildValueAxisGridlinesAndLabels(
    range,
    layout,
    findValueAxis(chartData.axes)
  );
  const paretoAxis = paretoIndex >= 0 ? buildParetoAxis(layout) : void 0;
  const { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    chartData.style?.legendPosition ?? "b",
    layout.svgHeight,
    layout.plotTop
  );
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title: resolveChartTitleText(chartData),
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines,
    axisLabels,
    zeroLine: buildZeroLine(range, layout),
    categoryLabels: buildCategoryLabels(labels, layout, "bar"),
    primitives,
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor,
    secondaryGridlines: paretoAxis?.secondaryGridlines,
    secondaryAxisLabels: paretoAxis?.secondaryAxisLabels
  };
}
var withFill = (arcs, colorPalette) => arcs.map(({ colorIndex, ...arc }) => ({ ...arc, fill: paletteColor2(colorIndex, colorPalette) }));
function computeSunburstArcs(series, cx, cy, maxR, colorPalette) {
  return withFill(chart.computeSunburstArcs(series, cx, cy, maxR), colorPalette);
}
function computeHierarchicalSunburstArcs(categoryLevels, values, cx, cy, maxR, colorPalette) {
  return withFill(chart.computeHierarchicalSunburstArcs(categoryLevels, values, cx, cy, maxR), colorPalette);
}

// src/pptx/render/chart-surface-common.ts
function surfaceColor(t) {
  return {
    r: Math.round(30 + 200 * t),
    g: Math.round(80 + 100 * (1 - Math.abs(t - 0.5) * 2)),
    b: Math.round(200 * (1 - t) + 30)
  };
}
function emptyChrome() {
  return {
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: [],
    dataLabels: []
  };
}

// src/pptx/render/chart-sunburst-view.ts
function buildSunburstViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, false);
  const cx = layout.plotLeft + layout.plotWidth / 2;
  const cy = layout.plotTop + layout.plotHeight / 2;
  const maxR = Math.min(layout.plotWidth, layout.plotHeight) / 2 - 4;
  const categoryLevels = chartData.categoryLevels;
  const arcs = categoryLevels?.length ? computeHierarchicalSunburstArcs(
    categoryLevels,
    chartData.series[0]?.values ?? [],
    cx,
    cy,
    maxR,
    chartData.colorPalette
  ) : computeSunburstArcs(chartData.series, cx, cy, maxR, chartData.colorPalette);
  const primitives = arcs.map(
    (arc) => ({
      kind: "path",
      d: arc.d,
      fill: arc.fill,
      stroke: "#ffffff",
      strokeWidth: 1,
      opacity: arc.opacity,
      part: arc.pointIndex === void 0 ? void 0 : { role: "dataPoint", seriesIndex: 0, pointIndex: arc.pointIndex }
    })
  );
  const dataLabels = arcs.filter((arc) => Boolean(arc.label)).map((arc) => ({
    kind: "text",
    x: arc.labelX,
    y: arc.labelY,
    text: arc.label,
    fontSize: 10,
    fill: "#ffffff",
    textAnchor: "middle",
    dominantBaseline: "central",
    transform: `rotate(${arc.labelRotation}, ${arc.labelX}, ${arc.labelY})`
  }));
  const legendLabels = categoryLevels?.length ? [...new Set(categoryLevels[categoryLevels.length - 1]?.filter(Boolean) ?? categoryLabels)] : categoryLabels;
  const legend = chartData.style?.hasLegend ? legendLabels.map((label, i) => ({ color: paletteColor2(i, chartData.colorPalette), label })) : [];
  const title = resolveChartTitleText(chartData);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 14,
    ...emptyChrome(),
    primitives,
    dataLabels,
    legend,
    legendX: layout.svgWidth / 2,
    legendY: layout.svgHeight - 8,
    legendAnchor: "middle"
  };
}

// src/pptx/render/chart-funnel-sunburst.ts
function emptyChrome2() {
  return {
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: []
  };
}
function computeFunnelSegments(values, plotLeft, plotTop, plotWidth, plotHeight, categories, colorPalette, seriesColorOverride, gapWidth) {
  const count = values.length;
  if (count === 0) {
    return [];
  }
  const fill = seriesColorOverride ?? paletteColor2(0, colorPalette);
  const out = [];
  for (const bar of chart.computeFunnelGeometry(
    values,
    {
      x: plotLeft,
      y: plotTop,
      width: plotWidth,
      height: plotHeight
    },
    gapWidth
  )) {
    const i = bar.index;
    const val = values[i];
    const w = bar.width, y = bar.y, segH = bar.height, centerX = bar.center;
    const labelY = y + segH / 2 + 4;
    const d = [
      `M ${centerX - w / 2} ${y}`,
      `L ${centerX + w / 2} ${y}`,
      `L ${centerX + w / 2} ${y + segH}`,
      `L ${centerX - w / 2} ${y + segH}`,
      "Z"
    ].join(" ");
    out.push({
      d,
      fill,
      topW: w,
      botW: w,
      labelX: centerX,
      labelY,
      labelText: formatAxisValue2(val),
      fontSize: Math.min(10, segH * 0.4),
      categoryLabelX: plotLeft - 8,
      categoryLabelY: labelY,
      categoryText: categories[i] ?? ""
    });
  }
  return out;
}
function buildFunnelViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, false);
  const values = chartData.series[0]?.values ?? [];
  const segments = computeFunnelSegments(
    values,
    layout.plotLeft,
    layout.plotTop,
    layout.plotWidth,
    layout.plotHeight,
    categoryLabels,
    chartData.colorPalette,
    chartData.series[0]?.color,
    chartData.funnelGapWidth
  );
  const primitives = [];
  const dataLabels = [];
  for (const seg of segments) {
    primitives.push({
      kind: "path",
      d: seg.d,
      fill: seg.fill,
      stroke: "#ffffff",
      strokeWidth: 1
    });
  }
  const funnelSeries = chartData.series[0];
  segments.forEach((seg, i) => {
    if (!funnelSeries || !funnelSeries.dataLabelOptions && !chartData.style?.dataLabels && !funnelSeries.dataLabels?.some((label2) => label2.idx === i))
      return;
    const label = buildDataLabelText({
      chartData,
      series: funnelSeries,
      pointIndex: i,
      value: values[i]
    });
    if (!label) return;
    dataLabels.push({
      kind: "text",
      x: seg.labelX,
      y: seg.labelY,
      text: label.text,
      fontSize: seg.fontSize,
      fill: "#ffffff",
      textAnchor: "middle",
      fontWeight: "bold",
      ...funnelSeries ? dataLabelFontOverride(resolveDataLabelTextStyle(chartData, funnelSeries, i)) : {}
    });
  });
  const title = resolveChartTitleText(chartData);
  const categoryAxisLabels = segments.map((seg) => ({
    kind: "text",
    x: seg.categoryLabelX,
    y: seg.categoryLabelY,
    text: seg.categoryText,
    fontSize: DEFAULT_CHART_TEXT_PX,
    fill: AXIS_LABEL_COLOR,
    textAnchor: "end"
  }));
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 14,
    ...emptyChrome2(),
    categoryLabels: categoryAxisLabels,
    primitives,
    dataLabels,
    // The PPTX host keeps its existing funnel legend policy.
    legend: [],
    legendX: layout.svgWidth / 2,
    legendY: layout.svgHeight - 8,
    legendAnchor: "middle"
  };
}
function lineSeriesOf(primitive) {
  if (primitive.kind !== "polyline" && primitive.kind !== "path") return void 0;
  const { part, stroke } = primitive;
  return part?.role === "series" && stroke !== void 0 && stroke !== "none" ? part.seriesIndex : void 0;
}
function lineBounds(primitives) {
  const xs = [];
  const ys = [];
  for (const p of primitives) {
    const text = p.kind === "polyline" ? p.points : p.kind === "path" ? p.d : "";
    const nums = text.match(/-?(?:\d+(?:\.\d+)?|\.\d+)(?:e-?\d+)?/giu)?.map(Number) ?? [];
    for (let i = 0; i + 1 < nums.length; i += 2) {
      xs.push(nums[i]);
      ys.push(nums[i + 1]);
    }
  }
  if (xs.length === 0) return void 0;
  return {
    x: Math.min(...xs),
    y: Math.min(...ys),
    w: Math.max(...xs) - Math.min(...xs),
    h: Math.max(...ys) - Math.min(...ys)
  };
}
function lineGradientDef(id, gradient, lines) {
  const box = lineBounds(lines);
  const def = chart.buildChartGradientDef(id, gradient);
  if (!box || def.kind !== "linearGradient") return void 0;
  const at = (fx, fy) => [box.x + fx * box.w, box.y + fy * box.h];
  const [x1, y1] = at(def.x1, def.y1);
  const [x2, y2] = at(def.x2, def.y2);
  return { ...def, gradientUnits: "userSpaceOnUse", x1, y1, x2, y2 };
}
function paintSeries(primitive, seriesFills, chartData) {
  if (primitive.kind !== "rect" && primitive.kind !== "path" || !primitive.part) {
    return primitive;
  }
  const { seriesIndex, pointIndex } = primitive.part;
  const url = seriesFills.get(seriesIndex);
  if (url === void 0) {
    return primitive;
  }
  const overridden = pointIndex !== void 0 && chartData.series[seriesIndex]?.dataPoints?.some(
    (p) => p.idx === pointIndex && p.spPr?.fillColor !== void 0
  );
  return overridden ? primitive : { ...primitive, fill: url };
}
function withGradientFills(vm, chartData, elementId) {
  const defs = [];
  const idFor = (suffix) => chunk23WEOWLT_cjs.svgIdToken(`${elementId}-grad-${suffix}`);
  let next = vm;
  const area = chartData.style?.chartAreaGradient;
  if (area) {
    defs.push(chart.buildChartGradientDef(idFor("area"), area));
    next = { ...next, areaFill: `url(#${idFor("area")})` };
  }
  const plot = chartData.style?.plotAreaGradient;
  if (plot) {
    defs.push(chart.buildChartGradientDef(idFor("plot"), plot));
    next = { ...next, plotFill: `url(#${idFor("plot")})` };
  }
  const seriesFills = /* @__PURE__ */ new Map();
  chartData.series.forEach((series, si) => {
    if (series.gradientFill) {
      defs.push(chart.buildChartGradientDef(idFor(`s${si}`), series.gradientFill));
      seriesFills.set(si, `url(#${idFor(`s${si}`)})`);
    }
  });
  const lineStrokes = /* @__PURE__ */ new Map();
  chartData.series.forEach((series, si) => {
    if (!series.lineGradientFill) return;
    const def = lineGradientDef(
      idFor(`line-s${si}`),
      series.lineGradientFill,
      next.primitives.filter((p) => lineSeriesOf(p) === si)
    );
    if (!def) return;
    defs.push(def);
    lineStrokes.set(si, `url(#${def.id})`);
  });
  if (lineStrokes.size > 0) {
    next = {
      ...next,
      primitives: next.primitives.map((p) => {
        const si = lineSeriesOf(p);
        const url = si === void 0 ? void 0 : lineStrokes.get(si);
        return url ? { ...p, stroke: url } : p;
      })
    };
  }
  if (seriesFills.size > 0) {
    next = {
      ...next,
      primitives: next.primitives.map((p) => paintSeries(p, seriesFills, chartData))
    };
  }
  return defs.length > 0 ? { ...next, defs: [...next.defs ?? [], ...defs] } : next;
}

// src/pptx/render/chart-label-lines.ts
function splitLabelLines(label) {
  const lines = label.text.split(/\r?\n/);
  if (lines.length < 2) {
    return [label];
  }
  const step = label.fontSize * DATA_LABEL_LINE_HEIGHT;
  const centred = label.dominantBaseline === "central" || label.dominantBaseline === "middle";
  const top = centred ? label.y - (lines.length - 1) * step / 2 : label.y;
  return lines.map((text, i) => ({ ...label, text, y: top + i * step }));
}

// src/pptx/render/chart-legend-entries.ts
function applyLegendEntryOverrides(legend, entries, defaultTextStyle) {
  if ((!entries || entries.length === 0) && !defaultTextStyle) {
    return legend;
  }
  const byIndex = new Map((entries ?? []).map((entry) => [entry.index, entry]));
  const result = [];
  legend.forEach((item, index) => {
    const override = byIndex.get(index);
    if (override?.deleted) {
      return;
    }
    const textStyle = override?.textStyle ? { ...defaultTextStyle, ...override.textStyle } : defaultTextStyle;
    result.push(textStyle ? { ...item, textStyle } : item);
  });
  return result;
}

// src/pptx/render/chart-ofpie-split.ts
function resolveSecondaryIndices(values, options) {
  const n = values.length;
  const result = /* @__PURE__ */ new Set();
  if (n <= 1) {
    return result;
  }
  const splitType = options.splitType ?? "auto";
  if (splitType === "cust") {
    for (const idx of options.custSplit ?? []) {
      if (idx >= 0 && idx < n) {
        result.add(idx);
      }
    }
  } else if (splitType === "val") {
    const threshold = options.splitPos ?? 0;
    values.forEach((v, i) => {
      if (v < threshold) {
        result.add(i);
      }
    });
  } else if (splitType === "percent") {
    const total = values.reduce((s, v) => s + Math.abs(v), 0) || 1;
    const threshold = options.splitPos ?? 0;
    values.forEach((v, i) => {
      if (Math.abs(v) / total * 100 < threshold) {
        result.add(i);
      }
    });
  } else {
    const count = Math.min(Math.max(Math.round(options.splitPos ?? 2), 1), n - 1);
    for (let i = n - count; i < n; i++) {
      result.add(i);
    }
  }
  if (result.size >= n) {
    result.delete(0);
  }
  return result;
}
function sliceAngles(values, startAngle = -Math.PI / 2) {
  const total = values.reduce((s, v) => s + Math.abs(v), 0) || 1;
  let cursor = startAngle;
  return values.map((v) => {
    const span = Math.abs(v) / total * Math.PI * 2;
    const start = cursor;
    cursor += span;
    return { start, end: cursor, mid: (start + cursor) / 2 };
  });
}
function computeOfPieGeom(element, secondPieSize, toBar = false) {
  const svgWidth = Math.max(element.width, 1);
  const svgHeight = Math.max(element.height, 1);
  const primaryR = toBar ? Math.max(Math.min(svgWidth * 0.24, svgHeight * 0.42), 4) : Math.max(Math.min(svgWidth * 0.2, svgHeight * 0.3), 4);
  const secScale = Math.min(Math.max(secondPieSize / 100, 0.3), 1.4);
  return {
    svgWidth,
    svgHeight,
    primaryCx: svgWidth * (toBar ? 0.38 : 0.25),
    primaryCy: svgHeight * 0.5,
    primaryR,
    secondaryCx: svgWidth * (toBar ? 0.8 : 0.78),
    secondaryCy: svgHeight * 0.5,
    secondaryR: Math.max(primaryR * secScale, 4)
  };
}

// src/pptx/render/chart-ofpie-secondary.ts
function sliceLabel(x, y, value) {
  return {
    kind: "text",
    x,
    y,
    text: formatAxisValue2(value),
    fontSize: DEFAULT_CHART_DATA_LABEL_PX,
    fill: "#ffffff",
    textAnchor: "middle",
    fontWeight: "bold",
    dominantBaseline: "central"
  };
}
function buildSecondaryPie(geom, secondaryValues, fills, showLabels, startAngle) {
  const angles = sliceAngles(secondaryValues, startAngle);
  const primitives = [];
  const labels = [];
  angles.forEach((a, i) => {
    const geoSlice = computePieSlicePath(
      geom.secondaryCx,
      geom.secondaryCy,
      geom.secondaryR,
      0,
      a.start,
      a.end
    );
    primitives.push({
      kind: "path",
      d: geoSlice.d,
      fill: fills[i],
      stroke: "#ffffff",
      strokeWidth: 1.5
    });
    if (showLabels) {
      labels.push(sliceLabel(geoSlice.labelX, geoSlice.labelY, secondaryValues[i]));
    }
  });
  return { primitives, labels };
}
function buildSecondaryBar(geom, secondaryValues, fills, showLabels) {
  const total = secondaryValues.reduce((s, v) => s + Math.abs(v), 0) || 1;
  const { x: barX, y: barTop, w: barW, h: barH } = secondaryBarBox(geom);
  const primitives = [];
  const labels = [];
  let cursorY = barTop;
  secondaryValues.forEach((v, i) => {
    const h = Math.max(Math.abs(v) / total * barH, 1);
    primitives.push({ kind: "rect", x: barX, y: cursorY, w: barW, h, fill: fills[i] });
    if (showLabels) {
      labels.push(sliceLabel(geom.secondaryCx, cursorY + h / 2, v));
    }
    cursorY += h;
  });
  return { primitives, labels };
}
function buildSerLines(geom, otherAngle, toBar) {
  const rim = (angle) => ({
    x: geom.primaryCx + geom.primaryR * Math.cos(angle),
    y: geom.primaryCy + geom.primaryR * Math.sin(angle)
  });
  const upper = rim(otherAngle.start);
  const lower = rim(otherAngle.end);
  const bar = secondaryBarBox(geom);
  const targetX = toBar ? bar.x : geom.secondaryCx;
  const topY = toBar ? bar.y : geom.secondaryCy - geom.secondaryR;
  const bottomY = toBar ? bar.y + bar.h : geom.secondaryCy + geom.secondaryR;
  const line2 = (from, ty) => ({
    kind: "line",
    x1: from.x,
    y1: from.y,
    x2: targetX,
    y2: ty,
    stroke: "#A6A6A6",
    strokeWidth: 1
  });
  return [line2(upper, topY), line2(lower, bottomY)];
}
function secondaryBarBox(geom) {
  const w = geom.secondaryR * 1.1;
  const h = geom.secondaryR * 2;
  return { x: geom.secondaryCx - w / 2, y: geom.secondaryCy - h / 2, w, h };
}

// src/pptx/render/chart-ofpie.ts
function buildPrimarySlices(geom, primaryValues, fills, showLabels, startAngle) {
  const angles = sliceAngles(primaryValues, startAngle);
  const primitives = [];
  const labels = [];
  angles.forEach((a, i) => {
    const geoSlice = computePieSlicePath(
      geom.primaryCx,
      geom.primaryCy,
      geom.primaryR,
      0,
      a.start,
      a.end
    );
    primitives.push({
      kind: "path",
      d: geoSlice.d,
      fill: fills[i],
      stroke: "#ffffff",
      strokeWidth: 1.5,
      part: { role: "dataPoint", seriesIndex: 0, pointIndex: i }
    });
    if (showLabels) {
      labels.push(sliceLabel(geoSlice.labelX, geoSlice.labelY, primaryValues[i]));
    }
  });
  return { primitives, labels };
}
function buildOfPieViewModel(element, chartData, categoryLabels) {
  const options = chartData.ofPieOptions ?? { ofPieType: "pie" };
  const series = chartData.series[0];
  const values = series?.values ?? [];
  const palette = chartData.colorPalette;
  const showLabels = chartData.style?.hasDataLabels === true;
  const secondaryIdx = resolveSecondaryIndices(values, options);
  const keptIndices = values.map((_v, i) => i).filter((i) => !secondaryIdx.has(i));
  const secondaryIndices = values.map((_v, i) => i).filter((i) => secondaryIdx.has(i));
  const geom = computeOfPieGeom(element, options.secondPieSize ?? 75, options.ofPieType === "bar");
  const pointFill = (i) => series ? resolveVaryColorFill(series, i, paletteColor2(i, palette)) : paletteColor2(i, palette);
  const keptFills = keptIndices.map(pointFill);
  const secondaryFills = secondaryIndices.map(pointFill);
  const otherFill = pointFill(values.length);
  const otherSum = secondaryIndices.reduce((s, i) => s + Math.abs(values[i]), 0);
  const primaryValues = [...keptIndices.map((i) => Math.abs(values[i])), otherSum];
  const primaryFills = [...keptFills, otherFill];
  const primaryTotal = primaryValues.reduce((s, v) => s + v, 0) || 1;
  const otherHalfSpan = otherSum / primaryTotal * Math.PI;
  const primary = buildPrimarySlices(geom, primaryValues, primaryFills, showLabels, otherHalfSpan);
  const secondaryValues = secondaryIndices.map((i) => Math.abs(values[i]));
  const toBar = options.ofPieType === "bar";
  const secondary = secondaryValues.length > 0 ? toBar ? buildSecondaryBar(geom, secondaryValues, secondaryFills, showLabels) : buildSecondaryPie(geom, secondaryValues, secondaryFills, showLabels, otherHalfSpan) : { primitives: [], labels: [] };
  const primitives = [];
  if (options.serLines !== false && secondaryValues.length > 0) {
    const primaryAngles = sliceAngles(primaryValues, otherHalfSpan);
    primitives.push(...buildSerLines(geom, primaryAngles[primaryAngles.length - 1], toBar));
  }
  primitives.push(...primary.primitives, ...secondary.primitives);
  const dataLabels = [...primary.labels, ...secondary.labels];
  const legend = categoryLabels.map((label, i) => ({
    color: paletteColor2(i, palette),
    label
  }));
  const title = resolveChartTitleText(chartData);
  return {
    svgWidth: geom.svgWidth,
    svgHeight: geom.svgHeight,
    title,
    titleX: geom.svgWidth / 2,
    titleY: 14,
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: [],
    primitives,
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX: geom.svgWidth / 2,
    legendY: geom.svgHeight - 8,
    legendAnchor: "middle"
  };
}

// src/pptx/render/chart-view-model-chrome.ts
var GRIDLINE_COLOR3 = "#e2e8f0";
var AXIS_LABEL_COLOR = "#64748b";
var ZERO_LINE_COLOR = "#94a3b8";
var TICK_COUNT3 = 5;
function axisTickValues(range) {
  const unit = range.majorUnit;
  if (unit !== void 0 && Number.isFinite(unit) && unit > 0 && !range.logScale) {
    const steps = Math.round((range.max - range.min) / unit);
    if (steps >= 1 && steps <= 100) {
      return Array.from({ length: steps + 1 }, (_unused, index) => range.min + unit * index);
    }
  }
  return Array.from(
    { length: TICK_COUNT3 + 1 },
    (_unused, index) => range.min + range.span / TICK_COUNT3 * index
  );
}
function buildGridlinesAndLabels(range, layout, showMajorGridlines = true, textStyle) {
  const gridlines = [], axisLabels = [];
  for (const val of axisTickValues(range)) {
    const y = valueToY2(val, range, layout.plotTop, layout.plotBottom);
    if (showMajorGridlines) {
      gridlines.push({
        kind: "line",
        x1: layout.plotLeft,
        y1: y,
        x2: layout.plotRight,
        y2: y,
        stroke: GRIDLINE_COLOR3,
        strokeWidth: 1
      });
    }
    axisLabels.push({
      kind: "text",
      x: layout.plotLeft - 4,
      y,
      text: formatAxisValue2(val),
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: AXIS_LABEL_COLOR,
      ...textStyle,
      textAnchor: "end",
      dominantBaseline: "central"
    });
  }
  return { gridlines, axisLabels };
}
function buildZeroLine(range, layout) {
  if (range.min >= 0 || range.max <= 0) {
    return void 0;
  }
  const y = valueToY2(0, range, layout.plotTop, layout.plotBottom);
  return {
    kind: "line",
    x1: layout.plotLeft,
    y1: y,
    x2: layout.plotRight,
    y2: y,
    stroke: ZERO_LINE_COLOR,
    strokeWidth: 1
  };
}
function buildCategoryLabels(categoryLabels, layout, catSpacing) {
  const catCount = Math.max(categoryLabels.length, 1);
  return categoryLabels.map((label, i) => {
    const x = catSpacing === "bar" ? layout.plotLeft + layout.plotWidth / catCount * (i + 0.5) : catCount > 1 ? layout.plotLeft + layout.plotWidth / (catCount - 1) * i : layout.plotLeft + layout.plotWidth / 2;
    return {
      kind: "text",
      x,
      y: layout.plotBottom + 12,
      text: label,
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: AXIS_LABEL_COLOR,
      textAnchor: "middle"
    };
  });
}

// src/pptx/render/chart-surface-axes.ts
function buildSurfaceTopViewAxisLabels(categoryLabels, series, layout) {
  const catCount = Math.max(categoryLabels.length, 1);
  const cellW = layout.plotWidth / catCount;
  const labels = categoryLabels.map((label, i) => ({
    kind: "text",
    x: layout.plotLeft + cellW * (i + 0.5),
    y: layout.plotBottom + 14,
    text: label,
    fontSize: DEFAULT_CHART_TEXT_PX,
    fill: AXIS_LABEL_COLOR,
    textAnchor: "middle"
  }));
  const seriesCount = Math.max(series.length, 1);
  const cellH = layout.plotHeight / seriesCount;
  series.forEach((s, i) => {
    labels.push({
      kind: "text",
      x: layout.plotRight + 6,
      y: layout.plotTop + cellH * (i + 0.5),
      text: s.name,
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: AXIS_LABEL_COLOR,
      textAnchor: "start",
      dominantBaseline: "central"
    });
  });
  return labels;
}
function buildSurfaceIsometricEdgeLabels(categoryLabels, series, cols, rows, project) {
  const labels = [];
  const catCount = Math.max(categoryLabels.length, 1);
  for (let c = 0; c < catCount; c++) {
    const label = categoryLabels[c];
    if (!label) {
      continue;
    }
    const p = project(Math.min(c, cols), rows);
    labels.push({
      kind: "text",
      x: p.screenX,
      y: p.screenY + 14,
      text: label,
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: AXIS_LABEL_COLOR,
      textAnchor: "middle"
    });
  }
  series.forEach((s, i) => {
    const p = project(cols, Math.min(i, rows));
    labels.push({
      kind: "text",
      x: p.screenX + 8,
      y: p.screenY + 6,
      text: s.name,
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: AXIS_LABEL_COLOR,
      textAnchor: "start"
    });
  });
  return labels;
}
function buildSurfaceValueAxis(range, layout) {
  const { axisLabels } = buildGridlinesAndLabels(range, layout, false);
  const gridlines = [
    {
      kind: "line",
      x1: layout.plotLeft,
      y1: layout.plotTop,
      x2: layout.plotLeft,
      y2: layout.plotBottom,
      stroke: AXIS_LABEL_COLOR,
      strokeWidth: 1
    }
  ];
  return { gridlines, axisLabels };
}

// src/pptx/render/chart-surface-bands.ts
var ISO_COS30 = Math.cos(Math.PI / 6);
var ISO_SIN30 = Math.sin(Math.PI / 6);
function isoProject(x, y, z) {
  return {
    screenX: (x - y) * ISO_COS30,
    screenY: (x + y) * ISO_SIN30 - z
  };
}
function resolveSurfaceBandFill(t, bandFmts) {
  if (!bandFmts || bandFmts.length === 0) {
    return void 0;
  }
  const sorted = [...bandFmts].sort((a, b) => a.index - b.index);
  const bucket = Math.min(sorted.length - 1, Math.max(0, Math.floor(t * sorted.length)));
  return sorted[bucket]?.spPr?.fillColor;
}
function wallPanel(corners, surface, offsetX, offsetY) {
  const fillColor = surface?.spPr?.fillColor;
  if (!fillColor) {
    return void 0;
  }
  const points = corners.map(([x, y, z]) => {
    const p = isoProject(x, y, z);
    return `${(p.screenX + offsetX).toFixed(2)},${(p.screenY + offsetY).toFixed(2)}`;
  }).join(" ");
  return {
    kind: "polygon",
    points,
    fill: fillColor,
    stroke: surface.spPr?.strokeColor ?? "none",
    strokeWidth: surface.spPr?.strokeWidth ?? 0
  };
}
function buildSurfaceWallPanels(cols, rows, cellSize, zScale, offsetX, offsetY, surfaces) {
  const backWall = wallPanel(
    [
      [0, 0, 0],
      [cols * cellSize, 0, 0],
      [cols * cellSize, 0, zScale],
      [0, 0, zScale]
    ],
    surfaces.backWall,
    offsetX,
    offsetY
  );
  const sideWall = wallPanel(
    [
      [0, 0, 0],
      [0, rows * cellSize, 0],
      [0, rows * cellSize, zScale],
      [0, 0, zScale]
    ],
    surfaces.sideWall,
    offsetX,
    offsetY
  );
  const floor = wallPanel(
    [
      [0, 0, 0],
      [cols * cellSize, 0, 0],
      [cols * cellSize, rows * cellSize, 0],
      [0, rows * cellSize, 0]
    ],
    surfaces.floor,
    offsetX,
    offsetY
  );
  return [backWall, sideWall, floor].filter((p) => p !== void 0);
}

// src/pptx/render/chart-surface-legend.ts
function buildSurfaceValueBands(range, bandFmts) {
  const ticks = axisTickValues(range);
  const boundaries = ticks.length >= 2 ? ticks : [range.min, range.max];
  const bands = [];
  for (let i = 0; i < boundaries.length - 1; i++) {
    const min = boundaries[i], max = boundaries[i + 1];
    const midT = range.span > 0 ? ((min + max) / 2 - range.min) / range.span : 0.5;
    const clampedT = Math.min(1, Math.max(0, midT));
    const { r, g, b } = surfaceColor(clampedT);
    bands.push({
      min,
      max,
      midT: clampedT,
      color: resolveSurfaceBandFill(clampedT, bandFmts) ?? `rgb(${r},${g},${b})`
    });
  }
  return bands;
}
function buildSurfaceLegend(bands, svgWidth, legendPos, svgHeight, plotTop) {
  const legend = bands.map((band2) => ({
    color: band2.color,
    label: `${formatAxisValue2(band2.min)}-${formatAxisValue2(band2.max)}`
  }));
  const { legendX, legendY, legendAnchor } = resolveLegendAnchorPosition(
    svgWidth,
    svgHeight,
    plotTop,
    legendPos
  );
  return { legend, legendX, legendY, legendAnchor };
}
function surfaceBandColorAt(bands, t) {
  if (bands.length === 0) {
    const { r, g, b } = surfaceColor(t);
    return `rgb(${r},${g},${b})`;
  }
  const clamped = Math.min(1, Math.max(0, t));
  const bucket = Math.min(bands.length - 1, Math.floor(clamped * bands.length));
  return bands[bucket].color;
}

// src/pptx/render/chart-surface-isometric.ts
function buildIsometricSurfaceViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, false);
  const range = computeValueRange2(chartData.series, layout.autoPlotHeight);
  const bands = buildSurfaceValueBands(range, chartData.bandFmts);
  const catCount = Math.max(categoryLabels.length, 1);
  const seriesCount = chartData.series.length;
  const isWireframe = chartData.wireframe === true;
  const cols = Math.max(catCount - 1, 1);
  const rows = Math.max(seriesCount - 1, 1);
  const gridSpan = cols + rows;
  const cellByWidth = layout.plotWidth * 0.9 / (gridSpan * ISO_COS30);
  const cellByHeight = layout.plotHeight * 0.65 / (gridSpan * ISO_SIN30);
  const cellSize = Math.max(Math.min(cellByWidth, cellByHeight), 0.5);
  const zHeadroom = layout.plotHeight * 0.3;
  const zScale = range.span > 0 ? zHeadroom : 0;
  const normValue = (r, c) => {
    const ri = Math.min(r, seriesCount - 1);
    const ci = Math.min(c, catCount - 1);
    const val = chartData.series[ri]?.values[ci] ?? 0;
    return range.span > 0 ? (val - range.min) / range.span : 0;
  };
  const projectedPoints = [];
  for (let r = 0; r <= rows; r++) {
    for (let c = 0; c <= cols; c++) {
      projectedPoints.push(isoProject(c * cellSize, r * cellSize, normValue(r, c) * zScale));
    }
  }
  const minSX = Math.min(...projectedPoints.map((p) => p.screenX));
  const maxSX = Math.max(...projectedPoints.map((p) => p.screenX));
  const minSY = Math.min(...projectedPoints.map((p) => p.screenY));
  const maxSY = Math.max(...projectedPoints.map((p) => p.screenY));
  const projW = maxSX - minSX;
  const projH = maxSY - minSY;
  const axisReserve = 34;
  const meshLeft = layout.plotLeft + axisReserve;
  const meshWidth = layout.plotWidth - axisReserve;
  const offsetX = meshLeft + meshWidth / 2 - (minSX + projW / 2);
  const offsetY = layout.plotTop + layout.plotHeight / 2 - (minSY + projH / 2);
  const project = (col, row) => {
    const p = isoProject(col * cellSize, row * cellSize, 0);
    return { screenX: p.screenX + offsetX, screenY: p.screenY + offsetY };
  };
  const cells = [];
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      cells.push({ row: r, col: c, depth: r + c });
    }
  }
  cells.sort((a, b) => a.depth - b.depth);
  const primitives = [];
  if (!isWireframe) {
    primitives.push(
      ...buildSurfaceWallPanels(cols, rows, cellSize, zScale, offsetX, offsetY, {
        floor: chartData.floor,
        sideWall: chartData.sideWall,
        backWall: chartData.backWall
      })
    );
  }
  for (const { row, col } of cells) {
    const corners = [
      [col, row],
      [col + 1, row],
      [col + 1, row + 1],
      [col, row + 1]
    ];
    const verts = corners.map(([c, r]) => {
      const nv = normValue(r, c);
      return isoProject(c * cellSize, r * cellSize, nv * zScale);
    });
    const avgT = (normValue(row, col) + normValue(row, col + 1) + normValue(row + 1, col + 1) + normValue(row + 1, col)) / 4;
    const color = surfaceBandColorAt(bands, avgT);
    const points = verts.map((v) => `${(v.screenX + offsetX).toFixed(2)},${(v.screenY + offsetY).toFixed(2)}`).join(" ");
    primitives.push({
      kind: "polygon",
      points,
      fill: isWireframe ? "none" : color,
      stroke: isWireframe ? color : "none",
      strokeWidth: isWireframe ? 1 : 0,
      opacity: isWireframe ? 1 : 0.9,
      part: { role: "dataPoint", seriesIndex: row, pointIndex: col },
      title: buildMarkTooltip(
        chartData.series[row]?.name,
        categoryLabels[col],
        chartData.series[row]?.values[col] ?? 0,
        chartData.series[row]?.numberFormat
      )
    });
    if (!isWireframe) {
      primitives.push({
        kind: "polygon",
        points,
        fill: "none",
        stroke: color,
        strokeWidth: 0.5,
        opacity: 0.7
      });
    }
  }
  const legendPos = chartData.style?.legendPosition ?? "b";
  const { legend, legendX, legendY, legendAnchor } = buildSurfaceLegend(
    bands,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop
  );
  const title = resolveChartTitleText(chartData);
  const { gridlines: axisGridlines, axisLabels } = buildSurfaceValueAxis(range, layout);
  const edgeLabels = buildSurfaceIsometricEdgeLabels(
    categoryLabels,
    chartData.series,
    cols,
    rows,
    project
  );
  const valueDrag = {
    range,
    plotTop: layout.plotTop,
    plotBottom: layout.plotBottom
  };
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 14,
    ...emptyChrome(),
    gridlines: axisGridlines,
    axisLabels,
    categoryLabels: edgeLabels,
    primitives,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor,
    valueDrag
  };
}

// src/pptx/render/chart-surface-flat.ts
function buildFlatSurfaceViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, false);
  const range = computeValueRange2(chartData.series, layout.autoPlotHeight);
  const bands = buildSurfaceValueBands(range, chartData.bandFmts);
  const catCount = Math.max(categoryLabels.length, 1);
  const seriesCount = chartData.series.length;
  const cellW = layout.plotWidth / catCount;
  const cellH = layout.plotHeight / Math.max(seriesCount, 1);
  const isWireframe = chartData.wireframe === true;
  const primitives = [];
  for (let si = 0; si < seriesCount; si++) {
    for (let ci = 0; ci < catCount; ci++) {
      const val = chartData.series[si]?.values[ci] ?? 0;
      const t = range.span > 0 ? (val - range.min) / range.span : 0;
      const color = surfaceBandColorAt(bands, t);
      const x = layout.plotLeft + ci * cellW, y = layout.plotTop + si * cellH;
      const points = [
        `${x.toFixed(2)},${y.toFixed(2)}`,
        `${(x + cellW).toFixed(2)},${y.toFixed(2)}`,
        `${(x + cellW).toFixed(2)},${(y + cellH).toFixed(2)}`,
        `${x.toFixed(2)},${(y + cellH).toFixed(2)}`
      ].join(" ");
      primitives.push({
        kind: "polygon",
        points,
        fill: isWireframe ? "none" : color,
        stroke: isWireframe ? color : "none",
        strokeWidth: isWireframe ? 1 : 0,
        opacity: isWireframe ? 1 : 0.9,
        part: { role: "dataPoint", seriesIndex: si, pointIndex: ci },
        title: buildMarkTooltip(
          chartData.series[si]?.name,
          categoryLabels[ci],
          val,
          chartData.series[si]?.numberFormat
        )
      });
    }
  }
  const legendPos = chartData.style?.legendPosition ?? "b";
  const { legend, legendX, legendY, legendAnchor } = buildSurfaceLegend(
    bands,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop
  );
  const title = resolveChartTitleText(chartData);
  const categoryAndSeriesLabels = buildSurfaceTopViewAxisLabels(
    categoryLabels,
    chartData.series,
    layout
  );
  const valueDrag = {
    range,
    plotTop: layout.plotTop,
    plotBottom: layout.plotBottom
  };
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 14,
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: categoryAndSeriesLabels,
    dataLabels: [],
    primitives,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor,
    valueDrag
  };
}
function buildSurfaceViewModel(element, chartData, categoryLabels) {
  if (chartData.surfaceTopView) {
    return buildFlatSurfaceViewModel(element, chartData, categoryLabels);
  }
  return buildIsometricSurfaceViewModel(element, chartData, categoryLabels);
}
function treemapBranchLabels(chartData, categoryLabels) {
  return chart.hierarchyBranchLabels(chartData.series, categoryLabels, chartData.categoryLevels);
}
function buildHierarchicalTreemapPrimitives(chartData, categoryLabels, box) {
  const roots = chart.buildHierarchyRoots(
    chartData.series.map((series) => ({
      name: series.name,
      values: series.values,
      parentLabelLayout: series.treemapOptions?.parentLabelLayout
    })),
    categoryLabels,
    chartData.categoryLevels
  );
  const primitives = [];
  for (const cell of chart.layoutTreemap(roots, box)) {
    if (cell.kind === "parent") {
      primitives.push({
        kind: "text",
        x: cell.x,
        y: cell.y,
        text: cell.label,
        fontSize: 10,
        fill: "#303030",
        textAnchor: "start",
        fontWeight: "bold"
      });
      continue;
    }
    primitives.push({
      kind: "rect",
      x: cell.x,
      y: cell.y,
      w: cell.w,
      h: cell.h,
      fill: paletteColor2(cell.colorIndex, chartData.colorPalette),
      rx: 2,
      opacity: 0.85,
      part: { role: "dataPoint", seriesIndex: cell.seriesIndex, pointIndex: cell.pointIndex }
    });
    if (cell.labelFits) {
      const leafSeries = chartData.series[cell.seriesIndex];
      primitives.push({
        kind: "text",
        x: cell.x + cell.w / 2,
        y: cell.y + cell.h / 2,
        text: cell.label,
        fontSize: cell.labelSize,
        fill: "#ffffff",
        textAnchor: "middle",
        fontWeight: "bold",
        dominantBaseline: "central",
        ...leafSeries ? dataLabelFontOverride(resolveDataLabelTextStyle(chartData, leafSeries, cell.pointIndex)) : {}
      });
    }
  }
  return primitives;
}

// src/pptx/render/chart-treemap-view.ts
function buildTreemapViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, false);
  const primitives = buildHierarchicalTreemapPrimitives(chartData, categoryLabels, {
    x: layout.plotLeft,
    y: layout.plotTop,
    w: layout.plotWidth,
    h: layout.plotHeight
  });
  const legendPos = chartData.style?.legendPosition ?? "b";
  const { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop
  );
  const branchLabels = treemapBranchLabels(chartData, categoryLabels);
  const catLegend = branchLabels.map((label, i) => ({
    color: paletteColor2(i, chartData.colorPalette),
    label
  }));
  const title = resolveChartTitleText(chartData);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 14,
    ...emptyChrome(),
    primitives,
    // Prefer per-category legend over per-series legend for treemap.
    legend: chartData.style?.hasLegend ? catLegend.length > 0 ? catLegend : legend : [],
    legendX,
    legendY,
    legendAnchor
  };
}
var EMU_PER_PIXEL = 9525;
function overlayTransform(rotation, flipH, flipV, box) {
  if (!rotation && !flipH && !flipV) {
    return void 0;
  }
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const parts = [];
  if (rotation) {
    parts.push(`rotate(${rotation} ${cx} ${cy})`);
  }
  if (flipH || flipV) {
    const sx = flipH ? -1 : 1;
    const sy = flipV ? -1 : 1;
    parts.push(`translate(${cx} ${cy}) scale(${sx} ${sy}) translate(${-cx} ${-cy})`);
  }
  return parts.join(" ");
}
function shapeBox(shape, svgWidth, svgHeight) {
  const x = shape.from.x * svgWidth;
  const y = shape.from.y * svgHeight;
  if (shape.anchor === "rel" && shape.to) {
    return {
      x,
      y,
      w: Math.max((shape.to.x - shape.from.x) * svgWidth, 0),
      h: Math.max((shape.to.y - shape.from.y) * svgHeight, 0)
    };
  }
  const ext = shape.ext ?? { cx: 0, cy: 0 };
  const offset = shape.absGroupOffsetEmu;
  return {
    x: x + (offset ? offset.x / EMU_PER_PIXEL : 0),
    y: y + (offset ? offset.y / EMU_PER_PIXEL : 0),
    w: ext.cx / EMU_PER_PIXEL,
    h: ext.cy / EMU_PER_PIXEL
  };
}
function textPrimitives(shape, box, rotation) {
  if (!shape.paragraphs || shape.paragraphs.length === 0) {
    return [];
  }
  const fontPxOf = (para) => para.fontSize !== void 0 ? chartFontPx(para.fontSize) : DEFAULT_CHART_TEXT_PX;
  const lineH = Math.max(12, ...shape.paragraphs.map((para) => fontPxOf(para) * 1.2));
  const totalH = shape.paragraphs.length * lineH;
  let cursorY = box.y + Math.max((box.h - totalH) / 2, 0) + lineH * 0.75;
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const out = [];
  for (const para of shape.paragraphs) {
    if (para.text.length === 0) {
      cursorY += lineH;
      continue;
    }
    const align = para.align ?? "ctr";
    const anchor = align === "l" ? "start" : align === "r" ? "end" : "middle";
    const tx = align === "l" ? box.x + 2 : align === "r" ? box.x + box.w - 2 : box.x + box.w / 2;
    out.push({
      kind: "text",
      x: tx,
      y: cursorY,
      text: para.text,
      fontSize: fontPxOf(para),
      fill: para.color ?? "#1e293b",
      textAnchor: anchor,
      fontWeight: para.bold ? "bold" : "normal",
      ...rotation ? { transform: `rotate(${rotation} ${cx} ${cy})` } : {}
    });
    cursorY += lineH;
  }
  return out;
}
function projectShape(shape, svgWidth, svgHeight) {
  const box = shapeBox(shape, svgWidth, svgHeight);
  const transform = overlayTransform(shape.rotation, shape.flipH, shape.flipV, box);
  const primitives = [];
  if (shape.kind === "cxnSp") {
    primitives.push({
      kind: "line",
      x1: box.x,
      y1: box.y,
      x2: box.x + box.w,
      y2: box.y + box.h,
      stroke: shape.stroke ?? "#000000",
      strokeWidth: shape.strokeWidth ?? 1,
      ...transform ? { transform } : {}
    });
    return primitives;
  }
  if ((shape.fill || shape.stroke) && box.w > 0 && box.h > 0) {
    primitives.push({
      kind: "polygon",
      points: `${box.x},${box.y} ${box.x + box.w},${box.y} ${box.x + box.w},${box.y + box.h} ${box.x},${box.y + box.h}`,
      fill: shape.fill ?? "none",
      stroke: shape.stroke ?? "none",
      strokeWidth: shape.strokeWidth ?? (shape.stroke ? 1 : 0),
      ...transform ? { transform } : {}
    });
  }
  primitives.push(...textPrimitives(shape, box, shape.rotation));
  return primitives;
}
function buildChartUserShapeOverlay(userShapes, svgWidth, svgHeight) {
  if (!userShapes || userShapes.length === 0) {
    return [];
  }
  const leaves = pptx.flattenChartUserShapes(userShapes, {
    width: svgWidth * EMU_PER_PIXEL,
    height: svgHeight * EMU_PER_PIXEL
  });
  return leaves.flatMap((shape) => projectShape(shape, svgWidth, svgHeight));
}

// src/pptx/render/chart-view-model-kinds.ts
function chartPreserveAspectRatio(kind) {
  return kind === "pie" || kind === "doughnut" || kind === "radar" || kind === "regionMap" ? "xMidYMid meet" : "none";
}
function resolveChartKind(chartType) {
  switch (chartType) {
    case "bar":
    case "bar3D":
      return "bar";
    case "line":
    case "line3D":
      return "line";
    case "area":
    case "area3D":
      return "area";
    case "pie":
    case "pie3D":
    case "ofPie":
      return "pie";
    case "doughnut":
      return "doughnut";
    case "scatter":
      return "scatter";
    case "bubble":
      return "bubble";
    case "radar":
    case "radar3D":
      return "radar";
    case "combo":
      return "combo";
    case "stock":
      return "stock";
    case "surface":
    case "surface3D":
      return "surface";
    case "treemap":
      return "treemap";
    case "waterfall":
      return "waterfall";
    case "regionMap":
      return "regionMap";
    case "funnel":
      return "funnel";
    case "sunburst":
      return "sunburst";
    case "histogram":
      return "histogram";
    case "boxWhisker":
      return "boxWhisker";
    default:
      return "unsupported";
  }
}

// src/pptx/render/chart-view-model-manual.ts
function withManualLayouts(vm, chartData, frame) {
  const titleLayout = manualLayoutOf(chartData, "title"), legendLayout = manualLayoutOf(chartData, "legend");
  if (!titleLayout && !legendLayout) {
    return vm;
  }
  const offset = chartFrameToViewOffset(frame, vm);
  let next = vm;
  if (titleLayout && vm.title !== void 0) {
    const anchor = manualTitleAnchor(titleLayout, frame, vm.title, {
      x: vm.titleX + offset.x,
      y: vm.titleY + offset.y
    });
    if (anchor) {
      next = { ...next, titleX: anchor.x - offset.x, titleY: anchor.y - offset.y };
    }
  }
  if (legendLayout && vm.legend.length > 0) {
    const anchor = manualLegendAnchor(
      legendLayout,
      frame,
      vm.legend.length,
      vm.legendAnchor === "start",
      { x: vm.legendX + offset.x, y: vm.legendY + offset.y }
    );
    if (anchor) {
      next = { ...next, legendX: anchor.x - offset.x, legendY: anchor.y - offset.y };
    }
  }
  return next;
}

// src/pptx/render/chart-pie-label-helpers.ts
function labelTextStyle(content, defaults) {
  const fontWeight = content.bold !== void 0 ? content.bold ? "bold" : "normal" : defaults.fontWeight;
  return {
    fontSize: content.fontSize !== void 0 ? chartFontPx(content.fontSize) : defaults.fontSize,
    ...fontWeight !== void 0 ? { fontWeight } : {},
    ...content.fontFamily ? { fontFamily: content.fontFamily } : {}
  };
}
function applyManualDrag(point, pointIndex, params) {
  const { layoutFor, frame, svgWidth, svgHeight } = params;
  if (!layoutFor || !frame || svgWidth === void 0 || svgHeight === void 0) {
    return point;
  }
  const layout = layoutFor(pointIndex);
  const viewOffset = chartFrameToViewOffset(frame, { svgWidth, svgHeight });
  const framePoint = { x: point.x + viewOffset.x, y: point.y + viewOffset.y };
  const shifted = chart.applyLabelManualLayout(layout, frame, framePoint);
  return { x: shifted.x - viewOffset.x, y: shifted.y - viewOffset.y };
}
function leaderLine2(slice, cx, cy, outerR, to, style) {
  return {
    kind: "line",
    x1: cx + outerR * Math.cos(slice.midAngle),
    y1: cy + outerR * Math.sin(slice.midAngle),
    x2: to.x,
    y2: to.y,
    stroke: style?.strokeColor ?? "#94a3b8",
    strokeWidth: 0.75
  };
}

// src/pptx/render/chart-pie-labels.ts
var LEADER_LENGTH = 14;
function isOutsidePosition(position) {
  return position === "outEnd" || position === "bestFit";
}
function buildPieDataLabels(params) {
  const {
    slices,
    values,
    cx,
    cy,
    outerR,
    position,
    showLeaderLines,
    numberFormat,
    labelText,
    leaderLineStyle,
    decorate
  } = params;
  const labels = [];
  const leaderLines = [];
  const boxes = [];
  const push = (i, label, midAngle) => {
    labels.push(...splitLabelLines(label));
    const r = params.targetRadius ?? outerR;
    if (decorate) {
      const target = { x: cx + r * Math.cos(midAngle), y: cy + r * Math.sin(midAngle) };
      boxes.push(...decorate(i, label, target));
    }
  };
  const pendingOutside = [];
  const placeBestFit = (i, slice, label, auto, nudged = auto) => {
    const moved = applyManualDrag(nudged, i, params);
    push(i, { ...label, x: moved.x, y: moved.y }, slice.midAngle);
    if (showLeaderLines !== false && (moved.x !== auto.x || moved.y !== auto.y)) {
      leaderLines.push(leaderLine2(slice, cx, cy, outerR, moved, leaderLineStyle));
    }
  };
  slices.forEach((slice, i) => {
    const val = values[i];
    if (val === void 0) {
      return;
    }
    const resolved = labelText ? labelText(i, val) : { text: formatAxisValue2(val, numberFormat) };
    if (resolved === void 0) {
      return;
    }
    const { text, color } = resolved;
    const pointPosition = params.positionFor?.(i) ?? position;
    if (pointPosition === "bestFit" && !params.doughnut) {
      const label = {
        kind: "text",
        x: 0,
        y: 0,
        text,
        fill: color ?? "#334155",
        textAnchor: "middle",
        dominantBaseline: "central",
        ...labelTextStyle(resolved, { fontSize: DEFAULT_CHART_DATA_LABEL_PX })
      };
      const { w, h } = dataLabelBoxSize(label);
      const auto = chart.placeBestFitLabel({ ...slice, outerR }, w, h);
      if (!auto.inside) {
        pendingOutside.push({ i, slice, label, auto, w, h });
        return;
      }
      placeBestFit(i, slice, label, auto);
      return;
    }
    if (!isOutsidePosition(pointPosition)) {
      const { x, y } = applyManualDrag({ x: slice.labelX, y: slice.labelY }, i, params);
      push(
        i,
        {
          kind: "text",
          x,
          y,
          text,
          fill: color ?? "#ffffff",
          textAnchor: "middle",
          dominantBaseline: "central",
          ...labelTextStyle(resolved, {
            fontSize: DEFAULT_CHART_DATA_LABEL_PX,
            fontWeight: "bold"
          })
        },
        slice.midAngle
      );
      return;
    }
    const cos = Math.cos(slice.midAngle);
    const sin = Math.sin(slice.midAngle);
    const autoLabelX = cx + (outerR + LEADER_LENGTH) * cos;
    const autoLabelY = cy + (outerR + LEADER_LENGTH) * sin;
    const { x: labelX, y: labelY } = applyManualDrag({ x: autoLabelX, y: autoLabelY }, i, params);
    const anchor = cos >= 0 ? "start" : "end";
    push(
      i,
      {
        kind: "text",
        x: labelX + (cos >= 0 ? 2 : -2),
        y: labelY,
        text,
        fill: color ?? "#334155",
        textAnchor: anchor,
        dominantBaseline: "central",
        ...labelTextStyle(resolved, { fontSize: DEFAULT_CHART_DATA_LABEL_PX })
      },
      slice.midAngle
    );
    if (showLeaderLines !== false) {
      leaderLines.push(
        leaderLine2(slice, cx, cy, outerR, { x: labelX, y: labelY }, leaderLineStyle)
      );
    }
  });
  const nudges = chart.nudgeOutsideLabels(
    pendingOutside.map((p) => ({ id: p.i, x: p.auto.x, y: p.auto.y, w: p.w, h: p.h })),
    { cx, cy, r: outerR },
    0,
    params.svgHeight ?? Number.POSITIVE_INFINITY
  );
  for (const p of pendingOutside) {
    const nudge = nudges.find((n) => n.id === p.i);
    placeBestFit(p.i, p.slice, p.label, p.auto, {
      x: p.auto.x + (nudge?.dx ?? 0),
      y: p.auto.y + (nudge?.dy ?? 0)
    });
  }
  return { labels, leaderLines, boxes };
}

// src/pptx/render/chart-view-model-points.ts
function computePieSlicePath(cx, cy, outerR, innerR, startAngle, endAngle) {
  const largeArc = endAngle - startAngle > Math.PI ? 1 : 0, x1 = cx + outerR * Math.cos(startAngle), y1 = cy + outerR * Math.sin(startAngle), x2 = cx + outerR * Math.cos(endAngle), y2 = cy + outerR * Math.sin(endAngle);
  let d;
  if (innerR > 0) {
    const ix1 = cx + innerR * Math.cos(startAngle), iy1 = cy + innerR * Math.sin(startAngle), ix2 = cx + innerR * Math.cos(endAngle), iy2 = cy + innerR * Math.sin(endAngle);
    d = `M${x1},${y1} A${outerR},${outerR} 0 ${largeArc} 1 ${x2},${y2} L${ix2},${iy2} A${innerR},${innerR} 0 ${largeArc} 0 ${ix1},${iy1} Z`;
  } else {
    d = `M${cx},${cy} L${x1},${y1} A${outerR},${outerR} 0 ${largeArc} 1 ${x2},${y2} Z`;
  }
  const midAngle = (startAngle + endAngle) / 2, labelR = innerR > 0 ? (innerR + outerR) / 2 : outerR * 0.7, labelX = cx + labelR * Math.cos(midAngle), labelY = cy + labelR * Math.sin(midAngle);
  return { d, midAngle, labelX, labelY, startAngle, endAngle, cx, cy };
}
var PIE_AUTO_INSET_PX = 6.7;
function computePieLayout(elementWidth, elementHeight, chartData, isDoughnut) {
  const size = Math.min(Math.max(elementWidth, 1), Math.max(elementHeight, 1)), titleOffset = chartTitleReservePx(chartData), legendOffset = chartData.style?.hasLegend ? 20 : 0;
  let cx = size / 2, cy = titleOffset + (size - titleOffset - legendOffset) / 2, outerR = Math.max((size - titleOffset - legendOffset) * 0.42 - PIE_AUTO_INSET_PX, 0);
  const offset = chartFrameToViewOffset(
    { width: elementWidth, height: elementHeight },
    { svgWidth: size, svgHeight: size }
  ), manual = chart.resolveManualLayoutRect(
    manualLayoutOf(chartData, "plotArea"),
    { width: elementWidth, height: elementHeight },
    {
      x: offset.x + cx - outerR,
      y: offset.y + cy - outerR,
      width: 2 * outerR,
      height: 2 * outerR
    }
  );
  if (manual) {
    cx = manual.x + manual.width / 2 - offset.x;
    cy = manual.y + manual.height / 2 - offset.y;
    outerR = Math.min(manual.width, manual.height) / 2;
  }
  const holeRatio = isDoughnut && chartData.doughnutHoleSize !== void 0 ? Math.min(Math.max(chartData.doughnutHoleSize, 10), 90) / 100 : 0.55, innerR = isDoughnut ? outerR * holeRatio : 0;
  return { cx, cy, outerR, innerR, size };
}
function computePieSlices(values, cx, cy, outerR, innerR, options) {
  const total = values.reduce((s, v) => s + Math.abs(v), 0) || 1;
  let cumAngle = options?.startAngle ?? -Math.PI / 2;
  return values.map((val, i) => {
    const sliceAngle = Math.abs(val) / total * Math.PI * 2, startAngle = cumAngle;
    cumAngle += sliceAngle;
    const explosion = options?.explosions?.[i] ?? 0;
    if (explosion > 0) {
      const mid = (startAngle + cumAngle) / 2, offset = outerR * (explosion / 100);
      return computePieSlicePath(
        cx + Math.cos(mid) * offset,
        cy + Math.sin(mid) * offset,
        outerR,
        innerR,
        startAngle,
        cumAngle
      );
    }
    return computePieSlicePath(cx, cy, outerR, innerR, startAngle, cumAngle);
  });
}
function seriesXValues(chartData, series) {
  if (series.xValues && series.xValues.length > 0) {
    return series.xValues;
  }
  const fromCategories = chartData.categories.map(Number);
  return fromCategories.length > 0 ? fromCategories : void 0;
}
function computeScatterXDomain(perSeriesXValues) {
  const finite = [];
  for (const values of perSeriesXValues) {
    for (const value of values ?? []) {
      if (Number.isFinite(value)) {
        finite.push(value);
      }
    }
  }
  if (finite.length === 0) {
    return void 0;
  }
  const min = Math.min(...finite);
  return { min, span: Math.max(Math.max(...finite) - min, 1) };
}
function computeScatterDots(values, maxXIndex, layout, range, xValues, xDomain) {
  const finiteX = xValues?.slice(0, values.length).filter(Number.isFinite), minX = xDomain ? xDomain.min : finiteX?.length ? Math.min(...finiteX) : 0, spanX = xDomain ? xDomain.span : finiteX?.length ? Math.max(Math.max(...finiteX) - minX, 1) : maxXIndex;
  return values.map((val, i) => ({
    cx: layout.plotLeft + (spanX > 0 ? (Number.isFinite(xValues?.[i]) ? xValues[i] - minX : i) / spanX : 0) * layout.plotWidth,
    cy: valueToY2(val, range, layout.plotTop, layout.plotBottom)
  }));
}

// src/pptx/render/chart-view-model-pie.ts
function buildFallbackViewModel(width, height, label) {
  const svgWidth = Math.max(width, 1), svgHeight = Math.max(height, 1);
  return {
    svgWidth,
    svgHeight,
    // No chart data to read a fill from, so the historical wash stands.
    areaFill: DEFAULT_CHART_AREA_FILL,
    title: void 0,
    titleX: svgWidth / 2,
    titleY: 14,
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: [],
    primitives: [
      {
        kind: "rect",
        x: 4,
        y: 4,
        w: svgWidth - 8,
        h: svgHeight - 8,
        fill: "#f1f5f9",
        rx: 4
      }
    ],
    dataLabels: [
      {
        kind: "text",
        x: svgWidth / 2,
        y: svgHeight / 2,
        text: label,
        fontSize: 10,
        fill: "#94a3b8",
        textAnchor: "middle",
        dominantBaseline: "central"
      }
    ],
    legend: [],
    legendX: svgWidth / 2,
    legendY: svgHeight - 8,
    legendAnchor: "middle"
  };
}
function buildPieViewModel(element, chartData, categoryLabels, isDoughnut) {
  const { cx, cy, outerR, innerR, size } = computePieLayout(
    element.width,
    element.height,
    chartData,
    isDoughnut
  ), svgWidth = Math.max(size, 100), svgHeight = Math.max(size, 60), pieSeries = chartData.series[0], values = pieSeries?.values ?? [], startAngle = -Math.PI / 2 + (chartData.firstSliceAngle ?? 0) * Math.PI / 180, explosions = pieSeries ? values.map((_v, i) => resolveDataPointExplosion(pieSeries, i)) : void 0, slices = computePieSlices(values, cx, cy, outerR, innerR, { startAngle, explosions }), primitives = slices.map(
    ({ d }, i) => ({
      kind: "path",
      d,
      // Pie/doughnut vary colours per slice (c:varyColors defaults on), so each
      // slice takes its palette colour, with a per-point c:dPt fill overriding.
      fill: flatSliceFill(chartData, i),
      stroke: "#ffffff",
      strokeWidth: 1.5,
      part: { role: "dataPoint", seriesIndex: 0, pointIndex: i },
      title: buildMarkTooltip(
        pieSeries?.name,
        categoryLabels[i],
        values[i] ?? 0,
        pieSeries?.numberFormat
      )
    })
  ), dataLabels = [];
  if (chartData.style?.hasDataLabels) {
    const percentBase = values.reduce((total, entry) => total + Math.abs(entry), 0), labelResult = buildPieDataLabels({
      slices,
      values,
      cx,
      cy,
      outerR,
      position: chartData.style.dataLabels?.position,
      // PowerPoint writes a pie's `c:dLblPos` on the series (`c:ser/c:dLbls`),
      // which the chart-level `position` above never saw.
      positionFor: pieSeries ? (pointIndex) => resolveLabelPosition(chartData, pieSeries, pointIndex) : void 0,
      doughnut: isDoughnut,
      showLeaderLines: chartData.style.dataLabels?.showLeaderLines,
      // Series-level `c:ser/c:dLbls` (where PowerPoint actually writes the
      // leader-line style, see chart-data-label-parser.ts) overrides the
      // chart-type-level group, matching the point > series > chart-type
      // cascade every other data-label field already follows.
      leaderLineStyle: pieSeries?.dataLabelOptions?.leaderLineStyle ?? chartData.style.dataLabels?.leaderLineStyle,
      numberFormat: chartData.series[0]?.numberFormat,
      labelText: pieSeries ? pieLabelContent(chartData, pieSeries, percentBase) : void 0,
      layoutFor: pieSeries ? (pointIndex) => pieSeries.dataLabels?.find((label) => label.idx === pointIndex)?.layout : void 0,
      frame: { width: element.width, height: element.height },
      svgWidth,
      svgHeight,
      // COM (callouts-com.pptx): a pie callout points at the rim, a
      // doughnut's at the middle of its ring. A dragged doughnut label
      // also gets a leader line; the pie's own come from `c:leaderLines`.
      targetRadius: isDoughnut ? (innerR + outerR) / 2 : outerR,
      decorate: pieSeries ? (pointIndex, label, target) => buildDataLabelDecorations(
        chartData,
        pieSeries,
        label,
        target,
        isDoughnut && Boolean(findPointLabel(pieSeries, pointIndex)?.layout)
      ) : void 0
    });
    dataLabels.push(...labelResult.labels);
    primitives.push(...labelResult.leaderLines, ...labelResult.boxes);
  }
  const { legend, legendX, legendY, legendAnchor, ...head } = pieChrome(
    chartData,
    categoryLabels,
    svgWidth,
    svgHeight
  );
  return {
    svgWidth,
    svgHeight,
    ...head,
    primitives,
    dataLabels,
    legend,
    legendX,
    legendY,
    legendAnchor
  };
}
function pieLabelContent(chartData, pieSeries, percentBase) {
  return (pointIndex, value) => {
    const built = buildDataLabelText({
      chartData,
      series: pieSeries,
      pointIndex,
      value,
      percentBase
    });
    if (!built) {
      return void 0;
    }
    const style = resolveDataLabelTextStyle(chartData, pieSeries, pointIndex);
    const fontFamily = chartTextFontFamily(style);
    return {
      ...built,
      ...fontFamily ? { fontFamily } : {},
      ...style?.fontSize !== void 0 ? { fontSize: style.fontSize } : {},
      ...style?.bold !== void 0 ? { bold: style.bold } : {},
      // The label's own `txPr` colour (a number-format colour wins).
      ...!built.color && style?.color ? { color: style.color } : {}
    };
  };
}
function flatSliceFill(chartData, i) {
  const pieSeries = chartData.series[0];
  return pieSeries ? resolveVaryColorFill(pieSeries, i, paletteColor2(i, chartData.colorPalette)) : paletteColor2(i, chartData.colorPalette);
}
function pieChrome(chartData, categoryLabels, svgWidth, svgHeight, sliceFill = (i) => flatSliceFill(chartData, i)) {
  const legendPos = chartData.style?.legendPosition ?? "b", legend = categoryLabels.map((label, i) => ({ color: sliceFill(i), label }));
  let legendX = svgWidth / 2;
  let legendY = svgHeight - 8;
  let legendAnchor = "middle";
  if (legendPos === "t") {
    legendY = chartData.style?.hasTitle ? 24 : 8;
  } else if (resolveLegendPlacement(legendPos).overlaysPlot) {
    legendX = svgWidth - 75;
    legendY = chartData.style?.hasTitle ? chartTitleReservePx(chartData) + 4 : 8;
    legendAnchor = "start";
  }
  const title = resolveChartTitleText(chartData);
  return {
    title,
    titleX: svgWidth / 2,
    titleY: 14,
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: [],
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor
  };
}
var CHART_INSET = 8;
var LEGEND_RESERVE = 20;
var CENTRAL_BASELINE = 0.35;
var DEFAULT_LEADER = "#94a3b8";
function pie3DSliceFill(chartData, pointIndex) {
  const series = chartData.series[0];
  const vary = chartData.varyColors !== false;
  return (series && findDataPoint(series, pointIndex)?.spPr?.fillColor) ?? series?.color ?? paletteColor2(vary ? pointIndex : 0, chartData.colorPalette);
}
function sliceOutline(chartData, series, pointIndex) {
  const point = series.dataPoints?.find((p) => p.idx === pointIndex)?.spPr;
  if (point?.lineNoFill) {
    return { stroke: "none", strokeWidth: 0 };
  }
  if (point?.strokeColor) {
    return {
      stroke: point.strokeColor,
      strokeWidth: (point.strokeWidth ?? series.lineWidth ?? 0.75) * CHART_PX_PER_PT
    };
  }
  if (series.lineNoFill) {
    return { stroke: "none", strokeWidth: 0 };
  }
  const line2 = chartData.elementFormats?.["series:0"]?.line;
  if (line2?.kind === "solid" && line2.color) {
    return {
      stroke: line2.color,
      strokeWidth: (series.lineWidth ?? line2.width ?? 0.75) * CHART_PX_PER_PT
    };
  }
  return { stroke: "#ffffff", strokeWidth: 1 };
}
function pie3DPlot(element, chartData) {
  const title = chartTitleReservePx(chartData);
  const legend = chartData.style?.hasLegend ? LEGEND_RESERVE : 0;
  const auto = {
    x: CHART_INSET,
    y: CHART_INSET + title,
    width: Math.max(1, element.width - CHART_INSET * 2),
    height: Math.max(1, element.height - CHART_INSET * 2 - title - legend)
  };
  const manual = chart.resolveManualLayoutRect(
    manualLayoutOf(chartData, "plotArea"),
    { width: element.width, height: element.height },
    auto
  );
  const rect = manual ?? auto;
  return { x: rect.x, y: rect.y, w: rect.width, h: rect.height, manual: !!manual };
}
function pie3DLabel({ chartData, series, geometry, frame }, slice, content) {
  const i = slice.index;
  const position = resolveLabelPosition(chartData, series, i);
  const layout = findPointLabel(series, i)?.layout;
  const moved = chart.hasManualLayoutFields(layout);
  const outside = chart.chart3DPieLabelOutside(position, moved, slice.sweep);
  const base = {
    kind: "text",
    x: 0,
    y: 0,
    text: content.text,
    fill: content.color ?? (outside ? "#334155" : "#ffffff"),
    textAnchor: "middle",
    dominantBaseline: "central",
    ...labelTextStyle(content, {
      fontSize: DEFAULT_CHART_DATA_LABEL_PX,
      ...outside ? {} : { fontWeight: "bold" }
    })
  };
  const box = dataLabelBoxSize(base);
  const text = { w: box.w - DATA_LABEL_PAD_X * 2, h: box.h };
  const at = outside ? chart.chart3DPieOutsideLabel(slice, geometry, text) : { ...chart.chart3DPieInsideLabel(slice, geometry, position), rim: void 0 };
  const placed = chart.applyLabelManualLayout(layout, frame, { x: at.x, y: at.y });
  const label = { ...base, x: placed.x, y: placed.y };
  const rim = at.rim ?? {
    x: slice.scx + geometry.rx * Math.cos(slice.mid),
    y: slice.scy + geometry.ry * Math.sin(slice.mid)
  };
  const decorations = buildDataLabelDecorations(chartData, series, label, rim, false);
  const showLeaders = series.dataLabelOptions?.showLeaderLines ?? chartData.style?.dataLabels?.showLeaderLines;
  if (outside && moved && showLeaders !== false) {
    const lines = content.text.split("\n").length;
    const step = label.fontSize * DATA_LABEL_LINE_HEIGHT;
    const points = chart.chart3DPieLeader(
      rim,
      placed,
      {
        w: text.w,
        h: lines * step,
        lines,
        baseline: step / 2 + label.fontSize * CENTRAL_BASELINE
      },
      true
    );
    const style = series.dataLabelOptions?.leaderLineStyle ?? chartData.style?.dataLabels?.leaderLineStyle;
    decorations.unshift({
      kind: "polyline",
      points: points.map((p) => `${p.x},${p.y}`).join(" "),
      fill: "none",
      stroke: style?.strokeColor ?? DEFAULT_LEADER,
      strokeWidth: style?.strokeWidth ? style.strokeWidth * CHART_PX_PER_PT : 0.75
    });
  }
  return { label, decorations };
}
function buildPie3DViewModel(element, chartData, categoryLabels) {
  const svgWidth = Math.max(element.width, 1);
  const svgHeight = Math.max(element.height, 1);
  const chrome = pieChrome(
    chartData,
    categoryLabels,
    svgWidth,
    svgHeight,
    (i) => pie3DSliceFill(chartData, i)
  );
  const series = chartData.series[0];
  if (!series) {
    return { svgWidth, svgHeight, ...chrome, primitives: [], dataLabels: [] };
  }
  const values = series.values.map((v) => Number.isFinite(v) ? Math.abs(v) : null);
  const percentBase = values.reduce((sum, v) => sum + (v ?? 0), 0);
  const labelText = chartData.style?.hasDataLabels === true ? pieLabelContent(chartData, series, percentBase) : void 0;
  const contents = values.map(
    (v, i) => v !== null && v > 0 && labelText ? labelText(i, series.values[i] ?? 0) : void 0
  );
  const plot = pie3DPlot(element, chartData);
  const fit = chart.chart3DPieFitArea(
    plot,
    plot.manual,
    contents.some((c) => c !== void 0)
  );
  const explosions = values.map((_v, i) => resolveDataPointExplosion(series, i) / 100);
  const maximum = Math.max(0, ...explosions);
  const view = chartData.view3D ?? {};
  const geometry = chart.chart3DPieGeometry(fit, view, maximum);
  const start = (chartData.firstSliceAngle ?? 0) + (view.rotY ?? 0) % 360;
  const slices = chart.chart3DPieSlices(geometry, values, explosions, start);
  const primitives = [];
  for (const { slice, part } of chart.chart3DPiePaintOrder(slices, maximum > 0)) {
    const i = slice.index;
    const fill = pie3DSliceFill(chartData, i);
    const ref = { role: "dataPoint", seriesIndex: 0, pointIndex: i };
    const title = buildMarkTooltip(
      series.name,
      categoryLabels[i],
      series.values[i] ?? 0,
      series.numberFormat
    );
    if (part === "walls") {
      for (const wall of slice.walls) {
        const shade2 = chart.shadeChart3DFace(fill, wall.face === "cut" ? "left" : "right");
        primitives.push({
          kind: "polygon",
          points: wall.points,
          fill: shade2,
          stroke: shade2,
          strokeWidth: 0.5,
          part: ref,
          title
        });
      }
    } else {
      primitives.push({
        kind: "path",
        d: slice.top,
        fill,
        ...sliceOutline(chartData, series, i),
        part: ref,
        title
      });
    }
  }
  const dataLabels = [];
  const context = {
    chartData,
    series,
    geometry,
    frame: { width: element.width, height: element.height }
  };
  for (const slice of slices) {
    const content = contents[slice.index];
    if (!content) continue;
    const { label, decorations } = pie3DLabel(context, slice, content);
    dataLabels.push(label);
    primitives.push(...decorations);
  }
  return { svgWidth, svgHeight, ...chrome, primitives, dataLabels };
}
function categoryAxisBand(chartData) {
  const axis = chartData.axes?.find(
    (candidate) => candidate.axisType === "catAx" || candidate.axisType === "dateAx"
  ), fontPx = axis?.fontSize !== void 0 ? chartFontPx(axis.fontSize) : DEFAULT_CHART_TEXT_PX, offset = 4 + 8 * ((axis?.labelOffset ?? 100) / 100);
  return Math.max(24, offset + fontPx * 1.2);
}
function hasDisplayUnitsCaption(chartData) {
  const axis = chartData.axes?.find((a) => a.axisType === "valAx" && a.axPos !== "r");
  return Boolean(axis?.displayUnits) && axis?.displayUnitsLabel !== null;
}
function leftAxisBand(leftCategoryLabelWidth) {
  return Math.max(40, (leftCategoryLabelWidth ?? 0) + 4);
}
function computePlotLayout(elementWidth, elementHeight, chartData, hasAxes, options) {
  const svgWidth = Math.max(1, elementWidth), svgHeight = Math.max(1, elementHeight);
  let plotLeft = hasAxes ? 8 + leftAxisBand(options?.leftCategoryLabelWidth) : 8, plotTop = 8, plotRight = svgWidth - 8, plotBottom = svgHeight - (hasAxes ? categoryAxisBand(chartData) : 8);
  if (hasAxes && options?.categoryAxisAtTop) {
    plotBottom = svgHeight - 8;
    plotTop += categoryAxisBand(chartData);
  }
  const style = chartData.style, legendPos = style?.legendPosition ?? "b";
  plotTop += chartTitleReservePx(chartData);
  if (style?.hasLegend) {
    ({ plotLeft, plotTop, plotRight, plotBottom } = reserveLegendSpace(legendPos, {
      plotLeft,
      plotTop,
      plotRight,
      plotBottom
    }));
  }
  if (hasAxes && hasDisplayUnitsCaption(chartData)) {
    plotLeft += 20;
  }
  if (options?.hasSecondaryValueAxis || options?.valueLabelsAtRight) {
    plotRight -= 40;
  }
  if (options?.hasSecondaryCategoryAxis) {
    plotTop += 16;
  }
  const tableMetrics = options?.hasDataTable ? resolveDataTableMetrics(chartData) : void 0;
  if (tableMetrics) {
    if (hasAxes && !options?.categoryAxisAtTop) {
      plotBottom += categoryAxisBand(chartData) - 8;
    }
    plotBottom -= tableMetrics.height;
    plotLeft = Math.max(plotLeft, 8 + tableMetrics.keyW);
  }
  const autoPlotHeight = Math.max(plotBottom - plotTop, 1);
  const plotLayout = manualLayoutOf(chartData, "plotArea"), manual = chart.resolveManualPlotRect(
    plotLayout,
    { width: svgWidth, height: svgHeight },
    { x: plotLeft, y: plotTop, width: plotRight - plotLeft, height: plotBottom - plotTop },
    {
      left: hasAxes ? leftAxisBand(options?.leftCategoryLabelWidth) : 0,
      top: 0,
      right: 0,
      bottom: hasAxes ? categoryAxisBand(chartData) - 8 : 0
    }
  );
  if (plotLayout && manual) {
    plotLeft = manual.x;
    plotTop = manual.y;
    plotRight = manual.x + manual.width;
    plotBottom = manual.y + manual.height;
  }
  const plotWidth = Math.max(plotRight - plotLeft, 1), plotHeight = Math.max(plotBottom - plotTop, 1);
  return {
    svgWidth,
    svgHeight,
    plotLeft,
    plotTop,
    plotRight: plotLeft + plotWidth,
    plotBottom: plotTop + plotHeight,
    plotWidth,
    plotHeight,
    autoPlotHeight
  };
}

// src/pptx/render/chart-view-model-radar.ts
var RADAR_RINGS = 4;
var RADAR_RING_COLOR = "#cbd5e1";
var RADAR_SPOKE_COLOR = "#94a3b8";
var RADAR_LABEL_COLOR = "#64748b";
var RADAR_LABEL_RADIAL_EM = 3.5;
var clamp2 = (v, lo, hi) => Math.min(Math.max(v, lo), Math.max(lo, hi));
function buildRadarViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, false), cx = layout.plotLeft + layout.plotWidth / 2, cy = layout.plotTop + layout.plotHeight / 2, radius = Math.max(Math.min(layout.plotWidth, layout.plotHeight) / 2 - 4, 1), catCount = Math.max(categoryLabels.length, 1), maxVal = Math.max(1, ...chartData.series.flatMap((s) => s.values.map((v) => Math.abs(v)))), primitives = [], perimeterLabels = [];
  for (let r = 1; r <= RADAR_RINGS; r++) {
    const rr = radius * r / RADAR_RINGS;
    primitives.push({
      kind: "polygon",
      points: chart.radarRingPoints(cx, cy, rr, catCount),
      fill: "none",
      stroke: RADAR_RING_COLOR,
      strokeWidth: 0.5,
      dashArray: r < RADAR_RINGS ? "3 2" : void 0
    });
  }
  for (let i = 0; i < catCount; i++) {
    const angle = chart.radarAngle(i, catCount);
    primitives.push({
      kind: "line",
      x1: cx,
      y1: cy,
      x2: cx + radius * Math.cos(angle),
      y2: cy + radius * Math.sin(angle),
      stroke: RADAR_SPOKE_COLOR,
      strokeWidth: 0.5
    });
    const labelR = radius + 10;
    perimeterLabels.push({
      kind: "text",
      x: cx + labelR * Math.cos(angle),
      y: cy + labelR * Math.sin(angle),
      text: categoryLabels[i] ?? "",
      fontSize: DEFAULT_CHART_TEXT_PX,
      fill: RADAR_LABEL_COLOR,
      textAnchor: "middle",
      dominantBaseline: "central"
    });
  }
  const radarStyle = chartData.radarStyle ?? "marker", polygonFill = radarStyle === "standard" ? "none" : void 0, polygonOpacity = radarStyle === "filled" ? 0.6 : radarStyle === "standard" ? void 0 : 0.2;
  const dataLabels = [], labelBoxes = [], frame = { width: layout.svgWidth, height: layout.svgHeight };
  chartData.series.forEach((series, si) => {
    const c = seriesColor2(series, si, chartData.colorPalette), pts = chart.computeRadarPoints(series.values, maxVal, radius, cx, cy, catCount);
    if (pts.length === 0) {
      return;
    }
    const pointsStr = pts.map((p) => `${p.x.toFixed(2)},${p.y.toFixed(2)}`).join(" ");
    primitives.push({
      kind: "polygon",
      points: pointsStr,
      fill: polygonFill ?? c,
      opacity: polygonOpacity,
      stroke: c,
      strokeWidth: 1.5,
      part: { role: "series", seriesIndex: si },
      title: series.name.length > 0 ? series.name : void 0
    });
    if (radarStyle === "marker") {
      pts.forEach((p, vi) => {
        primitives.push({
          kind: "circle",
          cx: p.x,
          cy: p.y,
          r: 3,
          fill: c,
          part: { role: "dataPoint", seriesIndex: si, pointIndex: vi },
          title: buildMarkTooltip(
            series.name,
            categoryLabels[vi],
            series.values[vi] ?? 0,
            series.numberFormat
          )
        });
      });
    }
    if (chartData.style?.hasDataLabels) {
      pts.forEach((p, vi) => {
        const val = series.values[vi], label = val === void 0 ? void 0 : buildDataLabelText({ chartData, series, pointIndex: vi, value: val });
        if (label === void 0) {
          return;
        }
        const font = dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, vi)), fontSize = font.fontSize ?? DEFAULT_CHART_DATA_LABEL_PX;
        let anchor;
        if (resolveLabelPosition(chartData, series, vi) === void 0) {
          const angle = chart.radarAngle(vi, catCount), out = RADAR_LABEL_RADIAL_EM * fontSize, auto = {
            x: clamp2(p.x + out * Math.cos(angle), fontSize, frame.width - fontSize),
            y: clamp2(p.y + out * Math.sin(angle), fontSize, frame.height - fontSize)
          };
          anchor = {
            ...chart.applyLabelManualLayout(findPointLabel(series, vi)?.layout, frame, auto),
            textAnchor: "middle",
            dominantBaseline: "central"
          };
        } else {
          anchor = resolveMarkerLabelPlacement(chartData, series, vi, p, frame, 7);
        }
        pushPointLabel(dataLabels, labelBoxes, chartData, series, vi, p, {
          kind: "text",
          ...anchor,
          text: label.text,
          fontSize: DEFAULT_CHART_DATA_LABEL_PX,
          fill: label.color ?? "#334155",
          ...font
        });
      });
    }
  });
  const legendPos = chartData.style?.legendPosition ?? "b", { legend, legendX, legendY, legendAnchor } = buildLegend(
    chartData.series,
    chartData.colorPalette,
    layout.svgWidth,
    legendPos,
    layout.svgHeight,
    layout.plotTop
  ), title = resolveChartTitleText(chartData);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: perimeterLabels,
    primitives: [...primitives, ...labelBoxes],
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor
  };
}
var REGION_LEGEND_BANDS = 32;
function buildRegionMapColorLegend(params) {
  const { svgWidth, legendY, minVal, maxVal, colorScale, attribution, svgHeight } = params;
  const primitives = [];
  const barW = Math.min(svgWidth * 0.4, 160);
  const barX = (svgWidth - barW) / 2;
  for (let band2 = 0; band2 < REGION_LEGEND_BANDS; band2++) {
    primitives.push({
      kind: "rect",
      x: barX + band2 / REGION_LEGEND_BANDS * barW,
      y: legendY,
      // A hair of overlap: adjacent rects on fractional pixel boundaries
      // otherwise leave hairline gaps once the slide's zoom transform lands.
      w: barW / REGION_LEGEND_BANDS + 0.5,
      h: 8,
      fill: colorScale((band2 + 0.5) / REGION_LEGEND_BANDS)
    });
  }
  primitives.push(
    {
      kind: "text",
      x: barX,
      y: legendY + 18,
      text: formatAxisValue2(minVal),
      fontSize: 7,
      fill: "#64748b",
      textAnchor: "middle"
    },
    {
      kind: "text",
      x: barX + barW,
      y: legendY + 18,
      text: formatAxisValue2(maxVal),
      fontSize: 7,
      fill: "#64748b",
      textAnchor: "middle"
    }
  );
  if (attribution) {
    primitives.push({
      kind: "text",
      x: svgWidth - 4,
      y: svgHeight - 4,
      text: attribution,
      fontSize: 5,
      fill: "#64748b",
      textAnchor: "end"
    });
  }
  return primitives;
}

// src/pptx/render/chart-region-map-fallback-table.ts
var FALLBACK_ROW_HEIGHT = 14;
function fallbackTableHeight(unmatchedRows) {
  if (unmatchedRows.length === 0) {
    return 0;
  }
  const maxFallbackRows = Math.min(unmatchedRows.length, 5);
  return (maxFallbackRows + 1) * FALLBACK_ROW_HEIGHT + 8;
}
function buildRegionMapFallbackTable(unmatchedRows, legendY, svgWidth, svgHeight) {
  if (unmatchedRows.length === 0) {
    return [];
  }
  const primitives = [];
  const maxFallbackRows = Math.min(unmatchedRows.length, 5);
  const tableY = legendY + 26;
  const fontSize = Math.min(8, FALLBACK_ROW_HEIGHT * 0.7);
  const colW = Math.min((svgWidth - 20) / 2, 120);
  const tableX = (svgWidth - colW * 2) / 2;
  primitives.push({
    kind: "text",
    x: svgWidth / 2,
    y: tableY,
    text: "Additional regions (not shown on map)",
    fontSize: 7,
    fill: "#94a3b8",
    textAnchor: "middle"
  });
  for (let i = 0; i < maxFallbackRows; i++) {
    const row = unmatchedRows[i];
    if (row === void 0) {
      continue;
    }
    const ry = tableY + FALLBACK_ROW_HEIGHT * (i + 1);
    if (ry + FALLBACK_ROW_HEIGHT > svgHeight) {
      break;
    }
    if (i % 2 === 0) {
      primitives.push({
        kind: "rect",
        x: tableX,
        y: ry - FALLBACK_ROW_HEIGHT + 4,
        w: colW * 2,
        h: FALLBACK_ROW_HEIGHT,
        fill: "#f1f5f9",
        rx: 2
      });
    }
    primitives.push(
      {
        kind: "text",
        x: tableX + 4,
        y: ry,
        text: row.label,
        fontSize,
        fill: "#334155",
        textAnchor: "start"
      },
      {
        kind: "text",
        x: tableX + colW + 4,
        y: ry,
        text: formatAxisValue2(row.value),
        fontSize,
        fill: "#475569",
        textAnchor: "start"
      }
    );
  }
  if (unmatchedRows.length > 5) {
    const moreY = tableY + FALLBACK_ROW_HEIGHT * 6;
    primitives.push({
      kind: "text",
      x: svgWidth / 2,
      y: moreY,
      text: `+${unmatchedRows.length - 5} more regions`,
      fontSize: 6,
      fill: "#94a3b8",
      textAnchor: "middle"
    });
  }
  return primitives;
}

// src/pptx/render/chart-region-map-view.ts
function buildRegionMapViewModel(element, chartData, categoryLabels) {
  const svgWidth = Math.max(element.width, 1);
  const svgHeight = Math.max(element.height, 1);
  const categories = categoryLabels.length > 0 ? categoryLabels : chartData.categories;
  const series = chartData.series[0];
  const options = series?.regionMapOptions;
  const geometry = regionMap.regionMapGeometry(options);
  const regions = geometry.regions;
  const resolve2 = (label) => regions.find(
    (r) => r.entityId === label || r.code === label || r.name.toLowerCase() === label.toLowerCase()
  )?.code ?? regionMap.resolveRegionCode(label);
  const entries = regionMap.buildRegionMapEntries(categories, series?.values ?? [], options, resolve2);
  const values = entries.map((entry) => entry.value);
  const finiteVals = values.filter((v) => Number.isFinite(v));
  const minVal = finiteVals.length > 0 ? Math.min(...finiteVals) : 0;
  const maxVal = finiteVals.length > 0 ? Math.max(...finiteVals) : 1;
  const valueColorStops = regionMap.resolveValueColorStops(
    options?.valueColors,
    options?.valueColorPositions,
    minVal,
    maxVal
  );
  const colorScale = valueColorStops ? regionMap.buildValueColorScale(valueColorStops) : (t) => regionMap.sequentialColorScale(t, series?.color ?? "#4472C4");
  const regionValueMap = /* @__PURE__ */ new Map();
  const unmatchedRows = [];
  for (const entry of entries) {
    if (entry.code !== void 0) {
      regionValueMap.set(entry.code, {
        value: entry.value,
        label: entry.label,
        sourceIndex: entry.sourceIndex
      });
    } else {
      unmatchedRows.push({ label: entry.label, value: entry.value });
    }
  }
  const legendHeight = 30;
  const fallbackTableH = fallbackTableHeight(unmatchedRows);
  const titleH = chartData.title ? 22 : 0;
  const mapAreaH = Math.max(svgHeight - titleH - legendHeight - fallbackTableH - 8, 80);
  const viewBounds = regionMap.regionViewBounds(options?.viewedRegionType, regionValueMap, regions);
  const viewWidth = Math.max(viewBounds.maxX - viewBounds.minX, 1);
  const viewHeight = Math.max(viewBounds.maxY - viewBounds.minY, 1);
  const mapScale = Math.min((svgWidth - 20) / viewWidth, mapAreaH / viewHeight);
  const mapOffsetX = (svgWidth - viewWidth * mapScale) / 2 - viewBounds.minX * mapScale;
  const mapOffsetY = titleH + 4 - viewBounds.minY * mapScale;
  const primitives = [];
  primitives.push({
    kind: "rect",
    x: 0,
    y: 0,
    w: svgWidth,
    h: svgHeight,
    fill: "#f8fafc",
    rx: 4
  });
  const titlePrimitive = chartData.title ? {
    kind: "text",
    x: svgWidth / 2,
    y: 16,
    text: chartData.title,
    fontSize: 12,
    fill: "#334155",
    textAnchor: "middle",
    fontWeight: "bold",
    dominantBaseline: "auto"
  } : void 0;
  for (const region of regions) {
    const entry = regionValueMap.get(region.code);
    let fill = "#e2e8f0";
    if (entry !== void 0) {
      const t = regionMap.normalizeValue(entry.value, minVal, maxVal);
      fill = colorScale(t);
    }
    if (options?.fixedColor) fill = options.fixedColor;
    const scaledPath = regionMap.scalePathD(region.path, mapScale, mapOffsetX, mapOffsetY);
    primitives.push({
      kind: "path",
      d: scaledPath,
      fill,
      stroke: series?.lineWidth && !series.lineNoFill ? series.color ?? "#000000" : "none",
      strokeWidth: series?.lineWidth ?? 0,
      // Hover tooltip. A choropleth prints only the value inside the shape
      // (and only where the shape is big enough), so without this the reader
      // has no way to find out WHICH country a patch of colour is.
      title: entry ? `${region.name}: ${formatAxisValue2(entry.value)}` : region.name,
      ...entry ? {
        part: {
          role: "dataPoint",
          seriesIndex: 0,
          pointIndex: entry.sourceIndex
        }
      } : {}
    });
    const bounds = regionMap.regionBounds(region);
    if (entry !== void 0 && regionMap.shouldRenderRegionLabel(
      options?.regionLabelLayout,
      (bounds.maxX - bounds.minX) * mapScale,
      (bounds.maxY - bounds.minY) * mapScale
    )) {
      const lx = region.labelXY[0] * mapScale + mapOffsetX;
      const ly = region.labelXY[1] * mapScale + mapOffsetY + 4;
      primitives.push({
        kind: "text",
        x: lx,
        y: ly,
        text: region.name,
        fontSize: Math.max(6, 7 * mapScale),
        fill: "#1e293b",
        textAnchor: "middle",
        fontWeight: "bold",
        dominantBaseline: "central"
      });
    }
    if (entry && series && (series.dataLabelOptions || series.dataLabels?.length || chartData.style?.dataLabels)) {
      const label = buildDataLabelText({
        chartData,
        series,
        pointIndex: entry.sourceIndex,
        value: entry.value
      });
      if (label)
        primitives.push({
          kind: "text",
          x: region.labelXY[0] * mapScale + mapOffsetX,
          y: region.labelXY[1] * mapScale + mapOffsetY,
          text: label.text,
          fontSize: 10,
          fill: label.color ?? "#000000",
          textAnchor: "middle"
        });
    }
  }
  const legendY = mapOffsetY + mapAreaH + 4;
  primitives.push(
    ...buildRegionMapColorLegend({
      svgWidth,
      svgHeight,
      legendY,
      minVal,
      maxVal,
      colorScale,
      attribution: options?.attribution
    })
  );
  primitives.push(...buildRegionMapFallbackTable(unmatchedRows, legendY, svgWidth, svgHeight));
  if (geometry.approximate)
    primitives.push({
      kind: "text",
      x: 8,
      y: titleH + 12,
      text: "\u2248",
      fontSize: 8,
      fill: "#595959",
      textAnchor: "start"
    });
  const dataLabels = titlePrimitive !== void 0 ? [titlePrimitive] : [];
  const valueDrag = {
    range: { min: minVal, max: maxVal, span: Math.max(maxVal - minVal, Number.EPSILON) },
    plotTop: mapOffsetY,
    plotBottom: mapOffsetY + mapAreaH
  };
  return {
    reports: geometry.approximate ? ["approximate-country-outlines"] : [],
    svgWidth,
    svgHeight,
    title: void 0,
    // Rendered inline as a dataLabel text primitive above.
    titleX: svgWidth / 2,
    titleY: 14,
    gridlines: [],
    axisLabels: [],
    zeroLine: void 0,
    categoryLabels: [],
    primitives,
    dataLabels,
    legend: [],
    legendX: svgWidth / 2,
    legendY: svgHeight - 8,
    legendAnchor: "middle",
    valueDrag
  };
}
var WF_CONNECTOR_COLOR = "#94a3b8";
function waterfallRoleColors(colorPalette) {
  return {
    increase: paletteColor2(0, colorPalette),
    decrease: paletteColor2(1, colorPalette),
    total: paletteColor2(2, colorPalette)
  };
}
function buildWaterfallViewModel(element, chartData, categoryLabels) {
  const layout = computePlotLayout(element.width, element.height, chartData, true);
  const series = chartData.series[0];
  const values = series?.values ?? [];
  const steps = chart.buildWaterfallSteps(values, series?.waterfallOptions);
  const range = chart.computeWaterfallRange(steps, layout.autoPlotHeight);
  const catCount = Math.max(categoryLabels.length, values.length, 1);
  const barWidth = layout.plotWidth / catCount * 0.6;
  const gap = layout.plotWidth / catCount * 0.2;
  const roles = waterfallRoleColors(chartData.colorPalette);
  const primitives = [];
  const dataLabels = [];
  for (const step of steps) {
    const { sourceIndex, value, startValue, endValue, isSubtotal } = step;
    const barStartY = valueToY2(startValue, range, layout.plotTop, layout.plotBottom);
    const barEndY = valueToY2(endValue, range, layout.plotTop, layout.plotBottom);
    const i = sourceIndex;
    const x = layout.plotLeft + layout.plotWidth / catCount * i + gap;
    const y = Math.min(barStartY, barEndY);
    const h = Math.max(Math.abs(barEndY - barStartY), 1);
    const barColor = isSubtotal ? roles.total : value >= 0 ? roles.increase : roles.decrease;
    primitives.push({
      kind: "rect",
      x,
      y,
      w: barWidth,
      h,
      fill: barColor,
      rx: 1,
      part: { role: "dataPoint", seriesIndex: 0, pointIndex: sourceIndex }
    });
    if (chartData.style?.hasDataLabels) {
      dataLabels.push({
        kind: "text",
        x: x + barWidth / 2,
        y: y - 4,
        text: formatAxisValue2(value),
        fontSize: DEFAULT_CHART_DATA_LABEL_PX,
        fill: "#334155",
        textAnchor: "middle",
        ...series ? dataLabelFontOverride(resolveDataLabelTextStyle(chartData, series, sourceIndex)) : {}
      });
    }
    if (series?.waterfallOptions?.connectorLines !== false && i < values.length - 1) {
      const nextX = layout.plotLeft + layout.plotWidth / catCount * (i + 1) + gap;
      primitives.push({
        kind: "line",
        x1: x + barWidth,
        y1: barEndY,
        x2: nextX,
        y2: barEndY,
        stroke: WF_CONNECTOR_COLOR,
        strokeWidth: 0.8,
        dashArray: "3 2"
      });
    }
  }
  const { gridlines, axisLabels } = buildValueAxisGridlinesAndLabels(
    range,
    layout,
    findValueAxis(chartData.axes)
  );
  const zeroLine = buildZeroLine(range, layout);
  const catLabels = buildCategoryLabels(categoryLabels, layout, "bar");
  const legendPos = chartData.style?.legendPosition ?? "b";
  const legend = [
    { color: roles.increase, label: "Increase", labelKey: "pptx.chart.waterfall.increase" },
    { color: roles.decrease, label: "Decrease", labelKey: "pptx.chart.waterfall.decrease" },
    { color: roles.total, label: "Total", labelKey: "pptx.chart.waterfall.total" }
  ];
  const { legendX, legendY, legendAnchor } = resolveLegendAnchorPosition(
    layout.svgWidth,
    layout.svgHeight,
    layout.plotTop,
    legendPos
  );
  const title = resolveChartTitleText(chartData);
  return {
    svgWidth: layout.svgWidth,
    svgHeight: layout.svgHeight,
    title,
    titleX: layout.svgWidth / 2,
    titleY: 12,
    gridlines,
    axisLabels,
    zeroLine,
    categoryLabels: catLabels,
    primitives,
    dataLabels,
    legend: chartData.style?.hasLegend ? legend : [],
    legendX,
    legendY,
    legendAnchor
  };
}

// src/pptx/render/chart-view-model-build.ts
function buildChartViewModel(element) {
  const inner = buildChartViewModelInner(element);
  const vm = element.type === "chart" ? applyChartElementFormats(
    inner,
    element.chartData ?? { chartType: "bar", categories: [], series: [] },
    element.id
  ) : inner;
  return vm.dataLabels.some((label) => label.text.includes("\n")) ? { ...vm, dataLabels: vm.dataLabels.flatMap(splitLabelLines) } : vm;
}
function buildChartViewModelInner(element) {
  if (element.type !== "chart") {
    return buildFallbackViewModel(element.width, element.height, "Chart");
  }
  const chartEl = element, chartData = chartEl.chartData ? withResolvedPalette(
    withChartTextDefaults(withAutoTitle(withElementFormatLabelBoxes(chartEl.chartData)))
  ) : chartEl.chartData;
  if (!chartData || chartData.series.length === 0) {
    return buildFallbackViewModel(element.width, element.height, chartData?.title ?? "Chart");
  }
  const chartType = chartData.chartType ?? "bar", kind = resolveChartKind(chartType);
  if (kind === "unsupported") {
    return buildFallbackViewModel(element.width, element.height, chartData.title ?? chartType);
  }
  const longestLen = chartData.series.reduce((m, s) => Math.max(m, s.values.length), 0), categoryLabels = chartData.categories.length > 0 ? chartData.categories : Array.from({ length: longestLen }, (_, i) => String(i + 1));
  if (chartType === "ofPie") {
    return finishViewModel(
      buildOfPieViewModel(element, chartData, categoryLabels),
      chartData,
      element
    );
  }
  if (chartType === "pie3D") {
    return finishViewModel(
      buildPie3DViewModel(element, chartData, categoryLabels),
      chartData,
      element
    );
  }
  const flat = buildFlatViewModel(element, chartData, categoryLabels, kind);
  if (is3DChartType(chartType)) {
    const walls = {
      floor: chartData.floor,
      sideWall: chartData.sideWall,
      backWall: chartData.backWall
    };
    const bar3DPicture = chartType === "bar3D" ? { series: chartData.series, elementId: element.id } : void 0;
    return finishViewModel(
      applyChart3DDepth(flat, chartType, chartData.view3D, walls, chartData.grouping, bar3DPicture),
      chartData,
      element
    );
  }
  return finishViewModel(flat, chartData, element);
}
function finishViewModel(vm, chartData, frame) {
  return withLegendEntries(
    withGradientFills(
      withChartAreaFill(
        withDataPointPictureFills(
          withUserShapeOverlay(
            withManualLayouts(withChartTitleBand(vm, chartData), chartData, frame),
            chartData
          ),
          chartData,
          frame.id
        ),
        chartData
      ),
      chartData,
      frame.id
    ),
    chartData
  );
}
function withDataPointPictureFills(vm, chartData, elementId) {
  const { primitives, defs } = applyDataPointPictureFills(chartData, elementId, vm.primitives);
  if (defs.length === 0) {
    return vm;
  }
  return { ...vm, primitives, defs: [...vm.defs ?? [], ...defs] };
}
function withLegendEntries(vm, chartData) {
  const legend = applyLegendEntryOverrides(
    vm.legend,
    chartData.style?.legendEntries,
    resolveChartTextStyle(chartData, chartData.style?.legendTextStyle)
  );
  return legend === vm.legend ? vm : { ...vm, legend };
}
function withChartAreaFill(vm, chartData) {
  const titleRunSpans = resolveChartTitleRunSpans(chartData);
  const titleStyle = resolveChartTitleTextStyle(chartData);
  return {
    ...vm,
    // The kinds lay the title baseline out for a 12px title; a style-part
    // title (18.62pt in every built-in style, e.g. PowerPoint's auto
    // "Chart Title") would otherwise poke out of the top of the chart.
    ...manualLayoutOf(chartData, "title") ? {} : fitTitleBand(vm, titleStyle.fontSize),
    categoryLabels: labelsBesideTable(chartData, { labels: vm.categoryLabels }),
    areaFill: chartAreaFill(chartData),
    areaRadius: chartAreaCornerRadius(chartData),
    titleStyle,
    ...titleRunSpans ? { titleRunSpans } : {},
    plotFill: plotAreaFill(chartData)
  };
}
function withUserShapeOverlay(vm, chartData) {
  const overlay = buildChartUserShapeOverlay(chartData.userShapes, vm.svgWidth, vm.svgHeight);
  if (overlay.length === 0) {
    return vm;
  }
  return {
    ...vm,
    primitives: [...vm.primitives, ...overlay],
    userShapes: overlay
  };
}
function is3DChartType(chartType) {
  return chartType === "bar3D" || chartType === "line3D" || chartType === "area3D";
}
function buildFlatViewModel(element, chartData, categoryLabels, kind) {
  if (kind === "pie" || kind === "doughnut") {
    return buildPieViewModel(element, chartData, categoryLabels, kind === "doughnut");
  }
  if (kind === "radar") {
    return buildRadarViewModel(element, chartData, categoryLabels);
  }
  if (kind === "combo") {
    return buildComboViewModel(element, chartData, categoryLabels);
  }
  if (kind === "stock") {
    return buildStockViewModel(element, chartData, categoryLabels);
  }
  if (kind === "surface") {
    return buildSurfaceViewModel(element, chartData, categoryLabels);
  }
  if (kind === "treemap") {
    return buildTreemapViewModel(element, chartData, categoryLabels);
  }
  if (kind === "waterfall") {
    return buildWaterfallViewModel(element, chartData, categoryLabels);
  }
  if (kind === "regionMap") {
    return buildRegionMapViewModel(element, chartData, categoryLabels);
  }
  if (kind === "funnel") {
    return buildFunnelViewModel(element, chartData, categoryLabels);
  }
  if (kind === "sunburst") {
    return buildSunburstViewModel(element, chartData, categoryLabels);
  }
  if (kind === "histogram") {
    return buildHistogramViewModel(element, chartData, categoryLabels);
  }
  if (kind === "boxWhisker") {
    return buildBoxWhiskerViewModel(element, chartData, categoryLabels);
  }
  return buildCartesianViewModel(element, chartData, categoryLabels, kind);
}

// src/pptx/render/chart-error-bars.ts
var DEFAULT_COLOR2 = "#334155";
var CAP_HALF_WIDTH = 4;
function categoryX3(value, count, layout, mode) {
  if (mode === "bar") {
    const slot = layout.plotWidth / Math.max(count, 1);
    return layout.plotLeft + slot * value + slot / 2;
  }
  return layout.plotLeft + value / Math.max(count - 1, 1) * layout.plotWidth;
}
function positionedCategoryX(value, positions, fallback) {
  if (!positions || positions.length === 0) {
    return fallback(value);
  }
  const lower = Math.floor(value);
  const upper = Math.ceil(value);
  const at = (index) => {
    if (positions[index] !== void 0) {
      return positions[index];
    }
    const lastIndex = positions.length - 1;
    const last = positions[lastIndex] ?? 0;
    const beforeLast = lastIndex > 0 ? positions[lastIndex - 1] ?? positions[0] ?? 0 : positions[0] ?? 0;
    const gap = last - beforeLast;
    return last + gap * (index - positions.length + 1);
  };
  return at(lower) + (at(upper) - at(lower)) * (value - lower);
}
function numericX(value, range, layout) {
  return layout.plotLeft + (value - range.min) / Math.max(range.span, 1e-9) * layout.plotWidth;
}
function xValuesForSeries(chartData, series, indexes) {
  const seriesType = series.seriesChartType ?? chartData.chartType;
  const numeric = seriesType === "scatter" || seriesType === "bubble";
  if (!numeric) {
    return { values: indexes.map((_index, displayIndex) => displayIndex), numeric: false };
  }
  return {
    values: indexes.map((index) => {
      const parsed = Number(chartData.categories[index]);
      return Number.isFinite(parsed) ? parsed : index;
    }),
    numeric: true
  };
}
function numericXRange(values) {
  const min = Math.min(...values);
  const max = Math.max(...values);
  return { min, max, span: Math.max(max - min, 1) };
}
function errorValue(errBars, values, displayIndex, sourceIndex, direction) {
  return chart.chartErrorBarAmount(
    {
      valueType: errBars.valType,
      value: errBars.val,
      customPlus: errBars.customPlus,
      customMinus: errBars.customMinus
    },
    values,
    displayIndex,
    sourceIndex,
    direction
  );
}
function line(x1, y1, x2, y2, color) {
  return { kind: "line", x1, y1, x2, y2, stroke: color, strokeWidth: 1 };
}
function appendYBar(out, errBars, x, baseValue, error, direction, range, layout) {
  const color = errBars.color ?? DEFAULT_COLOR2;
  const baseY = valueToY2(baseValue, range, layout.plotTop, layout.plotBottom);
  const endValue = direction === "plus" ? baseValue + error : baseValue - error;
  const endY = valueToY2(endValue, range, layout.plotTop, layout.plotBottom);
  out.push(line(x, baseY, x, endY, color));
  if (!errBars.noEndCap) {
    out.push(line(x - CAP_HALF_WIDTH, endY, x + CAP_HALF_WIDTH, endY, color));
  }
}
function appendXBar(out, errBars, baseXValue, error, direction, y, toPixel) {
  const color = errBars.color ?? DEFAULT_COLOR2;
  const baseX = toPixel(baseXValue);
  const endValue = direction === "plus" ? baseXValue + error : baseXValue - error;
  const endX = toPixel(endValue);
  out.push(line(baseX, y, endX, y, color));
  if (!errBars.noEndCap) {
    out.push(line(endX, y - CAP_HALF_WIDTH, endX, y + CAP_HALF_WIDTH, color));
  }
}
function computeErrorBarPrimitives(chartData, catCount, layout, range, mode = "line", options = {}) {
  const out = [];
  chartData.series.forEach((series, seriesIndex) => {
    const indexes = options.sourceIndices ?? series.values.map((_value, index) => index);
    const yValues = indexes.map((index) => series.values[index] ?? 0);
    const xValues = xValuesForSeries(chartData, series, indexes);
    const xRange = xValues.numeric ? options.scatterXRange ?? numericXRange(xValues.values) : void 0;
    const seriesMode = options.seriesModes?.[seriesIndex] ?? mode;
    const yRange = options.seriesRanges?.[seriesIndex] ?? range;
    series.errBars?.forEach((errBars) => {
      indexes.forEach((sourceIndex, displayIndex) => {
        const yValue = yValues[displayIndex] ?? 0;
        const baseXValue = xValues.values[displayIndex] ?? displayIndex;
        const categoryMapper = (value) => positionedCategoryX(
          value,
          options.xPositions,
          (index) => categoryX3(index, indexes.length || catCount, layout, seriesMode)
        );
        const toPixel = xValues.numeric ? (value) => numericX(value, xRange, layout) : categoryMapper;
        const x = toPixel(baseXValue);
        const y = valueToY2(yValue, yRange, layout.plotTop, layout.plotBottom);
        for (const direction of ["plus", "minus"]) {
          if (errBars.barType !== direction && errBars.barType !== "both") {
            continue;
          }
          const values = errBars.direction === "x" ? xValues.values : yValues;
          const error = errorValue(errBars, values, displayIndex, sourceIndex, direction);
          if (errBars.direction === "x") {
            appendXBar(out, errBars, baseXValue, error, direction, y, toPixel);
          } else {
            appendYBar(out, errBars, x, yValue, error, direction, yRange, layout);
          }
        }
      });
    });
  });
  return out;
}
function xToPixel(xVal, catCount, layout, mode) {
  if (mode === "bar") {
    const slotWidth = layout.plotWidth / Math.max(catCount, 1);
    return layout.plotLeft + slotWidth * xVal + slotWidth / 2;
  }
  const maxIdx = Math.max(catCount - 1, 1);
  return layout.plotLeft + xVal / maxIdx * layout.plotWidth;
}
function computeTrendlinePoints(trendline, series, catCount, layout, range, mode, xDomain) {
  const yVals = series.values;
  const n = yVals.length;
  if (n < 2) {
    return { points: [], equation: "", rSquared: 0 };
  }
  const useRealX = xDomain !== void 0 && (series.xValues?.length ?? 0) >= n;
  const xVals = useRealX ? series.xValues.slice(0, n) : yVals.map((_v, i) => i + 1);
  const toPixelX = (fitX) => useRealX ? layout.plotLeft + (xDomain.span > 0 ? (fitX - xDomain.min) / xDomain.span : 0) * layout.plotWidth : xToPixel(fitX - 1, catCount, layout, mode);
  const fit = chart.fitChartTrendline(
    {
      kind: trendline.trendlineType,
      order: trendline.order,
      period: trendline.period,
      forward: trendline.forward,
      backward: trendline.backward,
      intercept: trendline.intercept
    },
    xVals,
    yVals
  );
  const points = fit.points.map((point) => ({
    x: toPixelX(point.x),
    y: valueToY2(point.y, range, layout.plotTop, layout.plotBottom)
  }));
  return { points, equation: fit.equation, rSquared: fit.rSquared };
}

// src/pptx/render/chart-overlays-trendline.ts
var LABEL_LINE_HEIGHT = 12;
function computeTrendlinePrimitives(chartData, catCount, layout, range, mode = "line", colorPalette) {
  const out = [];
  const xDomain = chartData.chartType === "scatter" ? computeScatterXDomain(chartData.series.map((s) => seriesXValues(chartData, s))) : void 0;
  chartData.series.forEach((series, si) => {
    if (!series.trendlines || series.trendlines.length === 0) {
      return;
    }
    series.trendlines.forEach((tl) => {
      const { points, equation, rSquared } = computeTrendlinePoints(
        tl,
        series,
        catCount,
        layout,
        range,
        mode,
        xDomain
      );
      if (points.length < 2) {
        return;
      }
      const pathD = points.map((p, i) => `${i === 0 ? "M" : "L"} ${p.x.toFixed(2)} ${p.y.toFixed(2)}`).join(" ");
      const strokeColor = tl.color ?? seriesColor2(series, si, colorPalette);
      const strokeWidth = tl.lineWidth ?? DEFAULT_TRENDLINE_WIDTH;
      const pathPrimitive = {
        kind: "path",
        d: pathD,
        fill: "none",
        stroke: strokeColor,
        strokeWidth,
        dashArray: buildDashArray(tl.lineDashStyle ?? DEFAULT_TRENDLINE_DASH, strokeWidth)
      };
      out.push(pathPrimitive);
      const labelLines = [];
      if (tl.displayEq && equation) {
        labelLines.push(equation);
      }
      if (tl.displayRSq) {
        const numberFormat = tl.label && tl.label.sourceLinked === false ? tl.label.numberFormatCode : void 0;
        labelLines.push(
          numberFormat ? `R\xB2 = ${formatAxisValue2(rSquared, numberFormat)}` : `R\xB2 = ${rSquared.toFixed(4)}`
        );
      }
      if (labelLines.length > 0) {
        const last = points[points.length - 1];
        const anchor = chart.applyLabelManualLayout(
          tl.label?.layout,
          { width: layout.svgWidth, height: layout.svgHeight },
          { x: last.x, y: last.y - 6 }
        );
        labelLines.forEach((line2, lineIndex) => {
          out.push({
            kind: "text",
            x: anchor.x,
            y: anchor.y + lineIndex * LABEL_LINE_HEIGHT,
            text: line2,
            fontSize: DEFAULT_CHART_DATA_LABEL_PX,
            fill: strokeColor,
            textAnchor: "end"
          });
        });
      }
    });
  });
  return out;
}

Object.defineProperty(exports, "DEFAULT_BAR_GAP_WIDTH", {
  enumerable: true,
  get: function () { return chart.DEFAULT_BAR_GAP_WIDTH; }
});
Object.defineProperty(exports, "DEFAULT_CHART_PALETTE", {
  enumerable: true,
  get: function () { return chart.DEFAULT_CHART_PALETTE; }
});
Object.defineProperty(exports, "applyLabelManualLayout", {
  enumerable: true,
  get: function () { return chart.applyLabelManualLayout; }
});
Object.defineProperty(exports, "computeBoxStats", {
  enumerable: true,
  get: function () { return chart.computeBoxStats; }
});
Object.defineProperty(exports, "computeBubbleRadius", {
  enumerable: true,
  get: function () { return chart.computeBubbleRadius; }
});
Object.defineProperty(exports, "computeLinearRegression", {
  enumerable: true,
  get: function () { return chart.computeLinearRegression; }
});
Object.defineProperty(exports, "computeLogValueRange", {
  enumerable: true,
  get: function () { return chart.computeLogValueRange; }
});
Object.defineProperty(exports, "computeRSquared", {
  enumerable: true,
  get: function () { return chart.computeRSquared; }
});
Object.defineProperty(exports, "computeRadarPoints", {
  enumerable: true,
  get: function () { return chart.computeRadarPoints; }
});
Object.defineProperty(exports, "computeStackedSeriesPlots", {
  enumerable: true,
  get: function () { return chart.computeStackedSeriesPlots; }
});
Object.defineProperty(exports, "computeStackedValueRangeForAxis", {
  enumerable: true,
  get: function () { return chart.computeStackedValueRangeForAxis; }
});
Object.defineProperty(exports, "computeValueRangeForAxis", {
  enumerable: true,
  get: function () { return chart.computeValueRangeForAxis; }
});
Object.defineProperty(exports, "computeValueRangeForChart", {
  enumerable: true,
  get: function () { return chart.computeValueRangeForChart; }
});
Object.defineProperty(exports, "findLogAxis", {
  enumerable: true,
  get: function () { return chart.findLogAxis; }
});
Object.defineProperty(exports, "fitPolynomial", {
  enumerable: true,
  get: function () { return chart.fitPolynomial; }
});
Object.defineProperty(exports, "generateAxisTicks", {
  enumerable: true,
  get: function () { return chart.generateAxisTicks; }
});
Object.defineProperty(exports, "generateLogTicks", {
  enumerable: true,
  get: function () { return chart.generateLogTicks; }
});
Object.defineProperty(exports, "generateMinorAxisTicks", {
  enumerable: true,
  get: function () { return chart.generateMinorAxisTicks; }
});
Object.defineProperty(exports, "getChartStylePalette", {
  enumerable: true,
  get: function () { return chart.getChartStylePalette; }
});
Object.defineProperty(exports, "hasManualLayoutFields", {
  enumerable: true,
  get: function () { return chart.hasManualLayoutFields; }
});
Object.defineProperty(exports, "radarAngle", {
  enumerable: true,
  get: function () { return chart.radarAngle; }
});
Object.defineProperty(exports, "radarRingPoints", {
  enumerable: true,
  get: function () { return chart.radarRingPoints; }
});
Object.defineProperty(exports, "resolveManualLayoutRect", {
  enumerable: true,
  get: function () { return chart.resolveManualLayoutRect; }
});
Object.defineProperty(exports, "shade", {
  enumerable: true,
  get: function () { return chart.shade; }
});
Object.defineProperty(exports, "tint", {
  enumerable: true,
  get: function () { return chart.tint; }
});
Object.defineProperty(exports, "valueToYLog", {
  enumerable: true,
  get: function () { return chart.valueToYLog; }
});
Object.defineProperty(exports, "buildRegionMapEntries", {
  enumerable: true,
  get: function () { return regionMap.buildRegionMapEntries; }
});
Object.defineProperty(exports, "formatRegionMapValue", {
  enumerable: true,
  get: function () { return regionMap.formatRegionMapValue; }
});
Object.defineProperty(exports, "normalizeValue", {
  enumerable: true,
  get: function () { return regionMap.normalizeValue; }
});
Object.defineProperty(exports, "resolveRegionCode", {
  enumerable: true,
  get: function () { return regionMap.resolveRegionCode; }
});
Object.defineProperty(exports, "resolveRegionEntityCode", {
  enumerable: true,
  get: function () { return regionMap.resolveRegionEntityCode; }
});
Object.defineProperty(exports, "sequentialColorScale", {
  enumerable: true,
  get: function () { return regionMap.sequentialColorScale; }
});
Object.defineProperty(exports, "shouldRenderRegionLabel", {
  enumerable: true,
  get: function () { return regionMap.shouldRenderRegionLabel; }
});
exports.AXIS_LABEL_COLOR = AXIS_LABEL_COLOR;
exports.CHART_PX_PER_PT = CHART_PX_PER_PT;
exports.CHART_TITLE_FONT_PX = CHART_TITLE_FONT_PX;
exports.CHART_TITLE_TOP_INSET_PX = CHART_TITLE_TOP_INSET_PX;
exports.DATA_LABEL_LINE_HEIGHT = DATA_LABEL_LINE_HEIGHT;
exports.DATA_LABEL_PAD_X = DATA_LABEL_PAD_X;
exports.DATA_LABEL_PAD_Y = DATA_LABEL_PAD_Y;
exports.DATA_TABLE_HEADER_H = DATA_TABLE_HEADER_H;
exports.DATA_TABLE_KEY_W = DATA_TABLE_KEY_W;
exports.DATA_TABLE_PADDING = DATA_TABLE_PADDING;
exports.DATA_TABLE_ROW_H = DATA_TABLE_ROW_H;
exports.DEFAULT_CHART_AREA_FILL = DEFAULT_CHART_AREA_FILL;
exports.DEFAULT_CHART_DATA_LABEL_PX = DEFAULT_CHART_DATA_LABEL_PX;
exports.DEFAULT_CHART_TEXT_PX = DEFAULT_CHART_TEXT_PX;
exports.DEFAULT_PALETTE = DEFAULT_PALETTE;
exports.GRIDLINE_COLOR = GRIDLINE_COLOR3;
exports.LEGACY_CHART_TITLE_BAND_PX = LEGACY_CHART_TITLE_BAND_PX;
exports.LEGEND_LINE_SWATCH_WIDTH = LEGEND_LINE_SWATCH_WIDTH;
exports.LEGEND_MARKER_RADIUS = LEGEND_MARKER_RADIUS;
exports.PIE_AUTO_INSET_PX = PIE_AUTO_INSET_PX;
exports.ZERO_LINE_COLOR = ZERO_LINE_COLOR;
exports.applyDataPointPictureFills = applyDataPointPictureFills;
exports.applyLegendEntryOverrides = applyLegendEntryOverrides;
exports.axisTickValues = axisTickValues;
exports.buildBoxWhiskerViewModel = buildBoxWhiskerViewModel;
exports.buildCartesianViewModel = buildCartesianViewModel;
exports.buildCategoryLabels = buildCategoryLabels;
exports.buildChartViewModel = buildChartViewModel;
exports.buildComboViewModel = buildComboViewModel;
exports.buildDashArray = buildDashArray;
exports.buildDataLabelText = buildDataLabelText;
exports.buildFallbackViewModel = buildFallbackViewModel;
exports.buildFunnelViewModel = buildFunnelViewModel;
exports.buildGridlinesAndLabels = buildGridlinesAndLabels;
exports.buildHistogramViewModel = buildHistogramViewModel;
exports.buildLegend = buildLegend;
exports.buildLineLegendSwatch = buildLineLegendSwatch;
exports.buildMarkTooltip = buildMarkTooltip;
exports.buildPieViewModel = buildPieViewModel;
exports.buildPrimaryAxis = buildPrimaryAxis;
exports.buildRadarViewModel = buildRadarViewModel;
exports.buildRegionMapViewModel = buildRegionMapViewModel;
exports.buildSecondaryAxis = buildSecondaryAxis;
exports.buildStockCloseLabel = buildStockCloseLabel;
exports.buildStockViewModel = buildStockViewModel;
exports.buildSunburstViewModel = buildSunburstViewModel;
exports.buildSurfaceViewModel = buildSurfaceViewModel;
exports.buildTreemapViewModel = buildTreemapViewModel;
exports.buildTrendlineLegendSwatch = buildTrendlineLegendSwatch;
exports.buildValueAxisGridlinesAndLabels = buildValueAxisGridlinesAndLabels;
exports.buildWaterfallViewModel = buildWaterfallViewModel;
exports.buildZeroLine = buildZeroLine;
exports.canvasFontFamily = canvasFontFamily;
exports.chartAreaCornerRadius = chartAreaCornerRadius;
exports.chartAreaFill = chartAreaFill;
exports.chartAxisIndex = chartAxisIndex;
exports.chartFontPx = chartFontPx;
exports.chartFrameToViewOffset = chartFrameToViewOffset;
exports.chartPlotBounds = chartPlotBounds;
exports.chartPreserveAspectRatio = chartPreserveAspectRatio;
exports.chartTextBox = chartTextBox;
exports.chartTextFontFamily = chartTextFontFamily;
exports.chartTitleBand = chartTitleBand;
exports.chartTitleBandFor = chartTitleBandFor;
exports.chartTitleFontPx = chartTitleFontPx;
exports.chartTitleReservePx = chartTitleReservePx;
exports.clearBarFacePicturePixelCache = clearBarFacePicturePixelCache;
exports.clipStackedSegment = clipStackedSegment;
exports.collapseChartTitleRunsForEdit = collapseChartTitleRunsForEdit;
exports.computeAxisTitlePrimitives = computeAxisTitlePrimitives;
exports.computeBarRects = computeBarRects;
exports.computeBoxWhiskerGeometry = computeBoxWhiskerGeometry;
exports.computeChartLegendLayout = computeChartLegendLayout;
exports.computeDataTableHeight = computeDataTableHeight;
exports.computeDataTablePrimitives = computeDataTablePrimitives;
exports.computeErrorBarPrimitives = computeErrorBarPrimitives;
exports.computeFunnelSegments = computeFunnelSegments;
exports.computeHierarchicalSunburstArcs = computeHierarchicalSunburstArcs;
exports.computeHistogramBars = computeHistogramBars;
exports.computeHistogramBins = computeHistogramBins;
exports.computeLayout = computeLayout;
exports.computeLayoutOptions = computeLayoutOptions;
exports.computeLinePoints = computeLinePoints;
exports.computePieLayout = computePieLayout;
exports.computePieSlicePath = computePieSlicePath;
exports.computePieSlices = computePieSlices;
exports.computePlotLayout = computePlotLayout;
exports.computeScatterDots = computeScatterDots;
exports.computeScatterXDomain = computeScatterXDomain;
exports.computeStackedBarRects = computeStackedBarRects;
exports.computeStackedValueRange = computeStackedValueRange;
exports.computeSunburstArcs = computeSunburstArcs;
exports.computeTrendlinePrimitives = computeTrendlinePrimitives;
exports.computeValueRange = computeValueRange;
exports.computeValueRange2 = computeValueRange2;
exports.connectorSquareCapPath = connectorSquareCapPath;
exports.dataLabelBox = dataLabelBox;
exports.dataLabelBoxSize = dataLabelBoxSize;
exports.dataLabelFontOverride = dataLabelFontOverride;
exports.decodeFirstPixelColor = decodeFirstPixelColor;
exports.ensureBarFacePicturePixelSampled = ensureBarFacePicturePixelSampled;
exports.estimateChartTextWidth = estimateChartTextWidth;
exports.findDataPoint = findDataPoint;
exports.findPointLabel = findPointLabel;
exports.findValueAxis = findValueAxis;
exports.fitTitleBand = fitTitleBand;
exports.formatAxisValue = formatAxisValue;
exports.formatAxisValue2 = formatAxisValue2;
exports.formatAxisValueWithUnits = formatAxisValueWithUnits;
exports.getBarFacePicturePixelSampleVersion = getBarFacePicturePixelSampleVersion;
exports.getCachedBarFacePicturePixelColor = getCachedBarFacePicturePixelColor;
exports.getDisplayUnitDivisor = getDisplayUnitDivisor;
exports.getDisplayUnitLabel = getDisplayUnitLabel;
exports.getPptxRenderCacheEpoch = getPptxRenderCacheEpoch;
exports.getPrimaryValueAxis = getPrimaryValueAxis;
exports.getPrimaryValueAxisId = getPrimaryValueAxisId;
exports.getSecondaryCategoryAxis = getSecondaryCategoryAxis;
exports.getSecondaryValueAxis = getSecondaryValueAxis;
exports.getSecondaryValueAxisId = getSecondaryValueAxisId;
exports.hasSecondaryCategoryAxis = hasSecondaryCategoryAxis;
exports.hasSecondaryValueAxis = hasSecondaryValueAxis;
exports.invalidatePptxRenderCacheEpoch = invalidatePptxRenderCacheEpoch;
exports.isPrimaryCategoryAxisAtTop = isPrimaryCategoryAxisAtTop;
exports.isPrimaryCategoryAxisReversed = isPrimaryCategoryAxisReversed;
exports.isSeriesOnSecondaryAxis = isSeriesOnSecondaryAxis;
exports.linePointsToSvgString = linePointsToSvgString;
exports.manualLayoutOf = manualLayoutOf;
exports.manualLegendAnchor = manualLegendAnchor;
exports.manualTitleAnchor = manualTitleAnchor;
exports.measureChartTextWidth = measureChartTextWidth;
exports.paletteColor = paletteColor;
exports.paletteColor2 = paletteColor2;
exports.plotAreaFill = plotAreaFill;
exports.primaryValueLabelsAtCategoryHighEnd = primaryValueLabelsAtCategoryHighEnd;
exports.reserveLegendSpace = reserveLegendSpace;
exports.resetBarFacePicturePixelCacheForTests = resetBarFacePicturePixelCacheForTests;
exports.resolveActiveDataPointPicture = resolveActiveDataPointPicture;
exports.resolveBarFacePicturePixelColor = resolveBarFacePicturePixelColor;
exports.resolveBarFaceTargets = resolveBarFaceTargets;
exports.resolveBarLabelAnchor = resolveBarLabelAnchor;
exports.resolveBarLabelPlacement = resolveBarLabelPlacement;
exports.resolveCategoryLabels = resolveCategoryLabels;
exports.resolveChartKind = resolveChartKind;
exports.resolveChartPalette = resolveChartPalette;
exports.resolveChartStyleDefaults = resolveChartStyleDefaults;
exports.resolveChartTitleRunSpans = resolveChartTitleRunSpans;
exports.resolveChartTitleTextStyle = resolveChartTitleTextStyle;
exports.resolveDataLabelContent = resolveDataLabelContent;
exports.resolveDataLabelTextStyle = resolveDataLabelTextStyle;
exports.resolveDataPointExplosion = resolveDataPointExplosion;
exports.resolveDataPointFill = resolveDataPointFill;
exports.resolveDataPointMarker = resolveDataPointMarker;
exports.resolveDataPointPictureFill = resolveDataPointPictureFill;
exports.resolveExtrusionFaceFill = resolveExtrusionFaceFill;
exports.resolveLabelPosition = resolveLabelPosition;
exports.resolveLegendAnchorPosition = resolveLegendAnchorPosition;
exports.resolveLegendPlacement = resolveLegendPlacement;
exports.resolveLegendSwatchKind = resolveLegendSwatchKind;
exports.resolveMarkerLabelAnchor = resolveMarkerLabelAnchor;
exports.resolveMarkerLabelPlacement = resolveMarkerLabelPlacement;
exports.resolveUntargetedBarFaceFill = resolveUntargetedBarFaceFill;
exports.resolveVaryColorFill = resolveVaryColorFill;
exports.seriesColor = seriesColor;
exports.seriesColor2 = seriesColor2;
exports.seriesXValues = seriesXValues;
exports.setChartTextMeasurer = setChartTextMeasurer;
exports.splitLabelLines = splitLabelLines;
exports.splitSeriesByAxis = splitSeriesByAxis;
exports.stackedBarWidth = stackedBarWidth;
exports.stackedSegmentExtent = stackedSegmentExtent;
exports.subscribeBarFacePicturePixelSamples = subscribeBarFacePicturePixelSamples;
exports.surfaceColor = surfaceColor;
exports.titleBaselineFor = titleBaselineFor;
exports.unitsCaptionOffset = unitsCaptionOffset;
exports.upsertDataPoint = upsertDataPoint;
exports.valueToY = valueToY;
exports.valueToY2 = valueToY2;
exports.withChartTitleBand = withChartTitleBand;
exports.withManualLayouts = withManualLayouts;
exports.withResolvedPalette = withResolvedPalette;
