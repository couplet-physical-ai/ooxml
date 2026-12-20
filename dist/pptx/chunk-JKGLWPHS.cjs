'use strict';

var pptx = require('ooxml-core/pptx');

// src/pptx/render/chart-pareto-data.ts
function cumulativePercentOfTotal(values) {
  const total = values.reduce((sum, value) => sum + value, 0);
  if (total === 0) {
    return values.map(() => 0);
  }
  let running = 0;
  return values.map((value) => {
    running += value;
    return Math.round(running / total * 1e4) / 100;
  });
}
function applyParetoConversion(data) {
  const histogramData = pptx.chartDataChangeType(data, "histogram");
  const [frequency] = histogramData.series;
  if (!frequency) {
    return histogramData;
  }
  const hasParetoLine = histogramData.series.some(
    (series) => series.histogramOptions?.layout === "pareto"
  );
  if (hasParetoLine) {
    return histogramData;
  }
  const sortedDescending = [...frequency.values].sort((a, b) => Math.max(b, 0) - Math.max(a, 0));
  return {
    ...histogramData,
    series: [
      ...histogramData.series,
      {
        name: "Cumulative %",
        values: cumulativePercentOfTotal(sortedDescending),
        histogramOptions: { layout: "pareto" }
      }
    ]
  };
}
function orderParetoEntries(entries) {
  return [...entries].sort(
    (left, right) => Math.max(right.value, 0) - Math.max(left.value, 0) || left.sourcePointIndex - right.sourcePointIndex
  );
}
function isParetoChart(data) {
  return pptx.isParetoChartData(data);
}
function resolveDisplayedChartType(data) {
  return pptx.resolveDisplayedChartTypeName(data);
}

// src/pptx/render/chart-gridlines-toggle.ts
function primaryValueAxis(axes) {
  if (!axes) {
    return void 0;
  }
  return axes.find((axis) => axis.axisType === "valAx" && axis.axPos === "l") ?? axes.find((axis) => axis.axisType === "valAx");
}
function chartGridlinesState(chartData) {
  const axis = primaryValueAxis(chartData.axes);
  if (axis) {
    return axis.majorGridlines ?? false;
  }
  return chartData.style?.hasGridlines ?? true;
}
var shouldRenderMajorGridlines = chartGridlinesState;
function axisShowsMajorGridlines(axis) {
  return axis ? axis.majorGridlines === true : true;
}
function chartGridlinesPatch(chartData, show) {
  const axes = chartData.axes ? [...chartData.axes] : [];
  let index = axes.findIndex((axis) => axis.axisType === "valAx" && axis.axPos === "l");
  if (index === -1) {
    index = axes.findIndex((axis) => axis.axisType === "valAx");
  }
  if (index === -1) {
    axes.push({ axisType: "valAx", majorGridlines: show });
  } else {
    axes[index] = { ...axes[index], majorGridlines: show };
  }
  return {
    axes,
    style: { ...chartData.style, hasGridlines: show }
  };
}

exports.applyParetoConversion = applyParetoConversion;
exports.axisShowsMajorGridlines = axisShowsMajorGridlines;
exports.chartGridlinesPatch = chartGridlinesPatch;
exports.chartGridlinesState = chartGridlinesState;
exports.cumulativePercentOfTotal = cumulativePercentOfTotal;
exports.isParetoChart = isParetoChart;
exports.orderParetoEntries = orderParetoEntries;
exports.primaryValueAxis = primaryValueAxis;
exports.resolveDisplayedChartType = resolveDisplayedChartType;
exports.shouldRenderMajorGridlines = shouldRenderMajorGridlines;
