'use strict';

var chunkPUUOGGFU_cjs = require('./chunk-PUUOGGFU.cjs');
var chunkLPX27W27_cjs = require('./chunk-LPX27W27.cjs');
var chunkJKGLWPHS_cjs = require('./chunk-JKGLWPHS.cjs');
var pptx = require('ooxml-core/pptx');

// src/pptx/render/chart-ex-insert-defaults.ts
var HISTOGRAM_VALUES = [
  3,
  5,
  7,
  8,
  9,
  10,
  10,
  11,
  12,
  12,
  13,
  14,
  15,
  15,
  16,
  17,
  18,
  20,
  22,
  25
];
var PARETO_VALUES = [
  1,
  1,
  1,
  1,
  1,
  1,
  1,
  1,
  2,
  2,
  2,
  2,
  3,
  3,
  4,
  5,
  6,
  8,
  10,
  13,
  17,
  22
];
var PARETO_BIN_COUNT = 5;
function buildParetoInsertData() {
  const histogramOptions = {
    layout: "histogram",
    binCount: PARETO_BIN_COUNT
  };
  const bins = chunkLPX27W27_cjs.computeHistogramBins(PARETO_VALUES, histogramOptions);
  const ordered = chunkJKGLWPHS_cjs.orderParetoEntries(
    bins.map((bin, index) => ({ value: bin.value, label: bin.label, sourcePointIndex: index }))
  );
  return {
    categories: [],
    series: [
      {
        name: "Frequency",
        values: [...PARETO_VALUES],
        histogramOptions
      },
      {
        name: "Cumulative %",
        values: chunkJKGLWPHS_cjs.cumulativePercentOfTotal(ordered.map((entry) => entry.value)),
        histogramOptions: { layout: "pareto" }
      }
    ]
  };
}
var HIERARCHY_LEAVES = [
  "Product A",
  "Product B",
  "Product C",
  "Product D",
  "Product E",
  "Product F"
];
var HIERARCHY_PARENTS = [
  "Group 1",
  "Group 1",
  "Group 1",
  "Group 2",
  "Group 2",
  "Group 2"
];
var HIERARCHY_VALUES = [45, 30, 15, 25, 20, 10];
var BOX_WHISKER_CATEGORIES = ["Group A", "Group B", "Group C"];
var BOX_WHISKER_SAMPLES = [
  [42, 65, 22],
  [48, 70, 28],
  [51, 74, 31],
  [53, 77, 33],
  [55, 80, 35],
  [58, 83, 38],
  [61, 87, 41],
  [70, 95, 50]
];
var REGION_MAP_CATEGORIES = [
  "United States",
  "Germany",
  "France",
  "Japan",
  "Brazil"
];
var REGION_MAP_VALUES = [80, 55, 42, 63, 37];
function buildBoxWhiskerSeries() {
  return BOX_WHISKER_SAMPLES.map((values, index) => ({
    name: `Sample ${index + 1}`,
    values: [...values],
    ...index === 0 ? { boxWhiskerOptions: { quartileMethod: "exclusive", showOutlierPoints: true } } : {}
  }));
}
function buildChartExInsertData(chartType) {
  switch (chartType) {
    case "pareto":
      return buildParetoInsertData();
    case "histogram":
      return {
        categories: [],
        series: [
          {
            name: "Values",
            values: [...HISTOGRAM_VALUES],
            histogramOptions: { layout: "histogram", binCount: 6 }
          }
        ]
      };
    case "funnel":
      return {
        categories: ["Visitors", "Leads", "Qualified", "Proposals", "Customers"],
        series: [{ name: "Funnel", values: [1e3, 650, 400, 220, 120] }]
      };
    case "treemap":
      return {
        categories: [...HIERARCHY_LEAVES],
        categoryLevels: [[...HIERARCHY_LEAVES], [...HIERARCHY_PARENTS]],
        series: [{ name: "Sales", values: [...HIERARCHY_VALUES] }]
      };
    case "sunburst":
      return {
        categories: [...HIERARCHY_LEAVES],
        categoryLevels: [[...HIERARCHY_LEAVES], [...HIERARCHY_PARENTS]],
        series: [{ name: "Sunburst", values: [...HIERARCHY_VALUES] }]
      };
    case "boxWhisker":
      return {
        categories: [...BOX_WHISKER_CATEGORIES],
        series: buildBoxWhiskerSeries()
      };
    case "regionMap":
      return {
        categories: [...REGION_MAP_CATEGORIES],
        series: [
          {
            name: "Value",
            values: [...REGION_MAP_VALUES],
            regionMapOptions: { viewedRegionType: "world" }
          }
        ]
      };
    default:
      return void 0;
  }
}

// src/pptx/render/insert-chart.ts
var INSERT_CHART_TYPES = [
  {
    id: "column",
    type: "bar",
    barDirection: "col",
    labelKey: "pptx.chart.typeColumn",
    label: "Column"
  },
  { id: "bar", type: "bar", barDirection: "bar", labelKey: "pptx.chart.typeBar", label: "Bar" },
  { id: "line", type: "line", labelKey: "pptx.chart.typeLine", label: "Line" },
  { id: "pie", type: "pie", labelKey: "pptx.chart.typePie", label: "Pie" },
  { id: "doughnut", type: "doughnut", labelKey: "pptx.chart.typeDoughnut", label: "Doughnut" },
  { id: "area", type: "area", labelKey: "pptx.chart.typeArea", label: "Area" },
  { id: "scatter", type: "scatter", labelKey: "pptx.chart.typeScatter", label: "Scatter" },
  {
    id: "histogram",
    type: "histogram",
    labelKey: "pptx.chart.typeHistogram",
    label: "Histogram"
  },
  {
    id: "pareto",
    type: "histogram",
    labelKey: "pptx.chart.typePareto",
    label: "Pareto"
  },
  { id: "funnel", type: "funnel", labelKey: "pptx.chart.typeFunnel", label: "Funnel" },
  { id: "treemap", type: "treemap", labelKey: "pptx.chart.typeTreemap", label: "Treemap" },
  { id: "sunburst", type: "sunburst", labelKey: "pptx.chart.typeSunburst", label: "Sunburst" },
  {
    id: "boxWhisker",
    type: "boxWhisker",
    labelKey: "pptx.chart.typeBoxWhisker",
    label: "Box and Whisker"
  },
  {
    id: "regionMap",
    type: "regionMap",
    labelKey: "pptx.chart.typeRegionMap",
    label: "Filled Map"
  }
];
var DEFAULT_INSERT_CHART_KIND = "column";
var DEFAULT_INSERT_CHART_TYPE = "bar";
var DEFAULT_CHART_POSITION = { x: 120, y: 120, width: 480, height: 320 };
var DEFAULT_CATEGORIES = ["Category 1", "Category 2", "Category 3"];
var DEFAULT_SERIES_VALUES = [4, 3, 5];
var INSERT_CHART_GROUPINGS = [
  { id: "clustered", labelKey: "pptx.chart.groupingClustered", label: "Clustered" },
  { id: "stacked", labelKey: "pptx.chart.groupingStacked", label: "Stacked" },
  { id: "percentStacked", labelKey: "pptx.chart.groupingPercentStacked", label: "100% Stacked" }
];
var GROUPED_INSERT_CHART_KINDS = [
  "column",
  "bar",
  "line",
  "area"
];
function isValidInsertChartData(data) {
  return data !== void 0 && data.categories.length > 0 && data.series.length > 0 && data.series.every(
    (series) => series.values.length === data.categories.length && series.values.every((value) => Number.isFinite(value))
  );
}
function createDefaultChartElement(chartKind = DEFAULT_INSERT_CHART_KIND, position, options = {}) {
  const option = INSERT_CHART_TYPES.find((entry) => entry.id === chartKind);
  const chartType = option?.type ?? chartKind;
  const chartExData = buildChartExInsertData(option?.id ?? chartKind);
  const hostData = isValidInsertChartData(options.data) ? options.data : void 0;
  return pptx.createChartElement(
    chartType,
    {
      categories: hostData ? [...hostData.categories] : chartExData?.categories ?? (chartType === "scatter" ? DEFAULT_SERIES_VALUES.map((_, index) => String(index + 1)) : [...DEFAULT_CATEGORIES]),
      series: hostData ? hostData.series.map((s) => ({ name: s.name, values: [...s.values] })) : chartExData?.series ?? [{ name: "Series 1", values: [...DEFAULT_SERIES_VALUES] }],
      ...!hostData && chartExData?.categoryLevels ? { categoryLevels: chartExData.categoryLevels } : {},
      ...options.title === void 0 ? { title: "Chart Title" } : options.title.trim() ? { title: options.title.trim() } : {},
      hasLegend: options.hasLegend ?? true,
      ...options.grouping !== void 0 && GROUPED_INSERT_CHART_KINDS.includes(option?.id ?? chartKind) ? { grouping: options.grouping } : {},
      ...option?.barDirection !== void 0 ? { barDirection: option.barDirection } : {}
    },
    {
      x: position?.x ?? DEFAULT_CHART_POSITION.x,
      y: position?.y ?? DEFAULT_CHART_POSITION.y,
      width: position?.width ?? DEFAULT_CHART_POSITION.width,
      height: position?.height ?? DEFAULT_CHART_POSITION.height
    }
  );
}

// src/pptx/render/insert-chart-preview.ts
function insertChartPreviewSvg(doc, value, size, tile, translate, current) {
  if (tile && (value.type === "stock" || value.type === "combo")) {
    current = {
      chartType: value.type,
      categories: ["1", "2", "3", "4"],
      series: value.type === "stock" ? [
        { name: "", values: [6, 7, 5, 7] },
        { name: "", values: [2, 3, 1, 2] },
        { name: "", values: [3, 6, 2, 4] }
      ] : [
        { name: "", values: [2, 4, 3, 5], seriesChartType: "bar" },
        { name: "", values: [3, 5, 4, 6], seriesChartType: "line" }
      ],
      style: { hasLegend: false, hasTitle: false }
    };
  }
  const element = current ? {
    id: "preview",
    type: "chart",
    x: 0,
    y: 0,
    width: size.width,
    height: size.height,
    chartData: current
  } : createDefaultChartElement(
    value.type,
    { x: 0, y: 0, width: size.width, height: size.height },
    {
      title: tile ? "" : value.title,
      hasLegend: !tile,
      grouping: value.grouping
    }
  );
  const data = element.chartData;
  if (!data || chunkLPX27W27_cjs.resolveChartKind(data.chartType) === "unsupported") return "";
  const kind = chunkLPX27W27_cjs.resolveChartKind(data.chartType);
  const square = kind === "pie" || kind === "doughnut" || kind === "radar" || kind === "regionMap";
  const svg = chunkPUUOGGFU_cjs.renderChartViewModelSvg(
    doc,
    chunkLPX27W27_cjs.buildChartViewModel({ ...element, chartData: chunkLPX27W27_cjs.withResolvedPalette(data) }),
    square ? "xMidYMid meet" : "none",
    translate
  );
  svg.setAttribute("width", String(size.width));
  svg.setAttribute("height", String(size.height));
  const Serializer = doc.defaultView?.XMLSerializer ?? globalThis.XMLSerializer;
  return typeof Serializer === "function" ? new Serializer().serializeToString(svg) : "";
}

exports.DEFAULT_INSERT_CHART_KIND = DEFAULT_INSERT_CHART_KIND;
exports.DEFAULT_INSERT_CHART_TYPE = DEFAULT_INSERT_CHART_TYPE;
exports.GROUPED_INSERT_CHART_KINDS = GROUPED_INSERT_CHART_KINDS;
exports.INSERT_CHART_GROUPINGS = INSERT_CHART_GROUPINGS;
exports.INSERT_CHART_TYPES = INSERT_CHART_TYPES;
exports.buildChartExInsertData = buildChartExInsertData;
exports.createDefaultChartElement = createDefaultChartElement;
exports.insertChartPreviewSvg = insertChartPreviewSvg;
exports.isValidInsertChartData = isValidInsertChartData;
