'use strict';

var chunkPUUOGGFU_cjs = require('./chunk-PUUOGGFU.cjs');
var chunkLPX27W27_cjs = require('./chunk-LPX27W27.cjs');

// src/pptx/render/chart-canvas-drag.ts
var CHART_DRAG_THRESHOLD_PX = 3;
var STYLE_ELEMENT_ID = "pptx-chart-interaction-styles";
var INTERACTION_CSS = `
.pptx-chart-interactive svg [data-chart-part] { pointer-events: auto; cursor: pointer; }
.pptx-chart-interactive svg [data-chart-part]:hover { filter: brightness(1.12); }
.pptx-chart-interactive svg [data-chart-part='title'] { cursor: text; }
/* A data label is decoration painted ON TOP of the mark it describes, so it
   must never intercept that mark's click. The treemap made this unmissable -
   its label sits dead-centre on the cell, so clicking a cell hit the <text> and
   selected nothing - but every kind's data labels overlap their marks. Only
   labels are excluded: the chart title is itself a part and stays clickable.
   Bindings whose chart <svg> is blanket pointer-events:none (React) never saw
   this; the other three did, which is exactly why the rule belongs here. */
.pptx-chart-interactive svg text:not([data-chart-part]) { pointer-events: none; }
/* The full-chart effect images of the chart Format pane (shadow, glow, bevel, decorated
   axis lines, text effects: rects painted with a "-fmt-" pattern) sit over the marks
   and must let their clicks through, like the labels above. */
.pptx-chart-interactive svg rect[fill*="-fmt-"]:not([data-chart-part]) { pointer-events: none; }
.pptx-chart-interactive svg .pptx-chart-part-selected { filter: drop-shadow(0 0 2.5px #3b82f6); }
.pptx-chart-interactive svg .pptx-chart-part-selected:hover { filter: drop-shadow(0 0 2.5px #3b82f6) brightness(1.12); }
`;
function ensureChartInteractionStyles() {
  if (typeof document === "undefined" || document.getElementById(STYLE_ELEMENT_ID)) {
    return;
  }
  const style = document.createElement("style");
  style.id = STYLE_ELEMENT_ID;
  style.textContent = INTERACTION_CSS;
  document.head.appendChild(style);
}
var CHART_INTERACTIVE_CLASS = "pptx-chart-interactive";
var CHART_PART_SELECTED_CLASS = "pptx-chart-part-selected";
function isChartInteractionArmed(node) {
  let current = node;
  while (current && typeof current.closest === "function") {
    if (current.closest(`.${CHART_INTERACTIVE_CLASS}`) !== null) {
      return true;
    }
    const root = typeof current.getRootNode === "function" ? current.getRootNode() : null;
    current = root?.host ?? null;
  }
  return false;
}
function applyChartPartHighlight(root, part) {
  if (!root) {
    return;
  }
  for (const node of root.querySelectorAll(`.${CHART_PART_SELECTED_CLASS}`)) {
    node.classList.remove(CHART_PART_SELECTED_CLASS);
  }
  if (!part) {
    return;
  }
  const pointSelector = part.pointIndex !== void 0 ? `[data-chart-point='${part.pointIndex}']` : ":not([data-chart-point])";
  const selector = `[data-chart-part='${part.role}'][data-chart-series='${part.seriesIndex}']${pointSelector}`;
  for (const node of root.querySelectorAll(selector)) {
    node.classList.add(CHART_PART_SELECTED_CLASS);
  }
}
function beginChartValueDrag(params) {
  const { part, viewModel, chartData, clientY } = params;
  if (part.role !== "dataPoint" || part.pointIndex === void 0 || !viewModel.valueDrag) {
    return null;
  }
  const startValue = chartData.series[part.seriesIndex]?.values[part.pointIndex] ?? 0;
  return {
    part,
    drag: viewModel.valueDrag,
    svgHeight: viewModel.svgHeight,
    startClientY: clientY,
    anchorViewY: chunkPUUOGGFU_cjs.dragAnchorViewY(startValue, viewModel.valueDrag, part.seriesIndex),
    baseChartData: chartData,
    moved: false,
    lastData: null
  };
}
function advanceChartValueDrag(state, clientY, svgHeight) {
  if (!state.moved && Math.abs(clientY - state.startClientY) < CHART_DRAG_THRESHOLD_PX) {
    return null;
  }
  if (svgHeight === 0 || state.part.pointIndex === void 0) {
    return null;
  }
  state.moved = true;
  const deltaViewY = (clientY - state.startClientY) / svgHeight * state.svgHeight;
  const value = chunkPUUOGGFU_cjs.dragValueForPart(
    state.anchorViewY + deltaViewY,
    state.drag,
    state.part.seriesIndex
  );
  const chartData = chunkPUUOGGFU_cjs.withChartPointValue(
    state.baseChartData,
    state.part.seriesIndex,
    state.part.pointIndex,
    value
  );
  state.lastData = chartData;
  return { chartData, value };
}

// src/pptx/render/chart-3d-persp-oblique.ts
function perspObliqueCameraFor(box, rotXDeg, rotYDeg) {
  return {
    box,
    yaw: 0,
    pitch: 0,
    dist: 1,
    oblique: {
      shearX: Math.sin(rotYDeg * Math.PI / 180),
      shearY: Math.sin(rotXDeg * Math.PI / 180)
    }
  };
}
function perspObliqueToCamera(box, oblique, p) {
  const x = p[0] - box.w / 2;
  const y = p[1] - box.h / 2;
  const z = p[2] - box.d / 2;
  return [x + z * oblique.shearX, y + z * oblique.shearY, 1];
}
function buildPerspObliqueCamera(three, view, oblique, svgWidth, svgHeight) {
  const camera = new three.Camera();
  const reach = Math.hypot(view.box.w, view.box.h, view.box.d);
  const sx = 2 * view.focal / svgWidth;
  const sy = 2 * view.focal / svgHeight;
  camera.projectionMatrix.set(
    sx,
    0,
    sx * oblique.shearX,
    2 * view.cx / svgWidth - 1,
    0,
    sy,
    sy * oblique.shearY,
    1 - 2 * view.cy / svgHeight,
    0,
    0,
    1 / reach,
    0,
    0,
    0,
    0,
    1
  );
  camera.projectionMatrixInverse.copy(camera.projectionMatrix).invert();
  return camera;
}
function perspObliqueBoxMatrix(three, box) {
  return new three.Matrix4().makeTranslation(-box.w / 2, -box.h / 2, -box.d / 2);
}

// src/pptx/render/chart-3d-persp-view.ts
var PERSP_PITCH_PER_ROTX = 0.92;
var PERSP_DEFAULT_FOV = 30;
function perspToCamera(camera, p) {
  if (camera.oblique) {
    return perspObliqueToCamera(camera.box, camera.oblique, p);
  }
  const x = p[0] - camera.box.w / 2;
  const y = p[1] - camera.box.h / 2;
  const z = p[2] - camera.box.d / 2;
  const cy = Math.cos(camera.yaw);
  const sy = Math.sin(camera.yaw);
  const cp = Math.cos(camera.pitch);
  const sp = Math.sin(camera.pitch);
  const x1 = x * cy + z * sy;
  const z1 = -x * sy + z * cy;
  return [x1, y * cp + z1 * sp, z1 * cp - y * sp + camera.dist];
}
function perspToScreen(view, p) {
  const [X, Y, Z] = perspToCamera(view, p);
  return { x: view.cx + view.focal * X / Z, y: view.cy - view.focal * Y / Z };
}
function perspCameraFor(box, rotXDeg, rotYDeg, fovDeg = PERSP_DEFAULT_FOV) {
  const diagonal = Math.hypot(box.w, box.h, box.d);
  const fov = Math.min(Math.max(fovDeg, 1), 170);
  const dist = diagonal / (2 * Math.tan(fov / 2 * Math.PI / 180));
  return {
    box,
    yaw: rotYDeg * Math.PI / 180,
    pitch: rotXDeg * PERSP_PITCH_PER_ROTX * Math.PI / 180,
    dist
  };
}
function boxCorners(box) {
  return Array.from({ length: 8 }, (_, i) => [
    (i & 1) * box.w,
    (i >> 1 & 1) * box.h,
    (i >> 2 & 1) * box.d
  ]);
}
function perspUnitBounds(camera, points = boxCorners(camera.box)) {
  let minX = Infinity;
  let maxX = -Infinity;
  let minY = Infinity;
  let maxY = -Infinity;
  for (const p of points) {
    const [X, Y, Z] = perspToCamera(camera, p);
    minX = Math.min(minX, X / Z);
    maxX = Math.max(maxX, X / Z);
    minY = Math.min(minY, -Y / Z);
    maxY = Math.max(maxY, -Y / Z);
  }
  return { minX, maxX, minY, maxY };
}
function fitPerspView(camera, rect, points) {
  const b = perspUnitBounds(camera, points);
  const focal = Math.min(
    (rect.right - rect.left) / (b.maxX - b.minX),
    (rect.bottom - rect.top) / (b.maxY - b.minY)
  );
  return {
    ...camera,
    focal,
    cx: (rect.left + rect.right) / 2 - focal * (b.minX + b.maxX) / 2,
    cy: (rect.top + rect.bottom) / 2 - focal * (b.minY + b.maxY) / 2
  };
}
function perspScreenToPlaneY(view, sx, sy, y) {
  const dx = (sx - view.cx) / view.focal;
  const dy = (view.cy - sy) / view.focal;
  const cp = Math.cos(view.pitch);
  const sp = Math.sin(view.pitch);
  const cyw = Math.cos(view.yaw);
  const syw = Math.sin(view.yaw);
  const invPitch = (X, Y, Z) => [
    X,
    Y * cp - Z * sp,
    Y * sp + Z * cp
  ];
  const invYaw = (x1, z1) => [
    x1 * cyw - z1 * syw,
    x1 * syw + z1 * cyw
  ];
  const [ox1, oy, oz1] = invPitch(0, 0, -view.dist);
  const [dx1, dyb, dz1] = invPitch(dx, dy, 1);
  const [ox, oz] = invYaw(ox1, oz1);
  const [ddx, ddz] = invYaw(dx1, dz1);
  const target = y - view.box.h / 2;
  if (Math.abs(dyb) < 1e-12) {
    return null;
  }
  const t = (target - oy) / dyb;
  if (t <= 0) {
    return null;
  }
  return { x: ox + ddx * t + view.box.w / 2, z: oz + ddz * t + view.box.d / 2 };
}
function buildPerspCamera(three, view, svgWidth, svgHeight) {
  if (view.oblique) {
    return buildPerspObliqueCamera(three, view, view.oblique, svgWidth, svgHeight);
  }
  const reach = Math.hypot(view.box.w, view.box.h, view.box.d);
  const near = Math.max(view.dist - reach, view.dist * 0.05);
  const far = view.dist + reach;
  const camera = new three.PerspectiveCamera(30, svgWidth / svgHeight, near, far);
  camera.projectionMatrix.set(
    2 * view.focal / svgWidth,
    0,
    2 * view.cx / svgWidth - 1,
    0,
    0,
    2 * view.focal / svgHeight,
    1 - 2 * view.cy / svgHeight,
    0,
    0,
    0,
    -(far + near) / (far - near),
    -2 * far * near / (far - near),
    0,
    0,
    -1,
    0
  );
  const e = camera.projectionMatrix.elements;
  e[8] = -e[8];
  e[9] = -e[9];
  camera.projectionMatrixInverse.copy(camera.projectionMatrix).invert();
  return camera;
}
function perspBoxMatrix(three, view) {
  if (view.oblique) {
    return perspObliqueBoxMatrix(three, view.box);
  }
  const { w, h, d } = view.box;
  return new three.Matrix4().makeScale(1, 1, -1).multiply(new three.Matrix4().makeTranslation(0, 0, view.dist)).multiply(new three.Matrix4().makeRotationX(-view.pitch)).multiply(new three.Matrix4().makeRotationY(view.yaw)).multiply(new three.Matrix4().makeTranslation(-w / 2, -h / 2, -d / 2));
}

// src/pptx/render/chart-3d-pie-layout.ts
var PT = 4 / 3;
var PIE_THICKNESS = 0.23;
var PIE_PITCH_PER_ROTX = 0.91;
var PIE_CAMERA_DIAGONALS = 1.38;
var RECT_MARGIN = 18 * PT;
var RECT_TOP_WITH_TITLE = 48 * PT;
var RECT_TOP_NO_TITLE = 14 * PT;
var RECT_BOTTOM_WITH_LEGEND = 44 * PT;
var RECT_BOTTOM_NO_LEGEND = 14 * PT;
var RIM_SAMPLES = 96;
function pieRimPoint(cx, cz, radius, angle) {
  return { x: cx + radius * Math.sin(angle), z: cz + radius * Math.cos(angle) };
}
function widenPieViewModel(vm, element) {
  const width = vm.svgHeight * (element.width / Math.max(element.height, 1));
  const dx = (width - vm.svgWidth) / 2;
  if (Math.abs(dx) < 1e-6) {
    return vm;
  }
  return {
    ...vm,
    svgWidth: width,
    titleX: vm.titleX + dx,
    legendX: vm.legendAnchor === "middle" ? vm.legendX + dx : vm.legendX
  };
}
function computePieChartLayout(element, vm) {
  if (element.type !== "chart" || !element.chartData) {
    return null;
  }
  const chartData = element.chartData;
  const series = chartData.series[0];
  if (!series || series.values.length === 0) {
    return null;
  }
  const view3D = chartData.view3D;
  const thickness = PIE_THICKNESS * ((view3D?.hPercent ?? 100) / 100);
  const box = { w: 2, h: thickness, d: 2 };
  const camera = perspCameraFor(box, 0, view3D?.rotY ?? 0);
  camera.pitch = (view3D?.rotX ?? 30) * PIE_PITCH_PER_ROTX * Math.PI / 180;
  camera.dist = PIE_CAMERA_DIAGONALS * Math.hypot(box.w, box.h, box.d);
  const rim = [];
  for (let i = 0; i < RIM_SAMPLES; i++) {
    const a = i / RIM_SAMPLES * Math.PI * 2;
    const p = pieRimPoint(1, 1, 1, a);
    rim.push([p.x, 0, p.z], [p.x, box.h, p.z]);
  }
  const hasLegend = chartData.style?.hasLegend !== false && (chartData.style?.legendPosition ?? "b") === "b";
  const view = fitPerspView(
    camera,
    {
      left: RECT_MARGIN,
      right: vm.svgWidth - RECT_MARGIN,
      top: vm.title ? RECT_TOP_WITH_TITLE : RECT_TOP_NO_TITLE,
      bottom: vm.svgHeight - (hasLegend ? RECT_BOTTOM_WITH_LEGEND : RECT_BOTTOM_NO_LEGEND)
    },
    rim
  );
  const explosionOf = (i) => Math.max(
    0,
    (series.dataPoints?.find((d) => d.idx === i)?.explosion ?? series.explosion ?? 0) / 100
  );
  const values = series.values.map((v) => Number.isFinite(v) ? Math.abs(v) : 0);
  const maxExplosion = values.reduce((m, _v, i) => Math.max(m, explosionOf(i)), 0);
  const radius = 1 / (1 + maxExplosion);
  const total = values.reduce((t, v) => t + v, 0) || 1;
  let angle = (chartData.firstSliceAngle ?? 0) * Math.PI / 180;
  const slices = values.map((value, i) => {
    const startAngle = angle;
    const endAngle = angle + value / total * Math.PI * 2;
    angle = endAngle;
    const mid = (startAngle + endAngle) / 2;
    const out = explosionOf(i) * radius;
    return {
      pointIndex: i,
      value: series.values[i],
      color: vm.legend[i]?.color ?? "#4472c4",
      startAngle,
      endAngle,
      offset: { x: out * Math.sin(mid), z: out * Math.cos(mid) }
    };
  });
  return {
    view,
    center: { x: 1, y: box.h * radius, z: 1 },
    radius,
    thickness: box.h * radius,
    slices
  };
}

// src/pptx/render/bar-chart-3d-hit-test.ts
function buildBarChart3DHoverTooltip(hit, data) {
  if (!hit) {
    return void 0;
  }
  return chunkLPX27W27_cjs.buildMarkTooltip(
    data.seriesNames[hit.seriesIndex],
    data.categoryLabels[hit.categoryIndex],
    hit.value,
    data.numberFormats?.[hit.seriesIndex]
  );
}

// src/pptx/render/chart-3d-oblique-bars.ts
function formatValueLabel(chartData, grouping, v) {
  if (grouping === "percentStacked") {
    return `${Math.round(v * 100)}%`;
  }
  return chunkLPX27W27_cjs.formatAxisValueWithUnits(
    v,
    chartData.axes?.find((a) => a.axisType === "valAx")
  );
}
function obliqueBarTaper(shape, lo, hi, extent, value) {
  switch (shape) {
    case "cone":
    case "pyramid":
      return value >= 0 ? { bottom: 1, top: 0 } : { bottom: 0, top: 1 };
    case "coneToMax":
    case "pyramidToMax": {
      const at = (p) => Math.min(1, Math.max(0, 1 - p / Math.max(extent, 1e-9)));
      return { bottom: at(lo), top: at(hi) };
    }
    default:
      return { bottom: 1, top: 1 };
  }
}
function valuePos(layout, v) {
  return (v - layout.range.min) * layout.valueScale;
}
function buildBars(chartData, vm, layout, dims) {
  const catExtent = layout.horizontal ? layout.box.h : layout.box.w;
  const catWidth = catExtent / dims.nCat;
  const barW = catWidth / (dims.slots + dims.gapWidth);
  const rowDepth = barW * (1 + dims.gapDepth);
  const colors = seriesColors(chartData, vm);
  const valueExtent = layout.horizontal ? layout.box.w : layout.box.h;
  const baseline = Math.min(Math.max(0, layout.range.min), layout.range.max);
  const bars = [];
  for (let c = 0; c < dims.nCat; c++) {
    let pos = baseline;
    let neg = baseline;
    const total = chartData.series.reduce((sum, s) => sum + Math.abs(s.values[c] ?? 0), 0);
    chartData.series.forEach((series, s) => {
      const raw = series.values[c];
      if (raw === void 0 || Number.isNaN(raw)) {
        return;
      }
      const value = layout.grouping === "percentStacked" ? total ? raw / total : 0 : raw;
      let from = baseline;
      let to = value;
      if (layout.grouping === "stacked" || layout.grouping === "percentStacked") {
        from = value >= 0 ? pos : neg;
        to = from + value;
        if (value >= 0) {
          pos = to;
        } else {
          neg = to;
        }
      }
      const shape = series.shape ?? chartData.barShape ?? "box";
      const slot = layout.grouping === "clustered" ? s : 0;
      const row = layout.grouping === "standard" ? s : 0;
      const catStart = c * catWidth + dims.gapWidth * barW / 2 + slot * barW;
      const lo = valuePos(layout, Math.max(Math.min(from, to), layout.range.min));
      const hi = valuePos(layout, Math.min(Math.max(from, to), layout.range.max));
      const z = row * rowDepth + (rowDepth - barW) / 2;
      const along = layout.horizontal ? { x: lo, w: Math.max(hi - lo, 0), y: catStart, h: barW } : { x: catStart, w: barW, y: lo, h: Math.max(hi - lo, 0) };
      bars.push({
        ...along,
        z,
        d: barW,
        color: colors[s],
        seriesIndex: s,
        categoryIndex: c,
        value: raw,
        shape,
        taper: obliqueBarTaper(shape, lo, hi, valueExtent, raw)
      });
    });
  }
  return bars;
}
function seriesColors(chartData, vm) {
  return chartData.series.map(
    (s, i) => vm.legend.find((entry) => entry.label === s.name)?.color ?? vm.legend[i]?.color ?? "#4472c4"
  );
}
function buildGridlines(layout) {
  const { w, h, d } = layout.box;
  const lines = [];
  const span = layout.range.max - layout.range.min;
  for (const v of chunkLPX27W27_cjs.axisTickValues({ ...layout.range, span })) {
    const p = valuePos(layout, v);
    if (layout.horizontal) {
      lines.push({ from: [p, 0, d], to: [p, h, d] }, { from: [p, 0, 0], to: [p, 0, d] });
    } else {
      lines.push({ from: [0, p, d], to: [w, p, d] }, { from: [0, p, 0], to: [0, p, d] });
    }
  }
  return lines;
}

exports.CHART_DRAG_THRESHOLD_PX = CHART_DRAG_THRESHOLD_PX;
exports.CHART_INTERACTIVE_CLASS = CHART_INTERACTIVE_CLASS;
exports.CHART_PART_SELECTED_CLASS = CHART_PART_SELECTED_CLASS;
exports.advanceChartValueDrag = advanceChartValueDrag;
exports.applyChartPartHighlight = applyChartPartHighlight;
exports.beginChartValueDrag = beginChartValueDrag;
exports.buildBarChart3DHoverTooltip = buildBarChart3DHoverTooltip;
exports.buildBars = buildBars;
exports.buildGridlines = buildGridlines;
exports.buildPerspCamera = buildPerspCamera;
exports.computePieChartLayout = computePieChartLayout;
exports.ensureChartInteractionStyles = ensureChartInteractionStyles;
exports.fitPerspView = fitPerspView;
exports.formatValueLabel = formatValueLabel;
exports.isChartInteractionArmed = isChartInteractionArmed;
exports.obliqueBarTaper = obliqueBarTaper;
exports.perspBoxMatrix = perspBoxMatrix;
exports.perspCameraFor = perspCameraFor;
exports.perspObliqueCameraFor = perspObliqueCameraFor;
exports.perspScreenToPlaneY = perspScreenToPlaneY;
exports.perspToScreen = perspToScreen;
exports.pieRimPoint = pieRimPoint;
exports.widenPieViewModel = widenPieViewModel;
