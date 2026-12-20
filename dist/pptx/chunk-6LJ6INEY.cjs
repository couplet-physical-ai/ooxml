'use strict';

var chunkNTXHQHCS_cjs = require('./chunk-NTXHQHCS.cjs');

// src/pptx/render/ink-tilt-nib.ts
function tiltChannelsFromVectors(xs, ys) {
  const angles = [];
  const rawMagnitudes = [];
  const len = Math.min(xs.length, ys.length);
  for (let i = 0; i < len; i++) {
    const x = xs[i];
    const y = ys[i];
    if (!Number.isFinite(x) || !Number.isFinite(y)) {
      continue;
    }
    angles.push(Math.atan2(y, x));
    rawMagnitudes.push(Math.hypot(x, y));
  }
  if (angles.length === 0) {
    return void 0;
  }
  const max = Math.max(0, ...rawMagnitudes);
  const magnitudes = rawMagnitudes.map((m) => max > 0 ? Math.min(1, m / max) : 0);
  return { angles, magnitudes };
}
function interpolateAngle(angles, t) {
  if (angles.length === 0) {
    return 0;
  }
  if (angles.length === 1) {
    return angles[0];
  }
  const clampedT = Math.max(0, Math.min(1, t));
  const index = clampedT * (angles.length - 1);
  const lower = Math.floor(index);
  const upper = Math.min(lower + 1, angles.length - 1);
  const frac = index - lower;
  const diff = angles[upper] - angles[lower];
  const wrapped = diff - 2 * Math.PI * Math.round(diff / (2 * Math.PI));
  return angles[lower] + wrapped * frac;
}
function generateNibMarks(points, widths, tiltAngles, tiltMagnitudes, config) {
  if (points.length === 0 || tiltAngles.length === 0) {
    return [];
  }
  const minR = config.minRadius ?? 0.5;
  const maxR = config.maxRadius ?? config.baseWidth;
  const elongation = config.elongation ?? 0.6;
  return points.map((pt, i) => {
    const t = points.length === 1 ? 0.5 : i / (points.length - 1);
    const w = chunkNTXHQHCS_cjs.interpolateWidth(widths, t);
    const ratio = config.baseWidth > 0 ? w / config.baseWidth : 1;
    const rTilt = Math.max(minR, Math.min(maxR, config.baseWidth / 2 * ratio));
    const angle = interpolateAngle(tiltAngles, t);
    const magnitude = Math.max(0, Math.min(1, chunkNTXHQHCS_cjs.interpolateWidth(tiltMagnitudes, t)));
    const rPerp = rTilt * (1 + elongation * magnitude);
    const rotationDeg = angle * 180 / Math.PI + 90;
    return { cx: pt.x, cy: pt.y, rTilt, rPerp, rotationDeg };
  });
}

// src/pptx/render/ink-stamp-fill.ts
var SPACING = 0.5;
var MAX_STAMPS = 8192;
var MIN_STEP = 0.25;
function fillCircleGaps(circles) {
  return fillGaps(
    circles,
    (c) => c.r,
    (a, b, t) => ({
      cx: a.cx + (b.cx - a.cx) * t,
      cy: a.cy + (b.cy - a.cy) * t,
      r: a.r + (b.r - a.r) * t
    })
  );
}
function fillNibGaps(marks) {
  return fillGaps(
    marks,
    (m) => Math.min(m.rTilt, m.rPerp),
    (a, b, t) => {
      const turn = b.rotationDeg - a.rotationDeg;
      const wrapped = turn - 360 * Math.round(turn / 360);
      return {
        cx: a.cx + (b.cx - a.cx) * t,
        cy: a.cy + (b.cy - a.cy) * t,
        rTilt: a.rTilt + (b.rTilt - a.rTilt) * t,
        rPerp: a.rPerp + (b.rPerp - a.rPerp) * t,
        rotationDeg: a.rotationDeg + wrapped * t
      };
    }
  );
}
function fillGaps(stamps, radius, between) {
  if (stamps.length < 2) return stamps;
  let total = 0;
  for (let i = 1; i < stamps.length; i++) total += distance(stamps[i - 1], stamps[i]);
  const floor = Math.max(MIN_STEP, total / MAX_STAMPS);
  const out = [stamps[0]];
  for (let i = 1; i < stamps.length; i++) {
    const a = stamps[i - 1];
    const b = stamps[i];
    const step = Math.max(floor, Math.min(radius(a), radius(b)) * SPACING);
    const count = Math.ceil(distance(a, b) / step);
    for (let k = 1; k < count; k++) out.push(between(a, b, k / count));
    out.push(b);
  }
  return out;
}
function distance(a, b) {
  return Math.hypot(b.cx - a.cx, b.cy - a.cy);
}

// src/pptx/render/ink-stroke-view.ts
var HIGHLIGHTER_OPACITY_CEILING = 0.98;
function resolveBlendMode(input) {
  const isHighlighter = input.isHighlighter ?? input.opacity < HIGHLIGHTER_OPACITY_CEILING;
  return isHighlighter ? "multiply" : "normal";
}
function strokeConfig(baseWidth) {
  return { baseWidth, minRadius: 0.5, maxRadius: baseWidth * 1.5 };
}
function pointWidthsFor(input) {
  const { pressures, legacyPointWidths, width } = input;
  if (pressures && pressures.length > 1 && chunkNTXHQHCS_cjs.hasPressureVariation(pressures)) {
    return chunkNTXHQHCS_cjs.pressuresToWidths(pressures, width);
  }
  if (legacyPointWidths && legacyPointWidths.length > 1 && chunkNTXHQHCS_cjs.hasPressureVariation(legacyPointWidths)) {
    return legacyPointWidths;
  }
  return [width];
}
function buildInkStrokeView(input) {
  const { path, color, width, opacity, tiltAngles, tiltMagnitudes } = input;
  const base = { d: path, color, width, opacity, blendMode: resolveBlendMode(input) };
  if (tiltAngles && tiltAngles.length > 0) {
    const magnitudes = tiltMagnitudes ?? tiltAngles.map(() => 0.5);
    const nibMarks = fillNibGaps(
      generateNibMarks(
        chunkNTXHQHCS_cjs.extractPathPoints(path),
        pointWidthsFor(input),
        tiltAngles,
        magnitudes,
        strokeConfig(width)
      )
    );
    return { ...base, circles: null, nibMarks };
  }
  const circles = pressureCirclesFor(input);
  return { ...base, circles: circles && fillCircleGaps(circles), nibMarks: null };
}
function pressureCirclesFor(input) {
  const { pressures, legacyPointWidths, path, width } = input;
  if (pressures && pressures.length > 1 && chunkNTXHQHCS_cjs.hasPressureVariation(pressures)) {
    return chunkNTXHQHCS_cjs.generatePressureCircles(
      chunkNTXHQHCS_cjs.extractPathPoints(path),
      chunkNTXHQHCS_cjs.pressuresToWidths(pressures, width),
      strokeConfig(width)
    );
  }
  if (legacyPointWidths && legacyPointWidths.length > 1 && chunkNTXHQHCS_cjs.hasPressureVariation(legacyPointWidths)) {
    return chunkNTXHQHCS_cjs.generatePressureCircles(chunkNTXHQHCS_cjs.extractPathPoints(path), legacyPointWidths, strokeConfig(width));
  }
  return null;
}

// src/pptx/render/content-part-strokes.ts
function contentPartViewBox(element) {
  return `0 0 ${Math.max(element.width, 1)} ${Math.max(element.height, 1)}`;
}
function buildContentPartStrokes(element) {
  return (element.inkStrokes ?? []).map((stroke, index) => ({
    key: `stroke${index}`,
    ...buildInkStrokeView({
      path: stroke.path,
      color: stroke.color,
      width: stroke.width,
      opacity: stroke.opacity,
      pressures: stroke.pressures,
      tiltAngles: stroke.tiltAngles,
      tiltMagnitudes: stroke.tiltMagnitudes
    })
  }));
}

exports.buildContentPartStrokes = buildContentPartStrokes;
exports.buildInkStrokeView = buildInkStrokeView;
exports.contentPartViewBox = contentPartViewBox;
exports.generateNibMarks = generateNibMarks;
exports.tiltChannelsFromVectors = tiltChannelsFromVectors;
