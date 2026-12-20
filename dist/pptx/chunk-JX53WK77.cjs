'use strict';

var chunkILK3L4ZV_cjs = require('./chunk-ILK3L4ZV.cjs');

// src/pptx/render/motion-path-presets.ts
var K = 0.5523;
var RX = 0.125;
var RY = 0.2222;
var CIRCLE = [
  "M 0 0",
  `C ${-K * RX} 0 ${-RX} ${-RY + K * RY} ${-RX} ${-RY}`,
  `C ${-RX} ${-RY - K * RY} ${-K * RX} ${ -2 * RY} 0 ${ -2 * RY}`,
  `C ${K * RX} ${ -2 * RY} ${RX} ${-RY - K * RY} ${RX} ${-RY}`,
  `C ${RX} ${-RY + K * RY} ${K * RX} 0 0 0`
].join(" ").replace(/(\d\.\d{4})\d+/gu, "$1");
var MOTION_PATH_PRESETS = [
  // -- Lines ---------------------------------------------------------------
  { id: "lineRight", family: "lines", path: "M 0 0 L 0.25 0" },
  { id: "lineLeft", family: "lines", path: "M 0 0 L -0.25 0" },
  { id: "lineDown", family: "lines", path: "M 0 0 L 0 0.25" },
  { id: "lineUp", family: "lines", path: "M 0 0 L 0 -0.25" },
  { id: "lineDiagonalUpRight", family: "lines", path: "M 0 0 L 0.25 -0.25" },
  { id: "lineDiagonalDownRight", family: "lines", path: "M 0 0 L 0.25 0.25" },
  { id: "lineDiagonalUpLeft", family: "lines", path: "M 0 0 L -0.25 -0.25" },
  { id: "lineDiagonalDownLeft", family: "lines", path: "M 0 0 L -0.25 0.25" },
  // -- Arcs ----------------------------------------------------------------
  {
    id: "arcUp",
    family: "arcs",
    path: "M 0 0 C 0 -0.1227 0.0559 -0.2222 0.125 -0.2222 C 0.1941 -0.2222 0.25 -0.1227 0.25 0"
  },
  {
    id: "arcDown",
    family: "arcs",
    path: "M 0 0 C 0 0.1227 0.0559 0.2222 0.125 0.2222 C 0.1941 0.2222 0.25 0.1227 0.25 0"
  },
  {
    id: "arcRight",
    family: "arcs",
    path: "M 0 0 C 0.069 0 0.125 0.0995 0.125 0.2222 C 0.125 0.3449 0.069 0.4444 0 0.4444"
  },
  {
    id: "arcLeft",
    family: "arcs",
    path: "M 0 0 C -0.069 0 -0.125 0.0995 -0.125 0.2222 C -0.125 0.3449 -0.069 0.4444 0 0.4444"
  },
  // -- Turns ---------------------------------------------------------------
  { id: "turnUp", family: "turns", path: "M 0 0 L 0.25 0 L 0.25 -0.25" },
  { id: "turnDown", family: "turns", path: "M 0 0 L 0.25 0 L 0.25 0.25" },
  { id: "turnRight", family: "turns", path: "M 0 0 L 0 0.25 L 0.25 0.25" },
  { id: "turnLeft", family: "turns", path: "M 0 0 L 0 0.25 L -0.25 0.25" },
  {
    id: "sCurve",
    family: "turns",
    path: "M 0 0 C 0.0833 -0.1111 0.1667 0.1111 0.25 0"
  },
  {
    id: "zigzag",
    family: "turns",
    path: "M 0 0 L 0.0625 -0.1111 L 0.125 0 L 0.1875 -0.1111 L 0.25 0"
  },
  // -- Shapes --------------------------------------------------------------
  { id: "circle", family: "shapes", path: CIRCLE },
  { id: "square", family: "shapes", path: "M 0 0 L 0.125 0 L 0.125 -0.2222 L 0 -0.2222 Z" },
  { id: "triangle", family: "shapes", path: "M 0 0 L 0.0625 -0.2222 L 0.125 0 Z" },
  {
    id: "diamond",
    family: "shapes",
    path: "M 0 0 L 0.0625 -0.1111 L 0.125 0 L 0.0625 0.1111 Z"
  },
  {
    id: "hexagon",
    family: "shapes",
    path: "M 0 0 L 0.0417 -0.1111 L 0.125 -0.1111 L 0.1667 0 L 0.125 0.1111 L 0.0417 0.1111 Z"
  },
  // -- Loops ---------------------------------------------------------------
  {
    id: "loopDeLoop",
    family: "loops",
    path: "M 0 0 C 0.0625 0 0.0972 -0.2222 0.1667 -0.2222 C 0.2361 -0.2222 0.2708 0 0.1667 0 L 0.3333 0"
  },
  {
    id: "figureEight",
    family: "loops",
    path: "M 0 0 C -0.0833 0 -0.0833 -0.2222 0 -0.2222 C 0.0833 -0.2222 0.0833 0 0.1667 0 C 0.25 0 0.25 -0.2222 0.1667 -0.2222 C 0.0833 -0.2222 0.0833 0 0 0"
  },
  {
    id: "spiral",
    family: "loops",
    path: "M 0 0 C 0.0417 0 0.0417 -0.0741 0 -0.0741 C -0.0625 -0.0741 -0.0625 -0.1852 0 -0.1852 C 0.0833 -0.1852 0.0833 -0.3333 0 -0.3333"
  }
];
var MOTION_PATH_FAMILIES = [
  "lines",
  "arcs",
  "turns",
  "shapes",
  "loops"
];
function motionPathFamilyLabelKey(family) {
  return `pptx.animation.motionPath.family.${family}`;
}
function motionPathPresetLabelKey(presetId) {
  return `pptx.animation.motionPath.preset.${presetId}`;
}
function motionPathPresetById(presetId) {
  return MOTION_PATH_PRESETS.find((preset) => preset.id === presetId);
}
function motionPathPresetsByFamily(family) {
  return MOTION_PATH_PRESETS.filter((preset) => preset.family === family);
}
function motionPathPresetIdForPath(path) {
  if (!path) {
    return void 0;
  }
  const normalized = path.trim().replace(/\s+/gu, " ");
  return MOTION_PATH_PRESETS.find(
    (preset) => preset.path.trim().replace(/\s+/gu, " ") === normalized
  )?.id;
}
var DEFAULT_MOTION_PATH_PRESET_ID = "lineRight";

// src/pptx/render/ribbon-animations-state.ts
var ANIMATION_RIBBON_CATEGORIES = [
  {
    group: "entrance",
    labelKey: "pptx.animation.entrance",
    fallback: "Entrance",
    presets: chunkILK3L4ZV_cjs.ENTRANCE_PRESET_VALUES
  },
  {
    group: "emphasis",
    labelKey: "pptx.animation.emphasis",
    fallback: "Emphasis",
    presets: chunkILK3L4ZV_cjs.EMPHASIS_PRESET_VALUES
  },
  {
    group: "exit",
    labelKey: "pptx.animation.exit",
    fallback: "Exit",
    presets: chunkILK3L4ZV_cjs.EXIT_PRESET_VALUES
  }
];
function animationsLabel(state, key, fallback) {
  const value = state.translate?.(key);
  return value && value !== key ? value : fallback;
}
function animationsGated(state) {
  return !state.editable || !state.hasSelection;
}
var BUCKETS = {
  entrance: chunkILK3L4ZV_cjs.ENTRANCE_PRESET_VALUES,
  emphasis: chunkILK3L4ZV_cjs.EMPHASIS_PRESET_VALUES,
  exit: chunkILK3L4ZV_cjs.EXIT_PRESET_VALUES
};
function canRequestAnimations(state, intent) {
  if (intent.kind === "command") {
    if (intent.value === "animationPane") {
      return true;
    }
    return ["preview", "effectOptions", "trigger", "remove"].includes(intent.value) && !animationsGated(state);
  }
  if (animationsGated(state)) {
    return false;
  }
  if (intent.group === "motionPath") {
    return motionPathPresetById(intent.preset) !== void 0;
  }
  const bucket = BUCKETS[intent.group];
  return bucket?.includes(intent.preset) ?? false;
}

exports.ANIMATION_RIBBON_CATEGORIES = ANIMATION_RIBBON_CATEGORIES;
exports.DEFAULT_MOTION_PATH_PRESET_ID = DEFAULT_MOTION_PATH_PRESET_ID;
exports.MOTION_PATH_FAMILIES = MOTION_PATH_FAMILIES;
exports.MOTION_PATH_PRESETS = MOTION_PATH_PRESETS;
exports.animationsGated = animationsGated;
exports.animationsLabel = animationsLabel;
exports.canRequestAnimations = canRequestAnimations;
exports.motionPathFamilyLabelKey = motionPathFamilyLabelKey;
exports.motionPathPresetById = motionPathPresetById;
exports.motionPathPresetIdForPath = motionPathPresetIdForPath;
exports.motionPathPresetLabelKey = motionPathPresetLabelKey;
exports.motionPathPresetsByFamily = motionPathPresetsByFamily;
