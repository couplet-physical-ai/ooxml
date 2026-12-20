import { resolveOoxmlPresetMapping, getCapturedPreset, resolveDirectionSubtype, upsert, DEFAULT_ANIMATION_TRIGGER, DEFAULT_ANIMATION_DURATION_MS } from 'ooxml-core/pptx';
export { animationFor, hasAnimation, upsert } from 'ooxml-core/pptx';

// src/pptx/render/animation-direction-options.ts
var DIRECTION_VALUES = [
  "fromTop",
  "fromBottom",
  "fromLeft",
  "fromRight",
  "fromTopLeft",
  "fromTopRight",
  "fromBottomLeft",
  "fromBottomRight"
];
var ANIMATION_DIRECTION_LABEL_KEYS = {
  fromTop: "pptx.animation.direction.fromTop",
  fromBottom: "pptx.animation.direction.fromBottom",
  fromLeft: "pptx.animation.direction.fromLeft",
  fromRight: "pptx.animation.direction.fromRight",
  fromTopLeft: "pptx.animation.direction.fromTopLeft",
  fromTopRight: "pptx.animation.direction.fromTopRight",
  fromBottomLeft: "pptx.animation.direction.fromBottomLeft",
  fromBottomRight: "pptx.animation.direction.fromBottomRight",
  horizontal: "pptx.animation.direction.horizontal",
  vertical: "pptx.animation.direction.vertical",
  horizontalIn: "pptx.animation.direction.horizontalIn",
  horizontalOut: "pptx.animation.direction.horizontalOut",
  verticalIn: "pptx.animation.direction.verticalIn",
  verticalOut: "pptx.animation.direction.verticalOut",
  in: "pptx.animation.direction.in",
  out: "pptx.animation.direction.out",
  objectCenter: "pptx.animation.direction.objectCenter",
  slideCenter: "pptx.animation.direction.slideCenter",
  inSlightly: "pptx.animation.direction.inSlightly",
  outSlightly: "pptx.animation.direction.outSlightly",
  inFromScreenCenter: "pptx.animation.direction.inFromScreenCenter",
  outFromScreenCenter: "pptx.animation.direction.outFromScreenCenter",
  outFromScreenBottom: "pptx.animation.direction.outFromScreenBottom",
  inToScreenBottom: "pptx.animation.direction.inToScreenBottom"
};
var EDGES = DIRECTION_VALUES.slice(0, 4);
var PRESET_DIRECTIONS = {
  flyIn: DIRECTION_VALUES,
  flyOut: DIRECTION_VALUES,
  crawlIn: DIRECTION_VALUES,
  crawlOut: DIRECTION_VALUES,
  wipeIn: EDGES,
  wipeOut: EDGES,
  peekIn: EDGES,
  peekOut: EDGES,
  stretchIn: EDGES
};
var DIRECTIONAL_PRESETS = new Set(Object.keys(PRESET_DIRECTIONS));
function directionValuesForPreset(preset) {
  if (!preset) return [];
  const edges = PRESET_DIRECTIONS[preset];
  if (edges) return edges;
  const mapping = resolveOoxmlPresetMapping(preset);
  if (!mapping || mapping.presetClass !== "entr" && mapping.presetClass !== "exit") return [];
  switch (mapping.presetId) {
    case 2:
    case 7:
      return DIRECTION_VALUES;
    case 12:
    case 17:
    case 22:
      return EDGES;
    case 3:
      return ["horizontal", "vertical"];
    case 4:
    case 6:
    case 8:
    case 13:
      return ["in", "out"];
    case 16:
      return ["verticalIn", "horizontalIn", "verticalOut", "horizontalOut"];
    case 23:
      return mapping.presetClass === "entr" ? ["in", "inSlightly", "out", "outSlightly", "inFromScreenCenter", "outFromScreenBottom"] : ["in", "inSlightly", "out", "outSlightly", "outFromScreenCenter", "inToScreenBottom"];
    case 53:
      return ["objectCenter", "slideCenter"];
    default:
      return [];
  }
}
function directionForAnimationSubtype(preset, subtype) {
  const mapping = resolveOoxmlPresetMapping(
    preset,
    (cls, id) => getCapturedPreset(cls, id)?.defaultSubtype
  );
  return mapping && subtype !== void 0 ? directionValuesForPreset(preset).find(
    (value) => resolveDirectionSubtype(mapping, value) === subtype
  ) : void 0;
}
function effectiveDirection(entry, values) {
  if (entry?.direction && values.includes(entry.direction)) {
    return entry.direction;
  }
  return values.includes("fromBottom") ? "fromBottom" : values[0];
}
function directionValuesFor(slideAnimations, elementId) {
  const entry = slideAnimations.find((a) => a.elementId === elementId);
  if (!entry) {
    return [];
  }
  const entrance = directionValuesForPreset(entry.entrance);
  return entrance.length > 0 ? entrance : directionValuesForPreset(entry.exit);
}
var ENTRANCE_PRESET_VALUES = [
  "appear",
  "fadeIn",
  "flyIn",
  "zoomIn",
  "bounceIn",
  "wipeIn",
  "splitIn",
  "dissolveIn",
  "floatIn",
  "growTurnIn"
];
var EXIT_PRESET_VALUES = [
  "fadeOut",
  "flyOut",
  "zoomOut",
  "bounceOut",
  "wipeOut",
  "shrinkOut",
  "dissolveOut",
  "disappear"
];
var EMPHASIS_PRESET_VALUES = [
  "spin",
  "pulse",
  "colorWave",
  "bounce",
  "flash",
  "growShrink",
  "teeter",
  "wave",
  "boldFlash"
];
var TRIGGER_VALUES = [
  "onClick",
  "onShapeClick",
  "onHover",
  "afterPrevious",
  "withPrevious",
  "afterDelay",
  // "On bookmark": starts when a media element reaches a bookmark. Pairs with
  // the bookmark picker from `animation-bookmark-trigger`.
  "onMediaBookmark"
];
var TRIGGER_OPTIONS = TRIGGER_VALUES.map((value) => ({ value, labelKey: `pptx.animation.trigger.${value}` }));
var TIMING_CURVE_VALUES = [
  "ease",
  "ease-in",
  "ease-out",
  "linear"
];
var REPEAT_MODE_VALUES = [
  "none",
  "untilNextClick",
  "untilEndOfSlide"
];
var SEQUENCE_VALUES = [
  "asOne",
  "byParagraph",
  "byWord",
  "byLetter"
];
function showDirectionPicker(slideAnimations, elementId) {
  return directionValuesFor(slideAnimations, elementId).length > 0;
}
function setEffect(anims, elementId, group, preset) {
  const value = preset === "none" ? void 0 : preset;
  return upsert(anims, elementId, (cur) => {
    const next = { ...cur, [group]: value };
    if (!next.entrance && !next.exit && !next.emphasis && !next.motionPath) {
      return null;
    }
    return next;
  });
}
function setAnimationEntrance(anims, elementId, preset) {
  return setEffect(anims, elementId, "entrance", preset);
}
function setAnimationExit(anims, elementId, preset) {
  return setEffect(anims, elementId, "exit", preset);
}
function setAnimationEmphasis(anims, elementId, preset) {
  return setEffect(anims, elementId, "emphasis", preset);
}
function setTrigger(anims, elementId, trigger) {
  return upsert(anims, elementId, (cur) => ({ ...cur, ...triggerChangePatch(cur, trigger) }));
}
function triggerChangePatch(current, trigger) {
  const keepsTarget = trigger === current?.trigger && (trigger === "onShapeClick" || trigger === "onMediaBookmark");
  return keepsTarget ? {
    trigger,
    triggerShapeId: current?.triggerShapeId,
    triggerBookmark: current?.triggerBookmark
  } : { trigger, triggerShapeId: void 0, triggerBookmark: void 0 };
}
function setTriggerShapeId(anims, elementId, triggerShapeId) {
  return upsert(anims, elementId, (cur) => ({ ...cur, triggerShapeId }));
}
function setDuration(anims, elementId, durationMs) {
  const clamped = Math.max(100, Math.min(1e4, durationMs));
  return upsert(anims, elementId, (cur) => ({ ...cur, durationMs: clamped }));
}
function setDelay(anims, elementId, delayMs) {
  const clamped = Math.max(0, Math.min(1e4, delayMs));
  return upsert(anims, elementId, (cur) => ({ ...cur, delayMs: clamped }));
}
function setTimingCurve(anims, elementId, timingCurve) {
  return upsert(anims, elementId, (cur) => ({ ...cur, timingCurve }));
}
function setDirection(anims, elementId, direction) {
  return upsert(anims, elementId, (cur) => ({ ...cur, direction }));
}
function setSequence(anims, elementId, sequence) {
  return upsert(anims, elementId, (cur) => ({ ...cur, sequence }));
}
function setRepeatCount(anims, elementId, repeatCount) {
  const clamped = Math.max(1, Math.min(100, repeatCount));
  return upsert(anims, elementId, (cur) => ({ ...cur, repeatCount: clamped }));
}
function setRepeatMode(anims, elementId, repeatMode) {
  const value = repeatMode === "none" ? void 0 : repeatMode;
  return upsert(anims, elementId, (cur) => ({ ...cur, repeatMode: value }));
}
function removeAnimation(anims, elementId) {
  const idx = anims.findIndex((a) => a.elementId === elementId);
  if (idx < 0) {
    return [...anims];
  }
  const result = anims.filter((a) => a.elementId !== elementId);
  return reindexOrder(result);
}
function reorderAnimationUp(anims, elementId) {
  return reorderByDelta(anims, elementId, -1);
}
function reorderAnimationDown(anims, elementId) {
  return reorderByDelta(anims, elementId, 1);
}
function reorderAnimationTo(animations, source, targetIndex) {
  const sorted = [...animations].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const sourceIndex = typeof source === "number" ? source : sorted.findIndex((a) => a.elementId === source.elementId);
  if (sourceIndex < 0 || sourceIndex >= sorted.length || targetIndex < 0 || targetIndex >= sorted.length || sourceIndex === targetIndex) {
    return reindexOrder(sorted);
  }
  const [moved] = sorted.splice(sourceIndex, 1);
  sorted.splice(targetIndex, 0, moved);
  return reindexOrder(sorted);
}
function applyAnimationPreset(animations, elementId, group, preset) {
  const exists = animations.some((a) => a.elementId === elementId);
  if (exists) {
    return animations.map((a) => a.elementId === elementId ? { ...a, [group]: preset } : a);
  }
  return [
    ...animations,
    {
      elementId,
      [group]: preset,
      durationMs: DEFAULT_ANIMATION_DURATION_MS,
      order: animations.length,
      trigger: DEFAULT_ANIMATION_TRIGGER
    }
  ];
}
function removeElementAnimation(animations, elementId) {
  return animations.filter((a) => a.elementId !== elementId);
}
var MIN_TIMELINE_BAR_WIDTH_PERCENT = 2;
function buildAnimationTimelineBars(animations) {
  const sorted = [...animations].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const total = Math.max(
    1,
    ...sorted.map((animation) => (animation.delayMs ?? 0) + (animation.durationMs ?? 500))
  );
  return sorted.map((animation) => ({
    elementId: animation.elementId,
    leftPercent: (animation.delayMs ?? 0) / total * 100,
    widthPercent: Math.max(
      (animation.durationMs ?? 500) / total * 100,
      MIN_TIMELINE_BAR_WIDTH_PERCENT
    )
  }));
}
function reorderByDelta(anims, elementId, delta) {
  const sorted = [...anims].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const idx = sorted.findIndex((a) => a.elementId === elementId);
  if (idx < 0) {
    return [...anims];
  }
  const swapIdx = idx + delta;
  if (swapIdx < 0 || swapIdx >= sorted.length) {
    return [...anims];
  }
  const tmp = sorted[idx];
  sorted[idx] = sorted[swapIdx];
  sorted[swapIdx] = tmp;
  return reindexOrder(sorted);
}
function reindexOrder(anims) {
  return anims.map((a, i) => ({ ...a, order: i }));
}

export { ANIMATION_DIRECTION_LABEL_KEYS, DIRECTIONAL_PRESETS, DIRECTION_VALUES, EMPHASIS_PRESET_VALUES, ENTRANCE_PRESET_VALUES, EXIT_PRESET_VALUES, REPEAT_MODE_VALUES, SEQUENCE_VALUES, TIMING_CURVE_VALUES, TRIGGER_OPTIONS, TRIGGER_VALUES, applyAnimationPreset, buildAnimationTimelineBars, directionForAnimationSubtype, directionValuesFor, directionValuesForPreset, effectiveDirection, removeAnimation, removeElementAnimation, reorderAnimationDown, reorderAnimationTo, reorderAnimationUp, setAnimationEmphasis, setAnimationEntrance, setAnimationExit, setDelay, setDirection, setDuration, setRepeatCount, setRepeatMode, setSequence, setTimingCurve, setTrigger, setTriggerShapeId, showDirectionPicker, triggerChangePatch };
