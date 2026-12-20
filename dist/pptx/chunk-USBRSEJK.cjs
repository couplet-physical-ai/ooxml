'use strict';

// src/pptx/render/animation-preset-labels.ts
var ANIMATION_PRESET_VALUES = [
  // Entrance
  "appear",
  "fadeIn",
  "flyIn",
  "zoomIn",
  "bounceIn",
  "wipeIn",
  "splitIn",
  "dissolveIn",
  "wheelIn",
  "blindsIn",
  "boxIn",
  "floatIn",
  "riseUp",
  "swivel",
  "expandIn",
  "checkerboardIn",
  "flashIn",
  "peekIn",
  "randomBarsIn",
  "spinnerIn",
  "growTurnIn",
  // Exit
  "fadeOut",
  "flyOut",
  "zoomOut",
  "bounceOut",
  "wipeOut",
  "shrinkOut",
  "dissolveOut",
  "disappear",
  // Emphasis
  "spin",
  "pulse",
  "colorWave",
  "bounce",
  "flash",
  "growShrink",
  "teeter",
  "transparency",
  "boldFlash",
  "wave"
];
function animationPresetLabelKey(preset) {
  return `pptx.animation.preset.${preset}`;
}
function animationCatalogPresetSlug(presetId) {
  return presetId.split(".").map((part, index) => index === 0 ? part : part.charAt(0).toUpperCase() + part.slice(1)).join("");
}
function animationCatalogPresetLabelKey(presetId) {
  return `pptx.animation.catalogPreset.${animationCatalogPresetSlug(presetId)}`;
}
function isAnimationCatalogPresetId(token) {
  return token.includes(".");
}
function animationEffectLabelKey(anim) {
  const token = anim.entrance ?? anim.emphasis ?? anim.exit;
  if (!token || token === "none") {
    return anim.motionPath ? "pptx.animation.motionPath.label" : "pptx.animation.animation";
  }
  return isAnimationCatalogPresetId(token) ? animationCatalogPresetLabelKey(token) : animationPresetLabelKey(token);
}
function animationEffectLabel(anim, translate) {
  return translate(animationEffectLabelKey(anim));
}

exports.ANIMATION_PRESET_VALUES = ANIMATION_PRESET_VALUES;
exports.animationCatalogPresetLabelKey = animationCatalogPresetLabelKey;
exports.animationCatalogPresetSlug = animationCatalogPresetSlug;
exports.animationEffectLabel = animationEffectLabel;
exports.animationEffectLabelKey = animationEffectLabelKey;
exports.animationPresetLabelKey = animationPresetLabelKey;
exports.isAnimationCatalogPresetId = isAnimationCatalogPresetId;
