'use strict';

// src/pptx/render/element-hit-test.ts
var ELEMENT_ID_SELECTOR = "[data-element-id]";
var SELECTION_OVERLAY_SELECTOR = "[data-pptx-selection-overlay]";
function asElement(target) {
  if (!target || typeof target.closest !== "function") {
    return null;
  }
  return target;
}
function resolveHitElementId(target) {
  return asElement(target)?.closest(ELEMENT_ID_SELECTOR)?.getAttribute("data-element-id") ?? null;
}
function resolveElementIdChain(target, stageRoot) {
  const scoped = stageRoot !== void 0;
  if (scoped && !stageRoot) {
    return [];
  }
  const hit = asElement(target)?.closest(ELEMENT_ID_SELECTOR);
  if (!hit || scoped && (hit === stageRoot || !stageRoot?.contains(hit))) {
    return [];
  }
  const chain = [];
  let node = hit;
  while (node && node !== stageRoot) {
    const id = node.getAttribute("data-element-id");
    if (id) {
      chain.push(id);
    }
    node = node.parentElement;
  }
  return scoped && node !== stageRoot ? [] : chain;
}
function resolveTopLevelElementId(target, stageRoot) {
  const chain = resolveElementIdChain(target, stageRoot);
  return chain.length > 0 ? chain[chain.length - 1] : null;
}
function resolveEditTargetElementId(target, stageRoot, selectedElementId) {
  const direct = resolveTopLevelElementId(target, stageRoot);
  if (direct) {
    return direct;
  }
  return asElement(target)?.closest(SELECTION_OVERLAY_SELECTOR) ? selectedElementId : null;
}

exports.ELEMENT_ID_SELECTOR = ELEMENT_ID_SELECTOR;
exports.SELECTION_OVERLAY_SELECTOR = SELECTION_OVERLAY_SELECTOR;
exports.resolveEditTargetElementId = resolveEditTargetElementId;
exports.resolveElementIdChain = resolveElementIdChain;
exports.resolveHitElementId = resolveHitElementId;
exports.resolveTopLevelElementId = resolveTopLevelElementId;
