'use strict';

// src/pptx/render/context-menu-target.ts
var INLINE_EDITOR_SELECTOR = "[data-inline-editor]";
function isInsideInlineEditor(target) {
  if (!target || !("closest" in target) || typeof target.closest !== "function") {
    return false;
  }
  return target.closest(INLINE_EDITOR_SELECTOR) !== null;
}
function resolveContextMenuElementId(directId, target, inlineEditingElementId) {
  if (directId) {
    return directId;
  }
  if (!inlineEditingElementId) {
    return null;
  }
  return isInsideInlineEditor(target) ? inlineEditingElementId : null;
}

exports.INLINE_EDITOR_SELECTOR = INLINE_EDITOR_SELECTOR;
exports.isInsideInlineEditor = isInsideInlineEditor;
exports.resolveContextMenuElementId = resolveContextMenuElementId;
