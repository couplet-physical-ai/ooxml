'use strict';

var chunkXENKDXY6_cjs = require('./chunk-XENKDXY6.cjs');

// src/dialog/focus.ts
var MODAL_FOCUSABLE_SELECTOR = [
  "a[href]",
  "button:not([disabled])",
  'input:not([disabled]):not([type="hidden"])',
  "select:not([disabled])",
  "textarea:not([disabled])",
  '[contenteditable="true"]',
  '[tabindex]:not([tabindex="-1"])'
].join(",");
function isHiddenBranch(element) {
  if (element.hidden || element.inert || element.getAttribute("aria-hidden") === "true") {
    return true;
  }
  if (typeof element.checkVisibility === "function") {
    return false;
  }
  const style = element.ownerDocument.defaultView?.getComputedStyle(element);
  return style?.display === "none" || style?.visibility === "hidden";
}
function renderedChildren(node) {
  if (node instanceof Element && node.localName === "slot") {
    const assigned = node.assignedElements({ flatten: true });
    if (assigned.length > 0) return assigned;
  }
  const shadow = node instanceof Element ? node.shadowRoot : null;
  return Array.from((shadow ?? node).children);
}
function focusableElements(root, found = []) {
  for (const child of renderedChildren(root)) {
    if (child instanceof HTMLElement) {
      if (isHiddenBranch(child)) continue;
      if (child.matches(MODAL_FOCUSABLE_SELECTOR)) found.push(child);
    }
    focusableElements(child, found);
  }
  return found;
}
function modalFocusableElements(panel) {
  const stops = focusableElements(panel);
  const shown = stops.filter((stop) => stop.getClientRects().length > 0);
  return shown.length > 0 ? shown : stops;
}
function modalActiveElement(root) {
  return chunkXENKDXY6_cjs.deepActiveElement(root);
}
function renderedParent(node) {
  return (node instanceof Element ? node.assignedSlot : null) ?? node.parentNode ?? (node instanceof ShadowRoot ? node.host : null);
}
function isModalFocused(doc) {
  for (let node = modalActiveElement(doc); node; node = renderedParent(node)) {
    if (node instanceof Element && node.matches('[role="dialog"][aria-modal="true"]')) return true;
  }
  return false;
}
function containsComposed(panel, node) {
  let current = node;
  while (current) {
    if (current === panel) return true;
    current = renderedParent(current);
  }
  return false;
}

exports.MODAL_FOCUSABLE_SELECTOR = MODAL_FOCUSABLE_SELECTOR;
exports.containsComposed = containsComposed;
exports.isModalFocused = isModalFocused;
exports.modalActiveElement = modalActiveElement;
exports.modalFocusableElements = modalFocusableElements;
