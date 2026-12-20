'use strict';

// src/composed.ts
function composedWithin(node, scope) {
  let at = node;
  while (at && at !== scope) at = at.parentNode ?? at.host;
  return at === scope;
}
function deepActiveElement(root) {
  let active = root.activeElement;
  while (active?.shadowRoot?.activeElement) {
    active = active.shadowRoot.activeElement;
  }
  return active;
}

exports.composedWithin = composedWithin;
exports.deepActiveElement = deepActiveElement;
