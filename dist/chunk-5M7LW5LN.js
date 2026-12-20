// src/composed.ts
function composedWithin(node, scope) {
  let at = node;
  for (; at && at !== scope; ) at = at.parentNode ?? at.host;
  return at === scope;
}
function deepActiveElement(root) {
  let active = root.activeElement;
  for (; active?.shadowRoot?.activeElement; )
    active = active.shadowRoot.activeElement;
  return active;
}

export { composedWithin, deepActiveElement };
