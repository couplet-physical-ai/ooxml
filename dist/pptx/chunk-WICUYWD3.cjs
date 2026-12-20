'use strict';

// src/ribbon/safe-svg.ts
var BLOCKED_ELEMENTS = /* @__PURE__ */ new Set(["script", "foreignobject", "iframe", "object", "embed"]);
var isUnsafeAttribute = ({ name, value }) => /^on/i.test(name) || /^(?:(?:java|vb)script:|data:(?!image\/))/i.test(
  value.replace(/[\0- \x7f-\x9f\u200b-\u200d\ufeff]/g, "")
);
function parseSvgPreview(doc, svg) {
  const Parser = doc.defaultView?.DOMParser ?? globalThis.DOMParser;
  if (typeof Parser !== "function") return null;
  const parsed = new Parser().parseFromString(svg, "image/svg+xml");
  const root = parsed.documentElement;
  if (root.localName !== "svg" || parsed.getElementsByTagName("parsererror").length > 0)
    return null;
  for (const node of Array.from(root.querySelectorAll("*"))) {
    if (BLOCKED_ELEMENTS.has(node.localName.toLowerCase())) {
      node.remove();
      continue;
    }
    for (const attribute of Array.from(node.attributes))
      if (isUnsafeAttribute(attribute)) node.removeAttribute(attribute.name);
  }
  for (const attribute of Array.from(root.attributes))
    if (isUnsafeAttribute(attribute)) root.removeAttribute(attribute.name);
  return doc.importNode(root, true);
}

exports.parseSvgPreview = parseSvgPreview;
