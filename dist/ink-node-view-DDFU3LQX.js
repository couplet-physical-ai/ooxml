import { inkPaint } from 'ooxml-core/docx/layout';

// src/docx/ink-node-view.ts
function parse(value) {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
}
var inkOf = (node) => node.type.name === "image" ? parse(node.attrs.ink) : void 0;
function paintInk(dom, node) {
  let width = Number(node.attrs.widthPx) || 1, height = Number(node.attrs.heightPx) || 1, at = node.attrs.anchored ? parse(node.attrs.placement) ?? {} : void 0, selected = dom.classList.contains("dve-ink-selected");
  dom.className = at ? "dve-ink dve-ink-floating" : "dve-ink", dom.classList.toggle("dve-ink-selected", selected), Object.assign(dom.style, {
    left: at ? `${at.offsetXPx ?? 0}px` : "",
    top: at ? `${at.offsetYPx ?? 0}px` : "",
    width: `${width}px`,
    height: `${height}px`
  }), dom.setAttribute("role", "img"), dom.setAttribute("aria-label", String(node.attrs.altText || node.attrs.drawingName || "Ink"));
  let host = dom, key = `${width} ${height} ${node.attrs.ink ?? node.attrs.legacyInk}`;
  if (host._ink === key) return;
  host._ink = key;
  let ink = inkOf(node), legacyInk = ink ? void 0 : parse(node.attrs.legacyInk);
  legacyInk ? dom.dataset.legacyInk = "" : delete dom.dataset.legacyInk;
  let markup = inkPaint({
    ...ink ? { ink } : {},
    ...legacyInk ? { legacyInk } : {},
    widthPx: width,
    heightPx: height
  }).chart?.svg, svg = markup ? new DOMParser().parseFromString(markup, "image/svg+xml").documentElement : void 0;
  dom.replaceChildren(...svg?.localName === "svg" ? [document.importNode(svg, true)] : []);
}

export { inkOf, paintInk };
