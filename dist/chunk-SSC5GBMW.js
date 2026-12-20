import { NodeSelection } from 'prosemirror-state';

// src/docx/drawing-layout-default.ts
var key = "ooxml-word-drawing-wrap", values = /* @__PURE__ */ new Set([
  "inline",
  "square",
  "tight",
  "through",
  "topAndBottom",
  "behind",
  "front"
]), session = /* @__PURE__ */ new WeakMap();
function isDrawingWrap(value) {
  return values.has(value);
}
function defaultDrawingWrap(doc, kind) {
  let win = doc.defaultView;
  if (!win) return;
  let fallback = session.get(win)?.get(kind);
  if (fallback) return fallback;
  try {
    let saved = win.localStorage.getItem(`${key}.${kind}`);
    if (saved && isDrawingWrap(saved)) return saved;
  } catch {
    return;
  }
}
function saveDrawingWrap(doc, kind, wrap) {
  let win = doc.defaultView;
  if (win)
    try {
      win.localStorage.setItem(`${key}.${kind}`, wrap), session.get(win)?.delete(kind);
    } catch {
      let defaults = session.get(win) ?? /* @__PURE__ */ new Map();
      defaults.set(kind, wrap), session.set(win, defaults);
    }
}
var countsAsFloat = (node) => node.type.name === "image" && !!(node.attrs.anchored && (node.attrs.partName || node.attrs.shape || node.attrs.chart || node.attrs.diagram || node.attrs.ink || node.attrs.legacyInk)), isFloat = (node) => countsAsFloat(node) && !node.attrs.diagram && !node.attrs.legacyInk, isShapeFloat = (node) => isFloat(node) && !!node.attrs.shape;
function shapeSpecOf(node) {
  if (typeof node.attrs.shape == "string")
    try {
      return JSON.parse(node.attrs.shape);
    } catch {
      return;
    }
}
function locateFloat(doc, blockId, index) {
  let found;
  return doc.descendants((node, pos) => {
    if (found) return false;
    if (node.type.name !== "paragraph") return true;
    if (String(node.attrs.id) !== blockId) return false;
    let count = 0;
    return node.forEach((child, offset) => {
      countsAsFloat(child) && count++ === index && isFloat(child) && (found = { pos: pos + 1 + offset, node: child, blockId, index });
    }), false;
  }), found;
}
function selectedFloat(state) {
  let { selection } = state;
  return selection instanceof NodeSelection ? floatAtPosition(state.doc, selection.from) : void 0;
}
function floatAtPosition(doc, pos) {
  let node = doc.nodeAt(pos);
  if (!node || !isFloat(node)) return;
  let $pos = doc.resolve(pos), paragraph = $pos.parent;
  if (paragraph.type.name !== "paragraph") return;
  let index = 0;
  return paragraph.forEach((child, offset) => {
    offset < $pos.parentOffset && countsAsFloat(child) && index++;
  }), {
    pos,
    node,
    blockId: String(paragraph.attrs.id),
    index
  };
}
var number = (value) => Number.parseFloat(value ?? "") || 0;
function boxOf(element) {
  return {
    x: number(element.style.left),
    y: number(element.style.top),
    width: number(element.style.width),
    height: number(element.style.height)
  };
}
function place(element, box) {
  Object.assign(element.style, {
    left: `${box.x}px`,
    top: `${box.y}px`,
    width: `${box.width}px`,
    height: `${box.height}px`
  });
}
function nextFloatHeight(doc) {
  let highest = 0;
  return doc.descendants((node) => node.type.name !== "image" ? true : (node.attrs.anchored && (highest = Math.max(highest, parsePlacement(node.attrs.placement)?.relativeHeight ?? 0)), false)), highest + 1;
}
var CURSORS = {
  nw: "nwse-resize",
  se: "nwse-resize",
  ne: "nesw-resize",
  sw: "nesw-resize",
  n: "ns-resize",
  s: "ns-resize",
  e: "ew-resize",
  w: "ew-resize"
};
function parsePlacement(value) {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
}

export { CURSORS, boxOf, countsAsFloat, defaultDrawingWrap, floatAtPosition, isDrawingWrap, isFloat, isShapeFloat, locateFloat, nextFloatHeight, number, parsePlacement, place, saveDrawingWrap, selectedFloat, shapeSpecOf };
