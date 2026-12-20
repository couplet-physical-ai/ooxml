'use strict';

// src/pptx/render/small-caps-dom.ts
var cssName = (key) => key.startsWith("--") ? key : key.replace(/[A-Z]/g, (char) => `-${char.toLowerCase()}`);
var runs = /* @__PURE__ */ new WeakMap();
function render(span) {
  const run = runs.get(span);
  const text = span.textContent ?? "";
  const caret = caretOffset(span);
  span.replaceChildren(
    ...run.parts(text).map((part) => {
      const element = span.ownerDocument.createElement("span");
      element.setAttribute(run.partAttribute, part.style?.fontSize ? "small" : "");
      for (const [key, value] of Object.entries(part.style ?? {})) {
        element.style.setProperty(cssName(key), String(value));
      }
      element.textContent = part.text;
      return element;
    })
  );
  run.text = text;
  if (caret !== void 0) {
    placeCaret(span, caret);
  }
}
function fillSmallCapsRun(span, font, segmentStyle, surface, tools, track) {
  span.style.removeProperty("font-variant-caps");
  span.style.textDecoration = span.style.textDecoration.replace(/\s*line-through/, "");
  const double = segmentStyle?.strikeType === "dblStrike" && !segmentStyle.underline;
  const layer = segmentStyle?.strikethrough && !span.style.backgroundImage ? tools.strikeLayer(font, double) : void 0;
  for (const [key, value] of Object.entries(layer ?? {})) {
    span.style.setProperty(cssName(key), String(value));
  }
  const strike = segmentStyle?.strikethrough && !span.style.backgroundImage ? { textDecoration: "line-through", ...double ? { textDecorationStyle: "double" } : {} } : void 0;
  const authoredPx = tools.authoredLetterSpacingPx(segmentStyle);
  runs.set(span, {
    parts: (text) => tools.nestSmallCaps([{ text }], font, authoredPx, segmentStyle?.baseline, strike, track),
    partAttribute: tools.partAttribute
  });
  render(span);
  const host = surface ?? span.closest('[contenteditable="true"], [data-inline-editor]');
  if (host && !watched.has(host)) {
    watched.add(host);
    const resplit = () => resplitSmallCapsRuns(host);
    host.addEventListener("input", (event) => {
      if (!event.isComposing) {
        resplit();
      }
    });
    host.addEventListener("compositionend", resplit);
  }
}
function caretOffset(span) {
  const selection = span.ownerDocument.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0) : void 0;
  if (!range?.collapsed || !span.contains(range.startContainer)) {
    return void 0;
  }
  const before = span.ownerDocument.createRange();
  before.selectNodeContents(span);
  before.setEnd(range.startContainer, range.startOffset);
  return before.toString().length;
}
function placeCaret(span, offset) {
  const walker = span.ownerDocument.createTreeWalker(span, NodeFilter.SHOW_TEXT);
  let left = offset;
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const length = node.length;
    if (left <= length) {
      span.ownerDocument.getSelection()?.collapse(node, left);
      return;
    }
    left -= length;
  }
}
function resplitSmallCapsRuns(root) {
  for (const span of root.querySelectorAll("span")) {
    const run = runs.get(span);
    if (run && run.text !== span.textContent && !span.querySelector("br")) {
      render(span);
    }
  }
}
var watched = /* @__PURE__ */ new WeakSet();

exports.fillSmallCapsRun = fillSmallCapsRun;
exports.resplitSmallCapsRuns = resplitSmallCapsRuns;
