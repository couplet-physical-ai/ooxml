import { showInTopLayer } from './chunk-QHBIZZ3I.js';

// src/xlsx/grid/dom.ts
function h(doc, tag, className, attrs) {
  let node = doc.createElement(tag);
  if (className && (node.className = className), attrs) for (let [name, value] of Object.entries(attrs)) node.setAttribute(name, value);
  return node;
}
function place(node, left, top, width, height) {
  node.style.left = `${left}px`, node.style.top = `${top}px`, node.style.width = `${Math.max(0, width)}px`, node.style.height = `${Math.max(0, height)}px`;
}
function toggleClass(node, name, on) {
  node.classList.contains(name) !== on && node.classList.toggle(name, on);
}
function svgNode(doc, markup) {
  let holder = doc.createElement("div");
  return holder.innerHTML = markup, holder.firstElementChild ?? doc.createElement("span");
}
var viewOf = (node) => node.ownerDocument?.defaultView ?? (typeof window > "u" ? null : window);
function nextFrame(node, fn) {
  let win = viewOf(node);
  if (win?.requestAnimationFrame) {
    let id2 = win.requestAnimationFrame(() => fn());
    return () => win.cancelAnimationFrame(id2);
  }
  let id = setTimeout(fn, 16);
  return () => clearTimeout(id);
}
function ensureStyle(root, id, css) {
  if (root.querySelector(`style[data-xg-style="${id}"]`)) return;
  let style = (root.ownerDocument ?? document).createElement("style");
  style.dataset.xgStyle = id, style.textContent = css, root.append(style);
}
function showPopupAt(container, popup, x, y, flipAt) {
  let origin = container.getBoundingClientRect();
  popup.style.left = `${origin.left + x}px`, popup.style.top = `${origin.top + y}px`, container.append(popup), showInTopLayer(popup);
  let view = container.ownerDocument.defaultView, width = view?.innerWidth ?? 1024, height = view?.innerHeight ?? 768, w = popup.offsetWidth, h2 = popup.offsetHeight;
  if (!w || !h2 || (popup.style.left = `${Math.max(4, Math.min(origin.left + x, width - w - 4))}px`, origin.top + y + h2 <= height - 4)) return;
  let above = flipAt === void 0 ? -1 : origin.top + flipAt - h2;
  popup.style.top = `${above >= 4 ? above : Math.max(4, height - h2 - 4)}px`;
}

export { ensureStyle, h, nextFrame, place, showPopupAt, svgNode, toggleClass, viewOf };
