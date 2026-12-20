import { createInkReplay } from './chunk-N4ZGDTWZ.js';
import { inkTools } from './chunk-J2753JH6.js';

// raw-css:src/docx/draw-surface.css?raw
var draw_surface_default = `/* The Draw tab's pointer surface over the pages, the lasso's selection, Ink Replay and the tab's own
   ribbon commands, added with the tab. */
.dve-ink-surface {
	position: absolute;
	left: 0;
	top: 0;
}
.dve-ink-lasso-box {
	position: absolute;
	box-sizing: border-box;
	border: 1px dashed var(--blue, #2b579a);
	pointer-events: none;
	z-index: 4;
}
.dve-ink-replay {
	position: absolute;
	left: 0;
	top: 0;
	pointer-events: none;
	overflow: visible;
	z-index: 5;
}
.dve-ink-replaying .dve-print-float[data-ink] {
	visibility: hidden;
}
.dve-canvas.dve-inking {
	position: relative;
}

/* The Draw tab's commands size to their captions, which wrap between words and never clip
   ("Mit Toucheingabe zeichnen" in German), as Excel's do. A caption wraps near 104 pixels, but
   never narrower than its longest word ("Freihandwiedergabe"). */
:is(.ribbon-group, .ribbon-overflow-panel) button.ribbon-large.dve-draw-command {
	width: auto;
	min-width: 52px;
}
:is(.ribbon-group, .ribbon-overflow-panel) button.dve-draw-command > span {
	min-width: min-content;
	max-width: 104px;
	overflow: visible;
	text-overflow: clip;
	overflow-wrap: normal;
}
.ribbon-popover.dve-add-pen-menu {
	grid-template-columns: minmax(120px, max-content);
	gap: 0;
	padding: 4px;
}
.dve-add-pen-item {
	min-height: 28px;
	padding: 6px 12px;
	border: 0;
	border-radius: 4px;
	background: transparent;
	color: inherit;
	font: inherit;
	text-align: start;
	cursor: pointer;
}
.dve-add-pen-item:is(:hover, :focus-visible) {
	background: var(--accent-soft);
	outline: none;
}
`;

// src/docx/draw-replay-run.ts
function injectDrawStyles(node) {
  let host = node.getRootNode(), root = host instanceof ShadowRoot ? host : (node.ownerDocument ?? document).head;
  if (root.querySelector("style[data-draw-surface]")) return;
  let style = document.createElement("style");
  style.dataset.drawSurface = "", style.textContent = draw_surface_default, root.append(style);
}
function startInkReplay(scroller, targets, ended, canvasShown) {
  let origin = scroller.getBoundingClientRect(), strokes = targets.flatMap((target) => {
    let rect = target.element.getBoundingClientRect(), kx = rect.width / (target.ink.width || 1), ky = rect.height / (target.ink.height || 1);
    return target.ink.strokes.map((stroke) => ({
      points: inkTools().inkPathPoints(stroke.path).map((point) => ({
        x: rect.left - origin.left + scroller.scrollLeft + point.x * kx,
        y: rect.top - origin.top + scroller.scrollTop + point.y * ky
      })),
      style: { ...stroke, width: stroke.width * kx }
    }));
  }), svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.classList.add("dve-ink-replay"), svg.setAttribute("aria-hidden", "true"), svg.setAttribute("width", String(scroller.scrollWidth)), svg.setAttribute("height", String(scroller.scrollHeight)), injectDrawStyles(scroller), scroller.classList.add("dve-inking", "dve-ink-replaying"), scroller.append(svg);
  let dispose = () => {
    svg.remove(), scroller.classList.remove("dve-ink-replaying"), canvasShown() || scroller.classList.remove("dve-inking");
  }, replay = createInkReplay(
    svg,
    strokes,
    (time, duration, playing) => {
      !playing && time >= duration && setTimeout(ended, 400);
    },
    inkTools()
  );
  if (!replay) {
    dispose();
    return;
  }
  return replay.toggle(), { replay, dispose };
}

// src/docx/draw-helpers.ts
var helpers, parsed = /* @__PURE__ */ new Map();
function inkOf(node) {
  let attr = node.attrs.ink;
  if (!(typeof attr != "string" || node.type.name !== "image")) {
    if (!parsed.has(attr)) {
      parsed.size > 63 && parsed.clear();
      let ink;
      try {
        ink = JSON.parse(attr);
      } catch {
        ink = void 0;
      }
      parsed.set(attr, ink);
    }
    return parsed.get(attr);
  }
}
function setDrawHelpers(value) {
  helpers = { ...value, inkOf };
}
function drawHelpers() {
  if (!helpers) throw new Error("The Draw tab ran before it was loaded.");
  return helpers;
}

export { drawHelpers, injectDrawStyles, setDrawHelpers, startInkReplay };
