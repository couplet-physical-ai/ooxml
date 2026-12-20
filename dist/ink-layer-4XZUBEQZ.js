import { createInkReplay } from './chunk-N4ZGDTWZ.js';
import { inkTools } from './chunk-J2753JH6.js';
import { defineInkCanvas } from './chunk-OMQB6QWS.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { anchorToPixelBox, pixelBoxToAnchor } from 'ooxml-core/xlsx';

var zoomOf = (view) => view.zoom() / 100;
function sheetInks(view, editable = true) {
  let sheet = view.sheet();
  if (!sheet) return [];
  let f = zoomOf(view);
  return sheet.drawings.flatMap((drawing, index) => {
    if (drawing.kind !== "ink" || editable && drawing.truncated) return [];
    let box = anchorToPixelBox(sheet, drawing.anchor, view.metrics);
    return [
      {
        index,
        ink: drawing,
        box: { x: box.x / f, y: box.y / f, width: box.w / f, height: box.h / f }
      }
    ];
  });
}
function anchorOf(view, box) {
  let sheet = view.sheet(), f = zoomOf(view);
  return pixelBoxToAnchor(
    sheet,
    { x: box.x * f, y: box.y * f, w: box.width * f, h: box.height * f },
    view.metrics
  );
}
function fittedInk(view, entry, strokes) {
  let { ink, box } = entry, fit = inkTools().fitInkBox(strokes, ink, box);
  return fit ? {
    anchor: anchorOf(view, fit.box),
    ink: { strokes: fit.strokes, width: fit.width, height: fit.height }
  } : { anchor: ink.anchor, ink: { strokes, width: ink.width, height: ink.height } };
}

// src/xlsx/grid/ink-replay-run.ts
function startInkReplay(view, ended) {
  let g = view.geometry, f = zoomOf(view), main = g.box("main"), { ox, oy } = g.origin("main"), strokes = sheetInks(view, false).flatMap(({ ink, box }) => {
    let kx = box.width / (ink.width || 1), ky = box.height / (ink.height || 1);
    return ink.strokes.map((stroke) => ({
      points: inkTools().inkPathPoints(stroke.path).map((point) => ({
        x: main.x + (box.x + point.x * kx) * f - ox,
        y: main.y + (box.y + point.y * ky) * f - oy
      })),
      style: { ...stroke, width: stroke.width * f }
    }));
  }), svg = view.doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.classList.add("xg-ink-replay"), svg.setAttribute("aria-hidden", "true"), svg.setAttribute("width", String(view.view.clientWidth)), svg.setAttribute("height", String(view.view.clientHeight)), view.view.append(svg), view.root.classList.add("xg-ink-replaying");
  let replay = createInkReplay(
    svg,
    strokes,
    (time, duration, playing) => {
      !playing && time >= duration && setTimeout(ended, 400);
    },
    inkTools()
  );
  if (!replay) {
    svg.remove(), view.root.classList.remove("xg-ink-replaying");
    return;
  }
  return replay.toggle(), replay;
}

// src/xlsx/grid/ink-selection.ts
var InkSelection = class {
  #view;
  #held = [];
  #boxes = [];
  #sheet = -1;
  constructor(view) {
    this.#view = view;
  }
  /** Holds the strokes inside `polygon` (sheet points at 100%) and frames them. */
  select(polygon) {
    this.clear(), !(polygon.length < 3) && (this.#sheet = this.#view.sheetIndex(), this.#held = sheetInks(this.#view).flatMap(({ index, ink, box }) => {
      let local = polygon.map((point) => ({
        x: (point.x - box.x) * ink.width / (box.width || 1),
        y: (point.y - box.y) * ink.height / (box.height || 1)
      })), indexes = inkTools().lassoInkStrokes(ink.strokes, local);
      return indexes.length ? (this.#frame({ index, ink, box }, indexes), [{ index, ink, strokes: ink.strokes, indexes }]) : [];
    }), this.#view.ctx.requestRender());
  }
  /** The held strokes, or all strokes of the selected ink drawing; drops a stale selection. */
  held() {
    if (this.#held.length && !this.#current() && this.clear(), this.#held.length) return this.#held;
    let index = this.#view.ctx.selection.get().drawing, drawing = index === void 0 ? void 0 : this.#view.sheet()?.drawings[index];
    return index !== void 0 && drawing?.kind === "ink" && !drawing.truncated ? [
      {
        index,
        ink: drawing,
        strokes: drawing.strokes,
        indexes: drawing.strokes.map((_, at) => at)
      }
    ] : [];
  }
  get size() {
    return this.#current() ? this.#held.length : 0;
  }
  /** Whether every held drawing is still the one the lasso framed. */
  #current() {
    let drawings = this.#view.sheet()?.drawings;
    return this.#view.sheetIndex() === this.#sheet && this.#held.every(
      ({ index, ink, strokes }) => drawings?.[index] === ink && ink.strokes === strokes
    );
  }
  #frame(entry, indexes) {
    let { ink, box } = entry, bounds = inkTools().inkStrokesBounds(indexes.map((index) => ink.strokes[index]));
    if (!bounds) return;
    let f = zoomOf(this.#view), kx = box.width / (ink.width || 1), ky = box.height / (ink.height || 1), frame = this.#view.doc.createElement("div");
    frame.className = "xg-ink-lasso", frame.setAttribute("aria-hidden", "true"), Object.assign(frame.style, {
      left: `${(box.x + bounds.x * kx) * f}px`,
      top: `${(box.y + bounds.y * ky) * f}px`,
      width: `${bounds.width * kx * f}px`,
      height: `${bounds.height * ky * f}px`
    }), this.#view.quads.main.drawings.append(frame), this.#boxes.push(frame);
  }
  clear() {
    for (let box of this.#boxes.splice(0)) box.remove();
    this.#held.length && (this.#held = [], this.#view.ctx.requestRender());
  }
  /** Removes the held strokes from their drawings, each box fitted to what it keeps. */
  remove(selection) {
    let session = this.#view.ctx.session();
    if (!session) return;
    let sheetIndex = this.#view.sheetIndex(), entries = new Map(sheetInks(this.#view).map((entry) => [entry.index, entry]));
    for (let { index, ink, strokes, indexes } of [...selection].sort(
      (a, b) => b.index - a.index
    )) {
      let entry = entries.get(index);
      if (!entry || entry.ink !== ink || ink.strokes !== strokes) continue;
      let kept = ink.strokes.filter((_, at) => !indexes.includes(at)), next = fittedInk(this.#view, entry, kept);
      session.setInk(sheetIndex, index, next.anchor, next.ink);
    }
  }
  /** Ink to Shape, one undo step: each recognised selection becomes a shape outlined in its colour. */
  inkToShape() {
    let selection = this.held(), session = this.#view.ctx.session();
    if (!selection.length || !session) return false;
    let { recognizeInkShape, inkShapeOf, inkPathPoints } = inkTools(), sheetIndex = this.#view.sheetIndex(), boxes = new Map(sheetInks(this.#view).map((entry) => [entry.index, entry.box])), converted = [];
    return session.batch(this.#view.ctx.t("Ink to Shape"), () => {
      for (let item of selection) {
        let box = boxes.get(item.index), strokes = item.indexes.map((index) => item.ink.strokes[index]);
        if (!box || !strokes[0]) continue;
        let kx = box.width / (item.ink.width || 1), ky = box.height / (item.ink.height || 1), recognized = recognizeInkShape(
          strokes.map(
            (stroke) => inkPathPoints(stroke.path).map((point) => ({
              x: box.x + point.x * kx,
              y: box.y + point.y * ky
            }))
          )
        );
        if (!recognized) continue;
        let shape = inkShapeOf(recognized, strokes[0].color, strokes[0].width);
        session.addShape(sheetIndex, anchorOf(this.#view, shape.box), {
          kind: "outline",
          preset: shape.preset,
          name: this.#view.ctx.t("Shape"),
          line: shape.line,
          ...shape.rotation ? { rotation: shape.rotation } : {},
          ...shape.flipH ? { flipH: true } : {},
          ...shape.flipV ? { flipV: true } : {}
        }), converted.push(item);
      }
      this.remove(converted);
    }), this.clear(), converted.length > 0;
  }
};

// src/xlsx/grid/ink-layer.ts
function keepsOwnDelete(event) {
  let path = event.composedPath(), target = path[0];
  return target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement || target instanceof HTMLSelectElement || target instanceof HTMLElement && target.isContentEditable ? true : path.some((node) => node instanceof HTMLElement && node.matches('[role="dialog"]'));
}
var InkLayer = class {
  #view;
  #canvas;
  #selection;
  #tool;
  #ruler = false;
  #last;
  #replay;
  /** Eraser points not yet applied, and the gesture they belong to (one undo step). */
  #erase = {
    points: [],
    frame: void 0,
    gesture: void 0
  };
  #gestures = 0;
  #listeners = new AbortController();
  constructor(view) {
    this.#view = view, this.#selection = new InkSelection(view), defineInkCanvas(view.doc.defaultView?.customElements), this.#canvas = view.doc.createElement("office-ui-ink-canvas"), this.#canvas.classList.add("xg-ink-surface");
    let { signal } = this.#listeners, on = (type, run) => this.#canvas.addEventListener(type, (event) => run(event.detail), {
      signal
    });
    on("office-ink-stroke", (detail) => this.stroke(detail)), on("office-ink-erase", (detail) => this.#erasing(detail)), on(
      "office-ink-lasso",
      (detail) => this.#selection.select(
        detail.points.flatMap((point) => {
          let at = this.#sheetPoint(point);
          return at ? [at] : [];
        })
      )
    ), this.#canvas.addEventListener(
      "wheel",
      (event) => this.#view.scroller.scrollBy(event.deltaX, event.deltaY),
      { signal, passive: true }
    ), view.doc.addEventListener("keydown", (event) => this.#key(event), { capture: true, signal });
  }
  /** The ruler stays on the canvas while the tool changes; `setTool` places the canvas. */
  setRuler(on) {
    this.#ruler = on;
  }
  setTool(tool) {
    this.#tool = tool, tool?.tool !== "lasso" && this.#selection.clear();
    let canvas = this.#canvas, ruler = this.#ruler && !this.#view.ctx.readOnly();
    if (canvas.ruler = ruler, !tool && !ruler || this.#view.ctx.readOnly()) {
      canvas.tool = "", canvas.remove();
      return;
    }
    canvas.parentElement !== this.#view.view && this.#view.view.append(canvas), canvas.label = this.#view.ctx.t("Drawing canvas"), canvas.locale = this.#view.ctx.locale(), canvas.tool = tool?.tool ?? "", tool && (canvas.color = tool.color, canvas.width = tool.width * zoomOf(this.#view), canvas.touch = tool.touch);
  }
  /** A canvas point (view coordinates) on the sheet at 100%, or undefined over the headers. */
  #sheetPoint(point) {
    let g = this.#view.geometry;
    if (g.hit(point.x, point.y).area !== "cell") return;
    let plane = g.planeAt(point.x, point.y), f = zoomOf(this.#view);
    return { x: plane.x / f, y: plane.y / f };
  }
  /** Adds a pen stroke (canvas coordinates), drawn on the canvas or before it had loaded. */
  stroke(detail, pen) {
    let tool = this.#tool;
    if (!this.#view.ctx.session() || !tool || !this.#view.sheet() || this.#view.ctx.readOnly())
      return;
    let end = detail.samples.at(-1)?.time ?? 0, now = Date.now(), samples = detail.samples.flatMap((sample) => {
      let point = this.#sheetPoint(sample);
      return point ? [{ ...point, pressure: sample.pressure, time: now - end + sample.time }] : [];
    }), tools = inkTools(), stroke = tools.inkStrokeFromSamples(samples, {
      kind: detail.tool,
      color: pen?.color ?? tool.color,
      width: pen?.width ?? tool.width
    }), bounds = stroke && tools.inkStrokesBounds([stroke]);
    if (!stroke || !bounds) return;
    let sheetIndex = this.#view.sheetIndex(), last = this.#last, target = last && sheetInks(this.#view).find((entry) => entry.index === last.index);
    if (last && target && last.sheet === sheetIndex && target.ink === last.ink && tools.inkJoins(target.box, bounds, now - last.at) && // A drawing collects strokes up to a size its part is always read back whole at.
    tools.canJoinInk(target.ink.strokes, [stroke])) {
      let { ink, box } = target, kept = tools.transformInkStrokes(
        ink.strokes,
        0,
        0,
        box.width / (ink.width || 1),
        box.height / (ink.height || 1)
      );
      this.#place(
        sheetIndex,
        [...tools.transformInkStrokes(kept, box.x, box.y), stroke],
        target.index
      );
      return;
    }
    this.#place(sheetIndex, [stroke]);
  }
  /** Puts strokes (sheet coordinates at 100%) in a new ink drawing, or in the one at `index`. */
  #place(sheetIndex, strokes, index) {
    let session = this.#view.ctx.session(), bounds = inkTools().inkStrokesBounds(strokes);
    if (!session || !bounds) return;
    let box = {
      x: Math.max(0, bounds.x),
      y: Math.max(0, bounds.y),
      width: bounds.width,
      height: bounds.height
    }, ink = {
      strokes: inkTools().transformInkStrokes(strokes, -box.x, -box.y),
      width: box.width,
      height: box.height
    }, anchor = anchorOf(this.#view, box), placed = index === void 0 ? session.addInk(sheetIndex, anchor, { ...ink, name: this.#newName() }) : (session.setInk(sheetIndex, index, anchor, ink), index), drawing = this.#view.sheet()?.drawings[placed];
    this.#last = drawing?.kind === "ink" ? { sheet: sheetIndex, index: placed, ink: drawing, at: Date.now() } : void 0;
  }
  /** A new drawing's name, as Excel numbers them: Ink 1, Ink 2 (in the editor's language). */
  #newName() {
    let word = this.#view.ctx.t("Ink"), numbers = (this.#view.sheet()?.drawings ?? []).flatMap((drawing) => {
      let match = drawing.kind === "ink" && drawing.name?.startsWith(`${word} `) && /\d+$/u.exec(drawing.name);
      return match ? [Number(match[0])] : [];
    });
    return `${word} ${Math.max(0, ...numbers) + 1}`;
  }
  /** Eraser moves are applied once a frame; the gesture is one undo step. */
  #erasing(detail) {
    let erase = this.#erase;
    if (erase.gesture ??= `ink-erase-${++this.#gestures}`, erase.points.push(detail), !detail.done) {
      erase.frame ??= this.#view.doc.defaultView?.requestAnimationFrame(() => {
        erase.frame = void 0, this.#flushErase();
      });
      return;
    }
    erase.frame !== void 0 && this.#view.doc.defaultView?.cancelAnimationFrame(erase.frame), erase.frame = void 0, this.#flushErase(), erase.gesture = void 0;
  }
  #flushErase() {
    let session = this.#view.ctx.session(), points = this.#erase.points.splice(0), gesture = this.#erase.gesture;
    if (!session || this.#view.ctx.readOnly()) return;
    let sheetIndex = this.#view.sheetIndex();
    for (let detail of points) {
      let point = this.#sheetPoint(detail);
      if (!point) continue;
      let reach = detail.radius / zoomOf(this.#view);
      for (let entry of sheetInks(this.#view).reverse()) {
        let { ink, box } = entry;
        if (!inkTools().inkBoxReaches(box, point, reach)) continue;
        let local = inkTools().inkLocalPoint(box, ink, point), kept = inkTools().eraseInkStrokes(ink.strokes, local.point, reach * local.factor);
        if (kept.length === ink.strokes.length) continue;
        let next = fittedInk(this.#view, entry, kept);
        session.setInk(sheetIndex, entry.index, next.anchor, next.ink, gesture);
      }
    }
  }
  #key(event) {
    if (event.key === "Escape" && this.#replay) {
      this.#stopReplay(), event.preventDefault();
      return;
    }
    event.key !== "Delete" && event.key !== "Backspace" || !this.#selection.size || keepsOwnDelete(event) || (event.preventDefault(), event.stopPropagation(), this.#selection.remove(this.#selection.held()), this.#selection.clear());
  }
  hasSelection() {
    return this.#selection.held().length > 0;
  }
  async inkToShape() {
    return this.#selection.inkToShape();
  }
  replaying() {
    return this.#replay !== void 0;
  }
  replay() {
    if (this.#replay) {
      this.#stopReplay();
      return;
    }
    this.#replay = startInkReplay(this.#view, () => this.#replay && this.#stopReplay()), this.#replay && this.#view.ctx.requestRender();
  }
  #stopReplay() {
    let replay = this.#replay;
    replay && (this.#replay = void 0, replay.dispose(), this.#view.root.classList.remove("xg-ink-replaying"), this.#view.ctx.requestRender());
  }
  destroy() {
    this.#stopReplay(), this.#selection.clear(), this.#erase.frame !== void 0 && this.#view.doc.defaultView?.cancelAnimationFrame(this.#erase.frame), this.#listeners.abort(), this.#canvas.remove();
  }
};

export { InkLayer };
