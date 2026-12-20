import { injectDrawStyles, drawHelpers, startInkReplay } from './chunk-XH4QLZOM.js';
import './chunk-N4ZGDTWZ.js';
import { inkTools } from './chunk-J2753JH6.js';
import { defineInkCanvas } from './chunk-OMQB6QWS.js';
import { editsOwnText } from './chunk-4Y4U2AOD.js';
import { schema } from './chunk-QGWYIPRI.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { NodeSelection } from 'prosemirror-state';
import { newShape } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';

var inkOf = (node) => drawHelpers().inkOf(node);
function paragraphStart(doc, blockId) {
  let found;
  return doc.descendants((node, pos) => found !== void 0 ? false : node.type.name === "paragraph" && String(node.attrs.id) === blockId ? (found = pos + 1, false) : true), found;
}
var snap = (box) => inkTools().snapInkBox(box);
function pagePlacement(box, doc) {
  return {
    wrap: "none",
    relativeFrom: "page",
    relativeFromV: "page",
    offsetXPx: Math.floor(box.x),
    offsetYPx: Math.floor(box.y),
    relativeHeight: drawHelpers().nextFloatHeight(doc)
  };
}
function insertInk(view, strokes, place) {
  let bounds = inkTools().inkStrokesBounds(strokes), at = paragraphStart(view.state.doc, place.blockId);
  if (!bounds || at === void 0 || !view.editable) return;
  let box = snap(bounds), { width, height } = box, ink = {
    strokes: inkTools().transformInkStrokes(strokes, -box.x, -box.y),
    width,
    height
  }, node = schema.nodes.image.create({
    unsupported: "Ink",
    widthPx: width,
    heightPx: height,
    anchored: true,
    // Its name, saved as `wp:docPr/@name` and read by assistive technology, in the editor's language.
    drawingName: place.name ?? "Ink",
    placement: JSON.stringify(pagePlacement(box, view.state.doc)),
    ink: JSON.stringify(ink)
  });
  return view.dispatch(closeHistory(view.state.tr.insert(at, node))), at;
}
function inkPageBox(node) {
  let placement;
  try {
    placement = JSON.parse(String(node.attrs.placement));
  } catch {
    return;
  }
  if (!(placement?.relativeFrom !== "page" || placement.relativeFromV !== "page"))
    return {
      x: placement.offsetXPx ?? 0,
      y: placement.offsetYPx ?? 0,
      width: Number(node.attrs.widthPx),
      height: Number(node.attrs.heightPx)
    };
}
function appendInk(view, pos, strokes) {
  let node = view.state.doc.nodeAt(pos), ink = node && inkOf(node), box = node && inkPageBox(node);
  if (!node || !ink || !box) return false;
  let scaled = inkTools().transformInkStrokes(
    ink.strokes,
    0,
    0,
    box.width / (ink.width || 1),
    box.height / (ink.height || 1)
  ), pageStrokes = [...inkTools().transformInkStrokes(scaled, box.x, box.y), ...strokes], bounds = inkTools().inkStrokesBounds(pageStrokes);
  if (!bounds) return false;
  let next = snap(bounds), { width, height } = next, placement = JSON.parse(String(node.attrs.placement));
  return view.dispatch(
    closeHistory(
      view.state.tr.setNodeMarkup(pos, void 0, {
        ...node.attrs,
        widthPx: width,
        heightPx: height,
        placement: JSON.stringify({
          ...placement,
          offsetXPx: next.x,
          offsetYPx: next.y
        }),
        ink: JSON.stringify({
          ...ink,
          strokes: inkTools().transformInkStrokes(pageStrokes, -next.x, -next.y),
          width,
          height
        })
      })
    )
  ), true;
}
function fitted(node, ink, strokes) {
  let width = Number(node.attrs.widthPx) || 1, height = Number(node.attrs.heightPx) || 1, unchanged = { ...node.attrs, ink: JSON.stringify({ ...ink, strokes: [...strokes] }) }, fit = inkTools().fitInkBox(strokes, ink, { x: 0, y: 0, width, height }, true);
  if (!fit) return unchanged;
  let { box } = fit;
  if (!box.x && !box.y && box.width === width && box.height === height) return unchanged;
  let placement = inkPlacement(node);
  return {
    ...node.attrs,
    widthPx: box.width,
    heightPx: box.height,
    ...node.attrs.anchored && placement ? {
      placement: JSON.stringify({
        ...placement,
        ...placement.align ? {} : { offsetXPx: (placement.offsetXPx ?? 0) + box.x },
        ...placement.alignV ? {} : { offsetYPx: (placement.offsetYPx ?? 0) + box.y }
      })
    } : {},
    ink: JSON.stringify({
      ...ink,
      strokes: fit.strokes,
      width: fit.width,
      height: fit.height
    })
  };
}
function inkPlacement(node) {
  try {
    return JSON.parse(String(node.attrs.placement));
  } catch {
    return;
  }
}
function editInk(tr, edits, fit) {
  for (let { pos, strokes } of [...edits].sort((a, b) => b.pos - a.pos)) {
    let node = tr.doc.nodeAt(pos), ink = node && inkOf(node);
    !node || !ink || (strokes.length ? tr.setNodeMarkup(
      pos,
      void 0,
      fit ? fitted(node, ink, strokes) : { ...node.attrs, ink: JSON.stringify({ ...ink, strokes: [...strokes] }) }
    ) : tr.delete(pos, pos + node.nodeSize));
  }
  return tr;
}
function applyInkEdits(view, edits, options = {}) {
  let tr = editInk(view.state.tr, edits, options.fit ?? true);
  if (tr.docChanged)
    return view.dispatch(options.group ? tr : closeHistory(tr)), tr;
}
function fitInk(view, positions, time) {
  let tr = view.state.tr.setTime(time);
  for (let pos of positions) {
    let node = tr.doc.nodeAt(pos), ink = node && inkOf(node);
    node && ink && tr.setNodeMarkup(pos, void 0, fitted(node, ink, ink.strokes));
  }
  tr.docChanged && view.dispatch(tr);
}
function shapeNode(shape, doc) {
  let spec = {
    ...newShape(shape.preset),
    fill: { kind: "none" },
    line: shape.line,
    ...shape.rotation ? { rotation: shape.rotation } : {},
    ...shape.flipH ? { flipH: true } : {},
    ...shape.flipV ? { flipV: true } : {}
  };
  return schema.nodes.image.create({
    unsupported: "Shape",
    widthPx: Math.max(1, Math.round(shape.box.width)),
    heightPx: Math.max(1, Math.round(shape.box.height)),
    anchored: true,
    placement: JSON.stringify(pagePlacement(shape.box, doc)),
    shape: JSON.stringify(spec)
  });
}
function convertInkToShapes(view, edits, shapes) {
  if (!view.editable || !shapes.length) return false;
  let tr = editInk(view.state.tr, edits, true);
  for (let { shape, blockId } of shapes) {
    let at = paragraphStart(tr.doc, blockId);
    at !== void 0 && tr.insert(at, shapeNode(shape, tr.doc));
  }
  return view.dispatch(closeHistory(tr)), true;
}

// src/docx/draw-targets.ts
var scaleOf = (element) => (element.offsetWidth ? element.getBoundingClientRect().width / element.offsetWidth : 1) || 1;
function inkTargets(view, pages, test, editable) {
  return pages ? [...pages.querySelectorAll(".dve-print-page [data-ink]")].flatMap(
    (element) => {
      let sheet = element.closest(".dve-print-page"), line = element.closest(".dve-print-line[data-block-id]"), blockId = element.dataset.blockId ?? line?.dataset.blockId;
      if (!sheet || !blockId || !test(element.getBoundingClientRect())) return [];
      let pos = element.classList.contains("dve-print-float") ? drawHelpers().locateFloat(view.state.doc, blockId, Number(element.dataset.floatIndex))?.pos : inlineAt(view, blockId, Number(element.dataset.sourceStart)), node = pos === void 0 ? null : view.state.doc.nodeAt(pos), ink = node ? drawHelpers().inkOf(node) : void 0;
      return pos === void 0 || !node || !ink || editable && ink.truncated ? [] : [{ pos, ink, attr: String(node.attrs.ink), element, sheet, blockId, indexes: [] }];
    }
  ) : [];
}
function inlineAt(view, blockId, offset) {
  let start = paragraphStart(view.state.doc, blockId);
  return start === void 0 ? void 0 : start + offset;
}
var stillThere = (view, target) => view.state.doc.nodeAt(target.pos)?.attrs.ink === target.attr;
function localPoint(target, point) {
  let rect = target.element.getBoundingClientRect();
  return inkTools().inkLocalPoint(
    { x: rect.left, y: rect.top, width: rect.width, height: rect.height },
    target.ink,
    point
  );
}
function pageMapping(target) {
  let rect = target.element.getBoundingClientRect(), sheet = target.sheet.getBoundingClientRect(), scale = scaleOf(target.sheet);
  return {
    ox: (rect.left - sheet.left) / scale,
    oy: (rect.top - sheet.top) / scale,
    kx: rect.width / (target.ink.width || 1) / scale,
    ky: rect.height / (target.ink.height || 1) / scale
  };
}
function sheetAt(pages, point) {
  return [...pages?.querySelectorAll(".dve-print-page") ?? []].find((sheet) => {
    let rect = sheet.getBoundingClientRect();
    return point.x >= rect.left && point.x <= rect.right && point.y >= rect.top && point.y <= rect.bottom;
  });
}
function bodyAnchor(view, sheet, top) {
  let chosen, first;
  for (let line of sheet.querySelectorAll(".dve-print-line[data-block-id]")) {
    let id = line.dataset.blockId, at = paragraphStart(view.state.doc, id);
    at === void 0 || view.state.doc.resolve(at).depth !== 1 || (first ??= id, line.getBoundingClientRect().top <= top && (chosen = id));
  }
  return chosen ?? first;
}

// src/docx/draw-eraser.ts
var InkEraser = class {
  #host;
  #points = [];
  #frame;
  /** The drawings this gesture changed, and when it last changed them. */
  #touched = /* @__PURE__ */ new Set();
  #time;
  constructor(host) {
    this.#host = host;
  }
  push(detail) {
    if (this.#points.push(detail), !detail.done) {
      this.#frame ??= requestAnimationFrame(() => {
        this.#frame = void 0, this.#flush();
      });
      return;
    }
    this.cancel(), this.#flush();
    let view = this.#host.view();
    view && this.#time !== void 0 && fitInk(view, this.#touched, this.#time), this.#touched.clear(), this.#time = void 0;
  }
  cancel() {
    this.#frame !== void 0 && cancelAnimationFrame(this.#frame), this.#frame = void 0;
  }
  #flush() {
    let view = this.#host.view(), points = this.#points.splice(0);
    if (!view || !points.length || !this.#host.active()) return;
    let edits = /* @__PURE__ */ new Map();
    for (let detail of points) {
      let point = this.#host.client(detail), reach = detail.radius;
      for (let target of this.#host.targets(
        (rect) => inkTools().inkBoxReaches(rect, point, reach)
      )) {
        let strokes = edits.get(target.pos)?.strokes ?? target.ink.strokes, local = localPoint(target, point), kept = inkTools().eraseInkStrokes(strokes, local.point, reach * local.factor);
        kept.length !== strokes.length && edits.set(target.pos, { pos: target.pos, strokes: kept });
      }
    }
    if (!edits.size) return;
    let tr = applyInkEdits(view, [...edits.values()], {
      group: this.#time !== void 0,
      fit: false
    });
    tr && (this.#time = tr.time, this.#touched = new Set(
      // A drawing the eraser deleted maps to a position fitInk passes over (no ink there).
      [...this.#touched, ...edits.keys()].map((pos) => tr.mapping.map(pos, -1))
    ));
  }
};

// src/docx/draw-lasso.ts
var InkLasso = class {
  #targets = [];
  #boxes = [];
  #doc;
  get size() {
    return this.#targets.length;
  }
  /** Holds the strokes of `candidates` inside `polygon` (client points) and frames them. */
  select(view, candidates, polygon) {
    this.clear(), this.#targets = candidates.flatMap((target) => {
      let indexes = inkTools().lassoInkStrokes(
        target.ink.strokes,
        polygon.map((point) => localPoint(target, point).point)
      );
      return indexes.length ? [{ ...target, indexes }] : [];
    }), this.#doc = this.#targets.length ? view.state.doc : void 0;
    for (let target of this.#targets) this.#frame(target);
  }
  /** The held strokes whose drawings are unchanged; the selection is dropped if the document moved on. */
  targets(view) {
    return this.#doc && view.state.doc !== this.#doc && this.clear(), this.#targets.filter((target) => stillThere(view, target));
  }
  /** Drops a selection the document has moved on from (true when it dropped one). */
  follow(doc) {
    return !this.#doc || doc === this.#doc ? false : (this.clear(), true);
  }
  #frame(target) {
    let bounds = inkTools().inkStrokesBounds(
      target.indexes.map((index) => target.ink.strokes[index])
    );
    if (!bounds) return;
    let { ox, oy, kx, ky } = pageMapping(target), frame = document.createElement("div");
    frame.className = "dve-ink-lasso-box", frame.setAttribute("aria-hidden", "true"), Object.assign(frame.style, {
      left: `${ox + bounds.x * kx}px`,
      top: `${oy + bounds.y * ky}px`,
      width: `${bounds.width * kx}px`,
      height: `${bounds.height * ky}px`
    }), target.sheet.append(frame), this.#boxes.push(frame);
  }
  /** Drops the selection; true when there was one. */
  clear() {
    for (let box of this.#boxes.splice(0)) box.remove();
    return this.#doc = void 0, this.#targets.length ? (this.#targets = [], true) : false;
  }
};

// src/docx/draw-stroke.ts
var InkStrokes = class {
  #host;
  /** The ink the last stroke made, with its page (sheets are rebuilt by every layout). */
  #last;
  constructor(host) {
    this.#host = host;
  }
  forget() {
    this.#last = void 0;
  }
  /** Adds a stroke; false when it cannot go on the page (no paragraph to anchor it). */
  add(detail) {
    let view = this.#host.view(), first = detail.samples[0];
    if (!view || !first) return true;
    let sheet = sheetAt(this.#host.pages(), this.#host.client(first));
    if (!sheet) return true;
    let rect = sheet.getBoundingClientRect(), scale = scaleOf(sheet), end = detail.samples.at(-1)?.time ?? 0, samples = detail.samples.map((sample) => {
      let client = this.#host.client(sample);
      return {
        x: (client.x - rect.left) / scale,
        y: (client.y - rect.top) / scale,
        pressure: sample.pressure,
        time: Date.now() - end + sample.time
      };
    }), stroke = inkTools().inkStrokeFromSamples(samples, { ...this.#host.pen(), kind: detail.tool });
    if (!stroke) return true;
    let now = Date.now(), page = Number(sheet.dataset.pageIndex ?? -1), pos = this.#join(view, stroke, page, now);
    if (pos !== void 0) return this.#remember(view, pos, page, now);
    let blockId = bodyAnchor(view, sheet, this.#host.client(first).y), at = blockId ? insertInk(view, [stroke], { blockId, name: this.#host.name() }) : void 0;
    return at === void 0 ? false : this.#remember(view, at, page, now);
  }
  /** Adds the stroke to the last drawing when it is near it in time and space. */
  #join(view, stroke, page, now) {
    let last = this.#last, node = last && view.state.doc.nodeAt(last.pos), ink = node && node.attrs.ink === last?.ink ? drawHelpers().inkOf(node) : void 0, bounds = inkTools().inkStrokesBounds([stroke]);
    if (!last || !node || !ink || !bounds || last.page !== page) return;
    let placement = JSON.parse(String(node.attrs.placement)), box = {
      x: placement.offsetXPx ?? 0,
      y: placement.offsetYPx ?? 0,
      width: Number(node.attrs.widthPx),
      height: Number(node.attrs.heightPx)
    };
    return inkTools().inkJoins(box, bounds, now - last.at) && inkTools().canJoinInk(ink.strokes, [stroke]) && appendInk(view, last.pos, [stroke]) ? last.pos : void 0;
  }
  #remember(view, pos, page, at) {
    let ink = view.state.doc.nodeAt(pos)?.attrs.ink;
    return this.#last = typeof ink == "string" ? { pos, ink, page, at } : void 0, true;
  }
};

// src/docx/draw-controller.ts
var DocxDrawController = class {
  #host;
  #canvas;
  #strokes;
  #eraser;
  #lasso = new InkLasso();
  #replay;
  #listeners = new AbortController();
  constructor(host) {
    this.#host = host;
    let client = (detail) => this.#client(detail);
    this.#strokes = new InkStrokes({
      view: () => host.view(),
      pages: () => host.pages(),
      pen: () => host.state.pen,
      client,
      name: () => this.#t("Ink")
    }), this.#eraser = new InkEraser({
      view: () => host.view(),
      active: () => host.active(),
      client,
      targets: (test) => this.#targets(test)
    }), defineInkCanvas(), this.#canvas = document.createElement("office-ui-ink-canvas"), this.#canvas.classList.add("dve-ink-surface");
    let { signal } = this.#listeners, on = (type, run) => this.#canvas.addEventListener(type, (event) => run(event.detail), {
      signal
    });
    on("office-ink-stroke", (detail) => this.#stroke(detail)), on("office-ink-erase", (detail) => this.#eraser.push(detail)), on("office-ink-lasso", (detail) => this.#select(detail)), this.#canvas.addEventListener(
      "wheel",
      (event) => this.#host.scroller()?.scrollBy(event.deltaX, event.deltaY),
      { signal, passive: true }
    ), document.addEventListener("keydown", (event) => this.#key(event), { capture: true, signal });
  }
  #t(text) {
    return translate(this.#host.locale(), text);
  }
  /** Places the canvas over the pages and follows the Draw tab's tool and pen. */
  sync() {
    let scroller = this.#host.scroller(), tool = this.#host.active() ? this.#host.state.canvasTool : "", ruler = this.#host.active() && this.#host.state.snapshot.ruler;
    if (tool !== "lasso" ? this.clearLasso() : this.#lasso.follow(this.#host.view()?.state.doc) && this.#host.refresh(), !scroller || !tool && !ruler) {
      this.#canvas.tool = "", this.#canvas.ruler = false, scroller?.classList.remove("dve-inking"), this.#canvas.remove();
      return;
    }
    injectDrawStyles(scroller), scroller.classList.add("dve-inking"), this.#canvas.parentElement !== scroller && scroller.append(this.#canvas), Object.assign(this.#canvas.style, {
      width: `${scroller.scrollWidth}px`,
      height: `${scroller.scrollHeight}px`
    });
    let sheet = this.#host.pages()?.querySelector(".dve-print-page"), pen = this.#host.state.pen;
    this.#canvas.label = this.#t("Drawing canvas"), this.#canvas.tool = tool, this.#canvas.color = pen.color, this.#canvas.width = pen.width * (sheet ? scaleOf(sheet) : 1), this.#canvas.touch = this.#host.state.snapshot.touch, this.#canvas.ruler = ruler, this.#canvas.locale = this.#host.locale();
  }
  /** Lasso selection or the selected ink, for Ink to Shape. */
  hasSelection() {
    return this.#lasso.size > 0 || this.#selectedInk() !== void 0;
  }
  /** Whether any ink is on the laid-out pages, for Ink Replay. */
  hasInk() {
    return !!this.#host.pages()?.querySelector(".dve-print-page [data-ink]");
  }
  get replaying() {
    return this.#replay !== void 0;
  }
  #targets(test, editable = true) {
    let view = this.#host.view(), pages = this.#host.pages();
    return !view || !pages ? [] : inkTargets(view, pages, test, editable);
  }
  #client(detail) {
    let rect = this.#canvas.getBoundingClientRect();
    return { x: rect.left + detail.x, y: rect.top + detail.y };
  }
  #stroke(detail) {
    !this.#host.active() || this.#strokes.add(detail) || this.#host.reportError(new Error(this.#t("Ink can only be drawn on a page with text.")));
  }
  #select(detail) {
    let view = this.#host.view();
    if (!view) return;
    let polygon = detail.points.map((point) => this.#client(point)), xs = polygon.map((point) => point.x), ys = polygon.map((point) => point.y), [left, right, top, bottom] = [
      Math.min(...xs),
      Math.max(...xs),
      Math.min(...ys),
      Math.max(...ys)
    ], candidates = this.#targets(
      (rect) => rect.left <= right && rect.right >= left && rect.top <= bottom && rect.bottom >= top
    );
    this.#lasso.select(view, candidates, polygon), this.#host.refresh();
  }
  clearLasso() {
    this.#lasso.clear() && this.#host.refresh();
  }
  #key(event) {
    if (event.key === "Escape" && this.#replay) {
      this.stopReplay(), event.preventDefault();
      return;
    }
    if (event.key !== "Delete" && event.key !== "Backspace") return;
    let view = this.#host.view();
    if (!view || !this.#lasso.size || this.#keepsOwnDelete(view, event)) return;
    let targets = this.#lasso.targets(view);
    this.clearLasso(), targets.length && (event.preventDefault(), event.stopPropagation(), applyInkEdits(
      view,
      targets.map((target) => ({
        pos: target.pos,
        strokes: target.ink.strokes.filter((_, index) => !target.indexes.includes(index))
      }))
    ));
  }
  /** A box, list or dialog (anything but the body) takes Delete itself. */
  #keepsOwnDelete(view, event) {
    let path = event.composedPath(), target = path[0];
    return editsOwnText(event) && !(target instanceof Node && view.dom.contains(target)) ? true : path.some((node) => node instanceof HTMLElement && node.matches('[role="dialog"]'));
  }
  /** The selected ink drawing (a node selection), as a target holding all its strokes. */
  #selectedInk() {
    let view = this.#host.view(), selection = view?.state.selection;
    if (!view || !(selection instanceof NodeSelection)) return;
    let ink = drawHelpers().inkOf(selection.node);
    if (!ink || ink.truncated) return;
    let target = this.#targets(() => true).find((item) => item.pos === selection.from);
    return target && { ...target, indexes: ink.strokes.map((_, index) => index) };
  }
  /** Ink to Shape: each recognised selection becomes a shape outlined in the ink's colour. */
  inkToShape() {
    let view = this.#host.view();
    if (!view) return;
    let held = this.#lasso.targets(view), targets = held.length ? held : [this.#selectedInk()].filter((target) => target !== void 0);
    if (!targets.length) return;
    let { recognizeInkShape, inkShapeOf, inkPathPoints } = inkTools(), edits = [], shapes = [];
    for (let target of targets) {
      let { ox, oy, kx, ky } = pageMapping(target), strokes = target.indexes.map((index) => target.ink.strokes[index]), recognized = recognizeInkShape(
        strokes.map(
          (stroke) => inkPathPoints(stroke.path).map((point) => ({
            x: ox + point.x * kx,
            y: oy + point.y * ky
          }))
        )
      );
      !recognized || !strokes[0] || (shapes.push({
        shape: inkShapeOf(recognized, strokes[0].color, strokes[0].width),
        blockId: target.blockId
      }), edits.push({
        pos: target.pos,
        strokes: target.ink.strokes.filter((_, index) => !target.indexes.includes(index))
      }));
    }
    let converted = convertInkToShapes(view, edits, shapes);
    this.clearLasso(), converted || this.#host.reportError(
      new Error(this.#t("Ink to Shape did not recognize a shape in the selected ink."))
    );
  }
  /** Ink Replay: redraws the ink on the pages in the order it was drawn; again stops it. */
  replay() {
    if (this.#replay) {
      this.stopReplay();
      return;
    }
    let scroller = this.#host.scroller();
    scroller && (this.#replay = startInkReplay(
      scroller,
      this.#targets(() => true, false),
      () => this.#replay && this.stopReplay(),
      () => this.#canvas.isConnected
    ), this.#replay && this.#host.refresh());
  }
  stopReplay() {
    let current = this.#replay;
    current && (this.#replay = void 0, current.replay.dispose(), current.dispose(), this.#host.refresh());
  }
  reset() {
    this.#strokes.forget(), this.#eraser.cancel(), this.clearLasso(), this.stopReplay();
  }
  destroy() {
    this.reset(), this.#listeners.abort(), this.#canvas.remove(), this.#host.scroller()?.classList.remove("dve-inking");
  }
};

export { DocxDrawController };
