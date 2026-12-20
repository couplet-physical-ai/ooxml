'use strict';

var chunk6LAV7QXT_cjs = require('./chunk-6LAV7QXT.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-NTXHQHCS.cjs');
var chunkT4QQARNZ_cjs = require('./chunk-T4QQARNZ.cjs');
require('./chunk-APU4MA52.cjs');
var ink = require('ooxml-core/pptx/editor/ink');
var drawingml = require('ooxml-core/drawingml');

// src/pptx/web-components/draw-surface.ts
var SVG_NS = "http://www.w3.org/2000/svg";
function drawOverlay(stage) {
  const svg = stage.ownerDocument.createElementNS(SVG_NS, "svg");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("viewBox", `0 0 ${stage.offsetWidth} ${stage.offsetHeight}`);
  Object.assign(svg.style, {
    position: "absolute",
    inset: "0",
    width: "100%",
    height: "100%",
    pointerEvents: "none",
    overflow: "hidden",
    zIndex: "20"
  });
  stage.append(svg);
  return svg;
}
function inkOverlayPath(svg, points) {
  const path = svg.ownerDocument.createElementNS(SVG_NS, "path");
  setInkOverlayPoints(path, points);
  path.setAttribute("fill", "none");
  path.setAttribute("stroke-linejoin", "round");
  path.setAttribute("stroke-linecap", "round");
  svg.append(path);
  return path;
}
function setInkOverlayPoints(path, points) {
  path.setAttribute(
    "d",
    points.map(({ x, y }, index) => `${index ? "L" : "M"}${x} ${y}`).join(" ")
  );
}
function paintLassoSelection(svg, selected) {
  svg.replaceChildren();
  for (const stroke of selected) {
    const path = inkOverlayPath(svg, stroke.points);
    path.setAttribute("stroke", "var(--office-color-focus-ring, #0078d4)");
    path.setAttribute("stroke-width", String(Math.min(64, stroke.style.width + 5)));
    path.setAttribute("stroke-opacity", "0.55");
  }
}
function createLassoGesturePath(svg, points) {
  const path = inkOverlayPath(svg, points);
  path.setAttribute("stroke", "var(--office-color-focus-ring, #0078d4)");
  path.setAttribute("stroke-width", "2");
  path.setAttribute("stroke-dasharray", "5 4");
  return path;
}
function captureStagePoint(stage) {
  const rect = stage.getBoundingClientRect();
  const scaleX = stage.offsetWidth / rect.width;
  const scaleY = stage.offsetHeight / rect.height;
  return (event) => ({
    x: (event.clientX - rect.left) * scaleX,
    y: (event.clientY - rect.top) * scaleY
  });
}

// src/pptx/web-components/draw-canvas-tools.ts
function createCanvasInkTools(root, handlers) {
  const win = root.ownerDocument.defaultView;
  const listeners = new AbortController();
  const capture = { capture: true, signal: listeners.signal };
  let stage;
  let slide;
  let strokes;
  let hasInk = false;
  let selection = [];
  let lasso;
  let armed = false;
  let pencil = false;
  let gesture;
  let frame;
  const all = () => strokes ??= slide ? ink.collectSlideInk(slide.elements) : [];
  const clearGesture = () => {
    if (frame !== void 0) win?.cancelAnimationFrame(frame);
    frame = void 0;
    gesture?.path.remove();
    gesture = void 0;
  };
  const showLasso = (target) => {
    if (!lasso?.isConnected) {
      lasso = drawOverlay(target);
      lasso.dataset.pptxDrawLasso = "";
    }
    return lasso;
  };
  const paintSelection = () => {
    if (!stage || !selection.length) {
      lasso?.remove();
      lasso = void 0;
      return;
    }
    paintLassoSelection(showLasso(stage), selection);
  };
  const cancel = () => {
    armed = false;
    clearGesture();
    selection = [];
    paintSelection();
  };
  const onDown = (event) => {
    if (!armed || !stage || gesture || event.button !== 0 || !(event.target instanceof Node) || !stage.contains(event.target) || event.target instanceof Element && event.target.closest("[data-pptx-draw-ruler]")) {
      return;
    }
    event.preventDefault();
    event.stopImmediatePropagation();
    selection = [];
    const project = captureStagePoint(stage);
    const points = [project(event)];
    paintSelection();
    gesture = {
      id: event.pointerId,
      project,
      points,
      path: createLassoGesturePath(showLasso(stage), points)
    };
  };
  const onMove = (event) => {
    if (!stage || gesture?.id !== event.pointerId) {
      return;
    }
    event.preventDefault();
    event.stopImmediatePropagation();
    const point = gesture.project(event);
    const last = gesture.points.at(-1);
    if (last && Math.hypot(last.x - point.x, last.y - point.y) >= 2) {
      if (gesture.points.length === 255) {
        gesture.points = gesture.points.filter((_, index) => index % 2 === 0);
      }
      gesture.points.push(point);
      frame ??= win?.requestAnimationFrame(() => {
        frame = void 0;
        if (gesture) setInkOverlayPoints(gesture.path, gesture.points);
      });
    }
  };
  const onUp = (event) => {
    if (!stage || gesture?.id !== event.pointerId) {
      return;
    }
    event.preventDefault();
    event.stopImmediatePropagation();
    selection = ink.lassoSlideInk(all(), [...gesture.points, gesture.project(event)]);
    clearGesture();
    paintSelection();
    handlers.onSelection();
  };
  root.addEventListener("pointerdown", onDown, capture);
  win?.addEventListener("pointermove", onMove, capture);
  win?.addEventListener("pointerup", onUp, capture);
  win?.addEventListener(
    "pointercancel",
    (event) => {
      if (gesture?.id === event.pointerId) {
        clearGesture();
        paintSelection();
      }
    },
    capture
  );
  root.addEventListener(
    "keydown",
    (event) => {
      if (chunk6LAV7QXT_cjs.isInsideModal(event)) return;
      if (event.key === "Escape" && (armed || selection.length)) {
        event.preventDefault();
        event.stopImmediatePropagation();
        cancel();
        handlers.onSelection();
      } else if (event.key === "Delete" && selection.length && (!(event.target instanceof Element) || !event.target.closest("input,select,textarea,[contenteditable=true],dialog"))) {
        event.preventDefault();
        event.stopImmediatePropagation();
        handlers.onDelete();
      }
    },
    capture
  );
  return {
    get stage() {
      return stage;
    },
    get selection() {
      return selection;
    },
    get armed() {
      return armed;
    },
    get hasInk() {
      return hasInk;
    },
    all,
    sync(next) {
      const nextStage = next ? root.querySelector(chunk6LAV7QXT_cjs.DRAW_STAGE) ?? void 0 : void 0;
      const changed = nextStage !== stage || next?.elements !== slide?.elements;
      if (changed) {
        const sameSlide = next?.id === slide?.id;
        strokes = void 0;
        hasInk = next?.elements.some(
          (element) => element.type === "ink" && element.inkPaths.length > 0 || element.type === "contentPart" && Boolean(element.inkStrokes?.length)
        ) ?? false;
        selection = [];
        clearGesture();
        armed &&= sameSlide;
        if (stage !== nextStage) {
          lasso?.remove();
          lasso = void 0;
          if (stage) chunk6LAV7QXT_cjs.setDrawPencil(stage, false);
          stage = nextStage;
          if (stage) chunk6LAV7QXT_cjs.setDrawPencil(stage, pencil);
        }
        paintSelection();
      }
      slide = next;
      return changed;
    },
    arm(value) {
      cancel();
      armed = value;
    },
    pencil(active) {
      pencil = active;
      if (stage) chunk6LAV7QXT_cjs.setDrawPencil(stage, active);
    },
    dispose() {
      listeners.abort();
      cancel();
      if (stage) chunk6LAV7QXT_cjs.setDrawPencil(stage, false);
    }
  };
}
var TYPES = drawingml.INK_PEN_KINDS;
var MAX_PRESETS = drawingml.MAX_INK_PENS;
function normalizeDrawPens(value) {
  return drawingml.normalizeInkPens(value, 16).filter((pen) => pen.width >= 1);
}
function createDrawPens(options) {
  const { doc, state, host, t, request, activate } = options;
  const group = doc.createElement("pptx-ui-ribbon-group");
  group.dataset.ribbonGroup = "draw.pens";
  const row = doc.createElement("div");
  row.className = "advanced-row";
  const add = doc.createElement("button");
  add.type = "button";
  add.dataset.ribbonControl = "draw.pens.add";
  const remove = doc.createElement("button");
  remove.type = "button";
  remove.dataset.ribbonControl = "draw.pens.remove";
  const type = doc.createElement("pptx-ui-select");
  type.dataset.ribbonControl = "draw.pens.type";
  const saved = doc.createElement("pptx-ui-select");
  saved.dataset.ribbonControl = "draw.pens.presets";
  saved.setAttribute("commit-on-reselect", "");
  for (const control of [add, remove, type, saved]) {
    control.dataset.pptxCompact = "";
  }
  row.append(type, add, saved, remove);
  group.append(row);
  let presets = [];
  let selectedPreset = "";
  let initialized = false;
  let store;
  let previousLocale = "";
  const label = (kind) => t(`pptx.draw.${kind}`);
  function refresh(selected = selectedPreset) {
    const none = doc.createElement("option");
    none.value = "";
    none.textContent = t("pptx.draw.presets");
    saved.replaceChildren(
      none,
      ...presets.map((preset, index) => {
        const item = doc.createElement("option");
        item.value = String(index);
        item.textContent = `${label(preset.kind)} ${preset.color} (${preset.width} px)`;
        return item;
      })
    );
    selectedPreset = selected && Number(selected) < presets.length ? selected : "";
    saved.value = selectedPreset;
    remove.disabled = !state().editable || !selectedPreset;
  }
  function persist() {
    try {
      if (store) {
        store.write(presets);
      } else {
        chunk6LAV7QXT_cjs.writeStoredViewerPrefs({ inkPens: presets });
      }
    } catch {
    }
  }
  function apply(preset) {
    type.value = preset.kind;
    request({ kind: "preset", value: preset });
    activate(preset.kind);
  }
  add.addEventListener("click", () => {
    const { color, width, editable } = state();
    const kind = TYPES.find((item) => item === type.value);
    if (!kind || !editable || !/^#[\da-f]{6}$/iu.test(color) || width < 1 || width > 16) {
      return;
    }
    const preset = { kind, color, width };
    const existing = presets.findIndex(
      (pen) => pen.kind === kind && pen.color === color && pen.width === width
    );
    if (existing < 0 && presets.length < MAX_PRESETS) {
      presets = [...presets, preset];
      persist();
    }
    refresh(String(existing < 0 ? presets.length - 1 : existing));
    apply(preset);
    add.disabled = presets.length >= MAX_PRESETS;
  });
  remove.addEventListener("click", () => {
    if (!remove.disabled) {
      presets = presets.filter((_, index) => index !== Number(selectedPreset));
      persist();
      refresh("");
      add.disabled = false;
      saved.focus();
    }
  });
  saved.addEventListener("change", () => {
    selectedPreset = saved.value;
    const preset = selectedPreset === "" ? void 0 : presets[Number(selectedPreset)];
    if (preset && state().editable) {
      apply(preset);
    }
    remove.disabled = !preset || !state().editable;
  });
  return {
    group,
    sync() {
      const nextStore = host()?.penPreferences;
      const locale = TYPES.map(label).join("|") + t("pptx.draw.presets");
      if (!initialized || store !== nextStore || previousLocale !== locale) {
        if (!initialized || store !== nextStore) {
          store = nextStore;
          try {
            presets = normalizeDrawPens(store ? store.read() : chunk6LAV7QXT_cjs.readStoredViewerPrefs().inkPens);
          } catch {
            presets = [];
          }
        }
        initialized = true;
        previousLocale = locale;
        type.replaceChildren(
          ...TYPES.map((kind) => {
            const option = doc.createElement("option");
            option.value = kind;
            option.textContent = label(kind);
            return option;
          })
        );
        refresh();
      }
      group.setAttribute("label", t("pptx.draw.presets"));
      add.textContent = t("pptx.draw.addPen");
      remove.textContent = t("pptx.draw.removePen");
      type.setAttribute("aria-label", t("pptx.draw.penType"));
      saved.setAttribute("aria-label", t("pptx.draw.presets"));
      type.disabled = saved.disabled = !state().editable;
      add.disabled = !state().editable || presets.length >= MAX_PRESETS;
      add.title = presets.length >= MAX_PRESETS ? t("pptx.draw.penLimit") : "";
      remove.disabled = !state().editable || !selectedPreset;
    }
  };
}

// src/ink/ink-replay.ts
var SVG_NS2 = "http://www.w3.org/2000/svg";
function overlayPath(svg, points) {
  const path = svg.ownerDocument.createElementNS(SVG_NS2, "path");
  path.setAttribute("fill", "none");
  path.setAttribute("stroke-linecap", "round");
  path.setAttribute("stroke-linejoin", "round");
  path.setAttribute(
    "d",
    points.map((point, index) => `${index ? "L" : "M"}${point.x} ${point.y}`).join(" ")
  );
  svg.append(path);
  return path;
}
function createInkReplay(svg, strokes, onUpdate, { inkReplayProgress: inkReplayProgress2, slideInkReplayTimeline: slideInkReplayTimeline2 }) {
  const win = svg.ownerDocument.defaultView;
  if (!win || !strokes.length) return void 0;
  const steps = slideInkReplayTimeline2(strokes.map(({ style }) => style));
  const paths = strokes.map((stroke) => {
    const path = overlayPath(svg, stroke.points);
    path.setAttribute(
      "stroke",
      /^#[\da-f]{3,8}$/iu.test(stroke.style.color) ? stroke.style.color : "#000000"
    );
    path.setAttribute("stroke-width", String(Math.min(64, Math.max(0.1, stroke.style.width))));
    path.setAttribute("stroke-opacity", String(stroke.style.opacity));
    path.setAttribute("pathLength", "1");
    path.setAttribute("stroke-dasharray", "1");
    path.setAttribute("visibility", "hidden");
    return { path, sample: inkReplayProgress2(stroke.points, stroke.style.pointTimestamps) };
  });
  const duration = steps.reduce(
    (end, step) => Math.max(end, step.startOffsetMs + step.durationMs),
    0
  );
  let time = 0;
  let frame;
  let previous = 0;
  let playing = false;
  let active = 0;
  const draw = (index, amount) => {
    const step = steps[index];
    const stroke = step && paths[step.strokeIndex];
    if (!stroke) return;
    const length = stroke.sample?.(amount) ?? amount;
    stroke.path.setAttribute("visibility", length > 0 ? "visible" : "hidden");
    stroke.path.setAttribute("stroke-dashoffset", String(1 - length));
  };
  const paint = () => {
    let previousStep = steps[active - 1];
    while (previousStep && time < previousStep.startOffsetMs + previousStep.durationMs) {
      draw(active, 0);
      active--;
      previousStep = steps[active - 1];
    }
    let step = steps[active];
    while (step && time >= step.startOffsetMs + step.durationMs) {
      draw(active, 1);
      active++;
      step = steps[active];
    }
    if (step) draw(active, Math.max(0, (time - step.startOffsetMs) / step.durationMs));
    onUpdate(time, duration, playing);
  };
  const advance = (now) => {
    time = Math.min(duration, time + now - previous);
    previous = now;
    playing = time < duration;
    frame = playing ? win.requestAnimationFrame(advance) : void 0;
    paint();
  };
  const pause = () => {
    if (frame !== void 0) {
      win.cancelAnimationFrame(frame);
      frame = void 0;
    }
    playing = false;
  };
  paint();
  return {
    toggle() {
      if (playing) pause();
      else {
        if (time === duration) time = 0;
        playing = true;
        previous = win.performance.now();
        frame = win.requestAnimationFrame(advance);
      }
      paint();
    },
    seek(value) {
      if (Number.isFinite(value)) {
        time = Math.max(0, Math.min(duration, value));
        paint();
      }
    },
    dispose() {
      pause();
      svg.remove();
    }
  };
}

// src/pptx/web-components/draw-replay.ts
function completeReplayStrokes(collected) {
  const counts = /* @__PURE__ */ new Map();
  for (const { owner } of collected) counts.set(owner, (counts.get(owner) ?? 0) + 1);
  return collected.filter(({ owner }) => {
    const count = owner.type === "ink" ? owner.inkPaths.length : owner.type === "contentPart" ? owner.inkStrokes?.length : void 0;
    return count === counts.get(owner);
  });
}
function createDrawReplay(stage, collected, onUpdate) {
  const win = stage.ownerDocument.defaultView;
  const strokes = completeReplayStrokes(collected);
  if (!win || !strokes.length) {
    return void 0;
  }
  const svg = drawOverlay(stage);
  svg.dataset.pptxDrawReplay = "";
  const ids = new Set(strokes.map(({ owner }) => owner.id));
  const hidden = [...stage.querySelectorAll("[data-element-id]")].flatMap((node) => {
    if (!ids.has(node.dataset.elementId ?? "")) {
      return [];
    }
    const visibility = node.style.visibility;
    node.style.visibility = "hidden";
    return [{ node, visibility }];
  });
  const replay = createInkReplay(svg, strokes, onUpdate, {
    inkReplayProgress: ink.inkReplayProgress,
    slideInkReplayTimeline: ink.slideInkReplayTimeline
  });
  const restore = () => {
    for (const { node, visibility } of hidden) {
      node.style.visibility = visibility;
    }
  };
  if (!replay) {
    svg.remove();
    restore();
    return void 0;
  }
  return {
    toggle: () => replay.toggle(),
    seek: (value) => replay.seek(value),
    dispose() {
      replay.dispose();
      restore();
    }
  };
}

// src/pptx/web-components/draw-ribbon-controls.ts
function createDrawRibbonControls(doc, t) {
  const groups = [];
  const commands = [];
  const labelGroups = [];
  const group = (id, key) => {
    const element = doc.createElement("pptx-ui-ribbon-group");
    element.dataset.ribbonGroup = `draw.${id}`;
    const row = doc.createElement("div");
    row.className = "advanced-row";
    element.append(row);
    groups.push(element);
    labelGroups.push({ group: element, key });
    return row;
  };
  const button = (parent, id, key, reason, action) => {
    const control = doc.createElement("button");
    control.type = "button";
    control.dataset.ribbonControl = `draw.${id}`;
    control.dataset.pptxCompact = "";
    control.addEventListener("click", () => {
      if (!reason()) action();
    });
    commands.push({ control, key, reason });
    parent.append(control);
    return control;
  };
  function sync(customText) {
    for (const { group: element, key } of labelGroups) element.setAttribute("label", t(key));
    for (const { control, key, reason } of commands) {
      const why = reason();
      if (control !== customText) control.textContent = t(key);
      control.setAttribute("aria-disabled", String(Boolean(why)));
      control.title = t(why || key);
      control.setAttribute("aria-description", why ? t(why) : "");
    }
  }
  return { groups, group, button, sync };
}
var rulers = /* @__PURE__ */ new WeakMap();
function drawRulerFor(root) {
  let ruler = rulers.get(root);
  if (!ruler) {
    ruler = createDrawRuler(root);
    rulers.set(root, ruler);
  }
  return ruler;
}
function createDrawRuler(root) {
  let visible = false;
  let angle = 0;
  let center;
  let labels = { name: "", instructions: "" };
  let surface;
  let listeners;
  let observer;
  const changes = /* @__PURE__ */ new Set();
  const emit = () => changes.forEach((listener) => listener());
  function change(position, degrees) {
    const stage = surface?.stage;
    if (!stage) return;
    center = {
      x: Math.max(0, Math.min(stage.offsetWidth, position.x)),
      y: Math.max(0, Math.min(stage.offsetHeight, position.y))
    };
    angle = degrees > 180 ? degrees - 360 : degrees < -180 ? degrees + 360 : degrees;
    surface?.paint();
    emit();
  }
  function syncCanvas() {
    const port = chunk6LAV7QXT_cjs.drawCanvasPort(root);
    if (!port) {
      stopWatching();
      visible = false;
      rulers.delete(root);
    }
    const stage = visible && port?.getSlide() ? root.querySelector(chunk6LAV7QXT_cjs.DRAW_STAGE) : null;
    if (stage === surface?.stage && surface.svg.isConnected) return;
    surface?.dispose();
    surface = stage ? mountRuler(stage, {
      center: () => center ?? { x: stage.offsetWidth / 2, y: stage.offsetHeight / 2 },
      angle: () => angle,
      labels: () => labels,
      change
    }) : void 0;
  }
  function stopWatching() {
    listeners?.abort();
    listeners = void 0;
    observer?.disconnect();
    observer = void 0;
  }
  return {
    get visible() {
      return visible;
    },
    get angle() {
      return angle;
    },
    setLabels(name, instructions) {
      labels = { name, instructions };
      surface?.label();
    },
    set(nextVisible, degrees) {
      visible = nextVisible;
      angle = degrees;
      if (visible && !listeners) {
        listeners = new AbortController();
        root.addEventListener(chunk6LAV7QXT_cjs.DRAW_CANVAS_CHANGE, syncCanvas, { signal: listeners.signal });
        observer = new MutationObserver(syncCanvas);
        observer.observe(root, { childList: true, subtree: true });
      } else if (!visible) {
        stopWatching();
      }
      syncCanvas();
      surface?.paint();
      emit();
    },
    subscribe(listener) {
      changes.add(listener);
      return () => {
        changes.delete(listener);
      };
    }
  };
}
function mountRuler(stage, state) {
  const svg = drawOverlay(stage);
  svg.dataset.pptxDrawRuler = "";
  svg.removeAttribute("aria-hidden");
  svg.setAttribute("role", "group");
  svg.setAttribute("tabindex", "0");
  svg.style.outlineColor = "var(--office-ring, Highlight)";
  svg.style.outlineOffset = "-2px";
  const body = inkOverlayPath(svg, []);
  body.setAttribute("aria-hidden", "true");
  body.setAttribute("stroke", "var(--office-surface, Canvas)");
  body.setAttribute("stroke-width", "24");
  body.style.pointerEvents = "stroke";
  body.style.cursor = "grab";
  body.style.touchAction = "none";
  const edge = inkOverlayPath(svg, []);
  edge.setAttribute("aria-hidden", "true");
  edge.setAttribute("stroke", "var(--office-foreground, CanvasText)");
  edge.setAttribute("stroke-width", "2");
  const ticks = inkOverlayPath(svg, []);
  ticks.setAttribute("aria-hidden", "true");
  ticks.setAttribute("stroke", "var(--office-foreground, CanvasText)");
  ticks.setAttribute("stroke-width", "7");
  ticks.setAttribute("stroke-dasharray", "1 9");
  const label = () => {
    const { name, instructions } = state.labels();
    svg.setAttribute("aria-label", name);
    svg.setAttribute("aria-description", instructions);
  };
  const paint = () => {
    const { x, y } = state.center();
    const length = Math.min(stage.offsetWidth, stage.offsetHeight) * 0.43;
    const radians = state.angle() * Math.PI / 180;
    const dx = Math.cos(radians);
    const dy = Math.sin(radians);
    const a = { x: x - length * dx, y: y - length * dy };
    const b = { x: x + length * dx, y: y + length * dy };
    svg.setAttribute("viewBox", `0 0 ${stage.offsetWidth} ${stage.offsetHeight}`);
    for (const path of [edge, ticks, body]) setInkOverlayPoints(path, [a, b]);
    body.setAttribute("transform", `translate(${-dy * 14} ${dx * 14})`);
    ticks.setAttribute("transform", `translate(${-dy * 6} ${dx * 6})`);
    chunk6LAV7QXT_cjs.setDrawRulerProjection(stage, (point) => {
      const projection = ink.projectInkPoint(point, a, b);
      return projection.offset >= 0 && projection.offset <= 1 && Math.hypot(point.x - projection.point.x, point.y - projection.point.y) <= 16 ? projection.point : point;
    });
  };
  label();
  paint();
  const resize = typeof ResizeObserver !== "undefined" ? new ResizeObserver(paint) : void 0;
  resize?.observe(stage);
  let drag;
  body.addEventListener("pointerdown", (event) => {
    if (event.button !== 0 || drag) return;
    event.preventDefault();
    event.stopPropagation();
    svg.focus();
    const project = captureStagePoint(stage);
    const start = project(event);
    const center = state.center();
    drag = {
      id: event.pointerId,
      project,
      offset: { x: center.x - start.x, y: center.y - start.y }
    };
    body.setPointerCapture(event.pointerId);
    body.style.cursor = "grabbing";
  });
  body.addEventListener("pointermove", (event) => {
    if (drag?.id !== event.pointerId) return;
    const { x, y } = drag.project(event);
    state.change({ x: x + drag.offset.x, y: y + drag.offset.y }, state.angle());
  });
  body.addEventListener("lostpointercapture", () => {
    drag = void 0;
    body.style.cursor = "grab";
  });
  body.addEventListener(
    "wheel",
    (event) => {
      const notch = Math.sign(event.deltaY || event.deltaX);
      if (!notch) return;
      event.preventDefault();
      event.stopPropagation();
      state.change(state.center(), state.angle() + notch * (event.shiftKey ? 15 : 1));
    },
    { passive: false }
  );
  svg.addEventListener("keydown", (event) => {
    const delta = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[event.key];
    if (!delta || event.altKey || event.ctrlKey || event.metaKey) return;
    const [dx = 0, dy = 0] = delta;
    event.preventDefault();
    event.stopPropagation();
    const center = state.center();
    if (event.shiftKey) state.change(center, state.angle() + dx + dy);
    else state.change({ x: center.x + 10 * dx, y: center.y + 10 * dy }, state.angle());
  });
  return {
    stage,
    svg,
    paint,
    label,
    dispose() {
      resize?.disconnect();
      chunk6LAV7QXT_cjs.setDrawRulerProjection(stage);
      svg.remove();
    }
  };
}

// src/pptx/web-components/ribbon-draw-advanced.ts
function mountRibbonDrawAdvanced(host, state, request) {
  const root = host.closest(chunk6LAV7QXT_cjs.DRAW_CANVAS_SCOPE);
  const doc = host.ownerDocument;
  const t = (key) => {
    const value = state().translate?.(key);
    return value && value !== key ? value : chunkT4QQARNZ_cjs.translationsEn[key] ?? key;
  };
  const canvas = root ? createCanvasInkTools(root, {
    onSelection: () => {
      stopMath();
      announce("");
      sync();
    },
    onDelete: () => {
      const slide = port()?.getSlide();
      if (slide) commit(slide);
    }
  }) : void 0;
  const rulerModel = root && drawRulerFor(root);
  const port = () => root ? chunk6LAV7QXT_cjs.drawCanvasPort(root) : void 0;
  const settings = () => root ? chunk6LAV7QXT_cjs.drawHostOptions(root) : void 0;
  const recognizer = () => settings()?.recognizeMath ?? chunk6LAV7QXT_cjs.inkMathRecognizer();
  const listeners = new AbortController();
  const viewport = root?.querySelector("[data-pptx-viewport]");
  const observer = viewport ? new MutationObserver(() => {
    if (!canvas?.stage?.isConnected && port()?.getSlide()) sync();
  }) : void 0;
  let replay;
  let mathRequest;
  let pending = false;
  const controls = createDrawRibbonControls(doc, t);
  const { groups, group, button } = controls;
  const unavailable = () => !state().editable ? "pptx.draw.readOnly" : port()?.missingCommit ? "pptx.draw.missingCommit" : !canvas?.stage ? "pptx.draw.noSlide" : "";
  const selectionReason = () => unavailable() || (!canvas?.selection.length ? "pptx.draw.noSelection" : "");
  const select = group("selection", "pptx.ribbon.tool.select");
  const lasso = button(
    select,
    "selection.lasso",
    "pptx.draw.lasso",
    unavailable,
    () => toggleLasso(!canvas?.armed)
  );
  const pens = createDrawPens({
    doc,
    state,
    host: settings,
    request,
    t,
    activate: (kind) => {
      if (kind === "actionPen") toggleLasso(true);
      canvas?.pencil(kind === "pencil");
    }
  });
  groups.push(pens.group);
  const convert = group("convert", "pptx.draw.convert");
  button(convert, "convert.inkToShape", "pptx.draw.inkToShape", selectionReason, () => {
    const slide = port()?.getSlide();
    if (!slide || !canvas) return;
    const replacement = ink.convertSlideInk(canvas.selection, newId());
    if (replacement) {
      commit(slide, replacement);
    } else {
      announce("pptx.draw.unrecognizedShape");
    }
  });
  const mathReason = () => unavailable() || (!recognizer() ? "pptx.draw.mathUnavailable" : "") || selectionReason() || (pending ? "pptx.draw.recognizing" : "");
  button(convert, "convert.inkToMath", "pptx.draw.inkToMath", mathReason, () => {
    void inkToMath();
  });
  const guides = group("guides", "pptx.draw.guides");
  const ruler = button(guides, "guides.ruler", "pptx.draw.ruler", unavailable, () => {
    rulerModel?.set(!rulerModel.visible, Number(angle.value));
  });
  const angle = doc.createElement("input");
  angle.type = "range";
  angle.min = "-180";
  angle.max = "180";
  angle.step = "1";
  angle.value = "0";
  angle.dataset.ribbonControl = "draw.guides.angle";
  angle.dataset.pptxCompact = "";
  angle.addEventListener("input", () => {
    rulerModel?.set(true, Number(angle.value));
  });
  guides.append(angle);
  const playback = group("replay", "pptx.draw.replay");
  const canReplay = () => unavailable() || (!canvas?.hasInk ? "pptx.draw.noInk" : "");
  const launch = button(playback, "replay.start", "pptx.draw.replay", canReplay, () => {
    const stage = canvas?.stage;
    if (!stage || !canvas) return;
    stopReplay();
    canvas.arm(false);
    request({ kind: "tool", value: "select" });
    replay = createDrawReplay(stage, canvas.all(), (time, duration, playing) => {
      seek.max = String(duration);
      seek.value = String(time);
      play.textContent = t(playing ? "pptx.animations.pause" : "pptx.animations.play");
    });
    if (!replay) {
      announce("pptx.draw.replayUnavailable");
      return;
    }
    replay.toggle();
    sync();
    play.focus();
  });
  const play = button(
    playback,
    "replay.play",
    "pptx.animations.play",
    () => "",
    () => replay?.toggle()
  );
  const seek = doc.createElement("input");
  seek.type = "range";
  seek.min = "0";
  seek.step = "1";
  seek.dataset.ribbonControl = "draw.replay.seek";
  seek.dataset.pptxCompact = "";
  seek.addEventListener("input", () => replay?.seek(Number(seek.value)));
  playback.append(seek);
  const close = button(
    playback,
    "replay.close",
    "pptx.draw.closeReplay",
    () => "",
    () => {
      stopReplay();
      sync();
      launch.focus();
    }
  );
  const status = doc.createElement("span");
  status.className = "advanced-status";
  status.setAttribute("role", "status");
  playback.append(status);
  function announce(key) {
    status.textContent = key ? t(key) : "";
  }
  function stopReplay() {
    replay?.dispose();
    replay = void 0;
  }
  function stopMath() {
    mathRequest?.abort();
    mathRequest = void 0;
    pending = false;
  }
  function toggleLasso(armed) {
    stopReplay();
    request({ kind: "tool", value: "select" });
    canvas?.arm(armed);
    sync();
  }
  function newId() {
    return `ink-conversion-${doc.defaultView?.crypto.randomUUID() ?? Date.now()}`;
  }
  function commit(slide, replacement) {
    const target = port();
    if (!canvas?.selection.length || !state().editable || target?.getSlide()?.elements !== slide.elements)
      return;
    const elements = ink.replaceSlideInk(slide.elements, canvas.selection, replacement);
    canvas.arm(false);
    target?.replaceElements(slide, elements, replacement?.id ?? null);
    sync();
  }
  async function inkToMath() {
    const slide = port()?.getSlide();
    const provider = recognizer();
    const strokes = canvas?.selection;
    const start = strokes?.[0]?.points[0];
    if (!root || !slide || !provider || !strokes || !start) return;
    stopMath();
    const abort = new AbortController();
    mathRequest = abort;
    pending = true;
    announce("pptx.draw.recognizing");
    sync();
    try {
      const { recognizeDrawEquation } = await import('./draw-math-LVEYSJBC.cjs');
      const isCurrent = () => !abort.signal.aborted && recognizer() === provider && port()?.getSlide()?.elements === slide.elements;
      const opened = await recognizeDrawEquation({
        root,
        t,
        provider,
        signal: abort.signal,
        isCurrent,
        strokes: strokes.map(({ points }) => points),
        insert: (omml) => {
          if (isCurrent() && canvas?.selection === strokes) {
            const equation = chunk6LAV7QXT_cjs.newEquationElement(start.x, start.y, {
              omml,
              label: t("pptx.equation.placeholderText")
            });
            commit(slide, { ...equation, id: newId() });
          }
        }
      });
      if (isCurrent()) announce(opened ? "" : "pptx.draw.unrecognizedMath");
    } catch {
      if (!abort.signal.aborted) announce("pptx.draw.unrecognizedMath");
    } finally {
      if (mathRequest === abort) {
        pending = false;
        sync();
      }
    }
  }
  function sync() {
    if (canvas?.sync(state().editable ? port()?.getSlide() : void 0)) {
      stopReplay();
      stopMath();
      announce("");
    }
    pens.sync();
    controls.sync(replay ? play : void 0);
    lasso.setAttribute("aria-pressed", String(Boolean(canvas?.armed)));
    ruler.setAttribute("aria-pressed", String(Boolean(rulerModel?.visible)));
    angle.hidden = !rulerModel?.visible || !canvas?.stage;
    angle.value = String(rulerModel?.angle ?? 0);
    rulerModel?.setLabels(t("pptx.draw.ruler"), t("pptx.draw.rulerKeys"));
    angle.setAttribute("aria-label", t("pptx.draw.rulerAngle"));
    angle.setAttribute("aria-valuetext", `${angle.value}\xB0`);
    seek.setAttribute("aria-label", t("pptx.draw.seek"));
    play.hidden = close.hidden = seek.hidden = !replay;
    launch.hidden = Boolean(replay);
  }
  host.append(...groups);
  const unsubscribeRuler = rulerModel?.subscribe(sync);
  const unsubscribeMath = chunk6LAV7QXT_cjs.onInkMathRecognizerChange(sync);
  root?.addEventListener(chunk6LAV7QXT_cjs.DRAW_CANVAS_CHANGE, sync, { signal: listeners.signal });
  if (viewport) observer?.observe(viewport, { childList: true, subtree: true });
  sync();
  return {
    sync,
    toolChanged() {
      canvas?.arm(false);
      canvas?.pencil(false);
      stopReplay();
      stopMath();
      announce("");
    },
    dispose() {
      observer?.disconnect();
      unsubscribeRuler?.();
      unsubscribeMath();
      listeners.abort();
      canvas?.dispose();
      stopReplay();
      stopMath();
      for (const element of groups) element.remove();
    }
  };
}

exports.mountRibbonDrawAdvanced = mountRibbonDrawAdvanced;
