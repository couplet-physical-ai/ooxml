'use strict';

var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
var chunkNTXHQHCS_cjs = require('./chunk-NTXHQHCS.cjs');
var ui = require('ooxml-core/pptx/ui');
var pptx = require('ooxml-core/pptx');

// src/pptx/render/css-escape.ts
var CSS_STRING_UNSAFE = /["\\<>&'\u0000-\u001f\u007f]/gu;
function escapeCssAttributeValue(value) {
  return value.replace(CSS_STRING_UNSAFE, (char) => `\\${char.charCodeAt(0).toString(16)} `);
}
function elementIdSelector(id) {
  return `[data-element-id="${escapeCssAttributeValue(id)}"]`;
}

// src/pptx/render/canvas-element-node.ts
function findCanvasElementNode(root, elementId, options2 = {}) {
  const selector = elementIdSelector(elementId);
  const onCanvas = root.querySelector(`[data-pptx-viewport] ${selector}`);
  if (onCanvas || options2.canvasOnly) {
    return onCanvas;
  }
  return root.querySelector(selector);
}
var DEFAULT_X = 100;
var DEFAULT_Y = 100;
var TEXT_WIDTH = 200;
var TEXT_HEIGHT = 60;
var SHAPE_WIDTH = 200;
var SHAPE_HEIGHT = 120;
var TABLE_WIDTH = 600;
var TABLE_HEIGHT = 250;
var TABLE_DEFAULT_Y = 150;
var SMART_ART_WIDTH = 600;
var SMART_ART_HEIGHT = 300;
var SMART_ART_DEFAULT_Y = 120;
var EQUATION_WIDTH = 400;
var EQUATION_HEIGHT = 80;
var EQUATION_DEFAULT_Y = 200;
var FIELD_WIDTH = 200;
var FIELD_HEIGHT = 40;
var FIELD_DEFAULT_Y = 200;
function newFieldGuid() {
  const cryptoApi = globalThis.crypto;
  if (cryptoApi && typeof cryptoApi.randomUUID === "function") {
    return `{${cryptoApi.randomUUID().toUpperCase()}}`;
  }
  return `{${Date.now().toString(36).toUpperCase()}-${Math.random().toString(36).slice(2, 10).toUpperCase()}}`;
}
function resolveInsertedFieldText(fieldType, slideNumber, value) {
  if (value) {
    return value;
  }
  return ui.substituteFieldText(fieldType, fieldType, {
    slideNumber,
    headerText: "Header",
    footerText: "Footer"
  });
}
function newFieldElement(fieldType, displayText, x = DEFAULT_X, y = FIELD_DEFAULT_Y) {
  return {
    type: "shape",
    id: "",
    name: "Field",
    x,
    y,
    width: FIELD_WIDTH,
    height: FIELD_HEIGHT,
    text: displayText,
    textStyle: { fontSize: 14 },
    textSegments: [
      {
        text: displayText,
        style: { fontSize: 14 },
        fieldType,
        fieldGuid: newFieldGuid()
      }
    ]
  };
}
function newTextElement(x = DEFAULT_X, y = DEFAULT_Y) {
  return {
    type: "text",
    id: "",
    name: "Text Box",
    x,
    y,
    width: TEXT_WIDTH,
    height: TEXT_HEIGHT,
    text: "Text",
    textStyle: {
      color: "#000000",
      fontSize: 18
    }
  };
}
function drawnTextBoxBounds(canvas, start, end, tap) {
  const axis = (a, b, limit, fallback) => {
    const from = Math.max(0, Math.min(a, limit));
    const to = Math.max(0, Math.min(b, limit));
    const size = Math.min(limit, tap ? fallback : Math.max(1, Math.abs(to - from)));
    return { position: Math.min(tap ? from : Math.min(from, to), limit - size), size };
  };
  const x = axis(start.x, end.x, canvas.width, TEXT_WIDTH);
  const y = axis(start.y, end.y, canvas.height, TEXT_HEIGHT);
  return { x: x.position, y: y.position, width: x.size, height: y.size };
}
function insertTextBoxForEditing(element, insert, enterInlineEdit, bounds) {
  const box = bounds ? { ...element, ...bounds } : element;
  const id = insert(enterInlineEdit ? { ...box, text: "", textSegments: [] } : box);
  if (id) enterInlineEdit?.(id);
}
function newShapeElement(shapeType, x = DEFAULT_X, y = DEFAULT_Y) {
  return {
    type: "shape",
    id: "",
    name: shapeType.charAt(0).toUpperCase() + shapeType.slice(1),
    x,
    y,
    width: SHAPE_WIDTH,
    height: SHAPE_HEIGHT,
    shapeType,
    shapeStyle: {
      fillColor: "#4f86ff",
      strokeColor: "#1e3a8a",
      strokeWidth: 1
    }
  };
}
function newTableElement(rows = 3, cols = 3, x = DEFAULT_X, y = TABLE_DEFAULT_Y) {
  const colWidth = 1 / cols;
  const columnWidths = Array.from({ length: cols }).fill(colWidth);
  const tableRows = Array.from({ length: rows }, (_, rowIdx) => {
    const isHeader = rowIdx === 0;
    const cells = Array.from({ length: cols }, (__, colIdx) => ({
      text: isHeader ? `Header ${colIdx + 1}` : "",
      style: {
        borderTopWidth: 1,
        borderBottomWidth: 1,
        borderLeftWidth: 1,
        borderRightWidth: 1,
        borderTopColor: "#cccccc",
        borderBottomColor: "#cccccc",
        borderLeftColor: "#cccccc",
        borderRightColor: "#cccccc",
        ...isHeader ? {
          bold: true,
          backgroundColor: "#2563eb",
          color: "#ffffff"
        } : {}
      }
    }));
    return { cells, height: isHeader ? 40 : 36 };
  });
  return {
    type: "table",
    id: "",
    name: "Table",
    x,
    y,
    width: TABLE_WIDTH,
    height: TABLE_HEIGHT,
    tableData: {
      rows: tableRows,
      columnWidths,
      firstRowHeader: true,
      bandedRows: true,
      // PowerPoint's default for a freshly inserted table; the save path no
      // longer injects it, so creation is where it has to land.
      tableStyleId: pptx.DEFAULT_POWERPOINT_TABLE_STYLE_ID
    }
  };
}
function newSmartArtElement(x = DEFAULT_X, y = SMART_ART_DEFAULT_Y) {
  const timestamp = Date.now();
  const nodes = [
    { id: `node-${timestamp}-0`, text: "Item 1" },
    { id: `node-${timestamp}-1`, text: "Item 2" },
    { id: `node-${timestamp}-2`, text: "Item 3" }
  ];
  return {
    type: "smartArt",
    id: "",
    name: "SmartArt",
    x,
    y,
    width: SMART_ART_WIDTH,
    height: SMART_ART_HEIGHT,
    smartArtData: {
      layout: "basicBlockList",
      colorScheme: "colorful1",
      style: "flat",
      nodes
    }
  };
}
function newEquationElement(x = DEFAULT_X, y = EQUATION_DEFAULT_Y, equation) {
  const omml = equation?.omml ?? {
    "m:oMath": {
      "m:r": { "m:t": "E = m" },
      "m:sSup": {
        "m:e": { "m:r": { "m:t": "c" } },
        "m:sup": { "m:r": { "m:t": "2" } }
      }
    }
  };
  const label = equation?.label ?? "E = mc\xB2";
  return {
    type: "shape",
    id: "",
    name: "Equation",
    x,
    y,
    width: EQUATION_WIDTH,
    height: EQUATION_HEIGHT,
    text: label,
    textStyle: { fontSize: 18, fontFamily: "Cambria Math" },
    textSegments: [
      {
        text: label,
        style: { fontSize: 18, fontFamily: "Cambria Math" },
        equationXml: omml
      }
    ]
  };
}

// src/pptx/render/ink-drawing.ts
var rulers = /* @__PURE__ */ new WeakMap();
var pencils = /* @__PURE__ */ new WeakSet();
var MAX_DRAW_POINTS = 4096;
function setDrawPencil(stage, active) {
  if (active) pencils.add(stage);
  else pencils.delete(stage);
}
function drawInkOpacity(tool, point) {
  return tool === "highlighter" ? 0.4 : point?.pencil ? 0.72 : 1;
}
function setDrawRulerProjection(stage, project) {
  if (project) {
    rulers.set(stage, project);
  } else {
    rulers.delete(stage);
  }
}
function pointFromPointerEvent(x, y, event) {
  const point = {
    x,
    y,
    pressure: event.pressure,
    tiltX: event.tiltX,
    tiltY: event.tiltY
  };
  if (typeof event.timeStamp === "number" && Number.isFinite(event.timeStamp)) {
    point.timestamp = Math.round(performance.timeOrigin + event.timeStamp);
  }
  const stage = event.target && event.target instanceof Element ? event.target.closest('[aria-roledescription="slide"]') : null;
  if (stage && pencils.has(stage)) point.pencil = true;
  return stage && rulers.get(stage)?.(point) || point;
}
var DEFAULT_POINTER_PRESSURE = 0.5;
function hasTiltData(tiltXs, tiltYs) {
  return tiltXs.some((x) => x !== 0) || tiltYs.some((y) => y !== 0);
}
function pointsToSvgPathD(points) {
  if (points.length === 0) {
    return "";
  }
  const [first, ...rest] = points;
  const parts = [`M ${first.x} ${first.y}`];
  for (const pt of rest) {
    parts.push(`L ${pt.x} ${pt.y}`);
  }
  return parts.join(" ");
}
function strokeToInkElement(opts) {
  const { color, width, tool } = opts;
  const points = opts.points.length > MAX_DRAW_POINTS ? opts.points.slice(0, MAX_DRAW_POINTS) : opts.points;
  if (points.length < 2) {
    return null;
  }
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const pt of points) {
    if (pt.x < minX) {
      minX = pt.x;
    }
    if (pt.y < minY) {
      minY = pt.y;
    }
    if (pt.x > maxX) {
      maxX = pt.x;
    }
    if (pt.y > maxY) {
      maxY = pt.y;
    }
  }
  const pad = width;
  minX -= pad;
  minY -= pad;
  maxX += pad;
  maxY += pad;
  const bboxWidth = Math.max(maxX - minX, 1);
  const bboxHeight = Math.max(maxY - minY, 1);
  const relPoints = points.map((pt) => ({
    x: pt.x - minX,
    y: pt.y - minY
  }));
  const pathD = pointsToSvgPathD(relPoints);
  const isHighlighter = tool === "highlighter";
  const inkTool = isHighlighter ? "highlighter" : "pen";
  const pressures = points.map((pt) => pt.pressure ?? DEFAULT_POINTER_PRESSURE);
  const hasPressure = chunkNTXHQHCS_cjs.hasPressureVariation(pressures);
  const tiltXs = points.map((pt) => pt.tiltX ?? 0);
  const tiltYs = points.map((pt) => pt.tiltY ?? 0);
  const hasTilt = hasTiltData(tiltXs, tiltYs);
  const timestamps = points.map((pt) => pt.timestamp ?? NaN);
  const ink = {
    id: `ink-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    type: "ink",
    x: minX,
    y: minY,
    width: bboxWidth,
    height: bboxHeight,
    inkPaths: [pathD],
    inkColors: [color],
    inkWidths: [width],
    inkOpacities: [drawInkOpacity(tool, points[0])],
    inkTool,
    ...hasPressure ? { inkPointPressures: [pressures] } : {},
    ...hasTilt ? { inkPointTiltX: [tiltXs], inkPointTiltY: [tiltYs] } : {},
    ...timestamps.every(Number.isFinite) ? { inkPointTimestamps: [timestamps] } : {}
  };
  return ink;
}

// src/pptx/render/editor-key-target.ts
var FORM_FIELD_TAGS = /^(?:INPUT|TEXTAREA|SELECT)$/u;
function asElement(target) {
  const element = target;
  if (!element || typeof element.tagName !== "string") {
    return null;
  }
  return element;
}
function deepTarget(target) {
  let current = target;
  for (let depth = 0; depth < 8; depth++) {
    const inner = current?.shadowRoot?.activeElement;
    if (!inner || typeof inner.tagName !== "string") {
      break;
    }
    current = inner;
  }
  return current;
}
function isEditorTextInputTarget(target) {
  const element = asElement(deepTarget(target));
  if (!element) {
    return false;
  }
  return FORM_FIELD_TAGS.test(element.tagName) || element.isContentEditable === true;
}
var CONTROL_KEYS = /^(?:Arrow(?:Up|Down|Left|Right)|Page(?:Up|Down)|Home|End| |Enter|Delete|Backspace)$/u;
var CONTROL_ROLES = /* @__PURE__ */ new Set([
  "menu",
  "menubar",
  "menuitem",
  "menuitemcheckbox",
  "menuitemradio",
  "listbox",
  "option",
  "tablist",
  "tab",
  "toolbar",
  "combobox",
  "slider",
  "spinbutton",
  "radiogroup",
  "radio",
  "grid",
  "tree",
  "treeitem"
]);
var NAVIGATION_ONLY_ROLES = /* @__PURE__ */ new Set(["toolbar", "tablist", "tab", "menubar"]);
var DELETE_KEYS = /^(?:Delete|Backspace)$/u;
function hasControlRole(node, key) {
  const element = node;
  const role = typeof element?.getAttribute === "function" ? element.getAttribute("role") : null;
  if (role === null || !CONTROL_ROLES.has(role)) {
    return false;
  }
  return !(DELETE_KEYS.test(key) && NAVIGATION_ONLY_ROLES.has(role));
}
function isKeyOwnedByControl(event) {
  if (event.ctrlKey || event.metaKey || event.altKey) {
    return false;
  }
  const navigation = CONTROL_KEYS.test(event.key);
  if (event.defaultPrevented === true) {
    return navigation || event.key === "Escape";
  }
  if (!navigation) {
    return false;
  }
  const path = event.composedPath?.() ?? [];
  if (path.length > 0) {
    return path.some((node2) => hasControlRole(node2, event.key));
  }
  let node = event.target;
  for (let depth = 0; node && depth < 64; depth++) {
    if (hasControlRole(node, event.key)) {
      return true;
    }
    node = node.parentElement;
  }
  return false;
}

// src/region-focus.ts
var isClosed = (element) => Boolean(element.hidden) || element.inert || element.getAttribute("aria-hidden") === "true";
var ownerDocument = (scope) => scope.nodeType === 9 ? scope : scope.ownerDocument ?? document;
function regionEntryStop(region, entry) {
  const stops = chunkRC3VAESC_cjs.modalFocusableElements(region);
  const named = entry ? stops.find((stop2) => stop2.matches(entry)) : void 0;
  const current = stops.find(
    (stop2) => stop2.getAttribute("aria-selected") === "true" || (stop2.getAttribute("aria-current") ?? "false") !== "false"
  );
  const stop = named ?? current ?? stops[0];
  if (stop) return stop;
  region.tabIndex = -1;
  return region;
}
function moveRegionFocus(scope, regions, direction) {
  const found = regions.flatMap((region) => {
    const element = scope.querySelector(region.selector);
    return element ? [{ region, element }] : [];
  });
  const open = found.filter(({ element }) => !isClosed(element));
  const shown = open.filter(({ element }) => element.getClientRects().length > 0);
  const list = shown.length > 0 ? shown : open;
  if (list.length === 0) return false;
  const doc = ownerDocument(scope);
  const at = list.findIndex(({ element }) => chunkRC3VAESC_cjs.containsComposed(element, chunkRC3VAESC_cjs.modalActiveElement(doc)));
  const from = at >= 0 ? at : direction > 0 ? -1 : list.length;
  for (let step = 1; step <= list.length; step += 1) {
    const next = list[(from + direction * step + list.length * 2) % list.length];
    if (next.region.focus?.(next.element)) return true;
    regionEntryStop(next.element, next.region.entry).focus({ preventScroll: true });
    if (chunkRC3VAESC_cjs.containsComposed(next.element, chunkRC3VAESC_cjs.modalActiveElement(doc))) return true;
  }
  return false;
}
function regionKeyDirection(event) {
  if (event.key !== "F6" || event.ctrlKey || event.metaKey || event.altKey || event.isComposing)
    return void 0;
  return event.shiftKey ? -1 : 1;
}

// src/pptx/render/slide-keyboard-focus.ts
var VIEWPORT_SELECTOR = "[data-pptx-viewport]";
var VIEWER_SELECTOR = "[data-pptx-editor-chrome]";
var STAGE_SELECTOR = '[aria-roledescription="slide"]';
var OBJECT_SELECTOR = "[data-element-id]";
var OBJECTS_ATTRIBUTE = "data-pptx-slide-objects";
var STATUS_ATTRIBUTE = "data-pptx-slide-status";
var PANES = [
  { selector: '[data-pptx-chrome="ribbon"]' },
  {
    selector: VIEWPORT_SELECTOR,
    focus: (slide) => {
      slide.focus({ preventScroll: true });
      enterSlideObjects(slide);
      return true;
    }
  },
  { selector: '[data-pptx-chrome="inspector"]' },
  { selector: '[data-pptx-chrome="notes"]' },
  { selector: 'pptx-ui-status-bar, [data-pptx-chrome="status-bar"]' },
  { selector: '[data-pptx-chrome="slides"]' }
];
var VISUALLY_HIDDEN = "position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap";
function viewportOf(target) {
  const element = target;
  return typeof element?.closest === "function" ? element.closest(VIEWPORT_SELECTOR) : null;
}
function editorKeyEventTarget(event) {
  return event.composedPath?.()[0] ?? event.target ?? null;
}
function slideKeyFocus(target) {
  const viewport = viewportOf(target);
  if (viewport?.hasAttribute(OBJECTS_ATTRIBUTE)) {
    return "objects";
  }
  return viewport && viewport === target ? "pane" : "outside";
}
function enterSlideObjects(target) {
  const viewport = viewportOf(target);
  if (viewport?.querySelector(OBJECT_SELECTOR)) {
    viewport.setAttribute(OBJECTS_ATTRIBUTE, "");
  }
}
function leaveSlideObjects(target) {
  viewportOf(target)?.removeAttribute(OBJECTS_ATTRIBUTE);
}
function focusSlidePane(from) {
  const element = from;
  if (typeof element?.closest !== "function") {
    return false;
  }
  const scope = element.closest(VIEWER_SELECTOR) ?? element.ownerDocument;
  const viewport = scope?.querySelector(VIEWPORT_SELECTOR);
  viewport?.focus({ preventScroll: true });
  return Boolean(viewport);
}
function editSlideObjectText(root, elementId) {
  const node = elementId ? findCanvasElementNode(root, elementId, { canvasOnly: true }) : null;
  if (!node) {
    return;
  }
  const box = node.getBoundingClientRect();
  node.dispatchEvent(
    new MouseEvent("dblclick", {
      bubbles: true,
      cancelable: true,
      composed: true,
      detail: 2,
      clientX: box.left + box.width / 2,
      clientY: box.top + box.height / 2
    })
  );
}
function announceSlideObject(root, elementId) {
  const node = findCanvasElementNode(root, elementId, { canvasOnly: true });
  const label = node?.getAttribute("aria-label");
  const viewer = node?.closest(VIEWER_SELECTOR);
  if (!label || !viewer) {
    return;
  }
  let status = viewer.querySelector(`[${STATUS_ATTRIBUTE}]`);
  if (!status) {
    status = viewer.ownerDocument.createElement("div");
    status.setAttribute(STATUS_ATTRIBUTE, "");
    status.setAttribute("role", "status");
    status.style.cssText = VISUALLY_HIDDEN;
    viewer.append(status);
  }
  status.textContent = label;
}
function moveEditorPaneFocus(viewport, direction) {
  const scope = viewport.closest(VIEWER_SELECTOR) ?? viewport.ownerDocument;
  return moveRegionFocus(scope, PANES, direction);
}
function isInsideModal(event) {
  const modal = (event.composedPath?.() ?? []).find(
    (node) => node instanceof Element && (node.localName === "dialog" || node.getAttribute("aria-modal") === "true")
  );
  return Boolean(modal && !modal.querySelector(VIEWPORT_SELECTOR));
}
function attachSlideKeyboardFocus(host, isActive) {
  const doc = host.ownerDocument;
  let viewport = null;
  const label = () => {
    const name = viewport?.querySelector(STAGE_SELECTOR)?.getAttribute("aria-label");
    viewport?.setAttribute("aria-label", name || "Slide");
  };
  const adopt = () => {
    if (viewport?.isConnected && host.contains(viewport)) {
      return;
    }
    viewport = host.matches(VIEWPORT_SELECTOR) ? host : host.querySelector(VIEWPORT_SELECTOR);
    if (viewport) {
      viewport.tabIndex = 0;
      viewport.setAttribute("role", "group");
      viewport.setAttribute("aria-keyshortcuts", "Enter Escape F6 Shift+F6");
      label();
    }
  };
  adopt();
  const observer = new MutationObserver(adopt);
  observer.observe(host, { childList: true, subtree: true });
  const ownsKeyboard = (slide) => {
    const active = chunkRC3VAESC_cjs.modalActiveElement(doc);
    if (active && active !== doc.body) {
      return chunkRC3VAESC_cjs.containsComposed(slide.closest(VIEWER_SELECTOR) ?? slide, active);
    }
    return doc.querySelector(VIEWPORT_SELECTOR) === slide;
  };
  const onKeyDown = (event) => {
    const direction = regionKeyDirection(event);
    if (!direction || event.defaultPrevented || !viewport || !isActive() || isInsideModal(event) || !ownsKeyboard(viewport)) {
      return;
    }
    if (moveEditorPaneFocus(viewport, direction)) {
      event.preventDefault();
    }
  };
  const onPointerDown = (event) => {
    if (!viewport || viewportOf(event.target) !== viewport || !isActive()) {
      return;
    }
    enterSlideObjects(viewport);
    const active = chunkRC3VAESC_cjs.modalActiveElement(doc);
    if (!isEditorTextInputTarget(active) && !isEditorTextInputTarget(event.target)) {
      viewport.focus({ preventScroll: true, focusVisible: false });
    }
  };
  const onFocusIn = (event) => {
    if (viewport && viewportOf(event.target) === viewport) {
      label();
    }
  };
  const onFocusOut = (event) => {
    const next = event.relatedTarget;
    if (viewport && next && !chunkRC3VAESC_cjs.containsComposed(viewport, next)) {
      leaveSlideObjects(viewport);
    }
  };
  doc.addEventListener("keydown", onKeyDown);
  host.addEventListener("pointerdown", onPointerDown, true);
  host.addEventListener("focusin", onFocusIn);
  host.addEventListener("focusout", onFocusOut);
  return () => {
    observer.disconnect();
    doc.removeEventListener("keydown", onKeyDown);
    host.removeEventListener("pointerdown", onPointerDown, true);
    host.removeEventListener("focusin", onFocusIn);
    host.removeEventListener("focusout", onFocusOut);
    viewport?.closest(VIEWER_SELECTOR)?.querySelector(`[${STATUS_ATTRIBUTE}]`)?.remove();
  };
}

// src/pptx/render/viewer-prefs-storage.ts
var VIEWER_PREFS_STORAGE_KEY = "pptx-viewer-prefs";
function hasLocalStorage() {
  return typeof localStorage !== "undefined";
}
function readStoredViewerPrefs() {
  try {
    if (!hasLocalStorage()) {
      return {};
    }
    const raw = localStorage.getItem(VIEWER_PREFS_STORAGE_KEY);
    if (!raw) {
      return {};
    }
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    return {};
  }
}
function writeStoredViewerPrefs(patch) {
  try {
    if (!hasLocalStorage()) {
      return;
    }
    const next = { ...readStoredViewerPrefs(), ...patch };
    localStorage.setItem(VIEWER_PREFS_STORAGE_KEY, JSON.stringify(next));
  } catch {
  }
}
function clearStoredViewerPrefs() {
  try {
    if (!hasLocalStorage()) {
      return;
    }
    localStorage.removeItem(VIEWER_PREFS_STORAGE_KEY);
  } catch {
  }
}

// src/pptx/render/draw-canvas.ts
var DRAW_CANVAS_SCOPE = "[data-pptx-theme-root]";
var DRAW_CANVAS_CHANGE = "pptx-draw-canvas-change";
var DRAW_STAGE = '[data-pptx-viewport] [aria-roledescription="slide"]';
function canEditDraw({ mode, canEdit, editingTemplate }) {
  return canEdit && mode === "edit" && !editingTemplate;
}
function createDrawCanvasPort(read, getCommit) {
  return {
    get missingCommit() {
      return !getCommit?.();
    },
    getSlide() {
      const state = read();
      return canEditDraw(state) && getCommit?.() ? state.slides[state.index] : void 0;
    },
    replaceElements(slide, elements, selectedId) {
      const state = read();
      const commit = getCommit?.();
      if (!commit || !canEditDraw(state)) return;
      const { slides, index } = state;
      const current = slides[index];
      if (current?.id !== slide.id || current.elements !== slide.elements) return;
      const next = [...slides];
      next[index] = { ...current, elements };
      commit(next, selectedId);
    }
  };
}
var canvases = /* @__PURE__ */ new WeakMap();
var options = /* @__PURE__ */ new WeakMap();
function notifyDrawCanvas(root) {
  (root.closest(DRAW_CANVAS_SCOPE) ?? root).dispatchEvent(
    new Event(DRAW_CANVAS_CHANGE)
  );
}
function attachDrawCanvas(root, port) {
  root = root.closest(DRAW_CANVAS_SCOPE) ?? root;
  canvases.set(root, port);
  notifyDrawCanvas(root);
  return () => {
    if (canvases.get(root) === port) {
      canvases.delete(root);
      notifyDrawCanvas(root);
    }
  };
}
function configurePptxDraw(root, settings) {
  root = root.closest(DRAW_CANVAS_SCOPE) ?? root;
  options.set(root, settings);
  notifyDrawCanvas(root);
  return () => {
    if (options.get(root) === settings) {
      options.delete(root);
      notifyDrawCanvas(root);
    }
  };
}
function drawCanvasPort(root) {
  return canvases.get(root);
}
function drawHostOptions(root) {
  return options.get(root);
}

// src/ink/math-recognizer.ts
var KEY = /* @__PURE__ */ Symbol.for("ooxml-ui.ink-math-recognizer");
var slot = globalThis[KEY] ??= {
  current: void 0,
  listeners: /* @__PURE__ */ new Set()
};
function setInkMathRecognizer(recognizer) {
  slot.current = recognizer;
  for (const listener of slot.listeners) listener();
  return () => {
    if (slot.current === recognizer && recognizer) setInkMathRecognizer(void 0);
  };
}
function inkMathRecognizer() {
  return slot.current;
}
function onInkMathRecognizerChange(listener) {
  slot.listeners.add(listener);
  return () => {
    slot.listeners.delete(listener);
  };
}

Object.defineProperty(exports, "resolveDisplaySlideNumber", {
  enumerable: true,
  get: function () { return ui.resolveDisplaySlideNumber; }
});
Object.defineProperty(exports, "resolveFieldDateText", {
  enumerable: true,
  get: function () { return ui.resolveFieldDateText; }
});
Object.defineProperty(exports, "substituteFieldText", {
  enumerable: true,
  get: function () { return ui.substituteFieldText; }
});
exports.DEFAULT_POINTER_PRESSURE = DEFAULT_POINTER_PRESSURE;
exports.DRAW_CANVAS_CHANGE = DRAW_CANVAS_CHANGE;
exports.DRAW_CANVAS_SCOPE = DRAW_CANVAS_SCOPE;
exports.DRAW_STAGE = DRAW_STAGE;
exports.MAX_DRAW_POINTS = MAX_DRAW_POINTS;
exports.VIEWER_PREFS_STORAGE_KEY = VIEWER_PREFS_STORAGE_KEY;
exports.announceSlideObject = announceSlideObject;
exports.attachDrawCanvas = attachDrawCanvas;
exports.attachSlideKeyboardFocus = attachSlideKeyboardFocus;
exports.clearStoredViewerPrefs = clearStoredViewerPrefs;
exports.configurePptxDraw = configurePptxDraw;
exports.createDrawCanvasPort = createDrawCanvasPort;
exports.drawCanvasPort = drawCanvasPort;
exports.drawHostOptions = drawHostOptions;
exports.drawInkOpacity = drawInkOpacity;
exports.drawnTextBoxBounds = drawnTextBoxBounds;
exports.editSlideObjectText = editSlideObjectText;
exports.editorKeyEventTarget = editorKeyEventTarget;
exports.elementIdSelector = elementIdSelector;
exports.enterSlideObjects = enterSlideObjects;
exports.escapeCssAttributeValue = escapeCssAttributeValue;
exports.findCanvasElementNode = findCanvasElementNode;
exports.focusSlidePane = focusSlidePane;
exports.hasTiltData = hasTiltData;
exports.inkMathRecognizer = inkMathRecognizer;
exports.insertTextBoxForEditing = insertTextBoxForEditing;
exports.isEditorTextInputTarget = isEditorTextInputTarget;
exports.isInsideModal = isInsideModal;
exports.isKeyOwnedByControl = isKeyOwnedByControl;
exports.leaveSlideObjects = leaveSlideObjects;
exports.newEquationElement = newEquationElement;
exports.newFieldElement = newFieldElement;
exports.newShapeElement = newShapeElement;
exports.newSmartArtElement = newSmartArtElement;
exports.newTableElement = newTableElement;
exports.newTextElement = newTextElement;
exports.notifyDrawCanvas = notifyDrawCanvas;
exports.onInkMathRecognizerChange = onInkMathRecognizerChange;
exports.pointFromPointerEvent = pointFromPointerEvent;
exports.pointsToSvgPathD = pointsToSvgPathD;
exports.readStoredViewerPrefs = readStoredViewerPrefs;
exports.resolveInsertedFieldText = resolveInsertedFieldText;
exports.setDrawPencil = setDrawPencil;
exports.setDrawRulerProjection = setDrawRulerProjection;
exports.setInkMathRecognizer = setInkMathRecognizer;
exports.slideKeyFocus = slideKeyFocus;
exports.strokeToInkElement = strokeToInkElement;
exports.writeStoredViewerPrefs = writeStoredViewerPrefs;
