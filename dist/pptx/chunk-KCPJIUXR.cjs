'use strict';

var chunkG4WRLFMJ_cjs = require('./chunk-G4WRLFMJ.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var chunkFI2ATACZ_cjs = require('./chunk-FI2ATACZ.cjs');

// src/pptx/render/element-action-affordance.ts
var LINK_TOOLTIP_HOST_CLASS = "pptx-link-host";
var LINK_TOOLTIP_CLASS = "pptx-link-tooltip";
var LINK_TOOLTIP_PANEL_CLASS = "pptx-link-tooltip-panel";
var LINK_TOOLTIP_LABEL_CLASS = "pptx-link-tooltip-label";
var LINK_TOOLTIP_HINT_CLASS = "pptx-link-tooltip-hint";
var ACTION_INDICATOR_CLASS = "pptx-action-indicator";
var ACTION_INDICATOR_ICON_PATH = "M13 2L3 14h9l-1 8 10-12h-9l1-8z";
var ACTION_AFFORDANCE_CSS = `
[data-pptx-read-only] .${ACTION_INDICATOR_CLASS},
[data-pptx-read-only] .${LINK_TOOLTIP_CLASS} {
	display: none;
}
.${ACTION_INDICATOR_CLASS} {
	position: absolute;
	top: -4px;
	right: -4px;
	z-index: 20;
	display: flex;
	width: 16px;
	height: 16px;
	align-items: center;
	justify-content: center;
	border-radius: 9999px;
	background: #f59e0b;
	/* Left pointer-interactive on purpose: the badge's native title attribute is
	   the only place the deck's screen tip is readable, and a title on a
	   pointer-transparent node never fires. Clicks still reach the element
	   underneath by bubbling, so nothing is swallowed. */
	box-shadow: 0 1px 3px 0 rgb(0 0 0 / 10%), 0 1px 2px -1px rgb(0 0 0 / 10%);
}
.${ACTION_INDICATOR_CLASS} svg {
	width: 10px;
	height: 10px;
	color: #fff;
}
.${LINK_TOOLTIP_CLASS} {
	position: absolute;
	top: 100%;
	left: 4px;
	z-index: 9999;
	max-width: 16rem;
	margin-top: 4px;
	opacity: 0;
	transition: opacity 150ms;
	pointer-events: none;
	font-family: system-ui, -apple-system, 'Segoe UI', Roboto, sans-serif;
	text-align: left;
}
.${LINK_TOOLTIP_HOST_CLASS}:hover > .${LINK_TOOLTIP_CLASS} {
	opacity: 1;
}
.${LINK_TOOLTIP_PANEL_CLASS} {
	border: 1px solid var(--pptx-border, #374151);
	border-radius: 0.25rem;
	background: var(--pptx-popover, #111827);
	padding: 6px 10px;
	box-shadow: 0 10px 15px -3px rgb(0 0 0 / 10%), 0 4px 6px -4px rgb(0 0 0 / 10%);
}
.${LINK_TOOLTIP_LABEL_CLASS} {
	overflow: hidden;
	color: var(--pptx-foreground, #f3f4f6);
	font-size: 12px;
	font-weight: 400;
	font-style: normal;
	line-height: 16px;
	letter-spacing: normal;
	text-decoration: none;
	text-overflow: ellipsis;
	text-transform: none;
	white-space: nowrap;
}
.${LINK_TOOLTIP_HINT_CLASS} {
	margin-top: 2px;
	color: var(--pptx-muted-foreground, #9ca3af);
	font-size: 10px;
	font-weight: 400;
	font-style: normal;
	line-height: 12px;
	letter-spacing: normal;
	text-decoration: none;
	text-transform: none;
}
`;
var AFFORDANCE_STYLE_ELEMENT_ID = "pptx-action-affordance-styles";
function ensureActionAffordanceStyles(doc) {
  const target = doc ?? (typeof document === "undefined" ? void 0 : document);
  if (!target || target.getElementById(AFFORDANCE_STYLE_ELEMENT_ID)) {
    return;
  }
  const style = target.createElement("style");
  style.id = AFFORDANCE_STYLE_ELEMENT_ID;
  style.textContent = ACTION_AFFORDANCE_CSS;
  (target.head ?? target.documentElement).appendChild(style);
}
function actionAffordanceLabels(translate) {
  return {
    hasAction: translate("pptx.element.hasAction"),
    link: translate("pptx.element.linkFallback"),
    followLink: translate("pptx.linkTooltip.followLink"),
    presentationMode: translate("pptx.linkTooltip.presentationMode")
  };
}
var NO_AFFORDANCE = Object.freeze({
  showIndicator: false,
  indicatorTitle: "",
  showLinkTooltip: false,
  linkTooltipLabel: "",
  linkTooltipHint: ""
});
function resolveElementActionAffordance(element, context) {
  const { canInteract, presenting = false, labels } = context;
  const click = element.actionClick;
  const hover = element.actionHover;
  if (!canInteract || presenting || !click && !hover) {
    return NO_AFFORDANCE;
  }
  const hasUrl = Boolean(click?.url);
  return {
    showIndicator: true,
    indicatorTitle: click?.tooltip || hover?.tooltip || labels.hasAction,
    // The tooltip names a CLICK destination, so a hover-only action gets the
    // badge but no popover: there is nothing to follow and no key to press.
    showLinkTooltip: Boolean(click),
    linkTooltipLabel: click?.tooltip || click?.url || click?.action || labels.link,
    linkTooltipHint: hasUrl ? labels.followLink : labels.presentationMode
  };
}

// src/pptx/three-view/view-size.ts
var MAX_DEVICE_PIXEL_RATIO = 2;
function computeThreeViewSize(layoutWidth, layoutHeight, screenWidth, screenHeight, devicePixelRatio) {
  const width = Math.max(1, layoutWidth);
  const height = Math.max(1, layoutHeight);
  const dpr = Math.min(MAX_DEVICE_PIXEL_RATIO, Math.max(1, devicePixelRatio || 1));
  const onScreenW = screenWidth > 0 ? screenWidth : width;
  const onScreenH = screenHeight > 0 ? screenHeight : height;
  const clamp = (px) => Math.max(1, Math.min(chunkG4WRLFMJ_cjs.MAX_VIEW_PIXELS, Math.round(px)));
  return {
    width,
    height,
    pixelWidth: clamp(onScreenW * dpr),
    pixelHeight: clamp(onScreenH * dpr)
  };
}
var IDENTITY = { a: 1, b: 0, c: 0, d: 1 };
function compose(outer, inner) {
  return {
    a: outer.a * inner.a + outer.c * inner.b,
    b: outer.b * inner.a + outer.d * inner.b,
    c: outer.a * inner.c + outer.c * inner.d,
    d: outer.b * inner.c + outer.d * inner.d
  };
}
function parseComputedTransform(value) {
  const match = /^(matrix3d|matrix)\(([^)]*)\)$/u.exec((value ?? "").trim());
  if (!match) {
    return null;
  }
  const n = (match[2] ?? "").split(",").map((part) => Number.parseFloat(part));
  const at = match[1] === "matrix3d" ? [0, 1, 4, 5] : [0, 1, 2, 3];
  const [a, b, c, d] = at.map((i) => n[i]);
  return [a, b, c, d].every((v) => v !== void 0 && Number.isFinite(v)) ? { a, b, c, d } : null;
}
function matrixScale(m) {
  return { x: Math.hypot(m.a, m.b), y: Math.hypot(m.c, m.d) };
}
function parentOf(node) {
  if (node.parentElement) {
    return node.parentElement;
  }
  const root = node.getRootNode?.();
  return root && "host" in root ? root.host ?? null : null;
}
function measureTransformScale(element) {
  const win = element.ownerDocument?.defaultView;
  if (!win) {
    return { x: 1, y: 1 };
  }
  let total = IDENTITY;
  for (let node = element; node; node = parentOf(node)) {
    const style = win.getComputedStyle(node);
    if (style.scale && style.scale !== "none") {
      const [sx = "1", sy = sx] = style.scale.split(/\s+/u);
      const x = Number.parseFloat(sx);
      const y = Number.parseFloat(sy);
      if (Number.isFinite(x) && Number.isFinite(y)) {
        total = compose({ a: x, b: 0, c: 0, d: y }, total);
      }
    }
    const transform = parseComputedTransform(style.transform);
    if (transform) {
      total = compose(transform, total);
    }
  }
  return matrixScale(total);
}
function measureThreeViewSize(element) {
  const win = element.ownerDocument?.defaultView;
  const layoutWidth = element.clientWidth;
  const layoutHeight = element.clientHeight;
  const scale = measureTransformScale(element);
  return computeThreeViewSize(
    layoutWidth,
    layoutHeight,
    layoutWidth * scale.x,
    layoutHeight * scale.y,
    win?.devicePixelRatio ?? 1
  );
}

// src/pptx/render/chart-3d-three-loader.ts
async function loadChart3DThree() {
  try {
    return await import('three');
  } catch {
    return null;
  }
}

// src/pptx/three-view/scene-registry.ts
var loaders = {
  chart: async () => (await import('./chart-3d-view-scene-LB27GCQF.cjs')).mountChart3DView,
  smartart: async () => (await import('./view-scene-TMSAQXLM.cjs')).mountSmartArt3DView
};
async function loadThreeViewScene(kind) {
  return loaders[kind]();
}

// src/pptx/three-view/view-controller.ts
var ThreeViewController = class {
  opts;
  host = null;
  mounted = null;
  token = 0;
  size;
  overflow = chunkG4WRLFMJ_cjs.NO_THREE_VIEW_OVERFLOW;
  interactive = false;
  selectedPart = null;
  textStyle;
  constructor(opts) {
    this.opts = opts;
    this.size = opts.measure();
  }
  /** Mount `spec` (or clear the view for `null`). */
  async setSpec(spec) {
    const token = ++this.token;
    if (!spec) {
      this.unmount();
      this.opts.onState("idle");
      return;
    }
    if (!this.mounted) {
      this.opts.onState("loading");
    }
    try {
      const three = await loadChart3DThree();
      if (token !== this.token) {
        return;
      }
      const host = three ? chunkG4WRLFMJ_cjs.getThreeRendererHost(three) : null;
      if (!three || !host || !host.available) {
        this.unmount();
        this.opts.onState("unavailable");
        return;
      }
      this.host = host;
      const factory = await loadThreeViewScene(spec.kind);
      if (token !== this.token) {
        return;
      }
      const doc = this.opts.overlay.ownerDocument;
      const overlay = doc.createElement("div");
      overlay.style.cssText = "position:absolute;inset:0;";
      let view = null;
      const scene = await factory(
        spec.spec,
        {
          three,
          size: this.size,
          eventTarget: this.opts.eventTarget,
          overlay,
          document: doc,
          interactive: this.interactive,
          requestRender: () => {
            if (view) {
              host.requestRender(view);
            }
          },
          emit: (event) => {
            if (token === this.token) {
              this.opts.onSceneEvent(event);
            }
          }
        }
      );
      if (token !== this.token) {
        scene.dispose();
        return;
      }
      view = {
        canvas: this.opts.canvas,
        pixelSize: () => chunkG4WRLFMJ_cjs.overflowPixelSize(this.size, this.overflow),
        isVisible: this.opts.isVisible,
        draw: (renderer) => scene.render(renderer),
        isAnimating: () => scene.isAnimating?.() ?? false
      };
      this.unmount();
      this.opts.overlay.appendChild(overlay);
      this.mounted = { scene, view, overlay };
      this.syncOverflow();
      scene.setSelectedPart?.(this.selectedPart);
      if (this.textStyle) {
        scene.setTextStyle?.(this.textStyle);
      }
      host.register(view);
      this.opts.onState("ready");
    } catch (error) {
      if (token !== this.token) {
        return;
      }
      console.warn("[pptx-three-view] scene failed to mount; showing the 2D fallback", error);
      this.unmount();
      this.opts.onState("error");
    }
  }
  /** Re-measure; resizes the scene and redraws when anything changed. */
  remeasure(force = false) {
    const next = this.opts.measure();
    const changed = force || next.width !== this.size.width || next.height !== this.size.height || next.pixelWidth !== this.size.pixelWidth || next.pixelHeight !== this.size.pixelHeight;
    if (!changed) {
      return;
    }
    this.size = next;
    this.mounted?.scene.resize(next);
    this.syncOverflow();
    this.requestRender();
  }
  /** Read the mounted scene's overflow and report a change to the element. */
  syncOverflow() {
    const next = this.mounted?.scene.overflow?.() ?? chunkG4WRLFMJ_cjs.NO_THREE_VIEW_OVERFLOW;
    if (!chunkG4WRLFMJ_cjs.threeViewOverflowChanged(next, this.overflow)) {
      return;
    }
    this.overflow = next;
    this.opts.onOverflow?.(next);
  }
  requestRender() {
    if (this.mounted && this.host) {
      this.host.requestRender(this.mounted.view);
    }
  }
  setInteractive(on) {
    this.interactive = on;
    this.mounted?.scene.setInteractive?.(on);
    this.requestRender();
  }
  setSelectedPart(part) {
    this.selectedPart = part;
    this.mounted?.scene.setSelectedPart?.(part);
    this.requestRender();
  }
  setTextStyle(style) {
    this.textStyle = style;
    this.mounted?.scene.setTextStyle?.(style);
    this.requestRender();
  }
  /**
   * Draw this view synchronously (export / snapshot), even when it is off
   * screen, then any other pending views.
   */
  flush() {
    if (this.mounted) {
      this.remeasure();
      this.host?.drawNow(this.mounted.view);
    }
    this.host?.flushNow();
  }
  dispose() {
    this.token++;
    this.unmount();
  }
  unmount() {
    const current = this.mounted;
    if (!current) {
      return;
    }
    this.mounted = null;
    this.syncOverflow();
    this.host?.unregister(current.view);
    current.overlay.remove();
    try {
      current.scene.dispose();
    } catch (error) {
      console.warn("[pptx-three-view] scene dispose failed", error);
    }
  }
};

// src/pptx/three-view/element.ts
var THREE_VIEW_TAG = "pptx-three-view";
var THREE_VIEW_MARKER_ATTR = "data-pptx-three-view";
var ZOOM_POLL_MS = 400;
var SHADOW_CSS = `
:host { display: block; position: relative; width: 100%; height: 100%; contain: layout paint; }
.fallback { position: absolute; inset: 0; }
.stage { position: absolute; inset: 0; visibility: hidden; }
canvas { position: absolute; inset: 0; width: 100%; height: 100%; display: block; pointer-events: none; }
.hit { position: absolute; inset: 0; }
:host([data-overflow]) { contain: layout; }
.overlay { position: absolute; inset: 0; pointer-events: none; }
:host([data-state='ready']) .fallback { display: none; }
:host([data-state='ready']) .stage { visibility: visible; }
`;
function createElementClass() {
  class PptxThreeView extends HTMLElement {
    static observedAttributes = ["interactive"];
    #spec = null;
    #state = "idle";
    #selectedPart = null;
    #textStyle;
    #controller = null;
    #canvas = null;
    #overflow = chunkG4WRLFMJ_cjs.NO_THREE_VIEW_OVERFLOW;
    #visible = true;
    #resize = null;
    #intersect = null;
    #poll = null;
    #teardownPending = false;
    get spec() {
      return this.#spec;
    }
    set spec(value) {
      if (value === this.#spec) {
        return;
      }
      this.#spec = value;
      void this.#controller?.setSpec(value);
    }
    get interactive() {
      return this.hasAttribute("interactive");
    }
    set interactive(on) {
      this.toggleAttribute("interactive", Boolean(on));
    }
    get selectedPart() {
      return this.#selectedPart;
    }
    set selectedPart(part) {
      this.#selectedPart = part ?? null;
      this.#controller?.setSelectedPart(this.#selectedPart);
    }
    get textStyle() {
      return this.#textStyle;
    }
    set textStyle(style) {
      this.#textStyle = style;
      this.#controller?.setTextStyle(style);
    }
    get state() {
      return this.#state;
    }
    get canvas() {
      return this.#canvas;
    }
    get overflowInsets() {
      return this.#overflow;
    }
    flush() {
      this.#controller?.flush();
    }
    attributeChangedCallback(name) {
      if (name === "interactive") {
        this.#controller?.setInteractive(this.interactive);
      }
    }
    connectedCallback() {
      this.setAttribute(THREE_VIEW_MARKER_ATTR, "");
      if (this.#controller) {
        this.#teardownPending = false;
        return;
      }
      const root = this.shadowRoot ?? this.attachShadow({ mode: "open" });
      if (!this.#canvas) {
        root.innerHTML = `<style>${SHADOW_CSS}</style><div class="fallback" part="fallback"><slot></slot></div><div class="stage" part="stage"><canvas></canvas><div class="hit" part="hit"></div><div class="overlay" part="overlay"></div></div>`;
        this.#canvas = root.querySelector("canvas");
      }
      const canvas = this.#canvas;
      const overlay = root.querySelector(".overlay");
      const hit = root.querySelector(".hit");
      this.#controller = new ThreeViewController({
        canvas,
        overlay,
        // Pointer input lands on the element box only, never on the part
        // of an overflowing canvas that reaches over its neighbours.
        eventTarget: hit,
        measure: () => measureThreeViewSize(this),
        isVisible: () => this.isConnected && this.#visible,
        onState: (state) => this.#setState(state),
        onSceneEvent: (event) => this.#dispatchSceneEvent(event),
        onOverflow: (overflow) => this.#setOverflow(overflow)
      });
      this.#controller.setInteractive(this.interactive);
      this.#controller.setSelectedPart(this.#selectedPart);
      this.#controller.setTextStyle(this.#textStyle);
      this.#observe();
      void this.#controller.setSpec(this.#spec);
    }
    disconnectedCallback() {
      this.#teardownPending = true;
      queueMicrotask(() => {
        if (this.#teardownPending && !this.isConnected) {
          this.#teardown();
        }
      });
    }
    #teardown() {
      this.#teardownPending = false;
      this.#resize?.disconnect();
      this.#intersect?.disconnect();
      if (this.#poll !== null) {
        clearInterval(this.#poll);
      }
      this.#resize = null;
      this.#intersect = null;
      this.#poll = null;
      this.#controller?.dispose();
      this.#controller = null;
    }
    #observe() {
      const win = this.ownerDocument.defaultView;
      if (win && "ResizeObserver" in win) {
        this.#resize = new win.ResizeObserver(() => this.#controller?.remeasure());
        this.#resize.observe(this);
      }
      if (win && "IntersectionObserver" in win) {
        this.#intersect = new win.IntersectionObserver((entries) => {
          const entry = entries[entries.length - 1];
          this.#visible = entry ? entry.isIntersecting : true;
          if (this.#visible) {
            this.#controller?.remeasure(true);
          }
        });
        this.#intersect.observe(this);
      }
      this.#poll = setInterval(() => {
        if (this.#visible && this.#state === "ready") {
          this.#controller?.remeasure();
        }
      }, ZOOM_POLL_MS);
    }
    #setOverflow(overflow) {
      this.#overflow = overflow;
      if (this.#canvas) {
        this.#canvas.style.cssText = chunkG4WRLFMJ_cjs.overflowCanvasCss(overflow);
      }
      this.toggleAttribute("data-overflow", chunkG4WRLFMJ_cjs.hasThreeViewOverflow(overflow));
    }
    #setState(state) {
      this.#state = state;
      this.setAttribute("data-state", state);
      this.dispatchEvent(
        new CustomEvent("pptx-three-state", { detail: { state }, bubbles: true, composed: true })
      );
    }
    #dispatchSceneEvent(event) {
      if (event.type === "select") {
        this.dispatchEvent(
          new CustomEvent("pptx-three-select", {
            detail: { part: event.part },
            bubbles: true,
            composed: true
          })
        );
        return;
      }
      this.dispatchEvent(
        new CustomEvent("pptx-three-drag", { detail: event.detail, bubbles: true, composed: true })
      );
    }
  }
  return PptxThreeView;
}
function defineThreeViewElement(registry) {
  if (typeof HTMLElement === "undefined") {
    return;
  }
  const target = registry ?? (typeof customElements === "undefined" ? void 0 : customElements);
  if (target) {
    chunkTZF262D7_cjs.defineOnce(target, THREE_VIEW_TAG, createElementClass);
  }
}

// src/pptx/three-view/export-snapshot.ts
var THREE_VIEW_SETTLE_TIMEOUT_MS = 4e3;
var THREE_VIEW_SNAPSHOT_ATTR = "data-three-view-snapshot";
var VIEW_SELECTOR = `${THREE_VIEW_TAG}, [${THREE_VIEW_MARKER_ATTR}]`;
function viewsUnder(root) {
  const views = [...root.querySelectorAll(VIEW_SELECTOR)];
  const self = root;
  if (typeof self.matches === "function" && self.matches(VIEW_SELECTOR)) {
    views.unshift(root);
  }
  return views;
}
function isSettled(view) {
  const state = view.state ?? view.getAttribute("data-state");
  if (state === "loading") {
    return false;
  }
  return !(state === "idle" && view.spec);
}
async function settleThreeViews(root, timeoutMs = THREE_VIEW_SETTLE_TIMEOUT_MS) {
  const pending = viewsUnder(root).filter((view) => !isSettled(view));
  if (pending.length > 0) {
    await new Promise((resolve) => {
      const timer = setTimeout(done, timeoutMs);
      const onState = () => {
        if (pending.every(isSettled)) {
          done();
        }
      };
      function done() {
        clearTimeout(timer);
        for (const view of pending) {
          view.removeEventListener("pptx-three-state", onState);
        }
        resolve();
      }
      for (const view of pending) {
        view.addEventListener("pptx-three-state", onState);
      }
      onState();
    });
  }
  for (const view of viewsUnder(root)) {
    if (view.state === "ready") {
      view.flush?.();
    }
  }
}
function snapshotDataUrl(view) {
  if (view.state !== "ready") {
    return null;
  }
  view.flush?.();
  const canvas = view.canvas;
  if (!canvas || canvas.width === 0 || canvas.height === 0) {
    return null;
  }
  try {
    return canvas.toDataURL("image/png");
  } catch {
    return null;
  }
}
var FILL_CSS = "position:absolute;left:0;top:0;width:100%;height:100%;display:block;";
function overlayCopy(original, doc) {
  const overlay = original.shadowRoot?.querySelector(".overlay");
  if (!overlay || overlay.childNodes.length === 0) {
    return null;
  }
  const copy = doc.createElement("div");
  copy.setAttribute(THREE_VIEW_SNAPSHOT_ATTR, "overlay");
  copy.style.cssText = `${FILL_CSS}pointer-events:none;`;
  for (const child of overlay.childNodes) {
    copy.appendChild(doc.importNode(child, true));
  }
  return copy;
}
function snapshotThreeViewsIntoClone(originalRoot, cloneRoot) {
  const originals = viewsUnder(originalRoot);
  const clones = viewsUnder(cloneRoot);
  const count = Math.min(originals.length, clones.length);
  for (let i = 0; i < count; i++) {
    const original = originals[i];
    const clone = clones[i];
    const url = snapshotDataUrl(original);
    if (!url) {
      continue;
    }
    const doc = clone.ownerDocument;
    const img = doc.createElement("img");
    img.setAttribute(THREE_VIEW_SNAPSHOT_ATTR, "true");
    img.setAttribute("src", url);
    img.setAttribute("alt", "");
    const insets = original.overflowInsets;
    img.style.cssText = `${FILL_CSS}${insets ? chunkG4WRLFMJ_cjs.overflowCanvasCss(insets) : ""}`;
    const overlay = overlayCopy(original, doc);
    const layers = overlay ? [img, overlay] : [img];
    clone.replaceChildren(...layers);
    clone.shadowRoot?.replaceChildren(...layers.map((layer) => layer.cloneNode(true)));
    const width = original.clientWidth;
    const height = original.clientHeight;
    clone.style.display = "block";
    clone.style.position = "relative";
    if (chunkG4WRLFMJ_cjs.hasThreeViewOverflow(insets)) {
      clone.style.overflow = "visible";
    }
    if (width > 0 && height > 0) {
      clone.style.width = `${width}px`;
      clone.style.height = `${height}px`;
    }
  }
}

// src/pptx/render/export-clone.ts
var EDITOR_AFFORDANCES = `.${ACTION_INDICATOR_CLASS}, .${LINK_TOOLTIP_CLASS}`;
function isExportIgnoredElement(element) {
  return element.getAttribute("data-export-ignore") === "true" || element.matches?.(EDITOR_AFFORDANCES) === true;
}
function prepareExportClone(root) {
  chunkFI2ATACZ_cjs.neutralizeDeviceStrokes(root);
  for (const overlay of root.querySelectorAll(
    `[data-export-ignore="true"], ${EDITOR_AFFORDANCES}`
  )) {
    overlay.remove();
  }
  for (const element of [root, ...root.querySelectorAll("*")]) {
    for (const property of ["outline", "outline-offset", "box-shadow"]) {
      const original = element.getAttribute(`data-export-original-${property}`);
      if (original !== null) {
        element.style.setProperty(property, original);
      }
    }
  }
}

exports.ACTION_AFFORDANCE_CSS = ACTION_AFFORDANCE_CSS;
exports.ACTION_INDICATOR_CLASS = ACTION_INDICATOR_CLASS;
exports.ACTION_INDICATOR_ICON_PATH = ACTION_INDICATOR_ICON_PATH;
exports.LINK_TOOLTIP_CLASS = LINK_TOOLTIP_CLASS;
exports.LINK_TOOLTIP_HINT_CLASS = LINK_TOOLTIP_HINT_CLASS;
exports.LINK_TOOLTIP_HOST_CLASS = LINK_TOOLTIP_HOST_CLASS;
exports.LINK_TOOLTIP_LABEL_CLASS = LINK_TOOLTIP_LABEL_CLASS;
exports.LINK_TOOLTIP_PANEL_CLASS = LINK_TOOLTIP_PANEL_CLASS;
exports.MAX_DEVICE_PIXEL_RATIO = MAX_DEVICE_PIXEL_RATIO;
exports.THREE_VIEW_MARKER_ATTR = THREE_VIEW_MARKER_ATTR;
exports.THREE_VIEW_SETTLE_TIMEOUT_MS = THREE_VIEW_SETTLE_TIMEOUT_MS;
exports.THREE_VIEW_SNAPSHOT_ATTR = THREE_VIEW_SNAPSHOT_ATTR;
exports.THREE_VIEW_TAG = THREE_VIEW_TAG;
exports.actionAffordanceLabels = actionAffordanceLabels;
exports.computeThreeViewSize = computeThreeViewSize;
exports.defineThreeViewElement = defineThreeViewElement;
exports.ensureActionAffordanceStyles = ensureActionAffordanceStyles;
exports.isExportIgnoredElement = isExportIgnoredElement;
exports.prepareExportClone = prepareExportClone;
exports.resolveElementActionAffordance = resolveElementActionAffordance;
exports.settleThreeViews = settleThreeViews;
exports.snapshotThreeViewsIntoClone = snapshotThreeViewsIntoClone;
