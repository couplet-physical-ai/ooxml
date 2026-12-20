import { OfficeElement, controlStyles, flag, emit, definer } from './chunk-RC3W3CDI.js';
import { nothing, svg, html } from 'lit';
import { translateInkText } from 'ooxml-core/i18n';

// raw-css:src/ink/ink-canvas.css?raw
var ink_canvas_default = `/* Transparent, over the surface it draws on; only takes the pointer while a Draw tool is on. */
:host {
	position: absolute;
	inset: 0;
	display: none;
	z-index: 3;
	cursor: crosshair;
	touch-action: none;
	user-select: none;
	-webkit-user-select: none;
}
:host([tool='pen']),
:host([tool='pencil']),
:host([tool='highlighter']),
:host([tool='eraser']),
:host([tool='lasso']) {
	display: block;
}
/* Fingers scroll unless Draw with Touch is on; a pen or a mouse always draws. */
:host(:not([touch])) {
	touch-action: pan-x pan-y pinch-zoom;
}
:host([tool='eraser']) {
	cursor: cell;
}
:host([tool='lasso']) {
	cursor: default;
}
svg {
	position: absolute;
	inset: 0;
	width: 100%;
	height: 100%;
	overflow: visible;
	pointer-events: none;
}
.live {
	fill: none;
	stroke-linecap: round;
	stroke-linejoin: round;
}
.lasso {
	fill: none;
	stroke: var(--office-accent);
	stroke-width: 1;
	stroke-dasharray: 4 3;
}
.eraser {
	fill: none;
	stroke: var(--office-foreground);
	stroke-width: 1;
}
/* The ruler stencil shows with or without a tool; with none, only the ruler takes the pointer. */
:host([ruler]) {
	display: block;
}
:host([ruler][tool='']),
:host([ruler]:not([tool])) {
	pointer-events: none;
}
.ruler-layer {
	z-index: 1;
}
.ruler {
	pointer-events: auto;
	cursor: grab;
	touch-action: none;
	outline: none;
}
.ruler-body {
	fill: var(--office-surface);
	fill-opacity: 0.92;
	stroke: var(--office-foreground);
	stroke-width: 1;
}
.ruler:focus-visible .ruler-body {
	stroke: var(--office-accent);
	stroke-width: 2;
}
.ruler-ticks {
	fill: none;
	stroke: var(--office-foreground);
	stroke-width: 1;
}
.ruler-number,
.ruler-angle {
	fill: var(--office-foreground);
	font: 10px var(--office-font);
	text-anchor: middle;
	user-select: none;
}
.ruler-angle {
	font-size: 12px;
}
`;
var RULER_WIDTH = 48, RULER_SNAP = 16, MM = 96 / 25.4, MAX_LENGTH = 900, wrap = (degrees) => {
  let turned = ((degrees + 180) % 360 + 360) % 360 - 180;
  return Object.is(turned, -0) ? 0 : turned;
}, InkRuler = class {
  angle = 0;
  center;
  length = 600;
  /** The ends of the drawing edge. */
  edge() {
    let c = this.center ?? { x: 0, y: 0 }, radians = this.angle * Math.PI / 180, half = this.length / 2, dx = Math.cos(radians) * half, dy = Math.sin(radians) * half;
    return [
      { x: c.x - dx, y: c.y - dy },
      { x: c.x + dx, y: c.y + dy }
    ];
  }
  /** Where `point` falls on the edge line: `offset` 0..1 along it, `distance` across it. */
  #project(point) {
    let [a, b] = this.edge(), dx = b.x - a.x, dy = b.y - a.y, squared = dx * dx + dy * dy || 1, offset = ((point.x - a.x) * dx + (point.y - a.y) * dy) / squared, on = { x: a.x + offset * dx, y: a.y + offset * dy };
    return { point: on, offset, distance: Math.hypot(point.x - on.x, point.y - on.y) };
  }
  /** Whether a stroke begun at `point` follows the edge. */
  near(point) {
    let { offset, distance } = this.#project(point);
    return offset >= 0 && offset <= 1 && distance <= RULER_SNAP;
  }
  /** `point` moved onto the edge (kept within its ends). */
  snap(point) {
    let [a, b] = this.edge(), { offset } = this.#project(point), t = Math.max(0, Math.min(1, offset));
    return { ...point, x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t };
  }
  rotate(by) {
    this.angle = wrap(Math.round((this.angle + by) * 10) / 10);
  }
  moveTo(point) {
    this.center = { ...point };
  }
  /** Places a ruler shown for the first time in the middle of what is visible of `box`. */
  place(visible) {
    this.center || (this.center = { x: visible.x + visible.width / 2, y: visible.y + visible.height / 2 }, this.length = Math.max(160, Math.min(MAX_LENGTH, visible.width * 0.8 || 600)));
  }
  /**
   * Arrow keys move the ruler (Ctrl by a pixel), Shift with an arrow rotates it a degree (with
   * Ctrl fifteen). True when the key was the ruler's.
   */
  key(event) {
    let delta = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[event.key];
    if (!delta || event.altKey || event.metaKey) return false;
    let [dx = 0, dy = 0] = delta;
    if (event.shiftKey) this.rotate((dx + dy) * (event.ctrlKey ? 15 : 1));
    else {
      let step = event.ctrlKey ? 1 : 10, c = this.center ?? { x: 0, y: 0 };
      this.moveTo({ x: c.x + dx * step, y: c.y + dy * step });
    }
    return true;
  }
  /** The mouse wheel turns the ruler a degree a notch (Shift: fifteen). */
  wheel(event) {
    let notch = Math.sign(event.deltaY || event.deltaX);
    notch && this.rotate(notch * (event.shiftKey ? 15 : 1));
  }
  /** The ruler's accessible name, with its angle. */
  label(locale) {
    return `${translateInkText("Ruler", locale)}, ${translateInkText("{angle} degrees", locale, {
      angle: Math.round(this.angle)
    })}`;
  }
  /** The ruler drawn at `scale`, its edge on top of its body (before rotation). */
  render(scale, locale, handlers) {
    let c = this.center ?? { x: 0, y: 0 }, half = this.length / 2, ticks = "", numbers = [];
    for (let i = 0, x = -half; x <= half; i++, x = -half + i * MM) {
      let size = i % 10 === 0 ? 14 : i % 5 === 0 ? 9 : 5;
      ticks += `M${x.toFixed(2)} 0V${size}`, i % 10 === 0 && i > 0 && x < half - 8 && numbers.push(svg`<text class="ruler-number" x=${x} y="26">${i / 10}</text>`);
    }
    return svg`<g
			class="ruler"
			part="ruler"
			tabindex="0"
			role="group"
			aria-label=${this.label(locale)}
			aria-description=${translateInkText(
      "Drag or use the arrow keys to move. Hold Shift and press an arrow key, or turn the mouse wheel, to rotate.",
      locale
    )}
			transform=${`translate(${c.x * scale} ${c.y * scale}) rotate(${this.angle}) scale(${scale})`}
			@keydown=${handlers.keydown}
			@wheel=${handlers.wheel}
		>
			<rect class="ruler-body" x=${-half} y="0" width=${this.length} height=${RULER_WIDTH} rx="2"></rect>
			<path class="ruler-ticks" d=${ticks}></path>
			${numbers}
			<text class="ruler-angle" x="0" y=${RULER_WIDTH - 8}>${Math.round(this.angle)}°</text>
		</g>`;
  }
};

// src/ink/ink-canvas.ts
var COLOR = /^#[\da-f]{6}$/iu, INK_ERASER_RADIUS = 6, MAX_SAMPLES = 4096, OfficeUiInkCanvas = class extends OfficeElement {
  static styles = controlStyles(ink_canvas_default);
  static properties = {
    tool: { type: String, reflect: true },
    color: { type: String },
    width: { type: Number },
    zoom: { type: Number },
    touch: { ...flag, reflect: true },
    label: { type: String },
    ruler: { ...flag, reflect: true },
    locale: { type: String }
  };
  #ruler = new InkRuler();
  /** The ruler being dragged: its pointer and where it was grabbed from its centre. */
  #rulerDrag;
  /** The stroke in progress follows the ruler's edge. */
  #snap = false;
  #samples = [];
  #pointer;
  #start = 0;
  #cursor;
  #down = (event) => this.#press(event);
  #move = (event) => this.#drag(event);
  #up = (event) => this.#release(event, false);
  #lost = (event) => this.#release(event, true);
  #hover = (event) => this.#track(event);
  #leave = () => this.#untrack();
  #key = (event) => {
    event.key === "Escape" && this.#pointer !== void 0 && this.cancel();
  };
  constructor() {
    super(), this.tool = "", this.color = "#000000", this.width = 2, this.zoom = 1, this.touch = false, this.label = "", this.ruler = false, this.locale = "";
  }
  /** The ruler's angle in degrees (-180..180), as the user turned it. */
  get rulerAngle() {
    return this.#ruler.angle;
  }
  connectedCallback() {
    super.connectedCallback(), this.addEventListener("pointerdown", this.#down), this.addEventListener("pointermove", this.#move), this.addEventListener("pointerup", this.#up), this.addEventListener("pointercancel", this.#lost), this.addEventListener("lostpointercapture", this.#lost), this.addEventListener("pointerover", this.#hover), this.addEventListener("pointerleave", this.#leave), this.ownerDocument.addEventListener("keydown", this.#key, true);
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.removeEventListener("pointerdown", this.#down), this.removeEventListener("pointermove", this.#move), this.removeEventListener("pointerup", this.#up), this.removeEventListener("pointercancel", this.#lost), this.removeEventListener("lostpointercapture", this.#lost), this.removeEventListener("pointerover", this.#hover), this.removeEventListener("pointerleave", this.#leave), this.ownerDocument.removeEventListener("keydown", this.#key, true), this.#reset();
  }
  updated() {
    this.ruler && !this.#ruler.center && this.#placeRuler();
  }
  /** The ruler goes in the middle of what is visible of the surface, the first time it shows. */
  #placeRuler() {
    let rect = this.getBoundingClientRect(), clip = this.parentElement?.getBoundingClientRect(), view = this.ownerDocument.defaultView, left = Math.max(rect.left, clip?.left ?? -1 / 0, 0), top = Math.max(rect.top, clip?.top ?? -1 / 0, 0), right = Math.min(rect.right, clip?.right ?? 1 / 0, view?.innerWidth ?? 1 / 0), bottom = Math.min(rect.bottom, clip?.bottom ?? 1 / 0, view?.innerHeight ?? 1 / 0), scale = this.#scale(), visible = right > left && bottom > top ? {
      x: (left - rect.left) / scale,
      y: (top - rect.top) / scale,
      width: (right - left) / scale,
      height: (bottom - top) / scale
    } : { x: 0, y: 0, width: 600, height: 300 };
    this.#ruler.place(visible), this.requestUpdate();
  }
  #onRuler(event) {
    return event.composedPath().some((node) => node instanceof Element && node.classList.contains("ruler"));
  }
  #grabRuler(event) {
    event.preventDefault(), event.stopPropagation();
    let point = this.#point(event), center = this.#ruler.center ?? point;
    this.#rulerDrag = { id: event.pointerId, dx: center.x - point.x, dy: center.y - point.y };
    let ruler = this.renderRoot.querySelector(".ruler");
    ruler?.focus({ preventScroll: true }), ruler?.setPointerCapture?.(event.pointerId);
  }
  #rulerKey = (event) => {
    this.#ruler.key(event) && (event.preventDefault(), event.stopPropagation(), this.requestUpdate());
  };
  #rulerWheel = (event) => {
    event.preventDefault(), event.stopPropagation(), this.#ruler.wheel(event), this.requestUpdate();
  };
  willUpdate() {
    this.hostWrite(() => {
      this.label ? this.setAttribute("aria-label", this.label) : this.removeAttribute("aria-label"), this.tool ? this.setAttribute("role", "application") : this.removeAttribute("role");
    });
  }
  /** Abandons the gesture in progress. */
  cancel() {
    this.#pointer !== void 0 && (this.#reset(), emit(this, "office-ink-cancel", {}));
  }
  #scale() {
    return Number.isFinite(this.zoom) && this.zoom > 0 ? this.zoom : 1;
  }
  #point(event) {
    let rect = this.getBoundingClientRect(), scale = this.#scale();
    return { x: (event.clientX - rect.left) / scale, y: (event.clientY - rect.top) / scale };
  }
  #press(event) {
    if (this.#pointer !== void 0 || this.#rulerDrag || event.button !== 0) return;
    if (this.ruler && this.#onRuler(event)) return this.#grabRuler(event);
    if (!this.tool || event.pointerType === "touch" && !this.touch) return;
    event.preventDefault(), event.stopPropagation(), this.#pointer = event.pointerId, this.#start = event.timeStamp, this.setPointerCapture?.(event.pointerId), this.#samples = [];
    let tool = this.tool;
    this.#snap = this.ruler && (tool === "pen" || tool === "pencil" || tool === "highlighter") && this.#ruler.near(this.#point(event)), this.#add(event);
  }
  #drag(event) {
    let grab = this.#rulerDrag;
    if (grab && event.pointerId === grab.id) {
      event.preventDefault();
      let point = this.#point(event);
      this.#ruler.moveTo({ x: point.x + grab.dx, y: point.y + grab.dy }), this.requestUpdate();
      return;
    }
    if (event.pointerId !== this.#pointer) return this.#track(event);
    event.preventDefault();
    let coalesced = event.getCoalescedEvents?.() ?? [];
    for (let sample of coalesced.length ? coalesced : [event]) this.#add(sample);
  }
  #add(event) {
    if (this.#samples.length >= MAX_SAMPLES) return;
    let point = this.#snap ? this.#ruler.snap(this.#point(event)) : this.#point(event), pressure = event.pointerType === "mouse" ? 0.5 : event.pressure || 0.5;
    this.#samples.push({ ...point, pressure, time: Math.max(0, event.timeStamp - this.#start) }), this.tool === "eraser" && (this.#cursor = point, emit(this, "office-ink-erase", {
      ...point,
      radius: INK_ERASER_RADIUS,
      done: false
    })), this.requestUpdate();
  }
  #release(event, lost) {
    if (this.#rulerDrag?.id === event.pointerId) {
      this.#rulerDrag = void 0;
      return;
    }
    if (event.pointerId !== this.#pointer) return;
    let samples = this.#samples, tool = this.tool;
    if (this.#pointer = void 0, this.hasPointerCapture?.(event.pointerId) && this.releasePointerCapture(event.pointerId), this.#samples = [], this.requestUpdate(), lost && event.type === "pointercancel") {
      emit(this, "office-ink-cancel", {});
      return;
    }
    if (tool === "pen" || tool === "pencil" || tool === "highlighter")
      emit(this, "office-ink-stroke", { tool, samples });
    else if (tool === "lasso" && samples.length > 2)
      emit(this, "office-ink-lasso", {
        points: samples.map(({ x, y }) => ({ x, y }))
      });
    else if (tool === "eraser") {
      let last = samples.at(-1);
      last && emit(this, "office-ink-erase", {
        x: last.x,
        y: last.y,
        radius: INK_ERASER_RADIUS,
        done: true
      });
    }
  }
  #track(event) {
    this.tool !== "eraser" || this.#pointer !== void 0 || (this.#cursor = this.#point(event), this.requestUpdate());
  }
  #untrack() {
    !this.#cursor || this.#pointer !== void 0 || (this.#cursor = void 0, this.requestUpdate());
  }
  #reset() {
    this.#pointer = void 0, this.#rulerDrag = void 0, this.#snap = false, this.#samples = [], this.#cursor = void 0, this.requestUpdate();
  }
  render() {
    let scale = this.#scale(), points = this.#samples.map(({ x, y }) => `${x * scale},${y * scale}`).join(" "), tool = this.tool, ink = tool === "pen" || tool === "pencil" || tool === "highlighter", color = COLOR.test(this.color) ? this.color : "#000000", width = Math.max(0.5, Number(this.width) || 2) * scale, opacity = tool === "highlighter" ? 0.4 : tool === "pencil" ? 0.72 : 1, cursor = tool === "eraser" ? this.#cursor : void 0;
    return html`<svg aria-hidden="true">
				${ink && points ? svg`<polyline class="live" points=${points} stroke=${color} stroke-width=${width} stroke-opacity=${opacity}></polyline>` : nothing}${tool === "lasso" && points ? svg`<polyline class="lasso" points=${points}></polyline>` : nothing}${cursor ? svg`<circle class="eraser" cx=${cursor.x * scale} cy=${cursor.y * scale} r=${INK_ERASER_RADIUS * scale}></circle>` : nothing}</svg
			>${// Its own layer: the stroke being drawn is hidden from assistive technology, the ruler is not.
    this.ruler && this.#ruler.center ? html`<svg class="ruler-layer">
							${this.#ruler.render(scale, this.locale || void 0, {
      keydown: this.#rulerKey,
      wheel: this.#rulerWheel
    })}
						</svg>` : nothing}`;
  }
}, defineInkCanvas = definer("office-ui-ink-canvas", () => OfficeUiInkCanvas);

export { INK_ERASER_RADIUS, OfficeUiInkCanvas, defineInkCanvas };
