'use strict';

var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var chunk3CBZLIWH_cjs = require('./chunk-3CBZLIWH.cjs');
var lit = require('lit');

// src/styles.ts
var COMMON_CONTROL_CSS = `
:host([hidden]) { display: none !important; }
@media ${chunk3CBZLIWH_cjs.TOUCH} {
	:host { --office-target-size: ${chunk3CBZLIWH_cjs.tok("--office-target-size-touch")}; }
}
@media (forced-colors: active) {
	:host(:focus-visible), :focus-visible { outline: ${chunk3CBZLIWH_cjs.tok("--office-focus-width")} solid Highlight; outline-offset: ${chunk3CBZLIWH_cjs.tok("--office-focus-offset")}; }
}
`;

// src/base.ts
function withTokens(css) {
  return css.replace(
    /var\((--office-[\w-]+)\)/g,
    (whole, name) => name in chunk3CBZLIWH_cjs.OFFICE_TOKENS ? `var(${name}, ${chunk3CBZLIWH_cjs.OFFICE_TOKENS[name]})` : whole
  );
}
var controlStyles = (...sheets) => [
  lit.unsafeCSS(COMMON_CONTROL_CSS),
  ...sheets.map((sheet) => lit.unsafeCSS(withTokens(sheet)))
];
var flag = {
  type: Boolean,
  reflect: true,
  converter: {
    fromAttribute: (value) => value !== null,
    toAttribute: (value) => chunkTZF262D7_cjs.present(value) ? "" : null
  }
};
var triState = {
  reflect: true,
  converter: {
    fromAttribute: (value) => value === null ? void 0 : value !== "false",
    toAttribute: (value) => value === void 0 ? null : String(value)
  }
};
var valueOn = {
  type: String,
  converter: { fromAttribute: (value) => value ?? "on" }
};
var OfficeElement = class extends lit.LitElement {
  static syncUpdates = true;
  _rendering;
  _ready;
  constructor() {
    super();
    chunkTZF262D7_cjs.holdEarlyProperties(this);
    this.renderRoot = this.createRenderRoot();
    this._ready = true;
    if (this.constructor.syncUpdates)
      queueMicrotask(() => {
        if (this.isConnected) this.ensureRendered();
      });
  }
  /**
   * Render now if the element has never rendered; a no-op afterwards or while rendering. A
   * disconnected element may be rendered here from inside a constructor (a subclass reading
   * `shadowRoot`), and a constructor may not add host attributes, so while it renders its host
   * writes are queued and applied before the next write or update, or on connection.
   */
  ensureRendered() {
    if (!this._ready || this._rendering || this.hasUpdated || !this.isUpdatePending || !this.constructor.syncUpdates)
      return;
    this._deferring = !this.isConnected;
    this._detachedRender ||= this._deferring;
    try {
      this.performUpdate();
    } finally {
      this._deferring = false;
    }
  }
  _detachedRender;
  /** True while a detached first render runs (inside a constructor, maybe): no children may be added. */
  get detachedFirstRender() {
    return this._deferring === true;
  }
  _queue;
  _deferring;
  /** Write to the host element: queued (and dropped) during a detached first render, else applied at once. */
  hostWrite(write) {
    if (this._deferring) (this._queue ??= []).push(write);
    else {
      this.flushHost();
      write();
    }
  }
  /**
   * Forget the host writes a detached first render queued. They are stale by the time anything
   * else happens (replaying one would fire an attribute change that overwrites a newer property),
   * and the render that follows connecting recomputes every host write from the current state.
   */
  flushHost() {
    this._queue = void 0;
  }
  setAttribute(name, value) {
    this.hostWrite(() => super.setAttribute(name, value));
  }
  removeAttribute(name) {
    this.hostWrite(() => super.removeAttribute(name));
  }
  toggleAttribute(name, force) {
    if (!this._deferring) {
      this.flushHost();
      return super.toggleAttribute(name, force);
    }
    const on = force ?? !this.hasAttribute(name);
    this.hostWrite(() => super.toggleAttribute(name, on));
    return on;
  }
  /**
   * Reflecting properties write their attribute as soon as they are set, even before the element
   * connects (Lit alone reflects during an update). A `flag` property also stores a real
   * boolean whatever it is given, so a framework writing `''` (the attribute idiom for
   * "present") reads back `true`.
   */
  static createProperty(name, options = {}) {
    if (!options.reflect || options.noAccessor || options.state)
      return super.createProperty(name, options);
    const quiet = { ...options, reflect: false };
    super.createProperty(name, { ...quiet, noAccessor: true });
    const store = Symbol(String(name));
    const attribute = typeof options.attribute === "string" ? options.attribute : String(name).toLowerCase();
    const isFlag = options.converter === flag.converter;
    Object.defineProperty(this.prototype, name, {
      configurable: true,
      enumerable: true,
      get() {
        return this[store];
      },
      set(value) {
        const old = this[store];
        const next = isFlag ? chunkTZF262D7_cjs.present(value) : value;
        this[store] = next;
        const deferred = old === void 0;
        if (!deferred) this.reflectAttribute(attribute, next, options);
        this.requestUpdate(name, old, deferred ? options : quiet);
      }
    });
  }
  /**
   * Attributes the element reads straight from the DOM, without a property of the same name: a
   * product subclass reads them too, and a framework that assigns properties it finds (React 19)
   * must write the attribute instead. Changing one redraws the element.
   */
  static watched = [];
  static get observedAttributes() {
    return [...super.observedAttributes, ...this.watched];
  }
  fromAttribute;
  attributeChangedCallback(name, old, value) {
    this.fromAttribute = name;
    try {
      super.attributeChangedCallback(name, old, value);
    } finally {
      this.fromAttribute = void 0;
    }
    if (this.constructor.watched.includes(name)) this.requestUpdate();
  }
  /** Write a property's value to its attribute now, unless the attribute is where it came from. */
  reflectAttribute(attribute, value, options) {
    if (this.fromAttribute === attribute) return;
    const converter = options.converter;
    const text = converter && typeof converter === "object" && converter.toAttribute ? converter.toAttribute(value, options.type) : options.type === Boolean ? value ? "" : null : value === null || value === void 0 ? null : String(value);
    if (this.getAttribute(attribute) === text) return;
    if (text === null || text === void 0) this.removeAttribute(attribute);
    else this.setAttribute(attribute, String(text));
  }
  /** Dispatch a bubbling, composed event with `detail`. */
  fire(type, detail, cancelable = false) {
    return chunkTZF262D7_cjs.emit(this, type, detail, cancelable);
  }
  get immediate() {
    return this.constructor.syncUpdates;
  }
  connectedCallback() {
    this.flushHost();
    super.connectedCallback();
    if (this._detachedRender) {
      this._detachedRender = false;
      this.requestUpdate();
    }
    if (this.immediate && !this.hasUpdated && this.isUpdatePending) this.performUpdate();
  }
  performUpdate() {
    if (!this._deferring) this.flushHost();
    this._rendering = true;
    try {
      return super.performUpdate();
    } finally {
      this._rendering = false;
    }
  }
  requestUpdate(name, oldValue, options) {
    super.requestUpdate(name, oldValue, options);
    if (this._ready && this.immediate && this.hasUpdated && !this._rendering && this.isUpdatePending)
      this.performUpdate();
  }
};
function inheritedShadowRoot() {
  for (let proto = Object.getPrototypeOf(OfficeElement.prototype); proto; proto = Object.getPrototypeOf(proto)) {
    const getter = Object.getOwnPropertyDescriptor(proto, "shadowRoot")?.get;
    if (getter) return getter;
  }
  return void 0;
}
Object.defineProperty(OfficeElement.prototype, "shadowRoot", {
  configurable: true,
  get() {
    this.ensureRendered();
    return inheritedShadowRoot()?.call(this) ?? null;
  }
});

// src/icons.ts
var registry = /* @__PURE__ */ new Map();
var BUILT_IN = {
  check: "m3 10 4.5 4.5L17 5",
  close: "M5 5l10 10M15 5 5 15",
  chevronDown: "m5 8 5 5 5-5",
  chevronLeft: "m12 4-6 6 6 6",
  chevronRight: "m8 4 6 6-6 6",
  copy: "M7 7h10v10H7ZM3 13V3h10",
  trash: "M4 6h12M8 6V4h4v2M6 6l.8 10h6.4L14 6",
  lock: "M4 9h12v8H4ZM7 9V6.5a3 3 0 0 1 6 0V9",
  shield: "M10 2.5 4 5v4.5c0 3.8 2.6 6.7 6 8 3.4-1.3 6-4.2 6-8V5Z",
  eyeOff: "M2.5 10S5.5 5 10 5s7.5 5 7.5 5-3 5-7.5 5-7.5-5-7.5-5zM4 4l12 12",
  message: "M3 4h14v9H8l-5 4z",
  pencil: "M12 3l5 5M3 17l1-5L13 3l4 4-9 9Z",
  help: "M3 10a7 7 0 1 0 14 0 7 7 0 1 0-14 0M8 7a2 2 0 1 1 3 1.8c-.7.3-1 .8-1 1.7M10 14v.1",
  settings: "M3 5h14M6 10h8M8 15h4M6 3v4M12 8v4M10 13v4",
  addIns: "M3 8h4V6a2 2 0 1 1 4 0v2h4v4h-2a2 2 0 1 0 0 4h2v2H3Z",
  forms: "M4 2.5h12v15H4ZM6.5 6.5l1 1 2-2M12 6.5h2M6.5 11.5l1 1 2-2M12 11.5h2",
  insertIcons: "m10 2 2.5 5 5.5.8-4 3.9.9 5.5-4.9-2.6-4.9 2.6.9-5.5-4-3.9 5.5-.8z",
  insertWordArt: "M3 17 10 3l6 14M6 12h8M13 18l4-4",
  clock: "M3 10a7 7 0 1 0 14 0 7 7 0 1 0-14 0M10 6v4l3 2",
  reset: "M4 10a6 6 0 1 1 1.8 4.2M4 6v4h4",
  plus: "M10 4v12M4 10h12",
  folder: "M3 6h5l2 2h7v8H3Z",
  upload: "M10 13V3M6 7l4-4 4 4M3 12v5h14v-5",
  minus: "M4 10h12",
  search: "M3 8.5a5.5 5.5 0 1 0 11 0 5.5 5.5 0 1 0-11 0M13 13l4 4",
  undo: "M7.5 11.5 3.5 7.5l4-4M3.5 7.5h9a4 4 0 0 1 0 8H10",
  save: "M3.5 3h10.5l2.5 2.5V17h-13ZM6 3v5h7V3M6 17v-5.5h8V17",
  redo: "m12.5 11.5 4-4-4-4M16.5 7.5h-9a4 4 0 0 0 0 8H10",
  pointer: "m5 2.5v13.5l3.6-3.6 2.4 5.1 2.1-1-2.4-5H15.5Z",
  rectangle: "M3 5.5h14v9H3Z",
  fullscreen: "M3 7.5V3h4.5M12.5 3H17v4.5M17 12.5V17h-4.5M7.5 17H3v-4.5",
  grid: "M3 3h14v14H3ZM7.7 3v14M12.3 3v14M3 7.7h14M3 12.3h14",
  fitPage: "M6.5 6.5h7v7h-7ZM2.5 6V2.5H6M14 2.5h3.5V6M17.5 14v3.5H14M6 17.5H2.5V14",
  pageWidth: "M5.5 3.5h9v13h-9ZM1.5 10h17M4 8l-2.5 2L4 12M16 8l2.5 2-2.5 2",
  zoomIn: "M3 8.5a5.5 5.5 0 1 0 11 0 5.5 5.5 0 1 0-11 0M13 13l4 4M6 8.5h5M8.5 6v5",
  zoomOut: "M3 8.5a5.5 5.5 0 1 0 11 0 5.5 5.5 0 1 0-11 0M13 13l4 4M6 8.5h5",
  cut: "M7 3l7 10M13 3 6 13M3 15.5a2 2 0 1 0 4 0 2 2 0 1 0-4 0M13 15.5a2 2 0 1 0 4 0 2 2 0 1 0-4 0",
  paste: "M7 3.5h6v2.5H7ZM7 4.5H4.5v13h11v-13H13",
  formatPainter: "M4 3h10v4H4ZM14 5h2.5v4.5H9.5V12M8.5 12h2v5h-2Z",
  bold: "M6 3.5h4.5a3 3 0 0 1 0 6H6ZM6 9.5h5.5a3.5 3.5 0 0 1 0 7H6Z",
  italic: "M9 3.5h6M5 16.5h6M12 3.5 8 16.5",
  underline: "M6 3v6a4 4 0 0 0 8 0V3M5 17h10",
  strikethrough: "M3.5 10h13M13.5 5.5C13 4.3 11.7 3.5 10 3.5c-2 0-3.5 1-3.5 2.6 0 1.4 1.2 2.2 3.5 2.8M6.5 13.8c.5 1.6 1.9 2.7 3.8 2.7 2 0 3.5-1.1 3.5-2.8",
  fontColor: "M5.5 13 10 3l4.5 10M7.2 9.3h5.6M3 17h14",
  growFont: "M2.5 16 6.5 6l4 10M4 12.3h5M13 8.5l2-3 2 3M15 5.5V12",
  shrinkFont: "M2.5 16 6.5 6l4 10M4 12.3h5M13 9l2 3 2-3M15 12V5.5",
  changeCase: "M2 15 5.5 5 9 15M3.2 11.7h4.6M15.5 9.5v5.5M15.5 12.2a2.3 2.3 0 1 1-4.6 0 2.3 2.3 0 1 1 4.6 0",
  alignLeft: "M3 4.5h14M3 8.5h9M3 12.5h14M3 16.5h9",
  alignCenter: "M3 4.5h14M5.5 8.5h9M3 12.5h14M5.5 16.5h9",
  alignRight: "M3 4.5h14M8 8.5h9M3 12.5h14M8 16.5h9",
  justify: "M3 4.5h14M3 8.5h14M3 12.5h14M3 16.5h14",
  alignTop: "M3 3.5h14M6 7h8M6 10.5h8",
  alignMiddle: "M3 10h2M15 10h2M6 6.5h8M6 13.5h8M6 10h8",
  alignBottom: "M3 16.5h14M6 9.5h8M6 13h8",
  bullets: "M8 5h9M8 10h9M8 15h9M3.5 5h1M3.5 10h1M3.5 15h1",
  indentIncrease: "M3 4h14M9 8h8M9 12h8M3 16h14M3 7.5 6 10l-3 2.5",
  indentDecrease: "M3 4h14M9 8h8M9 12h8M3 16h14M6 7.5 3 10l3 2.5",
  fill: "M3.5 10 9 4.5l6 6L9.5 16ZM9 4.5 7 2.5M16.5 12.5s1.5 2 1.5 3a1.5 1.5 0 0 1-3 0c0-1 1.5-3 1.5-3",
  line: "M3.5 16.5 16.5 3.5",
  effects: "M10 2.5l1.9 4.6 4.6 1.9-4.6 1.9L10 15.5l-1.9-4.6L3.5 9l4.6-1.9Z",
  quickStyles: "M10 3a7 7 0 1 0 0 14c1 0 1.5-.7 1.5-1.5S11 14 11 13s.8-1.5 2-1.5h2a2 2 0 0 0 2-2A7 7 0 0 0 10 3ZM6.5 9.5h.1M8.5 6.2h.1M12.5 6.5h.1",
  bringToFront: "M7.5 7.5h9v9h-9ZM12.5 7.5v-4h-9v9h4",
  sendToBack: "M3.5 3.5h9v9h-9ZM12.5 7.5h4v9h-9v-4",
  group: "M3 3h5v5H3ZM12 12h5v5h-5ZM2 2h1M17 2h1M2 18h1M17 18h1",
  alignObjects: "M3 2.5v15M6 5h8v4H6ZM6 11h11v4H6Z",
  position: "M10 2.5v15M2.5 10h15M7.5 5 10 2.5 12.5 5M7.5 15l2.5 2.5 2.5-2.5M5 7.5 2.5 10 5 12.5M15 7.5l2.5 2.5-2.5 2.5",
  connector: "M3.5 15.5h5v-11h8M14.5 2.5l2 2-2 2M2.5 13.5v4",
  textBox: "M3 3h14v14H3ZM6.5 6.5h7M10 6.5v7",
  ruler: "M2 7h16v6H2ZM5 7v3M8 7v2M11 7v3M14 7v2",
  launcher: "M5 15 15 5M9 5h6v6",
  warning: "M10 3l7.5 13H2.5ZM10 8v3.5M10 14v.1",
  info: "M3 10a7 7 0 1 0 14 0 7 7 0 1 0-14 0M10 9v4.5M10 6.3v.1",
  restore: "M3.5 10a6.5 6.5 0 1 0 2-4.6M3.5 3v3.5H7M10 6.5v3.8l2.5 1.6",
  print: "M5.5 7.5V3h9v4.5M5.5 14.5H3V8h14v6.5h-2.5M5.5 12h9v5h-9Z",
  share: "m12 4 5 5-5 5M17 9h-6a7 7 0 0 0-7 7"
};
for (const [name, d] of Object.entries(BUILT_IN)) registry.set(name, { d });
function registerIcon(name, icon) {
  const value = typeof icon === "string" ? { d: icon } : icon;
  if (!name || !value.d) return false;
  registry.set(name, value);
  return true;
}
function getIcon(name) {
  return name ? registry.get(name) : void 0;
}
var SVG_NS = "http://www.w3.org/2000/svg";
function createIconSvg(doc) {
  const svg2 = doc.createElementNS(SVG_NS, "svg");
  svg2.setAttribute("aria-hidden", "true");
  return svg2;
}
function paintIcon(svg2, name) {
  const icon = getIcon(name);
  const d = icon?.d ?? "";
  const viewBox = icon?.viewBox ?? "0 0 20 20";
  const current = svg2.firstElementChild;
  if (svg2.getAttribute("viewBox") === viewBox && (icon ? svg2.childElementCount === 1 && current?.getAttribute("d") === d : !current))
    return Boolean(icon);
  svg2.setAttribute("viewBox", viewBox);
  svg2.replaceChildren();
  if (!icon) return false;
  const path = svg2.ownerDocument.createElementNS(SVG_NS, "path");
  path.setAttribute("d", d);
  svg2.append(path);
  return true;
}
function glyph(name, className = "glyph", hidden = false) {
  const found = getIcon(name);
  return lit.html`<svg
		class=${className}
		viewBox=${found?.viewBox ?? "0 0 20 20"}
		aria-hidden="true"
		?data-painted=${Boolean(found)}
		?hidden=${hidden}
	>${found ? lit.svg`<path d=${found.d}></path>` : ""}</svg>`;
}

exports.OfficeElement = OfficeElement;
exports.controlStyles = controlStyles;
exports.createIconSvg = createIconSvg;
exports.flag = flag;
exports.getIcon = getIcon;
exports.glyph = glyph;
exports.paintIcon = paintIcon;
exports.registerIcon = registerIcon;
exports.triState = triState;
exports.valueOn = valueOn;
exports.withTokens = withTokens;
