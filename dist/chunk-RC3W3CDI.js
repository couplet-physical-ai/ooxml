import { TOUCH, tok, OFFICE_TOKENS } from './chunk-O2P4IQXC.js';
import { unsafeCSS, LitElement } from 'lit';

// src/early-properties.ts
var held = /* @__PURE__ */ new WeakMap(), upgrading = /* @__PURE__ */ new WeakSet(), accessors = /* @__PURE__ */ new WeakSet(), settersOf = /* @__PURE__ */ new WeakMap();
function classSetters(element) {
  let start = Object.getPrototypeOf(element), names = settersOf.get(start);
  if (names) return names;
  let platform = element.ownerDocument.defaultView?.HTMLElement.prototype, found = /* @__PURE__ */ new Set();
  for (let proto = start; proto && proto !== platform; proto = Object.getPrototypeOf(proto))
    for (let name of Object.getOwnPropertyNames(proto))
      Object.getOwnPropertyDescriptor(proto, name)?.set && found.add(name);
  return names = found, settersOf.set(start, names), names;
}
function removeAccessor(element, name) {
  let own = Object.getOwnPropertyDescriptor(element, name);
  own?.get && accessors.has(own.get) && delete element[name];
}
function holdEarlyProperties(element) {
  if (held.has(element)) return;
  let setters = classSetters(element), names = Object.keys(element).filter((name) => setters.has(name));
  if (!names.length) return;
  let target = element, proto = Object.getPrototypeOf(element), values = /* @__PURE__ */ new Map();
  for (let name of names) {
    values.set(name, target[name]), delete target[name];
    let get = () => Reflect.get(proto, name, element);
    accessors.add(get), Object.defineProperty(element, name, {
      configurable: true,
      get,
      set(value) {
        upgrading.has(element) || (values.delete(name), removeAccessor(element, name)), Reflect.set(proto, name, value, element);
      }
    });
  }
  let attributes = new Map([...element.attributes].map((a) => [a.name, a.value]));
  held.set(element, { values, attributes }), queueMicrotask(() => releaseEarlyProperties(element));
}
function releaseEarlyProperties(element) {
  let entry = held.get(element);
  if (!entry) return;
  held.delete(element);
  for (let name of entry.values.keys()) removeAccessor(element, name);
  let target = element;
  for (let [name, value] of entry.values)
    try {
      target[name] = value;
    } catch (error) {
      queueMicrotask(() => {
        throw error;
      });
    }
}
var adopting = /* @__PURE__ */ new WeakSet();
function adoptEarlyProperties(ctor) {
  let proto = ctor.prototype;
  if (adopting.has(proto)) return;
  adopting.add(proto);
  let { connectedCallback: connected, attributeChangedCallback: changed } = proto;
  Object.defineProperty(proto, "connectedCallback", {
    configurable: true,
    writable: true,
    value() {
      holdEarlyProperties(this), releaseEarlyProperties(this), connected?.call(this);
    }
  }), changed && Object.defineProperty(proto, "attributeChangedCallback", {
    configurable: true,
    writable: true,
    value(name, old, value) {
      holdEarlyProperties(this);
      let entry = held.get(this);
      if (!entry || old !== null || entry.attributes.get(name) !== value)
        return changed.call(this, name, old, value);
      entry.attributes.delete(name);
      let outer = upgrading.has(this);
      upgrading.add(this);
      try {
        changed.call(this, name, old, value);
      } finally {
        outer || upgrading.delete(this);
      }
    }
  });
}

// src/registry.ts
var CONTRACT_REVISION = 1, CONTRACT_KEY = /* @__PURE__ */ Symbol.for("office-ui.web-control-contract");
function assertContract(registry, tag) {
  let revision = registry.get(tag)?.[CONTRACT_KEY];
  if (revision !== void 0 && revision !== CONTRACT_REVISION)
    throw new Error(
      `Incompatible ${tag} contract (${revision}; expected ${CONTRACT_REVISION}). Load one version of ooxml-ui per window.`
    );
}
function defineOnce(registry, tag, make) {
  assertContract(registry, tag), !registry.get(tag) && defineElement(registry, tag, make());
}
function defineElement(registry, tag, ctor) {
  markContract(ctor), adoptEarlyProperties(ctor), registry.define(tag, ctor);
}
function markContract(ctor) {
  Object.defineProperty(ctor, CONTRACT_KEY, { value: CONTRACT_REVISION });
}
function browserRegistry() {
  return typeof window > "u" ? void 0 : window.customElements;
}
function definer(tag, make, requires = []) {
  return Object.assign((registry = browserRegistry()) => {
    if (registry) {
      for (let dependency of requires) dependency(registry);
      defineOnce(registry, tag, make);
    }
  }, { tag });
}
function emit(host, type, detail, cancelable = false) {
  return host.dispatchEvent(
    new CustomEvent(type, { detail, bubbles: true, composed: true, cancelable })
  );
}
function present(value) {
  return value === "" || !!value;
}

// src/styles.ts
var COMMON_CONTROL_CSS = `
:host([hidden]) { display: none !important; }
@media ${TOUCH} {
	:host { --office-target-size: ${tok("--office-target-size-touch")}; }
}
@media (forced-colors: active) {
	:host(:focus-visible), :focus-visible { outline: ${tok("--office-focus-width")} solid Highlight; outline-offset: ${tok("--office-focus-offset")}; }
}
`;

// src/base.ts
function withTokens(css) {
  return css.replace(
    /var\((--office-[\w-]+)\)/g,
    (whole, name) => name in OFFICE_TOKENS ? `var(${name}, ${OFFICE_TOKENS[name]})` : whole
  );
}
var controlStyles = (...sheets) => [
  unsafeCSS(COMMON_CONTROL_CSS),
  ...sheets.map((sheet) => unsafeCSS(withTokens(sheet)))
], flag = {
  type: Boolean,
  reflect: true,
  converter: {
    fromAttribute: (value) => value !== null,
    toAttribute: (value) => present(value) ? "" : null
  }
}, readFlag = {
  type: Boolean,
  converter: {
    fromAttribute: (value) => value !== null && value !== "false"
  }
}, triState = {
  reflect: true,
  converter: {
    fromAttribute: (value) => value === null ? void 0 : value !== "false",
    toAttribute: (value) => value === void 0 ? null : String(value)
  }
}, valueOn = {
  type: String,
  converter: { fromAttribute: (value) => value ?? "on" }
}, OfficeElement = class extends LitElement {
  static syncUpdates = true;
  _rendering;
  _ready;
  constructor() {
    super(), holdEarlyProperties(this), this.renderRoot = this.createRenderRoot(), this._ready = true, this.constructor.syncUpdates && queueMicrotask(() => {
      this.isConnected && this.ensureRendered();
    });
  }
  /**
   * Render now if the element has never rendered; a no-op afterwards or while rendering. A
   * disconnected element may be rendered here from inside a constructor (a subclass reading
   * `shadowRoot`), and a constructor may not add host attributes, so while it renders its host
   * writes are queued and applied before the next write or update, or on connection.
   */
  ensureRendered() {
    if (!(!this._ready || this._rendering || this.hasUpdated || !this.isUpdatePending || !this.constructor.syncUpdates)) {
      this._deferring = !this.isConnected, this._detachedRender ||= this._deferring;
      try {
        this.performUpdate();
      } finally {
        this._deferring = false;
      }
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
    this._deferring ? (this._queue ??= []).push(write) : (this.flushHost(), write());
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
    if (!this._deferring)
      return this.flushHost(), super.toggleAttribute(name, force);
    let on = force ?? !this.hasAttribute(name);
    return this.hostWrite(() => super.toggleAttribute(name, on)), on;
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
    let quiet = { ...options, reflect: false };
    super.createProperty(name, { ...quiet, noAccessor: true });
    let store = Symbol(String(name)), attribute = typeof options.attribute == "string" ? options.attribute : String(name).toLowerCase(), isFlag = options.converter === flag.converter;
    Object.defineProperty(this.prototype, name, {
      configurable: true,
      enumerable: true,
      get() {
        return this[store];
      },
      set(value) {
        let old = this[store], next = isFlag ? present(value) : value;
        this[store] = next;
        let deferred = old === void 0;
        deferred || this.reflectAttribute(attribute, next, options), this.requestUpdate(name, old, deferred ? options : quiet);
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
    this.constructor.watched.includes(name) && this.requestUpdate();
  }
  /** Write a property's value to its attribute now, unless the attribute is where it came from. */
  reflectAttribute(attribute, value, options) {
    if (this.fromAttribute === attribute) return;
    let converter = options.converter, text = converter && typeof converter == "object" && converter.toAttribute ? converter.toAttribute(value, options.type) : options.type === Boolean ? value ? "" : null : value == null ? null : String(value);
    this.getAttribute(attribute) !== text && (text == null ? this.removeAttribute(attribute) : this.setAttribute(attribute, String(text)));
  }
  /** Dispatch a bubbling, composed event with `detail`. */
  fire(type, detail, cancelable = false) {
    return emit(this, type, detail, cancelable);
  }
  get immediate() {
    return this.constructor.syncUpdates;
  }
  connectedCallback() {
    this.flushHost(), super.connectedCallback(), this._detachedRender && (this._detachedRender = false, this.requestUpdate()), this.immediate && !this.hasUpdated && this.isUpdatePending && this.performUpdate();
  }
  performUpdate() {
    this._deferring || this.flushHost(), this._rendering = true;
    try {
      return super.performUpdate();
    } finally {
      this._rendering = false;
    }
  }
  requestUpdate(name, oldValue, options) {
    super.requestUpdate(name, oldValue, options), this._ready && this.immediate && this.hasUpdated && !this._rendering && this.isUpdatePending && this.performUpdate();
  }
};
function inheritedShadowRoot() {
  for (let proto = Object.getPrototypeOf(OfficeElement.prototype); proto; proto = Object.getPrototypeOf(proto)) {
    let getter = Object.getOwnPropertyDescriptor(proto, "shadowRoot")?.get;
    if (getter) return getter;
  }
}
Object.defineProperty(OfficeElement.prototype, "shadowRoot", {
  configurable: true,
  get() {
    return this.ensureRendered(), inheritedShadowRoot()?.call(this) ?? null;
  }
});

export { CONTRACT_REVISION, OfficeElement, controlStyles, defineOnce, definer, emit, flag, present, readFlag, triState, valueOn, withTokens };
