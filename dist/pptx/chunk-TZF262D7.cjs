'use strict';

// src/early-properties.ts
var held = /* @__PURE__ */ new WeakMap();
var upgrading = /* @__PURE__ */ new WeakSet();
var accessors = /* @__PURE__ */ new WeakSet();
var settersOf = /* @__PURE__ */ new WeakMap();
function classSetters(element) {
  const start = Object.getPrototypeOf(element);
  let names = settersOf.get(start);
  if (names) return names;
  const platform = element.ownerDocument.defaultView?.HTMLElement.prototype;
  const found = /* @__PURE__ */ new Set();
  for (let proto = start; proto && proto !== platform; proto = Object.getPrototypeOf(proto))
    for (const name of Object.getOwnPropertyNames(proto))
      if (Object.getOwnPropertyDescriptor(proto, name)?.set) found.add(name);
  names = found;
  settersOf.set(start, names);
  return names;
}
function removeAccessor(element, name) {
  const own = Object.getOwnPropertyDescriptor(element, name);
  if (own?.get && accessors.has(own.get))
    delete element[name];
}
function holdEarlyProperties(element) {
  if (held.has(element)) return;
  const setters = classSetters(element);
  const names = Object.keys(element).filter((name) => setters.has(name));
  if (!names.length) return;
  const target = element;
  const proto = Object.getPrototypeOf(element);
  const values = /* @__PURE__ */ new Map();
  for (const name of names) {
    values.set(name, target[name]);
    delete target[name];
    const get = () => Reflect.get(proto, name, element);
    accessors.add(get);
    Object.defineProperty(element, name, {
      configurable: true,
      get,
      set(value) {
        if (!upgrading.has(element)) {
          values.delete(name);
          removeAccessor(element, name);
        }
        Reflect.set(proto, name, value, element);
      }
    });
  }
  const attributes = new Map([...element.attributes].map((a) => [a.name, a.value]));
  held.set(element, { values, attributes });
  queueMicrotask(() => releaseEarlyProperties(element));
}
function releaseEarlyProperties(element) {
  const entry = held.get(element);
  if (!entry) return;
  held.delete(element);
  for (const name of entry.values.keys()) removeAccessor(element, name);
  const target = element;
  for (const [name, value] of entry.values) {
    try {
      target[name] = value;
    } catch (error) {
      queueMicrotask(() => {
        throw error;
      });
    }
  }
}
var adopting = /* @__PURE__ */ new WeakSet();
function adoptEarlyProperties(ctor) {
  const proto = ctor.prototype;
  if (adopting.has(proto)) return;
  adopting.add(proto);
  const { connectedCallback: connected, attributeChangedCallback: changed } = proto;
  Object.defineProperty(proto, "connectedCallback", {
    configurable: true,
    writable: true,
    value() {
      holdEarlyProperties(this);
      releaseEarlyProperties(this);
      connected?.call(this);
    }
  });
  if (!changed) return;
  Object.defineProperty(proto, "attributeChangedCallback", {
    configurable: true,
    writable: true,
    value(name, old, value) {
      holdEarlyProperties(this);
      const entry = held.get(this);
      if (!entry || old !== null || entry.attributes.get(name) !== value)
        return changed.call(this, name, old, value);
      entry.attributes.delete(name);
      const outer = upgrading.has(this);
      upgrading.add(this);
      try {
        changed.call(this, name, old, value);
      } finally {
        if (!outer) upgrading.delete(this);
      }
    }
  });
}

// src/registry.ts
var CONTRACT_REVISION = 1;
var CONTRACT_KEY = /* @__PURE__ */ Symbol.for("office-ui.web-control-contract");
function assertContract(registry, tag) {
  const revision = registry.get(tag)?.[CONTRACT_KEY];
  if (revision !== void 0 && revision !== CONTRACT_REVISION) {
    throw new Error(
      `Incompatible ${tag} contract (${revision}; expected ${CONTRACT_REVISION}). Load one version of ooxml-ui per window.`
    );
  }
}
function defineOnce(registry, tag, make) {
  assertContract(registry, tag);
  if (registry.get(tag)) return;
  defineElement(registry, tag, make());
}
function defineElement(registry, tag, ctor) {
  markContract(ctor);
  adoptEarlyProperties(ctor);
  registry.define(tag, ctor);
}
function markContract(ctor) {
  Object.defineProperty(ctor, CONTRACT_KEY, { value: CONTRACT_REVISION });
}
function browserRegistry() {
  return typeof window === "undefined" ? void 0 : window.customElements;
}
function definer(tag, make, requires = []) {
  const define = (registry = browserRegistry()) => {
    if (!registry) return;
    for (const dependency of requires) dependency(registry);
    defineOnce(registry, tag, make);
  };
  return Object.assign(define, { tag });
}
function emit(host, type, detail, cancelable = false) {
  return host.dispatchEvent(
    new CustomEvent(type, { detail, bubbles: true, composed: true, cancelable })
  );
}
function present(value) {
  return value === "" || Boolean(value);
}

exports.CONTRACT_REVISION = CONTRACT_REVISION;
exports.assertContract = assertContract;
exports.defineElement = defineElement;
exports.defineOnce = defineOnce;
exports.definer = definer;
exports.emit = emit;
exports.holdEarlyProperties = holdEarlyProperties;
exports.markContract = markContract;
exports.present = present;
