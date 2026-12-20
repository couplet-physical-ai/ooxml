// src/bindings/handle.ts
function handleKeys(spec) {
  return Object.keys(spec);
}
function descriptor(key, member, target, options) {
  let message = options.message ?? "Editor is not mounted", required = (self) => {
    let current = target(self);
    if (!current) throw new Error(message);
    return current;
  }, invoke = (current, args) => current[key](...args);
  return typeof member == "object" ? {
    // Read on every access, never cached: `dirty` follows the element. A binding whose own
    // member throws (a lazy handle torn down underneath) reads the fallback too.
    get() {
      let current = target(this);
      if (!current) return member.fallback;
      try {
        return current[key];
      } catch {
        return member.fallback;
      }
    },
    enumerable: true,
    configurable: true
  } : member === "get" ? {
    get() {
      return options.lenientGetters ? target(this)?.[key] : required(this)[key];
    },
    enumerable: true,
    configurable: true
  } : { value: member === "async" ? async function(...args) {
    return invoke(required(this), args);
  } : member === "optional-call" ? function(...args) {
    let current = target(this);
    return current ? invoke(current, args) : void 0;
  } : function(...args) {
    return invoke(required(this), args);
  }, enumerable: true, configurable: true, writable: true };
}
function deferredHandle(spec, current, options = {}) {
  let handle = {}, target = () => current();
  for (let key of handleKeys(spec))
    Object.defineProperty(handle, key, descriptor(key, spec[key], target, options));
  return handle;
}
function installHandle(prototype, spec, current, options = {}) {
  let target = (self) => current(self);
  for (let key of handleKeys(spec))
    Object.defineProperty(prototype, key, descriptor(key, spec[key], target, options));
}

// src/bindings/equality.ts
function sameList(a, b) {
  if (a === b) return true;
  let left = a ?? [], right = b ?? [];
  return left.length === right.length && left.every((item, index) => item === right[index]);
}
function shallowEqual(a, b) {
  if (a === b) return true;
  let left = { ...a }, right = { ...b }, keys = Object.keys(left);
  return keys.length === Object.keys(right).length && keys.every((key) => left[key] === right[key]);
}

// src/bindings/state.ts
var defaultSame = (a, b) => Object.is(a, b) || typeof a == "object" && typeof b == "object" && a !== null && b !== null && shallowEqual(a, b);
function createStateStore(spec) {
  let same = spec.same ?? defaultSame, listeners = /* @__PURE__ */ new Set(), element, attached = false, cached, notified = null, stop, getSnapshot = () => {
    if (!attached) return null;
    let fresh = spec.read(element);
    return (!cached || !same(cached.value, fresh)) && (cached = { value: fresh }), cached.value;
  }, notify = () => {
    let current = getSnapshot();
    if (!Object.is(current, notified)) {
      notified = current;
      for (let listener of [...listeners]) listener();
    }
  }, detach = () => {
    stop?.(), stop = void 0, attached = false, element = void 0, cached = void 0, notify();
  };
  return {
    subscribe(onChange) {
      return listeners.add(onChange), () => {
        listeners.delete(onChange);
      };
    },
    getSnapshot,
    attach(next) {
      attached && detach(), element = next, attached = true;
      let target = next, names = spec.events ?? [];
      for (let name of names) target.addEventListener(name, notify);
      let external = spec.subscribe?.(next, notify);
      stop = () => {
        for (let name of names) target.removeEventListener(name, notify);
        external?.();
      }, notify();
    },
    detach() {
      attached && detach();
    }
  };
}
function followStore(store, set) {
  return set(store.getSnapshot()), store.subscribe(() => set(store.getSnapshot()));
}
var BINDING_STATE = /* @__PURE__ */ Symbol.for("ooxml-ui.binding-state");
function attachState(handle, store) {
  return Object.defineProperty(handle, BINDING_STATE, { value: store, configurable: true }), handle;
}
function stateOf(handle) {
  if (!(handle === null || typeof handle != "object" && typeof handle != "function"))
    try {
      return handle[BINDING_STATE];
    } catch {
      return;
    }
}

// src/bindings/controller.ts
var bindingElement = (binding) => {
  try {
    return binding.element;
  } catch {
    return;
  }
};
function createBindingController(config) {
  let binding, spec = config.contract?.state, store = spec ? createStateStore(spec) : void 0, state = store ?? { subscribe: () => () => {
  }, getSnapshot: () => null }, handle = attachState(
    deferredHandle(
      config.handle,
      config.current ?? (() => binding),
      config.handleOptions
    ),
    state
  ), elementOf = config.element ?? bindingElement, controller = {
    handle,
    state,
    get binding() {
      return binding;
    },
    mount(host, options) {
      controller.destroy();
      let mounted = config.mount(host, options);
      binding = mounted, config.onBinding?.(mounted);
      let element = elementOf(mounted);
      if (store && element && store.attach(element), config.contract?.lifecycle?.onReady === "mount") {
        let onReady = options?.onReady;
        typeof onReady == "function" && onReady(handle);
      }
      return mounted;
    },
    update(options) {
      binding?.update(options);
    },
    destroy() {
      let mounted = binding;
      mounted && (binding = void 0, config.onBinding?.(void 0), store?.detach(), mounted.destroy());
    }
  };
  return controller;
}

export { BINDING_STATE, attachState, createBindingController, createStateStore, deferredHandle, followStore, handleKeys, installHandle, sameList, shallowEqual, stateOf };
