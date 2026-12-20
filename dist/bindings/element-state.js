import { followStore, stateOf, createStateStore } from 'ooxml-ui/bindings';

// src/bindings/element-state.ts

// src/bindings/handlers-within.ts
var isHandlerOption = (name) => /^on[A-Z]/u.test(name);
function handlersWithin(within) {
  let wrappers = /* @__PURE__ */ new WeakMap(), wrap = (callback) => {
    let wrapper = wrappers.get(callback);
    return wrapper || (wrapper = (...args) => within(() => callback(...args)), wrappers.set(callback, wrapper)), wrapper;
  };
  return (options, isHandler = isHandlerOption) => Object.fromEntries(
    Object.entries(options).map(([name, value]) => [
      name,
      typeof value == "function" && isHandler(name) ? wrap(value) : value
    ])
  );
}

// src/bindings/element-state.ts
function readableState(store, within = (call) => call()) {
  return { subscribe: (run) => followStore(store, (snapshot) => within(() => run(snapshot))) };
}
function handleState(current) {
  return {
    subscribe: (onChange) => stateOf(current())?.subscribe(onChange) ?? (() => {
    }),
    getSnapshot: () => stateOf(current())?.getSnapshot() ?? null
  };
}
function createElementState(element, spec) {
  let store = createStateStore(spec);
  return store.attach(element), {
    get current() {
      return store.getSnapshot();
    },
    getSnapshot: store.getSnapshot,
    store: { subscribe: store.subscribe, getSnapshot: store.getSnapshot },
    subscribe: (run) => followStore(store, run),
    dispose: () => store.detach()
  };
}

export { createElementState, handleState, handlersWithin, readableState };
