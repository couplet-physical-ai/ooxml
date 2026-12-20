// src/bindings/state.ts
var BINDING_STATE = /* @__PURE__ */ Symbol.for("ooxml-ui.binding-state");
function stateOf(handle) {
  if (!(handle === null || typeof handle != "object" && typeof handle != "function"))
    try {
      return handle[BINDING_STATE];
    } catch {
      return;
    }
}

// src/bindings/follow/index.ts
var isElement = (value) => typeof value.addEventListener == "function";
function handleOf(target) {
  if (stateOf(target)) return target;
  let inner = target.handle;
  return typeof inner == "object" && inner !== null ? inner : target;
}
function elementOf(target) {
  if (!(typeof target != "object" || target === null)) {
    if (isElement(target)) return target;
    try {
      return handleOf(target).element ?? void 0;
    } catch {
      return;
    }
  }
}
function createElementFollower(changed) {
  let target, element, stop, sync = () => {
    let next = elementOf(target);
    next !== element && (element = next, changed(next));
  };
  return {
    get element() {
      return element;
    },
    follow(next) {
      next !== target && (stop?.(), target = next, stop = typeof next == "object" && next !== null ? stateOf(handleOf(next))?.subscribe(sync) : void 0), sync();
    }
  };
}

export { createElementFollower };
