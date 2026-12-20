'use strict';

// src/pptx/render/controller/controller.ts
function createControllerStore(initial) {
  let snapshot = initial;
  const listeners = /* @__PURE__ */ new Set();
  const set = (next) => {
    if (Object.is(next, snapshot)) {
      return;
    }
    snapshot = next;
    for (const listener of [...listeners]) {
      listener();
    }
  };
  return {
    getSnapshot: () => snapshot,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    set,
    update: (recipe) => set(recipe(snapshot))
  };
}

// src/pptx/render/controller/ai-assistant.ts
var HANDLE_TAG = "PptxAiAssistant";
var handlePrototype = Object.freeze(
  Object.create(null, { [Symbol.toStringTag]: { value: HANDLE_TAG } })
);
var warned = /* @__PURE__ */ new WeakSet();
function createAiAssistantRegistry({
  owner
}) {
  const assistants = /* @__PURE__ */ new WeakMap();
  return Object.freeze({
    register(config, panel) {
      const handle = Object.freeze(Object.create(handlePrototype));
      assistants.set(handle, Object.freeze({ config, panel }));
      return handle;
    },
    resolve(value, options = {}) {
      if (value === void 0 || value === null) {
        return void 0;
      }
      const entry = assistants.get(value);
      if (entry) {
        return entry;
      }
      if (isHandleShaped(value) && (options.development ?? isDevelopment())) {
        warnOnce(value, unreadableHandleMessage(owner), options.warn);
      }
      return { config: value, panel: void 0 };
    }
  });
}
function isHandleShaped(value) {
  return typeof value === "object" && value !== null && Object.prototype.toString.call(value) === `[object ${HANDLE_TAG}]`;
}
function unreadableHandleMessage(owner) {
  return `[pptx-viewer] The \`ai\` value is a createAiAssistant handle that ${owner}/ai did not create: it comes from another binding, or from another copy of the package (a second install, or the ESM and CommonJS builds mixed). ${owner} treats it as a plain config, and the assistant shows its error state. Create the handle with createAiAssistant from ${owner}/ai, loaded from the same copy of the package as the viewer.`;
}
function warnOnce(value, message, warn) {
  if (warned.has(value)) {
    return;
  }
  warned.add(value);
  (warn ?? console.warn)(message);
}
function isDevelopment() {
  try {
    return process.env.NODE_ENV !== "production";
  } catch {
    return false;
  }
}

exports.createAiAssistantRegistry = createAiAssistantRegistry;
exports.createControllerStore = createControllerStore;
