import { lifecycleOptionNames, pickProps, lifecycleEmitName, lifecycleRules } from './chunk-BBPZZE7Q.js';

// src/bindings/contract.ts
var eventArgs = {
  /** The unwrapped detail (the default). */
  detail: (event) => [event.detail],
  /** The event itself, for cancelable events (`file-command`: call `preventDefault()`). */
  event: (event) => [event],
  /** `(detail, event)`: the detail, plus the event to cancel (`teams-open-file`). */
  detailAndEvent: (event) => [event.detail, event],
  /** `(readOnly, detail)` for `readonly-change`. */
  readOnly: (event) => [
    event.detail.readOnly,
    event.detail
  ],
  /** One field of the detail (`dirty-change` carries `{ dirty }`). */
  field: (name) => (event) => [event.detail[name]]
}, readOnlyChange = {
  option: "onReadOnlyChange",
  args: eventArgs.readOnly,
  model: {
    prop: "readOnly",
    value: (_readOnly, detail) => detail.hostReadOnly
  }
};
function eventNames(contract) {
  return Object.keys(contract.events);
}
function optionNames(contract) {
  return [
    ...Object.values(contract.events).map((rule) => rule.option),
    ...lifecycleOptionNames(contract)
  ];
}
var svelteHandlerName = (option) => option.toLowerCase(), angularOutputName = (option) => option.charAt(2).toLowerCase() + option.slice(3);
function eventOptions(contract, handlers) {
  let from = handlers, options = {};
  for (let [name, rule] of Object.entries(contract.events)) options[rule.option] = from[name];
  return options;
}
function handlerOptions(contract, source, nameOf = (option) => option, extra = []) {
  let from = source, options = {};
  for (let option of [...optionNames(contract), ...extra]) options[option] = from[nameOf(option)];
  return options;
}
function contractOptions(contract, source, nameOf, extra) {
  return {
    ...pickProps(contract, source),
    ...handlerOptions(contract, source, nameOf, extra)
  };
}
function angularOutputs(contract, component, extra = [], overrides = {}) {
  let self = component, output = (name) => self[name], options = {};
  for (let rule of Object.values(contract.events)) {
    let model = rule.model;
    options[rule.option] = model ? (...args) => {
      let value = model.value(...args);
      value !== self[model.prop] && output(`${model.prop}Change`)?.emit(value);
    } : (value) => output(angularOutputName(rule.option))?.emit(value);
  }
  for (let option of [...lifecycleOptionNames(contract), ...extra])
    options[option] = (value) => output(lifecycleEmitName(option))?.emit(value);
  return { ...options, ...overrides };
}

// src/bindings/tracker.ts
function createPropTracker() {
  let sent = /* @__PURE__ */ new Map();
  return Object.assign((key, value, same = Object.is) => sent.has(key) && same(sent.get(key), value) ? false : (sent.set(key, value), true), {
    seed: (key, value) => {
      sent.set(key, value);
    },
    sent: (key) => sent.get(key)
  });
}

// src/bindings/bind-element.ts
function listen(element, subscriptions, handlers, onEvent) {
  let active = subscriptions.map(({ event: name, option, args }) => {
    let listener = (event) => {
      let custom = event;
      onEvent?.(name, custom);
      let handler = handlers()[option];
      typeof handler == "function" && handler(...args?.(custom) ?? [custom.detail]);
    };
    return element.addEventListener(name, listener), { name, listener };
  });
  return (names) => {
    let only = names && new Set(names);
    active = active.filter(({ name, listener }) => only && !only.has(name) ? true : (element.removeEventListener(name, listener), false));
  };
}
var listenEvents = (element, events, handlers, onEvent) => listen(
  element,
  Object.entries(events).map(([event, { option, args }]) => ({ event, option, args })),
  handlers,
  onEvent
), listenLifecycle = (element, contract, handlers) => listen(
  element,
  lifecycleRules(contract).map(([option, { event, args }]) => ({ event, option, args })),
  handlers
);
function bindElement(element, contract, handlers, options = {}) {
  let tracker = createPropTracker(), rules = Object.entries(contract.props);
  for (let [key, rule] of rules) "initial" in rule && tracker.seed(key, rule.initial);
  let unlistenEvents = listenEvents(element, contract.events, handlers, options.onEvent), unlistenLifecycle = listenLifecycle(element, contract, handlers);
  return {
    update(next) {
      let values = next;
      for (let [key, rule] of rules) {
        if (rule.forward === "manual") continue;
        let raw = values[key];
        if (rule.forward === "defined" && raw === void 0) continue;
        let value = raw === void 0 && rule.fallback !== void 0 ? rule.fallback : raw;
        rule.forward !== "always" && !tracker(key, value, rule.same) || (rule.apply ? rule.apply(element, value) : element[key] = value);
      }
    },
    sent: (key) => tracker.sent(key),
    unlisten: (names) => {
      let list = names ? [...names] : void 0;
      unlistenEvents(list), unlistenLifecycle(list);
    }
  };
}
var tokens = (value) => value?.split(/\s+/u).filter(Boolean) ?? [];
function syncClassName(element, previous, next) {
  previous !== next && (element.classList.remove(...tokens(previous)), element.classList.add(...tokens(next)));
}

// src/bindings/src-loader.ts
function nameFromUrl(url) {
  let last = url.split(/[?#]/u)[0]?.split("/").pop();
  if (last)
    try {
      return decodeURIComponent(last);
    } catch {
      return last;
    }
}
function createSrcLoader(load, report) {
  let generation = 0, controller, cancel = () => {
    generation++, controller?.abort(), controller = void 0;
  };
  return {
    cancel,
    fetch(url, fileName) {
      cancel();
      let current = generation, signal = typeof AbortController > "u" ? void 0 : new AbortController();
      controller = signal;
      let live = () => current === generation;
      Promise.resolve().then(() => fetch(url, signal ? { signal: signal.signal } : void 0)).then(async (response) => {
        if (!response.ok) throw new Error(`Could not fetch ${url}: HTTP ${response.status}`);
        return new Uint8Array(await response.arrayBuffer());
      }).then((bytes) => live() ? load(bytes, fileName ?? nameFromUrl(url)) : void 0).catch((error) => {
        live() && report(error);
      });
    }
  };
}

export { angularOutputName, angularOutputs, bindElement, contractOptions, createPropTracker, createSrcLoader, eventArgs, eventNames, eventOptions, handlerOptions, listenEvents, listenLifecycle, nameFromUrl, optionNames, readOnlyChange, svelteHandlerName, syncClassName };
