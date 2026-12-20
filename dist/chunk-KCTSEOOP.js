import { shallowEqual } from './chunk-CACA5GSB.js';

// src/bindings/defaults/defaults.ts
var NO_DEFAULTS = Object.freeze({}), OFFICE_DEFAULTS_KEY = /* @__PURE__ */ Symbol.for("ooxml-ui.office-defaults"), definedOnly = (value) => Object.fromEntries(
  Object.entries(value).filter(([, entry]) => entry !== void 0)
);
function mergeDefaults(outer, own) {
  let merged = { ...outer, ...definedOnly(own) };
  return outer.themeColors && own.themeColors ? { ...merged, themeColors: { ...outer.themeColors, ...definedOnly(own.themeColors) } } : merged;
}
var sameDefaults = (a, b) => a.theme === b.theme && a.locale === b.locale && shallowEqual(a.themeColors, b.themeColors);
function createDefaultsMerger() {
  let last;
  return (outer, own) => {
    let next = mergeDefaults(outer, own);
    return (!last || !sameDefaults(last, next)) && (last = next), last;
  };
}
var OFFICE_DEFAULT_RULES = {
  theme: { from: "theme", rest: "auto" },
  themeColors: { from: "themeColors", rest: Object.freeze({}) },
  locale: { from: "locale", rest: "en" }
}, mappedValues = /* @__PURE__ */ new WeakMap();
function valueOf(rule, defaults) {
  let value = defaults[rule.from];
  if (value === void 0) return rule.rest;
  if (!rule.map) return value;
  if (typeof value != "object") return rule.map(value);
  let known = mappedValues.get(rule);
  return known || mappedValues.set(rule, known = /* @__PURE__ */ new WeakMap()), known.has(value) || known.set(value, rule.map(value)), known.get(value);
}
function resolveDefaults(props, defaults, rules = OFFICE_DEFAULT_RULES) {
  if (defaults === NO_DEFAULTS) return props;
  let resolved = { ...props };
  for (let [name, rule] of Object.entries(rules))
    resolved[name] === void 0 && (resolved[name] = valueOf(rule, defaults));
  return resolved;
}
function liveDefaults(props, defaults, rules = OFFICE_DEFAULT_RULES) {
  return new Proxy(props, {
    get(target, name, receiver) {
      let value = Reflect.get(target, name, receiver);
      return value !== void 0 || typeof name != "string" || !Object.hasOwn(rules, name) ? value : valueOf(rules[name], defaults());
    }
  });
}
function sharedContext(owner, create) {
  let page = globalThis, known = page[OFFICE_DEFAULTS_KEY] ??= /* @__PURE__ */ new WeakMap();
  return known.has(owner) || known.set(owner, create()), known.get(owner);
}

export { NO_DEFAULTS, OFFICE_DEFAULTS_KEY, OFFICE_DEFAULT_RULES, createDefaultsMerger, liveDefaults, mergeDefaults, resolveDefaults, sharedContext };
