import { propKeys, angularOutputs } from 'ooxml-ui/bindings';

// src/bindings/angular.ts
function signalInputs(contract, component) {
  let from = component, picked = {};
  for (let key of propKeys(contract)) {
    let field = from[key];
    picked[key] = typeof field == "function" ? field() : field;
  }
  return picked;
}
function signalInputDecorator(input) {
  return () => legacyOnly(input({ isSignal: true }));
}
function signalOutputDecorator(output) {
  return (alias) => legacyOnly(alias === void 0 ? output() : output(alias));
}
var legacyOnly = (decorator) => (target, key) => {
  isStandardDecoratorContext(key) || decorator(target, key);
}, isStandardDecoratorContext = (value) => typeof value == "object" && value !== null && "kind" in value, isModel = (value) => typeof value == "function" && typeof value.set == "function";
function angularSignalOptions(contract, component, extra = [], overrides = {}) {
  let self = component, props = signalInputs(contract, component), view = new Proxy(self, {
    get(target, key) {
      if (typeof key != "string") return Reflect.get(target, key);
      if (key in target && key in props) {
        let field = target[key];
        return typeof field == "function" ? field() : field;
      }
      if (!(key in target) && key.endsWith("Change")) {
        let model = target[key.slice(0, -6)];
        if (isModel(model)) return { emit: (value) => model.set(value) };
      }
      return target[key];
    }
  });
  return { ...props, ...angularOutputs(contract, view, extra, overrides) };
}

export { angularSignalOptions, signalInputDecorator, signalInputs, signalOutputDecorator };
