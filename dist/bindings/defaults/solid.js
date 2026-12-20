import { OFFICE_DEFAULT_RULES, createDefaultsMerger, NO_DEFAULTS, liveDefaults, sharedContext } from '../../chunk-KCTSEOOP.js';
import '../../chunk-CACA5GSB.js';
import { createMemo, createComponent, useContext, mergeProps, createContext } from 'solid-js';

var none = () => NO_DEFAULTS, context = () => sharedContext(createContext, () => createContext());
function OfficeDefaultsProvider(props) {
  let outer = useOfficeDefaults(), merge = createDefaultsMerger(), value = createMemo(
    () => merge(outer(), {
      theme: props.theme,
      themeColors: props.themeColors,
      locale: props.locale
    })
  );
  return createComponent(context().Provider, {
    value,
    get children() {
      return props.children;
    }
  });
}
function useOfficeDefaults() {
  return useContext(context()) ?? none;
}
function withOfficeDefaults(component, rules = OFFICE_DEFAULT_RULES) {
  return (props) => {
    let defaults = useContext(context());
    if (!defaults) return component(props);
    let live = liveDefaults(props, defaults, rules), filled = Object.defineProperties(
      {},
      Object.fromEntries(
        Object.keys(rules).map((name) => [name, { enumerable: true, get: () => live[name] }])
      )
    );
    return component(mergeProps(props, filled));
  };
}

export { OfficeDefaultsProvider, useOfficeDefaults, withOfficeDefaults };
