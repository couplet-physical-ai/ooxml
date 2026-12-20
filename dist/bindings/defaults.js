import { sharedContext, NO_DEFAULTS, createDefaultsMerger, OFFICE_DEFAULTS_KEY } from '../chunk-KCTSEOOP.js';
export { NO_DEFAULTS, OFFICE_DEFAULT_RULES, createDefaultsMerger, liveDefaults, mergeDefaults, resolveDefaults } from '../chunk-KCTSEOOP.js';
import '../chunk-CACA5GSB.js';

// src/bindings/defaults/native.ts
var reader = (source) => typeof source == "function" ? source : () => source, none = () => NO_DEFAULTS;
function angularDefaults(angular) {
  let { InjectionToken, inject, computed } = angular, token = sharedContext(
    InjectionToken,
    () => new InjectionToken("ooxml-ui.office-defaults")
  );
  return {
    provideOfficeDefaults: (source) => ({
      provide: token,
      useFactory: () => {
        let outer = inject(token, { optional: true, skipSelf: true }) ?? none, merge = createDefaultsMerger(), own = reader(source);
        return computed(() => merge(outer(), own()));
      }
    }),
    injectOfficeDefaults: () => inject(token, { optional: true }) ?? none
  };
}
function svelteDefaults({ getContext, setContext }) {
  let current = () => getContext(OFFICE_DEFAULTS_KEY) ?? none;
  return {
    setOfficeDefaults(source) {
      let outer = current(), merge = createDefaultsMerger(), own = reader(source);
      setContext(OFFICE_DEFAULTS_KEY, () => merge(outer(), own()));
    },
    getOfficeDefaults: current
  };
}

export { angularDefaults, svelteDefaults };
