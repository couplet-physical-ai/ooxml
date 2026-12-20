import { OFFICE_DEFAULTS_KEY, createDefaultsMerger, NO_DEFAULTS, liveDefaults } from '../../chunk-KCTSEOOP.js';
import '../../chunk-CACA5GSB.js';
import { defineComponent, inject, provide, computed, toValue } from 'vue';

var KEY = OFFICE_DEFAULTS_KEY, none = () => computed(() => NO_DEFAULTS);
function provideOfficeDefaults(defaults) {
  let outer = inject(KEY, none, true), merge = createDefaultsMerger();
  provide(
    KEY,
    computed(() => merge(outer.value, toValue(defaults)))
  );
}
function useOfficeDefaults() {
  return inject(KEY, none, true);
}
var OfficeDefaultsProvider = defineComponent({
  name: "OfficeDefaultsProvider",
  props: {
    theme: String,
    themeColors: Object,
    locale: String
  },
  setup(props, { slots }) {
    return provideOfficeDefaults(() => ({
      theme: props.theme,
      themeColors: props.themeColors,
      locale: props.locale
    })), () => slots.default?.();
  }
});
function withOfficeDefaults(component, rules) {
  let { setup } = component;
  if (!setup) throw new TypeError("withOfficeDefaults needs a component with setup().");
  return { ...component, setup: (props, context) => {
    let defaults = inject(KEY, void 0);
    return setup(defaults ? liveDefaults(props, () => defaults.value, rules) : props, context);
  } };
}

export { OfficeDefaultsProvider, provideOfficeDefaults, useOfficeDefaults, withOfficeDefaults };
