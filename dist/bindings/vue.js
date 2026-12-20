import { pickProps, lifecycleOptionNames, lifecycleEmitName } from '../chunk-BBPZZE7Q.js';
import { stateOf, followStore, createBindingController } from '../chunk-GNK4RELN.js';
import { shallowRef, watch, onScopeDispose, defineComponent, ref, onMounted, onBeforeUnmount, h } from 'vue';

function useBindingState(target) {
  let state = shallowRef(null), stop = () => {
  };
  return watch(
    () => stateOf(target.value),
    (store) => {
      stop(), stop = store ? followStore(store, (value) => state.value = value) : () => {
      }, store || (state.value = null);
    },
    { immediate: true, flush: "post" }
  ), onScopeDispose(() => stop()), state;
}

// src/bindings/vue.ts
function lifecycleCallbacks(contract) {
  let callbacks = {};
  for (let slot of lifecycleOptionNames(contract)) {
    let name = lifecycleEmitName(slot);
    name in contract.events || (callbacks[name] = slot);
  }
  return callbacks;
}
function vueEmits(contract, callbacks = {}) {
  let models = Object.values(contract.events).flatMap(
    (rule) => rule.model ? [`update:${rule.model.prop}`] : []
  ), names = [
    ...Object.keys(contract.events),
    ...models,
    ...Object.keys(lifecycleCallbacks(contract)),
    ...Object.keys(callbacks)
  ];
  return [...new Set(names)];
}
function vueEmitters(contract, props, emit, callbacks = {}) {
  let options = {};
  for (let [name, rule] of Object.entries(contract.events)) {
    let model = rule.model;
    options[rule.option] = (...args) => {
      if (emit(name, ...args), !model) return;
      let value = model.value(...args);
      value !== props[model.prop] && emit(`update:${model.prop}`, value);
    };
  }
  for (let [name, option] of Object.entries({ ...lifecycleCallbacks(contract), ...callbacks }))
    options[option] = (...args) => emit(name, ...args);
  return options;
}
function defineVueBinding(config) {
  let callbacks = config.callbacks ?? {}, keys = Object.keys(config.props), stateContract = config.state ?? config.contract;
  return defineComponent({
    name: config.name,
    props: config.props,
    emits: [...config.emits ?? vueEmits(config.contract, callbacks)],
    setup(props, { emit, expose }) {
      let values = props, host = ref(), binding = shallowRef(), controller = createBindingController({
        handle: config.handle,
        mount: config.mount,
        contract: stateContract,
        onBinding: (value) => binding.value = value,
        // One handle for the template ref and `onReady`, reading the reactive binding.
        current: () => binding.value,
        handleOptions: config.handleOptions ?? { lenientGetters: true },
        ...config.element ? { element: config.element } : {}
      }), options = () => config.options ? config.options(values, emit) : {
        ...pickProps(config.contract, values),
        ...vueEmitters(config.contract, values, emit, callbacks)
      };
      return onMounted(() => {
        controller.mount(host.value, options());
      }), watch(
        () => keys.map((key) => values[key]),
        () => controller.update(options())
      ), onBeforeUnmount(() => controller.destroy()), expose(controller.handle), () => h("div", { ref: host });
    }
  });
}

export { defineVueBinding, useBindingState, vueEmits, vueEmitters };
