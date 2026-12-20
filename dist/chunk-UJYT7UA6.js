import { shallowRef, watch, toValue, onScopeDispose } from 'vue';

// src/bindings/follow/vue.ts
function useFollow(controller, target) {
  let state = shallowRef(controller.getSnapshot()), stop = controller.subscribe(() => state.value = controller.getSnapshot());
  return watch(
    () => toValue(target),
    (next) => controller.follow(next),
    { immediate: true, flush: "post" }
  ), onScopeDispose(() => {
    stop(), controller.release();
  }), state;
}

export { useFollow };
