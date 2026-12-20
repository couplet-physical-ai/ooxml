import { createSignal, createEffect, untrack, onCleanup } from 'solid-js';

// src/bindings/follow/solid.ts
function createFollow(controller, target) {
  let [state, setState] = createSignal(controller.getSnapshot()), stop = controller.subscribe(() => setState(() => controller.getSnapshot()));
  return createEffect(() => {
    let next = target();
    untrack(() => controller.follow(next));
  }), onCleanup(() => {
    stop(), controller.release();
  }), state;
}

export { createFollow };
