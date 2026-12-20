import { useState, useLayoutEffect, useSyncExternalStore } from 'react';

// src/bindings/follow/react.ts
var resolve = (target) => target && "current" in target ? target.current : target;
function useFollow(create, target, beforeFollow) {
  let [controller] = useState(create);
  useLayoutEffect(() => {
    beforeFollow?.(controller), controller.follow(resolve(target));
  }), useLayoutEffect(() => () => controller.release(), [controller]);
  let state = useSyncExternalStore(
    controller.subscribe,
    controller.getSnapshot,
    controller.getSnapshot
  );
  return { controller, state };
}

export { useFollow };
