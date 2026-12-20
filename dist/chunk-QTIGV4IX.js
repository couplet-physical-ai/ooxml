// src/bindings/follow/angular.ts
function injectFollow(angular, controller, target) {
  let state = angular.signal(controller.getSnapshot()), stop = controller.subscribe(() => state.set(controller.getSnapshot()));
  return angular.effect(() => {
    let next = target();
    angular.untracked(() => controller.follow(next));
  }), angular.inject(angular.DestroyRef).onDestroy(() => {
    stop(), controller.release();
  }), state.asReadonly();
}

export { injectFollow };
