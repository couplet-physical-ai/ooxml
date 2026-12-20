import { createBindingController, stateOf } from '../chunk-GNK4RELN.js';
import { forwardRef, useRef, useState, useEffect, useImperativeHandle, createElement, useLayoutEffect, useMemo, useSyncExternalStore } from 'react';

var defaultHost = (props) => ({
  className: props.className
});
function createReactBinding(config) {
  let toOptions = config.options ?? ((props) => props), hostProps = config.host ?? defaultHost, component = forwardRef(function(props, ref) {
    let host = useRef(null), latest = useRef(props);
    latest.current = props;
    let [controller] = useState(
      () => createBindingController({
        handle: config.handle,
        mount: config.mount,
        ...config.handleOptions ? { handleOptions: config.handleOptions } : {},
        ...config.contract ? { contract: config.contract } : {},
        ...config.element ? { element: config.element } : {}
      })
    );
    return useEffect(() => (controller.mount(host.current, toOptions(latest.current)), () => controller.destroy()), []), useEffect(() => {
      controller.update(toOptions(props));
    }, [props]), useImperativeHandle(ref, () => controller.handle, []), createElement("div", { ref: host, ...hostProps(props) });
  });
  return component.displayName = config.displayName, component;
}
function useBindingState(ref) {
  let [target, setTarget] = useState(null);
  useLayoutEffect(() => {
    let current = ref.current ?? null;
    current !== target && setTarget(() => current);
  });
  let store = useMemo(
    () => stateOf(target) ?? { subscribe: () => () => {
    }, getSnapshot: () => null },
    [target]
  );
  return useSyncExternalStore(store.subscribe, store.getSnapshot, () => null);
}

export { createReactBinding, useBindingState };
