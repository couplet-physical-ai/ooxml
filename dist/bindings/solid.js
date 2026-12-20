import { createBindingController, stateOf, followStore } from '../chunk-GNK4RELN.js';
import { createEffect, createSignal, onMount, onCleanup } from 'solid-js';
import { isServer, getNextElement, style, setAttribute, ssrStyle, ssr, ssrHydrationKey, escape } from 'solid-js/web';

function createSolidBinding(config) {
  let refName = config.ref ?? "editorRef";
  return function(props) {
    if (isServer) return serverHost(props.class, config.host?.(props));
    let host = getNextElement(() => document.createElement("div"));
    if (config.host) {
      let read = config.host, shown, previous;
      createEffect(() => {
        let next = read(props);
        shown = style(host, next.style, shown);
        for (let name of Object.keys({ ...previous, ...next.attributes }))
          ATTRIBUTE_NAME.test(name) && setAttribute(host, name, next.attributes?.[name]);
        previous = next.attributes;
      });
    }
    let [binding, setBinding] = createSignal(), controller = createBindingController({
      handle: config.handle,
      mount: config.mount,
      onBinding: (value) => setBinding(() => value),
      ...config.handleOptions ? { handleOptions: config.handleOptions } : {},
      ...config.contract ? { contract: config.contract } : {},
      ...config.element ? { element: config.element } : {}
    });
    return onMount(() => {
      controller.mount(host, config.options(props));
      let ref = props[refName];
      typeof ref == "function" && ref(controller.handle);
    }), createEffect(() => {
      let current = binding();
      current && (host.className = props.class ?? "", current.update(config.options(props)));
    }), onCleanup(() => controller.destroy()), host;
  };
}
var ATTRIBUTE_NAME = /^[a-z][a-z0-9-]*$/i;
function serverHost(className, host) {
  let quote = escape, attributes = className ? ` class="${quote(className, true)}"` : "", style2 = host?.style ? ssrStyle(host.style) : "";
  style2 && (attributes += ` style="${style2}"`);
  for (let [name, value] of Object.entries(host?.attributes ?? {}))
    value !== void 0 && ATTRIBUTE_NAME.test(name) && (attributes += ` ${name}="${quote(value, true)}"`);
  return ssr(["<div", "", "></div>"], ssrHydrationKey(), attributes);
}
function createBindingState(handle) {
  let [state, setState] = createSignal(null);
  return createEffect(() => {
    let store = stateOf(handle());
    if (!store) return void setState(null);
    onCleanup(followStore(store, (value) => setState(() => value)));
  }), state;
}

export { createBindingState, createSolidBinding };
