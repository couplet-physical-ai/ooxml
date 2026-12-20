import { createEditorAssistant, readAssistantOptions } from '../../chunk-E2E7NPZH.js';
import { useFollow } from '../../chunk-UJYT7UA6.js';
import '../../chunk-TFWW6BW4.js';
import '../../chunk-CACA5GSB.js';
import { toValue, watch, shallowRef, onScopeDispose } from 'vue';

function useEditorAssistant(format, target, options = {}) {
  let assistant = createEditorAssistant(format, toValue(options));
  watch(
    // A copy, so a reactive object's own changes are followed too.
    () => readAssistantOptions(toValue(options)),
    (next) => assistant.update(next),
    { flush: "post" }
  );
  let state = useFollow(assistant, target), { describe, call, approve, reject } = assistant;
  return {
    state,
    describe,
    call,
    approve,
    reject,
    get bridge() {
      return assistant.bridge;
    }
  };
}
function useAssistantBridge(bridge) {
  let state = shallowRef(bridge.getSnapshot());
  return onScopeDispose(bridge.subscribe(() => state.value = bridge.getSnapshot())), state;
}

export { useAssistantBridge, useEditorAssistant };
