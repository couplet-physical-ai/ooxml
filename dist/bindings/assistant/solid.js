import { createEditorAssistant, readAssistantOptions } from '../../chunk-E2E7NPZH.js';
import { createFollow } from '../../chunk-IES2TFQZ.js';
import '../../chunk-TFWW6BW4.js';
import '../../chunk-CACA5GSB.js';
import { untrack, createEffect, createSignal, onCleanup } from 'solid-js';

function createEditorAssistant2(format, target, options = () => ({})) {
  let assistant = createEditorAssistant(format, untrack(options));
  createEffect(() => {
    let next = readAssistantOptions(options());
    untrack(() => assistant.update(next));
  });
  let state = createFollow(assistant, target), { describe, call, approve, reject } = assistant;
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
function createAssistantBridgeState(bridge) {
  let [state, setState] = createSignal(bridge.getSnapshot());
  return onCleanup(bridge.subscribe(() => setState(() => bridge.getSnapshot()))), state;
}

export { createAssistantBridgeState, createEditorAssistant2 as createEditorAssistant };
