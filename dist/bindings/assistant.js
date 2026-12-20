import { createEditorAssistant, readAssistantOptions } from '../chunk-E2E7NPZH.js';
export { createAssistantBridge, createEditorAssistant, readAssistantOptions } from '../chunk-E2E7NPZH.js';
import { injectFollow } from '../chunk-QTIGV4IX.js';
import '../chunk-TFWW6BW4.js';
import '../chunk-CACA5GSB.js';

// src/bindings/assistant/index.ts
function injectEditorAssistant(angular, format, target, options = () => ({})) {
  let assistant = createEditorAssistant(format, angular.untracked(options));
  angular.effect(() => {
    let next = readAssistantOptions(options());
    angular.untracked(() => assistant.update(next));
  });
  let state = injectFollow(angular, assistant, target), { describe, call, approve, reject } = assistant;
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

export { injectEditorAssistant };
