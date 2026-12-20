import { useFollow } from '../../chunk-UJYT7UA6.js';
import { createEditorCollaboration } from '../../chunk-ICQQSLGX.js';
import '../../chunk-TFWW6BW4.js';
import '../../chunk-CACA5GSB.js';

// src/bindings/collaboration/vue.ts
function useEditorCollaboration(target) {
  let controller = createEditorCollaboration(), { join, leave, reconnect } = controller;
  return { state: useFollow(controller, target), join, leave, reconnect };
}

export { useEditorCollaboration };
