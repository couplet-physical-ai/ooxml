import { createFollow } from '../../chunk-IES2TFQZ.js';
import { createEditorCollaboration } from '../../chunk-ICQQSLGX.js';
import '../../chunk-TFWW6BW4.js';
import '../../chunk-CACA5GSB.js';

// src/bindings/collaboration/solid.ts
function createEditorCollaboration2(target) {
  let controller = createEditorCollaboration(), { join, leave, reconnect } = controller;
  return { state: createFollow(controller, target), join, leave, reconnect };
}

export { createEditorCollaboration2 as createEditorCollaboration };
