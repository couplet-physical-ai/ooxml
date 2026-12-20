import { docToModel } from './chunk-K4FGM2B5.js';
import { schema } from './chunk-QGWYIPRI.js';

// src/docx/current-model.ts
function currentModel(core) {
  return core.collab.yjs && (core.model = docToModel(core.collab.yjs.state(schema).doc, core.model), core.collab.yjs.sharedComments && (core.model = { ...core.model, comments: core.collab.yjs.comments.all() })), core.model;
}

export { currentModel };
