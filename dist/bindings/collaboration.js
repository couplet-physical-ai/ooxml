import { injectFollow } from '../chunk-QTIGV4IX.js';
import { createEditorCollaboration } from '../chunk-ICQQSLGX.js';
export { COLLABORATION_PROP_MESSAGE, createEditorCollaboration } from '../chunk-ICQQSLGX.js';
import '../chunk-TFWW6BW4.js';
import '../chunk-CACA5GSB.js';

// src/bindings/collaboration/teams.ts
var OFF = Object.freeze({
  active: false,
  status: "off",
  mode: void 0,
  people: [],
  peers: [],
  role: void 0,
  readOnly: false
}), known = /* @__PURE__ */ new WeakMap();
function teamsCollaboration(state) {
  if (!state) return OFF;
  let view = known.get(state);
  return view || (view = {
    active: true,
    status: state.status,
    mode: state.mode,
    people: state.people,
    peers: state.people.filter((person) => !person.self),
    role: state.moderator ? "moderator" : "member",
    readOnly: state.schema.state !== "ok"
  }, known.set(state, view)), view;
}

// src/bindings/collaboration/index.ts
function injectEditorCollaboration(angular, target) {
  let controller = createEditorCollaboration(), { join, leave, reconnect } = controller;
  return { state: injectFollow(angular, controller, target), join, leave, reconnect };
}

export { injectEditorCollaboration, teamsCollaboration };
