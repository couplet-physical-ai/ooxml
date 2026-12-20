import { yjsPresenceProfile } from './chunk-Z4SR72A7.js';
import { emit } from './chunk-KGFONXPF.js';
import { normalizeEditorLocale, translateTemplate } from './chunk-Z7YCQDRB.js';
import { openCollaborationSession } from 'ooxml-core/collab';
import { refreshWordYjsPresence, WordYjsCollaboration, CollaborationClient, wordYjsPresencePlugin } from 'ooxml-core/docx/ui';
import { sendableSteps, getVersion } from 'prosemirror-collab';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { PluginKey, Plugin } from 'prosemirror-state';
import { SequenceTracker, isValidId, classifyVersion, validateDisplayName } from 'ooxml-core/collab/light';

function peerDecorations(doc, peers, locale) {
  let decorations = [];
  for (let peer of peers.values()) {
    let from = Math.min(peer.anchor, peer.head), to = Math.max(peer.anchor, peer.head);
    from < to && decorations.push(
      Decoration.inline(from, to, {
        class: "dve-peer-selection",
        style: `background-color: ${peer.color}33; box-shadow: inset 0 -2px ${peer.color}`,
        "aria-label": translateTemplate(locale, "presence.selection", { name: peer.name })
      })
    );
    let cursor = peerCursor(peer, locale);
    decorations.push(
      Decoration.widget(peer.head, cursor, {
        key: `peer-${peer.clientId}-${peer.sequence}-${locale}`,
        side: 1
      })
    );
  }
  return DecorationSet.create(doc, decorations);
}
function peerCursor(peer, locale) {
  let cursor = document.createElement("span");
  cursor.className = "dve-peer-cursor", cursor.style.borderColor = peer.color, cursor.style.position = "relative", cursor.style.borderLeftWidth = "2px", cursor.style.borderLeftStyle = "solid", cursor.style.marginInline = "-1px", cursor.setAttribute("role", "img"), cursor.setAttribute(
    "aria-label",
    translateTemplate(locale, "presence.cursor", { name: peer.name })
  ), cursor.contentEditable = "false";
  let label = document.createElement("span");
  return label.className = "dve-peer-cursor-label", label.textContent = peer.name, label.style.backgroundColor = peer.color, label.style.position = "absolute", label.style.left = "-2px", label.style.bottom = "100%", label.style.padding = "2px 6px", label.style.borderRadius = "3px 3px 3px 0", label.style.color = "#fff", label.style.font = "600 10px/1.4 system-ui, sans-serif", label.style.whiteSpace = "nowrap", label.style.pointerEvents = "none", cursor.append(label), cursor;
}
function updatePeerCursor(cursor, peer, locale) {
  cursor.style.borderColor = peer.color, cursor.setAttribute(
    "aria-label",
    translateTemplate(locale, "presence.cursor", { name: peer.name })
  );
  let label = cursor.querySelector(".dve-peer-cursor-label");
  label && (label.textContent = peer.name, label.style.backgroundColor = peer.color);
}
var PRESENCE_PALETTE = [
  "#2563eb",
  "#c2410c",
  "#15803d",
  "#a21caf",
  "#0e7490",
  "#b91c1c",
  "#4f46e5",
  "#a16207"
];
function displayName(name) {
  try {
    return validateDisplayName(name);
  } catch {
    return null;
  }
}
function validatePresenceProfile(profile) {
  let name = displayName(profile.name);
  if (name === null) throw new Error("Presence name must contain 1 to 80 printable characters");
  if (!PRESENCE_PALETTE.includes(profile.color))
    throw new Error("Presence color must be from the shared palette");
  return { name, color: profile.color };
}
var MAX_PEERS = 100, MAX_RECENT = 200, presenceKey = new PluginKey("docx-presence");
function createPresencePlugin(locale) {
  return new Plugin({
    key: presenceKey,
    state: {
      init: () => /* @__PURE__ */ new Map(),
      apply(transaction, previous) {
        let next = /* @__PURE__ */ new Map();
        for (let [id, peer] of previous) {
          let collapsed = peer.anchor === peer.head, anchor = transaction.mapping.map(peer.anchor, -1), head = transaction.mapping.map(peer.head, collapsed ? -1 : 1);
          next.set(id, {
            ...peer,
            anchor: Math.max(0, Math.min(anchor, transaction.doc.content.size)),
            head: Math.max(0, Math.min(head, transaction.doc.content.size))
          });
        }
        let update = transaction.getMeta(presenceKey);
        return update && "remove" in update && next.delete(update.remove), update && "peer" in update && next.set(update.peer.clientId, update.peer), next;
      }
    },
    props: {
      decorations(state) {
        return peerDecorations(state.doc, presenceKey.getState(state) ?? /* @__PURE__ */ new Map(), locale());
      }
    }
  });
}
function refreshPresenceLabels(state) {
  return state.tr.setMeta(presenceKey, { refresh: true }).setMeta("addToHistory", false);
}
var PresenceClient = class {
  plugin;
  sessionId;
  clientId;
  received = new SequenceTracker(MAX_RECENT);
  sequence = 0;
  constructor(config) {
    if (!isValidId(config.sessionId) || !isValidId(config.clientId))
      throw new Error("Presence sessionId and clientId must be non-empty strings");
    this.sessionId = config.sessionId, this.clientId = config.clientId, this.plugin = createPresencePlugin(config.locale ?? (() => "en"));
  }
  publish(state, profile) {
    let { name, color } = validatePresenceProfile(profile);
    return sendableSteps(state)?.steps.length ? null : {
      protocol: 1,
      sessionId: this.sessionId,
      clientId: this.clientId,
      kind: "selection",
      sequence: ++this.sequence,
      version: versionOf(state),
      name,
      color,
      anchor: state.selection.anchor,
      head: state.selection.head
    };
  }
  leave(state) {
    return {
      protocol: 1,
      sessionId: this.sessionId,
      clientId: this.clientId,
      kind: "leave",
      sequence: ++this.sequence,
      version: versionOf(state)
    };
  }
  receive(state, input) {
    let parsed = parsePresence(input, this.sessionId, state);
    if ("status" in parsed) return parsed;
    if (parsed.clientId === this.clientId) return { status: "duplicate" };
    let order = this.received.classify(parsed.clientId, parsed.sequence, parsed.fingerprint);
    if (order === "stale" || order === "duplicate") return { status: order };
    if (order === "invalid") return { status: "invalid", reason: "Presence sequence was reused" };
    let previous = presenceKey.getState(state)?.get(parsed.clientId);
    if (parsed.kind === "selection" && !previous && (presenceKey.getState(state)?.size ?? 0) >= MAX_PEERS)
      return { status: "invalid", reason: "Presence peer limit reached" };
    let transaction = state.tr.setMeta(
      presenceKey,
      parsed.kind === "leave" ? { remove: parsed.clientId } : { peer: parsed }
    );
    return this.received.commit(parsed.clientId, parsed.sequence, parsed.fingerprint), { status: "applied", transaction };
  }
};
function versionOf(state) {
  try {
    return getVersion(state);
  } catch {
    throw new Error("EditorState is missing the collaboration plugin");
  }
}
function parsePresence(input, sessionId, state) {
  if (!input || typeof input != "object" || Array.isArray(input))
    return { status: "invalid", reason: "Presence message must be an object" };
  let message = input;
  if (message.protocol !== 1 || !isValidId(message.clientId))
    return { status: "invalid", reason: "Invalid presence protocol or client ID" };
  if (message.sessionId !== sessionId) return { status: "wrong-session" };
  if (message.kind !== "selection" && message.kind !== "leave")
    return { status: "invalid", reason: "Invalid presence message kind" };
  if (!Number.isSafeInteger(message.sequence) || Number(message.sequence) < 1)
    return { status: "invalid", reason: "Invalid presence sequence" };
  if (!Number.isSafeInteger(message.version) || Number(message.version) < 0)
    return { status: "invalid", reason: "Invalid presence version" };
  if (message.kind !== "leave") {
    let order = classifyVersion(Number(message.version), versionOf(state));
    if (order === "stale" || order === "out-of-order") return { status: order };
  }
  if (message.kind === "leave")
    return {
      kind: "leave",
      clientId: message.clientId,
      sequence: Number(message.sequence),
      fingerprint: JSON.stringify(message)
    };
  let name = typeof message.name == "string" ? displayName(message.name) : null;
  return name === null ? { status: "invalid", reason: "Invalid peer name" } : PRESENCE_PALETTE.includes(message.color) ? !Number.isSafeInteger(message.anchor) || !Number.isSafeInteger(message.head) || Number(message.anchor) < 0 || Number(message.head) < 0 || Number(message.anchor) > state.doc.content.size || Number(message.head) > state.doc.content.size ? { status: "invalid", reason: "Selection is outside the current document" } : {
    kind: "selection",
    sequence: Number(message.sequence),
    clientId: message.clientId,
    name,
    color: message.color,
    anchor: Number(message.anchor),
    head: Number(message.head),
    fingerprint: JSON.stringify(message)
  } : { status: "invalid", reason: "Color must be from the shared palette" };
}

// src/docx/editor-presence.ts
var EditorPresence = class {
  constructor(config, element, view) {
    this.element = element;
    this.view = view;
    this.client = new PresenceClient({
      locale: () => normalizeEditorLocale(element.locale),
      ...config
    });
  }
  element;
  view;
  client;
  profile;
  scheduled = false;
  publish(profile) {
    this.profile = validatePresenceProfile(profile);
    let state = this.view()?.state;
    if (!state || sendableSteps(state)) return null;
    let message = this.client.publish(state, profile);
    return message && this.emit(message), message;
  }
  receive(input) {
    let view = this.view();
    if (!view) throw new Error("Mount the collaboration editor before receiving presence.");
    if (sendableSteps(view.state) && !(input && typeof input == "object" && "kind" in input && input.kind === "leave"))
      return "out-of-order";
    let result = this.client.receive(view.state, input);
    return result.status === "applied" && view.dispatch(result.transaction), result.status;
  }
  leave() {
    this.profile = void 0;
    let state = this.view()?.state;
    if (!state) return null;
    let message = this.client.leave(state);
    return this.emit(message), message;
  }
  /** Re-renders peer labels after a display-locale change. */
  relocalize() {
    let view = this.view();
    view && view.dispatch(refreshPresenceLabels(view.state));
  }
  schedule() {
    this.scheduled || !this.profile || (this.scheduled = true, queueMicrotask(() => {
      this.scheduled = false, this.profile && this.element.isConnected && this.publish(this.profile);
    }));
  }
  emit(message) {
    emit(this.element, "presence-send", message);
  }
};
function yjsPresence(session, locale) {
  let cursors = /* @__PURE__ */ new Map(), plugin = wordYjsPresencePlugin(session, {
    cursorBuilder: (user, clientId) => {
      let cursor = peerCursor(yjsPresenceProfile(user), locale());
      return cursors.set(clientId, cursor), cursor;
    },
    selectionBuilder: (user) => {
      let peer = yjsPresenceProfile(user);
      return {
        class: "dve-peer-selection",
        style: `background-color: ${peer.color}33; box-shadow: inset 0 -2px ${peer.color}`,
        "aria-label": translateTemplate(locale(), "presence.selection", { name: peer.name })
      };
    }
  });
  return new Plugin({
    ...plugin.spec,
    view: (view) => {
      let binding = plugin.spec.view?.(view), refresh = () => {
        for (let [clientId, cursor] of cursors) {
          let state = session.awareness.getStates().get(clientId);
          state ? updatePeerCursor(cursor, yjsPresenceProfile(state.user), locale()) : cursors.delete(clientId);
        }
      };
      return session.awareness.on("change", refresh), {
        update: (next, previous) => {
          binding?.update?.(next, previous), refresh();
        },
        destroy: () => {
          session.awareness.off("change", refresh), binding?.destroy?.(), cursors.clear();
        }
      };
    }
  });
}

// src/docx/collaboration-stack.ts
var docxCollaborationStack = {
  CollaborationClient,
  EditorPresence,
  WordYjsCollaboration,
  openCollaborationSession,
  refreshWordYjsPresence,
  yjsPresence
};

export { PRESENCE_PALETTE, PresenceClient, docxCollaborationStack };
