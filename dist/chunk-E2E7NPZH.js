import { createElementFollower } from './chunk-TFWW6BW4.js';
import { aiFeatureEnabled, aiWriteMode } from 'ooxml-core/ai';

// src/bindings/assistant/hosts.ts
function createBridgeHosts(options) {
  let entries = /* @__PURE__ */ new Map(), loaded, loading;
  async function create() {
    let automation = await import('ooxml-core/automation'), tools = await options.tools()?.() ?? Object.values(automation.automationTools).flat(), { review, allowEdits } = options;
    loaded = {
      automation,
      documents: automation.createLiveToolHost(tools, { review, allowEdits }),
      teams: automation.createLiveTeamsHost({ review, allowDrafts: allowEdits })
    };
    for (let entry of entries.keys()) entries.set(entry, entry(loaded));
    return loaded;
  }
  function load() {
    return loading ??= create().catch((error) => {
      throw loading = void 0, error;
    }), loading;
  }
  function add(entry) {
    return entries.set(entry, loaded && entry(loaded)), () => {
      entries.get(entry)?.(), entries.delete(entry);
    };
  }
  return {
    addDocument: (id, format, element) => add(
      ({ documents, automation }) => documents.register(id, automation.liveEditorFromElement(format, element))
    ),
    addTeams: (id, client) => add(({ teams }) => teams.register(id, client)),
    async describe(formats) {
      if (formats.size === 0) return [];
      let { documents, teams } = await load();
      return [...documents.describe(), ...formats.has("teams") ? teams.describe() : []];
    },
    async call(toTeams, name, call) {
      let { documents, teams } = await load();
      return (toTeams ? teams : documents).call(name, call);
    }
  };
}

// src/bindings/assistant/bridge.ts
var asError = (cause) => cause instanceof Error ? cause : new Error(String(cause)), isClient = (target) => typeof target == "object" && target !== null && "getState" in target && "workspace" in target, settingsOf = ({ policy, mode, tools }) => ({
  mode: aiWriteMode(policy, mode),
  enabled: policy?.enabled ?? true,
  teams: !policy || aiFeatureEnabled(policy, "teamsContext"),
  tools
});
function createAssistantBridge(initial = {}) {
  let listeners = /* @__PURE__ */ new Set(), seats = /* @__PURE__ */ new Map(), decisions = /* @__PURE__ */ new Map(), settings = settingsOf(initial), edits = 0, state = {
    targets: [],
    pending: [],
    mode: settings.mode,
    running: 0,
    error: void 0
  };
  function set(patch) {
    if (Object.keys(patch).some(
      (key) => patch[key] !== state[key]
    )) {
      state = { ...state, ...patch };
      for (let listener of [...listeners]) listener();
    }
  }
  function decide(id, accepted) {
    let decided = decisions.get(id);
    return decided ? (decisions.delete(id), set({ pending: state.pending.filter((edit) => edit.id !== id) }), decided(accepted), true) : false;
  }
  function rejectAll(matches) {
    for (let edit of state.pending.filter(matches)) decide(edit.id, false);
  }
  let hosts = createBridgeHosts({
    tools: () => settings.tools,
    allowEdits: () => settings.enabled && settings.mode !== "read-only",
    review: (proposal) => {
      let seat = seats.get(proposal.target);
      if (!seat?.mounted || settings.mode === "read-only") return false;
      if (settings.mode === "auto" && seat.format !== "teams") return true;
      let edit = { ...proposal, id: `edit-${++edits}`, format: seat.format };
      return new Promise((resolve) => {
        decisions.set(edit.id, resolve), set({ pending: [...state.pending, edit] });
      });
    }
  });
  function open(id, format) {
    if (seats.has(id)) throw new Error(`An editor is already open in the assistant as "${id}".`);
    let seat = { format, mounted: false };
    seats.set(id, seat);
    let unregister, register = (subject) => format === "teams" ? hosts.addTeams(
      id,
      () => isClient(subject) ? subject : subject.client
    ) : hosts.addDocument(id, format, subject), show = (subject) => {
      rejectAll((edit) => edit.target === id), unregister?.(), unregister = subject && register(subject), seat.mounted = subject !== void 0;
      let shown = [...seats].filter(([, entry]) => entry.mounted);
      set({ targets: shown.map(([key, entry]) => ({ id: key, format: entry.format })) });
    }, follower = createElementFollower(show), client, follow = (target) => {
      let next = format === "teams" && isClient(target) ? target : void 0;
      next && next === client || (client && show(client = void 0), follower.follow(next ? null : target), next && show(client = next));
    };
    return {
      follow,
      release() {
        seats.get(id) === seat && (follow(null), seats.delete(id));
      }
    };
  }
  return {
    subscribe(onChange) {
      return listeners.add(onChange), () => {
        listeners.delete(onChange);
      };
    },
    getSnapshot: () => state,
    configure(next) {
      settings = settingsOf(next), settings.mode === "read-only" && rejectAll(() => true), set({ mode: settings.mode });
    },
    open,
    async describe() {
      if (!settings.enabled) return [];
      let formats = new Set(state.targets.map((target) => target.format));
      return settings.teams || formats.delete("teams"), hosts.describe(formats);
    },
    async call(name, call) {
      set({ running: state.running + 1 });
      try {
        if (!settings.enabled) throw new Error("The assistant is off in this workspace.");
        let teams = seats.get(call?.target)?.format === "teams";
        if (teams && !settings.teams)
          throw new Error("Teams content is not available to the assistant in this workspace.");
        let result = await hosts.call(teams, name, call);
        return set({ error: void 0 }), result;
      } catch (cause) {
        let error = asError(cause);
        throw set({ error }), error;
      } finally {
        set({ running: state.running - 1 });
      }
    },
    approve: (id) => decide(id, true),
    reject: (id) => decide(id, false)
  };
}

// src/bindings/assistant/editor-assistant.ts
function readAssistantOptions(options) {
  let { policy } = options;
  return {
    ...options,
    policy: policy && { ...policy, features: { ...policy.features } }
  };
}
function createEditorAssistant(format, initial = {}) {
  let listeners = /* @__PURE__ */ new Set(), options = readAssistantOptions(initial), own, bridgeOf = () => options.bridge ?? (own ??= createAssistantBridge(options)), bridge = bridgeOf(), following = false, target, seat, stop, idOf = () => options.id ?? format, notify = () => {
    for (let listener of [...listeners]) listener();
  };
  function close() {
    seat?.release(), stop?.(), seat = stop = void 0;
  }
  function open() {
    seat = bridge.open(idOf(), format), stop = bridge.subscribe(notify), seat.follow(target), notify();
  }
  return {
    get bridge() {
      return bridge;
    },
    subscribe(onChange) {
      return listeners.add(onChange), () => {
        listeners.delete(onChange);
      };
    },
    getSnapshot: () => bridge.getSnapshot(),
    update(next) {
      let id = idOf();
      options = readAssistantOptions(next);
      let moved = bridgeOf() !== bridge || idOf() !== id;
      moved && seat && close(), bridge = bridgeOf(), bridge === own && own.configure(options), moved && following && open();
    },
    follow(next) {
      target = next, following = true, seat ? seat.follow(next) : open();
    },
    release() {
      following = false, target = void 0, close();
    },
    describe: () => bridge.describe(),
    call: (name, call) => bridge.call(name, call),
    approve: (id) => bridge.approve(id),
    reject: (id) => bridge.reject(id)
  };
}

export { createAssistantBridge, createEditorAssistant, readAssistantOptions };
