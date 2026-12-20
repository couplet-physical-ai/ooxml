import { createElementFollower } from './chunk-TFWW6BW4.js';
import { COLLABORATION_OFF_STATE, COLLABORATION_CHANGE_EVENT, isUpdateRefusal } from 'ooxml-core/collab/light';

// src/bindings/collaboration/marks.ts
var JOINED = /* @__PURE__ */ Symbol.for("ooxml-ui.joined-collaboration"), SHARED = /* @__PURE__ */ Symbol.for("ooxml-ui.shared-collaboration");

// src/bindings/collaboration/controller.ts
var COLLABORATION_PROP_MESSAGE = "The collaboration prop holds the room. Clear it before joining another.", BUSY_MESSAGE = "Leave the current collaboration session first.", OFF = Object.freeze({
  ...COLLABORATION_OFF_STATE,
  mounted: false,
  joining: false,
  owner: "none",
  peers: [],
  error: void 0
}), ERROR_EVENTS = ["document-error", "workbook-error"];
function startJoin(options) {
  let resolve, reject, promise = new Promise((yes, no) => {
    resolve = yes, reject = no;
  });
  return promise.catch(() => {
  }), { options, promise, resolve, reject, settled: false };
}
var left = () => Object.assign(new Error("The room was left."), { name: "AbortError" });
function errorOf(event) {
  let detail = event.detail, cause = detail instanceof Error ? detail : detail?.error;
  return cause instanceof Error ? cause : new Error(String(cause ?? "Sharing failed."));
}
function createEditorCollaboration() {
  let listeners = /* @__PURE__ */ new Set(), wanted, error, snapshot = OFF, detach, stopped, follower = createElementFollower((element) => {
    detach?.(), detach = element && listen(element), element && element === stopped && drop(left()), element && (stopped = void 0), element && wanted && (ownerOf(element) === "none" ? apply(element, wanted.options) : element.collaboration !== wanted.options && drop(heldBy(element))), refresh();
  });
  function ownerOf(element) {
    let options = element.collaboration;
    return options ? options === element[JOINED] ? "join" : options === element[SHARED] ? "editor" : "prop" : element.collaborationState.active ? "editor" : "none";
  }
  let heldBy = (element) => new Error(ownerOf(element) === "editor" ? BUSY_MESSAGE : COLLABORATION_PROP_MESSAGE);
  function apply(element, options) {
    options ? element[JOINED] = options : delete element[JOINED], element.collaboration = options;
  }
  function drop(reason) {
    let join = wanted;
    wanted = void 0, !(!join || join.settled) && (join.settled = true, join.reject(reason));
  }
  function roomStopped(element) {
    if (stopped === element) return;
    stopped = element;
    let join = wanted;
    queueMicrotask(() => {
      wanted !== join || stopped !== element || !element.isConnected || (drop(left()), refresh());
    });
  }
  function listen(element) {
    let failed = (event) => {
      let cause = errorOf(event);
      if (wanted && !wanted.settled && element.collaboration === wanted.options)
        drop(cause), apply(element, null);
      else if (!isUpdateRefusal(cause) && !(element.collaboration && !element.collaborationState.active))
        return;
      error = cause, refresh();
    };
    element.addEventListener(COLLABORATION_CHANGE_EVENT, refresh);
    for (let name of ERROR_EVENTS) element.addEventListener(name, failed);
    return () => {
      element.removeEventListener(COLLABORATION_CHANGE_EVENT, refresh);
      for (let name of ERROR_EVENTS) element.removeEventListener(name, failed);
    };
  }
  function read() {
    let { element } = follower, joining = wanted !== void 0 && !wanted.settled;
    if (!element) return joining || error ? { ...OFF, joining, error } : OFF;
    let state = element.collaborationState;
    return {
      ...state,
      mounted: true,
      joining,
      owner: ownerOf(element),
      peers: state.people.filter((person) => !person.self),
      error
    };
  }
  function refresh() {
    let { element } = follower;
    element && wanted && element.collaboration !== wanted.options && (element.collaboration ? drop(heldBy(element)) : roomStopped(element));
    let opened = wanted && !wanted.settled && element?.collaboration === wanted.options && element.collaborationState.active ? wanted : void 0;
    opened && (opened.settled = true);
    let next = read();
    if (next.error !== snapshot.error || JSON.stringify(next) !== JSON.stringify(snapshot)) {
      snapshot = next;
      for (let listener of [...listeners]) listener();
    }
    opened?.resolve(snapshot);
  }
  return {
    subscribe(onChange) {
      return listeners.add(onChange), () => {
        listeners.delete(onChange);
      };
    },
    getSnapshot: () => snapshot,
    follow: (target) => follower.follow(target),
    // The room stays: a panel that closes does not stop sharing. `leave` does.
    release: () => follower.follow(null),
    join(options) {
      if (stopped && stopped === follower.element && drop(left()), stopped = void 0, wanted?.options === options) return wanted.promise;
      let { element } = follower, owner = element ? ownerOf(element) : "none";
      if (element && owner === "join" && element.collaboration === options)
        return wanted = { ...startJoin(options), settled: element.collaborationState.active }, wanted.settled && wanted.resolve(read()), refresh(), wanted.promise;
      if (element && (owner === "prop" || owner === "editor")) {
        error = heldBy(element), refresh();
        let refused = startJoin(options);
        return refused.reject(error), refused.promise;
      }
      drop(left()), error = void 0;
      let join = startJoin(options);
      return wanted = join, element && apply(element, options), refresh(), join.promise;
    },
    leave() {
      let had = wanted !== void 0;
      drop(left()), error = void 0;
      let { element } = follower, owner = element ? ownerOf(element) : "none", stops = owner === "join" || owner === "editor";
      return element && stops && (delete element[JOINED], element.stopCollaboration()), refresh(), owner !== "prop" && (stops || had);
    },
    reconnect() {
      let { element } = follower;
      return element?.collaborationState.active ? (element.reconnectCollaboration(), true) : false;
    }
  };
}

export { COLLABORATION_PROP_MESSAGE, createEditorCollaboration };
