'use strict';

var chunkK5KZYY7I_js = require('./chunk-K5KZYY7I.js');
var pptx = require('ooxml-ui/pptx');
var React19 = require('react');
var jsxRuntime = require('react/jsx-runtime');
var pptx$1 = require('ooxml-core/pptx');
var reactDom = require('react-dom');
var i18n = require('ooxml-ui/pptx/i18n');
var lu = require('react-icons/lu');

function _interopDefault (e) { return e && e.__esModule ? e : { default: e }; }

var React19__default = /*#__PURE__*/_interopDefault(React19);

var useIsomorphicLayoutEffect = typeof window === "undefined" ? React19.useEffect : React19.useLayoutEffect;
function useVirtualizedSlides({
  totalItems,
  itemHeight,
  overscan = pptx.DEFAULT_VIRTUAL_OVERSCAN
}) {
  const [range, setRange] = React19.useState(null);
  const viewRef = React19.useRef(null);
  viewRef.current ??= pptx.createVirtualWindow({ totalItems, itemHeight, overscan }, setRange);
  const view = viewRef.current;
  const [readyRows, setReadyRows] = React19.useState(() => /* @__PURE__ */ new Set());
  const rowsRef = React19.useRef(null);
  rowsRef.current ??= pptx.createDeferredRows(view, setReadyRows);
  const deferredRows = rowsRef.current;
  const [container, setContainer] = React19.useState(null);
  const scrollContainerRef = React19.useCallback((el) => setContainer(el), []);
  useIsomorphicLayoutEffect(() => {
    view.setShape({ totalItems, itemHeight, overscan });
  }, [view, totalItems, itemHeight, overscan]);
  useIsomorphicLayoutEffect(() => {
    view.attach(container);
    return () => view.attach(null);
  }, [view, container]);
  React19.useEffect(
    () => () => {
      deferredRows.destroy();
      view.destroy();
    },
    [deferredRows, view]
  );
  const syncRows = React19.useCallback(
    (keys) => deferredRows.sync(keys),
    [deferredRows]
  );
  const scrollToIndex = React19.useCallback(
    (index, behavior = "smooth") => view.reveal(index, behavior),
    [view]
  );
  return {
    ...range ?? view.range,
    scrollContainerRef,
    scrollToIndex,
    syncRows,
    readyRows
  };
}
function useController(controller) {
  return React19.useSyncExternalStore(controller.subscribe, controller.getSnapshot, controller.getSnapshot);
}

// src/viewer/hooks/collaboration/collaboration-modules.ts
var collabModules = {
  loadYjs: () => import('yjs'),
  loadWebsocket: () => import('./y-websocket-GUXF5QQE.js'),
  loadWebrtc: () => import('./y-webrtc-4G3JOJFR.js')
};

// src/viewer/hooks/collaboration/useYjsProvider.ts
function useYjsProvider({ config: inputConfig }) {
  const config = inputConfig?.externalSession ? void 0 : inputConfig;
  const [controller] = React19.useState(
    () => pptx.createCollaborationSessionController({ modules: collabModules, registerTeardown: false })
  );
  const state = useController(controller);
  const signalingKey = config?.signaling?.join("\n");
  const enabled = Boolean(config);
  React19.useEffect(() => {
    if (!config) {
      controller.stop();
      return;
    }
    void controller.start(config);
    const disposeTeardown = pptx.registerCollaborationTeardown({
      leave: () => controller.stop(),
      rejoin: () => void controller.retry(),
      leaveMessageOrigin: () => controller.getSnapshot().config?.leaveMessageOrigin
    });
    return () => {
      disposeTeardown();
      controller.stop();
    };
  }, [
    controller,
    config?.roomId,
    config?.serverUrl,
    config?.authToken,
    config?.transport,
    signalingKey,
    enabled
  ]);
  const session = state.active ? controller.getSession() : null;
  return {
    status: state.status,
    awareness: session?.awareness ?? null,
    doc: session?.doc ?? null,
    clientId: state.clientId,
    synced: state.synced,
    failure: state.failure,
    refusal: state.refusal,
    retry: () => {
      void controller.retry();
    }
  };
}
function usePresenceTracking({
  awareness,
  localClientId,
  userName,
  userColor,
  userAvatar,
  role,
  canvasWidth,
  canvasHeight
}) {
  const [remoteUsers, setRemoteUsers] = React19.useState([]);
  const projectorRef = React19.useRef(null);
  projectorRef.current ??= pptx.createPresenceProjector();
  const projector = projectorRef.current;
  const lastBroadcastRef = React19.useRef(0);
  const pendingBroadcastRef = React19.useRef(null);
  const latestLocalState = React19.useRef({});
  const broadcastPresence = React19.useCallback(
    (update) => {
      if (!awareness) {
        return;
      }
      Object.assign(latestLocalState.current, update);
      const now = Date.now();
      const elapsed = now - lastBroadcastRef.current;
      const flush = () => {
        const state = {
          ...latestLocalState.current,
          userName,
          userColor,
          userAvatar,
          role,
          lastUpdated: (/* @__PURE__ */ new Date()).toISOString()
        };
        awareness.setLocalStateField("presence", state);
        lastBroadcastRef.current = Date.now();
      };
      if (elapsed >= pptx.BROADCAST_THROTTLE_MS) {
        if (pendingBroadcastRef.current) {
          clearTimeout(pendingBroadcastRef.current);
          pendingBroadcastRef.current = null;
        }
        flush();
      } else if (!pendingBroadcastRef.current) {
        pendingBroadcastRef.current = setTimeout(() => {
          pendingBroadcastRef.current = null;
          flush();
        }, pptx.BROADCAST_THROTTLE_MS - elapsed);
      }
    },
    [awareness, userName, userColor, userAvatar, role]
  );
  React19.useEffect(() => {
    if (!awareness) {
      return;
    }
    awareness.setLocalStateField("presence", {
      userName,
      userColor,
      userAvatar,
      role,
      activeSlideIndex: 0,
      cursorX: 0,
      cursorY: 0,
      lastUpdated: (/* @__PURE__ */ new Date()).toISOString()
    });
  }, [awareness, userName, userColor, userAvatar, role]);
  React19.useEffect(() => {
    if (!awareness || localClientId === null) {
      return;
    }
    const handleChange = () => {
      const { list, changed } = projector.project(
        awareness.getStates(),
        localClientId,
        canvasWidth,
        canvasHeight
      );
      if (!changed) {
        return;
      }
      setRemoteUsers(list);
    };
    awareness.on("change", handleChange);
    awareness.on("update", handleChange);
    handleChange();
    return () => {
      awareness.off("change", handleChange);
      awareness.off("update", handleChange);
    };
  }, [awareness, localClientId, canvasWidth, canvasHeight, projector]);
  React19.useEffect(() => {
    if (!awareness) {
      return;
    }
    const interval = setInterval(() => {
      awareness.setLocalStateField("presence", {
        ...latestLocalState.current,
        userName,
        userColor,
        userAvatar,
        role,
        lastUpdated: (/* @__PURE__ */ new Date()).toISOString()
      });
    }, 1e4);
    return () => clearInterval(interval);
  }, [awareness, userName, userColor, userAvatar, role]);
  React19.useEffect(() => {
    return () => {
      if (pendingBroadcastRef.current) {
        clearTimeout(pendingBroadcastRef.current);
      }
    };
  }, []);
  return { remoteUsers, broadcastPresence };
}
var inactive = {
  status: "disconnected",
  awareness: null,
  doc: null,
  clientId: null,
  synced: false,
  // A host session reports no start reason.
  failure: null,
  // An external transport can only be retried, or refuse an update, by its owner.
  retry: () => {
  },
  refusal: null
};
function useExternalYjsSession(session, leaveMessageOrigin) {
  const origin = React19.useRef(leaveMessageOrigin);
  origin.current = leaveMessageOrigin;
  const [binding, setBinding] = React19.useState(null);
  React19.useEffect(() => {
    if (!session) {
      return;
    }
    let detach;
    const leave = () => {
      detach?.();
      detach = void 0;
      setBinding(null);
    };
    const attach = () => {
      leave();
      const borrowed = pptx.borrowExternalCollaborationAwareness(session.awareness);
      try {
        const unsubscribe = pptx.observeExternalCollaborationSession(session, (snapshot) => {
          setBinding({
            session,
            value: {
              ...snapshot,
              doc: session.doc,
              awareness: borrowed.awareness,
              clientId: session.awareness.clientID,
              failure: null,
              retry: inactive.retry,
              refusal: null
            }
          });
        });
        detach = () => {
          unsubscribe();
          borrowed.dispose();
        };
      } catch {
        borrowed.dispose();
        setBinding({ session, value: { ...inactive, status: "error" } });
      }
    };
    attach();
    const unregister = pptx.registerCollaborationTeardown({
      leave,
      rejoin: attach,
      leaveOnBeforeUnload: false,
      leaveMessageOrigin: () => origin.current
    });
    return () => {
      unregister();
      leave();
    };
  }, [session]);
  return binding && binding.session === session ? binding.value : inactive;
}

// src/viewer/hooks/collaboration/useCollaborationSession.ts
function useCollaborationSession({ config }) {
  const owned = useYjsProvider({ config: config?.externalSession ? void 0 : config });
  const external = useExternalYjsSession(config?.externalSession, config?.leaveMessageOrigin);
  return config?.externalSession ? external : owned;
}
function useOwnedCollaboration(config) {
  const needs = Boolean(config && pptx.needsOwnedSession(config));
  const [opened, setOpened] = React19.useState(null);
  React19.useEffect(() => {
    if (!config || !pptx.needsOwnedSession(config)) {
      return;
    }
    const owned = pptx.openOwnedCollaboration(config);
    let live = true;
    let refusal = null;
    owned.onRefused((code) => {
      refusal = code;
      if (live) {
        setOpened(
          (current) => current && "prepared" in current ? { ...current, refusal } : current
        );
      }
    });
    owned.ready.then(
      (prepared) => {
        if (live && prepared) {
          setOpened({ source: config, prepared, refusal });
        }
      },
      (error) => {
        if (live) {
          setOpened({ failed: pptx.collaborationFailureOf(error) });
        }
      }
    );
    return () => {
      live = false;
      owned.release();
      setOpened(null);
    };
  }, [
    needs,
    config?.roomId,
    config?.provider,
    config?.serverUrl,
    config?.transport,
    config?.role,
    config?.userName,
    config?.userColor,
    config?.userAvatar
  ]);
  return React19.useMemo(() => {
    if (!needs) {
      return { config, holding: false, status: void 0, failure: null, refusal: null };
    }
    if (opened && "prepared" in opened) {
      return {
        config: { ...config, externalSession: opened.prepared.externalSession },
        holding: false,
        status: opened.refusal ? "error" : void 0,
        failure: null,
        refusal: opened.refusal
      };
    }
    return opened ? { config, holding: true, status: "error", failure: opened.failed, refusal: null } : { config, holding: true, status: "connecting", failure: null, refusal: null };
  }, [needs, config, opened]);
}

// src/viewer/hooks/collaboration/useCollaborativeState.ts
function useCollaborativeState({
  config: requested,
  canvasWidth,
  canvasHeight
}) {
  const ownedSession = useOwnedCollaboration(requested);
  const config = ownedSession.config;
  const userColor = pptx.sanitizeColor(config?.userColor, "#6366f1");
  const session = useCollaborationSession({ config: ownedSession.holding ? void 0 : config });
  const { awareness, doc, clientId, synced, retry } = session;
  const refusal = ownedSession.refusal ?? session.refusal;
  const status = ownedSession.status ?? session.status;
  const failure = ownedSession.status ? ownedSession.failure : session.failure;
  const { remoteUsers, broadcastPresence } = usePresenceTracking({
    awareness,
    localClientId: clientId,
    userName: config?.userName ?? "",
    userColor,
    userAvatar: config?.userAvatar,
    role: config?.role,
    canvasWidth,
    canvasHeight
  });
  const [writeBack, reportWriteBack] = React19.useState();
  const connectedCount = status === "connected" ? remoteUsers.length + 1 : remoteUsers.length;
  return React19.useMemo(
    () => config ? {
      status,
      failure,
      remoteUsers,
      broadcastPresence,
      connectedCount,
      config,
      doc,
      synced,
      retry,
      refusal,
      clientId,
      writeBack,
      reportWriteBack
    } : null,
    [
      status,
      failure,
      remoteUsers,
      broadcastPresence,
      connectedCount,
      config,
      doc,
      synced,
      retry,
      refusal,
      clientId,
      writeBack
    ]
  );
}
var CollaborationContext = /* @__PURE__ */ React19.createContext(null);
function useCollaboration() {
  return React19.useContext(CollaborationContext);
}
function CollaborationProvider({
  config,
  canvasWidth,
  canvasHeight,
  children
}) {
  const value = useCollaborativeState({
    config,
    canvasWidth,
    canvasHeight
  });
  return /* @__PURE__ */ jsxRuntime.jsx(CollaborationContext.Provider, { value, children });
}
function RemoteUserCursors({
  remoteUsers,
  activeSlideIndex,
  canvasWidth,
  canvasHeight
}) {
  const visibleUsers = remoteUsers.filter(
    (u) => u.activeSlideIndex === activeSlideIndex && (u.cursorX !== 0 || u.cursorY !== 0)
  );
  if (visibleUsers.length === 0) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "svg",
    {
      "data-testid": "remote-user-cursors",
      "data-export-ignore": "true",
      className: "absolute inset-0 pointer-events-none",
      style: { zIndex: 9999 },
      width: canvasWidth,
      height: canvasHeight,
      viewBox: `0 0 ${canvasWidth} ${canvasHeight}`,
      "aria-hidden": "true",
      children: visibleUsers.map((user) => /* @__PURE__ */ jsxRuntime.jsxs(
        "g",
        {
          style: {
            transform: `translate(${user.cursorX}px, ${user.cursorY}px)`,
            transition: "transform 90ms linear",
            willChange: "transform"
          },
          "data-testid": `remote-cursor-${user.clientId}`,
          "data-pptx-remote-cursor": user.clientId,
          children: [
            /* @__PURE__ */ jsxRuntime.jsx(
              "path",
              {
                d: "M0 0 L0 16 L4.5 12.5 L8 20 L10.5 19 L7 11.5 L12 11 Z",
                fill: user.userColor,
                stroke: "#fff",
                strokeWidth: 1,
                opacity: 0.9
              }
            ),
            /* @__PURE__ */ jsxRuntime.jsxs("g", { transform: "translate(14, 18)", children: [
              /* @__PURE__ */ jsxRuntime.jsx(
                "rect",
                {
                  rx: 3,
                  ry: 3,
                  x: -2,
                  y: -10,
                  width: Math.min(user.userName.length * 7 + 8, 150),
                  height: 16,
                  fill: user.userColor,
                  opacity: 0.85
                }
              ),
              /* @__PURE__ */ jsxRuntime.jsx(
                "text",
                {
                  fill: "#fff",
                  fontSize: 10,
                  fontFamily: "system-ui, sans-serif",
                  fontWeight: 500,
                  dominantBaseline: "central",
                  y: -2,
                  x: 2,
                  children: user.userName.length > 20 ? `${user.userName.slice(0, 18)}...` : user.userName
                }
              )
            ] })
          ]
        },
        user.clientId
      ))
    }
  );
}
function useSheetDismissDrag(onClose, threshold = 120) {
  const [dragY, setDragY] = React19.useState(0);
  const [dragging, setDragging] = React19.useState(false);
  const startRef = React19.useRef(null);
  const onPointerDown = React19.useCallback((e) => {
    startRef.current = e.clientY;
    setDragging(true);
    e.target.setPointerCapture?.(e.pointerId);
  }, []);
  const onPointerMove = React19.useCallback((e) => {
    if (startRef.current === null) {
      return;
    }
    setDragY(Math.max(0, e.clientY - startRef.current));
  }, []);
  const onPointerUp = React19.useCallback(
    (e) => {
      if (startRef.current === null) {
        return;
      }
      const delta = e.clientY - startRef.current;
      startRef.current = null;
      setDragging(false);
      e.target.releasePointerCapture?.(e.pointerId);
      if (delta > threshold) {
        onClose();
      }
      setDragY(0);
    },
    [onClose, threshold]
  );
  return {
    dragY,
    dragging,
    handlers: { onPointerDown, onPointerMove, onPointerUp, onPointerCancel: onPointerUp }
  };
}

// src/viewer/hooks/explicit-slide-history.ts
function historyElementContent(element) {
  return {
    ...element,
    // Saving refreshes these archive-only fields in place. They are needed by
    // serialization, but neither one represents a user edit.
    rawXml: void 0,
    shapeId: void 0,
    ...element.type === "group" ? { children: element.children.map(historyElementContent) } : {}
  };
}
function serializeHistoryDocument(snapshot) {
  return JSON.stringify({
    width: snapshot.width,
    height: snapshot.height,
    sections: snapshot.sections?.map(({ collapsed: _collapsed, ...section }) => section),
    slides: snapshot.slides.map((slide) => ({
      ...slide,
      rawXml: void 0,
      elements: slide.elements.map(historyElementContent)
    })),
    templateElementsBySlideId: Object.fromEntries(
      Object.entries(snapshot.templateElementsBySlideId).map(([slideId, elements]) => [
        slideId,
        elements.map(historyElementContent)
      ])
    ),
    // A theme pick that changes nothing on the slides is still an edit, and an undo step.
    theme: snapshot.theme
  });
}
function withMasterPathsIn(snapshot, paths) {
  const { theme, ...rest } = snapshot;
  if (!theme?.masterThemePaths) {
    return snapshot;
  }
  const { masterThemePaths, ...parts } = theme;
  const kept = Object.entries(masterThemePaths).filter(([path]) => paths.has(path));
  const next = kept.length > 0 ? { ...parts, masterThemePaths: Object.fromEntries(kept) } : parts;
  return Object.keys(next).length > 0 ? { ...rest, theme: next } : rest;
}
function differsOnlyInMasterSet(previous, next) {
  const before = Object.keys(previous.theme?.masterThemePaths ?? {});
  const after = new Set(Object.keys(next.theme?.masterThemePaths ?? {}));
  if (before.length === after.size && before.every((path) => after.has(path))) {
    return false;
  }
  const shared = new Set(before.filter((path) => after.has(path)));
  return serializeHistoryDocument(withMasterPathsIn(previous, shared)) === serializeHistoryDocument(withMasterPathsIn(next, shared));
}
function recordExplicitSlideUpdate(history, previous, before, label) {
  if (previous && serializeHistoryDocument(previous) !== serializeHistoryDocument(before)) {
    history.record(chunkK5KZYY7I_js.cloneHistorySnapshot(previous), previous.actionLabel);
  }
  history.record({ ...chunkK5KZYY7I_js.cloneHistorySnapshot(before), actionLabel: label }, label);
}

// src/viewer/hooks/history-change-tracker.ts
var HistoryChangeTracker = class {
  #history;
  #onDirty;
  #baseline = null;
  #serialized = "";
  /**
   * Set while the baseline is ahead of the screen: renders below `nonce` are stale. With `shown`
   * the render of that nonce is the baseline; otherwise it is examined like any other.
   */
  #ahead = null;
  /** The edit nonce of the last examined render. */
  #seenNonce = 0;
  /** Cheap structural hash of the last examined render; see {@link gateOf}. */
  #gate = "";
  /** The document objects last examined, so a slide change costs no deep comparison. */
  #examined = null;
  constructor(options) {
    this.#history = options.history;
    this.#onDirty = options.onDirty;
  }
  /** `document` was rendered before the last undo, redo or commit reached the screen. */
  #isStale(document2) {
    return this.#ahead !== null && document2.editNonce < this.#ahead.nonce;
  }
  /**
   * A render was committed. Returns false when it needs no examination: it is stale, or it only
   * puts the baseline on screen.
   */
  arrived(document2) {
    if (this.#isStale(document2)) {
      return false;
    }
    const showsBaseline = Boolean(this.#ahead?.shown) && document2.editNonce === this.#ahead?.nonce;
    this.#ahead = null;
    if (showsBaseline) {
      this.#gate = gateOf(document2);
      this.#seenNonce = document2.editNonce;
      this.#examined = null;
    }
    return !showsBaseline;
  }
  /** Record `document` as a change if it differs from the baseline; `quiet` reports no edit. */
  examine(document2, quiet = false) {
    const gate = gateOf(document2);
    this.#seenNonce = document2.editNonce;
    if (gate === this.#gate) {
      return;
    }
    this.#gate = gate;
    const key = `${document2.pointerKey}|${document2.editNonce}|${document2.canvasSize.width}x${document2.canvasSize.height}`;
    const examined = this.#examined;
    this.#examined = { key, document: document2 };
    if (examined?.key === key && sameDocumentObjects(examined.document, document2)) {
      this.#moveTo(document2.activeSlideIndex);
      return;
    }
    const snapshot = document2.snapshot();
    const serialized = serializeHistoryDocument(snapshot);
    if (serialized === this.#serialized) {
      this.#moveTo(snapshot.activeSlideIndex);
      return;
    }
    const previous = this.#baseline;
    this.#baseline = snapshot;
    this.#serialized = serialized;
    if (!previous || differsOnlyInMasterSet(previous, snapshot)) {
      return;
    }
    if (!quiet) {
      this.#onDirty();
    }
    this.#history.record(previous, previous.actionLabel);
  }
  /**
   * Record every change made so far, on screen or only queued for it, and return the document as
   * it is now. `document` is the last committed render, `liveSlides` the logical deck, which may
   * be ahead of it, and `editNonce` the number of edits committed so far.
   */
  settle(document2, liveSlides, editNonce) {
    const now = this.current(document2, liveSlides, editNonce);
    if (this.#ahead?.shown && editNonce === this.#ahead.nonce) {
      return now;
    }
    this.examine(now);
    if (editNonce > document2.editNonce) {
      this.#ahead = { nonce: editNonce, shown: false };
      this.#gate = "";
      this.#examined = null;
    }
    return now;
  }
  /**
   * A save landed: the deck as it is now is the baseline. An edit that was still waiting to be
   * recorded is recorded first, without reporting the saved document as changed.
   */
  saved(document2, liveSlides, editNonce) {
    const now = this.current(document2, liveSlides, editNonce);
    if (editNonce > this.#seenNonce && !this.#ahead?.shown) {
      this.examine(now, true);
    }
    this.rebase(now.snapshot());
  }
  /** Where the document stands: the render, unless an undo or a queued edit is ahead of it. */
  current(document2, liveSlides, editNonce) {
    const baseline = this.#isStale(document2) ? this.#baseline : null;
    const slides = liveSlides ?? baseline?.slides ?? document2.slides;
    if (!baseline && slides === document2.slides) {
      return { ...document2, editNonce };
    }
    return {
      ...document2,
      slides,
      activeSlideIndex: baseline?.activeSlideIndex ?? document2.activeSlideIndex,
      editNonce,
      snapshot: () => ({
        ...baseline ? chunkK5KZYY7I_js.cloneHistorySnapshot(baseline) : document2.snapshot(),
        slides: slides.map(chunkK5KZYY7I_js.cloneSlide)
      })
    };
  }
  /** The baseline is now `snapshot`, which the render with `editNonce` will show. */
  adopt(snapshot, editNonce) {
    this.#baseline = chunkK5KZYY7I_js.cloneHistorySnapshot(snapshot);
    this.#serialized = serializeHistoryDocument(snapshot);
    this.#ahead = { nonce: editNonce, shown: true };
  }
  /** Record the explicit step from `before` to `after`, and first any change still pending. */
  commit(before, after, label, editNonce) {
    recordExplicitSlideUpdate(this.#history, this.#baseline, before, label);
    this.adopt(after, editNonce);
    this.#ahead = { nonce: editNonce, shown: false };
  }
  /** Take `snapshot` as the baseline without a step: the deck was loaded or saved. */
  rebase(snapshot) {
    this.#baseline = snapshot;
    this.#serialized = snapshot ? serializeHistoryDocument(snapshot) : "";
  }
  /** Start over for another document. */
  reset(snapshot) {
    this.rebase(snapshot);
    this.#examined = null;
    this.#ahead = null;
  }
  /** Keep the baseline's index current, so an undo returns to the slide that was edited. */
  #moveTo(activeSlideIndex) {
    if (this.#baseline && this.#baseline.activeSlideIndex !== activeSlideIndex) {
      this.#baseline = { ...this.#baseline, activeSlideIndex };
    }
  }
};
function gateOf(document2) {
  const { slides, activeSlideIndex, canvasSize, editNonce, pointerKey } = document2;
  return `${pointerKey}|${editNonce}|${slides.length}|${activeSlideIndex}|${canvasSize.width}x${canvasSize.height}|${slides.map((slide) => `${slide.id}:${slide.elements.length}`).join("/")}`;
}
function sameDocumentObjects(a, b) {
  return a.slides === b.slides && a.templates === b.templates && a.theme === b.theme && a.slideMasters === b.slideMasters;
}
var POLL_INTERVAL_MS = 16;
function usePointerReleaseWakeup(hasActivePointerInteraction) {
  const [pointerReleaseNonce, setPointerReleaseNonce] = React19.useState(0);
  const gateRef = React19.useRef(hasActivePointerInteraction);
  const timerRef = React19.useRef(null);
  React19.useEffect(() => {
    gateRef.current = hasActivePointerInteraction;
  }, [hasActivePointerInteraction]);
  const deferUntilPointerReleased = React19.useCallback(() => {
    if (timerRef.current !== null) {
      return;
    }
    const poll = () => {
      if (gateRef.current()) {
        timerRef.current = setTimeout(poll, POLL_INTERVAL_MS);
        return;
      }
      timerRef.current = null;
      setPointerReleaseNonce((previous) => previous + 1);
    };
    timerRef.current = setTimeout(poll, POLL_INTERVAL_MS);
  }, []);
  React19.useEffect(() => {
    return () => {
      if (timerRef.current !== null) {
        clearTimeout(timerRef.current);
        timerRef.current = null;
      }
    };
  }, []);
  return { pointerReleaseNonce, deferUntilPointerReleased };
}

// src/viewer/hooks/useEditorHistory.ts
function useEditorHistory(input) {
  const {
    slides,
    slidesRef,
    sections,
    setSections,
    canvasSize,
    activeSlideIndex,
    templateElementsBySlideId,
    loading,
    error,
    maxHistoryEntries,
    hasActivePointerInteraction,
    pointerCommitNonce,
    onDirty,
    theme,
    slideMasters,
    onRestoreTheme,
    setSlides,
    setCanvasSize,
    setActiveSlideIndex,
    setTemplateElementsBySlideId,
    setSelectedElementId,
    setSelectedElementIds
  } = input;
  const [history] = React19.useState(() => pptx.createEditorHistoryController());
  const historyState = useController(history);
  const trackingHeldRef = React19.useRef(false);
  const [editCommitNonce, setEditCommitNonce] = React19.useState(0);
  const editNonceRef = React19.useRef(0);
  const { pointerReleaseNonce, deferUntilPointerReleased } = usePointerReleaseWakeup(
    hasActivePointerInteraction
  );
  React19.useEffect(() => {
    if (maxHistoryEntries !== void 0) {
      history.setMaxDepth(maxHistoryEntries);
    }
  }, [history, maxHistoryEntries]);
  const buildHistorySnapshot = React19.useCallback(
    (actionLabel) => {
      const recordedTheme = pptx.historyTheme(theme, slideMasters);
      return {
        width: canvasSize.width,
        height: canvasSize.height,
        activeSlideIndex,
        slides: slides.map(chunkK5KZYY7I_js.cloneSlide),
        ...sections ? { sections: structuredClone(sections) } : {},
        templateElementsBySlideId: chunkK5KZYY7I_js.cloneTemplateElementsBySlideId(templateElementsBySlideId),
        ...recordedTheme ? { theme: recordedTheme } : {},
        ...actionLabel ? { actionLabel } : {}
      };
    },
    [
      activeSlideIndex,
      canvasSize,
      sections,
      slideMasters,
      slides,
      templateElementsBySlideId,
      theme
    ]
  );
  const applyHistorySnapshot = React19.useCallback(
    (snapshot) => {
      const maxSlideIndex = Math.max(snapshot.slides.length - 1, 0);
      setCanvasSize({
        width: snapshot.width,
        height: snapshot.height
      });
      setSlides(snapshot.slides.map(chunkK5KZYY7I_js.cloneSlide));
      if (snapshot.sections) setSections?.(structuredClone(snapshot.sections));
      setTemplateElementsBySlideId(
        chunkK5KZYY7I_js.cloneTemplateElementsBySlideId(snapshot.templateElementsBySlideId)
      );
      setActiveSlideIndex(Math.min(snapshot.activeSlideIndex, maxSlideIndex));
      setSelectedElementIds([]);
      setSelectedElementId(null);
    },
    [
      setActiveSlideIndex,
      setCanvasSize,
      setSelectedElementId,
      setSelectedElementIds,
      setSections,
      setSlides,
      setTemplateElementsBySlideId
    ]
  );
  const onDirtyRef = React19.useRef(onDirty);
  React19.useEffect(() => {
    onDirtyRef.current = onDirty;
  }, [onDirty]);
  const untrackedDepthRef = React19.useRef(0);
  const nextEditNonce = React19.useCallback(() => {
    editNonceRef.current += 1;
    setEditCommitNonce(editNonceRef.current);
    return editNonceRef.current;
  }, []);
  const markDirty = React19.useCallback(() => {
    if (untrackedDepthRef.current > 0) {
      return;
    }
    nextEditNonce();
    onDirtyRef.current?.();
  }, [nextEditNonce]);
  const [tracker] = React19.useState(
    () => new HistoryChangeTracker({ history, onDirty: () => onDirtyRef.current?.() })
  );
  const rendered = {
    slides,
    sections,
    activeSlideIndex,
    canvasSize,
    templates: templateElementsBySlideId,
    theme,
    slideMasters,
    editNonce: editCommitNonce,
    pointerKey: `${pointerCommitNonce}|${pointerReleaseNonce}`,
    snapshot: buildHistorySnapshot
  };
  const untracked = loading || Boolean(error);
  const renderedRef = React19.useRef({ document: rendered, untracked });
  useIsomorphicLayoutEffect(() => {
    renderedRef.current = { document: rendered, untracked };
  });
  const onRestoreThemeRef = React19.useRef(onRestoreTheme);
  React19.useEffect(() => {
    onRestoreThemeRef.current = onRestoreTheme;
  }, [onRestoreTheme]);
  const restoreTheme = React19.useCallback(
    (current, target) => {
      const crossed = pptx.crossedHistoryTheme(current.theme, target.theme);
      if (crossed) {
        onRestoreThemeRef.current?.(crossed);
      }
    },
    []
  );
  const withoutUndoStep = React19.useCallback((apply) => {
    untrackedDepthRef.current += 1;
    try {
      apply();
    } finally {
      untrackedDepthRef.current -= 1;
    }
  }, []);
  const stepHistory = React19.useCallback(
    (direction) => {
      const { document: document2, untracked: blocked } = renderedRef.current;
      const live = slidesRef?.current;
      const nonce = editNonceRef.current;
      const now = blocked || trackingHeldRef.current ? tracker.current(document2, live, nonce) : tracker.settle(document2, live, nonce);
      const { canUndo, canRedo } = history.getSnapshot();
      if (!(direction === "undo" ? canUndo : canRedo)) {
        return;
      }
      const currentSnapshot = now.snapshot();
      const result = history[direction](currentSnapshot);
      if (!result) {
        return;
      }
      const target = chunkK5KZYY7I_js.cloneHistorySnapshot(result.snapshot);
      tracker.adopt(target, nextEditNonce());
      applyHistorySnapshot(target);
      restoreTheme(currentSnapshot, target);
      onDirtyRef.current?.();
    },
    [applyHistorySnapshot, history, nextEditNonce, restoreTheme, slidesRef, tracker]
  );
  const handleUndo = React19.useCallback(() => stepHistory("undo"), [stepHistory]);
  const handleRedo = React19.useCallback(() => stepHistory("redo"), [stepHistory]);
  const resetHistory = React19.useCallback(
    (initialSnapshot) => {
      history.clear();
      tracker.reset(initialSnapshot ? chunkK5KZYY7I_js.cloneHistorySnapshot(initialSnapshot) : null);
    },
    [history, tracker]
  );
  React19.useEffect(() => {
    if (untracked || !tracker.arrived(rendered) || trackingHeldRef.current) {
      return;
    }
    if (hasActivePointerInteraction()) {
      deferUntilPointerReleased();
      return;
    }
    tracker.examine(rendered);
  }, [
    activeSlideIndex,
    buildHistorySnapshot,
    canvasSize.height,
    canvasSize.width,
    deferUntilPointerReleased,
    editCommitNonce,
    hasActivePointerInteraction,
    pointerCommitNonce,
    pointerReleaseNonce,
    slides,
    slideMasters,
    templateElementsBySlideId,
    theme,
    tracker,
    untracked
  ]);
  const recordSlidesCommit = (nextSlides, label, beforeSlides = slides, nextSlideMasters) => {
    const before = { ...buildHistorySnapshot(), slides: beforeSlides.map(chunkK5KZYY7I_js.cloneSlide) };
    const { theme: beforeTheme, ...unthemed } = before;
    const afterTheme = nextSlideMasters ? pptx.historyTheme(theme, nextSlideMasters) : beforeTheme;
    const after = {
      ...unthemed,
      slides: nextSlides.map(chunkK5KZYY7I_js.cloneSlide),
      ...afterTheme ? { theme: afterTheme } : {}
    };
    tracker.commit(before, after, label, nextEditNonce());
  };
  const commitSlides = (nextSlides, label, beforeSlides = slides, nextSlideMasters) => {
    recordSlidesCommit(nextSlides, label, beforeSlides, nextSlideMasters);
    setSlides(nextSlides);
    onDirtyRef.current?.();
  };
  const holdTracking = React19.useCallback((held) => {
    trackingHeldRef.current = held;
  }, []);
  const markSaved = React19.useCallback(() => {
    tracker.saved(renderedRef.current.document, slidesRef?.current, editNonceRef.current);
  }, [slidesRef, tracker]);
  return {
    commitSlides,
    recordSlidesCommit,
    holdTracking,
    canUndo: historyState.canUndo,
    canRedo: historyState.canRedo,
    undoLabel: historyState.undoLabel,
    redoLabel: historyState.redoLabel,
    handleUndo,
    handleRedo,
    resetHistory,
    forgetHistory: history.forget,
    attachCollaboration: history.attachCollaboration,
    markDirty,
    markSaved,
    withoutUndoStep,
    buildHistorySnapshot
  };
}
function useViewerStore(store, selector, isEqual = Object.is) {
  const cache = React19.useRef(null);
  const getSnapshot2 = React19.useCallback(() => {
    const state = store.getState();
    const last = cache.current;
    if (last && Object.is(last.state, state)) {
      return last.value;
    }
    const next = selector(state);
    const value = last && isEqual(last.value, next) ? last.value : next;
    cache.current = { state, value };
    return value;
  }, [store, selector, isEqual]);
  const subscribe2 = React19.useCallback(
    (onStoreChange) => store.subscribe(onStoreChange),
    [store]
  );
  return React19.useSyncExternalStore(subscribe2, getSnapshot2, getSnapshot2);
}
var useBeforePaintEffect = typeof window === "undefined" ? React19.useEffect : React19.useLayoutEffect;
function useViewportFit(canvasSize, viewportRef, options, viewportNode) {
  const [editorDimensions, setEditorDimensions] = React19.useState(null);
  const { maxFitScale } = pptx.resolveViewportFitOptions(options, pptx.editorViewportFitFor(Infinity));
  const hostPadding = options.fitPadding;
  const effectiveEditorDimensions = editorDimensions ?? canvasSize;
  const { scale: fitScale } = pptx.calculateViewportFit({
    viewportWidth: effectiveEditorDimensions.width,
    viewportHeight: effectiveEditorDimensions.height,
    canvasWidth: canvasSize.width,
    canvasHeight: canvasSize.height,
    maxFitScale
  });
  useBeforePaintEffect(() => {
    if (viewportNode === null) {
      return;
    }
    let stopObserving = null;
    let raf = 0;
    const measure = (client) => {
      const { availableWidth: width, availableHeight: height } = pptx.calculateViewportFit({
        viewportWidth: client.width,
        viewportHeight: client.height,
        canvasWidth: canvasSize.width,
        canvasHeight: canvasSize.height,
        // The host's padding when it gave one, else the width-aware editor default.
        ...pptx.resolveViewportFitOptions(
          { fitPadding: hostPadding },
          pptx.editorViewportFitFor(client.width)
        )
      });
      if (width > 0 && height > 0) {
        setEditorDimensions({ width, height });
      }
    };
    const attach = () => {
      const element = viewportNode ?? viewportRef.current;
      if (!element) {
        raf = requestAnimationFrame(attach);
        return;
      }
      stopObserving = pptx.observeViewportClientSize(element, measure);
    };
    attach();
    return () => {
      cancelAnimationFrame(raf);
      stopObserving?.();
    };
  }, [viewportRef, viewportNode, canvasSize.width, canvasSize.height, hostPadding]);
  return { editorDimensions, setEditorDimensions, effectiveEditorDimensions, fitScale };
}
function useViewportNode() {
  const viewportRef = React19.useRef(null);
  const [viewportNode, setViewportNode] = React19.useState(void 0);
  const previousNode = React19.useRef(void 0);
  const setCanvasViewportNode = React19.useCallback((node) => {
    viewportRef.current = node;
    if (previousNode.current !== node) {
      previousNode.current = node;
      setViewportNode(node);
    }
  }, []);
  React19.useLayoutEffect(() => {
    if (viewportRef.current !== null || previousNode.current !== void 0) {
      setCanvasViewportNode(viewportRef.current);
    }
  });
  return { viewportRef, viewportNode, setCanvasViewportNode };
}

// src/viewer/hooks/useZoomViewport.ts
var selectZoom = (state) => state.zoom;
function useZoomViewport({
  canvasSize,
  selectedElements,
  fitPadding,
  maxFitScale,
  dragPans = false,
  activeSlideId
}) {
  const editWrapperRef = React19.useRef(null);
  const canvasStageRef = React19.useRef(null);
  const { viewportRef: canvasViewportRef, viewportNode, setCanvasViewportNode } = useViewportNode();
  const renderScaleRef = React19.useRef(1);
  const storeRef = React19.useRef(null);
  storeRef.current ??= pptx.createViewerZoomStore();
  const store = storeRef.current;
  const scale = useViewerStore(store, selectZoom);
  const setScale = React19.useCallback(
    (next) => store.dispatch({ type: "set-zoom", zoom: next }),
    [store]
  );
  const { editorDimensions, setEditorDimensions, effectiveEditorDimensions, fitScale } = useViewportFit(canvasSize, canvasViewportRef, { fitPadding, maxFitScale }, viewportNode);
  const editorScale = fitScale * scale;
  React19.useEffect(() => {
    renderScaleRef.current = editorScale;
  }, [editorScale]);
  React19.useEffect(() => {
    store.dispatch({ type: "set-fit-scale", fitScale });
  }, [store, fitScale]);
  const centerBoundsInViewport = React19.useCallback(
    (bounds, nextScale) => {
      const wrapper = editWrapperRef.current;
      const canvasViewport = canvasViewportRef.current;
      if (!wrapper || !canvasViewport) {
        return;
      }
      const target = pptx.selectionScrollTarget(
        bounds,
        fitScale * pptx.clampZoomScale(nextScale),
        { left: canvasViewport.offsetLeft, top: canvasViewport.offsetTop },
        { width: wrapper.clientWidth, height: wrapper.clientHeight }
      );
      wrapper.scrollTo({ ...target, behavior: "smooth" });
    },
    [canvasViewportRef, fitScale]
  );
  const handleZoomIn = React19.useCallback(() => {
    store.dispatch({ type: "zoom-in" });
  }, [store]);
  const handleZoomOut = React19.useCallback(() => {
    store.dispatch({ type: "zoom-out" });
  }, [store]);
  const handleResetZoom = React19.useCallback(() => {
    store.dispatch({ type: "zoom-to-fit" });
  }, [store]);
  const handleZoomToFit = React19.useCallback(() => {
    store.dispatch({ type: "zoom-to-fit" });
  }, [store]);
  const handleZoomToSelection = React19.useCallback(() => {
    const selectionBounds = pptx.selectionZoomBounds(selectedElements);
    if (!selectionBounds) {
      return;
    }
    const nextScale = pptx.zoomToSelectionScale(selectionBounds, effectiveEditorDimensions, fitScale);
    setScale(nextScale);
    window.requestAnimationFrame(() => {
      window.requestAnimationFrame(() => {
        centerBoundsInViewport(selectionBounds, nextScale);
      });
    });
  }, [centerBoundsInViewport, effectiveEditorDimensions, fitScale, selectedElements, setScale]);
  const dragPansRef = React19.useRef(dragPans);
  React19.useEffect(() => {
    dragPansRef.current = dragPans;
  }, [dragPans]);
  React19.useEffect(() => {
    if (viewportNode === null) {
      return;
    }
    let raf = 0;
    let detach = null;
    const attach = () => {
      const viewport = viewportNode ?? canvasViewportRef.current;
      if (!viewport) {
        raf = requestAnimationFrame(attach);
        return;
      }
      detach = pptx.attachViewportNavigation(viewport, {
        getZoom: () => store.getState().zoom,
        setZoom: (zoom) => store.dispatch({ type: "set-zoom", zoom }),
        dragPans: () => dragPansRef.current
      });
    };
    attach();
    return () => {
      cancelAnimationFrame(raf);
      detach?.();
    };
  }, [canvasViewportRef, viewportNode, store]);
  React19.useEffect(() => {
    const viewport = viewportNode ?? canvasViewportRef.current;
    if (viewport) {
      pptx.resetViewportScroll(viewport);
    }
  }, [activeSlideId]);
  const getCanvasPointFromClient = React19.useCallback(
    (clientX, clientY) => {
      const canvasStage = canvasStageRef.current;
      if (!canvasStage) {
        return null;
      }
      const rect = canvasStage.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) {
        return null;
      }
      const x = (clientX - rect.left) / editorScale;
      const y = (clientY - rect.top) / editorScale;
      return {
        x: Math.max(0, Math.min(canvasSize.width, x)),
        y: Math.max(0, Math.min(canvasSize.height, y))
      };
    },
    [canvasSize.height, canvasSize.width, editorScale]
  );
  return {
    editWrapperRef,
    canvasStageRef,
    canvasViewportRef,
    setCanvasViewportNode,
    renderScaleRef,
    scale,
    setScale,
    editorDimensions,
    setEditorDimensions,
    fitScale,
    editorScale,
    handleZoomIn,
    handleZoomOut,
    handleResetZoom,
    handleZoomToFit,
    handleZoomToSelection,
    centerBoundsInViewport,
    getCanvasPointFromClient
  };
}

// src/viewer/hooks/presentation-mode/entrance-animation-timers.ts
function scheduleOpeningAutoPlayGroup(controller, ctx) {
  if (!controller.hasMoreSteps()) {
    return;
  }
  const firstGroup = controller.peekNext();
  if (!firstGroup?.autoAdvance) {
    return;
  }
  const timer = window.setTimeout(() => {
    const group = controller.advance();
    if (!group) {
      return;
    }
    pptx.playGroup(controller, group, ctx);
    pptx.scheduleAutoAdvanceChain(controller, ctx);
  }, firstGroup.autoAdvanceDelayMs ?? 0);
  ctx.timers.push(timer);
}
function scheduleEntranceAnimationTimers(slide, setPresentationAnimations, presentationTimersRef) {
  const entranceAnimations = [...slide.animations || []].filter((animation) => Boolean(animation.entrance)).sort(
    (left, right) => (left.order || Number.MAX_SAFE_INTEGER) - (right.order || Number.MAX_SAFE_INTEGER)
  );
  if (entranceAnimations.length === 0) {
    return;
  }
  setPresentationAnimations(
    entranceAnimations.map((animation) => ({
      elementId: animation.elementId,
      state: "hidden",
      animation
    }))
  );
  entranceAnimations.forEach((animation, animationIndex) => {
    const delay = pptx.computeEntranceAnimationDelay(animation.delayMs, animationIndex);
    const timer = window.setTimeout(() => {
      setPresentationAnimations(
        (previousAnimations) => previousAnimations.map(
          (entry) => entry.elementId === animation.elementId ? { ...entry, state: "visible" } : entry
        )
      );
    }, delay);
    presentationTimersRef.current.push(timer);
  });
}

// src/viewer/hooks/presentation-mode/useAnimationPlayback.ts
function useAnimationPlayback(input) {
  const {
    slides,
    onPlayActionSound,
    showWithAnimation,
    canvasSize,
    themeColorMap,
    pixelateMosaicAnimation
  } = input;
  const animationsEnabled = showWithAnimation !== false;
  const [presentationAnimations, setPresentationAnimations] = React19.useState([]);
  const [presentationElementStates, setPresentationElementStates] = React19.useState(/* @__PURE__ */ new Map());
  const [presentationKeyframesCss, setPresentationKeyframesCss] = React19.useState("");
  const [interactiveTriggerShapeIds, setInteractiveTriggerShapeIds] = React19.useState(
    /* @__PURE__ */ new Set()
  );
  const [hoverTriggerShapeIds, setHoverTriggerShapeIds] = React19.useState(/* @__PURE__ */ new Set());
  const presentationTimersRef = React19.useRef([]);
  const controllerRef = React19.useRef(null);
  const buildRafRef = React19.useRef(null);
  const activeAnimationGroupRef = React19.useRef(pptx.createActiveAnimationGroup());
  const seededCompletedRef = React19.useRef(false);
  const mediaTimeNodeElementIdsRef = React19.useRef(/* @__PURE__ */ new Map());
  const mediaBookmarkTimesMsRef = React19.useRef(
    /* @__PURE__ */ new Map()
  );
  const lastSeedCompletedRef = React19.useRef(false);
  const buildPlaybackContext = React19.useCallback(() => {
    return {
      setStates: setPresentationElementStates,
      timers: presentationTimersRef.current,
      buildHandle: buildRafRef,
      onPlayActionSound,
      // Without the viewer's sound handler only sounds that need no media map or consent play.
      playSound: (soundPath) => pptx.playDeckSound(soundPath, pptx.BUILT_IN_SOUNDS),
      stopSound: pptx.stopDeckSound,
      mediaTimeNodeElementIds: mediaTimeNodeElementIdsRef.current,
      mediaBookmarkTimesMs: mediaBookmarkTimesMsRef.current
    };
  }, [onPlayActionSound]);
  React19.useEffect(() => {
    const timers = presentationTimersRef.current;
    return () => {
      for (const timer of timers) window.clearTimeout(timer);
      timers.length = 0;
      pptx.cancelBuildReveal(buildRafRef);
    };
  }, []);
  const clearPresentationTimers = React19.useCallback(() => {
    pptx.clearPlaybackTimers(buildPlaybackContext(), activeAnimationGroupRef.current);
  }, [buildPlaybackContext]);
  const resetSlideTimeline = React19.useCallback(
    (slideIndex) => {
      pptx.cancelBuildReveal(buildRafRef);
      const slide = slides[slideIndex];
      if (!slide) {
        controllerRef.current = null;
        mediaTimeNodeElementIdsRef.current = /* @__PURE__ */ new Map();
        mediaBookmarkTimesMsRef.current = /* @__PURE__ */ new Map();
        setPresentationElementStates(/* @__PURE__ */ new Map());
        setPresentationKeyframesCss("");
        setInteractiveTriggerShapeIds(/* @__PURE__ */ new Set());
        setHoverTriggerShapeIds(/* @__PURE__ */ new Set());
        return;
      }
      const controller = pptx.PresentationAnimationController.fromSlide(slide, {
        slideHeightPx: canvasSize?.height,
        slideWidthPx: canvasSize?.width,
        themeColorMap,
        pixelateMosaic: pixelateMosaicAnimation
      });
      controllerRef.current = controller;
      mediaTimeNodeElementIdsRef.current = pptx.resolveMediaTimeNodeElementIds(
        slide.nativeAnimations ?? []
      );
      mediaBookmarkTimesMsRef.current = pptx.resolveMediaBookmarkTimesMs(slide.elements);
      setPresentationKeyframesCss(controller.keyframesCss);
      setInteractiveTriggerShapeIds(controller.interactiveTriggerShapeIds);
      setHoverTriggerShapeIds(controller.hoverTriggerShapeIds);
      setPresentationElementStates(controller.computeStates());
    },
    [slides, canvasSize, themeColorMap, pixelateMosaicAnimation]
  );
  const playNextAnimationGroup = React19.useCallback(() => {
    if (!animationsEnabled) {
      return false;
    }
    return pptx.advanceMainSequence(
      controllerRef.current,
      buildPlaybackContext(),
      activeAnimationGroupRef.current
    );
  }, [animationsEnabled, buildPlaybackContext]);
  const handleInteractiveShapeClick = React19.useCallback(
    (shapeId) => {
      const controller = controllerRef.current;
      if (!controller || !controller.hasInteractiveSequence(shapeId)) {
        return false;
      }
      const group = controller.advanceInteractive(shapeId);
      if (!group) {
        return false;
      }
      pptx.playGroup(controller, group, buildPlaybackContext());
      return true;
    },
    [buildPlaybackContext]
  );
  const handleHoverStart = React19.useCallback(
    (shapeId) => {
      if (!animationsEnabled) {
        return false;
      }
      const controller = controllerRef.current;
      if (!controller || !controller.hasHoverSequence(shapeId)) {
        return false;
      }
      controller.resetHover(shapeId);
      const group = controller.advanceHover(shapeId);
      if (!group) {
        return false;
      }
      pptx.playGroup(controller, group, buildPlaybackContext());
      return true;
    },
    [animationsEnabled, buildPlaybackContext]
  );
  const handleHoverEnd = React19.useCallback((shapeId) => {
    const controller = controllerRef.current;
    if (!controller || !controller.hasHoverSequence(shapeId)) {
      return;
    }
    controller.resetHover(shapeId);
  }, []);
  const seedSlideAnimations = React19.useCallback(
    (slideIndex, options) => {
      clearPresentationTimers();
      setPresentationAnimations([]);
      if (!animationsEnabled) {
        controllerRef.current = null;
        setPresentationElementStates(/* @__PURE__ */ new Map());
        setPresentationKeyframesCss("");
        setInteractiveTriggerShapeIds(/* @__PURE__ */ new Set());
        setHoverTriggerShapeIds(/* @__PURE__ */ new Set());
        return;
      }
      resetSlideTimeline(slideIndex);
      seededCompletedRef.current = false;
      lastSeedCompletedRef.current = options?.completed === true;
      if (options?.completed) {
        const seeded = controllerRef.current;
        if (seeded) {
          seededCompletedRef.current = seeded.hasMoreSteps();
          seeded.completeAll();
          setPresentationElementStates(seeded.computeStates());
        }
      }
    },
    [animationsEnabled, clearPresentationTimers, resetSlideTimeline]
  );
  const startSlideAnimations = React19.useCallback(
    (slideIndex) => {
      if (!animationsEnabled || lastSeedCompletedRef.current) {
        return;
      }
      const slide = slides[slideIndex];
      if (!slide) {
        return;
      }
      const controller = controllerRef.current;
      if (controller) {
        const ctx = buildPlaybackContext();
        scheduleOpeningAutoPlayGroup(controller, ctx);
      }
      scheduleEntranceAnimationTimers(slide, setPresentationAnimations, presentationTimersRef);
    },
    [animationsEnabled, slides, buildPlaybackContext]
  );
  const runPresentationEntranceAnimations = React19.useCallback(
    (slideIndex, options) => {
      seedSlideAnimations(slideIndex, options);
      startSlideAnimations(slideIndex);
    },
    [seedSlideAnimations, startSlideAnimations]
  );
  return {
    presentationAnimations,
    presentationElementStates,
    presentationKeyframesCss,
    interactiveTriggerShapeIds,
    hoverTriggerShapeIds,
    clearPresentationTimers,
    playNextAnimationGroup,
    handleInteractiveShapeClick,
    handleHoverStart,
    handleHoverEnd,
    runPresentationEntranceAnimations,
    seedSlideAnimations,
    startSlideAnimations,
    isSeededCompleted: () => seededCompletedRef.current,
    presentationTimersRef
  };
}
var AUDIENCE_HASH = pptx.PRESENTATION_HASH;
function parseAudienceNonce() {
  return pptx.parseAudienceNonce();
}
function isAudienceTab() {
  return window.location.hash.startsWith(AUDIENCE_HASH);
}
function usePresenterWindow(input) {
  const { isPresenterMode, content, snapshot } = input;
  const contentRef = React19.useRef(content);
  contentRef.current = content;
  const onHandoffErrorRef = React19.useRef(input.onHandoffError);
  onHandoffErrorRef.current = input.onHandoffError;
  const [session] = React19.useState(
    () => pptx.createPresenterSessionController({
      ...pptx.presenterSessionHostDeps(input.presenterSession),
      getSource: () => contentRef.current,
      onHandoffError: (error) => {
        const report = onHandoffErrorRef.current;
        if (report) report(error);
        else console.error(error);
      }
    })
  );
  const { audienceOpen } = useController(session);
  React19.useEffect(() => {
    if (isPresenterMode) {
      session.setSnapshot(snapshot);
    }
  }, [session, snapshot, isPresenterMode]);
  React19.useEffect(() => {
    if (!isPresenterMode) {
      session.closeAudience();
    }
  }, [session, isPresenterMode]);
  React19.useEffect(() => () => session.dispose(), [session]);
  return {
    openAudienceWindow: session.openAudience,
    closeAudienceWindow: session.closeAudience,
    isAudienceWindowOpen: React19.useCallback(() => audienceOpen, [audienceOpen]),
    syncSlideToAudience: React19.useCallback(
      (slideIndex) => session.updateSnapshot({ slideIndex }),
      [session]
    ),
    syncStateToAudience: session.setSnapshot,
    swapDisplays: session.swapDisplays
  };
}
function useAudienceMode(input) {
  const {
    mode: _mode,
    onSetMode,
    onSetActiveSlideIndex,
    containerRef,
    onSnapshot,
    onPresenterEnded
  } = input;
  const initialised = React19.useRef(false);
  React19.useEffect(() => {
    if (!isAudienceTab()) {
      return;
    }
    if (initialised.current) {
      return;
    }
    initialised.current = true;
    onSetMode("present");
    const requestAudienceFullscreen = () => {
      const wrapper = containerRef.current;
      if (!document.fullscreenElement && wrapper?.requestFullscreen) {
        void wrapper.requestFullscreen().catch(() => void 0);
      }
    };
    document.addEventListener("pointerdown", requestAudienceFullscreen, { once: true });
    document.addEventListener("keydown", requestAudienceFullscreen, { once: true });
    return () => {
      document.removeEventListener("pointerdown", requestAudienceFullscreen);
      document.removeEventListener("keydown", requestAudienceFullscreen);
    };
  }, [containerRef, onSetMode]);
  const handlersRef = React19.useRef({ onSetActiveSlideIndex, onSnapshot, onPresenterEnded });
  const presenterSessionRef = React19.useRef(input.presenterSession);
  handlersRef.current = { onSetActiveSlideIndex, onSnapshot, onPresenterEnded };
  React19.useEffect(() => {
    if (!isAudienceTab()) {
      return;
    }
    const session = pptx.createPresenterSessionController({
      ...pptx.presenterSessionHostDeps(presenterSessionRef.current),
      onAudienceSnapshot: (snapshot) => handlersRef.current.onSnapshot?.(snapshot),
      onAudienceSlide: (index) => handlersRef.current.onSetActiveSlideIndex(index),
      // Never fall back to edit mode: a tab the browser refuses to close
      // would otherwise show the full editing chrome to the room. Raise the
      // end-of-slide-show screen instead.
      onAudienceExit: () => {
        if (pptx.endAudienceDisplay(window)) {
          handlersRef.current.onPresenterEnded?.();
        }
      }
    });
    session.connect();
    return () => session.dispose();
  }, []);
}
function usePresentationKeyboard(input) {
  const wheelBufferRef = React19.useRef(pptx.createWheelStepBuffer());
  const {
    mode,
    movePresentationSlide,
    navigateToSlide,
    slideCount,
    showSlideIndexes,
    onSetMode,
    onSetPointerTool,
    onEraseAnnotations,
    onToggleInkMarkup,
    onToggleToolbar,
    onShowAllSlides,
    onToggleSubtitles,
    onToggleAutoAdvance,
    onToggleBlackScreen,
    onToggleWhiteScreen,
    finishRehearsal
  } = input;
  const keyBufferRef = React19.useRef(pptx.createPresentationKeyBuffer());
  useIsomorphicLayoutEffect(() => {
    if (mode !== "present" || !pptx.acceptsPresentationInput()) {
      keyBufferRef.current = pptx.createPresentationKeyBuffer();
      return;
    }
    const handleKeyDown = (event) => {
      const mapped = pptx.mapPresentationKey(event, keyBufferRef.current);
      if (mapped.action === "none") {
        return;
      }
      event.preventDefault();
      switch (mapped.action) {
        case "end":
          finishRehearsal();
          onSetMode("edit");
          return;
        case "next":
          movePresentationSlide(1);
          return;
        case "previous":
          movePresentationSlide(-1);
          return;
        case "first": {
          const first = pptx.firstShowSlideIndex(showSlideIndexes);
          navigateToSlide(first ?? 0);
          return;
        }
        case "last": {
          const last = pptx.lastShowSlideIndex(showSlideIndexes);
          navigateToSlide(last ?? Math.max(0, slideCount - 1));
          return;
        }
        case "goto": {
          const index = mapped.slideNumber - 1;
          if (index >= 0 && index < slideCount) {
            navigateToSlide(index);
          }
          return;
        }
        case "pointerTool":
          onSetPointerTool?.(mapped.tool);
          return;
        case "eraseAnnotations":
          onEraseAnnotations?.();
          return;
        case "toggleInkMarkup":
          onToggleInkMarkup?.();
          return;
        case "toggleChrome":
          onToggleToolbar?.();
          return;
        case "showAllSlides":
          onShowAllSlides?.();
          return;
        case "toggleAutoAdvance":
          onToggleAutoAdvance?.();
          return;
        case "toggleSubtitles":
          onToggleSubtitles?.();
          return;
        case "toggleBlackScreen":
          onToggleBlackScreen?.();
          return;
        case "toggleWhiteScreen":
          onToggleWhiteScreen?.();
          break;
      }
    };
    const handleWheel = (event) => {
      if (mode !== "present" || !pptx.acceptsPresentationInput()) {
        return;
      }
      const mapped = pptx.mapPresentationWheel(event, wheelBufferRef.current);
      if (mapped.intent === "next-slide") {
        event.preventDefault();
        movePresentationSlide(1);
      } else if (mapped.intent === "previous-slide") {
        event.preventDefault();
        movePresentationSlide(-1);
      }
    };
    window.addEventListener("keydown", handleKeyDown);
    window.addEventListener("wheel", handleWheel, { passive: false });
    return () => {
      window.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("wheel", handleWheel);
    };
  }, [
    mode,
    movePresentationSlide,
    navigateToSlide,
    slideCount,
    showSlideIndexes,
    onSetMode,
    onSetPointerTool,
    onEraseAnnotations,
    onToggleInkMarkup,
    onToggleToolbar,
    onShowAllSlides,
    onToggleSubtitles,
    onToggleAutoAdvance,
    onToggleBlackScreen,
    onToggleWhiteScreen,
    finishRehearsal
  ]);
}
function useRehearsalTimings(input) {
  const {
    containerRef,
    onSetMode,
    onSaveRehearsalTimings,
    setPresentationStartTime,
    setPresenterMode
  } = input;
  const [controller] = React19.useState(
    () => pptx.createPresentationRehearsalController()
  );
  const state = useController(controller);
  const pendingRef = React19.useRef(false);
  React19.useEffect(() => () => controller.dispose(), [controller]);
  const saveRef = React19.useRef(onSaveRehearsalTimings);
  saveRef.current = onSaveRehearsalTimings;
  const enterRehearsalMode = React19.useCallback(() => {
    setPresenterMode(false);
    controller.discard();
    pendingRef.current = true;
    setPresentationStartTime(Date.now());
    try {
      const wrapper = containerRef.current;
      if (wrapper && typeof wrapper.requestFullscreen === "function") {
        void wrapper.requestFullscreen().catch(() => {
        });
      }
    } catch {
    }
    onSetMode("present");
  }, [containerRef, controller, onSetMode, setPresentationStartTime, setPresenterMode]);
  return {
    rehearsing: state.active,
    recordedTimings: state.timings,
    showRehearsalSummary: state.summaryOpen,
    rehearsalPaused: state.paused,
    slideElapsedMs: state.slideElapsedMs,
    totalElapsedMs: state.totalElapsedMs,
    moveRehearsal: controller.moveTo,
    finishRehearsal: controller.finish,
    cancelRehearsal: React19.useCallback(() => {
      pendingRef.current = false;
      controller.discard();
    }, [controller]),
    beginPendingRehearsal: React19.useCallback(
      (slideIndex) => {
        if (pendingRef.current) {
          pendingRef.current = false;
          controller.start(slideIndex);
        }
      },
      [controller]
    ),
    dismissRehearsalSummary: controller.discard,
    saveRehearsalTimings: React19.useCallback(
      () => saveRef.current?.({ ...controller.save() }),
      [controller]
    ),
    enterRehearsalMode,
    toggleRehearsalPause: controller.togglePause
  };
}
function handlePresentationActionImpl(action, deps) {
  pptx.runPresentationAction(
    action,
    { slideCount: deps.slidesLength, ...deps.elementId ? { elementId: deps.elementId } : {} },
    {
      goToSlide: (slideIndex) => {
        deps.navigateToSlide(slideIndex);
      },
      move: (direction) => {
        deps.movePresentationSlide(direction);
      },
      endShow: () => {
        deps.onSetMode("edit");
      },
      playSound: deps.onPlayActionSound ? (soundPath) => deps.onPlayActionSound?.(soundPath) : void 0,
      lastViewed: deps.onLastViewed,
      customShow: deps.onCustomShow,
      openFile: deps.onOpenFile,
      openPresentation: deps.onOpenPresentation,
      playMedia: deps.onPlayMedia,
      oleVerb: deps.onOleVerb,
      runProgram: deps.onRunProgram
    }
  );
}
function executeSlideTransition(nextSlideIndex, deps) {
  const incomingSlide = deps.slides[nextSlideIndex];
  const transition = deps.transitionOverride ?? (deps.reverse ? deps.slides[deps.currentSlideIndex]?.transition : incomingSlide?.transition);
  const durationMs = deps.playTransition ? pptx.resolveTransitionDurationMs(transition) : 0;
  deps.clearPresentationTimers();
  deps.setPresentationSlideIndex(nextSlideIndex);
  deps.onSetActiveSlideIndex(nextSlideIndex);
  deps.setPresentationSlideVisible(true);
  deps.seedSlideAnimations(nextSlideIndex, { completed: deps.seedCompleted });
  const soundAction = pptx.resolveTransitionSoundAction(transition);
  if (soundAction.kind === "play" && deps.onPlayActionSound) {
    deps.onPlayActionSound(soundAction.soundPath, { loop: soundAction.loop });
  } else if (soundAction.kind === "stop" && deps.onStopActionSound) {
    deps.onStopActionSound();
  }
  if (durationMs > 0 && transition) {
    deps.setTransitionOverlay({
      outgoingSlideIndex: deps.currentSlideIndex,
      incomingSlideIndex: nextSlideIndex,
      transition,
      durationMs
    });
    const timer = window.setTimeout(() => {
      deps.startSlideAnimations(nextSlideIndex);
      deps.scheduleAutoAdvanceForSlide?.(nextSlideIndex);
    }, durationMs);
    deps.presentationTimersRef.current.push(timer);
    return;
  }
  deps.setTransitionOverlay(null);
  deps.startSlideAnimations(nextSlideIndex);
  deps.scheduleAutoAdvanceForSlide?.(nextSlideIndex);
}

// src/viewer/hooks/presentation-mode/useSlideNavigation.ts
function useSlideNavigation(input) {
  const {
    slides,
    visibleSlideIndexes,
    presentationSlideIndex,
    setPresentationSlideIndex,
    setPresentationSlideVisible,
    setTransitionOverlay,
    onSetMode,
    onSetActiveSlideIndex,
    onPlayActionSound,
    onStopActionSound,
    loopContinuously,
    useTimings,
    onAdvancePastLastSlide,
    playNextAnimationGroup,
    clearPresentationTimers,
    seedSlideAnimations,
    startSlideAnimations,
    presentationTimersRef,
    autoAdvanceTimer,
    rehearsing,
    finishRehearsal,
    onLastViewed,
    onCustomShow,
    onOpenFile,
    onOpenPresentation,
    onPlayMedia,
    onOleVerb,
    onRunProgram,
    zoomExcursionRef
  } = input;
  const scheduleAutoAdvanceForSlide = React19.useCallback(
    (slideIndex) => {
      autoAdvanceTimer.schedule(pptx.resolveAutoAdvanceDelayMs(slides[slideIndex], { useTimings }));
    },
    [slides, autoAdvanceTimer, useTimings]
  );
  const movePresentationSlide = React19.useCallback(
    (direction, trigger = "explicit") => {
      const showOrder = visibleSlideIndexes.length > 0 ? visibleSlideIndexes : slides.map((_slide, slideIndex) => slideIndex);
      const current = presentationSlideIndex;
      const transitionTo = (index, options = {}) => executeSlideTransition(index, {
        slides,
        currentSlideIndex: current,
        onPlayActionSound,
        onStopActionSound,
        setPresentationSlideVisible,
        clearPresentationTimers,
        setPresentationSlideIndex,
        onSetActiveSlideIndex,
        seedSlideAnimations,
        startSlideAnimations,
        scheduleAutoAdvanceForSlide: rehearsing ? void 0 : scheduleAutoAdvanceForSlide,
        presentationTimersRef,
        setTransitionOverlay,
        // PowerPoint plays a slide's transition only when advancing into it,
        // and replays the LEAVING slide's transition in reverse when stepping
        // back (a morph glides its shapes back to where they came from).
        playTransition: true,
        ...options
      });
      if (direction === -1) {
        const step2 = pptx.resolveShowBackward({
          currentIndex: current,
          showOrder,
          endOfShow: false,
          seededCompleted: false
        });
        if (step2.kind === "go") {
          transitionTo(step2.index, { reverse: true, seedCompleted: true });
        }
        return;
      }
      const step = pptx.resolveShowForward({
        currentIndex: current,
        currentSlide: slides[current],
        showOrder,
        endOfShow: false,
        fromClick: trigger === "click",
        loop: Boolean(loopContinuously) && !rehearsing,
        endWithBlackSlide: true,
        zoomExcursion: zoomExcursionRef.current,
        advanceBuild: playNextAnimationGroup
      });
      if (step.kind === "go") {
        if (step.zoomReturn) {
          zoomExcursionRef.current = step.zoomReturn.excursion;
          transitionTo(step.index, {
            scheduleAutoAdvanceForSlide,
            transitionOverride: step.zoomReturn.transitionOverride
          });
          return;
        }
        transitionTo(step.index);
        return;
      }
      if (step.kind !== "end-screen" && step.kind !== "exit") {
        return;
      }
      if (rehearsing) {
        finishRehearsal();
        try {
          if (document.fullscreenElement) {
            void document.exitFullscreen().catch(() => {
            });
          }
        } catch {
        }
        onSetMode("edit");
        return;
      }
      onAdvancePastLastSlide?.();
    },
    [
      clearPresentationTimers,
      loopContinuously,
      onAdvancePastLastSlide,
      onPlayActionSound,
      onStopActionSound,
      onSetActiveSlideIndex,
      onSetMode,
      playNextAnimationGroup,
      presentationSlideIndex,
      presentationTimersRef,
      finishRehearsal,
      rehearsing,
      seedSlideAnimations,
      startSlideAnimations,
      scheduleAutoAdvanceForSlide,
      slides,
      visibleSlideIndexes,
      setPresentationSlideVisible,
      setPresentationSlideIndex,
      setTransitionOverlay,
      zoomExcursionRef
    ]
  );
  const navigateToSlide = React19.useCallback(
    (targetIndex, transitionOverride) => {
      if (targetIndex < 0 || targetIndex >= slides.length) {
        return;
      }
      if (targetIndex === presentationSlideIndex) {
        return;
      }
      executeSlideTransition(targetIndex, {
        slides,
        currentSlideIndex: presentationSlideIndex,
        onPlayActionSound,
        onStopActionSound,
        setPresentationSlideVisible,
        clearPresentationTimers,
        setPresentationSlideIndex,
        onSetActiveSlideIndex,
        seedSlideAnimations,
        startSlideAnimations,
        scheduleAutoAdvanceForSlide,
        presentationTimersRef,
        setTransitionOverlay,
        // A jump ENTERS the target slide, so PowerPoint plays that slide's
        // transition exactly as it does for a forward advance - hyperlinks,
        // action buttons, Home/End and "type a number + Enter" all animate.
        // Suppressing it here is why a deck navigated by clicking its own
        // on-slide links (this is how the issue #131 reporter drives their
        // wheel menu) appeared to have no morph at all, while the same
        // transition played fine on PageDown.
        playTransition: true,
        // A Slide Zoom / Section Zoom / Summary Zoom click carries its own
        // `zmPr/@transitionDur`, independent of the destination's own
        // authored transition (see `useZoomNavigation`).
        transitionOverride
      });
    },
    [
      clearPresentationTimers,
      onPlayActionSound,
      onStopActionSound,
      onSetActiveSlideIndex,
      presentationSlideIndex,
      presentationTimersRef,
      seedSlideAnimations,
      startSlideAnimations,
      scheduleAutoAdvanceForSlide,
      slides,
      setPresentationSlideIndex,
      setPresentationSlideVisible,
      setTransitionOverlay
    ]
  );
  const handlePresentationAction = React19.useCallback(
    (action, elementId) => {
      handlePresentationActionImpl(action, {
        elementId,
        movePresentationSlide,
        navigateToSlide,
        onPlayActionSound,
        onSetMode,
        slidesLength: slides.length,
        onLastViewed,
        onCustomShow,
        onOpenFile,
        onOpenPresentation,
        onPlayMedia,
        onOleVerb,
        onRunProgram
      });
    },
    [
      movePresentationSlide,
      navigateToSlide,
      onPlayActionSound,
      onSetMode,
      slides.length,
      onLastViewed,
      onCustomShow,
      onOpenFile,
      onOpenPresentation,
      onPlayMedia,
      onOleVerb,
      onRunProgram
    ]
  );
  return {
    movePresentationSlide,
    navigateToSlide,
    handlePresentationAction,
    scheduleAutoAdvanceForSlide
  };
}
function useZoomNavigation(input) {
  const { slides, navigateToSlide, zoomExcursionRef } = input;
  const handleZoomClick = React19.useCallback(
    (target, returnSlideIndex) => {
      zoomExcursionRef.current = pptx.beginZoomExcursion(target, returnSlideIndex, slides);
      navigateToSlide(
        target.targetSlideIndex,
        pptx.buildZoomTransitionOverride(target.transitionDurationMs)
      );
    },
    [navigateToSlide, slides, zoomExcursionRef]
  );
  const clearZoomReturn = React19.useCallback(() => {
    zoomExcursionRef.current = void 0;
  }, [zoomExcursionRef]);
  return {
    handleZoomClick,
    clearZoomReturn
  };
}
function createCustomShowRunner(deps) {
  let origin = null;
  return {
    runCustomShow(customShowId, returnAfter) {
      const target = deps.getCustomShows().find((show) => show.id === customShowId);
      if (!target) {
        return;
      }
      origin = returnAfter ? { showId: deps.getActiveCustomShowId(), slideIndex: deps.getPresentationSlideIndex() } : null;
      const first = pptx.firstShowSlideIndex(pptx.resolveShowSlideIndexes(deps.getSlides(), target));
      deps.setActiveCustomShowId(customShowId);
      if (first !== void 0) {
        deps.navigateToSlide(first);
      }
    },
    tryReturnFromCustomShow() {
      if (!origin) {
        return false;
      }
      const { showId, slideIndex } = origin;
      origin = null;
      deps.setActiveCustomShowId(showId);
      deps.navigateToSlide(slideIndex);
      return true;
    }
  };
}
function useCustomShowRunner(deps) {
  const depsRef = React19.useRef(deps);
  depsRef.current = deps;
  const runnerRef = React19.useRef(null);
  runnerRef.current ??= createCustomShowRunner({
    getSlides: () => depsRef.current.getSlides(),
    getCustomShows: () => depsRef.current.getCustomShows(),
    getActiveCustomShowId: () => depsRef.current.getActiveCustomShowId(),
    setActiveCustomShowId: (id) => depsRef.current.setActiveCustomShowId(id),
    navigateToSlide: (index) => depsRef.current.navigateToSlide(index),
    getPresentationSlideIndex: () => depsRef.current.getPresentationSlideIndex()
  });
  return runnerRef.current;
}

// src/viewer/hooks/presentation-mode/usePresentationActionExtensions.ts
function usePresentationActionExtensions(input) {
  const {
    slides,
    customShows,
    activeCustomShowId,
    onSetActiveCustomShowId,
    presentationSlideIndex,
    containerRef,
    endWithBlackSlide,
    onSetMode,
    setEndOfShowVisible,
    onAddRunProgramNotice
  } = input;
  const navigateToSlideRef = React19.useRef(null);
  const navigateToSlideViaRef = React19.useCallback((index) => {
    navigateToSlideRef.current?.(index);
  }, []);
  const customShowRunner = useCustomShowRunner({
    getSlides: () => slides,
    getCustomShows: () => customShows,
    getActiveCustomShowId: () => activeCustomShowId,
    setActiveCustomShowId: (id) => onSetActiveCustomShowId?.(id),
    navigateToSlide: navigateToSlideViaRef,
    getPresentationSlideIndex: () => presentationSlideIndex
  });
  const previousSlideRef = React19.useRef(presentationSlideIndex);
  const lastViewedSlideRef = React19.useRef(null);
  React19.useEffect(() => {
    lastViewedSlideRef.current = previousSlideRef.current;
    previousSlideRef.current = presentationSlideIndex;
  }, [presentationSlideIndex]);
  const onCustomShow = React19.useCallback(
    (customShowId, returnAfter) => {
      customShowRunner.runCustomShow(customShowId, returnAfter);
    },
    [customShowRunner]
  );
  const onLastViewed = React19.useCallback(() => {
    const previous = lastViewedSlideRef.current;
    if (previous !== null) {
      navigateToSlideViaRef(previous);
    }
  }, [navigateToSlideViaRef]);
  const onOpenFile = React19.useCallback((target) => {
    pptx.safeOpenUrl(target);
  }, []);
  const onOpenPresentation = React19.useCallback((target) => {
    pptx.safeOpenUrl(target);
  }, []);
  const onRunProgram = React19.useCallback(
    (target) => {
      onAddRunProgramNotice?.(pptx.buildRunProgramNotice(target));
    },
    [onAddRunProgramNotice]
  );
  const onPlayMedia = React19.useCallback(
    (elementId) => {
      pptx.toggleStageElementMedia(containerRef.current, elementId);
    },
    [containerRef]
  );
  const onOleVerb = React19.useCallback(
    (verb, elementId) => {
      const target = pptx.resolveOleVerbTarget(slides[presentationSlideIndex], elementId, verb);
      if (!target) {
        return;
      }
      pptx.openOrDownloadPayload(
        target.url,
        target.fileName ?? "download",
        target.action === "download"
      );
    },
    [slides, presentationSlideIndex]
  );
  const handleAdvancePastLastSlide = React19.useCallback(() => {
    if (customShowRunner.tryReturnFromCustomShow()) {
      return;
    }
    if (endWithBlackSlide) {
      setEndOfShowVisible(true);
    } else {
      onSetMode("edit");
    }
  }, [customShowRunner, endWithBlackSlide, onSetMode, setEndOfShowVisible]);
  const bindNavigateToSlide = React19.useCallback((navigateToSlide) => {
    navigateToSlideRef.current = navigateToSlide;
  }, []);
  return {
    onLastViewed,
    onCustomShow,
    onOpenFile,
    onOpenPresentation,
    onPlayMedia,
    onOleVerb,
    onRunProgram,
    handleAdvancePastLastSlide,
    bindNavigateToSlide
  };
}
function usePresenterConsole(slideIndex, active) {
  const timerRef = React19.useRef(pptx.createPresenterTimer());
  const [snapshot, setSnapshot] = React19.useState(() => pptx.createInitialPresentationSnapshot(slideIndex));
  const patch = React19.useCallback((value) => {
    setSnapshot((current) => pptx.mergePresentationSnapshot(current, value));
  }, []);
  React19.useEffect(() => patch({ slideIndex }), [patch, slideIndex]);
  React19.useEffect(() => {
    if (!active) {
      return;
    }
    timerRef.current = pptx.resetPresenterTimer();
    patch({ paused: false, elapsedMs: 0 });
    const timer = window.setInterval(() => {
      patch({
        paused: timerRef.current.paused,
        elapsedMs: pptx.presenterElapsed(timerRef.current)
      });
    }, 1e3);
    return () => window.clearInterval(timer);
  }, [active, patch]);
  return {
    snapshot,
    applyAudienceSnapshot: setSnapshot,
    setBlackout: (blackout) => patch({ blackout }),
    toggleTimer: () => {
      timerRef.current = pptx.togglePresenterTimer(timerRef.current);
      patch({
        paused: timerRef.current.paused,
        elapsedMs: pptx.presenterElapsed(timerRef.current)
      });
    },
    resetTimer: () => {
      timerRef.current = pptx.resetPresenterTimer();
      patch({ paused: false, elapsedMs: 0 });
    },
    stepZoom: (direction) => setSnapshot(
      (current) => pptx.mergePresentationSnapshot(current, {
        zoom: pptx.stepPresenterZoom(
          current.zoom ?? { scale: 1, originX: 0.5, originY: 0.5 },
          direction
        )
      })
    ),
    resetZoom: () => patch({ zoom: { scale: 1, originX: 0.5, originY: 0.5 } }),
    setCaption: (caption) => patch({ caption }),
    setSubtitlesVisible: (subtitlesVisible) => patch({ subtitlesVisible }),
    updateSnapshot: patch
  };
}
function useShowAutoAdvance(input) {
  const { presenting, slide, useTimings, endOfShow, rehearsing } = input;
  const [paused, setPaused] = React19.useState(false);
  const advanceRef = React19.useRef(() => void 0);
  const [timer] = React19.useState(() => new pptx.ShowAutoAdvanceTimer(() => advanceRef.current()));
  const context = { slide, useTimings, endOfShow: endOfShow || rehearsing, paused };
  const contextRef = React19.useRef(context);
  contextRef.current = context;
  React19.useEffect(() => {
    if (!presenting) {
      return;
    }
    return () => {
      timer.schedule(void 0);
      timer.setPaused(false);
      setPaused(false);
    };
  }, [presenting, timer]);
  const toggle = React19.useCallback(() => {
    const next = pptx.toggleShowAutoAdvance(contextRef.current);
    timer.setPaused(next);
    setPaused(next);
  }, [timer]);
  const bindAdvance = React19.useCallback((advance) => {
    advanceRef.current = advance;
  }, []);
  return {
    timer,
    bindAdvance,
    state: presenting ? pptx.showAutoAdvanceState(context) : void 0,
    toggle
  };
}

// src/viewer/hooks/usePresentationMode.ts
function usePresentationMode(input) {
  const {
    mode,
    slides,
    templateElementsBySlideId,
    visibleSlideIndexes,
    canvasSize,
    themeColorMap,
    pixelateMosaicAnimation,
    activeSlideIndex,
    containerRef,
    content,
    onSetMode,
    onSetActiveSlideIndex,
    onPlayActionSound,
    onStopActionSound,
    onSetPointerTool,
    onEraseAnnotations,
    onToggleInkMarkup,
    onToggleToolbar,
    onToggleSubtitles,
    onSaveRehearsalTimings,
    loopContinuously,
    showWithAnimation,
    useTimings,
    endWithBlackSlide = true,
    customShows = [],
    activeCustomShowId = null,
    onSetActiveCustomShowId,
    onAddRunProgramNotice,
    presenterSession,
    onPresenterSessionError
  } = input;
  const [presentationSlideIndex, setPresentationSlideIndex] = React19.useState(0);
  const [presentationSlideVisible, setPresentationSlideVisible] = React19.useState(true);
  const [transitionOverlay, setTransitionOverlay] = React19.useState(null);
  const handleTransitionOverlayComplete = React19.useCallback(() => {
    setTransitionOverlay(null);
  }, []);
  const [presenterMode, setPresenterMode] = React19.useState(false);
  const [allSlidesOpen, setAllSlidesOpen] = React19.useState(false);
  const [endOfShowVisible, setEndOfShowVisible] = React19.useState(false);
  const [presentationStartTime, setPresentationStartTime] = React19.useState(null);
  const showGuard = React19.useMemo(() => pptx.createPresenterShowGuard(), []);
  const {
    presentationAnimations,
    presentationElementStates,
    presentationKeyframesCss,
    interactiveTriggerShapeIds,
    hoverTriggerShapeIds,
    clearPresentationTimers: clearPlayback,
    playNextAnimationGroup,
    handleInteractiveShapeClick,
    handleHoverStart,
    handleHoverEnd,
    runPresentationEntranceAnimations,
    seedSlideAnimations,
    startSlideAnimations,
    isSeededCompleted,
    presentationTimersRef
  } = useAnimationPlayback({
    slides,
    onPlayActionSound,
    showWithAnimation,
    canvasSize,
    themeColorMap,
    pixelateMosaicAnimation
  });
  const {
    rehearsing,
    recordedTimings,
    slideElapsedMs: rehearsalSlideElapsedMs,
    totalElapsedMs: rehearsalTotalElapsedMs,
    showRehearsalSummary,
    rehearsalPaused,
    moveRehearsal,
    finishRehearsal,
    cancelRehearsal,
    beginPendingRehearsal,
    dismissRehearsalSummary,
    saveRehearsalTimings,
    enterRehearsalMode,
    toggleRehearsalPause
  } = useRehearsalTimings({
    containerRef,
    onSetMode,
    onSaveRehearsalTimings,
    setPresentationStartTime,
    setPresenterMode
  });
  const autoAdvance = useShowAutoAdvance({
    presenting: mode === "present",
    slide: slides[presentationSlideIndex],
    useTimings,
    endOfShow: endOfShowVisible,
    rehearsing
  });
  const autoAdvanceTimer = autoAdvance.timer;
  const clearPresentationTimers = React19.useCallback(() => {
    clearPlayback();
    autoAdvanceTimer.schedule(void 0);
  }, [clearPlayback, autoAdvanceTimer]);
  const beginPendingRehearsalRef = React19.useRef(beginPendingRehearsal);
  beginPendingRehearsalRef.current = beginPendingRehearsal;
  React19.useEffect(() => {
    moveRehearsal(presentationSlideIndex);
  }, [moveRehearsal, presentationSlideIndex]);
  React19.useEffect(() => {
    if (mode !== "present") {
      setPresenterMode(false);
    }
  }, [mode]);
  const actionExtensions = usePresentationActionExtensions({
    slides,
    customShows,
    activeCustomShowId,
    onSetActiveCustomShowId,
    presentationSlideIndex,
    containerRef,
    endWithBlackSlide,
    onSetMode,
    setEndOfShowVisible,
    onAddRunProgramNotice
  });
  const zoomExcursionRef = React19.useRef(void 0);
  const {
    movePresentationSlide: moveNavigationSlide,
    navigateToSlide,
    handlePresentationAction,
    scheduleAutoAdvanceForSlide
  } = useSlideNavigation({
    slides,
    zoomExcursionRef,
    visibleSlideIndexes,
    presentationSlideIndex,
    setPresentationSlideIndex,
    setPresentationSlideVisible,
    setTransitionOverlay,
    onSetMode,
    onSetActiveSlideIndex,
    onPlayActionSound,
    onStopActionSound,
    loopContinuously,
    useTimings,
    onAdvancePastLastSlide: actionExtensions.handleAdvancePastLastSlide,
    playNextAnimationGroup,
    clearPresentationTimers,
    seedSlideAnimations,
    startSlideAnimations,
    presentationTimersRef,
    autoAdvanceTimer,
    rehearsing,
    finishRehearsal,
    onLastViewed: actionExtensions.onLastViewed,
    onCustomShow: actionExtensions.onCustomShow,
    onOpenFile: actionExtensions.onOpenFile,
    onOpenPresentation: actionExtensions.onOpenPresentation,
    onPlayMedia: actionExtensions.onPlayMedia,
    onOleVerb: actionExtensions.onOleVerb,
    onRunProgram: actionExtensions.onRunProgram
  });
  actionExtensions.bindNavigateToSlide(navigateToSlide);
  autoAdvance.bindAdvance(() => moveNavigationSlide(1));
  const movePresentationSlide = React19.useCallback(
    (direction, trigger = "explicit") => {
      if (!pptx.acceptsPresentationInput()) {
        return;
      }
      if (endOfShowVisible) {
        setEndOfShowVisible(false);
        if (direction === 1) {
          onSetMode("edit");
        }
        return;
      }
      if (direction === -1 && isSeededCompleted()) {
        runPresentationEntranceAnimations(presentationSlideIndex);
        return;
      }
      moveNavigationSlide(direction, trigger);
    },
    [
      endOfShowVisible,
      isSeededCompleted,
      moveNavigationSlide,
      onSetMode,
      presentationSlideIndex,
      runPresentationEntranceAnimations
    ]
  );
  const { handleZoomClick, clearZoomReturn } = useZoomNavigation({
    slides,
    navigateToSlide,
    zoomExcursionRef
  });
  React19.useEffect(() => {
    if (mode !== "present") {
      clearZoomReturn();
    }
  }, [mode, clearZoomReturn]);
  const openAllSlides = React19.useCallback(() => setAllSlidesOpen(true), []);
  const closeAllSlides = React19.useCallback(() => setAllSlidesOpen(false), []);
  const presenterConsole = usePresenterConsole(presentationSlideIndex, mode === "present");
  const {
    openAudienceWindow,
    closeAudienceWindow,
    isAudienceWindowOpen,
    syncSlideToAudience,
    syncStateToAudience,
    swapDisplays
  } = usePresenterWindow({
    isPresenterMode: presenterMode,
    content,
    snapshot: presenterConsole.snapshot,
    presenterSession,
    onHandoffError: onPresenterSessionError
  });
  useAudienceMode({
    mode,
    onSetMode,
    onSetActiveSlideIndex: (index) => {
      onSetActiveSlideIndex(index);
      setPresentationSlideIndex(index);
    },
    containerRef,
    onSnapshot: presenterConsole.applyAudienceSnapshot,
    // The presenter ended the session but this tab could not close itself:
    // show the black end-of-slide-show screen rather than the editor.
    onPresenterEnded: () => setEndOfShowVisible(true),
    presenterSession
  });
  const enterPresentMode = React19.useCallback(() => {
    setPresenterMode(false);
    cancelRehearsal();
    setPresentationStartTime(Date.now());
    try {
      const wrapper = containerRef.current;
      if (wrapper && typeof wrapper.requestFullscreen === "function") {
        void wrapper.requestFullscreen().catch(() => {
        });
      }
    } catch {
    }
    onSetMode("present");
  }, [containerRef, onSetMode, cancelRehearsal]);
  const enterPresentModeFromBeginning = React19.useCallback(() => {
    const first = pptx.firstShowSlideIndex(visibleSlideIndexes);
    if (first !== void 0) {
      onSetActiveSlideIndex(first);
    }
    enterPresentMode();
  }, [visibleSlideIndexes, onSetActiveSlideIndex, enterPresentMode]);
  const enterPresenterView = React19.useCallback(() => {
    setPresenterMode(true);
    cancelRehearsal();
    setPresentationStartTime(Date.now());
    onSetMode("present");
  }, [onSetMode, cancelRehearsal]);
  const togglePresenterView = React19.useCallback(() => {
    if (!presenterMode) {
      showGuard.expectAudienceBounce();
      try {
        if (document.fullscreenElement) {
          void document.exitFullscreen().catch(() => {
          });
        }
      } catch {
      }
      setPresenterMode(true);
      if (!presentationStartTime) {
        setPresentationStartTime(Date.now());
      }
    } else {
      setPresenterMode(false);
      try {
        const wrapper = containerRef.current;
        if (wrapper && typeof wrapper.requestFullscreen === "function") {
          void wrapper.requestFullscreen().catch(() => {
          });
        }
      } catch {
      }
    }
  }, [presenterMode, presentationStartTime, containerRef, showGuard]);
  usePresentationKeyboard({
    mode,
    movePresentationSlide,
    navigateToSlide,
    slideCount: slides.length,
    showSlideIndexes: visibleSlideIndexes,
    onSetMode,
    onSetPointerTool,
    onEraseAnnotations,
    onToggleInkMarkup,
    onToggleToolbar,
    onShowAllSlides: openAllSlides,
    onToggleSubtitles,
    onToggleAutoAdvance: autoAdvance.toggle,
    onToggleBlackScreen: () => presenterConsole.setBlackout(
      presenterConsole.snapshot.blackout === "black" ? "none" : "black"
    ),
    onToggleWhiteScreen: () => presenterConsole.setBlackout(
      presenterConsole.snapshot.blackout === "white" ? "none" : "white"
    ),
    finishRehearsal
  });
  const runEntranceAnimationsRef = React19.useRef(runPresentationEntranceAnimations);
  runEntranceAnimationsRef.current = runPresentationEntranceAnimations;
  const scheduleAutoAdvanceRef = React19.useRef(scheduleAutoAdvanceForSlide);
  scheduleAutoAdvanceRef.current = scheduleAutoAdvanceForSlide;
  const activeSlideIndexRef = React19.useRef(activeSlideIndex);
  activeSlideIndexRef.current = activeSlideIndex;
  const visibleSlideIndexesRef = React19.useRef(visibleSlideIndexes);
  visibleSlideIndexesRef.current = visibleSlideIndexes;
  const onSetActiveSlideIndexRef = React19.useRef(onSetActiveSlideIndex);
  onSetActiveSlideIndexRef.current = onSetActiveSlideIndex;
  const clearPlaybackRef = React19.useRef(clearPlayback);
  clearPlaybackRef.current = clearPlayback;
  const rearmAutoAdvanceRef = React19.useRef(() => void 0);
  rearmAutoAdvanceRef.current = () => autoAdvanceTimer.rearm(
    pptx.resolveAutoAdvanceDelayMs(slides[presentationSlideIndex], { useTimings })
  );
  React19.useEffect(() => {
    if (mode !== "present") {
      return;
    }
    return pptx.attachPresentationVisibilityPause({
      root: containerRef.current ?? void 0,
      onHidden: () => {
        clearPlaybackRef.current();
        autoAdvanceTimer.cancel();
      },
      onVisible: () => rearmAutoAdvanceRef.current()
    });
  }, [mode, containerRef, autoAdvanceTimer]);
  React19.useLayoutEffect(() => {
    if (mode === "present") {
      const idx = pptx.presentationEntrySlideIndex(
        activeSlideIndexRef.current,
        visibleSlideIndexesRef.current
      );
      setPresentationSlideIndex(idx);
      beginPendingRehearsalRef.current(idx);
      if (idx !== activeSlideIndexRef.current) {
        onSetActiveSlideIndexRef.current(idx);
      }
      runEntranceAnimationsRef.current(idx);
      scheduleAutoAdvanceRef.current(idx);
    } else {
      setTransitionOverlay(null);
    }
    setEndOfShowVisible(false);
  }, [mode]);
  React19.useEffect(() => {
    if (mode !== "present") {
      return;
    }
    return () => {
      try {
        if (document.fullscreenElement) {
          void document.exitFullscreen().catch(() => {
          });
        }
      } catch {
      }
    };
  }, [mode]);
  React19.useEffect(() => {
    if (mode !== "present") {
      return;
    }
    if (presenterMode) {
      return;
    }
    let wasFullscreen = Boolean(document.fullscreenElement);
    const handleFullscreenChange = () => {
      if (showGuard.classifyFullscreenExit() === "restore-show") {
        wasFullscreen = Boolean(document.fullscreenElement);
        return;
      }
      const isFullscreen = Boolean(document.fullscreenElement);
      if (wasFullscreen && !isFullscreen) {
        finishRehearsal();
        onSetMode("edit");
      }
      wasFullscreen = isFullscreen;
    };
    document.addEventListener("fullscreenchange", handleFullscreenChange);
    return () => {
      document.removeEventListener("fullscreenchange", handleFullscreenChange);
    };
  }, [mode, onSetMode, presenterMode, finishRehearsal, showGuard]);
  React19.useEffect(() => {
    const timersRef = presentationTimersRef;
    return () => {
      timersRef.current.forEach((timer) => {
        window.clearTimeout(timer);
      });
    };
  }, [presentationTimersRef]);
  const morphPlan = React19.useMemo(() => {
    if (!transitionOverlay || transitionOverlay.transition.type !== "morph") {
      return void 0;
    }
    const painted = (index) => {
      const slide = slides[index];
      return slide && pptx.slideWithTemplateElements(slide, templateElementsBySlideId?.[slide.id]);
    };
    return pptx.buildMorphTransitionPlan(
      painted(transitionOverlay.outgoingSlideIndex),
      painted(transitionOverlay.incomingSlideIndex),
      transitionOverlay.durationMs,
      pptx.morphOptionToMode(transitionOverlay.transition.morphOption),
      // A turning flip is seen from the slide's centre (shared `morph-flip-turn`).
      canvasSize ? { slideSize: canvasSize } : {}
    );
  }, [transitionOverlay, slides, templateElementsBySlideId, canvasSize]);
  const morphedElementStates = React19.useMemo(() => {
    if (!morphPlan || morphPlan.incomingAnimations.size === 0) {
      return presentationElementStates;
    }
    const merged = new Map(presentationElementStates);
    for (const [elementId, animation] of morphPlan.incomingAnimations) {
      const existing = merged.get(elementId);
      if (existing?.cssAnimation) {
        continue;
      }
      merged.set(elementId, { ...existing, visible: true, cssAnimation: animation });
    }
    return merged;
  }, [morphPlan, presentationElementStates]);
  const morphedKeyframesCss = React19.useMemo(() => {
    if (!morphPlan) {
      return presentationKeyframesCss;
    }
    const imageRules = pptx.buildMorphAnimationRules(morphPlan, "", "incoming", "image");
    return `${presentationKeyframesCss ?? ""}
${morphPlan.keyframesCss}
${imageRules}`;
  }, [morphPlan, presentationKeyframesCss]);
  return {
    presentationSlideIndex,
    setPresentationSlideIndex,
    presentationSlideVisible,
    transitionOverlay,
    handleTransitionOverlayComplete,
    morphPlan,
    presentationAnimations,
    presentationElementStates: morphedElementStates,
    presentationKeyframesCss: morphedKeyframesCss,
    clearPresentationTimers,
    runPresentationEntranceAnimations,
    autoAdvanceState: autoAdvance.state,
    toggleAutoAdvance: autoAdvance.toggle,
    endOfShowVisible,
    allSlidesOpen,
    openAllSlides,
    closeAllSlides,
    movePresentationSlide,
    navigateToSlide,
    handlePresentationAction,
    handleInteractiveShapeClick,
    interactiveTriggerShapeIds,
    hoverTriggerShapeIds,
    handleHoverStart,
    handleHoverEnd,
    enterPresentMode,
    enterPresentModeFromBeginning,
    presenterMode,
    enterPresenterView,
    togglePresenterView,
    presentationStartTime,
    rehearsing,
    enterRehearsalMode,
    recordedTimings,
    rehearsalSlideElapsedMs,
    rehearsalTotalElapsedMs,
    showRehearsalSummary,
    dismissRehearsalSummary,
    saveRehearsalTimings,
    rehearsalPaused,
    toggleRehearsalPause,
    handleZoomClick,
    clearZoomReturn,
    openAudienceWindow,
    closeAudienceWindow,
    isAudienceWindowOpen,
    syncSlideToAudience,
    syncStateToAudience,
    swapPresenterDisplays: swapDisplays,
    presenterSnapshot: presenterConsole.snapshot,
    setPresenterBlackout: presenterConsole.setBlackout,
    togglePresenterTimer: presenterConsole.toggleTimer,
    resetPresenterTimer: presenterConsole.resetTimer,
    stepPresenterZoom: presenterConsole.stepZoom,
    resetPresenterZoom: presenterConsole.resetZoom,
    setPresenterCaption: presenterConsole.setCaption,
    setPresenterSubtitlesVisible: presenterConsole.setSubtitlesVisible,
    updatePresenterSnapshot: presenterConsole.updateSnapshot
  };
}
function usePresentationAnnotations(input) {
  const { isActive, activeSlideIndex, popupToolbarEnabled = true } = input;
  const [ink] = React19.useState(() => pptx.createPresentationInkController());
  const state = useController(ink);
  React19.useEffect(() => ink.setSlide(activeSlideIndex), [ink, activeSlideIndex]);
  React19.useEffect(() => () => ink.dispose(), [ink]);
  React19.useEffect(() => {
    if (!isActive) {
      ink.reset();
      return;
    }
    if (!popupToolbarEnabled) {
      return;
    }
    const reveal = () => ink.revealToolbar();
    window.addEventListener("mousemove", reveal);
    return () => window.removeEventListener("mousemove", reveal);
  }, [ink, isActive, popupToolbarEnabled]);
  const whenActive = React19.useCallback(
    (action) => (x, y) => {
      if (isActive) {
        action(x, y);
      }
    },
    [isActive]
  );
  const allSlideAnnotations = React19.useMemo(
    () => pptx.presentationInkBySlide(state),
    [state]
  );
  const annotationStrokes = React19.useMemo(() => pptx.presentationInkOnSlide(state), [state]);
  return {
    presentationTool: state.tool,
    setPresentationTool: React19.useCallback(
      (tool) => {
        if (isActive) {
          ink.toggleTool(tool);
        }
      },
      [ink, isActive]
    ),
    selectPresentationTool: React19.useCallback(
      (tool) => {
        if (isActive) {
          ink.setTool(tool);
        }
      },
      [ink, isActive]
    ),
    penColor: state.penColor,
    setPenColor: ink.setPenColor,
    highlighterColor: state.highlighterColor,
    setHighlighterColor: ink.setHighlighterColor,
    annotationStrokes,
    currentStroke: state.current,
    laserPosition: state.laser,
    toolbarVisible: state.toolbarVisible,
    setToolbarVisible: ink.setToolbarVisible,
    inkMarkupVisible: state.markupVisible,
    setInkMarkupVisible: ink.setMarkupVisible,
    handlePointerDown: React19.useMemo(
      () => whenActive((x, y) => {
        if (state.tool === "pen" || state.tool === "highlighter") {
          ink.pointerDown({ x, y });
        }
      }),
      [ink, state.tool, whenActive]
    ),
    handlePointerMove: React19.useMemo(
      () => whenActive((x, y) => {
        if (ink.getSnapshot().current) {
          ink.pointerMove({ x, y });
        }
      }),
      [ink, whenActive]
    ),
    handlePointerUp: ink.pointerUp,
    handleLaserMove: React19.useMemo(
      () => whenActive((x, y) => {
        if (ink.getSnapshot().tool === "laser") {
          ink.pointerMove({ x, y });
        }
      }),
      [ink, whenActive]
    ),
    handleLaserLeave: ink.pointerLeave,
    clearAnnotations: ink.clearSlide,
    eraseAtPoint: React19.useMemo(() => whenActive((x, y) => ink.eraseAt({ x, y })), [ink, whenActive]),
    allSlideAnnotations,
    hasAnyAnnotations: state.strokes.length > 0,
    clearAllAnnotations: ink.clearAll
  };
}
function useFindReplace({
  slides,
  mode,
  onShowMatch,
  onUpdateSlides,
  onMarkDirty,
  keyboard
}) {
  const latest = React19.useRef({ slides, onShowMatch, onUpdateSlides, onMarkDirty });
  latest.current = { slides, onShowMatch, onUpdateSlides, onMarkDirty };
  const [actions] = React19.useState(
    () => pptx.createFindReplaceController({
      slides: () => latest.current.slides,
      commit: (next) => {
        latest.current.onUpdateSlides(() => next);
        latest.current.onMarkDirty();
      },
      navigate: ({ slideIndex, elementId }) => latest.current.onShowMatch(slideIndex, elementId)
    })
  );
  const { open: findReplaceOpen, session } = useController(actions);
  React19.useEffect(() => {
    actions.slidesChanged();
  }, [slides, actions]);
  const handlers = React19.useMemo(
    () => ({
      setFindReplaceOpen: actions.setOpen,
      setFindQuery: (query) => actions.search({ query }),
      setReplaceQuery: actions.setReplacement,
      setFindMatchCase: (matchCase) => actions.search({ options: { matchCase } }),
      setFindIncludeNotes: (includeNotes) => actions.search({ options: { includeNotes } }),
      setFindIncludeChartTitles: (includeChartTitles) => actions.search({ options: { includeChartTitles } }),
      setFindIncludeChartData: (includeChartData) => actions.search({ options: { includeChartData } }),
      performFind: () => actions.search(),
      navigateFindResult: (direction) => direction > 0 ? actions.next() : actions.previous(),
      handleReplace: () => {
        actions.replaceCurrent();
      },
      handleReplaceAll: () => {
        actions.replaceAll();
      }
    }),
    [actions]
  );
  React19.useEffect(() => {
    const handler = (event) => {
      const { action } = pptx.mapCustomizedEditorKey(
        event,
        {
          canEdit: mode === "edit",
          isTextInputTarget: pptx.isEditorTextInputTarget(event.target)
        },
        keyboard
      );
      if (action === "find" || action === "findReplace") {
        event.preventDefault();
        actions.handleShortcut(action);
      }
    };
    window.addEventListener("keydown", handler);
    return () => window.removeEventListener("keydown", handler);
  }, [mode, keyboard, actions]);
  return {
    findReplaceOpen,
    findQuery: session.query,
    replaceQuery: session.replacement,
    findMatchCase: session.options.matchCase,
    findIncludeNotes: session.options.includeNotes,
    findIncludeChartTitles: session.options.includeChartTitles,
    findIncludeChartData: session.options.includeChartData,
    findResults: session.matches,
    findResultIndex: session.current,
    ...handlers
  };
}
function useModalDismissDrag(onClose, threshold = 120) {
  const [dragY, setDragY] = React19.useState(0);
  const startRef = React19.useRef(null);
  const onPointerDown = React19.useCallback((e) => {
    if (e.pointerType === "mouse") {
      return;
    }
    if (e.target.closest('button, a, input, select, textarea, [role="button"]')) {
      return;
    }
    startRef.current = e.clientY;
    e.target.setPointerCapture?.(e.pointerId);
  }, []);
  const onPointerMove = React19.useCallback((e) => {
    if (startRef.current === null) {
      return;
    }
    setDragY(Math.max(0, e.clientY - startRef.current));
  }, []);
  const onPointerUp = React19.useCallback(
    (e) => {
      if (startRef.current === null) {
        return;
      }
      const delta = e.clientY - startRef.current;
      startRef.current = null;
      e.target.releasePointerCapture?.(e.pointerId);
      if (delta > threshold) {
        onClose();
      }
      setDragY(0);
    },
    [onClose, threshold]
  );
  return {
    panelStyle: dragY > 0 ? { transform: `translateY(${dragY}px)`, transition: "none" } : { transition: "transform 150ms ease-out" },
    handlers: { onPointerDown, onPointerMove, onPointerUp, onPointerCancel: onPointerUp }
  };
}
function useComments(input) {
  const latest = React19.useRef(input);
  latest.current = input;
  const [controller] = React19.useState(
    () => pptx.createCommentsPanelController({
      slides: () => latest.current.slides,
      canEdit: () => latest.current.canEdit,
      authorName: () => latest.current.userName ?? "You",
      selectedElementId: () => latest.current.selectedElementId,
      commit: (slides) => {
        latest.current.onUpdateSlides(() => slides);
        latest.current.onMarkDirty();
      }
    })
  );
  const state = useController(controller);
  React19.useEffect(() => {
    controller.pruneDrafts();
  }, [controller, input.slides]);
  const handlers = React19.useMemo(
    () => ({
      handleCommentDraftChange: controller.setDraft,
      handleAddSlideComment: (slideIndex) => {
        controller.add(slideIndex);
      },
      handleDeleteSlideComment: (slideIndex, commentId) => {
        controller.remove(slideIndex, commentId);
      },
      handleStartCommentEdit: controller.startEdit,
      handleCancelCommentEdit: controller.cancelEdit,
      handleSaveCommentEdit: (slideIndex, commentId) => {
        controller.saveEdit(slideIndex, commentId);
      },
      handleSetCommentEditDraft: controller.setEditDraft,
      handleToggleCommentResolved: (slideIndex, commentId) => {
        controller.toggleResolved(slideIndex, commentId);
      },
      handleStartReply: (_slideIndex, commentId) => controller.startReply(commentId),
      handleCancelReply: controller.cancelReply,
      handleReplyDraftChange: controller.setReplyDraft,
      handleSubmitReply: (slideIndex, commentId) => {
        controller.submitReply(slideIndex, commentId);
      }
    }),
    [controller]
  );
  return {
    commentDraftBySlideId: state.draftBySlideId,
    editingCommentIdBySlideId: state.editingIdBySlideId,
    commentEditDraftByCommentId: state.editDraftById,
    // The controller never mutates these arrays; the inspector's props are typed mutable.
    commentDraftMentionsBySlideId: state.draftMentionsBySlideId,
    replyDraftMentionsByCommentId: state.replyMentionsById,
    replyingToCommentId: state.replyingToId,
    replyDraftByCommentId: state.replyDraftById,
    ...handlers
  };
}
function buildElementLookup(templateElements, slideElements) {
  const map = /* @__PURE__ */ new Map();
  for (const el of templateElements) {
    map.set(el.id, el);
  }
  for (const el of slideElements) {
    map.set(el.id, el);
  }
  for (const [id, member] of pptx.slideSpaceMembers(slideElements)) {
    if (!map.has(id)) {
      map.set(id, member);
    }
  }
  return map;
}
function computeEffectiveSelectedIds(selectedElementId, selectedElementIds) {
  if (selectedElementIds.length > 0) {
    return selectedElementIds;
  }
  return selectedElementId ? [selectedElementId] : [];
}
function resolveActiveLayout(activeMaster, activeLayoutIndex) {
  if (activeLayoutIndex === null || !activeMaster?.layouts) {
    return void 0;
  }
  return activeMaster.layouts[activeLayoutIndex];
}
function computeMasterViewElements(activeMaster, activeLayout) {
  if (activeLayout) {
    return activeLayout.elements ?? [];
  }
  if (activeMaster) {
    return activeMaster.elements ?? [];
  }
  return [];
}
function useDerivedElementState(input) {
  const {
    slides,
    activeSlideIndex,
    templateElementsBySlideId,
    selectedElementId,
    selectedElementIds,
    slideMasters,
    activeMasterIndex,
    activeLayoutIndex,
    notesMaster,
    handoutMaster
  } = input;
  const activeSlide = slides[activeSlideIndex];
  const templateElements = React19.useMemo(() => {
    if (!activeSlide) {
      return [];
    }
    return [
      ...pptx.visibleTemplateElements(activeSlide, templateElementsBySlideId[activeSlide.id] ?? [])
    ];
  }, [activeSlide, templateElementsBySlideId]);
  const activeMaster = slideMasters[activeMasterIndex];
  const activeLayout = React19.useMemo(
    () => resolveActiveLayout(activeMaster, activeLayoutIndex),
    [activeMaster, activeLayoutIndex]
  );
  const masterViewElements = React19.useMemo(
    () => computeMasterViewElements(activeMaster, activeLayout),
    [activeMaster, activeLayout]
  );
  const notesMasterElements = React19.useMemo(() => notesMaster?.elements ?? [], [notesMaster]);
  const handoutMasterElements = React19.useMemo(() => handoutMaster?.elements ?? [], [handoutMaster]);
  const elementLookup = React19.useMemo(
    () => buildElementLookup(
      [
        ...templateElements,
        ...masterViewElements,
        ...notesMasterElements,
        ...handoutMasterElements
      ],
      activeSlide?.elements ?? []
    ),
    [activeSlide, templateElements, masterViewElements, notesMasterElements, handoutMasterElements]
  );
  const selectedElement = React19.useMemo(() => {
    if (!selectedElementId) {
      return null;
    }
    return elementLookup.get(selectedElementId) ?? null;
  }, [elementLookup, selectedElementId]);
  const effectiveSelectedIds = React19.useMemo(
    () => computeEffectiveSelectedIds(selectedElementId, selectedElementIds),
    [selectedElementId, selectedElementIds]
  );
  const selectedElementIdSet = React19.useMemo(() => new Set(effectiveSelectedIds), [effectiveSelectedIds]);
  const selectedElements = React19.useMemo(
    () => effectiveSelectedIds.map((id) => elementLookup.get(id)).filter(Boolean),
    [effectiveSelectedIds, elementLookup]
  );
  return {
    activeSlide,
    templateElements,
    elementLookup,
    selectedElement,
    effectiveSelectedIds,
    selectedElementIdSet,
    selectedElements,
    activeMaster,
    activeLayout,
    masterViewElements,
    notesMasterElements,
    handoutMasterElements
  };
}
function useEditPointsState() {
  const [editPointsElementId, setEditPointsElementId] = React19.useState(null);
  const [activeFreeformTool, setActiveFreeformTool] = React19.useState(null);
  const enterEditPoints = React19.useCallback((id) => {
    setEditPointsElementId(id);
    if (id) {
      setActiveFreeformTool(null);
    }
  }, []);
  const armFreeformTool = React19.useCallback((tool) => {
    setActiveFreeformTool(tool);
    if (tool) {
      setEditPointsElementId(null);
    }
  }, []);
  return {
    editPointsElementId,
    setEditPointsElementId: enterEditPoints,
    activeFreeformTool,
    setActiveFreeformTool: armFreeformTool
  };
}
function useInlineEditingState(onTextChange) {
  const inlineEditingElementIdRef = React19.useRef(null);
  const inlineEditingTextRef = React19.useRef("");
  const inlineEditingSnapshotRef = React19.useRef(void 0);
  const inlineEditingReaderRef = React19.useRef(void 0);
  const registerInlineEditReader = React19.useCallback(
    (elementId, read) => {
      const entry = { elementId, read };
      inlineEditingReaderRef.current = entry;
      return () => {
        if (inlineEditingReaderRef.current === entry) {
          inlineEditingReaderRef.current = void 0;
        }
      };
    },
    []
  );
  const [inlineEditingElementId, setElementId] = React19.useState(null);
  const [inlineEditingText, setText] = React19.useState("");
  const setInlineEditingElementId = React19.useCallback(
    (value) => {
      const resolved = typeof value === "function" ? value(inlineEditingElementIdRef.current) : value;
      if (resolved !== inlineEditingElementIdRef.current || resolved === null) {
        inlineEditingSnapshotRef.current = void 0;
      }
      inlineEditingElementIdRef.current = resolved;
      setElementId(resolved);
    },
    []
  );
  const setInlineEditingText = React19.useCallback(
    (value, snapshot) => {
      const resolved = typeof value === "function" ? value(inlineEditingTextRef.current) : value;
      inlineEditingSnapshotRef.current = snapshot?.elementId === inlineEditingElementIdRef.current && snapshot.text === resolved ? snapshot : void 0;
      inlineEditingTextRef.current = resolved;
      setText(resolved);
      onTextChange(inlineEditingElementIdRef.current, resolved);
    },
    [onTextChange]
  );
  return {
    inlineEditingElementId,
    setInlineEditingElementId,
    inlineEditingText,
    setInlineEditingText,
    inlineEditingElementIdRef,
    inlineEditingTextRef,
    inlineEditingSnapshotRef,
    inlineEditingReaderRef,
    registerInlineEditReader
  };
}
function useSlideChangeSelection({
  setActiveSlideIndex,
  setSelectedElementId,
  setSelectedElementIds
}) {
  const slideSelectionRef = React19.useRef(null);
  const showSlideSelection = React19.useCallback(
    (slideIndex, elementId) => {
      slideSelectionRef.current = slideIndex;
      setActiveSlideIndex(slideIndex);
      setSelectedElementId(elementId);
      setSelectedElementIds([]);
    },
    [setActiveSlideIndex, setSelectedElementId, setSelectedElementIds]
  );
  return { slideSelectionRef, showSlideSelection };
}
function useClearSelectionOnSlideChange(state, activeSlideIndex) {
  React19.useEffect(() => {
    const kept = state.slideSelectionRef.current === activeSlideIndex;
    state.slideSelectionRef.current = null;
    state.setInlineEditingElementId(null);
    if (kept) {
      return;
    }
    state.setSelectedElementId(null);
    state.setSelectedElementIds([]);
  }, [activeSlideIndex]);
}
function useSlideState() {
  const [renderedSlides, setRenderedSlides] = React19.useState([]);
  const slidesRef = React19.useRef(renderedSlides);
  const setSlides = React19.useCallback((update) => {
    const next = typeof update === "function" ? update(slidesRef.current) : update;
    slidesRef.current = next;
    setRenderedSlides(next);
  }, []);
  return { slides: renderedSlides, setSlides, slidesRef };
}

// src/viewer/hooks/useViewerCoreState.ts
function useViewerCoreState(_input) {
  const containerRef = React19.useRef(null);
  const imageInputRef = React19.useRef(null);
  const mediaInputRef = React19.useRef(null);
  const activeSlideIndexRef = React19.useRef(0);
  const dragStateRef = React19.useRef(null);
  const resizeStateRef = React19.useRef(null);
  const shapeAdjustmentDragStateRef = React19.useRef(null);
  const marqueeStateRef = React19.useRef(null);
  const isDrawingRef = React19.useRef(false);
  const justInteractedRef = React19.useRef(false);
  const gestureControllerRef = React19.useRef(null);
  const livePatcher = React19.useMemo(() => pptx.createCollaborationLivePatcher(), []);
  React19.useEffect(() => () => livePatcher.dispose(), [livePatcher]);
  const [mode, setMode] = React19.useState("edit");
  const [loading, setLoading] = React19.useState(true);
  const [fontProgress, setFontProgress] = React19.useState(null);
  const [error, setError] = React19.useState(null);
  const { slides, setSlides, slidesRef } = useSlideState();
  const [templateElementsBySlideId, setTemplateElementsBySlideId] = React19.useState({});
  const [canvasSize, setCanvasSize] = React19.useState({
    width: chunkK5KZYY7I_js.DEFAULT_CANVAS_WIDTH,
    height: chunkK5KZYY7I_js.DEFAULT_CANVAS_HEIGHT
  });
  const [slideSizeEmu, setSlideSizeEmu] = React19.useState();
  const [activeSlideIndex, setActiveSlideIndex] = React19.useState(0);
  React19.useEffect(() => {
    if (slides.length > 0 && activeSlideIndex >= slides.length) {
      setActiveSlideIndex(slides.length - 1);
    }
  }, [slides.length, activeSlideIndex]);
  const [selectedElementId, setSelectedElementId] = React19.useState(null);
  const [selectedElementIds, setSelectedElementIds] = React19.useState([]);
  const slideChangeSelection = useSlideChangeSelection({
    setActiveSlideIndex,
    setSelectedElementId,
    setSelectedElementIds
  });
  const [isDirty, setIsDirty] = React19.useState(false);
  const autosaveDraftSinkRef = React19.useRef(null);
  const publishInlineText = React19.useCallback(
    (elementId, text) => {
      pptx.reportInlineTextDraft(
        { livePatcher, autosave: autosaveDraftSinkRef.current },
        slidesRef.current[activeSlideIndexRef.current],
        elementId,
        text
      );
    },
    [livePatcher, slidesRef]
  );
  const inlineEditing = useInlineEditingState(publishInlineText);
  const editPointsMode = useEditPointsState();
  const [editTemplateMode, setEditTemplateMode] = React19.useState(false);
  const [newShapeType, setNewShapeType] = React19.useState("rect");
  const [clipboardPayload, setClipboardPayload] = React19.useState(null);
  const [pointerCommitNonce, setPointerCommitNonce] = React19.useState(0);
  const [headerFooter, setHeaderFooter] = React19.useState({});
  const [firstSlideNumber, setFirstSlideNumber] = React19.useState();
  const [layoutOptions, setLayoutOptions] = React19.useState([]);
  const [slideMasters, setSlideMasters] = React19.useState([]);
  const [modernCommentAuthors, setModernCommentAuthors] = React19.useState([]);
  const [recentColors, setRecentColors] = React19.useState([]);
  const [theme, setTheme] = React19.useState();
  const deckStyleHeldRef = React19.useRef(void 0);
  const [tableStyleMap, setTableStyleMap] = React19.useState();
  const [tableStylesDefaultId, setTableStylesDefaultId] = React19.useState();
  const [tableStylesToDelete, setTableStylesToDelete] = React19.useState([]);
  const [themeOptions, setThemeOptions] = React19.useState([]);
  const [customShows, setCustomShows] = React19.useState([]);
  const [activeCustomShowId, setActiveCustomShowId] = React19.useState(null);
  const [sections, setSections] = React19.useState([]);
  const [presentationProperties, setPresentationProperties] = React19.useState(
    {}
  );
  const [viewProperties, setViewProperties] = React19.useState(void 0);
  const [notesMaster, setNotesMaster] = React19.useState();
  const [handoutMaster, setHandoutMaster] = React19.useState();
  const [notesCanvasSize, setNotesCanvasSize] = React19.useState();
  const [customProperties, setCustomProperties] = React19.useState([]);
  const [tagCollections, setTagCollections] = React19.useState([]);
  const [coreProperties, setCoreProperties] = React19.useState();
  const [appProperties, setAppProperties] = React19.useState();
  const [embeddedFonts, setEmbeddedFonts] = React19.useState([]);
  const [hasMacros, setHasMacros] = React19.useState(false);
  const [signatures, setSignatures] = React19.useState();
  const [activeMasterIndex, setActiveMasterIndex] = React19.useState(0);
  const [activeLayoutIndex, setActiveLayoutIndex] = React19.useState(null);
  const [preMasterMode, setPreMasterMode] = React19.useState("edit");
  const [masterViewTab, setMasterViewTab] = React19.useState("slides");
  const [handoutSlidesPerPage, setHandoutSlidesPerPage] = React19.useState(4);
  const derived = useDerivedElementState({
    slides,
    activeSlideIndex,
    templateElementsBySlideId,
    selectedElementId,
    selectedElementIds,
    slideMasters,
    activeMasterIndex,
    activeLayoutIndex,
    notesMaster,
    handoutMaster
  });
  return {
    containerRef,
    imageInputRef,
    mediaInputRef,
    activeSlideIndexRef,
    autosaveDraftSinkRef,
    ...inlineEditing,
    ...editPointsMode,
    dragStateRef,
    resizeStateRef,
    shapeAdjustmentDragStateRef,
    marqueeStateRef,
    isDrawingRef,
    justInteractedRef,
    gestureControllerRef,
    livePatcher,
    mode,
    setMode,
    loading,
    setLoading,
    fontProgress,
    setFontProgress,
    error,
    setError,
    slides,
    slidesRef,
    setSlides,
    templateElementsBySlideId,
    setTemplateElementsBySlideId,
    canvasSize,
    setCanvasSize,
    slideSizeEmu,
    setSlideSizeEmu,
    activeSlideIndex,
    setActiveSlideIndex,
    selectedElementId,
    setSelectedElementId,
    selectedElementIds,
    setSelectedElementIds,
    ...slideChangeSelection,
    isDirty,
    setIsDirty,
    editTemplateMode,
    setEditTemplateMode,
    newShapeType,
    setNewShapeType,
    clipboardPayload,
    setClipboardPayload,
    pointerCommitNonce,
    setPointerCommitNonce,
    headerFooter,
    setHeaderFooter,
    firstSlideNumber,
    setFirstSlideNumber,
    layoutOptions,
    setLayoutOptions,
    slideMasters,
    setSlideMasters,
    modernCommentAuthors,
    setModernCommentAuthors,
    recentColors,
    setRecentColors,
    theme,
    deckStyleHeldRef,
    setTheme,
    tableStyleMap,
    setTableStyleMap,
    tableStylesDefaultId,
    setTableStylesDefaultId,
    tableStylesToDelete,
    setTableStylesToDelete,
    themeOptions,
    setThemeOptions,
    customShows,
    setCustomShows,
    activeCustomShowId,
    setActiveCustomShowId,
    sections,
    setSections,
    presentationProperties,
    setPresentationProperties,
    viewProperties,
    setViewProperties,
    notesMaster,
    setNotesMaster,
    handoutMaster,
    setHandoutMaster,
    notesCanvasSize,
    setNotesCanvasSize,
    customProperties,
    setCustomProperties,
    tagCollections,
    setTagCollections,
    coreProperties,
    setCoreProperties,
    appProperties,
    setAppProperties,
    embeddedFonts,
    setEmbeddedFonts,
    hasMacros,
    setHasMacros,
    signatures,
    setSignatures,
    activeMasterIndex,
    setActiveMasterIndex,
    activeLayoutIndex,
    setActiveLayoutIndex,
    preMasterMode,
    setPreMasterMode,
    masterViewTab,
    setMasterViewTab,
    handoutSlidesPerPage,
    setHandoutSlidesPerPage,
    ...derived
  };
}
function startsWithDesktopPanels() {
  return typeof window === "undefined" || !pptx.isMobileViewport(window.innerWidth, window.innerHeight, pptx.detectTouchDevice());
}
function useViewerUIState(inspectorInitiallyOpen) {
  const [isCompactToolbarOpen, setIsCompactToolbarOpen] = React19.useState(false);
  const [toolbarSection, setToolbarSection] = React19.useState("home");
  const [isSlidesPaneOpen, setIsSlidesPaneOpen] = React19.useState(startsWithDesktopPanels);
  const [isInspectorPaneOpen, setIsInspectorPaneOpen] = React19.useState(
    () => pptx.initialInspectorOpen(inspectorInitiallyOpen, startsWithDesktopPanels())
  );
  const [isMobileInsertOpen, setIsMobileInsertOpen] = React19.useState(false);
  const [isSlideNotesCollapsed, setIsSlideNotesCollapsed] = React19.useState(true);
  const [isOverflowMenuOpen, setIsOverflowMenuOpen] = React19.useState(false);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = React19.useState(false);
  const [sidebarPanelMode, setSidebarPanelMode] = React19.useState("properties");
  const [formatPane] = React19.useState(
    () => pptx.createFormatPaneController({
      showPane: () => {
        setIsInspectorPaneOpen(true);
        setSidebarPanelMode("properties");
      }
    })
  );
  const [showSlideSorter, setShowSlideSorter] = React19.useState(false);
  const [showReadingView, setShowReadingView] = React19.useState(false);
  const [showOutlineView, setShowOutlineView] = React19.useState(false);
  const [isShortcutHelpOpen, setIsShortcutHelpOpen] = React19.useState(false);
  const [isAccessibilityPanelOpen, setIsAccessibilityPanelOpen] = React19.useState(false);
  const [accessibilityIssues, setAccessibilityIssues] = React19.useState([]);
  const [contextMenuState, setContextMenuState] = React19.useState(null);
  const [canvasContextMenuState, setCanvasContextMenuState] = React19.useState(null);
  const [tableEditorState, setTableEditorState] = React19.useState(null);
  const [spellCheckEnabled, setSpellCheckEnabled] = React19.useState(true);
  const [showGrid, setShowGrid] = React19.useState(false);
  const [showRulers, setShowRulers] = React19.useState(false);
  const [showGuides, setShowGuides] = React19.useState(true);
  const [snapToGrid, setSnapToGrid] = React19.useState(true);
  const [snapToShape, setSnapToShape] = React19.useState(true);
  const [guides, setGuides] = React19.useState(
    []
  );
  const [marqueeSelectionState, setMarqueeSelectionState] = React19.useState(
    null
  );
  const [snapLines, setSnapLines] = React19.useState([]);
  const [mediaDataUrls, setMediaDataUrls] = React19.useState(/* @__PURE__ */ new Map());
  const [activeTool, setActiveTool] = React19.useState("select");
  const [drawingColor, setDrawingColor] = React19.useState("#000000");
  const [drawingWidth, setDrawingWidth] = React19.useState(3);
  const [isThemeEditorOpen, setIsThemeEditorOpen] = React19.useState(false);
  const [isThemeGalleryOpen, setIsThemeGalleryOpen] = React19.useState(false);
  const [formatPainterActive, setFormatPainterActive] = React19.useState(false);
  const [isSelectionPaneOpen, setIsSelectionPaneOpen] = React19.useState(false);
  const [eyedropperActive, setEyedropperActive] = React19.useState(false);
  return {
    isCompactToolbarOpen,
    setIsCompactToolbarOpen,
    toolbarSection,
    setToolbarSection,
    isSlidesPaneOpen,
    setIsSlidesPaneOpen,
    isMobileInsertOpen,
    setIsMobileInsertOpen,
    isInspectorPaneOpen,
    setIsInspectorPaneOpen,
    isSlideNotesCollapsed,
    setIsSlideNotesCollapsed,
    isOverflowMenuOpen,
    setIsOverflowMenuOpen,
    isSidebarCollapsed,
    setIsSidebarCollapsed,
    sidebarPanelMode,
    setSidebarPanelMode,
    formatPane,
    showSlideSorter,
    setShowSlideSorter,
    showReadingView,
    setShowReadingView,
    showOutlineView,
    setShowOutlineView,
    isShortcutHelpOpen,
    setIsShortcutHelpOpen,
    isAccessibilityPanelOpen,
    setIsAccessibilityPanelOpen,
    accessibilityIssues,
    setAccessibilityIssues,
    contextMenuState,
    setContextMenuState,
    canvasContextMenuState,
    setCanvasContextMenuState,
    tableEditorState,
    setTableEditorState,
    spellCheckEnabled,
    setSpellCheckEnabled,
    showGrid,
    setShowGrid,
    showRulers,
    setShowRulers,
    showGuides,
    setShowGuides,
    snapToGrid,
    setSnapToGrid,
    snapToShape,
    setSnapToShape,
    guides,
    setGuides,
    marqueeSelectionState,
    setMarqueeSelectionState,
    snapLines,
    setSnapLines,
    mediaDataUrls,
    setMediaDataUrls,
    activeTool,
    setActiveTool,
    drawingColor,
    setDrawingColor,
    drawingWidth,
    setDrawingWidth,
    isThemeEditorOpen,
    setIsThemeEditorOpen,
    isThemeGalleryOpen,
    setIsThemeGalleryOpen,
    formatPainterActive,
    setFormatPainterActive,
    isSelectionPaneOpen,
    setIsSelectionPaneOpen,
    eyedropperActive,
    setEyedropperActive
  };
}
function useCropSessionState() {
  const [cropSession, setCropSession] = React19.useState(null);
  const cropSessionRef = React19.useRef(null);
  const updateCropSession = React19.useCallback((session) => {
    cropSessionRef.current = session;
    setCropSession(session);
  }, []);
  return { cropSession, cropSessionRef, setCropSession: updateCropSession };
}

// src/viewer/hooks/useViewerState.ts
function useViewerState(input) {
  const core = useViewerCoreState();
  const ui = useViewerUIState(input.inspectorInitiallyOpen);
  const crop = useCropSessionState();
  return { ...core, ...ui, ...crop };
}
var glyphOutlineFontCache = /* @__PURE__ */ new pptx.GlyphOutlineFontCache();
var getGlyphOutline = /* @__PURE__ */ pptx.createGlyphOutlineLookup(glyphOutlineFontCache);

// src/viewer/hooks/useFontInjection.ts
var EMBEDDED_FONTS_STYLE_ID = "pptx-embedded-fonts";
var GOOGLE_FONTS_LINK_ID = "pptx-google-fonts";
var SYMBOL_FONTS_STYLE_ID = "pptx-symbol-font-fallback";
var SYMBOL_FONT_FAMILIES = [
  "Wingdings",
  "Wingdings 2",
  "Wingdings 3",
  "Symbol",
  "Webdings"
];
var FONT_NAME_UNSAFE_CHARS = /["\\\n\r;}<>]/u;
function useFontInjection({
  embeddedFonts,
  slides,
  googleFonts
}) {
  const googleFontsBase = pptx.resolveGoogleFontsCss2Base(googleFonts);
  React19.useEffect(() => {
    if (!embeddedFonts.length) {
      return;
    }
    const sheet = pptx.createEmbeddedFontsSheet(document, EMBEDDED_FONTS_STYLE_ID);
    sheet.set(embeddedFonts);
    return () => sheet.dispose();
  }, [embeddedFonts]);
  const referencedFamilies = React19.useMemo(() => pptx.collectReferencedFontFamilies(slides), [slides]);
  React19.useEffect(() => {
    let cancelled = false;
    void pptx.resolveGoogleWebfontHref(slides, embeddedFonts, void 0, googleFontsBase).then(
      (href) => {
        if (cancelled) {
          return null;
        }
        pptx.syncGoogleWebfontStylesheet(document, GOOGLE_FONTS_LINK_ID, href);
        return href;
      }
    );
    return () => {
      cancelled = true;
    };
  }, [embeddedFonts, slides, googleFontsBase]);
  React19.useEffect(() => () => document.getElementById(GOOGLE_FONTS_LINK_ID)?.remove(), []);
  const [, setOutlineFontsTick] = React19.useState(0);
  React19.useEffect(() => {
    let cancelled = false;
    void pptx.loadDeckWebfontOutlines({
      slides,
      embeddedFonts,
      googleFontsBase,
      cache: glyphOutlineFontCache,
      isCancelled: () => cancelled
    }).then((registered) => {
      if (registered && !cancelled) {
        setOutlineFontsTick((tick) => tick + 1);
      }
      return void 0;
    });
    return () => {
      cancelled = true;
    };
  }, [embeddedFonts, slides, googleFontsBase]);
  React19.useEffect(() => {
    const neededSymbolFonts = SYMBOL_FONT_FAMILIES.filter((f) => referencedFamilies.has(f));
    if (neededSymbolFonts.length === 0) {
      return;
    }
    const styleEl = document.createElement("style");
    styleEl.id = SYMBOL_FONTS_STYLE_ID;
    const rules = neededSymbolFonts.flatMap((font) => {
      if (typeof font !== "string" || FONT_NAME_UNSAFE_CHARS.test(font)) {
        return [];
      }
      return [
        `@font-face {
	font-family: "${font}";
	src: local("${font}"), local("${font} Regular");
	font-display: swap;
}`
      ];
    }).join("\n");
    styleEl.textContent = rules;
    document.head.appendChild(styleEl);
    return () => {
      const existing = document.getElementById(SYMBOL_FONTS_STYLE_ID);
      if (existing) {
        document.head.removeChild(existing);
      }
    };
  }, [referencedFamilies]);
}

// src/viewer/hooks/useLoadContent.ts
function useLoadContent({
  content,
  previewRoot,
  clearSelection,
  history,
  setSlides,
  setTemplateElementsBySlideId,
  mediaDataUrls,
  setCanvasSize,
  setSlideSizeEmu,
  setHeaderFooter,
  setFirstSlideNumber,
  setLayoutOptions,
  setSlideMasters,
  setModernCommentAuthors,
  setRecentColors,
  setTheme,
  setTableStyleMap,
  setTableStylesDefaultId,
  setTableStylesToDelete,
  setThemeOptions,
  setCustomShows,
  setActiveCustomShowId,
  setSections,
  setPresentationProperties,
  setViewProperties,
  setNotesMaster,
  setHandoutMaster,
  setNotesCanvasSize,
  setCustomProperties,
  setTagCollections,
  setCoreProperties,
  setAppProperties,
  setEmbeddedFonts,
  setActiveSlideIndex,
  setHasMacros,
  setSignatures,
  setGuides,
  setReadOnlyRecommendation,
  setModifyVerifier,
  setCompatToasts,
  setLoading,
  setFontProgress,
  googleFonts,
  hostFonts,
  setError,
  setIsDirty,
  setIsEncrypted,
  onContentApplied,
  allowExternalImages,
  initialSlide,
  limits
}) {
  const handlerRef = React19.useRef(null);
  const initialSlideRef = React19.useRef(initialSlide);
  initialSlideRef.current = initialSlide;
  const limitsRef = React19.useRef(limits);
  limitsRef.current = limits;
  const googleFontsRef = React19.useRef(googleFonts);
  googleFontsRef.current = googleFonts;
  const hostFontsRef = React19.useRef(hostFonts);
  hostFontsRef.current = hostFonts;
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const translateRef = React19.useRef(t);
  translateRef.current = t;
  const originalBufferRef = React19.useRef(null);
  const renderTokenRef = React19.useRef(0);
  React19.useEffect(() => {
    if (!content) {
      return;
    }
    let cancelled = false;
    const token = ++renderTokenRef.current;
    const handler = new pptx$1.PptxHandler();
    const resources = pptx.createPresentationLoadResources(handler);
    const preview = pptx.createProgressiveSlidePreview({
      getRoot: () => previewRoot?.current,
      isCurrent: () => !cancelled && token === renderTokenRef.current,
      translate: translateRef.current,
      initialSlide: initialSlideRef.current
    });
    const loadBlobUrls = resources.blobUrls;
    let releaseOutlineFonts;
    (async () => {
      try {
        setLoading(true);
        setFontProgress?.(null);
        setError(null);
        const buffer = content instanceof Uint8Array ? content.buffer.slice(content.byteOffset, content.byteOffset + content.byteLength) : content;
        originalBufferRef.current = buffer instanceof ArrayBuffer ? buffer : null;
        const fileSizeMB = buffer instanceof ArrayBuffer ? buffer.byteLength / (1024 * 1024) : 0;
        if (fileSizeMB > 50) {
          console.warn(
            `[pptx] Large file detected (${fileSizeMB.toFixed(1)} MB). Loading may use significant memory.`
          );
        }
        const previousHandler = handlerRef.current;
        let webfonts;
        const startWebfonts = (deckSlides, deckEmbeddedFonts) => {
          if (typeof document === "undefined" || cancelled || token !== renderTokenRef.current) {
            return;
          }
          webfonts = pptx.prepareDeckWebfonts({
            document,
            linkId: GOOGLE_FONTS_LINK_ID,
            slides: chunkK5KZYY7I_js.partitionTemplateElements(deckSlides).slides,
            embeddedFonts: deckEmbeddedFonts,
            googleFontsBase: pptx.resolveGoogleFontsCss2Base(googleFontsRef.current),
            // The host `fonts`: awaited (bounded) before the deck is shown.
            hostFonts: hostFontsRef.current?.current,
            onProgress: (progress) => {
              if (!cancelled && token === renderTokenRef.current) {
                setFontProgress?.(progress);
              }
            }
          });
        };
        if (typeof document !== "undefined") {
          pptx.prefetchDeckWebfonts({
            document,
            linkId: GOOGLE_FONTS_LINK_ID,
            bytes: buffer,
            googleFontsBase: pptx.resolveGoogleFontsCss2Base(googleFontsRef.current)
          });
        }
        const parsed = await handler.load(buffer, {
          recoveryCopy: pptx.isRecoveredPresentation(content),
          allowExternalImages,
          limits: limitsRef.current,
          onSlidesParsed: (deck) => startWebfonts([...deck.slides], [...deck.embeddedFonts]),
          onSlideLoaded: (progress) => preview.show(handler, progress)
        });
        if (cancelled || token !== renderTokenRef.current) {
          return;
        }
        if (!webfonts) {
          startWebfonts(parsed.slides, parsed.embeddedFonts ?? []);
        }
        const nextMediaUrls = await pptx.resolveMediaUrls(handler, parsed.slides, loadBlobUrls);
        const { paths: imagePaths, refs: imageRefs } = pptx.collectImagePaths(parsed.slides);
        let nextSlides = parsed.slides;
        if (imagePaths.size > 0) {
          const resolvedMap = /* @__PURE__ */ new Map();
          await Promise.all(
            Array.from(imagePaths).map(async (path) => {
              try {
                const url = await handler.getImageData(path);
                if (url) {
                  resolvedMap.set(path, url);
                }
              } catch {
              }
            })
          );
          nextSlides = parsed.slides.map((s) => {
            const newElements = pptx.applyImagePathPatches(s.elements, resolvedMap, imageRefs);
            return newElements === s.elements ? s : { ...s, elements: newElements };
          });
        }
        nextSlides = await pptx.resolveTableCellImageUrls(
          nextSlides,
          (path) => handler.getImageData(path)
        );
        const nextTableStyleMap = await pptx.resolveTableStyleImageUrls(
          parsed.tableStyleMap,
          (path) => handler.getImageData(path)
        );
        nextSlides = await pptx.resolveTextFillBlipUrls(
          nextSlides,
          (path) => handler.getImageData(path)
        );
        const partition = chunkK5KZYY7I_js.partitionTemplateElements(nextSlides);
        await webfonts;
        if (cancelled || token !== renderTokenRef.current) {
          return;
        }
        previousHandler?.dispose();
        for (const url of mediaDataUrls.values()) {
          if (url.startsWith("blob:")) {
            URL.revokeObjectURL(url);
          }
        }
        mediaDataUrls.clear();
        for (const [path, url] of nextMediaUrls) {
          mediaDataUrls.set(path, url);
        }
        resources.commit();
        handlerRef.current = handler;
        setSlides(partition.slides);
        setTemplateElementsBySlideId(partition.templateElementsBySlideId);
        setCanvasSize({
          width: parsed.width ?? chunkK5KZYY7I_js.DEFAULT_CANVAS_WIDTH,
          height: parsed.height ?? chunkK5KZYY7I_js.DEFAULT_CANVAS_HEIGHT
        });
        setSlideSizeEmu(
          typeof parsed.widthEmu === "number" && typeof parsed.heightEmu === "number" && parsed.widthEmu > 0 && parsed.heightEmu > 0 ? {
            widthEmu: parsed.widthEmu,
            heightEmu: parsed.heightEmu,
            type: parsed.slideSizeType ?? ""
          } : void 0
        );
        setHeaderFooter(parsed.headerFooter ?? {});
        setFirstSlideNumber(parsed.firstSlideNumber);
        setLayoutOptions(parsed.layoutOptions ?? []);
        setSlideMasters(parsed.slideMasters ?? []);
        setModernCommentAuthors(parsed.modernCommentAuthors ?? []);
        setRecentColors(pptx.seedRecentColors({ mruColors: parsed.mruColors }));
        setTheme(parsed.theme);
        setTableStyleMap(nextTableStyleMap);
        setTableStylesDefaultId(parsed.tableStylesDefaultId);
        setTableStylesToDelete([]);
        setThemeOptions(parsed.themeOptions ?? []);
        setCustomShows(parsed.customShows ?? []);
        setActiveCustomShowId(
          pptx.resolveAuthoredCustomShowId(parsed.presentationProperties, parsed.customShows) ?? null
        );
        setSections(parsed.sections ?? []);
        setPresentationProperties(parsed.presentationProperties ?? {});
        setViewProperties(parsed.viewProperties);
        setNotesMaster(parsed.notesMaster);
        setHandoutMaster(parsed.handoutMaster);
        if (typeof parsed.notesWidthEmu === "number" && typeof parsed.notesHeightEmu === "number" && parsed.notesWidthEmu > 0 && parsed.notesHeightEmu > 0) {
          setNotesCanvasSize({
            width: Math.round(parsed.notesWidthEmu / 9525),
            height: Math.round(parsed.notesHeightEmu / 9525)
          });
        } else {
          setNotesCanvasSize(void 0);
        }
        setCustomProperties(parsed.customProperties ?? []);
        setTagCollections(parsed.tags ?? []);
        setCoreProperties(parsed.coreProperties);
        setAppProperties(parsed.appProperties);
        setEmbeddedFonts(parsed.embeddedFonts ?? []);
        releaseOutlineFonts = glyphOutlineFontCache.registerEmbeddedFonts(
          parsed.embeddedFonts ?? []
        );
        setHasMacros(parsed.hasMacros === true);
        setSignatures(parsed.signatures);
        setGuides(pptx.buildInitialGuides(parsed.presentationGuides, parsed.slides[0]?.guides));
        setReadOnlyRecommendation(pptx.readOnlyRecommendation(parsed));
        setModifyVerifier(parsed.modifyVerifier ?? void 0);
        setCompatToasts(
          pptx.compatibilityWarningToasts([
            ...parsed.warnings ?? [],
            ...parsed.slides.flatMap((slide) => slide.warnings ?? [])
          ])
        );
        setActiveSlideIndex(
          pptx.resolveInitialSlideIndex(initialSlideRef.current, parsed.slides.length)
        );
        clearSelection();
        setIsDirty(false);
        history.resetHistory();
        onContentApplied?.();
      } catch (err) {
        if (!cancelled && token === renderTokenRef.current) {
          if (err instanceof pptx$1.EncryptedFileError) {
            setIsEncrypted(true);
          } else {
            console.error("[pptx] Failed to load presentation content:", err);
            setError(pptx.pptxLoadErrorMessage(err, translateRef.current));
          }
        }
      } finally {
        preview.dispose();
        resources.releaseIfUncommitted();
        if (!cancelled && token === renderTokenRef.current) {
          setFontProgress?.(null);
          setLoading(false);
        }
      }
    })();
    return () => {
      cancelled = true;
      for (const url of loadBlobUrls) {
        URL.revokeObjectURL(url);
      }
      releaseOutlineFonts?.();
      if (handlerRef.current) {
        handlerRef.current.dispose();
        handlerRef.current = null;
      }
    };
  }, [content]);
  return { handlerRef };
}
function useAutosave(input) {
  const { isDirty, filePath, enabled = true } = input;
  const intervalMs = pptx.resolveAutosaveIntervalMs({
    hostIntervalMs: input.intervalMs,
    optionsIntervalSeconds: input.intervalSeconds
  });
  const live = React19.useRef(input);
  live.current = input;
  const [controller] = React19.useState(
    () => pptx.createAutosaveController({
      getActivation: () => ({ active: live.current.enabled ?? true }),
      getFilePath: () => live.current.filePath,
      getIntervalMs: () => pptx.resolveAutosaveIntervalMs({
        hostIntervalMs: live.current.intervalMs,
        optionsIntervalSeconds: live.current.intervalSeconds
      }),
      serialize: () => live.current.serializeSlides(),
      getStorage: () => live.current.storage,
      onSaved: (data) => live.current.onSaved?.(data),
      writeSnapshot: pptx.saveAutosaveSnapshot,
      // serializeSlides already overlays the live inline draft from its refs.
      getInlineEditingId: () => live.current.getInlineEditingId?.()
    })
  );
  if (input.inlineDraftSinkRef) {
    input.inlineDraftSinkRef.current = controller;
  }
  const { status } = useController(controller);
  React19.useEffect(() => {
    controller.refresh();
  }, [controller, enabled, filePath, intervalMs]);
  React19.useEffect(() => {
    controller.observe(isDirty, live.current.getChangeSources?.() ?? []);
  });
  React19.useEffect(() => () => controller.markClean(), [controller]);
  return {
    autosaveStatus: status,
    triggerAutosave: () => controller.saveNow()
  };
}

// src/viewer/hooks/useTextElementOperations.ts
function showRewrittenText(element, selection) {
  pptx.showLiveText(element, selection);
  document.querySelector("[data-inline-editor]")?.dispatchEvent(new InputEvent("input", { bubbles: true }));
}
function useTextElementOperations(input) {
  const {
    selectedElement,
    inlineEditingElementId,
    inlineEditingText,
    inlineEditingSnapshotRef,
    setInlineEditingElementId,
    updateSelectedElement,
    listConversionScope
  } = input;
  const liveTextSegments = React19.useCallback(() => {
    if (!selectedElement || !pptx$1.hasTextProperties(selectedElement)) {
      return void 0;
    }
    if (selectedElement.id !== inlineEditingElementId) {
      return selectedElement.textSegments;
    }
    const snapshot = inlineEditingSnapshotRef?.current;
    if (snapshot?.elementId === selectedElement.id && snapshot.text === inlineEditingText && snapshot.textSegments) {
      return snapshot.textSegments;
    }
    return pptx.remapTextToSegments(
      inlineEditingText,
      selectedElement.textSegments,
      selectedElement.textStyle
    );
  }, [selectedElement, inlineEditingElementId, inlineEditingText, inlineEditingSnapshotRef]);
  const latestStyleUpdate = React19.useRef(void 0);
  const latestSelectedId = React19.useRef(void 0);
  const updateSelectedTextStyle = React19.useCallback(
    (updates) => {
      const held = () => reactDom.flushSync(() => latestStyleUpdate.current?.(updates));
      if (pptx.deferWhileComposing(() => latestSelectedId.current, held)) {
        return;
      }
      if (!selectedElement || !pptx$1.hasTextProperties(selectedElement)) {
        return;
      }
      const isLiveEditing = selectedElement.id === inlineEditingElementId;
      let currentSegments = liveTextSegments();
      const selectionResult = pptx.getInlineEditorSelectionResult(currentSegments, {
        preserveCaret: updates.listType !== void 0
      });
      if (selectionResult.kind === "unsupported" || selectionResult.snapshot && (!isLiveEditing || selectionResult.snapshot.elementId !== selectedElement.id)) {
        return;
      }
      currentSegments = selectionResult.snapshot?.textSegments ?? currentSegments;
      const inlineSel = selectionResult.selection;
      if (isLiveEditing && !selectionResult.snapshot && updates.listType === void 0) {
        const live = pptx.liveTextFormatPatch(
          selectedElement,
          pptx.wholeTextStylePatch(selectedElement, updates)
        );
        if ("text" in live) {
          updateSelectedElement(live);
          return;
        }
      }
      if (selectionResult.snapshot) {
        const draft = selectionResult.snapshot;
        const patch2 = pptx.buildInlineListStylePatch(
          {
            ...selectedElement,
            text: draft.text,
            textSegments: currentSegments
          },
          updates,
          inlineSel,
          { listConversionScope }
        );
        if (!patch2 || !("textSegments" in patch2)) {
          return;
        }
        const formatted = pptx.applyActiveInlineListFormatting({
          ...draft,
          textSegments: patch2.textSegments
        });
        if (formatted?.kind !== "supported") {
          return;
        }
        updateSelectedElement({
          ...patch2,
          text: draft.text,
          textSegments: formatted.snapshot.textSegments
        });
        return;
      }
      if (updates.listType) {
        const result = pptx.applyListStyleUpdate(
          { ...selectedElement, textSegments: currentSegments },
          updates,
          inlineSel,
          { listConversionScope }
        );
        pptx.setPendingSelectionRestore(result.selection);
        updateSelectedElement({
          ...result.patch,
          ...isLiveEditing ? { text: inlineEditingText } : {}
        });
        return;
      }
      const { patch, newSelection } = pptx.applyTextStyleUpdate(
        selectedElement,
        updates,
        inlineSel,
        currentSegments
      );
      if (newSelection) {
        pptx.setPendingSelectionRestore(newSelection);
      }
      updateSelectedElement({
        ...patch,
        ...isLiveEditing ? { text: inlineEditingText } : {}
      });
    },
    [
      selectedElement,
      updateSelectedElement,
      inlineEditingElementId,
      inlineEditingText,
      liveTextSegments,
      listConversionScope
    ]
  );
  latestStyleUpdate.current = updateSelectedTextStyle;
  latestSelectedId.current = selectedElement?.id;
  const toggleSelectedBullets = React19.useCallback(
    (kind) => {
      if (!selectedElement || !pptx$1.hasTextProperties(selectedElement)) {
        return;
      }
      const currentSegments = liveTextSegments();
      const result = pptx.getInlineEditorSelectionResult(currentSegments, { preserveCaret: true });
      if (result.kind === "unsupported" || result.snapshot && (selectedElement.id !== inlineEditingElementId || result.snapshot.elementId !== selectedElement.id)) {
        return;
      }
      const draft = result.snapshot;
      const { patch, newSelection } = pptx.toggleSelectionBullets(
        selectedElement,
        kind,
        result.selection,
        draft?.textSegments ?? currentSegments,
        { listConversionScope }
      );
      if (draft) {
        if (!("textSegments" in patch) || !patch.textSegments) {
          return;
        }
        const formatted = pptx.applyActiveInlineListFormatting({
          ...draft,
          textSegments: patch.textSegments
        });
        if (formatted?.kind !== "supported") {
          return;
        }
        updateSelectedElement({
          ...patch,
          text: draft.text,
          textSegments: formatted.snapshot.textSegments
        });
        return;
      }
      if (newSelection) {
        pptx.setPendingSelectionRestore(newSelection);
      }
      updateSelectedElement({
        ...patch,
        ...selectedElement.id === inlineEditingElementId ? { text: inlineEditingText } : {}
      });
    },
    [
      selectedElement,
      liveTextSegments,
      updateSelectedElement,
      inlineEditingElementId,
      inlineEditingText,
      listConversionScope
    ]
  );
  const updateSelectedTextCase = React19.useCallback(
    (mode) => {
      if (!selectedElement || !pptx$1.hasTextProperties(selectedElement)) {
        return;
      }
      const isLiveEditing = selectedElement.id === inlineEditingElementId;
      let currentSegments = liveTextSegments();
      const selectionResult = pptx.getInlineEditorSelectionResult(currentSegments);
      if (selectionResult.kind === "unsupported" || selectionResult.snapshot && (!isLiveEditing || selectionResult.snapshot.elementId !== selectedElement.id)) {
        return;
      }
      currentSegments = selectionResult.snapshot?.textSegments ?? currentSegments;
      const inlineSel = (isLiveEditing && !selectionResult.snapshot ? pptx.readLiveTextSelection(currentSegments) : void 0) ?? selectionResult.selection;
      if (selectionResult.snapshot) {
        const next = pptx.transformInlineListCase(selectionResult.snapshot, inlineSel, mode);
        if (next !== selectionResult.snapshot) {
          setInlineEditingElementId(null);
          updateSelectedElement({
            text: next.text,
            textSegments: next.textSegments
          });
        }
        return;
      }
      if (inlineSel && currentSegments) {
        const newSegments = pptx.applyCaseTransformToSegments(currentSegments, inlineSel, mode);
        const text = isLiveEditing ? pptx.inlineListBodyText(newSegments) : void 0;
        const patch = { textSegments: newSegments, ...text === void 0 ? {} : { text } };
        if (isLiveEditing) {
          showRewrittenText({ ...selectedElement, ...patch }, inlineSel);
        }
        updateSelectedElement(patch);
        return;
      }
      const updates = {};
      if (currentSegments && currentSegments.length > 0) {
        updates.textSegments = pptx.applyCaseTransformToSegments(
          currentSegments,
          null,
          mode
        );
      }
      const baseText = isLiveEditing ? inlineEditingText : selectedElement.text;
      if (typeof baseText === "string") {
        updates.text = pptx.transformTextCase(baseText, mode);
      }
      if (isLiveEditing) {
        showRewrittenText({ ...selectedElement, ...updates }, null);
      }
      updateSelectedElement(updates);
    },
    [
      selectedElement,
      updateSelectedElement,
      inlineEditingElementId,
      inlineEditingText,
      liveTextSegments,
      setInlineEditingElementId
    ]
  );
  return { updateSelectedTextStyle, updateSelectedTextCase, toggleSelectedBullets };
}

// src/viewer/hooks/useElementOperations.ts
function useElementOperations(input) {
  const {
    activeSlide,
    activeSlideIndex,
    selectedElement,
    selectedElementId,
    editTemplateMode,
    templateElements,
    masterView,
    history,
    setSlides,
    setTemplateElementsBySlideId,
    setSelectedElementId,
    setSelectedElementIds,
    setInlineEditingElementId,
    setContextMenuState,
    inlineEditingElementId,
    inlineEditingText,
    inlineEditingSnapshotRef,
    listConversionScope
  } = input;
  const applySelection = React19.useCallback(
    (primaryId, ids = []) => {
      setSelectedElementId(primaryId);
      setSelectedElementIds(ids);
    },
    [setSelectedElementId, setSelectedElementIds]
  );
  const clearSelection = React19.useCallback(() => {
    applySelection(null, []);
    setInlineEditingElementId(null);
    setContextMenuState(null);
  }, [applySelection, setInlineEditingElementId, setContextMenuState]);
  const applyMasterViewWrite = React19.useCallback(
    (write) => {
      if (!write || !masterView) {
        return false;
      }
      if (write.slideMasters) {
        masterView.setSlideMasters(write.slideMasters);
      }
      if (write.notesMaster) {
        masterView.setNotesMaster(write.notesMaster);
      }
      if (write.handoutMaster) {
        masterView.setHandoutMaster(write.handoutMaster);
      }
      history.markDirty();
      return true;
    },
    [history, masterView]
  );
  const updateElementById = React19.useCallback(
    (elementId, updates) => {
      if (masterView?.target) {
        applyMasterViewWrite(
          pptx.updateMasterViewElement(masterView, masterView.target, elementId, updates)
        );
        return;
      }
      if (chunkK5KZYY7I_js.isTemplateElementId(elementId)) {
        const slideId = activeSlide?.id;
        if (slideId) {
          setTemplateElementsBySlideId((prev) => ({
            ...prev,
            [slideId]: (prev[slideId] ?? []).map(
              (el) => el.id === elementId ? { ...el, ...updates } : el
            )
          }));
        }
      } else {
        setSlides((prev) => pptx.updateElement(prev, activeSlideIndex, elementId, updates));
      }
      history.markDirty();
    },
    [
      activeSlide?.id,
      activeSlideIndex,
      applyMasterViewWrite,
      history,
      masterView,
      setSlides,
      setTemplateElementsBySlideId
    ]
  );
  const updateElementsById = React19.useCallback(
    (entries) => {
      if (entries.length === 0) {
        return;
      }
      if (masterView?.target) {
        applyMasterViewWrite(pptx.updateMasterViewElements(masterView, masterView.target, entries));
        return;
      }
      const patches = new Map(entries.map((entry) => [entry.id, entry.patch]));
      const slideId = activeSlide?.id;
      const apply = (list) => list.map(
        (el) => patches.has(el.id) ? { ...el, ...patches.get(el.id) } : el
      );
      if (slideId && entries.some((entry) => chunkK5KZYY7I_js.isTemplateElementId(entry.id))) {
        setTemplateElementsBySlideId((prev) => ({
          ...prev,
          [slideId]: apply(prev[slideId] ?? [])
        }));
      }
      if (entries.some((entry) => !chunkK5KZYY7I_js.isTemplateElementId(entry.id))) {
        setSlides(
          (prev) => entries.reduce(
            (acc, entry) => chunkK5KZYY7I_js.isTemplateElementId(entry.id) ? acc : pptx.updateElement(acc, activeSlideIndex, entry.id, entry.patch),
            prev
          )
        );
      }
      history.markDirty();
    },
    [
      activeSlide?.id,
      activeSlideIndex,
      applyMasterViewWrite,
      history,
      masterView,
      setSlides,
      setTemplateElementsBySlideId
    ]
  );
  const updateSelectedElement = React19.useCallback(
    (updates) => {
      if (!selectedElementId) {
        return;
      }
      updateElementById(selectedElementId, updates);
    },
    [selectedElementId, updateElementById]
  );
  const updateSelectedShapeStyle = React19.useCallback(
    (updates) => {
      if (!selectedElement || !pptx$1.hasShapeProperties(selectedElement)) {
        return;
      }
      updateSelectedElement({
        shapeStyle: { ...selectedElement.shapeStyle, ...updates }
      });
    },
    [selectedElement, updateSelectedElement]
  );
  const { updateSelectedTextStyle, updateSelectedTextCase, toggleSelectedBullets } = useTextElementOperations({
    selectedElement,
    inlineEditingElementId,
    inlineEditingText,
    inlineEditingSnapshotRef,
    setInlineEditingElementId,
    updateSelectedElement,
    listConversionScope
  });
  const updateSlides = React19.useCallback(
    (updater) => {
      setSlides((prev) => updater(prev));
    },
    [setSlides]
  );
  const masterViewTarget = masterView?.target ?? null;
  const activeElements = masterViewTarget ? pptx.masterViewElements(masterView, masterViewTarget) : editTemplateMode ? templateElements : activeSlide?.elements ?? [];
  const updateActiveElements = React19.useCallback(
    (updater) => {
      if (masterView?.target) {
        applyMasterViewWrite(
          pptx.replaceMasterViewElements(
            masterView,
            masterView.target,
            updater(pptx.masterViewElements(masterView, masterView.target))
          )
        );
        return;
      }
      if (editTemplateMode) {
        const slideId = activeSlide?.id;
        if (!slideId) {
          return;
        }
        setTemplateElementsBySlideId((prev) => ({
          ...prev,
          [slideId]: updater(prev[slideId] ?? [])
        }));
      } else {
        setSlides(
          (prev) => prev.map(
            (s, i) => i === activeSlideIndex ? { ...s, elements: updater(s.elements) } : s
          )
        );
      }
    },
    [
      applyMasterViewWrite,
      editTemplateMode,
      masterView,
      activeSlide?.id,
      activeSlideIndex,
      setSlides,
      setTemplateElementsBySlideId
    ]
  );
  const serializeSlides = React19.useCallback(async () => {
    return null;
  }, []);
  return {
    applySelection,
    clearSelection,
    updateElementById,
    updateElementsById,
    updateSelectedElement,
    updateSelectedShapeStyle,
    updateSelectedTextStyle,
    toggleSelectedBullets,
    updateSelectedTextCase,
    updateSlides,
    activeElements,
    updateActiveElements,
    serializeSlides
  };
}
function useSectionOperations(input) {
  const { sections, setSections, slides, setSlides, markDirty } = input;
  const addSection = React19.useCallback(
    (name, afterSlideIndex) => {
      const result = pptx.addSection(sections, slides, name, afterSlideIndex);
      setSlides(result.slides);
      setSections(result.sections);
      markDirty();
    },
    [sections, slides, setSlides, setSections, markDirty]
  );
  const renameSection = React19.useCallback(
    (sectionId, newName) => {
      const result = pptx.renameSection(sections, slides, sectionId, newName);
      setSections(result.sections);
      setSlides(result.slides);
      markDirty();
    },
    [sections, slides, setSections, setSlides, markDirty]
  );
  const deleteSection = React19.useCallback(
    (sectionId) => {
      const result = pptx.deleteSection(sections, slides, sectionId);
      setSections(result.sections);
      setSlides(result.slides);
      markDirty();
    },
    [sections, slides, setSections, setSlides, markDirty]
  );
  const moveSectionUp = React19.useCallback(
    (sectionId) => {
      setSections(pptx.moveSectionUp(sections, sectionId));
      markDirty();
    },
    [sections, setSections, markDirty]
  );
  const moveSectionDown = React19.useCallback(
    (sectionId) => {
      setSections(pptx.moveSectionDown(sections, sectionId));
      markDirty();
    },
    [sections, setSections, markDirty]
  );
  const moveSlidesToSection = React19.useCallback(
    (slideIndexes, targetSectionId) => {
      const result = pptx.moveSlidesToSection(sections, slides, slideIndexes, targetSectionId);
      setSlides(result.slides);
      setSections(result.sections);
      markDirty();
    },
    [sections, slides, setSlides, setSections, markDirty]
  );
  const toggleSectionCollapse = React19.useCallback(
    (sectionId) => {
      setSections(
        (prev) => prev.map((sec) => sec.id === sectionId ? { ...sec, collapsed: !sec.collapsed } : sec)
      );
      markDirty();
    },
    [setSections, markDirty]
  );
  return {
    addSection,
    renameSection,
    deleteSection,
    moveSectionUp,
    moveSectionDown,
    moveSlidesToSection,
    toggleSectionCollapse
  };
}

// src/viewer/utils/selection-handle-overlay.ts
var VIEWPORT_SELECTOR = "[data-pptx-viewport]";
function findSelectionHandleHost(elementNode, elementId) {
  const scope = elementNode.closest(VIEWPORT_SELECTOR) ?? elementNode.parentElement;
  if (!scope) {
    return null;
  }
  for (const candidate of scope.querySelectorAll("[data-pptx-handle-for]")) {
    if (candidate.getAttribute("data-pptx-handle-for") === elementId) {
      return candidate;
    }
  }
  return null;
}
function syncSelectionHandleOverlay(elementNode, elementId, geometry) {
  const host = findSelectionHandleHost(elementNode, elementId);
  for (const node of [elementNode, host]) {
    if (!(node instanceof HTMLElement)) {
      continue;
    }
    if (geometry.width !== void 0) {
      node.style.setProperty("--pptx-selection-width", `${geometry.width}px`);
    }
    if (geometry.height !== void 0) {
      node.style.setProperty("--pptx-selection-height", `${geometry.height}px`);
    }
  }
  if (!host) {
    return;
  }
  if (geometry.x !== void 0) {
    host.style.left = `${geometry.x}px`;
  }
  if (geometry.y !== void 0) {
    host.style.top = `${geometry.y}px`;
  }
  if (geometry.width !== void 0) {
    host.style.width = `${geometry.width}px`;
  }
  if (geometry.height !== void 0) {
    host.style.height = `${geometry.height}px`;
  }
  if (geometry.transform !== void 0) {
    host.style.transform = geometry.transform;
  }
}

// src/viewer/hooks/canvas-gestures.ts
var animationFrames = {
  request: (callback) => requestAnimationFrame(callback),
  cancel: (handle) => cancelAnimationFrame(handle)
};
function createCanvasGestures(getInput, frames = animationFrames) {
  let armed = null;
  let pending = null;
  let frameHandle = 0;
  let lastSnapLinesKey = "";
  const liveTarget = () => {
    const { livePatcher, editTemplateMode, activeSlide } = getInput();
    return livePatcher && !editTemplateMode && livePatcher.isActive() ? { patcher: livePatcher, slideId: activeSlide?.id } : void 0;
  };
  function showSnapLines(lines) {
    const next = lines.map((line) => ({
      axis: line.axis === "v" ? "x" : "y",
      position: line.position
    }));
    const key = JSON.stringify(next);
    if (key !== lastSnapLinesKey) {
      lastSnapLinesKey = key;
      getInput().setSnapLines(next);
    }
  }
  function paintMove(drag, transform) {
    const start = drag.startPositionsById[transform.id];
    if (!start) {
      return;
    }
    drag.lastDx = transform.x - start.x;
    drag.lastDy = transform.y - start.y;
    const live = liveTarget();
    for (const [id, from] of Object.entries(drag.startPositionsById)) {
      const x = from.x + drag.lastDx;
      const y = from.y + drag.lastDy;
      const domEl = drag.domEls.get(id);
      if (domEl) {
        domEl.style.left = `${x}px`;
        domEl.style.top = `${y}px`;
        syncSelectionHandleOverlay(domEl, id, { x, y });
      }
      if (live) {
        pptx.publishLiveGeometry(live.patcher, live.slideId, id, { x, y });
      }
    }
  }
  function paintResize(resize, transform) {
    const { x, y } = transform;
    const width = Math.max(transform.width, chunkK5KZYY7I_js.MIN_ELEMENT_SIZE);
    const height = Math.max(transform.height, chunkK5KZYY7I_js.MIN_ELEMENT_SIZE);
    resize.lastX = x;
    resize.lastY = y;
    resize.lastWidth = transform.width;
    resize.lastHeight = transform.height;
    if (resize.domEl) {
      Object.assign(resize.domEl.style, {
        left: `${x}px`,
        top: `${y}px`,
        width: `${width}px`,
        height: `${height}px`
      });
      syncSelectionHandleOverlay(resize.domEl, resize.elementId, { x, y, width, height });
    }
    const live = liveTarget();
    if (live) {
      pptx.publishLiveGeometry(live.patcher, live.slideId, resize.elementId, { x, y, width, height });
    }
  }
  function paintPending() {
    const frame = pending;
    pending = null;
    frameHandle = 0;
    if (!frame || !armed) {
      return;
    }
    if (armed.kind === "move") {
      armed.drag.moved = true;
      showSnapLines(frame.lines);
      paintMove(armed.drag, frame.transform);
    } else {
      armed.resize.moved = true;
      paintResize(armed.resize, frame.transform);
    }
  }
  function flushFrame() {
    if (frameHandle !== 0) {
      frames.cancel(frameHandle);
    }
    paintPending();
  }
  const controller = pptx.createGestureController({
    getScale: () => getInput().editorScale,
    // Axis-aligned, as the canvas has always moved and resized (no rotation).
    getElementBox: (id) => {
      const el = getInput().elementLookup.get(id);
      return el ? { x: el.x, y: el.y, width: el.width, height: el.height } : void 0;
    },
    getSiblings: () => {
      const { editTemplateMode, templateElements, activeSlide } = getInput();
      const source = editTemplateMode ? templateElements : activeSlide?.elements ?? [];
      return source.map(({ id, x, y, width, height }) => ({ id, x, y, width, height }));
    },
    getSnapToGrid: () => getInput().snapToGrid,
    getGridSize: () => getInput().gridSpacingPx,
    getSnapToShape: () => getInput().snapToShape,
    getGuides: () => getInput().guides.map(({ axis, position }) => ({ axis, position })),
    getMinSize: () => chunkK5KZYY7I_js.MIN_ELEMENT_SIZE,
    getSnapExcludeIds: () => armed?.kind === "move" ? Object.keys(armed.drag.startPositionsById) : [],
    getStageOrigin: () => {
      const rect = getInput().canvasStageRef.current?.getBoundingClientRect();
      return { left: rect?.left ?? 0, top: rect?.top ?? 0 };
    },
    onStart: () => void 0,
    onPreview: (transform, lines) => {
      pending = { transform, lines };
      if (frameHandle === 0) {
        frameHandle = frames.request(paintPending);
      }
    },
    onEnd: (transform, moved) => {
      flushFrame();
      const ended = armed;
      armed = null;
      if (ended) {
        finishGesture(ended, moved ? transform : null);
      }
    }
  });
  function finishGesture(ended, transform) {
    const input = getInput();
    if (transform) {
      if (ended.kind === "move") {
        commitMove(input, ended.drag);
      } else {
        commitResize(input, ended.resize);
      }
      input.justInteractedRef.current = true;
      input.livePatcher?.flush();
    }
    input.dragStateRef.current = null;
    input.resizeStateRef.current = null;
    lastSnapLinesKey = "";
    input.setSnapLines([]);
    if (transform) {
      input.markDirty();
    }
    input.setPointerCommitNonce((n) => n + 1);
  }
  return {
    begin(kind, id, pointer) {
      if (controller.isActive()) {
        return;
      }
      const input = getInput();
      const drag = input.dragStateRef.current;
      const resize = input.resizeStateRef.current;
      armed = kind === "move" && drag ? { kind, drag } : kind === "resize" && resize ? { kind, resize } : null;
      if (!armed) {
        return;
      }
      lastSnapLinesKey = "";
      const handle = armed.kind === "resize" ? armed.resize.handle : void 0;
      controller.begin(kind, id, pointer, handle);
      if (!controller.isActive()) {
        armed = null;
      }
    },
    isActive: () => controller.isActive(),
    dispose: () => {
      if (frameHandle !== 0) {
        frames.cancel(frameHandle);
        frameHandle = 0;
      }
      pending = null;
      armed = null;
      controller.dispose();
    }
  };
}
function commitMove(input, drag) {
  const { lastDx: dx, lastDy: dy } = drag;
  const movedIds = new Set(Object.keys(drag.startPositionsById));
  const moveElements = (elements) => {
    const moved = elements.map((el) => {
      const start = drag.startPositionsById[el.id];
      return start ? { ...el, x: start.x + dx, y: start.y + dy } : el;
    });
    return chunkK5KZYY7I_js.applyReroutedConnectors(moved, chunkK5KZYY7I_js.rerouteConnectorsForMovedElements(moved, movedIds));
  };
  if (input.editTemplateMode) {
    const slideId = input.activeSlide?.id;
    if (slideId) {
      input.setTemplateElementsBySlideId((prev) => ({
        ...prev,
        [slideId]: moveElements(prev[slideId] ?? [])
      }));
    }
    return;
  }
  input.updateSlides(
    (prev) => prev.map(
      (s, i) => i !== input.activeSlideIndex ? s : { ...s, elements: moveElements(s.elements) }
    )
  );
}
function commitResize(input, resize) {
  input.updateElementById(resize.elementId, {
    x: resize.lastX,
    y: resize.lastY,
    width: resize.lastWidth,
    height: resize.lastHeight
  });
  const movedIds = /* @__PURE__ */ new Set([resize.elementId]);
  input.updateSlides(
    (prev) => prev.map((s, i) => {
      if (i !== input.activeSlideIndex) {
        return s;
      }
      const rerouted = chunkK5KZYY7I_js.rerouteConnectorsForMovedElements(s.elements, movedIds);
      return rerouted.length === 0 ? s : { ...s, elements: chunkK5KZYY7I_js.applyReroutedConnectors(s.elements, rerouted) };
    })
  );
}
function processPointerMove(e, input) {
  const {
    editorScale,
    canvasStageRef,
    canvasSize,
    marqueeStateRef,
    shapeAdjustmentDragStateRef,
    setMarqueeSelectionState,
    updateElementById
  } = input;
  const marquee = marqueeStateRef.current;
  if (marquee) {
    processMarqueeMove(
      e,
      marquee,
      canvasStageRef,
      canvasSize,
      editorScale,
      setMarqueeSelectionState
    );
    return;
  }
  const adj = shapeAdjustmentDragStateRef.current;
  if (adj) {
    processAdjustmentMove(e, adj, editorScale, updateElementById);
  }
}
function processMarqueeMove(e, marquee, canvasStageRef, canvasSize, editorScale, setMarqueeSelectionState) {
  const stage = canvasStageRef.current;
  if (!stage) {
    return;
  }
  const rect = stage.getBoundingClientRect();
  marquee.currentX = Math.max(0, Math.min(canvasSize.width, (e.clientX - rect.left) / editorScale));
  marquee.currentY = Math.max(0, Math.min(canvasSize.height, (e.clientY - rect.top) / editorScale));
  setMarqueeSelectionState({ ...marquee });
}
function processAdjustmentMove(e, adj, editorScale, updateElementById) {
  const dx = (e.clientX - adj.startClientX) / editorScale;
  const dy = (e.clientY - adj.startClientY) / editorScale;
  const adjustments = pptx.getDraggedShapeAdjustments(adj, dx, dy);
  if (!adj.moved && Math.hypot(dx, dy) > 2) {
    adj.moved = true;
  }
  if (adj.moved) {
    updateElementById(adj.elementId, {
      shapeAdjustments: adjustments
    });
  }
}
function processPointerUp(input) {
  const {
    editTemplateMode,
    templateElements,
    activeSlide,
    marqueeStateRef,
    dragStateRef,
    resizeStateRef,
    shapeAdjustmentDragStateRef,
    justInteractedRef,
    gestureRef,
    setMarqueeSelectionState,
    setPointerCommitNonce,
    applySelection,
    clearSelection,
    markDirty,
    livePatcher
  } = input;
  const marquee = marqueeStateRef.current;
  const adj = shapeAdjustmentDragStateRef.current;
  if (marquee) {
    commitMarquee(
      marquee,
      editTemplateMode,
      templateElements,
      activeSlide,
      applySelection,
      clearSelection
    );
  }
  if (!gestureRef?.current?.isActive()) {
    dragStateRef.current = null;
    resizeStateRef.current = null;
  }
  if (adj?.moved) {
    justInteractedRef.current = true;
    livePatcher?.flush();
  }
  marqueeStateRef.current = null;
  shapeAdjustmentDragStateRef.current = null;
  setMarqueeSelectionState(null);
  if (adj?.moved) {
    markDirty();
  }
  if (adj || marquee) {
    setPointerCommitNonce((n) => n + 1);
  }
}
function commitMarquee(marquee, editTemplateMode, templateElements, activeSlide, applySelection, clearSelection) {
  const sourceElements = editTemplateMode ? templateElements : activeSlide?.elements ?? [];
  const hitIds = pptx.computeMarqueeHitIds(marquee, sourceElements);
  if (marquee.additive) {
    const merged = pptx.mergeAdditiveSelection(marquee.baseSelectionIds, hitIds);
    if (merged.length > 0) {
      applySelection(merged[0], merged);
    } else {
      clearSelection();
    }
  } else if (hitIds.length > 0) {
    applySelection(hitIds[0], hitIds);
  } else {
    clearSelection();
  }
}

// src/viewer/hooks/usePointerHandlers.ts
function usePointerHandlers(input) {
  const {
    editorScale,
    canvasStageRef,
    canvasSize,
    activeSlide,
    activeSlideIndex,
    shapeAdjustmentDragStateRef,
    marqueeStateRef,
    editTemplateMode,
    templateElements,
    setMarqueeSelectionState,
    setPointerCommitNonce,
    applySelection,
    clearSelection,
    updateElementById,
    markDirty,
    livePatcher,
    gestureRef
  } = input;
  const inputRef = React19.useRef(input);
  inputRef.current = input;
  const gestures = React19.useMemo(() => createCanvasGestures(() => inputRef.current), []);
  React19.useEffect(() => {
    if (gestureRef) {
      gestureRef.current = gestures;
    }
    return () => {
      gestures.dispose();
      if (gestureRef?.current === gestures) {
        gestureRef.current = null;
      }
    };
  }, [gestures, gestureRef]);
  React19.useEffect(() => {
    const tracker = { rafId: 0, pendingMoveEvent: null };
    const handlePointerMove = (e) => {
      tracker.pendingMoveEvent = e;
      if (tracker.rafId === 0) {
        tracker.rafId = requestAnimationFrame(() => {
          tracker.rafId = 0;
          if (tracker.pendingMoveEvent) {
            processPointerMove(tracker.pendingMoveEvent, input);
            tracker.pendingMoveEvent = null;
          }
        });
      }
    };
    const handlePointerUp = () => {
      if (tracker.rafId !== 0) {
        cancelAnimationFrame(tracker.rafId);
        tracker.rafId = 0;
        tracker.pendingMoveEvent = null;
      }
      processPointerUp(input);
    };
    document.addEventListener("pointermove", handlePointerMove);
    document.addEventListener("pointerup", handlePointerUp);
    document.addEventListener("pointercancel", handlePointerUp);
    return () => {
      document.removeEventListener("pointermove", handlePointerMove);
      document.removeEventListener("pointerup", handlePointerUp);
      document.removeEventListener("pointercancel", handlePointerUp);
      if (tracker.rafId !== 0) {
        cancelAnimationFrame(tracker.rafId);
      }
    };
  }, [
    editorScale,
    canvasStageRef,
    shapeAdjustmentDragStateRef,
    marqueeStateRef,
    editTemplateMode,
    templateElements,
    setMarqueeSelectionState,
    setPointerCommitNonce,
    activeSlide,
    activeSlideIndex,
    canvasSize.width,
    canvasSize.height,
    applySelection,
    clearSelection,
    updateElementById,
    markDirty,
    livePatcher,
    gestureRef
  ]);
}
function mouseDownStartsSelectionDrag(event) {
  return !event.shiftKey && !event.metaKey;
}
function useCanvasInteractions(input) {
  const {
    mode,
    canEdit,
    canvasSize,
    selectedElementId,
    selectedElementIds,
    selectedElementIdSet,
    inlineEditingElementId,
    effectiveSelectedIds,
    elementLookup,
    slideElements,
    activeTool,
    editorScale,
    canvasStageRef,
    dragStateRef,
    resizeStateRef,
    shapeAdjustmentDragStateRef,
    marqueeStateRef,
    justInteractedRef,
    gestureRef,
    setInlineEditingElementId,
    setInlineEditingText,
    setContextMenuState,
    setCanvasContextMenuState,
    setMarqueeSelectionState,
    setSnapLines,
    inlineEditingText,
    inlineEditingTextRef,
    inlineEditingSnapshotRef,
    inlineEditingReaderRef,
    ops,
    history,
    presentationHandleAction,
    setEditingEquationOmml,
    setIsEquationDialogOpen,
    setPointerCommitNonce,
    transformCommittedText
  } = input;
  const justSelectedRef = React19.useRef(false);
  const pressTargetRef = React19.useRef(null);
  const slidePoint = (e) => {
    const rect = canvasStageRef.current?.getBoundingClientRect();
    const scale = editorScale || 1;
    return rect ? { x: (e.clientX - rect.left) / scale, y: (e.clientY - rect.top) / scale } : null;
  };
  const resolvePressTarget = (elementId, e) => slideElements ? pptx.resolveGroupPressTarget(slideElements, elementId, slidePoint(e), effectiveSelectedIds) : elementId;
  const handleInlineEditCommit = () => {
    const editId = inlineEditingElementId;
    if (!editId) {
      return;
    }
    const el = elementLookup.get(editId);
    if (el && pptx$1.hasTextProperties(el)) {
      const reader = inlineEditingReaderRef?.current;
      const read = reader?.elementId === editId ? reader.read() : void 0;
      if (read?.kind === "unsupported") {
        return;
      }
      const liveText = read?.snapshot.text ?? inlineEditingTextRef?.current ?? inlineEditingText;
      const committedText = transformCommittedText ? transformCommittedText(liveText, el.text) : liveText;
      const textPatch = pptx.buildInlineTextCommitPatch(
        el,
        committedText,
        read?.snapshot ?? inlineEditingSnapshotRef?.current
      );
      if (!textPatch) {
        setInlineEditingElementId(null);
        setInlineEditingText("");
        return;
      }
      const editorEl = document.querySelector("[data-inline-editor]");
      const newHeight = pptx.resolveInlineEditAutoFitHeight(el.textStyle, el.height, editorEl);
      const shrink = pptx.resolveInlineEditNormAutofitShrink(el.textStyle, el.height, editorEl);
      ops.updateElementById(editId, {
        ...textPatch,
        ...newHeight !== void 0 ? { height: newHeight } : {},
        ...shrink !== "unchanged" ? {
          textStyle: {
            ...el.textStyle,
            autoFitFontScale: shrink.fontScale,
            autoFitLineSpacingReduction: shrink.lnSpcReduction
          }
        } : {}
      });
      history.markDirty();
    }
    setInlineEditingElementId(null);
    setInlineEditingText("");
  };
  const latestCommit = React19.useRef(handleInlineEditCommit);
  latestCommit.current = handleInlineEditCommit;
  const wasEditable = React19.useRef(canEdit);
  React19.useLayoutEffect(() => {
    if (wasEditable.current && !canEdit) {
      latestCommit.current();
    }
    wasEditable.current = canEdit;
  }, [canEdit]);
  const openEquationEditorForElement = (el) => {
    if (!pptx$1.hasTextProperties(el)) {
      return false;
    }
    const eqSeg = el.textSegments?.find((seg) => seg.equationXml);
    if (!eqSeg?.equationXml) {
      return false;
    }
    setEditingEquationOmml(eqSeg.equationXml);
    setIsEquationDialogOpen(true);
    return true;
  };
  const handleElementClick = (pressedId, e) => {
    e.stopPropagation();
    const press = pressTargetRef.current;
    pressTargetRef.current = null;
    const elementId = mode !== "present" && press?.elementId === pressedId ? press.target : pressedId;
    if (mode === "present") {
      const el = elementLookup.get(elementId);
      if (el?.actionClick) {
        presentationHandleAction(el.actionClick);
      }
      return;
    }
    if (e.shiftKey || e.metaKey) {
      const ids = selectedElementIds.length ? selectedElementIds : selectedElementId ? [selectedElementId] : [];
      const newIds = ids.includes(elementId) ? ids.filter((id) => id !== elementId) : [...ids, elementId];
      ops.applySelection(newIds[0] ?? null, newIds);
    } else if (selectedElementIdSet.has(elementId) && !inlineEditingElementId) {
      if (justSelectedRef.current || justInteractedRef.current) {
        justSelectedRef.current = false;
        justInteractedRef.current = false;
      } else {
        const el = elementLookup.get(elementId);
        if (el && pptx$1.hasTextProperties(el) && pptx.canInteractWithElement(el, "textEdit")) {
          if (!openEquationEditorForElement(el)) {
            pptx.setPendingCaretPoint(e);
            setInlineEditingElementId(elementId);
            setInlineEditingText(el.text ?? "");
          }
        }
      }
    } else {
      ops.applySelection(elementId);
    }
  };
  const handleElementDoubleClick = (pressedId, e) => {
    const elementId = mode === "present" || !slideElements ? pressedId : pptx.resolveGroupDoubleClickTarget(slideElements, pressedId, slidePoint(e));
    if (elementId !== pressedId) {
      ops.applySelection(elementId);
    }
    const el = elementLookup.get(elementId);
    if (!el) {
      return;
    }
    if (openEquationEditorForElement(el)) {
      return;
    }
    if (pptx$1.hasTextProperties(el) && pptx.canInteractWithElement(el, "textEdit")) {
      setInlineEditingElementId(elementId);
      setInlineEditingText(el.text ?? "");
    }
  };
  const handleElementMouseDown = (pressedId, e) => {
    if (e.button !== 0) {
      return;
    }
    const elementId = mouseDownStartsSelectionDrag(e) ? resolvePressTarget(pressedId, e) : pressedId;
    pressTargetRef.current = { elementId: pressedId, target: elementId };
    if (inlineEditingElementId && inlineEditingElementId !== elementId) {
      handleInlineEditCommit();
    }
    if (!mouseDownStartsSelectionDrag(e)) {
      return;
    }
    const wasSelected = selectedElementIdSet.has(elementId);
    if (!wasSelected) {
      ops.applySelection(elementId);
      justSelectedRef.current = true;
    } else {
      justSelectedRef.current = false;
    }
    const ids = !wasSelected ? [elementId] : effectiveSelectedIds.length ? effectiveSelectedIds : [elementId];
    const movableIds = pptx.filterInteractableIds(ids, (id) => elementLookup.get(id), "move");
    if (movableIds.length === 0) {
      return;
    }
    const startPositions = {};
    const domEls = /* @__PURE__ */ new Map();
    for (const id of movableIds) {
      const el = elementLookup.get(id);
      if (el) {
        startPositions[id] = { x: el.x, y: el.y };
      }
      const domEl = document.querySelector(pptx.elementIdSelector(id));
      if (domEl) {
        domEls.set(id, domEl);
      }
    }
    dragStateRef.current = {
      elementId,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startPositionsById: startPositions,
      domEls,
      moved: false,
      lastDx: 0,
      lastDy: 0
    };
    setSnapLines([]);
    gestureRef?.current?.begin("move", movableIds[0], e);
  };
  const handleElementContextMenu = (elementId, e) => {
    if (mode === "present") {
      return;
    }
    e.preventDefault();
    e.stopPropagation();
    if (!selectedElementIdSet.has(elementId)) {
      ops.applySelection(elementId);
    }
    setContextMenuState({ x: e.clientX, y: e.clientY, elementId });
  };
  const handleCanvasContextMenu = (e) => {
    if (mode === "present") {
      return;
    }
    e.preventDefault();
    e.stopPropagation();
    setContextMenuState(null);
    setCanvasContextMenuState({ x: e.clientX, y: e.clientY });
  };
  const handleCanvasMouseDown = (e) => {
    if (mode !== "edit" || !canEdit || e.button !== 0 || activeTool !== "select") {
      return;
    }
    if (inlineEditingElementId) {
      handleInlineEditCommit();
    }
    const stage = canvasStageRef.current;
    if (!stage) {
      return;
    }
    const rect = stage.getBoundingClientRect();
    const scale = editorScale || 1;
    const startX = Math.max(0, Math.min(canvasSize.width, (e.clientX - rect.left) / scale));
    const startY = Math.max(0, Math.min(canvasSize.height, (e.clientY - rect.top) / scale));
    const additive = e.shiftKey || e.metaKey;
    const nextMarquee = {
      startX,
      startY,
      currentX: startX,
      currentY: startY,
      additive,
      baseSelectionIds: additive ? effectiveSelectedIds : []
    };
    marqueeStateRef.current = nextMarquee;
    setMarqueeSelectionState(nextMarquee);
    setContextMenuState(null);
    setCanvasContextMenuState(null);
  };
  const handleResizePointerDown = (elementId, e, handle) => {
    e.stopPropagation();
    const el = elementLookup.get(elementId);
    if (!el || !pptx.canInteractWithElement(el, "resize")) {
      return;
    }
    resizeStateRef.current = {
      elementId,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startX: el.x,
      startY: el.y,
      startWidth: el.width,
      startHeight: el.height,
      handle,
      moved: false,
      domEl: document.querySelector(pptx.elementIdSelector(elementId)),
      lastX: el.x,
      lastY: el.y,
      lastWidth: el.width,
      lastHeight: el.height
    };
    gestureRef?.current?.begin("resize", elementId, e);
  };
  const handleRotate = (elementId, rotationDeg) => {
    const el = elementLookup.get(elementId);
    if (!el || !pptx.canInteractWithElement(el, "rotate")) {
      return;
    }
    ops.updateElementById(elementId, { rotation: rotationDeg });
    history.markDirty();
    setPointerCommitNonce?.((n) => n + 1);
    justInteractedRef.current = true;
  };
  const handleUpdateSmartArtElement = (elementId, updates) => {
    if (!elementLookup.has(elementId)) {
      return;
    }
    ops.updateElementById(elementId, updates);
    setPointerCommitNonce?.((n) => n + 1);
  };
  const handleFormatText = (updates) => {
    ops.updateSelectedTextStyle(updates);
  };
  const handleAdjustmentPointerDown = (elementId, e, descriptor) => {
    e.stopPropagation();
    const el = elementLookup.get(elementId);
    if (!el || !pptx.canInteractWithElement(el, "adjustHandle")) {
      return;
    }
    shapeAdjustmentDragStateRef.current = pptx.beginShapeAdjustment(
      el,
      descriptor,
      e.clientX,
      e.clientY
    );
  };
  return {
    handleElementClick,
    handleElementDoubleClick,
    handleElementMouseDown,
    handleElementContextMenu,
    handleCanvasContextMenu,
    handleCanvasMouseDown,
    handleResizePointerDown,
    handleAdjustmentPointerDown,
    handleRotate,
    handleUpdateSmartArtElement,
    handleFormatText,
    handleInlineEditCommit
  };
}
function createFileHandlers(deps) {
  const { activeSlide, canvasSize, addElement } = deps;
  const handleImageFileChange = (e) => {
    const file = e.target.files?.[0];
    if (!file || !activeSlide) {
      return;
    }
    e.target.value = "";
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = reader.result;
      if (!dataUrl) {
        return;
      }
      const img = new Image();
      img.onload = () => {
        const MAX_W = 500, MAX_H = 400;
        let w = img.naturalWidth || 400, h = img.naturalHeight || 300;
        if (w > MAX_W || h > MAX_H) {
          const scale = Math.min(MAX_W / w, MAX_H / h);
          w = Math.round(w * scale);
          h = Math.round(h * scale);
        }
        addElement({
          id: pptx.generateElementId(),
          type: "image",
          x: Math.round((canvasSize.width - w) / 2),
          y: Math.round((canvasSize.height - h) / 2),
          width: w,
          height: h,
          imageData: dataUrl
        });
      };
      img.onerror = () => {
        addElement({
          id: pptx.generateElementId(),
          type: "image",
          x: 100,
          y: 100,
          width: 400,
          height: 300,
          imageData: dataUrl
        });
      };
      img.src = dataUrl;
    };
    reader.readAsDataURL(file);
  };
  const insertMediaFile = (file, shouldInsert) => {
    if (!activeSlide) {
      return Promise.resolve(pptx.buildingBlockFailure("no-slide"));
    }
    const mediaType = pptx.classifyMediaType(file.type);
    if (!mediaType) {
      return Promise.resolve(pptx.buildingBlockFailure("unsupported-type"));
    }
    const elFilePath = file.path;
    return new Promise((resolve) => {
      const insertMediaElement = (mediaSourceUrl, width, height) => {
        if (shouldInsert && !shouldInsert()) {
          resolve(pptx.buildingBlockFailure("stale-target"));
          return;
        }
        addElement({
          id: pptx.generateElementId(),
          type: "media",
          mediaType,
          mediaMimeType: file.type || void 0,
          mediaData: mediaSourceUrl,
          x: Math.round((canvasSize.width - width) / 2),
          y: Math.round((canvasSize.height - height) / 2),
          width,
          height
        });
        resolve(pptx.BUILDING_BLOCK_OK);
      };
      const probeVideoSize = (probeSrc, mediaSourceUrl, release) => {
        const probeVideo = document.createElement("video");
        probeVideo.preload = "metadata";
        probeVideo.onloadedmetadata = () => {
          release();
          const mW = 640, mH = 360;
          let w = probeVideo.videoWidth || mW, h = probeVideo.videoHeight || mH;
          if (w > mW || h > mH) {
            const sc = Math.min(mW / w, mH / h);
            w = Math.round(w * sc);
            h = Math.round(h * sc);
          }
          insertMediaElement(mediaSourceUrl, w, h);
        };
        probeVideo.onerror = () => {
          release();
          insertMediaElement(mediaSourceUrl, 640, 360);
        };
        probeVideo.src = probeSrc;
      };
      if (elFilePath) {
        let normalized = elFilePath.replace(/\\/gu, "/");
        if (!normalized.startsWith("/")) {
          normalized = `/${normalized}`;
        }
        const mediaUrl = `pptx-resource://media${encodeURI(normalized)}`;
        if (mediaType === "audio") {
          insertMediaElement(mediaUrl, 420, 64);
          return;
        }
        const probeUrl = URL.createObjectURL(file);
        probeVideoSize(probeUrl, mediaUrl, () => URL.revokeObjectURL(probeUrl));
        return;
      }
      const reader = new FileReader();
      reader.onerror = () => resolve(pptx.buildingBlockFailure("decode-failed"));
      reader.onload = () => {
        const dataUrl = reader.result;
        if (!dataUrl) {
          resolve(pptx.buildingBlockFailure("decode-failed"));
          return;
        }
        if (mediaType === "audio") {
          insertMediaElement(dataUrl, 420, 64);
          return;
        }
        probeVideoSize(dataUrl, dataUrl, () => {
        });
      };
      reader.readAsDataURL(file);
    });
  };
  const handleMediaFileChange = (e) => {
    const file = e.target.files?.[0];
    if (!file || !activeSlide) {
      return;
    }
    e.target.value = "";
    void insertMediaFile(file);
  };
  return { handleImageFileChange, handleMediaFileChange, insertMediaFile };
}

// src/viewer/hooks/insert-structured-elements.ts
function createStructuredElementHandlers(deps) {
  const { activeSlide, activeSlideIndex, selectedElements, ops, history, addElement } = deps;
  const handleInsertSmartArt = (layout, defaultItems) => {
    if (!activeSlide) {
      return;
    }
    addElement({
      id: pptx.generateElementId(),
      type: "smartArt",
      x: 100,
      y: 120,
      width: 600,
      height: 340,
      smartArtData: pptx.buildSmartArtPresetData(
        layout,
        defaultItems,
        (i) => `node-${Date.now()}-${i}-${Math.random().toString(36).slice(2, 8)}`
      )
    });
  };
  const handleInsertEquation = (omml) => {
    if (!activeSlide) {
      return;
    }
    addElement({
      id: pptx.generateElementId(),
      type: "shape",
      x: 120,
      y: 200,
      width: 400,
      height: 80,
      text: "[Equation]",
      textStyle: { fontSize: 18, fontFamily: "Cambria Math" },
      textSegments: [
        {
          text: "[Equation]",
          style: { fontSize: 18, fontFamily: "Cambria Math" },
          equationXml: omml
        }
      ]
    });
  };
  const handleUpdateEquation = (omml) => {
    const sel = selectedElements[0];
    if (!sel) {
      return;
    }
    const updatedSegments = [
      {
        text: "[Equation]",
        style: { fontSize: 18, fontFamily: "Cambria Math" },
        equationXml: omml
      }
    ];
    ops.updateElementById(sel.id, { textSegments: updatedSegments });
    history.markDirty();
  };
  const applyHyperlink = (data) => {
    const sel = selectedElements[0];
    if (!sel) {
      return pptx.buildingBlockFailure("no-selection");
    }
    const resolved = pptx.resolveHyperlinkEditResult(data);
    if (resolved.url && !chunkK5KZYY7I_js.isUrlSafe(resolved.url)) {
      return pptx.buildingBlockFailure("unsafe-url");
    }
    const actionClick = {
      url: resolved.url || void 0,
      action: resolved.action,
      tooltip: resolved.tooltip
    };
    ops.updateElementById(sel.id, { actionClick });
    history.markDirty();
    return pptx.BUILDING_BLOCK_OK;
  };
  const handleHyperlinkConfirm = (data) => {
    applyHyperlink(data);
  };
  const removeHyperlink = () => {
    const sel = selectedElements[0];
    if (!sel) {
      return pptx.buildingBlockFailure("no-selection");
    }
    if (!sel.actionClick) {
      return pptx.buildingBlockFailure("no-hyperlink");
    }
    ops.updateElementById(sel.id, { actionClick: void 0 });
    history.markDirty();
    return pptx.BUILDING_BLOCK_OK;
  };
  const handleInsertField = (fieldType, value) => {
    if (!activeSlide) {
      return;
    }
    const fieldTexts = {
      slidenum: String(activeSlideIndex + 1),
      datetime: (/* @__PURE__ */ new Date()).toLocaleDateString(),
      header: "Header",
      footer: "Footer"
    };
    const displayText = value || fieldTexts[fieldType] || fieldType;
    const fieldGuid = `{${crypto.randomUUID().toUpperCase()}}`;
    addElement({
      id: pptx.generateElementId(),
      type: "shape",
      x: 120,
      y: 200,
      width: 200,
      height: 40,
      text: displayText,
      textStyle: { fontSize: 14 },
      textSegments: [
        {
          text: displayText,
          style: { fontSize: 14 },
          fieldType,
          fieldGuid
        }
      ]
    });
  };
  const handleAddActionButton = (shapeType) => {
    if (!activeSlide) {
      return;
    }
    const preset = chunkK5KZYY7I_js.ACTION_BUTTON_PRESETS.find((p) => p.shapeType === shapeType);
    if (!preset) {
      return;
    }
    const defaultPptxAction = pptx$1.elementActionToPptxAction({
      trigger: "click",
      type: preset.defaultAction
    });
    if (defaultPptxAction) {
      defaultPptxAction.tooltip = preset.label;
      defaultPptxAction.highlightClick = true;
    }
    addElement({
      id: pptx.generateElementId(),
      type: "shape",
      x: 150,
      y: 150,
      width: 120,
      height: 50,
      shapeType: preset.shapeType,
      text: preset.label,
      textStyle: {
        fontSize: 11,
        fontColor: "#FFFFFF",
        align: "center",
        verticalAlign: "middle"
      },
      textSegments: [
        {
          text: preset.label,
          style: {
            fontSize: 11,
            fontColor: "#FFFFFF",
            bold: true
          }
        }
      ],
      shapeStyle: {
        fillColor: "#4472C4",
        strokeColor: "#2F5597",
        strokeWidth: 1
      },
      actionClick: defaultPptxAction
    });
  };
  return {
    handleInsertSmartArt,
    handleInsertEquation,
    handleUpdateEquation,
    handleHyperlinkConfirm,
    applyHyperlink,
    removeHyperlink,
    handleInsertField,
    handleAddActionButton
  };
}

// src/viewer/hooks/useInsertElements.ts
function useInsertElements(input) {
  const {
    activeSlide,
    activeSlideIndex,
    canvasSize,
    newShapeType,
    selectedElements,
    ops,
    history,
    enterInlineEdit
  } = input;
  const addElement = (element) => {
    ops.updateSlides(
      (prev) => prev.map(
        (s, i) => i === activeSlideIndex ? { ...s, elements: [...s.elements, element] } : s
      )
    );
    ops.applySelection(element.id, [element.id]);
    history.markDirty();
    return element.id;
  };
  const handleAddTextBox = (bounds) => {
    if (!activeSlide) {
      return;
    }
    pptx.insertTextBoxForEditing(
      {
        id: pptx.generateElementId(),
        type: "text",
        x: 100,
        y: 100,
        width: 300,
        height: 60,
        text: "",
        textStyle: { fontSize: chunkK5KZYY7I_js.DEFAULT_TEXT_FONT_SIZE }
      },
      addElement,
      enterInlineEdit,
      bounds
    );
  };
  const handleAddShape = (shapeType = newShapeType) => {
    if (!activeSlide) {
      return;
    }
    addElement({
      id: pptx.generateElementId(),
      type: "shape",
      x: 150,
      y: 150,
      width: 200,
      height: 150,
      shapeType,
      shapeStyle: {
        fillColor: "#3b82f6",
        strokeColor: "#1f2937",
        strokeWidth: 2
      }
    });
  };
  const handleAddTable = (rows = chunkK5KZYY7I_js.DEFAULT_TABLE_ROWS, columns = chunkK5KZYY7I_js.DEFAULT_TABLE_COLUMNS) => {
    if (!activeSlide) {
      return;
    }
    addElement({
      ...pptx.newTableElement(rows, columns, 100, 200),
      id: pptx.generateElementId()
    });
  };
  const handleAddChart = (chartKind, options) => {
    if (!activeSlide) {
      return;
    }
    addElement(pptx.createDefaultChartElement(chartKind, void 0, options));
  };
  const structured = createStructuredElementHandlers({
    activeSlide,
    activeSlideIndex,
    selectedElements,
    ops,
    history,
    addElement
  });
  const fileHandlers = createFileHandlers({
    activeSlide,
    canvasSize,
    addElement
  });
  const handleAddInkElement = (ink) => {
    if (!activeSlide) {
      return;
    }
    ops.updateSlides(
      (prev) => prev.map((s, i) => i === activeSlideIndex ? { ...s, elements: [...s.elements, ink] } : s)
    );
    history.markDirty();
  };
  const handleAddFreeformShape = (shape) => {
    if (!activeSlide) {
      return;
    }
    addElement(shape);
  };
  const handleEraseInkElement = (elementId) => {
    if (!activeSlide) {
      return;
    }
    ops.updateSlides(
      (prev) => prev.map(
        (s, i) => i === activeSlideIndex ? { ...s, elements: s.elements.filter((el) => el.id !== elementId) } : s
      )
    );
    history.markDirty();
  };
  return {
    addElement,
    handleAddTextBox,
    handleAddShape,
    handleAddTable,
    handleAddChart,
    ...structured,
    handleAddInkElement,
    handleAddFreeformShape,
    handleEraseInkElement,
    ...fileHandlers
  };
}
async function renderToCanvas(element, options = {}) {
  const userOnClone = options.onclone;
  const { default: html2canvasPro } = await import('html2canvas-pro');
  return html2canvasPro(element, {
    ...options,
    // Clone only the captured element's branch: html2canvas would copy the whole page.
    ignoreElements: pptx.html2canvasCaptureScope(element, options.ignoreElements),
    onclone: async (doc, clonedEl) => {
      await pptx.prepareHtml2CanvasClone(element, doc, clonedEl);
      if (typeof userOnClone === "function") {
        userOnClone(doc, clonedEl);
      }
    }
  });
}
function ignoreExportOverlayElements(el) {
  const htmlEl = el;
  if (htmlEl.dataset?.exportIgnore === "true") {
    return true;
  }
  return Boolean(
    htmlEl.classList?.contains("pointer-events-none") && (htmlEl.classList.contains("z-50") || htmlEl.classList.contains("z-[60]"))
  );
}
function buildRasterOptions(element, root, scale, backgroundColor, mode) {
  return {
    scale,
    backgroundColor,
    mode,
    untransformedRoot: root.untransformedRoot,
    html2canvasFallback: (sourceRect, outputSize) => renderToCanvas(element, {
      scale: outputSize.width / (sourceRect.width || 1),
      x: sourceRect.x,
      y: sourceRect.y,
      width: sourceRect.width,
      height: sourceRect.height,
      useCORS: true,
      allowTaint: true,
      backgroundColor: backgroundColor ?? null,
      logging: false,
      ignoreElements: ignoreExportOverlayElements,
      ...root.untransformedRoot && {
        onclone: (_doc, clone) => pptx.untransformExportClone(clone)
      }
    })
  };
}
async function renderElementToRaster(element, scale = 2, backgroundColor, mode = "auto") {
  const root = pptx.measureExportRoot(element);
  return pptx.rasterizeElement(
    element,
    root.width,
    root.height,
    element.ownerDocument,
    buildRasterOptions(element, root, scale, backgroundColor, mode)
  );
}
async function renderElementToRasterDataUrl(element, scale = 2) {
  return pptx.rasterResultToPngDataUrl(await renderElementToRaster(element, scale));
}
async function renderElementToTiles(element, scale = 2, backgroundColor, mode = "auto") {
  const root = pptx.measureExportRoot(element);
  return pptx.rasterizeElementTiles(
    element,
    root.width,
    root.height,
    element.ownerDocument,
    buildRasterOptions(element, root, scale, backgroundColor, mode)
  );
}
async function renderElementToTiledCanvas(element, scale = 2, backgroundColor, mode = "auto") {
  const root = pptx.measureExportRoot(element);
  return pptx.rasterizeElementTiledToCanvas(
    element,
    root.width,
    root.height,
    element.ownerDocument,
    buildRasterOptions(element, root, scale, backgroundColor, mode)
  );
}
function waitForRender(ms = 100) {
  return new Promise((resolve) => {
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        setTimeout(resolve, ms);
      });
    });
  });
}

// src/viewer/hooks/useClipboardHandlers.ts
function useClipboardHandlers(input) {
  const {
    activeSlide,
    selectedElement,
    effectiveSelectedIds,
    editTemplateMode,
    clipboardPayload,
    setClipboardPayload,
    ops,
    history
  } = input;
  const handleCopy = () => {
    if (!selectedElement) {
      return;
    }
    setClipboardPayload(pptx.buildElementClipboardPayload(selectedElement, editTemplateMode));
    const ids = new Set(effectiveSelectedIds);
    const selected = activeSlide?.elements.filter((element) => ids.has(element.id)) ?? [];
    void pptx.copyElementsToSystemClipboard({
      elements: selected.length ? selected : [selectedElement],
      rasterize: (node) => renderElementToRasterDataUrl(node, 2).catch(() => null)
    });
  };
  const handleDelete = () => {
    const idsToDelete = effectiveSelectedIds;
    if (!idsToDelete.length || !activeSlide) {
      return;
    }
    const idSet = new Set(idsToDelete);
    ops.updateActiveElements((els) => els.filter((el) => !idSet.has(el.id)));
    ops.clearSelection();
    history.markDirty();
  };
  const handleCut = () => {
    handleCopy();
    handleDelete();
  };
  const insertClone = (source) => {
    const clone = pptx.cloneElementForPaste(source, { intoTemplate: editTemplateMode });
    ops.updateActiveElements((els) => [...els, clone]);
    ops.applySelection(clone.id);
    history.markDirty();
    return clone;
  };
  const handlePaste = () => {
    if (!clipboardPayload || !activeSlide) {
      return;
    }
    input.onPasted?.(insertClone(clipboardPayload.element));
  };
  const handleDuplicate = () => {
    if (!selectedElement || !activeSlide) {
      return;
    }
    insertClone(selectedElement);
  };
  return {
    handleCopy,
    handleCut,
    handlePaste,
    handleDuplicate,
    handleDelete
  };
}
function useMergeShapesHandler(input) {
  const { activeSlide, activeSlideIndex, selectedElements, ops, history } = input;
  const canMergeShapes = pptx.canMergeShapes(selectedElements);
  const handleMergeShapes = (operation) => {
    if (!activeSlide) {
      return;
    }
    const plan = pptx.planMergeShapes(operation, selectedElements);
    if (!plan) {
      return;
    }
    const onSlide = new Set(activeSlide.elements.map((el) => el.id));
    if (!plan.removedIds.every((id) => onSlide.has(id))) {
      return;
    }
    ops.updateSlides(
      (prev) => prev.map(
        (slide, i) => i === activeSlideIndex ? { ...slide, elements: pptx.applyMergeShapesPlan(slide.elements, plan) } : slide
      )
    );
    const createdIds = plan.created.map((el) => el.id);
    ops.applySelection(createdIds[0] ?? null, createdIds.length > 1 ? createdIds : []);
    history.markDirty();
  };
  return { handleMergeShapes, canMergeShapes };
}
var ALIGN_EDGE_BY_KEY = {
  left: "left",
  center: "centerH",
  right: "right",
  top: "top",
  middle: "middle",
  bottom: "bottom"
};
function useGroupAlignLayerHandlers(input) {
  const {
    activeSlide,
    activeSlideIndex,
    selectedElement,
    effectiveSelectedIds,
    selectedElements,
    elementLookup,
    canvasSize,
    editTemplateMode = false,
    setSelectedElementIds,
    ops,
    history
  } = input;
  const updateElementsOwning = (elementId, updater) => {
    if (editTemplateMode && !chunkK5KZYY7I_js.isTemplateElementId(elementId)) {
      ops.updateSlides(
        (prev) => prev.map(
          (slide, index) => index === activeSlideIndex ? { ...slide, elements: updater(slide.elements) } : slide
        )
      );
      return;
    }
    ops.updateActiveElements(updater);
  };
  const handleGroupElements = () => {
    const ids = effectiveSelectedIds;
    if (ids.length < 2 || !activeSlide) {
      return;
    }
    if (!selectedElements.every((el) => pptx.canInteractWithElement(el, "group"))) {
      return;
    }
    const { elements, groupId } = pptx.groupElements(ops.activeElements, ids, pptx.generateElementId());
    if (groupId === null) {
      return;
    }
    ops.updateActiveElements(() => elements);
    ops.applySelection(groupId);
    history.markDirty();
  };
  const handleUngroupElement = () => {
    if (!selectedElement || selectedElement.type !== "group" || !activeSlide) {
      return;
    }
    if (!pptx.canInteractWithElement(selectedElement, "group")) {
      return;
    }
    const group = selectedElement;
    const intoTemplate = chunkK5KZYY7I_js.isTemplateElementId(group.id);
    const childIds = group.children.map(
      (child) => intoTemplate ? chunkK5KZYY7I_js.makeCloneId(true, child.id || group.id) : child.id || pptx.generateElementId()
    );
    const { elements, childIds: usedIds } = pptx.ungroupElements(
      ops.activeElements,
      group.id,
      childIds,
      { intoTemplate }
    );
    if (usedIds.length === 0) {
      return;
    }
    ops.updateActiveElements(() => elements);
    setSelectedElementIds(usedIds);
    history.markDirty();
  };
  const handleFlip = (direction) => {
    if (!selectedElement) {
      return;
    }
    const update = direction === "horizontal" ? { flipHorizontal: !selectedElement.flipHorizontal } : { flipVertical: !selectedElement.flipVertical };
    ops.updateSelectedElement(update);
    history.markDirty();
  };
  const handleAlignElements = (align) => {
    const edge = ALIGN_EDGE_BY_KEY[align];
    if (!edge || selectedElements.length === 0) {
      return;
    }
    const positions = pptx.alignElements(selectedElements, edge, { slideSize: canvasSize });
    for (const [id, pos] of positions) {
      const el = elementLookup.get(id);
      if (!el) {
        continue;
      }
      ops.updateElementById(id, { x: pos.x ?? el.x, y: pos.y ?? el.y });
    }
    history.markDirty();
  };
  const handleDistributeElements = (axis) => {
    if (selectedElements.length < 3) {
      return;
    }
    const distAxis = axis === "horizontal" || axis === "vertical" ? axis : null;
    if (!distAxis) {
      return;
    }
    const positions = pptx.distributeElements(selectedElements, distAxis);
    for (const [id, pos] of positions) {
      const el = elementLookup.get(id);
      if (!el) {
        continue;
      }
      ops.updateElementById(id, { x: pos.x ?? el.x, y: pos.y ?? el.y });
    }
    history.markDirty();
  };
  const canDistribute = selectedElements.length >= 3;
  const selectionGroupable = selectedElements.every((el) => pptx.canInteractWithElement(el, "group"));
  const handleMoveLayer = (direction) => {
    if (!selectedElement || !activeSlide) {
      return;
    }
    const id = selectedElement.id;
    updateElementsOwning(
      id,
      (els) => direction === "forward" ? pptx.bringForward(els, id) : direction === "backward" ? pptx.sendBackward(els, id) : els
    );
    history.markDirty();
  };
  const handleMoveLayerToEdge = (direction) => {
    if (!selectedElement || !activeSlide) {
      return;
    }
    const id = selectedElement.id;
    updateElementsOwning(
      id,
      (els) => direction === "front" ? pptx.bringToFront(els, id) : pptx.sendToBack(els, id)
    );
    history.markDirty();
  };
  const { handleMergeShapes, canMergeShapes } = useMergeShapesHandler({
    activeSlide,
    activeSlideIndex,
    selectedElements,
    ops,
    history
  });
  return {
    handleGroupElements,
    handleUngroupElement,
    handleFlip,
    handleAlignElements,
    handleDistributeElements,
    canDistribute,
    selectionGroupable,
    handleMoveLayer,
    handleMoveLayerToEdge,
    handleMergeShapes,
    canMergeShapes
  };
}
function focusInspectorSection(formatPane, anchor) {
  formatPane.requestFormatPane(anchor ? pptx.formatSectionForAnchor(anchor) : null, { focus: true });
}
function useElementManipulation(input) {
  const {
    selectedElement,
    setIsInspectorPaneOpen,
    setSidebarPanelMode,
    formatPane,
    onOpenHyperlinkDialog,
    onEditText,
    onEditPoints,
    onSaveElementAsPicture
  } = input;
  const { handleCopy, handleCut, handlePaste, handleDuplicate, handleDelete } = useClipboardHandlers(input);
  const {
    handleGroupElements,
    handleUngroupElement,
    handleFlip,
    handleAlignElements,
    handleDistributeElements,
    canDistribute,
    selectionGroupable,
    handleMoveLayer,
    handleMoveLayerToEdge,
    handleMergeShapes,
    canMergeShapes
  } = useGroupAlignLayerHandlers(input);
  const handleContextMenuAction = (action) => {
    switch (action) {
      case "copy":
        handleCopy();
        break;
      case "cut":
        handleCut();
        break;
      case "paste":
        handlePaste();
        break;
      case "duplicate":
        handleDuplicate();
        break;
      case "delete":
        handleDelete();
        break;
      case "bring-forward":
      case "bringForward":
        handleMoveLayer("forward");
        break;
      case "send-backward":
      case "sendBackward":
        handleMoveLayer("backward");
        break;
      case "bring-front":
      case "bringToFront":
        handleMoveLayerToEdge("front");
        break;
      case "send-back":
      case "sendToBack":
        handleMoveLayerToEdge("back");
        break;
      case "comment":
      case "addComment":
        setIsInspectorPaneOpen(true);
        setSidebarPanelMode("comments");
        break;
      case "group":
        handleGroupElements();
        break;
      case "ungroup":
        handleUngroupElement();
        break;
      case "editHyperlink":
        onOpenHyperlinkDialog();
        break;
      case "edit-text":
        if (selectedElement) {
          onEditText?.(selectedElement.id);
        }
        break;
      case "edit-points":
      case "editPoints":
        if (selectedElement) {
          onEditPoints?.(selectedElement.id);
        }
        break;
      case "save-as-picture":
        if (selectedElement) {
          onSaveElementAsPicture?.(selectedElement.id);
        }
        break;
      case "edit-alt-text":
        focusInspectorSection(formatPane, pptx.contextMenuInspectorAnchor("edit-alt-text"));
        break;
      case "size-and-position":
        focusInspectorSection(formatPane, pptx.contextMenuInspectorAnchor("size-and-position"));
        break;
      case "format-shape":
        focusInspectorSection(formatPane, pptx.contextMenuInspectorAnchor("format-shape"));
        break;
    }
  };
  return {
    handleCopy,
    handleCut,
    handlePaste,
    handleDuplicate,
    handleGroupElements,
    handleUngroupElement,
    handleDelete,
    handleFlip,
    handleAlignElements,
    handleDistributeElements,
    canDistribute,
    selectionGroupable,
    handleMoveLayer,
    handleMoveLayerToEdge,
    handleMergeShapes,
    canMergeShapes,
    handleContextMenuAction
  };
}
function insertSlideFromLayoutUpdater(slides, activeIndex, draft) {
  const next = [...slides];
  const insertAt = Math.max(0, Math.min(activeIndex + 1, next.length));
  next.splice(insertAt, 0, draft);
  return next;
}
function useSlideManagement(input) {
  const {
    slides,
    activeSlideIndex,
    setActiveSlideIndex,
    ops,
    history,
    handlerRef,
    canvasSize,
    theme,
    setTemplateElementsBySlideId
  } = input;
  const [pendingLayoutArtwork, setPendingLayoutArtwork] = React19.useState([]);
  React19.useEffect(() => {
    if (!pendingLayoutArtwork.length) {
      return;
    }
    const accepted = pendingLayoutArtwork.filter(
      ({ draft }) => pptx.locateInsertedSlide(slides, draft).completion !== "none"
    );
    if (accepted.length && setTemplateElementsBySlideId) {
      setTemplateElementsBySlideId((current) => ({
        ...current,
        ...Object.fromEntries(accepted.map(({ draft, elements }) => [draft.id, elements]))
      }));
    }
    setPendingLayoutArtwork(
      (pending) => pending.filter((entry) => !pendingLayoutArtwork.includes(entry))
    );
  }, [pendingLayoutArtwork, setTemplateElementsBySlideId, slides]);
  const handleAddSlideAfter = (afterIndex) => {
    const insertAt = Math.max(0, Math.min(afterIndex + 1, slides.length));
    const newSlide = pptx.createBlankSlide(slides.length + 1);
    ops.updateSlides((prev) => {
      const next = [...prev];
      next.splice(insertAt, 0, newSlide);
      return next;
    });
    setActiveSlideIndex(insertAt);
    history.markDirty();
  };
  const handleAddSlide = () => handleAddSlideAfter(activeSlideIndex);
  const handleMoveSlide = (fromIndex, toIndex) => {
    if (fromIndex === toIndex) {
      return;
    }
    ops.updateSlides((prev) => {
      const next = [...prev];
      const [moved] = next.splice(fromIndex, 1);
      next.splice(toIndex, 0, moved);
      return pptx.remapZoomTargets(prev, next);
    });
    setActiveSlideIndex(toIndex);
    history.markDirty();
  };
  const handleSlideContextMenu = (_e, _index) => {
  };
  const handleDeleteSlides = (indexes) => {
    if (indexes.length === 0 || slides.length <= 1) {
      return;
    }
    const sorted = [...indexes].sort((a, b) => b - a);
    ops.updateSlides((prev) => {
      const next = [...prev];
      for (const i of sorted) {
        if (next.length > 1) {
          next.splice(i, 1);
        }
      }
      return next;
    });
    const minIdx = Math.min(...indexes);
    setActiveSlideIndex(
      Math.min(
        minIdx,
        slides.length - indexes.length - 1,
        Math.max(slides.length - indexes.length - 1, 0)
      )
    );
    history.markDirty();
  };
  const handlePasteSlides = (request) => {
    if (!request.copies.length) {
      return;
    }
    ops.updateSlides((previous) => pptx.insertSlidePaste(previous, request));
    setTemplateElementsBySlideId?.((previous) => pptx.applySlidePasteTemplates(previous, request));
    setActiveSlideIndex(request.insertAt);
    history.markDirty();
  };
  const handleDuplicateSlides = (indexes) => {
    if (indexes.length === 0) {
      return;
    }
    const sorted = [...indexes].sort((a, b) => a - b);
    ops.updateSlides((prev) => {
      const next = [...prev];
      let offset = 0;
      for (const i of sorted) {
        const src = next[i + offset];
        if (!src) {
          continue;
        }
        const clone = { ...pptx$1.duplicateSlide(src, next.length + 1), id: pptx.makeSlideId() };
        next.splice(i + offset + 1, 0, clone);
        offset++;
      }
      return next;
    });
    history.markDirty();
  };
  const handleToggleHideSlides = (indexes) => {
    if (indexes.length === 0) {
      return;
    }
    ops.updateSlides((prev) => {
      const next = [...prev];
      for (const i of indexes) {
        const slide = next[i];
        if (slide) {
          next[i] = { ...slide, hidden: !slide.hidden };
        }
      }
      return next;
    });
    history.markDirty();
  };
  const handleInsertSlideFromLayout = (layoutPath, layoutName) => {
    const insertAt = activeSlideIndex + 1;
    const draft = {
      ...pptx.createBlankSlide(slides.length + 1),
      layoutPath,
      ...layoutName ? { layoutName } : {}
    };
    ops.updateSlides((prev) => insertSlideFromLayoutUpdater(prev, activeSlideIndex, draft));
    setActiveSlideIndex(insertAt);
    history.markDirty();
    const handler = handlerRef?.current;
    if (handler) {
      void handler.applyLayoutToSlide(0, layoutPath, [draft]).then(
        async (updated) => {
          const templateElements = await handler.getTemplateElementsForSlide(updated.id).catch(() => []);
          ops.updateSlides((prev) => pptx.placeInsertedLayout(prev, draft, updated).slides);
          if (setTemplateElementsBySlideId) {
            setPendingLayoutArtwork((pending) => [
              ...pending,
              { draft, elements: templateElements }
            ]);
          }
          return void 0;
        },
        () => {
          return void 0;
        }
      );
    }
  };
  const handleInsertSlideFromTemplate = (templateId) => {
    const insertAt = activeSlideIndex + 1;
    const draft = pptx.buildSlideTemplateSlide(templateId, pptx.makeSlideId(), slides.length + 1, {
      ...canvasSize ? { slideWidth: canvasSize.width, slideHeight: canvasSize.height } : {},
      scheme: pptx.templateSchemeFromTheme(theme?.colorScheme)
    });
    ops.updateSlides((prev) => insertSlideFromLayoutUpdater(prev, activeSlideIndex, draft));
    setActiveSlideIndex(insertAt);
    history.markDirty();
  };
  return {
    handleAddSlide,
    handleAddSlideAfter,
    handleMoveSlide,
    handleSlideContextMenu,
    handleDeleteSlides,
    handleDuplicateSlides,
    handlePasteSlides,
    handleToggleHideSlides,
    handleInsertSlideFromLayout,
    handleInsertSlideFromTemplate
  };
}

// src/viewer/hooks/table-merge-handlers.ts
function createTableMergeHandlers(input) {
  const { selectedElement, tableEditorState: ts, setTableEditorState, ops, history } = input;
  const handleMergeCellRight = () => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData || !ts) {
      return;
    }
    const { rowIndex, columnIndex } = ts;
    const td = selectedElement.tableData;
    const cellAtCursor = td.rows[rowIndex]?.cells[columnIndex];
    if (!cellAtCursor) {
      return;
    }
    const currentSpan = Math.max(1, cellAtCursor.gridSpan ?? 1);
    const nextColIdx = columnIndex + currentSpan;
    const nextCell = td.rows[rowIndex]?.cells[nextColIdx];
    if (!nextCell || nextCell.hMerge || nextCell.vMerge) {
      return;
    }
    const newTableData = chunkK5KZYY7I_js.mergeCells(
      [
        { row: rowIndex, col: columnIndex },
        { row: rowIndex, col: nextColIdx }
      ],
      td
    );
    const updates = { tableData: newTableData };
    const newRawXml = chunkK5KZYY7I_js.updateMergeAttrsInRawXml(selectedElement, newTableData);
    if (newRawXml) {
      updates.rawXml = newRawXml;
    }
    ops.updateSelectedElement(updates);
    history.markDirty();
  };
  const handleMergeCellDown = () => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData || !ts) {
      return;
    }
    const { rowIndex, columnIndex } = ts;
    const td = selectedElement.tableData;
    const cellAtCursor = td.rows[rowIndex]?.cells[columnIndex];
    if (!cellAtCursor) {
      return;
    }
    const currentRowSpan = Math.max(1, cellAtCursor.rowSpan ?? 1);
    const targetNextRowIdx = rowIndex + currentRowSpan;
    if (targetNextRowIdx >= td.rows.length) {
      return;
    }
    const targetNextCell = td.rows[targetNextRowIdx]?.cells[columnIndex];
    if (!targetNextCell || targetNextCell.hMerge || targetNextCell.vMerge) {
      return;
    }
    const newTableData = chunkK5KZYY7I_js.mergeCells(
      [
        { row: rowIndex, col: columnIndex },
        { row: targetNextRowIdx, col: columnIndex }
      ],
      td
    );
    const updates = { tableData: newTableData };
    const newRawXml = chunkK5KZYY7I_js.updateMergeAttrsInRawXml(selectedElement, newTableData);
    if (newRawXml) {
      updates.rawXml = newRawXml;
    }
    ops.updateSelectedElement(updates);
    history.markDirty();
  };
  const handleMergeSelectedCells = () => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData) {
      return;
    }
    if (!ts || !ts.selectedCells || ts.selectedCells.length < 2) {
      return;
    }
    const td = selectedElement.tableData;
    const newTableData = chunkK5KZYY7I_js.mergeCells(ts.selectedCells, td);
    const updates = { tableData: newTableData };
    const newRawXml = chunkK5KZYY7I_js.updateMergeAttrsInRawXml(selectedElement, newTableData);
    if (newRawXml) {
      updates.rawXml = newRawXml;
    }
    ops.updateSelectedElement(updates);
    setTableEditorState({
      rowIndex: ts.rowIndex,
      columnIndex: ts.columnIndex
    });
    history.markDirty();
  };
  const handleSplitCell = () => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData || !ts) {
      return;
    }
    const { rowIndex, columnIndex } = ts;
    const td = selectedElement.tableData;
    const newTableData = chunkK5KZYY7I_js.splitCell(rowIndex, columnIndex, td);
    const updates = { tableData: newTableData };
    const newRawXml = chunkK5KZYY7I_js.updateMergeAttrsInRawXml(selectedElement, newTableData);
    if (newRawXml) {
      updates.rawXml = newRawXml;
    }
    ops.updateSelectedElement(updates);
    history.markDirty();
  };
  return {
    handleMergeCellRight,
    handleMergeCellDown,
    handleMergeSelectedCells,
    handleSplitCell
  };
}
function createTableStructHandlers(input) {
  const {
    selectedElement,
    tableEditorState: ts,
    elementLookup,
    setTableEditorState,
    ops,
    history,
    transformCommittedText
  } = input;
  const handleCommitCellEdit = (elementId, rowIndex, colIndex, rawText, end) => {
    const el = elementLookup.get(elementId);
    if (!el || el.type !== "table") {
      return;
    }
    if (end) {
      const outcome = pptx.resolveTableCellEditEnd(el, rowIndex, colIndex, end, {
        ...transformCommittedText ? { transformText: transformCommittedText } : {}
      });
      if (outcome.element) {
        ops.updateElementById(elementId, {
          tableData: outcome.element.tableData,
          ...outcome.element.rawXml ? { rawXml: outcome.element.rawXml } : {}
        });
        history.markDirty();
      }
      const target = outcome.edit ?? outcome.select ?? { row: rowIndex, col: colIndex };
      setTableEditorState({
        rowIndex: target.row,
        columnIndex: target.col,
        elementId,
        ...outcome.edit ? { isEditing: true, caret: outcome.edit.caret } : {}
      });
      return;
    }
    const text = transformCommittedText ? transformCommittedText(rawText, pptx.getCellText(el, rowIndex, colIndex)) : rawText;
    const updates = {};
    if (el.tableData) {
      updates.tableData = pptx.setCellText(el, rowIndex, colIndex, text).tableData;
    }
    if (el.rawXml) {
      const newRawXml = chunkK5KZYY7I_js.updateCellTextInRawXml(el, rowIndex, colIndex, text);
      if (newRawXml) {
        updates.rawXml = newRawXml;
      }
    }
    if (Object.keys(updates).length === 0) {
      return;
    }
    ops.updateElementById(elementId, updates);
    history.markDirty();
    setTableEditorState({
      rowIndex,
      columnIndex: colIndex,
      elementId
    });
  };
  const selectedTableCells = () => ts ? ts.selectedCells?.length ? ts.selectedCells : [{ row: ts.rowIndex, col: ts.columnIndex }] : void 0;
  const handleUpdateCellTextStyle = (styleUpdates) => {
    if (!selectedElement || selectedElement.type !== "table") {
      return;
    }
    const patch = pptx.tableCellsTextStylePatch(
      selectedElement,
      selectedTableCells(),
      styleUpdates
    );
    if (Object.keys(patch).length === 0) {
      return;
    }
    ops.updateElementById(selectedElement.id, patch);
    history.markDirty();
  };
  const handleTransformCellTextCase = (mode) => {
    if (!selectedElement || selectedElement.type !== "table") {
      return;
    }
    const patch = pptx.tableCellsChangeCasePatch(selectedElement, selectedTableCells(), mode);
    if (Object.keys(patch).length === 0) {
      return;
    }
    ops.updateElementById(selectedElement.id, patch);
    history.markDirty();
  };
  const handleResizeTableColumns = (elementId, newWidths) => {
    const el = elementLookup.get(elementId);
    if (!el || el.type !== "table" || !el.tableData) {
      return;
    }
    ops.updateElementById(elementId, {
      tableData: { ...el.tableData, columnWidths: newWidths }
    });
    history.markDirty();
  };
  const handleResizeTableRow = (elementId, rowIndex, newHeight) => {
    const el = elementLookup.get(elementId);
    if (!el || el.type !== "table" || !el.tableData) {
      return;
    }
    const newRows = el.tableData.rows.map(
      (row, i) => i === rowIndex ? { ...row, height: newHeight } : row
    );
    ops.updateElementById(elementId, {
      tableData: { ...el.tableData, rows: newRows }
    });
    history.markDirty();
  };
  const handleInsertTableRow = (position) => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData) {
      return;
    }
    const rowIdx = ts?.rowIndex ?? 0;
    const next = pptx.insertTableElementRow(selectedElement, rowIdx, position);
    ops.updateSelectedElement({ tableData: next.tableData, rawXml: next.rawXml });
    history.markDirty();
  };
  const handleDeleteTableRow = () => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData) {
      return;
    }
    const rowIdx = ts?.rowIndex ?? 0;
    const next = pptx.removeTableElementRow(selectedElement, rowIdx);
    if (next === selectedElement) {
      return;
    }
    ops.updateSelectedElement({ tableData: next.tableData, rawXml: next.rawXml });
    history.markDirty();
  };
  const handleInsertTableColumn = (position) => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData) {
      return;
    }
    const colIdx = ts?.columnIndex ?? 0;
    const next = pptx.insertTableElementColumn(selectedElement, colIdx, position);
    ops.updateSelectedElement({ tableData: next.tableData, rawXml: next.rawXml });
    history.markDirty();
  };
  const handleDeleteTableColumn = () => {
    if (!selectedElement || selectedElement.type !== "table" || !selectedElement.tableData) {
      return;
    }
    const colIdx = ts?.columnIndex ?? 0;
    const next = pptx.removeTableElementColumn(selectedElement, colIdx);
    if (next === selectedElement) {
      return;
    }
    ops.updateSelectedElement({ tableData: next.tableData, rawXml: next.rawXml });
    history.markDirty();
  };
  return {
    handleCommitCellEdit,
    handleUpdateCellTextStyle,
    handleTransformCellTextCase,
    handleResizeTableColumns,
    handleResizeTableRow,
    handleInsertTableRow,
    handleDeleteTableRow,
    handleInsertTableColumn,
    handleDeleteTableColumn
  };
}

// src/viewer/hooks/useTableOperations.ts
function useTableOperations(input) {
  const structHandlers = createTableStructHandlers(input);
  const mergeHandlers = createTableMergeHandlers(input);
  return {
    ...structHandlers,
    ...mergeHandlers
  };
}
function useExportSaveAs(input) {
  const {
    slides,
    templateElementsBySlideId,
    filePath,
    storage,
    onSaveError,
    serializeSlides,
    headerFooter,
    presentationProperties,
    customShows,
    sections,
    coreProperties,
    appProperties,
    customProperties,
    tagCollections,
    notesMaster,
    handoutMaster,
    theme,
    canvasSize,
    slideSizeEmu
  } = input;
  const handleSaveAsFormat = async (format, reason = "saveAs") => {
    const downloadName = pptx.savedPresentationFileName(filePath, format);
    try {
      const data = await serializeSlides(reason === "save" ? void 0 : format);
      if (!data) {
        return false;
      }
      const result = await pptx.deliverPresentationResult({
        storage,
        bytes: data,
        format,
        fileName: downloadName,
        sourceName: filePath,
        reason
      });
      return !result.keepOriginal;
    } catch (err) {
      console.error(`[PowerPointViewer] Save as .${format} failed:`, err);
      onSaveError?.(err);
      return false;
    }
  };
  const handleExportJson = () => {
    const sourceName = filePath ? filePath.replace(/\\/gu, "/").split("/").pop() : void 0;
    const slideSize = pptx.resolveSlideSizeSelection({ current: slideSizeEmu, canvas: canvasSize }).size;
    const data = {
      slides: chunkK5KZYY7I_js.buildSaveSlides(slides, templateElementsBySlideId),
      width: canvasSize.width,
      height: canvasSize.height,
      widthEmu: slideSize.widthEmu,
      heightEmu: slideSize.heightEmu,
      slideSizeType: slideSize.type === "" ? void 0 : slideSize.type,
      theme,
      headerFooter,
      presentationProperties,
      customShows: customShows.length > 0 ? customShows : void 0,
      sections: sections.length > 0 ? sections : void 0,
      coreProperties,
      appProperties,
      customProperties: customProperties.length > 0 ? customProperties : void 0,
      tags: tagCollections.length > 0 ? tagCollections : void 0,
      notesMaster,
      handoutMaster
    };
    try {
      pptx.exportDeckJson(data, sourceName);
    } catch (err) {
      console.error("[PowerPointViewer] JSON export failed:", err);
    }
  };
  const handleSave = () => {
    void handleSaveAsFormat("pptx", "save");
  };
  const handleSaveAsPptx = () => {
    void handleSaveAsFormat("pptx");
  };
  const handleSaveAsPpsx = () => {
    void handleSaveAsFormat("ppsx");
  };
  const handleSaveAsPptm = () => {
    void handleSaveAsFormat("pptm");
  };
  const handleSaveAsPpt = () => {
    void handleSaveAsFormat("ppt");
  };
  return {
    handleExportJson,
    handleSaveAsFormat,
    handleSave,
    handleSaveAsPptx,
    handleSaveAsPpsx,
    handleSaveAsPptm,
    handleSaveAsPpt
  };
}
async function exportSlideToPngBlob(slideElement, options = {}) {
  const { scale = 2, backgroundColor } = options;
  const result = await renderElementToRaster(slideElement, scale, backgroundColor);
  return pptx.rasterResultToPngBlob(result);
}
async function exportSlideAsPng(slideElement, slideIndex, options = {}) {
  const blob = await exportSlideToPngBlob(slideElement, options);
  pptx.downloadBlob(blob, `slide-${slideIndex + 1}.png`);
}
async function copySlideToClipboard(slideElement, options = {}) {
  await pptx.copyPngToClipboard(exportSlideToPngBlob(slideElement, options));
}
async function captureSlidesAsPngDataUrls(slideStageRef, slideIndices, setActiveSlide, currentSlideIndex, options = {}) {
  const { scale = 2, onProgress } = options;
  const total = slideIndices.length;
  const captures = [];
  for (const [position, slideIndex] of slideIndices.entries()) {
    onProgress?.(position, total);
    setActiveSlide(slideIndex);
    await waitForRender(150);
    const stageEl = slideStageRef.current;
    if (!stageEl) {
      console.warn(`[export] Could not find slide stage element for slide ${slideIndex}`);
      continue;
    }
    const { canvas } = await renderElementToTiledCanvas(stageEl, scale);
    captures.push({ slideIndex, dataUrl: canvas.toDataURL("image/png") });
  }
  onProgress?.(total, total);
  setActiveSlide(currentSlideIndex);
  return captures;
}
function tilesToPdfPage(tilesResult) {
  return tilesResult.tiles.map((tile) => ({
    image: chunkK5KZYY7I_js.canvasToJpegData(tile.canvas),
    placement: pptx.placeTileOnPage(
      tile,
      tilesResult.fullWidth,
      tilesResult.fullHeight,
      pptx.PDF_SLIDES_PAGE_WIDTH_PT,
      pptx.PDF_SLIDES_PAGE_HEIGHT_PT
    )
  }));
}
async function exportAllSlidesAsPdf(slideStageRef, totalSlides, setActiveSlide, currentSlideIndex, filename = "presentation.pdf", options = {}) {
  const { scale = 2, onProgress, signal } = options;
  const pages = [];
  for (let i = 0; i < totalSlides; i++) {
    if (signal?.aborted) {
      throw new DOMException("Export cancelled", "AbortError");
    }
    onProgress?.(i, totalSlides);
    setActiveSlide(i);
    await waitForRender(150);
    const stageEl = slideStageRef.current;
    if (!stageEl) {
      console.warn(`[export] Could not find slide stage element for slide ${i}`);
      continue;
    }
    const tilesResult = await renderElementToTiles(stageEl, scale);
    pages.push(tilesToPdfPage(tilesResult));
  }
  onProgress?.(totalSlides, totalSlides);
  setActiveSlide(currentSlideIndex);
  if (pages.length === 0) {
    throw new Error(i18n.translationsEn["pptx.export.errorNoSlidesPdf"]);
  }
  const pdfBlobUrl = chunkK5KZYY7I_js.buildPdfFromTiledImageData(pages);
  pptx.downloadDataUrl(pdfBlobUrl, filename);
}
async function exportAllSlidesAsNotesPdf(slideStageRef, totalSlides, setActiveSlide, currentSlideIndex, slideNotes, filename = "presentation-notes.pdf", options = {}) {
  const { scale = 2, onProgress, signal } = options;
  const pages = [];
  for (let i = 0; i < totalSlides; i++) {
    if (signal?.aborted) {
      throw new DOMException("Export cancelled", "AbortError");
    }
    onProgress?.(i, totalSlides);
    setActiveSlide(i);
    await waitForRender(150);
    const stageEl = slideStageRef.current;
    if (!stageEl) {
      console.warn(`[export] Could not find slide stage element for slide ${i}`);
      continue;
    }
    const { canvas } = await renderElementToTiledCanvas(stageEl, scale);
    pages.push({
      canvas,
      notes: slideNotes[i],
      slideNumber: i + 1
    });
  }
  onProgress?.(totalSlides, totalSlides);
  setActiveSlide(currentSlideIndex);
  if (pages.length === 0) {
    throw new Error(i18n.translationsEn["pptx.export.errorNoSlidesNotesPdf"]);
  }
  const pdfDataUrl = chunkK5KZYY7I_js.buildNotesPdf(pages);
  pptx.downloadDataUrl(pdfDataUrl, filename);
}
async function exportAllSlidesAsVideo(slideStageRef, totalSlides, setActiveSlide, currentSlideIndex, options = {}) {
  const {
    scale = 1,
    slideDurationMs = 3e3,
    slideTimingsMs,
    onProgress,
    onRecordProgress,
    signal
  } = options;
  const format = pptx.requireVideoRecordingFormat();
  const slideCanvases = [];
  for (let i = 0; i < totalSlides; i++) {
    if (signal?.aborted) {
      throw new DOMException("Export cancelled", "AbortError");
    }
    onProgress?.(i, totalSlides);
    setActiveSlide(i);
    await waitForRender(150);
    const stageEl = slideStageRef.current;
    if (!stageEl) {
      console.warn(`[export] Could not find slide stage element for slide ${i}`);
      continue;
    }
    const { canvas } = await renderElementToTiledCanvas(stageEl, scale);
    slideCanvases.push(canvas);
  }
  setActiveSlide(currentSlideIndex);
  if (slideCanvases.length === 0) {
    throw new Error(i18n.translationsEn["pptx.export.errorNoSlidesVideo"]);
  }
  const firstCanvas = slideCanvases[0];
  const recordingCanvas = document.createElement("canvas");
  recordingCanvas.width = firstCanvas.width;
  recordingCanvas.height = firstCanvas.height;
  const ctx = recordingCanvas.getContext("2d");
  if (!ctx) {
    throw new Error(i18n.translationsEn["pptx.export.errorNo2dContext"]);
  }
  const fps = 30;
  const stream = recordingCanvas.captureStream(fps);
  const recorder = new MediaRecorder(stream, {
    mimeType: format.mimeType,
    videoBitsPerSecond: 5e6
  });
  const chunks = [];
  recorder.ondataavailable = (e) => {
    if (e.data.size > 0) {
      chunks.push(e.data);
    }
  };
  const recorderDone = new Promise((resolve, reject) => {
    recorder.onstop = () => resolve();
    recorder.onerror = (e) => reject(e);
  });
  recorder.start();
  try {
    for (let i = 0; i < slideCanvases.length; i++) {
      if (signal?.aborted) {
        recorder.stop();
        throw new DOMException("Export cancelled", "AbortError");
      }
      onRecordProgress?.(i, slideCanvases.length);
      const duration = slideTimingsMs?.[i] ?? slideDurationMs;
      ctx.clearRect(0, 0, recordingCanvas.width, recordingCanvas.height);
      ctx.drawImage(slideCanvases[i], 0, 0);
      const frameInterval = pptx.fpsToFrameIntervalMs(fps);
      const framesNeeded = pptx.segmentFrameCount(duration, fps);
      for (let f = 0; f < framesNeeded; f++) {
        if (signal?.aborted) {
          recorder.stop();
          throw new DOMException("Export cancelled", "AbortError");
        }
        ctx.drawImage(slideCanvases[i], 0, 0);
        await new Promise((r) => {
          setTimeout(r, frameInterval);
        });
      }
    }
    recorder.stop();
    await recorderDone;
    onProgress?.(totalSlides, totalSlides);
    return new Blob(chunks, { type: format.blobType });
  } finally {
    pptx.stopCaptureStream(stream);
  }
}

// src/viewer/utils/export-gif.ts
function frameFromCanvas(canvas, maxSide) {
  const { width, height } = pptx.clampGifDimensions(canvas.width, canvas.height, maxSide);
  let source = canvas;
  if (width !== canvas.width || height !== canvas.height) {
    const scaled = canvas.ownerDocument.createElement("canvas");
    scaled.width = width;
    scaled.height = height;
    const scaledCtx = scaled.getContext("2d");
    if (!scaledCtx) {
      return void 0;
    }
    scaledCtx.drawImage(canvas, 0, 0, width, height);
    source = scaled;
  }
  const ctx = source.getContext("2d");
  if (!ctx) {
    return void 0;
  }
  return { imageData: ctx.getImageData(0, 0, width, height), width, height };
}
async function exportAllSlidesAsGif(slideStageRef, totalSlides, setActiveSlide, currentSlideIndex, options = {}) {
  const {
    scale = 0.5,
    slideDurationMs = 2e3,
    maxSide = pptx.GIF_POST_CAPTURE_MAX_SIDE,
    onProgress,
    signal
  } = options;
  const frames = [];
  for (let i = 0; i < totalSlides; i++) {
    if (signal?.aborted) {
      throw new DOMException("Export cancelled", "AbortError");
    }
    onProgress?.(i, totalSlides);
    setActiveSlide(i);
    await waitForRender(150);
    const stageEl = slideStageRef.current;
    if (!stageEl) {
      continue;
    }
    const { canvas } = await renderElementToTiledCanvas(stageEl, scale);
    const frame = frameFromCanvas(canvas, maxSide);
    if (!frame) {
      continue;
    }
    frames.push(frame);
  }
  setActiveSlide(currentSlideIndex);
  if (frames.length === 0) {
    throw new Error(i18n.translationsEn["pptx.export.errorNoSlidesGif"]);
  }
  const gifBytes = pptx.encodeGif(frames, Math.round(slideDurationMs / 10));
  onProgress?.(totalSlides, totalSlides);
  const buf = new ArrayBuffer(gifBytes.length);
  new Uint8Array(buf).set(gifBytes);
  return new Blob([buf], { type: "image/gif" });
}
function injectFontFaces(svg, fontFaces) {
  if (!fontFaces.length) {
    return svg;
  }
  const safeFontFaces = fontFaces.filter((f) => {
    if (f.css.toLowerCase().includes("</style")) {
      console.warn(
        `[export-svg] Dropping @font-face entry for "${f.family}" containing "</style" - would break out of the <style> block.`
      );
      return false;
    }
    return true;
  });
  if (!safeFontFaces.length) {
    return svg;
  }
  const styleBlock = `<style type="text/css">${safeFontFaces.map((f) => f.css).join("\n")}</style>`;
  if (svg.includes("<defs>")) {
    return svg.replace("<defs>", `<defs>${styleBlock}`);
  }
  const closingBracket = svg.indexOf(">");
  if (closingBracket === -1) {
    return svg;
  }
  return `${svg.slice(0, closingBracket + 1)}<defs>${styleBlock}</defs>${svg.slice(closingBracket + 1)}`;
}
function exportSlideToSvg(slide, width, height, options = {}) {
  let svg = pptx$1.SvgExporter.exportSlide(slide, width, height, options);
  if (options.embedFonts && options.fontFaces?.length) {
    svg = injectFontFaces(svg, options.fontFaces);
  }
  return svg;
}

// src/viewer/utils/export-pdf-vector.ts
async function exportPresentationPdf(slideStageRef, setActiveSlide, currentSlideIndex, filename, options) {
  const { scale = 2, onProgress, signal } = options;
  try {
    return await pptx.runPdfExport({
      settings: options.settings,
      vector: {
        document,
        slides: options.slides,
        canvasSize: options.canvasSize,
        ...options.slideSize ? { slideSize: options.slideSize } : {},
        ...options.selection,
        mountSlide: async (index) => {
          setActiveSlide(index);
          await waitForRender(150);
          return slideStageRef.current;
        },
        html2canvasFallback: (sourceRect, outputSize) => {
          const stage = slideStageRef.current;
          if (!stage) {
            return Promise.reject(new Error("No slide stage."));
          }
          return renderToCanvas(stage, {
            scale: outputSize.width / (sourceRect.width || 1),
            x: sourceRect.x,
            y: sourceRect.y,
            width: sourceRect.width,
            height: sourceRect.height,
            useCORS: true,
            allowTaint: true,
            backgroundColor: null,
            logging: false,
            ignoreElements: ignoreExportOverlayElements,
            // The vector pass draws the stage without its zoom; the fallback must match.
            ...pptx.measureExportRoot(stage).untransformedRoot && {
              onclone: (_doc, clone) => pptx.untransformExportClone(clone)
            }
          });
        },
        ignoreElement: ignoreExportOverlayElements,
        rasterScale: scale,
        title: filename.replace(/\.pdf$/iu, ""),
        ...signal ? { signal } : {},
        ...onProgress ? { onProgress } : {}
      },
      pictures: () => exportAllSlidesAsPdf(
        slideStageRef,
        options.slides.length,
        setActiveSlide,
        currentSlideIndex,
        filename,
        { scale, ...onProgress ? { onProgress } : {}, ...signal ? { signal } : {} }
      ),
      save: (blob) => pptx.downloadBlob(blob, filename),
      ...options.hostFonts ? { hostFonts: options.hostFonts } : {},
      ...options.onApproximated ? { onApproximated: options.onApproximated } : {},
      ...options.notify ? { notify: options.notify } : {},
      ...options.dismissNotice ? { dismissNotice: options.dismissNotice } : {}
    });
  } finally {
    setActiveSlide(currentSlideIndex);
  }
}
function useExportMediaHandlers(input) {
  const {
    slides,
    activeSlideIndex,
    canvasStageRef,
    setActiveSlideIndex,
    imageResolutionScale = 1,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  } = input;
  const slideCount = slides.length;
  const handleExportVideo = React19.useCallback(async () => {
    if (!canvasStageRef.current) {
      return;
    }
    const abortCtrl = new AbortController();
    exportAbortRef.current = abortCtrl;
    setExportModalTitle("Export as Video");
    setExportStatusMessage("Capturing slides...");
    setExportProgress(0);
    setExportModalOpen(true);
    try {
      const { scale } = pptx.resolveExportCaptureDecision(imageResolutionScale, "video");
      const blob = await exportAllSlidesAsVideo(
        canvasStageRef,
        slideCount,
        setActiveSlideIndex,
        activeSlideIndex,
        {
          scale,
          slideDurationMs: 3e3,
          onProgress: (current, total) => {
            setExportProgress(pptx.slideProgressPercent(current, total, 45));
            setExportStatusMessage(pptx.slideStatusLabel("Capturing", current, total));
          },
          onRecordProgress: (current, total) => {
            setExportProgress(pptx.recordProgressPercent(current, total));
            setExportStatusMessage(pptx.slideStatusLabel("Recording", current, total));
          },
          signal: abortCtrl.signal
        }
      );
      setExportProgress(pptx.EXPORT_ASSEMBLING_PERCENT);
      setExportStatusMessage("Saving file...");
      pptx.downloadBlob(blob, pptx.videoFileName("presentation", blob));
      setExportProgress(pptx.EXPORT_DONE_PERCENT);
    } catch (err) {
      if (!pptx.isExportAbortError(err)) {
        console.error("[PowerPointViewer] Video export failed:", err);
      }
    } finally {
      exportAbortRef.current = null;
      setExportModalOpen(false);
    }
  }, [
    canvasStageRef,
    slideCount,
    setActiveSlideIndex,
    activeSlideIndex,
    imageResolutionScale,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  ]);
  const handleExportGif = React19.useCallback(async () => {
    if (!canvasStageRef.current) {
      return;
    }
    const abortCtrl = new AbortController();
    exportAbortRef.current = abortCtrl;
    setExportModalTitle("Export as GIF");
    setExportStatusMessage("Capturing slides...");
    setExportProgress(0);
    setExportModalOpen(true);
    try {
      const { scale, postCaptureMaxSide } = pptx.resolveExportCaptureDecision(
        imageResolutionScale,
        "gif"
      );
      const blob = await exportAllSlidesAsGif(
        canvasStageRef,
        slideCount,
        setActiveSlideIndex,
        activeSlideIndex,
        {
          scale,
          maxSide: postCaptureMaxSide,
          slideDurationMs: 2e3,
          onProgress: (current, total) => {
            setExportProgress(pptx.slideProgressPercent(current, total));
            setExportStatusMessage(pptx.slideStatusLabel("Encoding", current, total));
          },
          signal: abortCtrl.signal
        }
      );
      setExportProgress(pptx.EXPORT_ASSEMBLING_PERCENT);
      setExportStatusMessage("Saving file...");
      pptx.downloadBlob(blob, "presentation.gif");
      setExportProgress(pptx.EXPORT_DONE_PERCENT);
    } catch (err) {
      if (!pptx.isExportAbortError(err)) {
        console.error("[PowerPointViewer] GIF export failed:", err);
      }
    } finally {
      exportAbortRef.current = null;
      setExportModalOpen(false);
    }
  }, [
    canvasStageRef,
    slideCount,
    setActiveSlideIndex,
    activeSlideIndex,
    imageResolutionScale,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  ]);
  return { handleExportVideo, handleExportGif };
}
function useExportNotesPdf(input) {
  const {
    slides,
    activeSlideIndex,
    canvasStageRef,
    setActiveSlideIndex,
    imageExportScale,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  } = input;
  return React19.useCallback(async () => {
    if (!canvasStageRef.current) {
      return;
    }
    const abortCtrl = new AbortController();
    exportAbortRef.current = abortCtrl;
    setExportModalTitle("Export as PDF (Notes)");
    setExportStatusMessage("Capturing slides...");
    setExportProgress(0);
    setExportModalOpen(true);
    try {
      const slideNotes = slides.map((s) => s.notes);
      await exportAllSlidesAsNotesPdf(
        canvasStageRef,
        slides.length,
        setActiveSlideIndex,
        activeSlideIndex,
        slideNotes,
        "presentation-notes.pdf",
        {
          scale: imageExportScale,
          onProgress: (current, total) => {
            setExportProgress(pptx.slideProgressPercent(current, total));
            setExportStatusMessage(pptx.slideStatusLabel("Rendering", current, total));
          },
          signal: abortCtrl.signal
        }
      );
      setExportProgress(pptx.EXPORT_ASSEMBLING_PERCENT);
      setExportStatusMessage("Building PDF...");
      await new Promise((r) => {
        setTimeout(r, 100);
      });
      setExportProgress(pptx.EXPORT_DONE_PERCENT);
      setExportStatusMessage("Done!");
    } catch (err) {
      if (!pptx.isExportAbortError(err)) {
        console.error("[PowerPointViewer] Notes PDF export failed:", err);
      }
    } finally {
      exportAbortRef.current = null;
      setExportModalOpen(false);
    }
  }, [
    canvasStageRef,
    slides,
    setActiveSlideIndex,
    activeSlideIndex,
    imageExportScale,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  ]);
}

// src/viewer/hooks/useExportHandlers.ts
function useExportHandlers(input) {
  const {
    slides,
    templateElementsBySlideId,
    activeSlide,
    activeSlideIndex,
    filePath,
    storage,
    onSaveError,
    canvasStageRef,
    setActiveSlideIndex,
    serializeSlides,
    headerFooter,
    presentationProperties,
    customShows,
    sections,
    coreProperties,
    appProperties,
    customProperties,
    tagCollections,
    notesMaster,
    handoutMaster,
    theme,
    canvasSize,
    slideSizeEmu,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings
  } = input;
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const backgroundColor = activeSlide?.backgroundColor;
  const [exportModalOpen, setExportModalOpen] = React19.useState(false);
  const [exportModalTitle, setExportModalTitle] = React19.useState("");
  const [exportProgress, setExportProgress] = React19.useState(0);
  const [exportStatusMessage, setExportStatusMessage] = React19.useState("");
  const exportAbortRef = React19.useRef(null);
  const handleExportNotesPdf = useExportNotesPdf({
    slides,
    activeSlideIndex,
    canvasStageRef,
    setActiveSlideIndex,
    imageExportScale,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  });
  const { handleExportVideo, handleExportGif } = useExportMediaHandlers({
    slides,
    activeSlideIndex,
    canvasStageRef,
    setActiveSlideIndex,
    imageResolutionScale,
    exportAbortRef,
    setExportModalOpen,
    setExportModalTitle,
    setExportProgress,
    setExportStatusMessage
  });
  const {
    handleExportJson,
    handleSaveAsFormat,
    handleSave,
    handleSaveAsPptx,
    handleSaveAsPpsx,
    handleSaveAsPptm,
    handleSaveAsPpt
  } = useExportSaveAs({
    slides,
    templateElementsBySlideId,
    filePath,
    storage,
    onSaveError,
    serializeSlides,
    headerFooter,
    presentationProperties,
    customShows,
    sections,
    coreProperties,
    appProperties,
    customProperties,
    tagCollections,
    notesMaster,
    handoutMaster,
    theme,
    canvasSize,
    slideSizeEmu
  });
  const handleExportPng = React19.useCallback(async () => {
    const stageEl = canvasStageRef.current;
    if (!stageEl) {
      return;
    }
    try {
      await exportSlideAsPng(stageEl, activeSlideIndex, {
        backgroundColor,
        scale: imageExportScale
      });
    } catch (err) {
      console.error("[PowerPointViewer] PNG export failed:", err);
    }
  }, [canvasStageRef, activeSlideIndex, backgroundColor, imageExportScale]);
  const pdfInputRef = React19.useRef({
    settings: pdfExportSettings ?? { mode: "vector", includeHiddenSlides: false },
    slides,
    customShows,
    canvasSize,
    slideSize: slideSizeEmu
  });
  pdfInputRef.current = {
    settings: pdfExportSettings ?? { mode: "vector", includeHiddenSlides: false },
    slides,
    customShows,
    canvasSize,
    slideSize: slideSizeEmu
  };
  const pdfHostRef = React19.useRef({ input, t });
  pdfHostRef.current = { input, t };
  const handleExportPdf = React19.useCallback(async () => {
    if (!canvasStageRef.current) {
      return;
    }
    const host = pdfHostRef.current;
    const selection = await pptx.choosePdfExportSelection(host.input.pdfExportContainerRef?.current, {
      settings: pdfInputRef.current.settings,
      slides: pdfInputRef.current.slides,
      customShows: pdfInputRef.current.customShows,
      notesMaster: host.input.notesMaster,
      notesCanvasSize: host.input.notesCanvasSize,
      coreProperties: host.input.coreProperties,
      currentSlide: activeSlideIndex,
      translate: host.t
    });
    if (!selection) {
      return;
    }
    const abortCtrl = new AbortController();
    exportAbortRef.current = abortCtrl;
    setExportModalTitle("Export as PDF");
    setExportStatusMessage("Capturing slides...");
    setExportProgress(0);
    setExportModalOpen(true);
    try {
      await exportPresentationPdf(
        canvasStageRef,
        setActiveSlideIndex,
        activeSlideIndex,
        "presentation.pdf",
        {
          ...pdfInputRef.current,
          selection,
          notify: host.input.notifyPdfExport,
          dismissNotice: host.input.dismissPdfExportNotice,
          onApproximated: host.input.onPdfExportReport,
          hostFonts: host.input.hostFonts?.current,
          scale: imageExportScale,
          onProgress: (current, total) => {
            setExportProgress(pptx.slideProgressPercent(current, total));
            setExportStatusMessage(pptx.slideStatusLabel("Rendering", current, total));
          },
          signal: abortCtrl.signal
        }
      );
      setExportProgress(pptx.EXPORT_ASSEMBLING_PERCENT);
      setExportStatusMessage("Building PDF...");
      await new Promise((r) => {
        setTimeout(r, 100);
      });
      setExportProgress(pptx.EXPORT_DONE_PERCENT);
      setExportStatusMessage("Done!");
    } catch (err) {
      if (!pptx.isExportAbortError(err)) {
        console.error("[PowerPointViewer] PDF export failed:", err);
      }
    } finally {
      exportAbortRef.current = null;
      setExportModalOpen(false);
    }
  }, [canvasStageRef, setActiveSlideIndex, activeSlideIndex, imageExportScale]);
  const handleCopySlideAsImage = React19.useCallback(async () => {
    const stageEl = canvasStageRef.current;
    if (!stageEl) {
      return;
    }
    try {
      await copySlideToClipboard(stageEl, {
        backgroundColor,
        scale: imageExportScale
      });
    } catch (err) {
      console.error("[PowerPointViewer] Copy slide as image failed:", err);
    }
  }, [canvasStageRef, backgroundColor, imageExportScale]);
  const handleCancelExport = React19.useCallback(() => {
    exportAbortRef.current?.abort();
    exportAbortRef.current = null;
    setExportModalOpen(false);
    setExportProgress(0);
  }, []);
  return {
    handleExportPng,
    handleExportPdf,
    handleExportNotesPdf,
    handleCopySlideAsImage,
    handleExportVideo,
    handleExportGif,
    handleExportJson,
    handleSaveAsFormat,
    handleSave,
    handleSaveAsPptx,
    handleSaveAsPpsx,
    handleSaveAsPptm,
    handleSaveAsPpt,
    handleCancelExport,
    exportModalOpen,
    exportModalTitle,
    exportProgress,
    exportStatusMessage
  };
}
var ViewerOptionsContext = /* @__PURE__ */ React19.createContext(pptx.DEFAULT_VIEWER_OPTIONS);
var ViewerOptionsStoreContext = /* @__PURE__ */ React19.createContext(
  null
);
function useViewerOptionsContext() {
  return React19.useContext(ViewerOptionsContext);
}

// src/viewer/hooks/usePrintHandlers.ts
var BLOCKED_WARNING = "[PowerPointViewer] Print window was blocked by the browser. Allow popups for this site to print.";
function usePrintHandlers(input) {
  const { slides, activeSlideIndex, canvasStageRef, setActiveSlideIndex, canvasSize } = input;
  const handoutMaster = input.handoutMaster ?? input.pptxData?.handoutMaster;
  const [isPrintDialogOpen, setIsPrintDialogOpen] = React19.useState(false);
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const viewerOptions = useViewerOptionsContext();
  const printRasterScale = (viewerOptions.advanced.printHighQuality ? 4 : 3) * pptx.resolveImageResolutionScale(viewerOptions);
  const handlePrint = () => {
    setIsPrintDialogOpen(true);
  };
  const deckSlides = () => input.templateElementsBySlideId ? chunkK5KZYY7I_js.buildSaveSlides(slides, input.templateElementsBySlideId) : slides;
  const plan = (settings, deck) => pptx.planPrintJob(settings, {
    slides: deck,
    activeSlideIndex,
    // Options > Advanced > "Print hidden slides".
    includeHiddenSlides: viewerOptions.advanced.printHiddenSlides
  });
  const title = (job) => t(job.title.key, job.title.params);
  const runRasterPrint = async (printWindow, job, deck) => {
    try {
      if (!canvasStageRef.current) {
        printWindow.close();
        return;
      }
      const captures = await captureSlidesAsPngDataUrls(
        canvasStageRef,
        job.slideIndices,
        setActiveSlideIndex,
        activeSlideIndex,
        { scale: printRasterScale }
      );
      if (captures.length === 0) {
        printWindow.close();
        return;
      }
      pptx.finishPrintWindow(
        printWindow,
        pptx.buildRasterPrintJobDocument(job, title(job), captures, deck, handoutMaster)
      );
    } catch (err) {
      console.error("[PowerPointViewer] Print layout failed:", err);
      printWindow.close();
    }
  };
  const openNow = (html) => {
    if (!pptx.openPrintWindow(html)) {
      console.warn(BLOCKED_WARNING);
    }
  };
  const startRasterPrint = async (job, deck) => {
    const printWindow = pptx.openPendingPrintWindow(t("pptx.print.preparingToPrint"));
    if (!printWindow) {
      console.warn(BLOCKED_WARNING);
      return;
    }
    await runRasterPrint(printWindow, job, deck);
  };
  const vectorDocument = (job, deck) => {
    try {
      const svgs = job.slideIndices.map(
        (index) => exportSlideToSvg(deck[index], canvasSize.width, canvasSize.height)
      );
      return pptx.buildVectorPrintJobDocument(job, title(job), svgs, canvasSize);
    } catch (err) {
      console.warn("[PowerPointViewer] SVG print path failed, falling back to raster:", err);
      return void 0;
    }
  };
  const runPrintJob = async (settings, vector) => {
    setIsPrintDialogOpen(false);
    const deck = deckSlides();
    const job = plan(settings, deck);
    if (!job.ok) {
      return;
    }
    if (job.output === "outline") {
      openNow(pptx.buildOutlinePrintJobDocument(job, title(job), deck));
      return;
    }
    const html = vector && job.output === "vector" ? vectorDocument(job, deck) : void 0;
    if (html !== void 0) {
      openNow(html);
      return;
    }
    await startRasterPrint(pptx.printJobRasterFallback(job), deck);
  };
  const handlePrintSvg = (settings) => runPrintJob(settings, true);
  const handlePrintWithSettings = (settings) => runPrintJob(settings, false);
  return {
    handlePrint,
    handlePrintWithSettings,
    handlePrintSvg,
    isPrintDialogOpen,
    setIsPrintDialogOpen
  };
}
async function applyThemePartInPlace(input, themePath, applyToAllMasters) {
  const change = await pptx.applyThemeByPath(input.handlerRef.current, {
    themePath,
    applyToAllMasters,
    slides: input.slides,
    slideMasters: input.slideMasters,
    theme: input.theme,
    templateElementsBySlideId: input.templateElementsBySlideId
  });
  if (!change) {
    return;
  }
  input.bumpHistory();
  input.setSlides(change.slides);
  input.setTemplateElementsBySlideId(change.templateElementsBySlideId);
  input.setSlideMasters(change.slideMasters);
  if (change.deckTheme) {
    input.setTheme(change.deckTheme.theme);
  }
  input.history.markDirty();
}
async function applyThemeEditorEdit(input, { colorScheme, fontScheme, name }) {
  const {
    handlerRef,
    theme,
    bumpHistory,
    setSlides,
    setTemplateElementsBySlideId,
    setTheme,
    history
  } = input;
  const handler = handlerRef.current;
  if (!handler) {
    return;
  }
  await pptx.queueThemeWrite(handler, () => handler.applyTheme(colorScheme, fontScheme, name));
  const previousMap = theme?.colorScheme ? pptx$1.buildThemeColorMap(theme.colorScheme) : {};
  bumpHistory();
  setSlides(
    (slides) => pptx$1.applyThemeToData(
      { slides, theme, themeColorMap: previousMap },
      colorScheme,
      fontScheme,
      name
    ).slides
  );
  setTemplateElementsBySlideId(
    (prev) => Object.fromEntries(
      Object.entries(prev).map(([id, elements]) => [
        id,
        pptx$1.reResolveElementFonts(
          pptx$1.reResolveElementColors(elements, previousMap, colorScheme),
          theme?.fontScheme,
          fontScheme
        )
      ])
    )
  );
  setTheme((prev) => ({ ...prev, colorScheme, fontScheme, name }));
  history.markDirty();
}
function restoreHistoryTheme(input, target) {
  const masters = input.slideMasters;
  const current = pptx.historyTheme(input.theme, masters);
  input.setTheme((prev) => pptx.withHistoryTheme(prev, target));
  if (target.masterThemePaths) {
    input.setSlideMasters(
      (prev) => pptx.withHistoryMasterThemes(prev, target)
    );
  }
  return pptx.writeThemeParts(
    input.handlerRef.current,
    current,
    target,
    pptx.loadedThemeName(input.themeOptions, input.slideMasters)
  );
}

// src/viewer/hooks/useThemeHandlers.ts
function useThemeHandlers(input) {
  const {
    handlerRef,
    setTheme,
    setSlideMasters,
    slideMasters,
    history,
    setSlides,
    templateElementsBySlideId,
    setTemplateElementsBySlideId,
    theme,
    bumpHistory
  } = input;
  const handleApplyTheme = (themePath, applyToAllMasters) => applyThemePartInPlace(input, themePath, applyToAllMasters);
  const handleUpdateThemeColorScheme = async (colorScheme, previous = theme?.colorScheme) => {
    const handler = handlerRef.current;
    if (!handler) {
      return;
    }
    const previousMap = previous ? pptx$1.buildThemeColorMap(previous) : {};
    setSlides((prev) => pptx$1.reResolveSlideColors(prev, previousMap, colorScheme));
    if (Object.keys(templateElementsBySlideId).length > 0) {
      setTemplateElementsBySlideId((prev) => {
        const next = {};
        for (const [slideId, elements] of Object.entries(prev)) {
          next[slideId] = pptx$1.reResolveElementColors(elements, previousMap, colorScheme);
        }
        return next;
      });
    }
    setTheme((prev) => prev ? { ...prev, colorScheme } : { colorScheme });
    bumpHistory();
    history.markDirty();
    await pptx.queueThemeWrite(handler, () => handler.updateThemeColorScheme(colorScheme));
  };
  const handleUpdateThemeFontScheme = async (fontScheme, previousFonts = theme?.fontScheme) => {
    const handler = handlerRef.current;
    if (!handler) {
      return;
    }
    bumpHistory();
    setSlides((prev) => pptx$1.reResolveSlideFonts(prev, previousFonts, fontScheme));
    setTemplateElementsBySlideId(
      (prev) => Object.fromEntries(
        Object.entries(prev).map(([slideId, elements]) => [
          slideId,
          pptx$1.reResolveElementFonts(elements, previousFonts, fontScheme)
        ])
      )
    );
    setTheme((prev) => prev ? { ...prev, fontScheme } : { fontScheme });
    history.markDirty();
    await pptx.queueThemeWrite(handler, () => handler.updateThemeFontScheme(fontScheme));
  };
  const handleUpdateThemeName = async (name) => {
    const handler = handlerRef.current;
    if (!handler) {
      return;
    }
    setTheme((prev) => prev ? { ...prev, name } : { name });
    history.markDirty();
    await pptx.queueThemeWrite(handler, () => handler.updateThemeName(name));
  };
  const handleApplyThemeToPresentation = async () => {
    const primaryThemePath = slideMasters[0]?.themePath;
    if (primaryThemePath) {
      await applyThemePartInPlace(input, primaryThemePath, true);
    }
  };
  const handleApplyThemeData = (colorScheme, fontScheme, themeName) => applyThemeEditorEdit(input, { colorScheme, fontScheme, name: themeName ?? theme?.name ?? "" });
  const handleSetTemplateBackground = (path, backgroundColor) => {
    const handler = handlerRef.current;
    if (!handler) {
      return;
    }
    handler.setTemplateBackground(path, backgroundColor);
    setSlideMasters(
      (prev) => prev.map((m) => m.path === path ? { ...m, backgroundColor } : m)
    );
    history.markDirty();
  };
  const handleGetTemplateBackgroundColor = (path) => {
    const handler = handlerRef.current;
    if (!handler) {
      return void 0;
    }
    return handler.getTemplateBackgroundColor(path);
  };
  const handleGetAvailableThemes = async () => {
    const handler = handlerRef.current;
    if (!handler) {
      return [];
    }
    return handler.getAvailableThemes();
  };
  const handleSwitchTheme = (themePath) => applyThemePartInPlace(input, themePath, true);
  const handleApplyThemeEdit = (edit) => applyThemeEditorEdit(input, edit);
  const handleRestoreHistoryTheme = (target) => restoreHistoryTheme(input, target);
  return {
    handleApplyThemeEdit,
    handleApplyTheme,
    handleUpdateThemeColorScheme,
    handleUpdateThemeFontScheme,
    handleUpdateThemeName,
    handleApplyThemeToPresentation,
    handleApplyThemeData,
    handleRestoreHistoryTheme,
    handleSetTemplateBackground,
    handleGetTemplateBackgroundColor,
    handleGetAvailableThemes,
    handleSwitchTheme
  };
}
function useThemeSwitching(input) {
  const { handlerRef, data, onDataChange, onThemeChanged } = input;
  const switchToPreset = React19.useCallback(
    async (preset) => {
      const handler = handlerRef.current;
      if (!handler || !data) {
        return;
      }
      try {
        await handler.applyTheme(preset.colorScheme, preset.fontScheme, preset.name);
        const newData = pptx$1.applyThemeToData(data, preset.colorScheme, preset.fontScheme, preset.name);
        onDataChange(newData);
        onThemeChanged?.(preset);
      } catch (error) {
        console.error("Failed to switch theme preset:", error);
      }
    },
    [handlerRef, data, onDataChange, onThemeChanged]
  );
  const switchToCustom = React19.useCallback(
    async (colorScheme, fontScheme, themeName) => {
      const handler = handlerRef.current;
      if (!handler || !data) {
        return;
      }
      try {
        await handler.applyTheme(colorScheme, fontScheme ?? {}, themeName);
        const newData = pptx$1.applyThemeToData(data, colorScheme, fontScheme, themeName);
        onDataChange(newData);
      } catch (error) {
        console.error("Failed to switch to custom theme:", error);
      }
    },
    [handlerRef, data, onDataChange]
  );
  const currentPreset = React19.useMemo(() => {
    if (!data?.theme?.colorScheme) {
      return void 0;
    }
    return pptx$1.THEME_PRESETS.find(
      (p) => pptx$1.themeColorSchemesEqual(data.theme?.colorScheme, p.colorScheme)
    );
  }, [data?.theme?.colorScheme]);
  return {
    presets: pptx$1.THEME_PRESETS,
    switchToPreset,
    switchToCustom,
    currentPreset
  };
}

// src/viewer/hooks/usePropertyHandlers.ts
function usePropertyHandlers(input) {
  const {
    allowExternalImages,
    slides,
    activeSlideIndex,
    canvasSize,
    setContent,
    setPresentationProperties,
    setCoreProperties,
    setAppProperties,
    setCustomProperties,
    setSlides,
    setIsDirty,
    ops,
    history,
    onPropertiesChange,
    onNotesUpdate
  } = input;
  const [isVersionHistoryOpen, setIsVersionHistoryOpen] = React19.useState(false);
  const [isComparePanelOpen, setIsComparePanelOpen] = React19.useState(false);
  const [compareResult, setCompareResult] = React19.useState(null);
  const handleUpdateNotes = (text, segments) => {
    ops.updateSlides(
      (prev) => prev.map(
        (s, i) => i === activeSlideIndex ? {
          ...s,
          notes: text,
          notesSegments: segments && segments.length > 0 ? segments : s.notesSegments
        } : s
      )
    );
    history.markDirty();
    onNotesUpdate?.(text);
  };
  const handleUpdateSlide = (updates) => {
    ops.updateSlides(
      (prev) => prev.map((s, i) => i === activeSlideIndex ? pptx.mergeSlidePatch(s, updates) : s)
    );
    history.markDirty();
  };
  const handleUpdateTransition = (updates) => {
    ops.updateSlides(
      (prev) => prev.map(
        (slide, index) => index === activeSlideIndex ? { ...slide, transition: pptx.mergeSlideTransition(slide.transition, updates) } : slide
      )
    );
    history.markDirty();
  };
  const handleUpdatePresentationProperties = (updates) => {
    setPresentationProperties((prev) => ({ ...prev, ...updates }));
    history.markDirty();
  };
  const handleUpdateCoreProperties = (updates) => {
    setCoreProperties((prev) => ({ ...prev, ...updates }));
    history.markDirty();
    onPropertiesChange?.(updates);
  };
  const handleUpdateAppProperties = (updates) => {
    setAppProperties((prev) => ({ ...prev, ...updates }));
    history.markDirty();
  };
  const handleUpdateCustomProperties = (next) => {
    setCustomProperties(next);
    history.markDirty();
  };
  const handleRestoreVersion = React19.useCallback(
    (versionData) => {
      setContent(versionData);
    },
    [setContent]
  );
  const handleCompare = React19.useCallback(async () => {
    const fileInput = document.createElement("input");
    fileInput.type = "file";
    fileInput.accept = ".pptx";
    fileInput.onchange = async () => {
      const file = fileInput.files?.[0];
      if (!file) {
        return;
      }
      try {
        const ab = await file.arrayBuffer();
        const h = new pptx$1.PptxHandler();
        const other = await h.load(ab, { allowExternalImages: allowExternalImages === true });
        if (!other) {
          return;
        }
        const cur = {
          slides,
          width: canvasSize.width,
          height: canvasSize.height
        };
        setCompareResult(chunkK5KZYY7I_js.comparePresentation(cur, other));
        setIsComparePanelOpen(true);
      } catch (err) {
        console.warn("Compare failed:", err);
      }
    };
    fileInput.click();
  }, [slides, canvasSize.width, canvasSize.height, allowExternalImages]);
  const handleAcceptSlide = React19.useCallback(
    (di) => {
      if (!compareResult) {
        return;
      }
      const diff = compareResult.diffs[di];
      if (!diff || diff.status === "unchanged") {
        return;
      }
      setSlides((prev) => pptx.applyAcceptSlide(prev, diff));
      setIsDirty(true);
    },
    [compareResult, setSlides, setIsDirty]
  );
  const handleRejectSlide = React19.useCallback((_di) => {
  }, []);
  const handleAcceptAllSlides = React19.useCallback(() => {
    if (!compareResult) {
      return;
    }
    setSlides((prev) => pptx.applyAcceptAllSlides(prev, compareResult));
    setIsDirty(true);
  }, [compareResult, setSlides, setIsDirty]);
  const usedFontFamilies = React19.useMemo(() => pptx.collectUsedFonts(slides), [slides]);
  return {
    handleUpdateNotes,
    handleUpdateSlide,
    handleUpdateTransition,
    handleUpdatePresentationProperties,
    handleUpdateCoreProperties,
    handleUpdateAppProperties,
    handleUpdateCustomProperties,
    handleRestoreVersion,
    handleCompare,
    handleAcceptSlide,
    handleRejectSlide,
    handleAcceptAllSlides,
    isVersionHistoryOpen,
    setIsVersionHistoryOpen,
    isComparePanelOpen,
    setIsComparePanelOpen,
    compareResult,
    usedFontFamilies
  };
}
function useDialogCustomShows(input) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const {
    activeSlide,
    customShows,
    activeCustomShowId,
    setCustomShows,
    setActiveCustomShowId,
    history,
    setSlides
  } = input;
  const handleCommitCustomShows = (shows, clearedSlides) => {
    setCustomShows(shows);
    if (clearedSlides) {
      setSlides?.(clearedSlides);
    }
    setActiveCustomShowId(
      (current) => current !== null && shows.some((show) => show.id === current) ? current : null
    );
    history.markDirty();
  };
  const handleCreateCustomShow = async () => {
    const name = await pptx.promptNameDialog(
      t("pptx.customShows.newNameLabel"),
      t("pptx.customShows.newDefaultName"),
      { t }
    );
    const safeName = name?.trim() || `${t("pptx.customShows.newDefaultName")} ${customShows.length + 1}`;
    const id = pptx.generateCustomShowId(customShows);
    const initialSlideRIds = activeSlide?.rId && activeSlide.rId.length > 0 ? [activeSlide.rId] : [];
    setCustomShows((prev) => [...prev, { id, name: safeName, slideRIds: initialSlideRIds }]);
    setActiveCustomShowId(id);
    history.markDirty();
  };
  const handleRenameActiveCustomShow = async () => {
    if (!activeCustomShowId) {
      return;
    }
    const show = customShows.find((s) => s.id === activeCustomShowId);
    if (!show) {
      return;
    }
    const nextName = (await pptx.promptNameDialog(t("pptx.customShows.renamePrompt"), show.name, { t }))?.trim();
    if (!nextName) {
      return;
    }
    setCustomShows((prev) => prev.map((s) => s.id === show.id ? { ...s, name: nextName } : s));
    history.markDirty();
  };
  const handleDeleteActiveCustomShow = async () => {
    const showId = activeCustomShowId;
    if (!showId) {
      return;
    }
    const show = customShows.find((s) => s.id === showId);
    if (!show) {
      return;
    }
    if (!await pptx.confirmDeleteDialog(t("pptx.customShows.deleteConfirm", { name: show.name }), { t })) {
      return;
    }
    setCustomShows((prev) => prev.filter((s) => s.id !== showId));
    setActiveCustomShowId(null);
    history.markDirty();
  };
  const handleToggleCurrentSlideInActiveShow = () => {
    const showId = activeCustomShowId;
    const slideRId = activeSlide?.rId;
    if (!showId || !slideRId) {
      return;
    }
    setCustomShows(
      (prev) => prev.map((s) => {
        if (s.id !== showId) {
          return s;
        }
        const hasSlide = s.slideRIds.includes(slideRId);
        return {
          ...s,
          slideRIds: hasSlide ? s.slideRIds.filter((rid) => rid !== slideRId) : [...s.slideRIds, slideRId]
        };
      })
    );
    history.markDirty();
  };
  const isCurrentSlideInActiveShow = React19.useMemo(() => {
    if (!activeCustomShowId || !activeSlide?.rId) {
      return false;
    }
    const show = customShows.find((s) => s.id === activeCustomShowId);
    return show ? show.slideRIds.includes(activeSlide.rId) : false;
  }, [activeCustomShowId, activeSlide?.rId, customShows]);
  return {
    handleCommitCustomShows,
    handleCreateCustomShow,
    handleRenameActiveCustomShow,
    handleDeleteActiveCustomShow,
    handleToggleCurrentSlideInActiveShow,
    isCurrentSlideInActiveShow
  };
}
function viewportIsTouch() {
  if (typeof window === "undefined") {
    return false;
  }
  return "ontouchstart" in window || navigator.maxTouchPoints > 0;
}
function useViewerDialogs(input) {
  const {
    mode,
    slides,
    activeSlide,
    canvasSize,
    customShows,
    activeCustomShowId,
    setCustomShows,
    setSlides,
    setActiveCustomShowId,
    setGuides,
    setPresentationProperties,
    setAccessibilityIssues,
    setIsAccessibilityPanelOpen,
    setMode,
    setPreMasterMode,
    setActiveMasterIndex,
    setActiveLayoutIndex,
    setSelectedElementId,
    setSelectedElementIds,
    preMasterMode,
    signatures,
    isDirty,
    history,
    embeddedFontFamilies
  } = input;
  const [isSmartArtDialogOpen, setIsSmartArtDialogOpen] = React19.useState(false);
  const [isChartDialogOpen, setIsChartDialogOpen] = React19.useState(false);
  const [isEquationDialogOpen, setIsEquationDialogOpen] = React19.useState(false);
  const [isHyperlinkDialogOpen, setIsHyperlinkDialogOpen] = React19.useState(false);
  const [isPasswordDialogOpen, setIsPasswordDialogOpen] = React19.useState(false);
  const [isDocPropsDialogOpen, setIsDocPropsDialogOpen] = React19.useState(false);
  const [isFontEmbeddingOpen, setIsFontEmbeddingOpen] = React19.useState(false);
  const [isDigitalSigDialogOpen, setIsDigitalSigDialogOpen] = React19.useState(false);
  const [isSignatureStrippedDialogOpen, setIsSignatureStrippedDialogOpen] = React19.useState(false);
  const signatureStripAcknowledgedRef = React19.useRef(false);
  const [isSetUpSlideShowOpen, setIsSetUpSlideShowOpen] = React19.useState(false);
  const [isCustomShowsOpen, setIsCustomShowsOpen] = React19.useState(false);
  const [isBroadcastDialogOpen, setIsBroadcastDialogOpen] = React19.useState(false);
  const [isPasswordProtected, setIsPasswordProtected] = React19.useState(false);
  const [presentationPassword, setPresentationPassword] = React19.useState(null);
  const [editingEquationOmml, setEditingEquationOmml] = React19.useState(
    null
  );
  const embeddedFontKey = (embeddedFontFamilies ?? []).join("\0");
  const fontEmbedding = React19.useMemo(
    () => pptx.describeFontEmbedding(embeddedFontKey ? embeddedFontKey.split("\0") : []),
    [embeddedFontKey]
  );
  const [embedFontsEnabled, setEmbedFontsEnabled] = React19.useState(fontEmbedding.initialEnabled);
  const [embedFontsKey, setEmbedFontsKey] = React19.useState(embeddedFontKey);
  if (embeddedFontKey !== embedFontsKey) {
    setEmbedFontsKey(embeddedFontKey);
    setEmbedFontsEnabled(fontEmbedding.initialEnabled);
  }
  const [isNarrowViewport, setIsNarrowViewport] = React19.useState(
    () => typeof window !== "undefined" ? pptx.isMobileViewport(window.innerWidth, window.innerHeight, viewportIsTouch()) : false
  );
  React19.useEffect(() => {
    const handleWindow = () => setIsNarrowViewport(
      pptx.isMobileViewport(window.innerWidth, window.innerHeight, viewportIsTouch())
    );
    window.addEventListener("resize", handleWindow);
    return () => window.removeEventListener("resize", handleWindow);
  }, []);
  const signaturesPresent = React19.useMemo(
    () => pptx.signatureStatusView(signatures, void 0).present,
    [signatures]
  );
  React19.useEffect(() => {
    if (isDirty && signaturesPresent && !signatureStripAcknowledgedRef.current) {
      setIsSignatureStrippedDialogOpen(true);
    }
  }, [isDirty, signaturesPresent]);
  const handleEnterMasterView = React19.useCallback(() => {
    setPreMasterMode(mode === "master" ? "edit" : mode);
    setMode("master");
    setActiveMasterIndex(0);
    setActiveLayoutIndex(null);
    setSelectedElementId(null);
    setSelectedElementIds([]);
  }, [
    mode,
    setPreMasterMode,
    setMode,
    setActiveMasterIndex,
    setActiveLayoutIndex,
    setSelectedElementId,
    setSelectedElementIds
  ]);
  const handleCloseMasterView = React19.useCallback(() => {
    setMode(preMasterMode);
    setSelectedElementId(null);
    setSelectedElementIds([]);
  }, [preMasterMode, setMode, setSelectedElementId, setSelectedElementIds]);
  const handleSelectMaster = React19.useCallback(
    (index) => {
      setActiveMasterIndex(index);
      setActiveLayoutIndex(null);
      setSelectedElementId(null);
      setSelectedElementIds([]);
    },
    [setActiveMasterIndex, setActiveLayoutIndex, setSelectedElementId, setSelectedElementIds]
  );
  const handleSelectLayout = React19.useCallback(
    (masterIndex, layoutIndex) => {
      setActiveMasterIndex(masterIndex);
      setActiveLayoutIndex(layoutIndex);
      setSelectedElementId(null);
      setSelectedElementIds([]);
    },
    [setActiveMasterIndex, setActiveLayoutIndex, setSelectedElementId, setSelectedElementIds]
  );
  const handleAddGuide = (axis) => {
    const position = axis === "h" ? canvasSize.height / 2 : canvasSize.width / 2;
    setGuides((prev) => [
      ...prev,
      {
        id: `guide-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        axis,
        position
      }
    ]);
  };
  const customShowHandlers = useDialogCustomShows({
    activeSlide,
    customShows,
    activeCustomShowId,
    setCustomShows,
    setActiveCustomShowId,
    history,
    setSlides
  });
  const handleSaveSlideShowSettings = React19.useCallback(
    (props) => {
      setPresentationProperties(props);
      history.markDirty();
    },
    [setPresentationProperties, history]
  );
  const handleToggleSubtitles = React19.useCallback(() => {
    setPresentationProperties((prev) => ({
      ...prev,
      showSubtitles: !prev.showSubtitles
    }));
    history.markDirty();
  }, [setPresentationProperties, history]);
  const handleSetPassword = React19.useCallback((password) => {
    setPresentationPassword(password);
    setIsPasswordProtected(true);
  }, []);
  const handleRemovePassword = React19.useCallback(() => {
    setPresentationPassword(null);
    setIsPasswordProtected(false);
  }, []);
  const handleRunAccessibilityCheck = () => {
    const issues = [];
    slides.forEach((slide, si) => {
      for (const el of slide.elements) {
        if ((el.type === "image" || el.type === "picture") && !("altText" in el && el.altText)) {
          issues.push({
            slideIndex: si,
            elementId: el.id,
            severity: "warning",
            message: "Image missing alt text"
          });
        }
      }
    });
    if (issues.length > 0) {
      console.info(`[Accessibility] Found ${issues.length} issue(s):`, issues);
    }
    setAccessibilityIssues(issues);
    setIsAccessibilityPanelOpen(true);
  };
  return {
    isSmartArtDialogOpen,
    setIsSmartArtDialogOpen,
    isChartDialogOpen,
    setIsChartDialogOpen,
    isEquationDialogOpen,
    setIsEquationDialogOpen,
    isHyperlinkDialogOpen,
    setIsHyperlinkDialogOpen,
    isPasswordDialogOpen,
    setIsPasswordDialogOpen,
    isDocPropsDialogOpen,
    setIsDocPropsDialogOpen,
    isFontEmbeddingOpen,
    setIsFontEmbeddingOpen,
    isDigitalSigDialogOpen,
    setIsDigitalSigDialogOpen,
    isSignatureStrippedDialogOpen,
    setIsSignatureStrippedDialogOpen,
    isSetUpSlideShowOpen,
    setIsSetUpSlideShowOpen,
    isCustomShowsOpen,
    setIsCustomShowsOpen,
    isBroadcastDialogOpen,
    setIsBroadcastDialogOpen,
    isPasswordProtected,
    presentationPassword,
    editingEquationOmml,
    setEditingEquationOmml,
    embedFontsEnabled,
    setEmbedFontsEnabled,
    fontEmbedding,
    isNarrowViewport,
    handleEnterMasterView,
    handleCloseMasterView,
    handleSelectMaster,
    handleSelectLayout,
    handleAddGuide,
    ...customShowHandlers,
    handleSaveSlideShowSettings,
    handleToggleSubtitles,
    handleSetPassword,
    handleRemovePassword,
    handleRunAccessibilityCheck
  };
}
function computeGridSpacingPx(documentGridSpacing) {
  return pptx.computeGridSpacingPx(documentGridSpacing, chunkK5KZYY7I_js.GRID_SIZE);
}
function computeVisibleSlideIndexes(slides, activeCustomShowId, customShows, presentationProperties) {
  const activeShow = activeCustomShowId ? customShows.find((show) => show.id === activeCustomShowId) : void 0;
  const authoredRange = pptx.resolveAuthoredSlideRange(presentationProperties, slides.length);
  return pptx.resolveShowSlideIndexes(slides, activeShow, authoredRange);
}
function computeSlideSectionGroups(slides, sections) {
  return pptx.groupSlidesBySection(sections, slides).map((group) => ({
    id: group.section?.id ?? (sections.length > 0 ? chunkK5KZYY7I_js.UNGROUPED_SECTION_ID : chunkK5KZYY7I_js.DEFAULT_SECTION_GROUP_ID),
    label: group.section?.name ?? (sections.length > 0 ? "Ungrouped Slides" : "Slides"),
    slideIndexes: group.slideIndexes,
    ...group.section?.color !== void 0 ? { color: group.section.color } : {},
    ...group.section?.collapsed !== void 0 ? { defaultCollapsed: group.section.collapsed } : {}
  }));
}
function computeMasterPseudoSlide(mode, activeLayout, activeMaster) {
  if (mode !== "master" || !activeMaster) {
    return void 0;
  }
  const document2 = activeLayout ? { slideMasters: [{ ...activeMaster, layouts: [activeLayout] }] } : { slideMasters: [activeMaster] };
  return pptx.masterViewPseudoSlide(document2, {
    tab: "slides",
    masterIndex: 0,
    layoutIndex: activeLayout ? 0 : null
  });
}
function useDerivedSlideState(input) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const {
    slides,
    sections,
    customShows,
    activeCustomShowId,
    presentationProperties,
    mode,
    activeLayout,
    activeMaster,
    documentGridSpacing
  } = input;
  const gridSpacingPx = React19.useMemo(
    () => computeGridSpacingPx(documentGridSpacing),
    [documentGridSpacing]
  );
  const visibleSlideIndexes = React19.useMemo(
    () => computeVisibleSlideIndexes(slides, activeCustomShowId, customShows, presentationProperties),
    [slides, activeCustomShowId, customShows, presentationProperties]
  );
  const authoredRange = React19.useMemo(
    () => pptx.resolveAuthoredSlideRange(presentationProperties, slides.length),
    [presentationProperties, slides.length]
  );
  const slideSectionGroups = React19.useMemo(
    () => computeSlideSectionGroups(slides, sections).map((group) => {
      if (group.id === chunkK5KZYY7I_js.UNGROUPED_SECTION_ID && group.label === "Ungrouped Slides") {
        return { ...group, label: t("pptx.slides.ungroupedSlides") };
      }
      if (group.id === chunkK5KZYY7I_js.DEFAULT_SECTION_GROUP_ID && group.label === "Slides") {
        return { ...group, label: t("pptx.sections.slides") };
      }
      return group;
    }),
    [slides, sections, t]
  );
  const masterPseudoSlide = React19.useMemo(
    () => computeMasterPseudoSlide(mode, activeLayout, activeMaster),
    [mode, activeLayout, activeMaster]
  );
  return {
    gridSpacingPx,
    visibleSlideIndexes,
    slideSectionGroups,
    masterPseudoSlide,
    authoredRange
  };
}
function useAnnotationHandlers(input) {
  const {
    mode,
    presentation,
    annotations,
    history,
    setMode,
    setSlides,
    promptKeepInkAnnotations = true
  } = input;
  const [showKeepAnnotationsDialog, setShowKeepAnnotationsDialog] = React19.useState(false);
  const pendingModeAfterAnnotationsRef = React19.useRef("edit");
  const handleKeepAnnotations = React19.useCallback(() => {
    const annotationMap = annotations.allSlideAnnotations;
    if (annotationMap.size === 0) {
      setShowKeepAnnotationsDialog(false);
      setMode(pendingModeAfterAnnotationsRef.current);
      annotations.clearAllAnnotations();
      return;
    }
    setSlides((prev) => [...pptx.applyPresentationInk(prev, [...annotationMap.values()].flat())]);
    history.markDirty();
    annotations.clearAllAnnotations();
    setShowKeepAnnotationsDialog(false);
    setMode(pendingModeAfterAnnotationsRef.current);
  }, [annotations, setMode, setSlides, history]);
  const handleSetMode = React19.useCallback(
    (nextMode) => {
      if (mode === "present" && nextMode !== "present" && !pptx.mayLeaveSlideShow()) {
        return;
      }
      if (nextMode === "present") {
        presentation.enterPresentMode();
      } else if (mode === "present" && annotations.hasAnyAnnotations) {
        chunkK5KZYY7I_js.stopAllPersistentAudio();
        if (promptKeepInkAnnotations) {
          pendingModeAfterAnnotationsRef.current = nextMode;
          setShowKeepAnnotationsDialog(true);
        } else {
          annotations.clearAllAnnotations();
          setMode(nextMode);
        }
      } else {
        if (mode === "present") {
          chunkK5KZYY7I_js.stopAllPersistentAudio();
        }
        setMode(nextMode);
      }
    },
    [presentation, mode, annotations, promptKeepInkAnnotations, setMode]
  );
  const handleDiscardAnnotations = React19.useCallback(() => {
    annotations.clearAllAnnotations();
    setShowKeepAnnotationsDialog(false);
    setMode(pendingModeAfterAnnotationsRef.current);
  }, [annotations, setMode]);
  const handleEnterPresenterView = React19.useCallback(() => {
    presentation.enterPresenterView();
  }, [presentation]);
  const handleEnterRehearsalMode = React19.useCallback(() => {
    presentation.enterRehearsalMode();
  }, [presentation]);
  return {
    showKeepAnnotationsDialog,
    handleSetMode,
    handleKeepAnnotations,
    handleDiscardAnnotations,
    handleEnterPresenterView,
    handleEnterRehearsalMode
  };
}
function overlayPendingInlineEdit(document2, elementId, text, snapshot, transformText) {
  const rich = snapshot?.elementId === elementId && snapshot.text === text && snapshot.textSegments;
  const committedText = rich && transformText ? transformText(text) : text;
  if (rich && document2.masterViewTarget) {
    return {
      ...document2,
      ...pptx.overlayMasterViewInlineSnapshot(
        document2,
        document2.masterViewTarget,
        snapshot,
        committedText
      )
    };
  }
  if (rich) {
    const active = document2.slides[document2.activeSlideIndex];
    if (!active) {
      return document2;
    }
    if (document2.editTemplateMode) {
      const templates = document2.templateElementsBySlideId[active.id] ?? [];
      const elements2 = pptx.overlayInlineTextSnapshot(templates, snapshot, committedText);
      return elements2 === templates ? document2 : {
        ...document2,
        templateElementsBySlideId: {
          ...document2.templateElementsBySlideId,
          [active.id]: [...elements2]
        }
      };
    }
    const elements = pptx.overlayInlineTextSnapshot(active.elements, snapshot, committedText);
    return elements === active.elements ? document2 : {
      ...document2,
      slides: document2.slides.map(
        (slide, index) => index === document2.activeSlideIndex ? { ...slide, elements: [...elements] } : slide
      )
    };
  }
  return {
    ...document2,
    slides: document2.slides.map(
      (slide) => !elementId ? slide : {
        ...slide,
        elements: slide.elements.map(
          (element) => element.id === elementId && pptx$1.hasTextProperties(element) ? {
            ...element,
            text,
            textSegments: pptx.remapTextToSegments(
              text,
              element.textSegments,
              element.textStyle
            )
          } : element
        )
      }
    )
  };
}

// src/viewer/hooks/useSerialize.ts
function useSerialize(input) {
  const {
    slides,
    templateElementsBySlideId,
    activeSlideIndex,
    editTemplateMode,
    masterViewTarget,
    canvasSize,
    slideSizeEmu,
    firstSlideNumber,
    guides,
    headerFooter,
    presentationProperties,
    viewProperties,
    tableStyleMap,
    tableStylesDefaultId,
    tableStylesToDelete = [],
    customShows,
    sections,
    coreProperties,
    appProperties,
    customProperties,
    tagCollections,
    slideMasters,
    notesMaster,
    handoutMaster,
    handlerRef,
    heldDeckRef,
    inlineEditingElementIdRef,
    inlineEditingTextRef,
    inlineEditingSnapshotRef,
    inlineEditingReaderRef,
    transformCommittedText,
    password,
    embedFonts = true,
    purpose
  } = input;
  return React19.useCallback(
    async (format) => {
      const handler = handlerRef.current;
      if (!handler) {
        return null;
      }
      const pendingEditId = inlineEditingElementIdRef.current;
      const reader = inlineEditingReaderRef?.current;
      const read = reader?.elementId === pendingEditId ? reader.read() : void 0;
      if (read?.kind === "unsupported") {
        return null;
      }
      const pendingEditText = read?.snapshot.text ?? inlineEditingTextRef.current;
      const pendingSnapshot = read?.snapshot ?? inlineEditingSnapshotRef?.current;
      const heldDeck = heldDeckRef?.current;
      const pending = overlayPendingInlineEdit(
        {
          slides: heldDeck?.slides ?? slides,
          templateElementsBySlideId: heldDeck?.templateElementsBySlideId ?? templateElementsBySlideId,
          activeSlideIndex,
          editTemplateMode,
          masterViewTarget,
          slideMasters,
          notesMaster,
          handoutMaster
        },
        pendingEditId,
        pendingEditText,
        pendingSnapshot,
        transformCommittedText
      );
      const slidesWithGuides = pending.slides.map((slide, idx) => {
        if (idx !== activeSlideIndex) {
          return slide;
        }
        const pptxGuides = guides.map((g) => ({
          id: g.id,
          orientation: g.axis === "h" ? "horz" : "vert",
          positionEmu: pptx$1.guidePxToEmu(g.position)
        }));
        return {
          ...slide,
          guides: pptxGuides.length > 0 ? pptxGuides : void 0
        };
      });
      const slidesToSave = chunkK5KZYY7I_js.buildSaveSlides(slidesWithGuides, pending.templateElementsBySlideId);
      const saveOptions = pptx.buildDeckSaveOptions({
        // Without this the Slide Size card edited a viewer-only pixel value and
        // the saved `p:sldSz` never moved: passing `slideSize` is the only way a
        // slide-size edit reaches the file.
        slideSize: pptx.resolveSlideSizeSelection({ current: slideSizeEmu, canvas: canvasSize }).size,
        firstSlideNumber,
        headerFooter,
        presentationProperties,
        viewProperties,
        customShows,
        sections,
        coreProperties,
        appProperties,
        customProperties,
        tagCollections,
        slideMasters: [...pending.slideMasters],
        notesMaster: pending.notesMaster,
        handoutMaster: pending.handoutMaster,
        tableStyleMap,
        tableStylesDefaultId,
        tableStylesToDelete,
        embedFonts,
        ...format && { outputFormat: format }
      });
      return pptx.saveDeckWithPassword(handler, slidesToSave, saveOptions, { password, purpose });
    },
    [
      slides,
      templateElementsBySlideId,
      canvasSize,
      slideSizeEmu,
      firstSlideNumber,
      headerFooter,
      presentationProperties,
      viewProperties,
      tableStyleMap,
      tableStylesDefaultId,
      tableStylesToDelete,
      customShows,
      sections,
      coreProperties,
      appProperties,
      customProperties,
      tagCollections,
      slideMasters,
      notesMaster,
      handoutMaster,
      guides,
      activeSlideIndex,
      editTemplateMode,
      masterViewTarget,
      handlerRef,
      heldDeckRef,
      inlineEditingElementIdRef,
      inlineEditingTextRef,
      inlineEditingSnapshotRef,
      inlineEditingReaderRef,
      transformCommittedText,
      password,
      embedFonts,
      purpose
    ]
  );
}
function useRecoveryDetection(input) {
  const { filePath, fileName, loading, error, slideCount, autosaveAllowed = true } = input;
  const live = React19.useRef(input);
  live.current = input;
  const [controller] = React19.useState(
    () => pptx.createAutosaveRecoveryController({
      getStorage: () => live.current.storage,
      load: (bytes) => live.current.onRestore?.(bytes),
      onOffered: (record) => {
        live.current.onOffered?.(record);
        live.current.openVersionHistory?.();
      },
      probe: pptx.probeAutosaveRecovery,
      discardRecord: pptx.discardAutosaveRecovery
    })
  );
  const { prompt, discarding } = useController(controller);
  React19.useEffect(() => {
    controller.check({
      filePath,
      fileName,
      loading,
      error,
      slideCount,
      autosaveAllowed,
      dirty: input.dirty
    });
  }, [
    controller,
    filePath,
    fileName,
    loading,
    error,
    slideCount,
    autosaveAllowed,
    input.storage,
    input.dirty
  ]);
  return {
    prompt,
    discarding,
    restore: () => {
      void controller.restore().catch(() => {
      });
    },
    discard: () => {
      void controller.discard();
    }
  };
}
function usePresentationSetup(input) {
  const {
    mode,
    slides,
    templateElementsBySlideId,
    visibleSlideIndexes,
    canvasSize,
    themeColorMap,
    activeSlideIndex,
    containerRef,
    content,
    mediaDataUrls,
    linkedContent = false,
    presentationProperties,
    setMode,
    setActiveSlideIndex,
    setSlides,
    history,
    endWithBlackSlide = true,
    pixelateMosaicAnimation = false,
    promptKeepInkAnnotations = true,
    popupToolbarEnabled = true,
    onToggleSubtitles,
    customShows = [],
    activeCustomShowId = null,
    onSetActiveCustomShowId,
    onAddRunProgramNotice,
    presenterSession,
    onPresenterSessionError
  } = input;
  const actionSoundHandlerRef = React19.useRef(null);
  const linkedContentRef = React19.useRef(linkedContent);
  linkedContentRef.current = linkedContent;
  const exitModeHandlerRef = React19.useRef(null);
  const annotations = usePresentationAnnotations({
    isActive: mode === "present",
    activeSlideIndex,
    popupToolbarEnabled
  });
  const presentation = usePresentationMode({
    mode,
    slides,
    templateElementsBySlideId,
    visibleSlideIndexes,
    canvasSize,
    themeColorMap,
    pixelateMosaicAnimation,
    activeSlideIndex,
    containerRef,
    content,
    onSetMode: (nextMode) => {
      if (mode === "present" && nextMode !== "present" && !pptx.mayLeaveSlideShow()) {
        return;
      }
      if (mode === "present" && nextMode !== "present") {
        chunkK5KZYY7I_js.stopAllPersistentAudio();
        pptx.stopDeckSound();
        const exitHandler = exitModeHandlerRef.current;
        if (exitHandler) {
          exitHandler(nextMode);
          return;
        }
        if (annotations.hasAnyAnnotations && !promptKeepInkAnnotations) {
          annotations.clearAllAnnotations();
        }
      }
      setMode(nextMode);
    },
    onSetActiveSlideIndex: setActiveSlideIndex,
    // `p:sndAc/p:endSnd` ("Stop Previous Sound"): silences whatever transition
    // sound is currently looping. A one-off sound plays alongside it (it finishes
    // on its own in a few seconds either way), so only the loop case is stoppable
    // here - matching the common "Loop Until Next Sound... then Stop" pairing.
    onStopActionSound: () => pptx.stopDeckSound(),
    onPlayActionSound: (soundPath, options) => {
      const loop = options?.loop === true;
      pptx.playDeckSound(
        soundPath,
        { mediaUrls: mediaDataUrls, linkedContent: linkedContentRef.current },
        { loop, overlap: !loop }
      );
    },
    // PowerPoint's Ctrl+A "arrow" is the plain pointer, i.e. no active tool.
    onSetPointerTool: (tool) => annotations.selectPresentationTool(tool === "arrow" ? "none" : tool),
    onEraseAnnotations: () => annotations.clearAnnotations(),
    onToggleInkMarkup: () => annotations.setInkMarkupVisible(!annotations.inkMarkupVisible),
    onToggleToolbar: () => annotations.setToolbarVisible(!annotations.toolbarVisible),
    onToggleSubtitles,
    onSaveRehearsalTimings: (timings) => {
      setSlides((prev) => pptx.applyRehearsalTimings(prev, timings));
      history.markDirty();
    },
    loopContinuously: pptx.shouldLoopContinuously(presentationProperties),
    showWithAnimation: presentationProperties.showWithAnimation,
    useTimings: presentationProperties.advanceMode !== "manual",
    endWithBlackSlide,
    customShows,
    activeCustomShowId,
    onSetActiveCustomShowId,
    onAddRunProgramNotice,
    presenterSession,
    onPresenterSessionError
  });
  return {
    presentation,
    annotations,
    actionSoundHandlerRef,
    setExitModeHandler: (handler) => {
      exitModeHandlerRef.current = handler;
    }
  };
}
function useCanvasImagePaste(input) {
  const latest = React19.useRef(input);
  latest.current = input;
  const session = React19.useRef({});
  const { state, canEdit, mode } = input;
  const eligible = canEdit && mode === "edit" && !state.loading && !state.error && !state.editTemplateMode && !state.inlineEditingElementId && !state.tableEditorState?.isEditing && state.activeTool === "select" && !state.contextMenuState;
  const slideId = state.activeSlide?.id;
  const { loading, error } = state;
  const { width, height } = state.canvasSize;
  return React19.useMemo(
    () => ({
      getTarget: () => {
        if (!eligible || loading || error) {
          return null;
        }
        const current = latest.current;
        const value = current.state;
        if (!current.canEdit || current.mode !== "edit" || value.loading || value.error || value.editTemplateMode || value.inlineEditingElementId || value.tableEditorState?.isEditing || value.activeTool !== "select" || value.contextMenuState || !value.activeSlide || value.activeSlide.id !== slideId || value.canvasSize.width !== width || value.canvasSize.height !== height) {
          return null;
        }
        return {
          documentId: current.handlerRef?.current ?? session.current,
          slideId: value.activeSlide.id,
          canvasSize: value.canvasSize
        };
      },
      insertElement: (element) => latest.current.insertElement(element),
      insertTextBox: (element) => latest.current.insertElement(element)
    }),
    [loading, error, eligible, slideId, width, height]
  );
}
function formatPatchFor(element, format) {
  const updated = chunkK5KZYY7I_js.applyFormatToElement(element, format);
  const updates = {};
  if (pptx$1.hasShapeProperties(updated)) {
    updates.shapeStyle = updated.shapeStyle;
  }
  if (pptx$1.hasTextProperties(updated)) {
    updates.textStyle = updated.textStyle;
  }
  return updates;
}
function useFormatPainterEditing(input) {
  const {
    selectedElement,
    elementLookup,
    formatPainterActive,
    setFormatPainterActive,
    canvasHandlers,
    ops
  } = input;
  const copiedFormatRef = React19.useRef(null);
  const prevFormatPainterRef = React19.useRef(false);
  React19.useEffect(() => {
    if (formatPainterActive && !prevFormatPainterRef.current && selectedElement) {
      copiedFormatRef.current = chunkK5KZYY7I_js.copyFormatFromElement(selectedElement);
    } else if (!formatPainterActive) {
      copiedFormatRef.current = null;
    }
    prevFormatPainterRef.current = formatPainterActive;
  }, [formatPainterActive, selectedElement]);
  const copyFormatFromSelection = React19.useCallback(() => {
    if (selectedElement) {
      setFormatPainterActive(true);
    }
  }, [selectedElement, setFormatPainterActive]);
  const pasteFormatToSelection = React19.useCallback(
    (targetIds) => {
      const format = copiedFormatRef.current;
      if (!format) {
        return;
      }
      for (const id of targetIds) {
        const element = elementLookup.get(id);
        if (element) {
          ops.updateElementById(id, formatPatchFor(element, format));
        }
      }
      copiedFormatRef.current = null;
      setFormatPainterActive(false);
    },
    [elementLookup, ops, setFormatPainterActive]
  );
  useIsomorphicLayoutEffect(() => {
    if (!formatPainterActive) {
      return;
    }
    const onKey = (e) => {
      if (e.key === "Escape") {
        setFormatPainterActive(false);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [formatPainterActive, setFormatPainterActive]);
  const wrappedCanvasHandlers = React19.useMemo(
    () => ({
      ...canvasHandlers,
      handleElementClick: (elementId, e) => {
        if (formatPainterActive && copiedFormatRef.current) {
          e.stopPropagation();
          const element = elementLookup.get(elementId);
          if (element) {
            ops.updateElementById(elementId, formatPatchFor(element, copiedFormatRef.current));
          }
          copiedFormatRef.current = null;
          setFormatPainterActive(false);
          ops.applySelection(elementId);
          return;
        }
        canvasHandlers.handleElementClick(elementId, e);
      },
      handleCanvasMouseDown: (e) => {
        if (formatPainterActive) {
          setFormatPainterActive(false);
          return;
        }
        canvasHandlers.handleCanvasMouseDown(e);
      }
    }),
    [canvasHandlers, ops, formatPainterActive, setFormatPainterActive, elementLookup]
  );
  return {
    canvasHandlers: wrappedCanvasHandlers,
    copyFormatFromSelection,
    pasteFormatToSelection
  };
}
function createInlineRichTextPasteOptions(get) {
  return {
    getEditingElement: () => {
      const id = get().inlineEditingElementIdRef.current;
      return id ? get().elementLookup.get(id) ?? null : null;
    },
    // The editor's blur has just queued the commit of anything typed before the paste. Render
    // it now, so the history tracker records the typing as its own step (as the other
    // bindings and PowerPoint do) instead of folding it into the paste's step.
    cancelEdit: () => reactDom.flushSync(() => {
      if (get().inlineEditingElementIdRef.current !== null) {
        get().setInlineEditingElementId(null);
        get().setInlineEditingText("");
      }
    }),
    updateElement: (elementId, patch) => get().updateElementById(elementId, patch),
    enterEdit: (elementId) => {
      const element = get().elementLookup.get(elementId);
      if (!element || !pptx$1.hasTextProperties(element)) {
        return;
      }
      get().setInlineEditingElementId(elementId);
      get().setInlineEditingText(element.text ?? "");
    }
  };
}
function useInlineRichTextPaste(input) {
  const latest = React19.useRef(input);
  latest.current = input;
  return React19.useMemo(() => createInlineRichTextPasteOptions(() => latest.current), []);
}
function findMountedElementNode(elementId) {
  return document.querySelector(
    `${pptx.elementIdSelector(elementId)}[data-pptx-element="true"]`
  );
}
async function rasterizePastedNode(elementId) {
  const node = findMountedElementNode(elementId);
  if (!node) {
    return null;
  }
  return renderElementToRasterDataUrl(node, 2);
}
function usePasteSpecial(input) {
  const { clipboardPayload, editTemplateMode, ops, markDirty } = input;
  const [isPasteSpecialDialogOpen, setIsPasteSpecialDialogOpen] = React19.useState(false);
  const [pasteOptionsToolbar, setPasteOptionsToolbar] = React19.useState(
    null
  );
  const openPasteSpecialDialog = React19.useCallback(() => {
    if (clipboardPayload) {
      setIsPasteSpecialDialogOpen(true);
    }
  }, [clipboardPayload]);
  const closePasteSpecialDialog = React19.useCallback(() => setIsPasteSpecialDialogOpen(false), []);
  const dismissPasteOptionsToolbar = React19.useCallback(() => setPasteOptionsToolbar(null), []);
  const notePastedElement = React19.useCallback((element) => {
    setPasteOptionsToolbar({ elementId: element.id, sourceClone: element });
  }, []);
  const replacePastedElement = React19.useCallback(
    (elementId, next) => {
      ops.updateActiveElements((els) => els.map((el) => el.id === elementId ? next : el));
      markDirty();
    },
    [ops, markDirty]
  );
  const pasteWithFormat = React19.useCallback(
    async (format) => {
      if (!clipboardPayload) {
        return;
      }
      setIsPasteSpecialDialogOpen(false);
      const sourceClone = pptx.cloneElementForPaste(clipboardPayload.element, {
        intoTemplate: editTemplateMode
      });
      const initial = format === "picture" ? sourceClone : pptx.applyPasteSpecialFormat(sourceClone, format);
      ops.updateActiveElements((els) => [...els, initial]);
      ops.applySelection(initial.id);
      markDirty();
      setPasteOptionsToolbar({ elementId: initial.id, sourceClone });
      if (format === "picture") {
        await new Promise((resolve) => {
          requestAnimationFrame(() => resolve());
        });
        const dataUrl = await rasterizePastedNode(initial.id);
        if (dataUrl) {
          replacePastedElement(initial.id, pptx.buildRasterPictureElement(sourceClone, dataUrl));
        }
      }
    },
    [clipboardPayload, editTemplateMode, ops, markDirty, replacePastedElement]
  );
  const reformatPastedElement = React19.useCallback(
    async (format) => {
      const toolbar = pasteOptionsToolbar;
      if (!toolbar) {
        return;
      }
      if (format === "picture") {
        const dataUrl = await rasterizePastedNode(toolbar.elementId);
        if (dataUrl) {
          replacePastedElement(
            toolbar.elementId,
            pptx.buildRasterPictureElement(toolbar.sourceClone, dataUrl)
          );
        }
        return;
      }
      replacePastedElement(toolbar.elementId, pptx.applyPasteSpecialFormat(toolbar.sourceClone, format));
    },
    [pasteOptionsToolbar, replacePastedElement]
  );
  return {
    isPasteSpecialDialogOpen,
    openPasteSpecialDialog,
    closePasteSpecialDialog,
    pasteWithFormat,
    pasteOptionsToolbar,
    notePastedElement,
    reformatPastedElement,
    dismissPasteOptionsToolbar
  };
}
function useTableCellsPaste(input) {
  const latest = React19.useRef(input);
  latest.current = input;
  React19.useEffect(() => {
    if (typeof document === "undefined") {
      return;
    }
    return pptx.attachTableCellsPaste(
      document,
      () => {
        const { selectedElement: element, tableEditorState: ts } = latest.current;
        if (element?.type !== "table" || !ts || ts.isEditing) {
          return void 0;
        }
        const cells = ts.selectedCells?.length ? ts.selectedCells : [{ row: ts.rowIndex, col: ts.columnIndex }];
        return { element, cells };
      },
      (next) => {
        latest.current.updateElementById(next.id, {
          tableData: next.tableData,
          ...next.rawXml ? { rawXml: next.rawXml } : {}
        });
        latest.current.markDirty();
      }
    );
  }, []);
}

// src/viewer/hooks/useEditorOperations.ts
function useEditorOperations(input) {
  const {
    state,
    history,
    zoom,
    mode,
    canEdit,
    slides,
    activeSlide,
    activeSlideIndex,
    selectedElement,
    selectedElementId,
    selectedElementIds,
    canvasSize,
    dialogs,
    presentation,
    userName,
    handlerRef,
    transformCommittedText,
    keyboard,
    listConversionScope
  } = input;
  const masterView = React19.useMemo(
    () => ({
      target: mode === "master" ? {
        tab: state.masterViewTab,
        masterIndex: state.activeMasterIndex,
        layoutIndex: state.activeLayoutIndex
      } : null,
      slideMasters: state.slideMasters,
      notesMaster: state.notesMaster,
      handoutMaster: state.handoutMaster,
      setSlideMasters: state.setSlideMasters,
      setNotesMaster: state.setNotesMaster,
      setHandoutMaster: state.setHandoutMaster
    }),
    [
      mode,
      state.masterViewTab,
      state.activeMasterIndex,
      state.activeLayoutIndex,
      state.slideMasters,
      state.notesMaster,
      state.handoutMaster,
      state.setSlideMasters,
      state.setNotesMaster,
      state.setHandoutMaster
    ]
  );
  const ops = useElementOperations({
    activeSlide,
    activeSlideIndex,
    selectedElement,
    selectedElementId,
    editTemplateMode: state.editTemplateMode,
    templateElements: state.templateElements,
    masterView,
    history,
    setSlides: state.setSlides,
    setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
    setSelectedElementId: state.setSelectedElementId,
    setSelectedElementIds: state.setSelectedElementIds,
    setInlineEditingElementId: state.setInlineEditingElementId,
    setContextMenuState: state.setContextMenuState,
    inlineEditingElementId: state.inlineEditingElementId,
    inlineEditingText: state.inlineEditingText,
    inlineEditingSnapshotRef: state.inlineEditingSnapshotRef,
    listConversionScope
  });
  const sectionOps = useSectionOperations({
    sections: state.sections,
    setSections: state.setSections,
    slides,
    setSlides: state.setSlides,
    markDirty: history.markDirty
  });
  const findReplace = useFindReplace({
    slides,
    mode,
    onShowMatch: state.showSlideSelection,
    onUpdateSlides: ops.updateSlides,
    onMarkDirty: history.markDirty,
    keyboard
  });
  const comments = useComments({
    slides,
    activeSlideIndex,
    canEdit,
    userName,
    selectedElementId: state.selectedElementId,
    onUpdateSlides: ops.updateSlides,
    onMarkDirty: history.markDirty
  });
  const canvasHandlers = useCanvasInteractions({
    mode,
    canEdit,
    canvasSize,
    selectedElementId,
    selectedElementIds,
    selectedElementIdSet: state.selectedElementIdSet,
    inlineEditingElementId: state.inlineEditingElementId,
    effectiveSelectedIds: state.effectiveSelectedIds,
    elementLookup: state.elementLookup,
    slideElements: activeSlide?.elements,
    activeTool: state.activeTool,
    editTemplateMode: state.editTemplateMode,
    editorScale: zoom.editorScale,
    canvasStageRef: zoom.canvasStageRef,
    dragStateRef: state.dragStateRef,
    resizeStateRef: state.resizeStateRef,
    shapeAdjustmentDragStateRef: state.shapeAdjustmentDragStateRef,
    marqueeStateRef: state.marqueeStateRef,
    justInteractedRef: state.justInteractedRef,
    gestureRef: state.gestureControllerRef,
    setInlineEditingElementId: state.setInlineEditingElementId,
    setInlineEditingText: state.setInlineEditingText,
    setContextMenuState: state.setContextMenuState,
    setCanvasContextMenuState: state.setCanvasContextMenuState,
    setMarqueeSelectionState: state.setMarqueeSelectionState,
    setSnapLines: state.setSnapLines,
    inlineEditingText: state.inlineEditingText,
    inlineEditingSnapshotRef: state.inlineEditingSnapshotRef,
    ops,
    inlineEditingTextRef: state.inlineEditingTextRef,
    inlineEditingReaderRef: state.inlineEditingReaderRef,
    history,
    presentationHandleAction: presentation.handlePresentationAction,
    setEditingEquationOmml: dialogs.setEditingEquationOmml,
    setIsEquationDialogOpen: dialogs.setIsEquationDialogOpen,
    setPointerCommitNonce: state.setPointerCommitNonce,
    transformCommittedText
  });
  const insertHandlers = useInsertElements({
    activeSlide,
    activeSlideIndex,
    canvasSize,
    newShapeType: state.newShapeType,
    selectedElements: state.selectedElements,
    ops,
    history,
    enterInlineEdit: (id) => {
      state.setInlineEditingElementId(id);
      state.setInlineEditingText("");
    }
  });
  const canvasImagePaste = useCanvasImagePaste({
    state,
    mode,
    canEdit,
    handlerRef,
    insertElement: insertHandlers.addElement
  });
  const richTextPaste = useInlineRichTextPaste({
    elementLookup: state.elementLookup,
    inlineEditingElementIdRef: state.inlineEditingElementIdRef,
    setInlineEditingElementId: state.setInlineEditingElementId,
    setInlineEditingText: state.setInlineEditingText,
    updateElementById: ops.updateElementById
  });
  const imagePaste = React19.useMemo(
    () => ({ ...canvasImagePaste, richText: richTextPaste }),
    [canvasImagePaste, richTextPaste]
  );
  const handleEditTextFromContextMenu = React19.useCallback(
    (elementId) => {
      canvasHandlers.handleElementDoubleClick(elementId, {});
    },
    [canvasHandlers]
  );
  const handleSaveElementAsPicture = React19.useCallback(
    (elementId) => {
      const node = document.querySelector(
        `${pptx.elementIdSelector(elementId)}[data-pptx-element="true"]`
      );
      if (!node) {
        return;
      }
      void (async () => {
        const result = await renderElementToRaster(node, 2);
        const blob = await pptx.rasterResultToPngBlob(result);
        const el = state.elementLookup.get(elementId);
        pptx.downloadBlob(blob, pptx.elementPictureFilename(el?.name, "Picture"));
      })();
    },
    [state.elementLookup]
  );
  const pasteSpecial = usePasteSpecial({
    clipboardPayload: state.clipboardPayload,
    editTemplateMode: state.editTemplateMode,
    ops,
    markDirty: history.markDirty
  });
  const manipulation = useElementManipulation({
    activeSlide,
    activeSlideIndex,
    selectedElement,
    effectiveSelectedIds: state.effectiveSelectedIds,
    selectedElements: state.selectedElements,
    selectedElementIdSet: state.selectedElementIdSet,
    elementLookup: state.elementLookup,
    editTemplateMode: state.editTemplateMode,
    canvasSize,
    clipboardPayload: state.clipboardPayload,
    setClipboardPayload: state.setClipboardPayload,
    setSelectedElementIds: state.setSelectedElementIds,
    setIsInspectorPaneOpen: state.setIsInspectorPaneOpen,
    setSidebarPanelMode: state.setSidebarPanelMode,
    formatPane: state.formatPane,
    ops,
    history,
    onOpenHyperlinkDialog: () => dialogs.setIsHyperlinkDialogOpen(true),
    onEditText: handleEditTextFromContextMenu,
    onEditPoints: (elementId) => {
      if (pptx.canEditElementPoints(state.elementLookup.get(elementId))) {
        state.setEditPointsElementId(elementId);
      }
    },
    onSaveElementAsPicture: handleSaveElementAsPicture,
    onPasted: pasteSpecial.notePastedElement
  });
  const slideOps = useSlideManagement({
    slides,
    activeSlideIndex,
    setActiveSlideIndex: state.setActiveSlideIndex,
    ops,
    history,
    handlerRef,
    canvasSize,
    theme: state.theme,
    setTemplateElementsBySlideId: state.setTemplateElementsBySlideId
  });
  const tableOps = useTableOperations({
    selectedElement,
    elementLookup: state.elementLookup,
    tableEditorState: state.tableEditorState,
    setTableEditorState: state.setTableEditorState,
    ops,
    history,
    transformCommittedText
  });
  useTableCellsPaste({
    selectedElement,
    tableEditorState: state.tableEditorState,
    updateElementById: ops.updateElementById,
    markDirty: history.markDirty
  });
  const combinedUpdateTextStyle = React19.useCallback(
    (updates) => {
      if (selectedElement?.type === "table") {
        tableOps.handleUpdateCellTextStyle(updates);
        return;
      }
      ops.updateSelectedTextStyle(updates);
    },
    [selectedElement, tableOps, ops]
  );
  const combinedUpdateTextCase = React19.useCallback(
    (caseMode) => {
      if (selectedElement?.type === "table") {
        tableOps.handleTransformCellTextCase(caseMode);
        return;
      }
      ops.updateSelectedTextCase(caseMode);
    },
    [selectedElement, tableOps, ops]
  );
  const combinedOps = React19.useMemo(
    () => ({
      ...ops,
      updateSelectedTextStyle: combinedUpdateTextStyle,
      updateSelectedTextCase: combinedUpdateTextCase
    }),
    [ops, combinedUpdateTextStyle, combinedUpdateTextCase]
  );
  const { formatPainterActive, setFormatPainterActive, elementLookup } = state;
  const {
    canvasHandlers: formatPainterCanvasHandlers,
    copyFormatFromSelection,
    pasteFormatToSelection
  } = useFormatPainterEditing({
    selectedElement,
    elementLookup,
    formatPainterActive,
    setFormatPainterActive,
    canvasHandlers,
    ops
  });
  return {
    ops: combinedOps,
    sectionOps,
    findReplace,
    comments,
    canvasHandlers: formatPainterCanvasHandlers,
    insertHandlers: { ...insertHandlers, imagePaste },
    manipulation,
    pasteSpecial,
    slideOps,
    tableOps,
    copyFormatFromSelection,
    pasteFormatToSelection
  };
}

// src/viewer/hooks/useIOHandlers.ts
function useIOHandlers(input) {
  const {
    state,
    slides,
    activeSlideIndex,
    canvasSize,
    filePath,
    storage,
    onSaveError,
    history,
    ops,
    zoom,
    handlerRef,
    serializeSlides,
    setContent,
    onPropertiesChange,
    onNotesUpdate,
    allowExternalImages,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings,
    pdfExportContainerRef,
    notifyPdfExport,
    dismissPdfExportNotice,
    onPdfExportReport,
    hostFonts
  } = input;
  const exportHandlers = useExportHandlers({
    slides,
    templateElementsBySlideId: state.templateElementsBySlideId,
    activeSlide: slides[activeSlideIndex],
    activeSlideIndex,
    filePath,
    storage,
    onSaveError,
    canvasStageRef: zoom.canvasStageRef,
    setActiveSlideIndex: state.setActiveSlideIndex,
    serializeSlides,
    headerFooter: state.headerFooter,
    presentationProperties: state.presentationProperties,
    customShows: state.customShows,
    sections: state.sections,
    coreProperties: state.coreProperties,
    appProperties: state.appProperties,
    customProperties: state.customProperties,
    tagCollections: state.tagCollections,
    notesMaster: state.notesMaster,
    notesCanvasSize: state.notesCanvasSize,
    handoutMaster: state.handoutMaster,
    theme: state.theme,
    canvasSize,
    slideSizeEmu: state.slideSizeEmu,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings,
    pdfExportContainerRef,
    notifyPdfExport,
    dismissPdfExportNotice,
    onPdfExportReport,
    hostFonts
  });
  const printHandlers = usePrintHandlers({
    slides,
    activeSlideIndex,
    canvasStageRef: zoom.canvasStageRef,
    setActiveSlideIndex: state.setActiveSlideIndex,
    canvasSize,
    templateElementsBySlideId: state.templateElementsBySlideId,
    handoutMaster: state.handoutMaster
  });
  const themeHandlers = useThemeHandlers({
    handlerRef,
    setTheme: state.setTheme,
    setSlideMasters: state.setSlideMasters,
    slideMasters: state.slideMasters,
    themeOptions: state.themeOptions,
    history,
    slides,
    setSlides: state.setSlides,
    templateElementsBySlideId: state.templateElementsBySlideId,
    setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
    theme: state.theme,
    bumpHistory: () => state.setPointerCommitNonce((n) => n + 1)
  });
  const propertyHandlers = usePropertyHandlers({
    slides,
    activeSlideIndex,
    canvasSize,
    setContent,
    setPresentationProperties: state.setPresentationProperties,
    setCoreProperties: state.setCoreProperties,
    setAppProperties: state.setAppProperties,
    setCustomProperties: state.setCustomProperties,
    setSlides: state.setSlides,
    setIsDirty: state.setIsDirty,
    ops,
    history,
    onPropertiesChange,
    onNotesUpdate,
    allowExternalImages
  });
  return { exportHandlers, printHandlers, themeHandlers, propertyHandlers };
}
function useContentLifecycle(input) {
  const {
    content,
    filePath,
    autosaveEnabled = true,
    autosaveIntervalMs,
    storage,
    embedFonts = true,
    slides,
    state,
    history,
    ops,
    actionSoundHandlerRef,
    setIsEncryptedDialogOpen,
    password,
    onContentApplied,
    allowExternalImages,
    initialSlide,
    googleFonts,
    hostFonts,
    limits,
    setReadOnlyRecommendation,
    setModifyVerifier,
    setCompatToasts
  } = input;
  const { handlerRef } = useLoadContent({
    content,
    previewRoot: state.containerRef,
    clearSelection: ops.clearSelection,
    history,
    setSlides: state.setSlides,
    setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
    mediaDataUrls: state.mediaDataUrls,
    setCanvasSize: state.setCanvasSize,
    setSlideSizeEmu: state.setSlideSizeEmu,
    setHeaderFooter: state.setHeaderFooter,
    setFirstSlideNumber: state.setFirstSlideNumber,
    setLayoutOptions: state.setLayoutOptions,
    setSlideMasters: state.setSlideMasters,
    setModernCommentAuthors: state.setModernCommentAuthors,
    setRecentColors: state.setRecentColors,
    setTheme: state.setTheme,
    setTableStyleMap: state.setTableStyleMap,
    setTableStylesDefaultId: state.setTableStylesDefaultId,
    setTableStylesToDelete: state.setTableStylesToDelete,
    setThemeOptions: state.setThemeOptions,
    setCustomShows: state.setCustomShows,
    setActiveCustomShowId: state.setActiveCustomShowId,
    setSections: state.setSections,
    setPresentationProperties: state.setPresentationProperties,
    setViewProperties: state.setViewProperties,
    setNotesMaster: state.setNotesMaster,
    setHandoutMaster: state.setHandoutMaster,
    setNotesCanvasSize: state.setNotesCanvasSize,
    setCustomProperties: state.setCustomProperties,
    setTagCollections: state.setTagCollections,
    setCoreProperties: state.setCoreProperties,
    setAppProperties: state.setAppProperties,
    setEmbeddedFonts: state.setEmbeddedFonts,
    setActiveSlideIndex: state.setActiveSlideIndex,
    setHasMacros: state.setHasMacros,
    setSignatures: state.setSignatures,
    setGuides: state.setGuides,
    setReadOnlyRecommendation,
    setModifyVerifier,
    setCompatToasts,
    setLoading: state.setLoading,
    setFontProgress: state.setFontProgress,
    googleFonts,
    hostFonts,
    setError: state.setError,
    setIsDirty: state.setIsDirty,
    setIsEncrypted: setIsEncryptedDialogOpen,
    onContentApplied,
    allowExternalImages,
    initialSlide,
    limits
  });
  React19.useEffect(() => {
    actionSoundHandlerRef.current = handlerRef.current;
  }, [handlerRef, actionSoundHandlerRef, state.loading]);
  useFontInjection({ embeddedFonts: state.embeddedFonts, slides, googleFonts });
  const serializeInput = {
    slides,
    templateElementsBySlideId: state.templateElementsBySlideId,
    activeSlideIndex: state.activeSlideIndex,
    editTemplateMode: state.editTemplateMode,
    masterViewTarget: state.mode === "master" ? {
      tab: state.masterViewTab,
      masterIndex: state.activeMasterIndex,
      layoutIndex: state.activeLayoutIndex
    } : null,
    canvasSize: state.canvasSize,
    slideSizeEmu: state.slideSizeEmu,
    firstSlideNumber: state.firstSlideNumber,
    guides: state.guides,
    headerFooter: state.headerFooter,
    presentationProperties: state.presentationProperties,
    viewProperties: state.viewProperties,
    tableStyleMap: state.tableStyleMap,
    tableStylesDefaultId: state.tableStylesDefaultId,
    tableStylesToDelete: state.tableStylesToDelete,
    customShows: state.customShows,
    sections: state.sections,
    coreProperties: state.coreProperties,
    appProperties: state.appProperties,
    customProperties: state.customProperties,
    tagCollections: state.tagCollections,
    slideMasters: state.slideMasters,
    notesMaster: state.notesMaster,
    handoutMaster: state.handoutMaster,
    handlerRef,
    heldDeckRef: state.deckStyleHeldRef,
    inlineEditingElementIdRef: state.inlineEditingElementIdRef,
    inlineEditingTextRef: state.inlineEditingTextRef,
    inlineEditingSnapshotRef: state.inlineEditingSnapshotRef,
    inlineEditingReaderRef: state.inlineEditingReaderRef,
    transformCommittedText: input.transformCommittedText,
    password,
    embedFonts
  };
  const serializeSlides = useSerialize(serializeInput);
  const serializeForRecovery = useSerialize({ ...serializeInput, purpose: "recovery-snapshot" });
  const getChangeSources = () => [
    slides,
    pptx.presentationVbaRevision(handlerRef.current),
    state.templateElementsBySlideId,
    state.guides,
    state.headerFooter,
    state.presentationProperties,
    state.customShows,
    state.sections,
    state.coreProperties,
    state.appProperties,
    state.customProperties,
    state.tagCollections,
    state.notesMaster,
    state.handoutMaster,
    state.embeddedFonts,
    embedFonts,
    password,
    state.inlineEditingElementIdRef.current,
    state.inlineEditingTextRef.current,
    state.inlineEditingSnapshotRef.current
  ];
  const { autosaveStatus } = useAutosave({
    isDirty: state.isDirty,
    filePath,
    storage,
    serializeSlides: serializeForRecovery,
    enabled: autosaveEnabled,
    ...autosaveIntervalMs === void 0 ? {} : { intervalMs: autosaveIntervalMs },
    onSaved: input.onAutosave,
    inlineDraftSinkRef: state.autosaveDraftSinkRef,
    getInlineEditingId: () => state.inlineEditingElementIdRef.current,
    getChangeSources
  });
  return { handlerRef, serializeSlides, serializeForRecovery, autosaveStatus, getChangeSources };
}
function useKeyboardShortcuts(input) {
  const inputRef = React19.useRef(input);
  inputRef.current = input;
  const handleKeyDown = React19.useCallback((e) => {
    const current = inputRef.current;
    pptx.dispatchEditorKey(
      e,
      {
        canEdit: current.canEdit,
        ...current.canPaste === void 0 ? {} : { canPaste: current.canPaste },
        // The Slide Master view is an editing surface, not a viewing one, so
        // only the other modes count as "not editing" for the editor keymap.
        isPresenting: current.mode !== "edit" && current.mode !== "master",
        // F5 is only inert while the show itself runs: a read-only viewer can
        // still start a show (it has a "From Beginning" button too).
        isShowRunning: current.mode === "present",
        canStartShow: !current.customization || pptx.isFeatureEnabled(current.customization, "presentMode"),
        hasSelection: current.hasSelection,
        isEditingText: Boolean(
          current.inlineEditingElementId || current.tableEditorState?.isEditing
        ),
        isDrawing: current.activeTool !== "select",
        keyboard: current.customization?.keyboard
      },
      toEditorKeyHandlers(current)
    );
  }, []);
  React19.useEffect(() => {
    window.addEventListener("keydown", handleKeyDown);
    return () => {
      window.removeEventListener("keydown", handleKeyDown);
    };
  }, [handleKeyDown]);
}
function toEditorKeyHandlers(current) {
  return {
    startShowFromBeginning: current.onStartShowFromBeginning,
    startShowFromCurrent: current.onStartShowFromCurrent,
    escape: current.onEscape,
    delete: current.onDelete,
    undo: current.onUndo,
    redo: current.onRedo,
    copy: current.onCopy,
    cut: current.onCut,
    paste: current.onPaste,
    duplicate: current.onDuplicate,
    selectAll: current.onSelectAll,
    group: current.onGroup,
    ungroup: current.onUngroup,
    toggleShortcuts: current.onToggleShortcuts,
    find: current.onFind,
    nudge: current.onNudge,
    prevSlide: current.onPrevSlide,
    nextSlide: current.onNextSlide,
    alignLeft: current.onAlignLeft,
    alignCenter: current.onAlignCenter,
    alignRight: current.onAlignRight,
    alignJustify: current.onAlignJustify,
    increaseFontSize: current.onIncreaseFontSize,
    decreaseFontSize: current.onDecreaseFontSize,
    copyFormat: current.onCopyFormat,
    pasteFormat: current.onPasteFormat,
    newSlide: current.onNewSlide,
    hyperlink: current.onHyperlink,
    findReplace: current.onFindReplace,
    clearFormatting: current.onClearFormatting,
    cycleSelectionNext: current.onCycleSelectionNext,
    cycleSelectionPrev: current.onCycleSelectionPrev,
    editText: current.onEditText,
    pasteSpecial: current.onPasteSpecial
  };
}
var CLEAR_FORMATTING_PATCH = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  highlightColor: void 0
};
function useKeyboardShortcutWiring(input) {
  const {
    state,
    mode,
    canEdit,
    slides,
    activeSlide,
    ops,
    manipulation,
    history,
    onEnterPresentModeFromBeginning,
    onSetMode,
    handleAddSlide,
    onOpenHyperlinkDialog,
    copyFormatFromSelection,
    pasteFormatToSelection,
    onPasteSpecial,
    customization
  } = input;
  useKeyboardShortcuts({
    customization,
    containerRef: state.containerRef,
    mode,
    canEdit,
    inlineEditingElementId: state.inlineEditingElementId,
    canPaste: Boolean(state.clipboardPayload && activeSlide),
    tableEditorState: state.tableEditorState,
    activeTool: state.activeTool,
    hasSelection: state.effectiveSelectedIds.length > 0,
    effectiveSelectedIds: state.effectiveSelectedIds,
    onDelete: manipulation.handleDelete,
    onCopy: manipulation.handleCopy,
    onCut: manipulation.handleCut,
    onPaste: manipulation.handlePaste,
    onDuplicate: manipulation.handleDuplicate,
    onUndo: history.handleUndo,
    onRedo: history.handleRedo,
    onSelectAll: () => {
      if (!activeSlide) {
        return;
      }
      const allIds = activeSlide.elements.map((el) => el.id);
      if (allIds.length > 0) {
        ops.applySelection(allIds[0], allIds);
      }
    },
    onGroup: manipulation.handleGroupElements,
    onUngroup: manipulation.handleUngroupElement,
    onToggleShortcuts: () => state.setIsShortcutHelpOpen((prev) => !prev),
    onEscape: () => {
      if (state.isShortcutHelpOpen) {
        state.setIsShortcutHelpOpen(false);
      } else if (state.inlineEditingElementId) {
        state.setInlineEditingElementId(null);
        state.setInlineEditingText("");
      } else if (state.contextMenuState) {
        state.setContextMenuState(null);
      } else if (state.tableEditorState) {
        state.setTableEditorState(null);
      } else {
        const parent = activeSlide && state.selectedElementId ? pptx.parentSelection(activeSlide.elements, state.selectedElementId) : null;
        if (parent) {
          ops.applySelection(parent);
        } else {
          ops.clearSelection();
        }
      }
    },
    onNudge: (dx, dy) => {
      const ids = state.effectiveSelectedIds;
      if (!ids.length) {
        return;
      }
      for (const id of ids) {
        const el = state.elementLookup.get(id);
        if (el) {
          ops.updateElementById(id, {
            x: el.x + dx,
            y: el.y + dy
          });
        }
      }
      history.markDirty();
    },
    onPrevSlide: () => {
      if (slides.length === 0) {
        return;
      }
      state.setActiveSlideIndex((prev) => Math.max(0, prev - 1));
    },
    onNextSlide: () => {
      if (slides.length === 0) {
        return;
      }
      state.setActiveSlideIndex((prev) => Math.min(slides.length - 1, prev + 1));
    },
    onStartShowFromBeginning: onEnterPresentModeFromBeginning,
    onStartShowFromCurrent: () => onSetMode("present"),
    onAlignLeft: () => ops.updateSelectedTextStyle({ align: "left" }),
    onAlignCenter: () => ops.updateSelectedTextStyle({ align: "center" }),
    onAlignRight: () => ops.updateSelectedTextStyle({ align: "right" }),
    onAlignJustify: () => ops.updateSelectedTextStyle({ align: "justify" }),
    onIncreaseFontSize: () => stepSelectedFontSize(state, ops, "increase"),
    onDecreaseFontSize: () => stepSelectedFontSize(state, ops, "decrease"),
    onCopyFormat: copyFormatFromSelection,
    onPasteFormat: () => pasteFormatToSelection(state.effectiveSelectedIds),
    onNewSlide: handleAddSlide,
    onHyperlink: onOpenHyperlinkDialog,
    onClearFormatting: () => ops.updateSelectedTextStyle({ ...CLEAR_FORMATTING_PATCH }),
    onCycleSelectionNext: () => cycleSelection(state, activeSlide, ops, "next"),
    onCycleSelectionPrev: () => cycleSelection(state, activeSlide, ops, "prev"),
    onEditText: () => pptx.editSlideObjectText(document, state.selectedElementId),
    onPasteSpecial
  });
}
function stepSelectedFontSize(state, ops, direction) {
  const selected = state.selectedElement && pptx.elementAtLiveSelection(state.selectedElement);
  const currentPx = (selected && pptx$1.hasTextProperties(selected) ? selected.textStyle?.fontSize : void 0) ?? pptx.textFontSizePtToPx(18);
  const nextPt = pptx.stepFontSizePt(pptx.textFontSizePxToPt(currentPx), direction);
  ops.updateSelectedTextStyle({ fontSize: pptx.textFontSizePtToPx(nextPt) });
}
function cycleSelection(state, activeSlide, ops, direction) {
  if (!activeSlide) {
    return;
  }
  const ids = activeSlide.elements.map((el) => el.id);
  const nextId = pptx.cycleSelectableElement(ids, state.selectedElementId, direction);
  if (nextId) {
    ops.applySelection(nextId, [nextId]);
    pptx.announceSlideObject(document, nextId);
  }
}
function useElementUpdateBatch(input) {
  const live = React19.useRef(input);
  live.current = input;
  const [, render] = React19.useState(0);
  return React19.useCallback(async (updates, options, mayCommit) => {
    const owned = pptx.cloneElementUpdates(updates);
    const label = options?.label;
    await Promise.resolve();
    reactDom.flushSync(() => render((value) => value + 1));
    if (mayCommit && !mayCommit()) throw new DOMException("The edit was cancelled.", "AbortError");
    const current = live.current;
    pptx.assertElementUpdateTarget({
      canEdit: current.canEdit && current.canInsertElement !== false,
      mode: current.mode,
      loaded: !current.loading && !current.error,
      editTemplateMode: current.state.editTemplateMode
    });
    const state = current.state;
    if (state.dragStateRef.current || state.resizeStateRef.current || state.marqueeStateRef.current || state.shapeAdjustmentDragStateRef.current || state.isDrawingRef.current) {
      throw new Error("Finish the current pointer interaction before updating elements.");
    }
    if (!pptx.prepareElementUpdateBatch(current.state.slidesRef.current, owned)) {
      return;
    }
    reactDom.flushSync(() => current.editorOps.canvasHandlers.handleInlineEditCommit());
    if (mayCommit && !mayCommit()) throw new DOMException("The edit was cancelled.", "AbortError");
    const next = pptx.prepareElementUpdateBatch(live.current.state.slidesRef.current, owned);
    if (!next) {
      return;
    }
    reactDom.flushSync(
      () => live.current.history.commitSlides(next, label, live.current.state.slidesRef.current)
    );
  }, []);
}
var NO_FAMILIES = [];
function useHostFonts(fonts, rootRef) {
  const hostFontsRef = React19.useRef(null);
  const [families, setFamilies] = React19.useState(NO_FAMILIES);
  const rootRefRef = React19.useRef(rootRef);
  rootRefRef.current = rootRef;
  React19.useEffect(() => {
    const controller = pptx.createPptxHostFonts({
      target: () => rootRefRef.current?.current?.ownerDocument?.fonts ?? (typeof document === "undefined" ? void 0 : document.fonts),
      outlineCache: glyphOutlineFontCache,
      onChange: (next) => setFamilies(next.length ? [...next] : NO_FAMILIES)
    });
    hostFontsRef.current = controller;
    return () => {
      controller.dispose();
      if (hostFontsRef.current === controller) {
        hostFontsRef.current = null;
      }
    };
  }, []);
  React19.useEffect(() => {
    void hostFontsRef.current?.update(fonts);
  }, [fonts]);
  return { hostFontsRef, families };
}
function usePowerPointVba(root, handler, loaded, revision, options) {
  const session = React19.useRef(void 0);
  const latest = React19.useRef(options);
  latest.current = options;
  React19.useEffect(() => {
    if (!root.current) return;
    const mounted = pptx.mountPowerPointVba(root.current, {
      name: () => latest.current.name(),
      locale: () => latest.current.locale(),
      readOnly: () => latest.current.readOnly(),
      slides: () => latest.current.slides(),
      editingText: () => !!latest.current.editingText?.(),
      updateElements: async (updates, mayCommit) => {
        const write = latest.current.updateElements;
        if (!write) throw new Error("The presentation is read-only.");
        await write(updates, mayCommit);
      },
      onChange: () => latest.current.onChange()
    });
    session.current = mounted;
    return () => {
      mounted.dispose();
      session.current = void 0;
    };
  }, [root]);
  React19.useEffect(() => {
    session.current?.document(loaded ? handler.current : null);
  }, [handler, loaded, revision]);
}
function useReportOnChange(value, report, initial = value) {
  const last = React19.useRef(initial);
  const callback = React19.useRef(report);
  React19.useEffect(() => {
    callback.current = report;
  }, [report]);
  React19.useEffect(() => {
    if (Object.is(last.current, value)) {
      return;
    }
    last.current = value;
    callback.current?.(value);
  }, [value]);
}
function useSaveRevision(deps) {
  const depsRef = React19.useRef(deps);
  depsRef.current = deps;
  const controllerRef = React19.useRef(null);
  controllerRef.current ??= pptx.createSaveRevisionController({
    getSources: () => depsRef.current.getSources(),
    serialize: () => depsRef.current.serialize(),
    markClean: () => depsRef.current.markClean(),
    discardRecovery: () => depsRef.current.discardRecovery()
  });
  return controllerRef.current;
}

// src/viewer/hooks/useViewerIntegration.ts
function useViewerIntegration(input) {
  const {
    state,
    zoom,
    history,
    presentation,
    annotations,
    actionSoundHandlerRef,
    editorOps,
    dialogs,
    gridSpacingPx,
    content,
    filePath,
    fileName,
    storage,
    autosaveEnabled,
    autosaveAllowed = true,
    autosaveIntervalMs,
    allowExternalImages,
    initialSlide,
    googleFonts,
    limits,
    fonts,
    setReadOnlyRecommendation,
    setModifyVerifier,
    setCompatToasts,
    canEdit,
    canInsertElement = true,
    promptKeepInkAnnotations,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings,
    mode,
    slides,
    activeSlide,
    activeSlideIndex,
    canvasSize,
    loading,
    error,
    ref,
    setContent,
    onContentChange,
    onDirtyChange,
    onActiveSlideChange,
    onModeChange,
    onZoomChange,
    onSelectionChange,
    onSlideCountChange,
    onAutosave,
    onAutosaveStatus,
    onAutosaveRecovery,
    onPropertiesChange,
    onNotesUpdate,
    onPresentationChange
  } = input;
  usePointerHandlers({
    editorScale: zoom.editorScale,
    canvasStageRef: zoom.canvasStageRef,
    canvasSize,
    activeSlide,
    activeSlideIndex,
    gridSpacingPx,
    dragStateRef: state.dragStateRef,
    resizeStateRef: state.resizeStateRef,
    shapeAdjustmentDragStateRef: state.shapeAdjustmentDragStateRef,
    marqueeStateRef: state.marqueeStateRef,
    justInteractedRef: state.justInteractedRef,
    editTemplateMode: state.editTemplateMode,
    snapToGrid: state.snapToGrid,
    snapToShape: state.snapToShape,
    guides: state.guides,
    templateElements: state.templateElements,
    elementLookup: state.elementLookup,
    setMarqueeSelectionState: state.setMarqueeSelectionState,
    setSnapLines: state.setSnapLines,
    setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
    setPointerCommitNonce: state.setPointerCommitNonce,
    effectiveSelectedIds: state.effectiveSelectedIds,
    applySelection: editorOps.ops.applySelection,
    clearSelection: editorOps.ops.clearSelection,
    updateSlides: editorOps.ops.updateSlides,
    updateElementById: editorOps.ops.updateElementById,
    markDirty: history.markDirty,
    livePatcher: state.livePatcher,
    gestureRef: state.gestureControllerRef
  });
  const hostFonts = useHostFonts(fonts, state.containerRef);
  const [isEncryptedDialogOpen, setIsEncryptedDialogOpen] = React19.useState(false);
  const [loadVersion, setLoadVersion] = React19.useState(0);
  const { handlerRef, serializeSlides, autosaveStatus, getChangeSources } = useContentLifecycle({
    content,
    filePath,
    storage,
    autosaveEnabled,
    autosaveIntervalMs,
    onAutosave,
    // The File > Fonts toggle, finally reaching a save call.
    embedFonts: dialogs.embedFontsEnabled,
    slides,
    state,
    history,
    ops: editorOps.ops,
    transformCommittedText: input.transformCommittedText,
    actionSoundHandlerRef,
    setIsEncryptedDialogOpen,
    password: dialogs.presentationPassword ?? void 0,
    onContentApplied: () => setLoadVersion((v) => v + 1),
    allowExternalImages,
    initialSlide,
    googleFonts,
    hostFonts: hostFonts.hostFontsRef,
    limits,
    setReadOnlyRecommendation,
    setModifyVerifier,
    setCompatToasts
  });
  const [, refreshVba] = React19.useState(0);
  const updateElements = useElementUpdateBatch(input);
  usePowerPointVba(state.containerRef, handlerRef, !state.loading && !state.error, loadVersion, {
    name: () => input.fileName ?? filePath,
    locale: () => state.containerRef.current?.closest("[lang]")?.lang || "en",
    readOnly: () => !canEdit,
    slides: () => state.slidesRef.current,
    editingText: () => !!state.inlineEditingElementIdRef.current,
    updateElements: (updates, mayCommit) => updateElements(updates, void 0, mayCommit),
    onChange: () => {
      state.setIsDirty(true);
      refreshVba((value) => value + 1);
    }
  });
  const { exportHandlers, printHandlers, themeHandlers, propertyHandlers } = useIOHandlers({
    state,
    slides,
    activeSlideIndex,
    canvasSize,
    filePath,
    storage,
    onSaveError: input.onSaveError,
    history,
    ops: editorOps.ops,
    zoom,
    handlerRef,
    serializeSlides,
    setContent,
    onPropertiesChange,
    onNotesUpdate,
    allowExternalImages,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings,
    // File > Export > PDF: its options dialog mounts in the viewer root; the approximation
    // notice joins the compatibility toast stack, replacing an earlier PDF notice.
    pdfExportContainerRef: state.containerRef,
    notifyPdfExport: (toast) => setCompatToasts((prev) => [toast, ...prev.filter((entry) => entry.id !== toast.id)]),
    dismissPdfExportNotice: (id) => setCompatToasts((prev) => prev.filter((entry) => entry.id !== id)),
    onPdfExportReport: input.onPdfExportReport,
    hostFonts: hostFonts.hostFontsRef
  });
  const {
    showKeepAnnotationsDialog,
    handleSetMode,
    handleKeepAnnotations,
    handleDiscardAnnotations,
    handleEnterPresenterView,
    handleEnterRehearsalMode
  } = useAnnotationHandlers({
    mode,
    presentation,
    annotations,
    history,
    setMode: state.setMode,
    setSlides: state.setSlides,
    promptKeepInkAnnotations
  });
  const recovery = useRecoveryDetection({
    filePath,
    fileName,
    dirty: state.isDirty || !!state.inlineEditingElementId,
    loading,
    error,
    slideCount: slides.length,
    autosaveAllowed,
    storage,
    onOffered: onAutosaveRecovery,
    onRestore: setContent
  });
  const fallbackCustomizationRef = React19.useRef(null);
  const customizationApi = input.customizationApi ?? (fallbackCustomizationRef.current ??= pptx.createCustomizationController().api);
  const saveRevision = useSaveRevision({
    getSources: getChangeSources,
    // Not `getContent`: that one announces `onContentChange`; a host save is not an edit feed.
    serialize: async () => await serializeSlides() ?? new Uint8Array(0),
    markClean: () => {
      history.markSaved();
      state.setIsDirty(false);
    },
    discardRecovery: input.discardRecoveryOnHostSave ?? (() => void 0)
  });
  const latestHandleRef = React19.useRef(null);
  const viewerApiRef = React19.useRef(null);
  viewerApiRef.current ??= new Proxy({}, {
    get: (_target, key) => latestHandleRef.current?.[key]
  });
  React19.useImperativeHandle(
    ref,
    () => latestHandleRef.current = pptx.gateViewerEdits(
      {
        ...customizationApi,
        async getContent() {
          const data = await serializeSlides();
          if (data && onContentChange) {
            onContentChange(data);
          }
          return data ?? new Uint8Array(0);
        },
        goTo(index) {
          if (index >= 0 && index < slides.length) {
            state.setActiveSlideIndex(index);
          }
        },
        goPrev() {
          const next = activeSlideIndex - 1;
          if (next >= 0) {
            state.setActiveSlideIndex(next);
          }
        },
        goNext() {
          const next = activeSlideIndex + 1;
          if (next < slides.length) {
            state.setActiveSlideIndex(next);
          }
        },
        undo() {
          history.handleUndo();
        },
        redo() {
          history.handleRedo();
        },
        canUndo() {
          return history.canUndo;
        },
        canRedo() {
          return history.canRedo;
        },
        getZoom() {
          return zoom.scale;
        },
        setZoom(level) {
          zoom.setScale(pptx.clampZoomScale(level));
        },
        zoomIn() {
          zoom.handleZoomIn();
        },
        zoomOut() {
          zoom.handleZoomOut();
        },
        zoomReset() {
          zoom.handleResetZoom();
        },
        getMode() {
          return pptx.resolveReportedViewerMode(mode, canEdit);
        },
        setMode(newMode) {
          state.setMode(newMode);
        },
        getActiveSlideIndex() {
          return activeSlideIndex;
        },
        getSlideCount() {
          return slides.length;
        },
        isDirty() {
          return state.isDirty;
        },
        getSaveRevision: () => saveRevision.getRevision(),
        getSaveSnapshot: () => saveRevision.snapshot(),
        acknowledgeSave: (revision) => saveRevision.acknowledge(revision),
        getSelectedElementIds() {
          return state.effectiveSelectedIds;
        },
        selectElements(ids) {
          state.setSelectedElementIds(ids);
          state.setSelectedElementId(ids[0] ?? null);
        },
        clearSelection() {
          state.setSelectedElementIds([]);
          state.setSelectedElementId(null);
        },
        // -- Active slide (alias) --
        setActiveSlideIndex(index) {
          if (index >= 0 && index < slides.length) {
            state.setActiveSlideIndex(index);
          }
        },
        // -- Slide access --
        getSlides() {
          return slides;
        },
        getSlide(index) {
          return slides[index];
        },
        getActiveSlide() {
          return slides[activeSlideIndex];
        },
        // -- Slide manipulation --
        addSlide(afterIndex) {
          if (afterIndex === void 0) {
            editorOps.slideOps.handleAddSlide();
          } else {
            editorOps.slideOps.handleAddSlideAfter(afterIndex);
          }
        },
        deleteSlides(indexes) {
          editorOps.slideOps.handleDeleteSlides(indexes);
        },
        duplicateSlides(indexes) {
          editorOps.slideOps.handleDuplicateSlides(indexes);
        },
        moveSlide(fromIndex, toIndex) {
          editorOps.slideOps.handleMoveSlide(fromIndex, toIndex);
        },
        toggleHideSlides(indexes) {
          editorOps.slideOps.handleToggleHideSlides(indexes);
        },
        // -- Element access --
        getElements(slideIndex) {
          const idx = slideIndex ?? activeSlideIndex;
          const s = slides[idx];
          return s?.elements ?? [];
        },
        getElementById(elementId, slideIndex) {
          const idx = slideIndex ?? activeSlideIndex;
          const s = slides[idx];
          return s ? pptx.slideSpaceElement(s.elements, elementId) ?? void 0 : void 0;
        },
        // -- Element manipulation --
        addElement(element) {
          const inserted = pptx.prepareElementForInsertion(element, {
            canEdit: canEdit && canInsertElement,
            mode,
            hasActiveSlide: !loading && !error && Boolean(activeSlide),
            editTemplateMode: state.editTemplateMode
          });
          if (!inserted) {
            return void 0;
          }
          editorOps.canvasHandlers.handleInlineEditCommit();
          editorOps.insertHandlers.addElement(inserted);
          editorOps.ops.applySelection(inserted.id, [inserted.id]);
          return inserted.id;
        },
        updateElements,
        updateElement(elementId, updates) {
          editorOps.ops.updateElementById(elementId, updates);
        },
        deleteElements(elementIds) {
          state.setSelectedElementIds(elementIds);
          state.setSelectedElementId(elementIds[0] ?? null);
          editorOps.manipulation.handleDelete();
        },
        duplicateElement(elementId) {
          state.setSelectedElementIds([elementId]);
          state.setSelectedElementId(elementId);
          editorOps.manipulation.handleDuplicate();
          return state.selectedElementIds[0];
        }
      },
      () => canEdit
    ),
    [
      updateElements,
      serializeSlides,
      onContentChange,
      slides,
      activeSlideIndex,
      activeSlide,
      canEdit,
      canInsertElement,
      loading,
      error,
      state,
      history,
      zoom,
      mode,
      editorOps,
      customizationApi,
      saveRevision
    ]
  );
  React19.useEffect(() => {
    if (onDirtyChange) {
      onDirtyChange(state.isDirty);
    }
  }, [state.isDirty, onDirtyChange]);
  React19.useEffect(() => {
    if (onActiveSlideChange) {
      onActiveSlideChange(activeSlideIndex);
    }
  }, [activeSlideIndex, onActiveSlideChange]);
  React19.useEffect(() => {
    state.activeSlideIndexRef.current = activeSlideIndex;
  }, [activeSlideIndex, state.activeSlideIndexRef]);
  React19.useEffect(() => {
    if (onModeChange) {
      onModeChange(mode);
    }
  }, [mode, onModeChange]);
  React19.useEffect(() => {
    if (onZoomChange) {
      onZoomChange(zoom.scale);
    }
  }, [zoom.scale, onZoomChange]);
  React19.useEffect(() => {
    if (onSelectionChange) {
      onSelectionChange(state.effectiveSelectedIds);
    }
  }, [state.effectiveSelectedIds, onSelectionChange]);
  React19.useEffect(() => {
    if (onSlideCountChange) {
      onSlideCountChange(slides.length);
    }
  }, [slides.length, onSlideCountChange]);
  useReportOnChange(pptx.autosaveStatusKind(autosaveStatus), onAutosaveStatus);
  useReportOnChange(mode === "present", onPresentationChange);
  useKeyboardShortcutWiring({
    state,
    mode,
    canEdit,
    slides,
    activeSlide,
    ops: editorOps.ops,
    manipulation: editorOps.manipulation,
    history,
    onEnterPresentModeFromBeginning: presentation.enterPresentModeFromBeginning,
    onSetMode: handleSetMode,
    handleAddSlide: editorOps.slideOps.handleAddSlide,
    onOpenHyperlinkDialog: () => dialogs.setIsHyperlinkDialogOpen(true),
    copyFormatFromSelection: editorOps.copyFormatFromSelection,
    pasteFormatToSelection: editorOps.pasteFormatToSelection,
    onPasteSpecial: editorOps.pasteSpecial.openPasteSpecialDialog,
    customization: input.customization
  });
  return {
    exportHandlers,
    printHandlers,
    themeHandlers,
    propertyHandlers,
    showKeepAnnotationsDialog,
    handleSetMode,
    handleKeepAnnotations,
    handleDiscardAnnotations,
    handleEnterPresenterView,
    handleEnterRehearsalMode,
    autosaveStatus,
    getChangeSources,
    recovery,
    isEncryptedDialogOpen,
    setIsEncryptedDialogOpen,
    handlerRef,
    hostFontFamilies: hostFonts.families,
    viewerApi: viewerApiRef.current,
    loadVersion
  };
}
function getSnapshot() {
  if (typeof window === "undefined") {
    return false;
  }
  return window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}
function getServerSnapshot() {
  return false;
}
function subscribe(callback) {
  if (typeof window === "undefined") {
    return () => {
    };
  }
  const mql = window.matchMedia("(prefers-reduced-motion: reduce)");
  mql.addEventListener("change", callback);
  return () => mql.removeEventListener("change", callback);
}
function useReducedMotion() {
  const osReducedMotion = React19.useSyncExternalStore(subscribe, getSnapshot, getServerSnapshot);
  const [manualReducedMotion, setManualReducedMotion] = React19.useState(false);
  const reducedMotion = osReducedMotion || manualReducedMotion;
  const toggleReducedMotion = React19.useCallback(() => {
    setManualReducedMotion((prev) => !prev);
  }, []);
  React19.useEffect(() => {
    const root = document.documentElement;
    if (reducedMotion) {
      root.classList.add("pptx-reduced-motion");
    } else {
      root.classList.remove("pptx-reduced-motion");
    }
    return () => {
      root.classList.remove("pptx-reduced-motion");
    };
  }, [reducedMotion]);
  return {
    osReducedMotion,
    manualReducedMotion,
    reducedMotion,
    toggleReducedMotion,
    setManualReducedMotion
  };
}
function useViewerOptions() {
  const storeRef = React19.useRef(null);
  storeRef.current ??= pptx.createViewerOptionsStore();
  const store = storeRef.current;
  const options = React19.useSyncExternalStore(
    (onStoreChange) => store.subscribe(onStoreChange),
    () => store.getOptions(),
    () => store.getOptions()
  );
  return { optionsStore: store, options };
}
var KNOWN_TAB_IDS = /* @__PURE__ */ new Set(
  /* @__PURE__ */ pptx.TOOLBAR_TABS.map((tab) => tab.id)
);
function computeToolbarVisibility(hiddenActions, hiddenTabIds = []) {
  const isHidden = (id) => pptx.isActionHidden(id, hiddenActions);
  const userHidden = new Set(hiddenTabIds);
  userHidden.delete("file");
  const isTabVisible = (id) => !KNOWN_TAB_IDS.has(id) || !isHidden(id) && !userHidden.has(id);
  return { isHidden, isTabVisible };
}
function useToolbarVisibility(hiddenActions) {
  const hiddenTabIds = useViewerOptionsContext().ribbon.hiddenTabIds;
  return React19.useMemo(
    () => computeToolbarVisibility(hiddenActions, hiddenTabIds),
    [hiddenActions, hiddenTabIds]
  );
}
function useCollaborativeHistory({
  localClientId: _localClientId,
  handleUndo,
  handleRedo,
  canUndo,
  canRedo
}) {
  const localChangeCountRef = React19.useRef(0);
  const wrappedUndo = React19.useCallback(() => {
    if (!canUndo) {
      return;
    }
    handleUndo();
    localChangeCountRef.current = Math.max(0, localChangeCountRef.current - 1);
  }, [handleUndo, canUndo]);
  const wrappedRedo = React19.useCallback(() => {
    if (!canRedo) {
      return;
    }
    handleRedo();
    localChangeCountRef.current += 1;
  }, [handleRedo, canRedo]);
  return {
    handleUndo: wrappedUndo,
    handleRedo: wrappedRedo,
    canUndo,
    canRedo
  };
}
function useCollaborationWriteBack(input) {
  const latest = React19.useRef(input);
  latest.current = input;
  const scheduler = React19.useMemo(() => {
    const created = pptx.createWriteBackScheduler({
      getYDoc: () => latest.current.doc,
      getSourceBytes: () => latest.current.getSourceBytes?.() ?? null,
      getSaveOptions: () => latest.current.getSaveOptions?.(),
      getTemplateElements: () => latest.current.templateElementsBySlideId,
      mergeTemplateElements: chunkK5KZYY7I_js.buildSaveSlides,
      onWriteBackStatus: () => latest.current.onWriteBackStatus?.(
        pptx.writeBackReport(latest.current.config, created.getState())
      )
    });
    return created;
  }, [latest]);
  const hasWriteBack = Boolean(input.config?.onWriteBack);
  React19.useEffect(
    () => () => {
      scheduler.cancel();
      latest.current.onWriteBackStatus?.(void 0);
    },
    [scheduler, input.doc, input.config?.role, hasWriteBack, input.config?.externalSession]
  );
  return React19.useCallback(() => {
    const { config, doc } = latest.current;
    if (config) {
      const session = config.externalSession;
      scheduler.schedule({
        ...config,
        // An inline host callback may change on an unrelated render.
        // Keep pending work, but deliver it through the current callback.
        onWriteBack: config.onWriteBack ? (bytes) => {
          const current = latest.current;
          if (current.doc === doc && current.config?.role === "owner" && current.config.externalSession === session) {
            return current.config.onWriteBack?.(bytes);
          }
        } : void 0
      });
    }
  }, [scheduler, latest]);
}
function useExternalDocumentSync(input, scheduleWriteBack) {
  const latest = React19.useRef(input);
  latest.current = input;
  const controller = React19.useRef(null);
  const publish = React19.useRef(() => {
  });
  const lastLoad = React19.useRef(input.loadVersion ?? 0);
  const session = input.config?.externalSession;
  const role = input.config?.role;
  const intent = input.config?.sessionIntent;
  const { doc, isConnected, livePatcher } = input;
  React19.useEffect(() => {
    if (!session || !doc || !isConnected) {
      return;
    }
    latest.current.onReadOnlyChange?.(true);
    let active = true;
    let revision = 0;
    let lastSynced = "";
    let superseded = null;
    const initialLoad = latest.current.loadVersion ?? 0;
    const gate = pptx.createSyncGate(() => {
    });
    const adopt = (slides) => {
      revision++;
      lastSynced = JSON.stringify(slides);
      superseded = latest.current.slides;
      latest.current.setSlides(slides);
      scheduleWriteBack();
    };
    void (async () => {
      const Y = await import('yjs');
      if (!active) {
        return;
      }
      const factories = {
        createMap: () => new Y.Map(),
        createArray: () => new Y.Array(),
        createText: () => new Y.Text(),
        createTextPositions: (text) => pptx.createSnapshotTextPositions(text, {
          read: () => Y.snapshot(doc),
          equal: Y.equalSnapshots,
          subscribeBeforeObservers: (listener) => {
            doc.on("beforeObserverCalls", listener);
            return () => doc.off("beforeObserverCalls", listener);
          }
        })
      };
      publish.current = (nextSlides) => {
        const slides = nextSlides ?? latest.current.slides;
        const { loadVersion = 0 } = latest.current;
        const serialized = JSON.stringify(slides);
        const token = revision;
        queueMicrotask(() => {
          if (!active || !controller.current?.canWrite() || token !== revision || slides === superseded || loadVersion !== lastLoad.current || serialized === lastSynced) {
            return;
          }
          pptx.reconcileSlidesInYDoc(slides, doc, factories);
          lastSynced = serialized;
          scheduleWriteBack();
        });
      };
      controller.current = pptx.observeExternalCollaborationReadiness(session, {
        gate,
        factories,
        livePatcher,
        role,
        sessionIntent: intent,
        onStatus: () => {
        },
        adoptSlides: adopt,
        onRoomReplacedDeck: () => latest.current.onRoomReplacedDeck?.(),
        onSuspend: () => {
          revision++;
        },
        onReadOnlyChange: (readOnly) => latest.current.onReadOnlyChange?.(readOnly),
        onReady: ({ seedEmptyRoom }) => {
          if (seedEmptyRoom) {
            lastSynced = "";
          }
          publish.current();
        }
      });
      if ((latest.current.loadVersion ?? 0) !== initialLoad) {
        controller.current.handleLoad(latest.current.loadOrigin ?? "user");
      }
    })();
    return () => {
      active = false;
      revision++;
      controller.current?.();
      controller.current = null;
      publish.current = () => {
      };
    };
  }, [session, doc, isConnected, role, intent, livePatcher, scheduleWriteBack]);
  React19.useEffect(() => {
    if (typeof input.isSynced === "boolean") {
      controller.current?.refresh();
    }
  }, [input.isSynced]);
  React19.useEffect(() => {
    const version = input.loadVersion ?? 0;
    if (version !== lastLoad.current) {
      lastLoad.current = version;
      controller.current?.handleLoad(input.loadOrigin ?? "user");
    }
    publish.current(input.slides);
  }, [input.slides, input.loadVersion, input.loadOrigin]);
}

// src/viewer/hooks/collaboration/useYjsDocumentSync.ts
function useYjsDocumentSync(input) {
  const {
    doc,
    slides,
    setSlides,
    isConnected,
    isSynced = true,
    config,
    loadVersion = 0,
    loadOrigin = "user"
  } = input;
  const external = Boolean(config?.externalSession);
  const latestMedia = React19.useRef(input);
  latestMedia.current = input;
  React19.useEffect(() => {
    if (doc) {
      pptx.configureCollaborationMedia(doc, {
        localMediaUrl: (path) => latestMedia.current.mediaDataUrls?.get(path)
      });
    }
  }, [doc]);
  const scheduleWriteBack = useCollaborationWriteBack(input);
  useExternalDocumentSync(input, scheduleWriteBack);
  const lastSynced = React19.useRef("");
  const superseded = React19.useRef(null);
  const latestSlides = React19.useRef(slides);
  latestSlides.current = slides;
  const lastLoad = React19.useRef(loadVersion);
  const revision = React19.useRef(0);
  const [join] = React19.useState(pptx.createRoomJoinTracker);
  const latestInput = React19.useRef(input);
  latestInput.current = input;
  const replacedDeck = () => latestInput.current.onRoomReplacedDeck?.();
  React19.useEffect(() => {
    if (external || !doc) {
      return;
    }
    lastSynced.current = "";
    superseded.current = null;
    revision.current++;
    join.attached(latestInput.current.config?.sessionIntent);
  }, [doc, external, join]);
  React19.useEffect(() => {
    if (external || !doc || !isConnected) {
      return;
    }
    const adopt = () => {
      const remote = pptx.readSlidesFromYDoc(doc);
      if (!remote.length) {
        return;
      }
      const serialized = JSON.stringify(remote);
      if (serialized === lastSynced.current) {
        return;
      }
      lastSynced.current = serialized;
      superseded.current = latestSlides.current;
      revision.current++;
      setSlides(remote);
      if (join.adopted()) {
        replacedDeck();
      }
    };
    const unobserve = pptx.observeYDocSlides(doc, (_events, transaction) => {
      if (transaction?.origin === pptx.LOCAL_SYNC_ORIGIN) {
        return;
      }
      adopt();
      scheduleWriteBack();
    });
    adopt();
    const revokeWrites = () => {
      revision.current++;
    };
    return () => {
      unobserve();
      revokeWrites();
    };
  }, [external, doc, isConnected, setSlides, scheduleWriteBack, join]);
  React19.useEffect(() => {
    if (external || loadVersion === lastLoad.current) {
      return;
    }
    lastLoad.current = loadVersion;
    join.loaded(loadOrigin);
    if (!doc || !isConnected) {
      return;
    }
    const room = pptx.readSlidesFromYDoc(doc);
    if (pptx.shouldRoomSlidesReplaceLoad(loadOrigin, room.length)) {
      lastSynced.current = JSON.stringify(room);
      superseded.current = latestSlides.current;
      revision.current++;
      setSlides(room);
      join.adopted();
      replacedDeck();
    }
  }, [external, loadVersion, loadOrigin, doc, isConnected, setSlides, join]);
  React19.useEffect(() => {
    if (external || !doc || !isConnected || !isSynced || config?.role === "viewer" || !slides.length || slides === superseded.current || !join.mayWrite()) {
      return;
    }
    const serialized = JSON.stringify(slides);
    if (serialized === lastSynced.current) {
      return;
    }
    let cancelled = false;
    const token = revision.current;
    void (async () => {
      const Y = await import('yjs');
      if (cancelled || token !== revision.current || loadVersion !== lastLoad.current) {
        return;
      }
      pptx.reconcileSlidesInYDoc(slides, doc, {
        createMap: () => new Y.Map(),
        createArray: () => new Y.Array(),
        createText: () => new Y.Text()
      });
      lastSynced.current = serialized;
      join.wrote();
      scheduleWriteBack();
    })();
    return () => {
      cancelled = true;
    };
  }, [
    external,
    doc,
    slides,
    isConnected,
    isSynced,
    config?.role,
    loadVersion,
    scheduleWriteBack,
    join
  ]);
}
function useBroadcastFollower({
  collab,
  activeSlideIndex,
  setActiveSlideIndex,
  slideCount,
  paused = false
}) {
  const follower = React19.useRef(null);
  follower.current ??= pptx.createBroadcastFollower();
  React19.useEffect(() => {
    if (!collab) {
      return;
    }
    const target = follower.current?.step({
      localRole: collab.config.role,
      peers: collab.remoteUsers,
      slideCount,
      followingPeer: paused,
      currentSlide: activeSlideIndex
    });
    if (target !== null && target !== void 0) {
      setActiveSlideIndex(target);
    }
  }, [collab, activeSlideIndex, setActiveSlideIndex, slideCount, paused]);
}
function useFollowMode({
  collab,
  activeSlideIndex,
  setActiveSlideIndex,
  slideCount
}) {
  const [followedClientId, setFollowedClientId] = React19.useState(null);
  const lastAppliedRef = React19.useRef(-1);
  const followUser = React19.useCallback((clientId) => {
    lastAppliedRef.current = -1;
    setFollowedClientId(clientId);
  }, []);
  const followedPeer = followedClientId === null ? null : collab?.remoteUsers.find((u) => u.clientId === followedClientId) ?? null;
  React19.useEffect(() => {
    if (followedClientId !== null && collab && followedPeer === null) {
      setFollowedClientId(null);
    }
  }, [collab, followedClientId, followedPeer]);
  const targetSlide = followedPeer?.activeSlideIndex ?? null;
  React19.useEffect(() => {
    if (targetSlide === null || targetSlide < 0 || targetSlide >= slideCount) {
      return;
    }
    if (targetSlide === activeSlideIndex) {
      lastAppliedRef.current = targetSlide;
      return;
    }
    lastAppliedRef.current = targetSlide;
    setActiveSlideIndex(targetSlide);
  }, [targetSlide, slideCount, setActiveSlideIndex]);
  React19.useEffect(() => {
    if (followedClientId === null) {
      return;
    }
    if (lastAppliedRef.current !== -1 && activeSlideIndex !== lastAppliedRef.current) {
      setFollowedClientId(null);
    }
  }, [activeSlideIndex, followedClientId]);
  return { followedClientId, followUser };
}
function useCollaborationLivePatch({
  patcher,
  doc,
  isConnected,
  isSynced = true,
  externalSession,
  onBeforeDetach
}) {
  const latestDetach = React19.useRef(onBeforeDetach);
  latestDetach.current = onBeforeDetach;
  const [initialized, setInitialized] = React19.useState(null);
  React19.useEffect(() => {
    if (externalSession) {
      return;
    }
    if (!doc || !isConnected || !isSynced) {
      patcher.configure(null, null);
      return;
    }
    let cancelled = false;
    let factories = null;
    const configure = () => {
      const ready = isSynced;
      patcher.configure(ready && factories ? doc : null, ready ? factories : null);
    };
    void (async () => {
      const Y = await import('yjs');
      if (cancelled) {
        return;
      }
      factories = {
        createMap: () => new Y.Map(),
        createArray: () => new Y.Array(),
        createText: () => new Y.Text(),
        createTextPositions: (text) => pptx.createSnapshotTextPositions(text, {
          read: () => Y.snapshot(doc),
          equal: Y.equalSnapshots,
          subscribeBeforeObservers: (listener) => {
            doc.on("beforeObserverCalls", listener);
            return () => doc.off("beforeObserverCalls", listener);
          }
        })
      };
      configure();
      setInitialized({ doc, patcher });
    })();
    return () => {
      cancelled = true;
      if (factories) {
        latestDetach.current?.(doc);
      }
      patcher.configure(null, null);
    };
  }, [patcher, doc, isConnected, isSynced, externalSession]);
  return initialized?.doc === doc && initialized?.patcher === patcher;
}
function useLayoutSwitching(input) {
  const { handler, slides, activeSlideIndex, ops, history, onTemplateElementsChanged } = input;
  const [availableLayouts, setAvailableLayouts] = React19.useState([]);
  const [isLoading, setIsLoading] = React19.useState(false);
  const slidesRef = React19.useRef(slides);
  slidesRef.current = slides;
  const currentLayoutPath = slides[activeSlideIndex]?.layoutPath;
  const loadAvailableLayouts = React19.useCallback(async () => {
    if (!handler) {
      return;
    }
    setIsLoading(true);
    try {
      const layouts = await handler.getAvailableLayoutsForSlide(
        activeSlideIndex,
        slidesRef.current
      );
      setAvailableLayouts(layouts);
    } finally {
      setIsLoading(false);
    }
  }, [handler, activeSlideIndex]);
  const applyLayout = React19.useCallback(
    async (layoutPath) => {
      if (!handler) {
        return;
      }
      setIsLoading(true);
      try {
        const updated = await handler.applyLayoutToSlide(activeSlideIndex, layoutPath, [
          ...slidesRef.current
        ]);
        ops.updateSlides((prev) => {
          const next = [...prev];
          next[activeSlideIndex] = updated;
          return next;
        });
        if (onTemplateElementsChanged) {
          onTemplateElementsChanged(
            updated.id,
            await handler.getTemplateElementsForSlide(updated.id)
          );
        }
        history.markDirty();
      } finally {
        setIsLoading(false);
      }
    },
    // `activeSlideIndex` IS read above (inside the `try`), but the analyzer
    // doesn't see through an `await` call wrapped in try/finally and flags it
    // as unused; verified as a false positive with a minimal repro.
    // oxlint-disable-next-line react/memo-dependencies -- see comment above
    [handler, activeSlideIndex, ops, history, onTemplateElementsChanged]
  );
  const loadLayoutPreviews = React19.useCallback(
    async () => handler ? handler.getLayoutPreviews() : [],
    [handler]
  );
  return {
    availableLayouts,
    isLoading,
    loadAvailableLayouts,
    applyLayout,
    loadLayoutPreviews,
    currentLayoutPath
  };
}
var MIN_TOUCH_TARGET = pptx.MIN_TOUCH_TARGET_PX;
function subscribeTouchCapability(callback) {
  if (typeof window === "undefined") {
    return () => {
    };
  }
  const handler = () => callback();
  window.addEventListener("pointerdown", handler, { once: true });
  return () => window.removeEventListener("pointerdown", handler);
}
function useIsMobile() {
  const isTouchDevice = React19.useSyncExternalStore(
    subscribeTouchCapability,
    pptx.detectTouchDevice,
    () => false
    // server snapshot
  );
  const [viewportWidth, setViewportWidth] = React19.useState(
    () => typeof window === "undefined" ? 1024 : window.innerWidth
  );
  const [viewportHeight, setViewportHeight] = React19.useState(
    () => typeof window === "undefined" ? 768 : window.innerHeight
  );
  const [orientation, setOrientation] = React19.useState(pptx.detectOrientation);
  const [isVirtualKeyboardOpen, setIsVirtualKeyboardOpen] = React19.useState(false);
  const [initialViewportHeight] = React19.useState(
    () => typeof window !== "undefined" ? window.innerHeight : 800
  );
  React19.useEffect(() => {
    if (typeof window === "undefined") {
      return;
    }
    const handleViewportResize = () => {
      setViewportWidth(window.innerWidth);
      setViewportHeight(window.innerHeight);
    };
    window.addEventListener("resize", handleViewportResize);
    return () => window.removeEventListener("resize", handleViewportResize);
  }, []);
  React19.useEffect(() => {
    if (typeof window === "undefined") {
      return;
    }
    const handleOrientationChange = () => {
      setOrientation(pptx.detectOrientation());
    };
    if (screen.orientation) {
      screen.orientation.addEventListener("change", handleOrientationChange);
    }
    window.addEventListener("resize", handleOrientationChange);
    return () => {
      if (screen.orientation) {
        screen.orientation.removeEventListener("change", handleOrientationChange);
      }
      window.removeEventListener("resize", handleOrientationChange);
    };
  }, []);
  React19.useEffect(() => {
    if (!isTouchDevice || typeof window === "undefined") {
      return;
    }
    const handleResize = () => {
      const currentHeight = window.visualViewport?.height ?? window.innerHeight;
      const shrinkRatio = currentHeight / initialViewportHeight;
      setIsVirtualKeyboardOpen(shrinkRatio < 0.7);
    };
    const vv = window.visualViewport;
    if (vv) {
      vv.addEventListener("resize", handleResize);
      return () => vv.removeEventListener("resize", handleResize);
    }
    window.addEventListener("resize", handleResize);
    return () => window.removeEventListener("resize", handleResize);
  }, [isTouchDevice, initialViewportHeight]);
  const { isMobile, isTablet, isDesktop } = pptx.deriveViewportBreakpoints(
    viewportWidth,
    viewportHeight,
    isTouchDevice
  );
  return {
    isMobile,
    isTablet,
    isDesktop,
    isTouchDevice,
    orientation,
    isVirtualKeyboardOpen,
    viewportWidth,
    viewportHeight
  };
}
function useTouchGestures(input) {
  const { targetRef, currentScale, callbacks, enabled = true } = input;
  const callbacksRef = React19.useRef(callbacks);
  callbacksRef.current = callbacks;
  const scaleRef = React19.useRef(currentScale);
  scaleRef.current = currentScale;
  const [targetVersion, setTargetVersion] = React19.useState(0);
  const lastTargetRef = React19.useRef(null);
  if (targetRef.current !== lastTargetRef.current) {
    lastTargetRef.current = targetRef.current;
    queueMicrotask(() => setTargetVersion((v) => v + 1));
  }
  React19.useEffect(() => {
    const el = targetRef.current;
    if (!el || !enabled) {
      return;
    }
    const recognizer = pptx.createTouchGestureRecognizer({
      getScale: () => scaleRef.current,
      minScale: chunkK5KZYY7I_js.MIN_ZOOM_SCALE,
      maxScale: chunkK5KZYY7I_js.MAX_ZOOM_SCALE,
      callbacks: {
        onPinchZoom: (newScale) => callbacksRef.current.onPinchZoom?.(newScale),
        onSwipe: (direction) => callbacksRef.current.onSwipe?.(direction),
        onLongPress: (x, y) => callbacksRef.current.onLongPress?.(x, y)
      }
    });
    const handleTouchStart = (e) => recognizer.onTouchStart(e);
    const handleTouchMove = (e) => recognizer.onTouchMove(e);
    const handleTouchEnd = (e) => recognizer.onTouchEnd(e);
    const handleTouchCancel = () => recognizer.onTouchCancel();
    el.addEventListener("touchstart", handleTouchStart, { passive: false });
    el.addEventListener("touchmove", handleTouchMove, { passive: false });
    el.addEventListener("touchend", handleTouchEnd, { passive: true });
    el.addEventListener("touchcancel", handleTouchCancel, { passive: true });
    return () => {
      el.removeEventListener("touchstart", handleTouchStart);
      el.removeEventListener("touchmove", handleTouchMove);
      el.removeEventListener("touchend", handleTouchEnd);
      el.removeEventListener("touchcancel", handleTouchCancel);
      recognizer.cancel();
    };
  }, [targetRef, enabled, targetVersion]);
}
function isEditable(node) {
  if (!(node instanceof HTMLElement)) {
    return false;
  }
  const tag = node.tagName;
  return tag === "INPUT" || tag === "TEXTAREA" || node.isContentEditable;
}
function scrollFocusedIntoView(keyboardInset) {
  if (keyboardInset <= 0 || typeof document === "undefined") {
    return;
  }
  const active = document.activeElement;
  if (!isEditable(active)) {
    return;
  }
  const rect = active.getBoundingClientRect();
  const delta = pptx.computeScrollDelta(
    { top: rect.top, bottom: rect.bottom },
    window.innerHeight,
    keyboardInset
  );
  if (delta !== 0) {
    window.scrollBy({ top: delta, behavior: "smooth" });
  }
}
function useKeyboardInsets(enabled = true) {
  const [keyboardInset, setKeyboardInset] = React19.useState(0);
  React19.useEffect(() => {
    if (!enabled || typeof window === "undefined") {
      return;
    }
    const vv = window.visualViewport;
    if (!vv) {
      return;
    }
    const update = () => {
      const metrics = pptx.readViewportMetrics(window);
      const inset = metrics ? pptx.computeKeyboardInset(metrics) : 0;
      setKeyboardInset(inset);
      if (inset > 0) {
        window.requestAnimationFrame(() => scrollFocusedIntoView(inset));
      }
    };
    update();
    vv.addEventListener("resize", update);
    vv.addEventListener("scroll", update);
    const onFocusIn = () => {
      window.requestAnimationFrame(() => {
        const metrics = pptx.readViewportMetrics(window);
        const inset = metrics ? pptx.computeKeyboardInset(metrics) : 0;
        if (inset > 0) {
          scrollFocusedIntoView(inset);
        }
      });
    };
    document.addEventListener("focusin", onFocusIn);
    return () => {
      vv.removeEventListener("resize", update);
      vv.removeEventListener("scroll", update);
      document.removeEventListener("focusin", onFocusIn);
    };
  }, [enabled]);
  return { keyboardInset, isKeyboardOpen: pptx.isKeyboardOpen(keyboardInset) };
}
function buildCanvasProps(input) {
  const {
    mode,
    canEdit,
    slides,
    activeSlide,
    masterPseudoSlide,
    templateElements,
    canvasSize,
    activeSlideIndex,
    gridSpacingPx,
    zoom,
    state: s,
    selectedElement,
    canvasHandlers,
    insertHandlers,
    tableOps,
    presentation,
    findResults,
    findResultIndex,
    viewerOptions,
    t
  } = input;
  const effectiveSlide = mode === "master" ? masterPseudoSlide : activeSlide;
  const effectiveTemplateElements = mode === "master" ? s.activeLayout ? s.activeMaster?.elements ?? [] : [] : templateElements;
  const fieldContext = pptx.buildFieldSubstitutionContext({
    headerFooter: s.headerFooter,
    customProperties: s.customProperties,
    slide: activeSlide,
    firstSlideNumber: s.firstSlideNumber
  });
  const tableStyleContext = s.theme || s.tableStyleMap ? { theme: s.theme, tableStyleMap: s.tableStyleMap } : void 0;
  const openExternalUrl = (url) => {
    void pptx.openExternalHyperlinkConfirmed(viewerOptions, url, { t });
  };
  const handleActionClick = (elementId, action) => {
    if (mode === "present") {
      const resolved = pptx.resolvePresentationAction(action, { slideCount: slides.length });
      if (resolved.intent.kind === "openUrl") {
        openExternalUrl(resolved.intent.url);
        return;
      }
      presentation.handlePresentationAction(action, elementId);
    } else if (action.url) {
      openExternalUrl(action.url);
    }
  };
  const handleHyperlinkClick = (url) => {
    if (chunkK5KZYY7I_js.isPpactionUrl(url)) {
      if (mode === "present") {
        const parsed = chunkK5KZYY7I_js.parsePpactionUrl(url);
        if (parsed) {
          presentation.handlePresentationAction({
            action: parsed.action,
            targetSlideIndex: parsed.targetSlideIndex
          });
        }
      }
      return;
    }
    openExternalUrl(url);
  };
  return {
    livePatcher: s.livePatcher,
    registerInlineEditReader: s.registerInlineEditReader,
    imagePaste: insertHandlers.imagePaste,
    activeSlide: effectiveSlide,
    templateElements: effectiveTemplateElements,
    canvasSize,
    zoom,
    mode,
    canEdit,
    editTemplateMode: mode === "master" || s.editTemplateMode,
    selectedElementIdSet: s.selectedElementIdSet,
    selectedElement,
    inlineEditingElementId: s.inlineEditingElementId,
    inlineEditingText: s.inlineEditingText,
    spellCheckEnabled: s.spellCheckEnabled,
    mediaDataUrls: s.mediaDataUrls,
    tableEditorState: s.tableEditorState,
    marqueeSelectionState: s.marqueeSelectionState,
    snapLines: s.snapLines,
    showGrid: s.showGrid,
    gridSpacingPx,
    showRulers: s.showRulers,
    // View ▸ Guides hides the overlay without discarding the guides: they are
    // still snapped to while dragging and still round-trip on save.
    guides: s.showGuides ? s.guides : [],
    presentationElementStates: mode === "present" ? presentation.presentationElementStates : void 0,
    presentationKeyframesCss: mode === "present" ? presentation.presentationKeyframesCss : void 0,
    onClick: canvasHandlers.handleElementClick,
    onDoubleClick: canvasHandlers.handleElementDoubleClick,
    onMouseDown: canvasHandlers.handleElementMouseDown,
    onContextMenu: canvasHandlers.handleElementContextMenu,
    onCanvasMouseDown: canvasHandlers.handleCanvasMouseDown,
    onCanvasContextMenu: canvasHandlers.handleCanvasContextMenu,
    onResizePointerDown: canvasHandlers.handleResizePointerDown,
    onAdjustmentPointerDown: canvasHandlers.handleAdjustmentPointerDown,
    onRotate: canvasHandlers.handleRotate,
    onInlineEditChange: s.setInlineEditingText,
    onInlineEditCommit: canvasHandlers.handleInlineEditCommit,
    onInlineEditCancel: () => s.setInlineEditingElementId(null),
    onTableCellSelect: (cell, elementId) => s.setTableEditorState(cell ? { ...cell, elementId } : null),
    onCommitCellEdit: tableOps.handleCommitCellEdit,
    onUpdateSmartArtElement: canvasHandlers.handleUpdateSmartArtElement,
    onFormatText: canvasHandlers.handleFormatText,
    onResizeTableColumns: tableOps.handleResizeTableColumns,
    onResizeTableRow: tableOps.handleResizeTableRow,
    findResults,
    findResultIndex,
    activeSlideIndex,
    activeTool: s.activeTool,
    drawingColor: s.drawingColor,
    drawingWidth: s.drawingWidth,
    isDrawingRef: s.isDrawingRef,
    onAddInkElement: insertHandlers.handleAddInkElement,
    onAddFreeformShape: insertHandlers.handleAddFreeformShape,
    onEraseInkElement: insertHandlers.handleEraseInkElement,
    onActionClick: handleActionClick,
    onHyperlinkClick: handleHyperlinkClick,
    allSlides: slides,
    onZoomClick: mode === "present" ? presentation.handleZoomClick : void 0,
    sourceSlideIndex: mode === "present" ? activeSlideIndex : void 0,
    fieldContext,
    tableStyleContext,
    // Collaboration cursor/selection overlays require a `CollaborationProvider`
    // ancestor, which these building blocks intentionally don't render (hosts
    // that need collaboration should use `PowerPointViewer` directly).
    collaborationOverlay: void 0,
    comments: activeSlide?.comments,
    showCommentMarkers: s.sidebarPanelMode === "comments",
    onCommentMarkerClick: () => {
      s.setSidebarPanelMode("comments");
      s.setIsInspectorPaneOpen(true);
    },
    onMoveGuide: (guideId, position) => {
      s.setGuides(
        (prev) => prev.map(
          (guide) => guide.id === guideId ? {
            ...guide,
            position: guide.axis === "h" ? Math.max(0, Math.min(canvasSize.height, position)) : Math.max(0, Math.min(canvasSize.width, position))
          } : guide
        )
      );
    },
    onDeleteGuide: (guideId) => {
      s.setGuides((prev) => prev.filter((guide) => guide.id !== guideId));
    },
    onCreateGuideFromRuler: (axis, positionPx) => {
      s.setGuides((prev) => [
        ...prev,
        {
          id: `guide-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          axis,
          position: positionPx
        }
      ]);
    }
  };
}
function useSlidesPaneProps({
  state,
  slides,
  canEdit,
  activeSlideIndex,
  slideSectionGroups,
  slideOps,
  sectionOps,
  recordedTimings,
  onOpenLayoutGallery
}) {
  const { setActiveSlideIndex, setIsSlidesPaneOpen } = state;
  const fieldContext = React19.useMemo(
    () => pptx.buildSlidesPaneFieldContext({
      headerFooter: state.headerFooter,
      customProperties: state.customProperties,
      firstSlideNumber: state.firstSlideNumber
    }),
    [state.headerFooter, state.customProperties, state.firstSlideNumber]
  );
  const tableStyleContext = React19.useMemo(
    () => pptx.buildSlidesPaneTableStyleContext(state.theme, state.tableStyleMap),
    [state.theme, state.tableStyleMap]
  );
  const rehearsalTimings = React19.useMemo(
    () => pptx.slidesPaneRehearsalTimings(recordedTimings),
    [recordedTimings]
  );
  const onOpenLayoutForSlide = React19.useCallback(
    (slideIndex, x, y) => {
      pptx.openSlidesPaneLayoutGallery({ slideIndex, x, y }, setActiveSlideIndex, onOpenLayoutGallery);
    },
    [setActiveSlideIndex, onOpenLayoutGallery]
  );
  const onCollapse = React19.useCallback(() => setIsSlidesPaneOpen(false), [setIsSlidesPaneOpen]);
  return {
    slides,
    templateElementsBySlideId: state.templateElementsBySlideId,
    activeSlideIndex,
    canvasSize: state.canvasSize,
    sectionGroups: slideSectionGroups,
    isOpen: state.isSlidesPaneOpen,
    canEdit,
    onSelectSlide: setActiveSlideIndex,
    onSlideContextMenu: slideOps.handleSlideContextMenu,
    onMoveSlide: slideOps.handleMoveSlide,
    onAddSlide: slideOps.handleAddSlide,
    onAddSlideAfter: slideOps.handleAddSlideAfter,
    onDuplicateSlides: slideOps.handleDuplicateSlides,
    onDeleteSlides: slideOps.handleDeleteSlides,
    onHideSlides: slideOps.handleToggleHideSlides,
    onOpenLayoutForSlide,
    onCollapse,
    onAddSection: sectionOps.addSection,
    onRenameSection: sectionOps.renameSection,
    onDeleteSection: sectionOps.deleteSection,
    onMoveSectionUp: sectionOps.moveSectionUp,
    onMoveSectionDown: sectionOps.moveSectionDown,
    onToggleSectionCollapse: sectionOps.toggleSectionCollapse,
    rehearsalTimings,
    fieldContext,
    tableStyleContext
  };
}

// src/viewer/hooks/createReviewCommentsHost.ts
function createReviewCommentsHost(input) {
  const { state: s, activeSlideIndex, updateSlides, markDirty } = input;
  return {
    slides: () => s.slides,
    currentSlide: () => activeSlideIndex,
    goToSlide: (index) => s.setActiveSlideIndex(index),
    ensureCommentsOpen: () => {
      s.setSidebarPanelMode("comments");
      if (!s.isInspectorPaneOpen) {
        s.setIsInspectorPaneOpen(true);
      }
    },
    applyComments: (changes) => {
      updateSlides(
        (slides) => slides.map((slide, index) => {
          const change = changes.find((candidate) => candidate.slideIndex === index);
          return change ? { ...slide, comments: change.comments } : slide;
        })
      );
      markDirty();
    }
  };
}
function scopeLayoutOptionsToActiveSlide(options, activeSlide) {
  return pptx.scopeLayoutOptionsToSlide(options, activeSlide?.layoutPath);
}
function buildToolbarAnimationHandlers(input) {
  const { selectedElement, activeSlide, propertyHandlers, ops, history } = input;
  const handleAddAnimation = (preset, group) => {
    if (!selectedElement || !activeSlide) {
      return;
    }
    const current = activeSlide.animations ?? [];
    if (group === "motionPath") {
      propertyHandlers.handleUpdateSlide({
        animations: pptx.applyMotionPathPreset(current, selectedElement.id, preset)
      });
      return;
    }
    const existing = current.find((a) => a.elementId === selectedElement.id);
    const presetValue = preset;
    if (existing) {
      const updated = current.map(
        (a) => a.elementId === selectedElement.id ? { ...a, [group]: presetValue } : a
      );
      propertyHandlers.handleUpdateSlide({ animations: updated });
    } else {
      const newAnim = {
        elementId: selectedElement.id,
        [group]: presetValue,
        durationMs: 500,
        order: current.length,
        trigger: "onClick"
      };
      propertyHandlers.handleUpdateSlide({ animations: [...current, newAnim] });
    }
  };
  const handleRemoveAnimation = () => {
    if (!selectedElement || !activeSlide) {
      return;
    }
    const current = activeSlide.animations ?? [];
    const filtered = current.filter((a) => a.elementId !== selectedElement.id);
    propertyHandlers.handleUpdateSlide({ animations: filtered });
  };
  const handleApplyTransitionToAll = () => {
    const transition = activeSlide?.transition;
    if (!transition) {
      return;
    }
    ops.updateSlides((prev) => prev.map((sl) => ({ ...sl, transition })));
    history.markDirty();
  };
  return {
    handleAddAnimation,
    handleRemoveAnimation,
    handleTransitionChange: propertyHandlers.handleUpdateTransition,
    handleApplyTransitionToAll
  };
}

// src/viewer/hooks/useViewerBuildingBlocks-toolbar-props.ts
function buildToolbarProps(input) {
  const {
    mode,
    canEdit,
    state: s,
    selectedElement,
    activeSlide,
    activeSlideIndex,
    zoom,
    history,
    findReplace,
    manipulation,
    insertHandlers,
    exportHandlers,
    printHandlers,
    propertyHandlers,
    dialogs,
    slideOps,
    ops,
    onSetMode,
    onEnterPresenterView,
    onEnterRehearsalMode,
    onOpenSettings,
    onOpenHeaderFooter,
    onOpenShareDialog,
    onOpenFile,
    onOpenRecentFile,
    fileName,
    hiddenActions,
    viewPreferencesSync
  } = input;
  const {
    handleAddAnimation,
    handleRemoveAnimation,
    handleTransitionChange,
    handleApplyTransitionToAll
  } = buildToolbarAnimationHandlers({
    selectedElement,
    activeSlide,
    propertyHandlers,
    ops,
    history
  });
  const scopedLayoutOptions = scopeLayoutOptionsToActiveSlide(s.layoutOptions, activeSlide);
  const selectionSize = selectedElement === null ? 0 : 1;
  return {
    onPatchElement: ops.updateElementById,
    picture: {
      element: selectedElement,
      slideIndex: activeSlideIndex,
      selectedIds: s.selectedElementIds,
      editable: canEdit,
      slides: s.slides,
      loadImage: input.loadPicture,
      patch: ops.updateElementById,
      updateSlides: (update) => {
        ops.updateSlides(update);
        history.markDirty();
      }
    },
    fileName,
    mode,
    canEdit,
    isNarrowViewport: dialogs.isNarrowViewport,
    isSidebarCollapsed: !s.isSlidesPaneOpen,
    isInspectorPaneOpen: s.isInspectorPaneOpen,
    isCompactToolbarOpen: s.isCompactToolbarOpen,
    toolbarSection: s.toolbarSection,
    scale: zoom.scale,
    canUndo: history.canUndo,
    canRedo: history.canRedo,
    undoLabel: history.undoLabel,
    redoLabel: history.redoLabel,
    findReplaceOpen: findReplace.findReplaceOpen,
    selectedElement,
    tableEditorState: s.tableEditorState,
    editTemplateMode: s.editTemplateMode,
    newShapeType: s.newShapeType,
    activeTool: s.activeTool,
    drawingColor: s.drawingColor,
    drawingWidth: s.drawingWidth,
    clipboardPayload: s.clipboardPayload,
    onSetMode,
    onToggleSidebar: () => s.setIsSlidesPaneOpen((p) => !p),
    onToggleInspector: () => s.setIsInspectorPaneOpen((p) => !p),
    onOpenAnimationPanel: () => {
      s.setIsInspectorPaneOpen(true);
      s.setSidebarPanelMode("properties");
    },
    onAddAnimation: handleAddAnimation,
    onRemoveAnimation: handleRemoveAnimation,
    onCommitAnimations: (animations, timing) => propertyHandlers.handleUpdateSlide({ animations, ...timing }),
    onToggleCompactToolbar: () => s.setIsCompactToolbarOpen((p) => !p),
    onSetToolbarSection: s.setToolbarSection,
    onZoomIn: zoom.handleZoomIn,
    onZoomOut: zoom.handleZoomOut,
    onZoomToFit: zoom.handleZoomToFit,
    viewZoom: zoom.setScale ? {
      getPercent: () => zoom.scale * 100,
      setPercent: (p) => zoom.setScale?.(p / 100),
      fit: zoom.handleZoomToFit
    } : void 0,
    onUndo: history.handleUndo,
    onRedo: history.handleRedo,
    onToggleFindReplace: () => findReplace.setFindReplaceOpen(!findReplace.findReplaceOpen),
    onSetNewShapeType: s.setNewShapeType,
    onAddTextBox: insertHandlers.handleAddTextBox,
    getGraphicTarget: () => ({
      slides: s.slides,
      slideIndex: activeSlideIndex,
      canvasSize: s.canvasSize,
      themeColors: pptx.templateSchemeFromTheme(s.theme?.colorScheme),
      insert: insertHandlers.addElement,
      insertTextBox: insertHandlers.handleAddTextBox,
      commitSlides: (slides) => {
        history.markDirty();
        s.setSlides(slides);
      },
      sections: s.sections,
      insertSummary: ({ slides, sections, slideIndex }) => {
        history.markDirty();
        s.setSlides(slides);
        s.setSections(sections);
        s.setActiveSlideIndex(slideIndex);
        s.setSelectedElementId(null);
        s.setSelectedElementIds([]);
      }
    }),
    onAddShape: insertHandlers.handleAddShape,
    onAddTable: insertHandlers.handleAddTable,
    onAddChart: insertHandlers.handleAddChart,
    onOpenChartDialog: () => dialogs.setIsChartDialogOpen(true),
    onAddSmartArt: () => dialogs.setIsSmartArtDialogOpen(true),
    onAddEquation: () => {
      dialogs.setEditingEquationOmml(null);
      dialogs.setIsEquationDialogOpen(true);
    },
    onAddActionButton: insertHandlers.handleAddActionButton,
    onInsertField: insertHandlers.handleInsertField,
    onOpenHeaderFooter,
    onOpenImagePicker: input.onOpenImagePicker ?? (() => s.imageInputRef.current?.click()),
    onOpenMediaPicker: input.onOpenMediaPicker ?? (() => s.mediaInputRef.current?.click()),
    onSetActiveTool: s.setActiveTool,
    onSetDrawingColor: s.setDrawingColor,
    onSetDrawingWidth: s.setDrawingWidth,
    onSetEditTemplateMode: s.setEditTemplateMode,
    spellCheckEnabled: s.spellCheckEnabled,
    showGrid: s.showGrid,
    showRulers: s.showRulers,
    showGuides: s.showGuides,
    snapToGrid: s.snapToGrid,
    snapToShape: s.snapToShape,
    onSetSpellCheckEnabled: s.setSpellCheckEnabled,
    onSetShowGrid: s.setShowGrid,
    onSetShowRulers: s.setShowRulers,
    onSetShowGuides: viewPreferencesSync?.handleSetShowGuides ?? s.setShowGuides,
    onSetSnapToGrid: viewPreferencesSync?.handleSetSnapToGrid ?? s.setSnapToGrid,
    onSetSnapToShape: viewPreferencesSync?.handleSetSnapToShape ?? s.setSnapToShape,
    onAddGuide: dialogs.handleAddGuide,
    onAlignElements: manipulation.handleAlignElements,
    onDistributeElements: manipulation.handleDistributeElements,
    canDistribute: manipulation.canDistribute,
    onCopy: manipulation.handleCopy,
    onCut: manipulation.handleCut,
    onPaste: manipulation.handlePaste,
    onFlip: manipulation.handleFlip,
    onMoveLayer: manipulation.handleMoveLayer,
    onMoveLayerToEdge: manipulation.handleMoveLayerToEdge,
    onGroupElements: manipulation.handleGroupElements,
    onUngroupElement: manipulation.handleUngroupElement,
    onUpdateElementStyle: ops.updateSelectedShapeStyle,
    selectedCount: s.selectedElementIds.length > 0 ? s.selectedElementIds.length : selectionSize,
    selectionGroupable: manipulation.selectionGroupable,
    onOpenHyperlinkDialog: () => dialogs.setIsHyperlinkDialogOpen(true),
    onDuplicate: manipulation.handleDuplicate,
    onDelete: manipulation.handleDelete,
    onExportPng: exportHandlers.handleExportPng,
    onExportPdf: exportHandlers.handleExportPdf,
    onExportVideo: exportHandlers.handleExportVideo,
    onExportGif: exportHandlers.handleExportGif,
    onExportJson: exportHandlers.handleExportJson,
    onOpenFile,
    onOpenRecentFile,
    onCreatePresentation: (templateId) => {
      s.setSlides(pptx.createBackstagePresentation(templateId));
      s.setActiveSlideIndex(0);
      s.setSelectedElementId(null);
      s.setSelectedElementIds([]);
      s.setTemplateElementsBySlideId({});
      s.setIsDirty(true);
    },
    onOpenShareDialog,
    onSave: exportHandlers.handleSave,
    onSaveAsPptx: exportHandlers.handleSaveAsPptx,
    onSaveAsPpsx: exportHandlers.handleSaveAsPpsx,
    onSaveAsPptm: exportHandlers.handleSaveAsPptm,
    onSaveAsPpt: exportHandlers.handleSaveAsPpt,
    hasMacros: s.hasMacros,
    onCopySlideAsImage: exportHandlers.handleCopySlideAsImage,
    onPrint: printHandlers.handlePrint,
    onToggleShortcuts: () => s.setIsShortcutHelpOpen((p) => !p),
    onOpenSettings,
    onRunAccessibilityCheck: dialogs.handleRunAccessibilityCheck,
    onToggleSlideSorter: () => s.setShowSlideSorter((p) => !p),
    onGoToNormalView: () => {
      s.setShowSlideSorter(false);
      s.setShowReadingView(false);
      s.setShowOutlineView(false);
      dialogs.handleCloseMasterView();
    },
    onOpenReadingView: () => s.setShowReadingView(true),
    onOpenOutlineView: () => s.setShowOutlineView(true),
    onUpdateTextStyle: ops.updateSelectedTextStyle,
    onToggleBullets: ops.toggleSelectedBullets,
    onTransformTextCase: ops.updateSelectedTextCase,
    isOverflowMenuOpen: s.isOverflowMenuOpen,
    onSetOverflowMenuOpen: s.setIsOverflowMenuOpen,
    layoutOptions: scopedLayoutOptions,
    currentLayoutPath: activeSlide?.layoutPath,
    loadLayoutPreviews: input.loadLayoutPreviews,
    onInsertSlideFromLayout: slideOps.handleInsertSlideFromLayout,
    onInsertSlideFromTemplate: slideOps.handleInsertSlideFromTemplate,
    templateScheme: pptx.templateSchemeFromTheme(s.theme?.colorScheme),
    customShows: s.customShows,
    activeCustomShowId: s.activeCustomShowId,
    onSetActiveCustomShowId: s.setActiveCustomShowId,
    onCreateCustomShow: dialogs.handleCreateCustomShow,
    onRenameActiveCustomShow: dialogs.handleRenameActiveCustomShow,
    onDeleteActiveCustomShow: dialogs.handleDeleteActiveCustomShow,
    onToggleCurrentSlideInActiveShow: dialogs.handleToggleCurrentSlideInActiveShow,
    isCurrentSlideInActiveShow: dialogs.isCurrentSlideInActiveShow,
    onEnterMasterView: dialogs.handleEnterMasterView,
    onCloseMasterView: dialogs.handleCloseMasterView,
    onToggleVersionHistory: () => propertyHandlers.setIsVersionHistoryOpen((p) => !p),
    onOpenPasswordProtection: () => dialogs.setIsPasswordDialogOpen(true),
    onOpenDocumentProperties: () => dialogs.setIsDocPropsDialogOpen(true),
    // Design > Slide Size: the size control is the inspector's SLIDE SIZE
    // card, which the deck (no-selection) panel renders. Drop the selection so
    // that panel is what the pane shows, then open it.
    onOpenSlideSize: () => {
      s.setSelectedElementId(null);
      s.setSelectedElementIds([]);
      s.setSidebarPanelMode("properties");
      s.setIsInspectorPaneOpen(true);
    },
    onOpenFontEmbedding: () => dialogs.setIsFontEmbeddingOpen(true),
    onOpenDigitalSignatures: () => dialogs.setIsDigitalSigDialogOpen(true),
    onEnterPresenterView,
    onEnterRehearsalMode,
    onToggleThemeEditor: () => s.setIsThemeEditorOpen((p) => !p),
    isThemeEditorOpen: s.isThemeEditorOpen,
    onToggleThemeGallery: () => s.setIsThemeGalleryOpen((p) => !p),
    isThemeGalleryOpen: s.isThemeGalleryOpen,
    onCompare: propertyHandlers.handleCompare,
    onToggleComments: (ensureOpen) => {
      s.setSidebarPanelMode("comments");
      s.setIsInspectorPaneOpen(
        ensureOpen || !(s.isInspectorPaneOpen && s.sidebarPanelMode === "comments")
      );
    },
    isCommentsPanelOpen: s.isInspectorPaneOpen && s.sidebarPanelMode === "comments",
    isMobileInsertOpen: s.isMobileInsertOpen,
    onCloseMobileInsert: () => s.setIsMobileInsertOpen(false),
    slideCommentCount: activeSlide?.comments?.length ?? 0,
    reviewComments: createReviewCommentsHost({
      state: s,
      activeSlideIndex,
      updateSlides: ops.updateSlides,
      markDirty: history.markDirty
    }),
    formatPainterActive: s.formatPainterActive,
    canActivateFormatPainter: chunkK5KZYY7I_js.hasCopyableFormat(selectedElement),
    onToggleFormatPainter: () => s.setFormatPainterActive((p) => !p),
    isSelectionPaneOpen: s.isSelectionPaneOpen,
    onToggleSelectionPane: () => s.setIsSelectionPaneOpen((p) => !p),
    eyedropperActive: s.eyedropperActive,
    onToggleEyedropper: () => s.setEyedropperActive((p) => !p),
    onOpenSetUpSlideShow: () => dialogs.setIsSetUpSlideShowOpen(true),
    onOpenCustomShows: () => dialogs.setIsCustomShowsOpen(true),
    // PowerPoint's Hide Slide: skip the active slide during the show while
    // leaving it in the deck, the rail and the sorter.
    onToggleHideSlide: () => slideOps.handleToggleHideSlides([activeSlideIndex]),
    activeSlideHidden: Boolean(activeSlide?.hidden),
    onOpenBroadcastDialog: () => dialogs.setIsBroadcastDialogOpen(true),
    onToggleSubtitles: dialogs.handleToggleSubtitles,
    showSubtitles: Boolean(s.presentationProperties.showSubtitles),
    activeSlide,
    onTransitionChange: handleTransitionChange,
    onApplyTransitionToAll: handleApplyTransitionToAll,
    onApplyLayout: input.onApplyLayout,
    onResetSlide: input.onResetSlide,
    onSelectAll: () => {
      const allIds = activeSlide?.elements.map((element) => element.id) ?? [];
      if (allIds.length > 0) {
        ops.applySelection(allIds[0], allIds);
      }
    },
    presentationProperties: s.presentationProperties,
    onPresentationPropertiesChange: (updates) => {
      s.setPresentationProperties((prev) => ({ ...prev, ...updates }));
      history.markDirty();
    },
    hiddenActions
  };
}
function useDialogFlagRequest(isOpen2, handle) {
  const handleRef = React19.useRef(handle);
  handleRef.current = handle;
  React19.useEffect(() => {
    if (isOpen2) {
      handleRef.current();
    }
  }, [isOpen2]);
}
function useFileDialogPorts(input) {
  const latest = React19.useRef(input);
  latest.current = input;
  const { dialogs, request } = input;
  useDialogFlagRequest(dialogs.isPasswordDialogOpen, () => {
    dialogs.setIsPasswordDialogOpen(false);
    request({ kind: "passwordProtection" });
  });
  useDialogFlagRequest(dialogs.isDocPropsDialogOpen, () => {
    dialogs.setIsDocPropsDialogOpen(false);
    request({ kind: "documentProperties" });
  });
  useDialogFlagRequest(dialogs.isFontEmbeddingOpen, () => {
    dialogs.setIsFontEmbeddingOpen(false);
    request({ kind: "fontEmbedding" });
  });
  useDialogFlagRequest(dialogs.isDigitalSigDialogOpen, () => {
    dialogs.setIsDigitalSigDialogOpen(false);
    request({ kind: "digitalSignatures" });
  });
  const ports = React19.useRef(null);
  ports.current ??= /* @__PURE__ */ (() => {
    const now = () => latest.current;
    const markDirty = () => now().history.markDirty();
    return {
      passwordProtection: {
        input: () => ({
          openPasswordSet: now().dialogs.isPasswordProtected,
          recommendation: now().recommendation,
          hasModifyVerifier: now().hasModifyVerifier,
          customProperties: now().state.customProperties
        }),
        customProperties: () => now().state.customProperties,
        applyOpenPassword: (password) => password === null ? now().dialogs.handleRemovePassword() : now().dialogs.handleSetPassword(password),
        applyCustomProperties: (next) => now().propertyHandlers.handleUpdateCustomProperties(next),
        markDirty
      },
      documentProperties: {
        current: () => ({
          core: now().state.coreProperties ?? {},
          custom: now().state.customProperties,
          app: now().state.appProperties ?? {}
        }),
        applyUpdate: (update) => {
          const handlers = now().propertyHandlers;
          if (update.core) {
            handlers.handleUpdateCoreProperties(update.core);
          }
          if (update.custom) {
            handlers.handleUpdateCustomProperties(update.custom);
          }
          if (update.app) {
            handlers.handleUpdateAppProperties(update.app);
          }
        }
      },
      fontEmbedding: {
        input: () => ({
          embedFonts: now().dialogs.embedFontsEnabled,
          embeddedFamilies: now().state.embeddedFonts.map((font) => font.name),
          usedFamilies: now().propertyHandlers.usedFontFamilies,
          descriptor: now().dialogs.fontEmbedding
        }),
        apply: (enabled) => now().dialogs.setEmbedFontsEnabled(enabled),
        markDirty
      },
      digitalSignatures: {
        summary: () => now().state.signatures,
        content: () => now().content,
        markDirty
      }
    };
  })();
  return ports.current;
}

// src/viewer/hooks/useViewerBuildingBlocks-find-layout-actions.ts
function findReplacePort(findReplace) {
  return {
    open: findReplace.findReplaceOpen,
    setOpen: findReplace.setFindReplaceOpen,
    query: findReplace.findQuery,
    replacement: findReplace.replaceQuery,
    options: {
      matchCase: findReplace.findMatchCase,
      includeNotes: findReplace.findIncludeNotes,
      includeChartTitles: findReplace.findIncludeChartTitles,
      includeChartData: findReplace.findIncludeChartData
    },
    matches: findReplace.findResults,
    currentIndex: findReplace.findResultIndex,
    setQuery: findReplace.setFindQuery,
    setReplacement: findReplace.setReplaceQuery,
    setOptions: (change) => {
      if (change.matchCase !== void 0) {
        findReplace.setFindMatchCase(change.matchCase);
      }
      if (change.includeNotes !== void 0) {
        findReplace.setFindIncludeNotes(change.includeNotes);
      }
      if (change.includeChartTitles !== void 0) {
        findReplace.setFindIncludeChartTitles(change.includeChartTitles);
      }
      if (change.includeChartData !== void 0) {
        findReplace.setFindIncludeChartData(change.includeChartData);
      }
    },
    find: findReplace.performFind,
    navigate: (delta) => findReplace.navigateFindResult(delta),
    replaceCurrent: findReplace.handleReplace,
    replaceAll: findReplace.handleReplaceAll
  };
}
function useShowDialogPorts(input) {
  const { state, dialogs, presentation, session } = input;
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const latest = React19.useRef({ ...input, t });
  latest.current = { ...input, t };
  const showsRef = React19.useRef(state.customShows);
  showsRef.current = state.customShows;
  const [startRequest, setStartRequest] = React19.useState(0);
  useDialogFlagRequest(dialogs.isSetUpSlideShowOpen, () => {
    dialogs.setIsSetUpSlideShowOpen(false);
    session.request({ kind: "setUpSlideShow" });
  });
  useDialogFlagRequest(dialogs.isCustomShowsOpen, () => {
    dialogs.setIsCustomShowsOpen(false);
    session.request({ kind: "customShows" });
  });
  useDialogFlagRequest(
    dialogs.isBroadcastDialogOpen,
    () => dialogs.setIsBroadcastDialogOpen(false)
  );
  const shortcutsOpen = state.isShortcutHelpOpen;
  const firstShortcutsRender = React19.useRef(true);
  React19.useEffect(() => {
    if (firstShortcutsRender.current) {
      firstShortcutsRender.current = false;
      return;
    }
    session.announce({ kind: "shortcuts", open: shortcutsOpen }, shortcutsOpen);
  }, [shortcutsOpen, session]);
  React19.useEffect(() => {
    if (startRequest > 0) {
      presentation.enterPresentModeFromBeginning();
    }
  }, [startRequest]);
  const ports = React19.useRef(null);
  ports.current ??= /* @__PURE__ */ (() => {
    const now = () => latest.current;
    return {
      setUpSlideShow: {
        presentationProperties: () => now().state.presentationProperties,
        slideCount: () => now().slides.length,
        customShows: () => now().state.customShows,
        save: (settings) => now().dialogs.handleSaveSlideShowSettings(settings)
      },
      customShows: {
        customShows: () => showsRef.current,
        slides: () => now().slides,
        activeId: () => now().state.activeCustomShowId,
        commit: (shows, slides) => {
          showsRef.current = shows;
          now().dialogs.handleCommitCustomShows(shows, slides);
        },
        start: (id) => {
          now().state.setActiveCustomShowId(id);
          setStartRequest((count) => count + 1);
        }
      },
      shortcuts: {
        open: () => now().state.isShortcutHelpOpen,
        setOpen: (open) => now().state.setIsShortcutHelpOpen(open),
        toggle: () => now().state.setIsShortcutHelpOpen((open) => !open),
        translate: (key) => now().t(key)
      }
    };
  })();
  return ports.current;
}

// src/viewer/hooks/useViewerBuildingBlocksActions.ts
function useViewerBuildingBlocksActions(input) {
  const { state, dialogs, activeSlide, handlerRef } = input;
  const selectedElement = state.selectedElements[0] ?? null;
  const scopedLayouts = React19.useMemo(
    () => scopeLayoutOptionsToActiveSlide(state.layoutOptions, activeSlide),
    [state.layoutOptions, activeSlide]
  );
  const layoutSwitching = useLayoutSwitching({
    handler: handlerRef.current,
    slides: input.slides,
    activeSlideIndex: input.activeSlideIndex,
    ops: input.editorOps.ops,
    history: input.history,
    onTemplateElementsChanged: (slideId, elements) => state.setTemplateElementsBySlideId((prev) => ({ ...prev, [slideId]: elements }))
  });
  const availabilityInput = {
    ready: !state.loading && !state.error,
    hasActiveSlide: Boolean(activeSlide),
    canEdit: input.canEdit,
    editing: input.mode === "edit",
    canInsert: input.canInsert,
    hasSelection: selectedElement !== null,
    selectionHasHyperlink: Boolean(selectedElement?.actionClick),
    selectionHasEquation: pptx.selectionEquation(selectedElement) !== null,
    layoutCount: scopedLayouts.length,
    hasCurrentLayout: pptx.resetSlideLayoutPath(activeSlide) !== void 0,
    hasHandler: handlerRef.current !== null
  };
  const next = { ...input, availabilityInput, scopedLayouts, layoutSwitching, selectedElement };
  const latest = React19.useRef(next);
  latest.current = next;
  const sessionRef = React19.useRef(null);
  sessionRef.current ??= pptx.createPptxBuildingBlockSession(createReactPort(latest));
  const session = sessionRef.current;
  useController(session.requests);
  const fileDialogPorts = useFileDialogPorts({
    state,
    dialogs,
    propertyHandlers: input.propertyHandlers,
    history: input.history,
    content: input.content,
    recommendation: input.readOnlyRecommendation,
    hasModifyVerifier: input.hasModifyVerifier,
    request: (request) => void session.request(request)
  });
  const showDialogPorts = useShowDialogPorts({
    state,
    dialogs,
    presentation: input.presentation,
    slides: input.slides,
    session
  });
  const registered = React19.useRef(false);
  if (!registered.current) {
    registered.current = true;
    pptx.registerBuildingBlockGroups(session, { ...fileDialogPorts, ...showDialogPorts });
  }
  useDialogFlagRequest(dialogs.isHyperlinkDialogOpen, () => {
    dialogs.setIsHyperlinkDialogOpen(false);
    session.request({ kind: "hyperlink" });
  });
  useDialogFlagRequest(dialogs.isSmartArtDialogOpen, () => {
    dialogs.setIsSmartArtDialogOpen(false);
    session.request({ kind: "smartArt" });
  });
  useDialogFlagRequest(dialogs.isEquationDialogOpen, () => {
    const existingOmml = dialogs.editingEquationOmml;
    dialogs.setIsEquationDialogOpen(false);
    dialogs.setEditingEquationOmml(null);
    session.request({ kind: "equation", existingOmml });
  });
  useDialogFlagRequest(dialogs.isChartDialogOpen, () => {
    dialogs.setIsChartDialogOpen(false);
    session.request({ kind: "chart" });
  });
  return {
    actions: session.actions(),
    session,
    requestImagePicker: () => void session.request({ kind: "image" }),
    requestMediaPicker: () => void session.request({ kind: "media" }),
    applyLayout: (path) => void session.applyLayout(path),
    resetSlide: () => void session.resetSlide(),
    loadLayoutPreviews: layoutSwitching.loadLayoutPreviews
  };
}
function createReactPort(latest) {
  const insert = () => latest.current.editorOps.insertHandlers;
  return {
    availabilityInput: () => latest.current.availabilityInput,
    fileLimits: () => latest.current.fileLimits,
    onRequest: (request) => latest.current.onRequest?.(request),
    onCancel: () => latest.current.state.setIsShortcutHelpOpen(false),
    target: () => ({
      deck: latest.current.handlerRef.current,
      slideId: latest.current.activeSlide?.id,
      slideIndex: latest.current.activeSlideIndex
    }),
    canvasSize: () => latest.current.state.canvasSize,
    selectedElement: () => latest.current.selectedElement,
    slideCount: () => latest.current.slides.length,
    activeSlide: () => latest.current.activeSlide,
    scopedLayouts: () => latest.current.scopedLayouts,
    addElement: (element) => insert().addElement(element),
    insertMediaFile: (file, sameTarget) => insert().insertMediaFile(file, sameTarget),
    applyHyperlink: (data) => insert().applyHyperlink(data),
    removeHyperlink: () => insert().removeHyperlink(),
    insertSmartArt: (layout, items) => insert().handleInsertSmartArt(layout, items),
    insertChart: (kind, options) => insert().handleAddChart(kind, options),
    insertEquation: (omml) => insert().handleInsertEquation(omml),
    updateEquation: (omml) => insert().handleUpdateEquation(omml),
    findReplace: () => findReplacePort(latest.current.editorOps.findReplace),
    applyLayout: (path) => latest.current.layoutSwitching.applyLayout(path)
  };
}
function CollaborationCursorOverlay({
  collaboration,
  activeSlideIndex,
  canvasWidth,
  canvasHeight,
  selectedElementId
}) {
  const context = useCollaboration();
  const collab = collaboration === void 0 ? context : collaboration;
  const broadcastPresence = collab?.broadcastPresence;
  const containerRef = React19.useRef(null);
  React19.useEffect(() => {
    broadcastPresence?.({
      selectedElementId: selectedElementId ?? void 0,
      activeSlideIndex
    });
  }, [broadcastPresence, selectedElementId, activeSlideIndex]);
  React19.useEffect(() => {
    if (!broadcastPresence) {
      return;
    }
    const parent = containerRef.current?.parentElement;
    if (!parent) {
      return;
    }
    const handler = (e) => {
      const rect = parent.getBoundingClientRect();
      const x = (e.clientX - rect.left) / rect.width * canvasWidth;
      const y = (e.clientY - rect.top) / rect.height * canvasHeight;
      broadcastPresence({
        cursorX: x,
        cursorY: y,
        activeSlideIndex
      });
    };
    parent.addEventListener("pointermove", handler);
    return () => parent.removeEventListener("pointermove", handler);
  }, [broadcastPresence, canvasWidth, canvasHeight, activeSlideIndex]);
  if (!collab) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      ref: containerRef,
      "data-testid": "collab-pointer-tracker",
      "data-export-ignore": "true",
      style: { display: "contents" },
      children: /* @__PURE__ */ jsxRuntime.jsx(
        RemoteUserCursors,
        {
          remoteUsers: collab.remoteUsers,
          activeSlideIndex,
          canvasWidth,
          canvasHeight
        }
      )
    }
  );
}
function RemoteSelectionOverlay({
  collaboration,
  elements,
  activeSlideIndex
}) {
  const context = useCollaboration();
  const collab = collaboration === void 0 ? context : collaboration;
  if (!collab) {
    return null;
  }
  const elementMap = /* @__PURE__ */ new Map();
  for (const el of elements) {
    elementMap.set(el.id, el);
  }
  const selections = [];
  for (const user of collab.remoteUsers) {
    if (user.activeSlideIndex === activeSlideIndex && user.selectedElementId) {
      const el = elementMap.get(user.selectedElementId);
      if (el) {
        selections.push({
          userName: user.userName,
          userColor: user.userColor,
          element: el
        });
      }
    }
  }
  if (selections.length === 0) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(jsxRuntime.Fragment, { children: selections.map((sel) => /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      "data-testid": `remote-selection-${sel.element.id}`,
      "data-pptx-remote-selection": sel.element.id,
      "data-export-ignore": "true",
      className: "absolute pointer-events-none",
      style: {
        left: sel.element.x,
        top: sel.element.y,
        width: sel.element.width,
        height: sel.element.height,
        zIndex: 9997,
        border: `2px solid ${sel.userColor}`,
        borderRadius: 2
      },
      children: /* @__PURE__ */ jsxRuntime.jsx(
        "span",
        {
          className: "absolute -top-5 left-0 px-1 py-0.5 text-[9px] font-medium text-white rounded-sm whitespace-nowrap leading-none",
          style: { backgroundColor: sel.userColor },
          children: sel.userName
        }
      )
    },
    `remote-sel-${sel.element.id}`
  )) });
}
function useCollaborationDocumentSync(input) {
  const { collaboration, history, ...state } = input;
  const latest = React19.useRef(input);
  latest.current = input;
  const getSourceBytes = React19.useCallback(() => {
    const bytes = latest.current.content;
    return bytes instanceof Uint8Array ? bytes : bytes ? new Uint8Array(bytes) : null;
  }, []);
  const getSaveOptions = React19.useCallback(() => pptx.buildDeckSaveOptions(latest.current.deckSaveState), []);
  const config = collaboration?.config;
  const doc = collaboration?.doc;
  const status = collaboration?.status;
  const preserveAcceptedEdits = React19.useCallback((detachingDoc) => {
    const current = latest.current;
    const session = current.collaboration;
    if (session?.doc === detachingDoc && !session.config.externalSession && (session.status !== "connected" || !session.synced || session.config.role === "viewer")) {
      current.setSlides(pptx.readSlidesFromYDoc(detachingDoc));
    }
  }, []);
  const isConnected = config?.externalSession ? Boolean(collaboration?.doc) : collaboration?.status === "connected";
  const historyReady = pptx.collaborationHistoryReady({
    hasDoc: Boolean(doc),
    external: Boolean(config?.externalSession),
    connected: isConnected && !config?.externalSession,
    synced: collaboration?.synced ?? false,
    viewer: config?.role === "viewer"
  });
  const attachCollaboration = history?.attachCollaboration;
  React19.useEffect(() => {
    if (!attachCollaboration || !doc || !historyReady) {
      return;
    }
    return pptx.bindCollaborationHistory({ attachCollaboration }, doc, collabModules.loadYjs);
  }, [attachCollaboration, doc, historyReady]);
  useYjsDocumentSync({
    ...state,
    doc: collaboration?.doc ?? null,
    isConnected,
    isSynced: collaboration?.synced ?? false,
    config,
    livePatcher: state.livePatcher,
    getSourceBytes,
    getSaveOptions,
    ...collaboration?.reportWriteBack ? { onWriteBackStatus: collaboration.reportWriteBack } : {}
  });
  const initialized = useCollaborationLivePatch({
    patcher: state.livePatcher,
    externalSession: config?.externalSession,
    doc: collaboration?.doc ?? null,
    isConnected: isConnected && config?.role !== "viewer",
    isSynced: collaboration?.synced ?? false,
    onBeforeDetach: preserveAcceptedEdits
  });
  React19.useEffect(() => {
    if (!config?.externalSession || !doc) {
      latest.current.onReadOnlyChange?.(
        config?.externalSession ? status !== "error" : Boolean(config) && status !== "error" && (!initialized || Boolean(doc) && config?.role === "viewer")
      );
    }
  }, [doc, config, status, initialized]);
}
function useViewerBuildingBlocksCollaboration(input) {
  const { state, activeSlideIndex } = input.core;
  const collaboration = useCollaborativeState({
    config: input.config,
    canvasWidth: state.canvasSize.width,
    canvasHeight: state.canvasSize.height
  });
  useCollaborationDocumentSync({
    collaboration,
    history: input.core.history,
    content: input.content,
    slides: state.slides,
    setSlides: state.setSlides,
    templateElementsBySlideId: state.templateElementsBySlideId,
    loadVersion: input.loadVersion,
    loadOrigin: input.loadOrigin,
    livePatcher: state.livePatcher,
    onReadOnlyChange: input.onReadOnlyChange,
    mediaDataUrls: state.mediaDataUrls,
    deckSaveState: {
      ...state,
      embedFonts: input.embedFonts,
      slideSize: pptx.resolveSlideSizeSelection({
        current: state.slideSizeEmu,
        canvas: state.canvasSize
      }).size
    }
  });
  const overlay = collaboration ? /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      RemoteSelectionOverlay,
      {
        collaboration,
        elements: state.slides[activeSlideIndex]?.elements ?? [],
        activeSlideIndex
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx(
      CollaborationCursorOverlay,
      {
        collaboration,
        activeSlideIndex,
        selectedElementId: state.selectedElementId,
        canvasWidth: state.canvasSize.width,
        canvasHeight: state.canvasSize.height
      }
    )
  ] }) : void 0;
  return { collaboration, overlay };
}
function useViewerBuildingBlocksCore(input) {
  const { content} = input;
  const state = useViewerState({
    inspectorInitiallyOpen: input.inspectorInitiallyOpen
  });
  const {
    containerRef,
    mode,
    slides,
    canvasSize,
    loading,
    error,
    activeSlideIndex,
    selectedElementId,
    selectedElementIds,
    templateElementsBySlideId,
    activeSlide,
    selectedElement
  } = state;
  const hasActivePointerInteraction = React19.useCallback(
    () => Boolean(
      state.dragStateRef.current || state.resizeStateRef.current || state.marqueeStateRef.current || state.shapeAdjustmentDragStateRef.current || state.isDrawingRef.current || state.cropSessionRef.current
    ),
    [
      state.dragStateRef,
      state.resizeStateRef,
      state.marqueeStateRef,
      state.shapeAdjustmentDragStateRef,
      state.isDrawingRef,
      state.cropSessionRef
    ]
  );
  const zoom = useZoomViewport({
    canvasSize,
    selectedElements: state.selectedElements,
    fitPadding: input.fitPadding,
    maxFitScale: input.maxFitScale,
    // Nothing to select in a read-only view, so a plain drag pans instead.
    dragPans: mode === "preview",
    activeSlideId: activeSlide?.id
  });
  const { options: viewerOptions, optionsStore } = useViewerOptions();
  const { setIsDirty } = state;
  const markDocumentDirty = React19.useCallback(() => {
    setIsDirty(true);
  }, [setIsDirty]);
  const history = useEditorHistory({
    slides,
    slidesRef: state.slidesRef,
    sections: state.sections,
    setSections: state.setSections,
    canvasSize,
    activeSlideIndex,
    templateElementsBySlideId,
    editTemplateMode: state.editTemplateMode,
    headerFooter: state.headerFooter,
    loading,
    error,
    maxHistoryEntries: pptx.resolveHistoryDepth(viewerOptions),
    hasActivePointerInteraction,
    pointerCommitNonce: state.pointerCommitNonce,
    onDirty: markDocumentDirty,
    setSlides: state.setSlides,
    setCanvasSize: state.setCanvasSize,
    setActiveSlideIndex: state.setActiveSlideIndex,
    setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
    setSelectedElementId: state.setSelectedElementId,
    setSelectedElementIds: state.setSelectedElementIds,
    setEditTemplateMode: state.setEditTemplateMode,
    setHeaderFooter: state.setHeaderFooter
  });
  const { gridSpacingPx, visibleSlideIndexes, masterPseudoSlide, slideSectionGroups } = useDerivedSlideState({
    slides,
    sections: state.sections,
    customShows: state.customShows,
    activeCustomShowId: state.activeCustomShowId,
    presentationProperties: state.presentationProperties,
    mode,
    activeLayout: state.activeLayout,
    activeMaster: state.activeMaster,
    documentGridSpacing: state.viewProperties?.gridSpacing
  });
  const themeColorMap = React19.useMemo(
    () => state.theme?.colorScheme ? pptx$1.buildThemeColorMap(state.theme.colorScheme) : void 0,
    [state.theme?.colorScheme]
  );
  const { presentation, annotations, actionSoundHandlerRef, setExitModeHandler } = usePresentationSetup({
    mode,
    slides,
    templateElementsBySlideId,
    visibleSlideIndexes,
    canvasSize,
    themeColorMap,
    endWithBlackSlide: viewerOptions.advanced.slideShowEndWithBlackSlide,
    // File > Options > Advanced > "Prompt to keep ink annotations when
    // exiting" / "Show popup toolbar" while presenting.
    promptKeepInkAnnotations: viewerOptions.advanced.slideShowPromptKeepInkAnnotations,
    popupToolbarEnabled: viewerOptions.advanced.slideShowShowPopupToolbar,
    activeSlideIndex,
    containerRef,
    content,
    mediaDataUrls: state.mediaDataUrls,
    presentationProperties: state.presentationProperties,
    setMode: state.setMode,
    setActiveSlideIndex: state.setActiveSlideIndex,
    setSlides: state.setSlides,
    history,
    ...input.presenterSession ? { presenterSession: input.presenterSession } : {},
    // PowerPoint's bare `J` during a show toggles live captions.
    onToggleSubtitles: () => state.setPresentationProperties((prev) => ({
      ...prev,
      showSubtitles: !prev.showSubtitles
    }))
  });
  return {
    state,
    mode,
    slides,
    loading,
    error,
    activeSlideIndex,
    activeSlide,
    selectedElement,
    zoom,
    history,
    presentation,
    annotations,
    actionSoundHandlerRef,
    setExitModeHandler,
    masterPseudoSlide,
    gridSpacingPx,
    slideSectionGroups,
    // Multiplied against the pre-existing 2x baseline; see the matching
    // comment in `PowerPointViewer.tsx`.
    imageExportScale: 2 * pptx.resolveImageResolutionScale(viewerOptions),
    imageResolutionScale: pptx.resolveImageResolutionScale(viewerOptions),
    pdfExportSettings: pptx.resolvePdfExportSettings(viewerOptions),
    viewerOptions,
    optionsStore
  };
}
var SIGNATURE_ICONS = {
  "shield-check": lu.LuShieldCheck,
  "shield-alert": lu.LuShieldAlert,
  "shield-x": lu.LuShieldX,
  "shield-question": lu.LuShieldQuestion
};
var SIGNATURE_BADGE_TONE = {
  success: "bg-green-900/30 border-green-700/40 text-green-300 hover:bg-green-900/50",
  caution: "bg-amber-900/30 border-amber-700/40 text-amber-300 hover:bg-amber-900/50",
  danger: "bg-red-900/30 border-red-700/40 text-red-300 hover:bg-red-900/50",
  neutral: "bg-muted/30 border-border/40 text-muted-foreground hover:bg-muted/50"
};
var SIGNATURE_BANNER_TONE = {
  success: "bg-green-900/20 border-green-700/30 text-green-200",
  caution: "bg-amber-900/20 border-amber-700/30 text-amber-200",
  danger: "bg-red-900/20 border-red-700/30 text-red-200",
  neutral: "bg-muted/30 border-border/40 text-muted-foreground"
};
var SIGNATURE_ICON_TONE = {
  success: "text-green-400",
  caution: "text-amber-400",
  danger: "text-red-400",
  neutral: "text-muted-foreground"
};
function useSignatureStatusView(summary) {
  const { locale } = chunkK5KZYY7I_js.useTranslation();
  return React19.useMemo(() => pptx.signatureStatusView(summary, locale), [summary, locale]);
}

// src/viewer/hooks/useCompatibilityToastsState.ts
function useCompatibilityToastsState() {
  const [toasts, setToasts] = React19.useState([]);
  const dismiss = React19.useCallback((id) => {
    setToasts((prev) => prev.filter((toast) => toast.id !== id));
  }, []);
  const dismissAll = React19.useCallback(() => {
    setToasts([]);
  }, []);
  return { toasts, setToasts, dismiss, dismissAll };
}
function useRemoteValueToast(slides, setToasts) {
  const [notice] = React19.useState(pptx.createRemoteValueNotifier);
  React19.useEffect(() => {
    const toast = notice(slides);
    if (toast) {
      setToasts((prev) => [toast, ...prev.filter((entry) => entry.id !== toast.id)]);
    }
  }, [notice, slides, setToasts]);
}
function useCollaborationRefusalToast(refusal, setToasts) {
  React19.useEffect(() => {
    if (!refusal) {
      return;
    }
    const toast = pptx.collaborationRefusalToast(refusal);
    setToasts((prev) => [toast, ...prev.filter((entry) => entry.id !== toast.id)]);
  }, [refusal, setToasts]);
}
function useSignatureNotice(signatures, stack) {
  const view = useSignatureStatusView(signatures);
  const [dismissedFor, setDismissedFor] = React19.useState();
  const notice = dismissedFor === signatures ? void 0 : pptx.signatureLoadNotice(view);
  const { toasts: stored, dismiss: dismissStored, dismissAll: dismissAllStored } = stack;
  const toasts = React19.useMemo(() => notice ? [notice, ...stored] : stored, [notice, stored]);
  const dismiss = React19.useCallback(
    (id) => {
      if (id === notice?.id) setDismissedFor(signatures);
      else dismissStored(id);
    },
    [notice, signatures, dismissStored]
  );
  const dismissAll = React19.useCallback(() => {
    setDismissedFor(signatures);
    dismissAllStored();
  }, [signatures, dismissAllStored]);
  return { toasts, dismiss, dismissAll };
}
var NO_CONSENT = { content: null, enabled: false, closed: false };
function useExternalContentConsent(content, host, options, drawn) {
  const [consent, setConsent] = React19.useState(NO_CONSENT);
  const own = consent.content === content;
  const view = pptx.resolveExternalContentView({
    host,
    options,
    enabled: own && consent.enabled,
    closed: own && consent.closed,
    content: drawn
  });
  const enable = React19.useCallback(
    () => setConsent((previous) => ({ ...ownConsent(previous, content), enabled: true })),
    [content]
  );
  const close = React19.useCallback(
    () => setConsent((previous) => ({ ...ownConsent(previous, content), closed: true })),
    [content]
  );
  return { ...view, enable, close };
}
function ownConsent(previous, content) {
  return previous.content === content ? previous : { ...NO_CONSENT, content };
}
function useReadOnlyRecommendationState(content) {
  const [recommendation, setRecommendation] = React19.useState(
    () => pptx.readOnlyRecommendation(void 0)
  );
  const [modifyVerifier, setModifyVerifier] = React19.useState(void 0);
  const [session, setSession] = React19.useState(pptx.INITIAL_READ_ONLY_SESSION);
  const latestSession = React19.useRef(session);
  const store = React19.useMemo(
    () => ({
      get: () => latestSession.current,
      set: (next) => {
        latestSession.current = next;
        setSession(next);
      }
    }),
    []
  );
  const actions = React19.useMemo(
    () => pptx.readOnlySessionActions(store, {
      recommendation: () => recommendation,
      modifyVerifier: () => modifyVerifier
    }),
    [store, recommendation, modifyVerifier]
  );
  React19.useEffect(() => {
    pptx.applyReadOnlySessionEvent(store, { type: "reset" });
  }, [content, store]);
  return {
    recommendation,
    setRecommendation,
    setModifyVerifier,
    /** The deck's raw `p:modifyVerifier`, for reporting protection state. */
    modifyVerifier,
    /** Whether the viewer's `canEdit` should be forced off. */
    locked: pptx.readOnlyLocked(recommendation, session),
    bannerVisible: pptx.readOnlyBannerVisible(recommendation, session),
    /** The banner's "Edit anyway": opens the password prompt when one is required, else unlocks. */
    editAnyway: actions.editAnyway,
    dismiss: actions.dismiss,
    /** Whether the inline password prompt should render in place of the banner's buttons. */
    passwordPromptOpen: session.passwordPromptOpen,
    /** Reason the last password attempt failed, or null before any attempt / after success. */
    passwordError: session.passwordError,
    /** True while `submitPassword`'s check is in flight (disables the form). */
    checkingPassword: session.checkingPassword,
    /** Check `password` against the deck's `modifyVerifier`; unlocks on a match. */
    submitPassword: actions.submitPassword,
    cancelPasswordPrompt: actions.cancelPassword
  };
}
function useViewPreferencesSync(input) {
  const {
    loadVersion,
    viewProperties,
    setViewProperties,
    snapToGrid,
    setSnapToGrid,
    snapToShape,
    setSnapToShape,
    showGuides,
    setShowGuides
  } = input;
  React19.useEffect(() => {
    const seeded = pptx.viewerPreferencesFromViewProperties(
      { viewProperties },
      { ...pptx.DEFAULT_VIEWER_PREFERENCES, snapToGrid, snapToObjects: snapToShape, showGuides }
    );
    setSnapToGrid(seeded.snapToGrid);
    setSnapToShape(seeded.snapToObjects ?? snapToShape);
    setShowGuides(seeded.showGuides ?? showGuides);
  }, [loadVersion]);
  const patchViewProperties = React19.useCallback(
    (prefsOverride) => {
      setViewProperties((prev) => {
        const merged = {
          ...pptx.DEFAULT_VIEWER_PREFERENCES,
          snapToGrid,
          snapToObjects: snapToShape,
          showGuides,
          gridSpacingCx: prev?.gridSpacing?.cx,
          gridSpacingCy: prev?.gridSpacing?.cy,
          ...prefsOverride
        };
        const patch = pptx.viewPropertiesPatchFromPreferences(merged);
        return {
          ...prev,
          slideViewPr: { ...prev?.slideViewPr, ...patch.slideViewPr },
          ...patch.gridSpacing ? { gridSpacing: patch.gridSpacing } : {}
        };
      });
    },
    [setViewProperties, snapToGrid, snapToShape, showGuides]
  );
  const handleSetSnapToGrid = React19.useCallback(
    (value) => {
      setSnapToGrid(value);
      patchViewProperties({ snapToGrid: value });
    },
    [setSnapToGrid, patchViewProperties]
  );
  const handleSetSnapToShape = React19.useCallback(
    (value) => {
      setSnapToShape(value);
      patchViewProperties({ snapToObjects: value });
    },
    [setSnapToShape, patchViewProperties]
  );
  const handleSetShowGuides = React19.useCallback(
    (value) => {
      setShowGuides(value);
      patchViewProperties({ showGuides: value });
    },
    [setShowGuides, patchViewProperties]
  );
  return { handleSetSnapToGrid, handleSetSnapToShape, handleSetShowGuides };
}

// src/viewer/hooks/useViewerBuildingBlocksState.ts
function useViewerBuildingBlocksState(input) {
  const { core, content, canEdit, filePath, autosaveEnabled, userName, handle, setContent } = input;
  const { initialSlide, googleFonts, listConversionScope, allowExternalContent, limits } = input;
  const hostLockedRef = React19.useRef(false);
  const { optionsStore } = core;
  const fontDownloadLock = pptx.hostFontDownloadLock(googleFonts);
  React19.useLayoutEffect(() => {
    const anyLock = allowExternalContent !== void 0 || fontDownloadLock !== void 0;
    if (!anyLock && !hostLockedRef.current) {
      return;
    }
    hostLockedRef.current = anyLock;
    const locked = pptx.lockExternalContentSetting({}, allowExternalContent);
    optionsStore.setConstraints({
      locked: fontDownloadLock === void 0 ? locked : { ...locked, [pptx.FONT_DOWNLOAD_SETTING_ID]: fontDownloadLock }
    });
  }, [optionsStore, allowExternalContent, fontDownloadLock]);
  const {
    onContentChange,
    onDirtyChange,
    onActiveSlideChange,
    onModeChange,
    onZoomChange,
    onSelectionChange,
    onSlideCountChange,
    onPdfExportReport
  } = input;
  const {
    state,
    mode,
    slides,
    loading,
    error,
    activeSlideIndex,
    activeSlide,
    selectedElement,
    zoom,
    history,
    presentation,
    annotations,
    actionSoundHandlerRef,
    gridSpacingPx,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings,
    setExitModeHandler,
    viewerOptions
  } = core;
  const dialogs = useViewerDialogs({
    mode,
    slides,
    activeSlide,
    canvasSize: state.canvasSize,
    containerRef: state.containerRef,
    customShows: state.customShows,
    activeCustomShowId: state.activeCustomShowId,
    setCustomShows: state.setCustomShows,
    setActiveCustomShowId: state.setActiveCustomShowId,
    setSlides: state.setSlides,
    setGuides: state.setGuides,
    setPresentationProperties: state.setPresentationProperties,
    setAccessibilityIssues: state.setAccessibilityIssues,
    setIsAccessibilityPanelOpen: state.setIsAccessibilityPanelOpen,
    setMode: state.setMode,
    setPreMasterMode: state.setPreMasterMode,
    setActiveMasterIndex: state.setActiveMasterIndex,
    setActiveLayoutIndex: state.setActiveLayoutIndex,
    setSelectedElementId: state.setSelectedElementId,
    setSelectedElementIds: state.setSelectedElementIds,
    preMasterMode: state.preMasterMode,
    signatures: state.signatures,
    isDirty: state.isDirty,
    history,
    embeddedFontFamilies: state.embeddedFonts.map((font) => font.name)
  });
  const readOnlyRec = useReadOnlyRecommendationState(content);
  const compatToastsState = useCompatibilityToastsState();
  useRemoteValueToast(slides, compatToastsState.setToasts);
  useClearSelectionOnSlideChange(state, activeSlideIndex);
  const editorOps = useEditorOperations({
    state,
    history,
    zoom,
    mode,
    canEdit,
    slides,
    activeSlide,
    activeSlideIndex,
    selectedElement,
    selectedElementId: state.selectedElementId,
    selectedElementIds: state.selectedElementIds,
    canvasSize: state.canvasSize,
    dialogs,
    presentation,
    userName,
    handlerRef: actionSoundHandlerRef,
    listConversionScope
  });
  const canInsertElement = !readOnlyRec.locked && !viewerOptions.trust.openInProtectedView;
  const externalContent = useExternalContentConsent(content, allowExternalContent, viewerOptions, [
    slides,
    state.templateElementsBySlideId,
    state.tableStyleMap
  ]);
  const {
    exportHandlers,
    printHandlers,
    propertyHandlers,
    handleSetMode,
    handleEnterPresenterView,
    handleEnterRehearsalMode,
    autosaveStatus,
    loadVersion,
    handlerRef: integrationHandlerRef,
    hostFontFamilies
  } = useViewerIntegration({
    state,
    zoom,
    history,
    presentation,
    annotations,
    actionSoundHandlerRef,
    editorOps,
    dialogs,
    gridSpacingPx,
    content,
    filePath,
    autosaveEnabled,
    initialSlide,
    // Host `googleFonts` first, else Trust Center > "Download fonts", as in `PowerPointViewer`.
    googleFonts: pptx.resolveEffectiveGoogleFonts(googleFonts, viewerOptions),
    limits,
    fonts: input.fonts,
    // The model keeps the linked addresses; the blocks draw them per `externalContent.allowed`.
    allowExternalImages: true,
    setReadOnlyRecommendation: readOnlyRec.setRecommendation,
    setModifyVerifier: readOnlyRec.setModifyVerifier,
    canInsertElement,
    setCompatToasts: compatToastsState.setToasts,
    canEdit,
    promptKeepInkAnnotations: viewerOptions.advanced.slideShowPromptKeepInkAnnotations,
    imageExportScale,
    imageResolutionScale,
    pdfExportSettings,
    mode,
    slides,
    activeSlide,
    activeSlideIndex,
    canvasSize: state.canvasSize,
    loading,
    error,
    ref: handle ?? null,
    setContent,
    onContentChange,
    onDirtyChange,
    onActiveSlideChange,
    onModeChange,
    onZoomChange,
    onSelectionChange,
    onSlideCountChange,
    onPdfExportReport
  });
  setExitModeHandler(handleSetMode);
  const viewPreferencesSync = useViewPreferencesSync({
    loadVersion,
    viewProperties: state.viewProperties,
    setViewProperties: state.setViewProperties,
    snapToGrid: state.snapToGrid,
    setSnapToGrid: state.setSnapToGrid,
    snapToShape: state.snapToShape,
    setSnapToShape: state.setSnapToShape,
    showGuides: state.showGuides,
    setShowGuides: state.setShowGuides
  });
  return {
    loadVersion,
    canInsertElement,
    readOnlyRecommendation: readOnlyRec.recommendation,
    hasModifyVerifier: readOnlyRec.modifyVerifier !== void 0,
    externalContent: {
      barVisible: externalContent.barVisible,
      allowed: externalContent.allowed,
      enable: externalContent.enable,
      close: externalContent.close
    },
    handlerRef: integrationHandlerRef,
    dialogs,
    editorOps,
    exportHandlers,
    printHandlers,
    propertyHandlers,
    handleSetMode,
    handleEnterPresenterView,
    handleEnterRehearsalMode,
    autosaveStatus,
    hostFontFamilies,
    viewPreferencesSync
  };
}

// src/viewer/hooks/useViewerBuildingBlocks.ts
function useViewerBuildingBlocks(input) {
  const {
    content: incomingContent,
    canEdit: requestedCanEdit = false,
    filePath,
    fileName,
    initialSlide,
    googleFonts,
    fonts,
    listConversionScope,
    allowExternalContent,
    limits,
    autosaveEnabled = true,
    userName,
    hiddenActions,
    handle,
    onContentChange,
    onDirtyChange,
    onActiveSlideChange,
    onModeChange,
    onZoomChange,
    onSelectionChange,
    onSlideCountChange,
    onOpenSettings,
    onOpenHeaderFooter,
    onOpenShareDialog,
    onOpenLayoutGallery
  } = input;
  const collaborationConfig = pptx.resolveCollaborationConfig(input.collaboration);
  const [collaborationReadOnly, setCollaborationReadOnly] = React19.useState(Boolean(collaborationConfig));
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const [content, setContent] = React19.useState(incomingContent ?? null);
  const [loadOrigin, setLoadOrigin] = React19.useState("bootstrap");
  React19.useEffect(() => {
    setContent(incomingContent ?? null);
    setLoadOrigin("bootstrap");
  }, [incomingContent]);
  const onOpenFile = React19.useCallback(() => {
    void (async () => {
      const picked = await pptx.openPptxFile();
      if (picked) {
        setLoadOrigin("user");
        setContent(picked.buffer);
      }
    })();
  }, []);
  const onOpenRecentFile = React19.useCallback((key) => {
    void (async () => {
      const bytes = await pptx.readBackstageRecentFile(key);
      if (bytes) {
        setLoadOrigin("user");
        setContent(bytes);
      }
    })();
  }, []);
  const core = useViewerBuildingBlocksCore({
    content,
    fitPadding: input.fitPadding,
    maxFitScale: input.maxFitScale,
    presenterSession: input.presenterSession
  });
  const {
    state,
    mode,
    slides,
    loading,
    error,
    activeSlideIndex,
    activeSlide,
    selectedElement,
    zoom,
    history,
    presentation,
    masterPseudoSlide,
    gridSpacingPx,
    slideSectionGroups,
    viewerOptions
  } = core;
  const canEdit = pptx.resolveCollaborationShellEditability({
    authorizedCanEdit: requestedCanEdit,
    configured: Boolean(collaborationConfig),
    readOnly: collaborationReadOnly,
    sourcePending: Boolean(content) && loading,
    sourceError: Boolean(error)
  });
  const {
    dialogs,
    loadVersion,
    canInsertElement,
    readOnlyRecommendation: readOnlyRecommendation3,
    hasModifyVerifier,
    externalContent,
    handlerRef,
    editorOps,
    exportHandlers,
    printHandlers,
    propertyHandlers,
    handleSetMode,
    handleEnterPresenterView,
    handleEnterRehearsalMode,
    autosaveStatus,
    hostFontFamilies,
    viewPreferencesSync
  } = useViewerBuildingBlocksState({
    core,
    content,
    canEdit,
    filePath,
    initialSlide,
    googleFonts,
    fonts,
    listConversionScope,
    allowExternalContent,
    limits,
    autosaveEnabled,
    userName,
    handle,
    setContent,
    onContentChange,
    onDirtyChange,
    onActiveSlideChange,
    onModeChange,
    onZoomChange,
    onSelectionChange,
    onSlideCountChange
  });
  const { collaboration, overlay } = useViewerBuildingBlocksCollaboration({
    core,
    config: collaborationConfig,
    content,
    loadOrigin,
    loadVersion,
    embedFonts: dialogs.embedFontsEnabled,
    onReadOnlyChange: setCollaborationReadOnly
  });
  const blockActions = useViewerBuildingBlocksActions({
    state,
    canEdit,
    canInsert: canInsertElement,
    mode,
    slides,
    activeSlide,
    activeSlideIndex,
    dialogs,
    editorOps,
    history,
    handlerRef,
    propertyHandlers,
    content,
    readOnlyRecommendation: readOnlyRecommendation3,
    hasModifyVerifier,
    presentation,
    onRequest: input.onRequest,
    fileLimits: input.fileLimits
  });
  const toolbarProps = buildToolbarProps({
    loadPicture: (path) => handlerRef.current?.getImageData(path) ?? Promise.resolve(void 0),
    mode,
    canEdit,
    state,
    selectedElement,
    activeSlide,
    zoom,
    history,
    findReplace: editorOps.findReplace,
    manipulation: editorOps.manipulation,
    insertHandlers: editorOps.insertHandlers,
    exportHandlers,
    printHandlers,
    propertyHandlers,
    dialogs,
    activeSlideIndex,
    slideOps: editorOps.slideOps,
    ops: editorOps.ops,
    onSetMode: handleSetMode,
    onEnterPresenterView: handleEnterPresenterView,
    onEnterRehearsalMode: handleEnterRehearsalMode,
    onOpenSettings,
    onOpenHeaderFooter,
    onOpenShareDialog,
    onOpenFile,
    onOpenRecentFile,
    fileName,
    hiddenActions,
    viewPreferencesSync,
    onOpenImagePicker: blockActions.requestImagePicker,
    onOpenMediaPicker: blockActions.requestMediaPicker,
    onApplyLayout: blockActions.applyLayout,
    onResetSlide: blockActions.resetSlide,
    loadLayoutPreviews: blockActions.loadLayoutPreviews
  });
  if (hostFontFamilies.length) {
    toolbarProps.customFontFamilies = hostFontFamilies;
  }
  const canvasProps = buildCanvasProps({
    mode,
    canEdit,
    slides,
    activeSlide,
    masterPseudoSlide,
    templateElements: state.templateElements,
    canvasSize: state.canvasSize,
    activeSlideIndex,
    gridSpacingPx,
    zoom,
    state,
    selectedElement,
    canvasHandlers: editorOps.canvasHandlers,
    insertHandlers: editorOps.insertHandlers,
    tableOps: editorOps.tableOps,
    presentation,
    findResults: editorOps.findReplace.findResults,
    findResultIndex: editorOps.findReplace.findResultIndex,
    viewerOptions,
    t
  });
  canvasProps.collaborationOverlay = overlay;
  canvasProps.onElementRenderError = input.onElementRenderError;
  canvasProps.linkedContent = externalContent.allowed;
  const slidesPaneProps = useSlidesPaneProps({
    state,
    slides,
    canEdit,
    activeSlideIndex,
    slideSectionGroups,
    slideOps: editorOps.slideOps,
    sectionOps: editorOps.sectionOps,
    recordedTimings: presentation.recordedTimings,
    onOpenLayoutGallery
  });
  slidesPaneProps.onElementRenderError = input.onElementRenderError;
  slidesPaneProps.linkedContent = externalContent.allowed;
  const { shellState, collaborationState } = React19.useMemo(
    () => pptx.describeBuildingBlockShell({
      shell: {
        authorizedCanEdit: requestedCanEdit,
        configured: Boolean(collaborationConfig),
        readOnly: collaborationReadOnly,
        sourcePending: Boolean(content) && loading,
        sourceError: Boolean(error),
        status: collaboration?.status ?? "disconnected",
        failure: collaboration?.failure ?? null,
        remoteUsers: collaboration?.remoteUsers ?? []
      },
      collaboration: {
        active: Boolean(collaboration?.config),
        roomId: collaboration?.config.roomId,
        status: collaboration?.status ?? "disconnected",
        synced: collaboration?.synced ?? false,
        clientId: collaboration?.clientId,
        userName: collaboration?.config.userName,
        userColor: collaboration?.config.userColor,
        remoteUsers: collaboration?.remoteUsers ?? [],
        writeBack: pptx.writeBackReport(collaboration?.config, collaboration?.writeBack)
      }
    }),
    [
      requestedCanEdit,
      collaborationConfig,
      collaborationReadOnly,
      content,
      loading,
      error,
      collaboration?.status,
      collaboration?.failure,
      collaboration?.remoteUsers,
      collaboration?.config,
      collaboration?.synced,
      collaboration?.clientId,
      collaboration?.writeBack
    ]
  );
  return {
    toolbarProps,
    canvasProps,
    slidesPaneProps,
    // The effective mode: `preview` while the blocks may not edit, as in every binding.
    mode: pptx.resolveBuildingBlockMode(mode, canEdit),
    loading,
    error,
    autosaveStatus,
    collaboration,
    shellState,
    collaborationState,
    externalContent,
    // Read last, so action groups registered by the hooks above are included.
    actions: blockActions.session.actions()
  };
}
var LinkedContentContext = /* @__PURE__ */ React19.createContext(false);
function useLinkedContentView(value) {
  return pptx.linkedContentView(value, React19.useContext(LinkedContentContext));
}
function useLinkedContentUrl(url) {
  return pptx.linkedContentUrl(url, React19.useContext(LinkedContentContext));
}
function LinkedContentScope({
  allowed,
  children
}) {
  return allowed === void 0 ? children : /* @__PURE__ */ jsxRuntime.jsx(LinkedContentContext.Provider, { value: allowed, children });
}
function ColorChangedImage({
  src,
  clrChange,
  tolerancePct,
  style,
  className,
  alt
}) {
  const tolerance = tolerancePct ?? chunkK5KZYY7I_js.DEFAULT_COLOR_CHANGE_TOLERANCE;
  const cacheKey = chunkK5KZYY7I_js.buildCacheKey(
    src,
    clrChange.clrFrom,
    clrChange.clrTo,
    tolerance,
    Boolean(clrChange.clrToTransparent)
  );
  const cached = chunkK5KZYY7I_js.getCachedResult(cacheKey);
  const [processedSrc, setProcessedSrc] = React19.useState(cached ?? null);
  React19.useEffect(() => {
    if (chunkK5KZYY7I_js.getCachedResult(cacheKey)) {
      setProcessedSrc(chunkK5KZYY7I_js.getCachedResult(cacheKey) ?? null);
      return;
    }
    let cancelled = false;
    chunkK5KZYY7I_js.applyColorChange(
      src,
      clrChange.clrFrom,
      clrChange.clrTo,
      tolerance,
      Boolean(clrChange.clrToTransparent)
    ).then((result) => {
      if (!cancelled) {
        chunkK5KZYY7I_js.setCachedResult(cacheKey, result.dataUrl);
        setProcessedSrc(result.dataUrl);
      }
      return void 0;
    }).catch(() => {
    });
    return () => {
      cancelled = true;
    };
  }, [src, cacheKey, clrChange.clrFrom, clrChange.clrTo, tolerance, clrChange.clrToTransparent]);
  return /* @__PURE__ */ jsxRuntime.jsx(
    "img",
    {
      src: processedSrc ?? src,
      alt,
      className,
      style,
      draggable: false,
      onError: (e) => {
        e.currentTarget.style.display = "none";
      }
    }
  );
}
function DuotoneImage({
  src,
  duotone,
  style,
  className,
  alt
}) {
  const cacheKey = pptx.buildDuotoneCacheKey(src, duotone.color1, duotone.color2);
  const cached = pptx.getDuotoneCachedResult(cacheKey);
  const [processedSrc, setProcessedSrc] = React19.useState(cached ?? null);
  React19.useEffect(() => {
    const cachedResult = pptx.getDuotoneCachedResult(cacheKey);
    if (cachedResult) {
      setProcessedSrc(cachedResult);
      return;
    }
    let cancelled = false;
    pptx.applyDuotone(src, duotone.color1, duotone.color2).then((result) => {
      if (!cancelled) {
        pptx.setDuotoneCachedResult(cacheKey, result.dataUrl);
        setProcessedSrc(result.dataUrl);
      }
      return void 0;
    }).catch(() => {
    });
    return () => {
      cancelled = true;
    };
  }, [src, cacheKey, duotone.color1, duotone.color2]);
  return /* @__PURE__ */ jsxRuntime.jsx(
    "img",
    {
      src: processedSrc ?? src,
      alt,
      className,
      style,
      draggable: false,
      onError: (e) => {
        e.currentTarget.style.display = "none";
      }
    }
  );
}
function TiledImageLayer({
  element,
  src,
  className,
  style
}) {
  const [nativeSize, setNativeSize] = React19.useState(() => pptx.getCachedNativeImageSize(src));
  React19.useEffect(() => {
    const cached = pptx.getCachedNativeImageSize(src);
    if (cached) {
      setNativeSize(cached);
      return;
    }
    let cancelled = false;
    pptx.probeNativeImageSize(src).then((size) => {
      if (!cancelled && size) {
        setNativeSize(size);
      }
      return void 0;
    }).catch(() => {
    });
    return () => {
      cancelled = true;
    };
  }, [src]);
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className, style: { ...chunkK5KZYY7I_js.getImageTilingStyle(element, nativeSize), ...style } });
}
function renderImageEffectDefinitions(element, excludeDuotone = false) {
  return pptx.getImageSvgFilters(element).filter(
    (definition) => !excludeDuotone || definition.id !== pptx.getImageDuotoneFilterId(element.id)
  ).map((definition) => /* @__PURE__ */ jsxRuntime.jsx(
    "svg",
    {
      width: 0,
      height: 0,
      style: { position: "absolute", overflow: "hidden" },
      "aria-hidden": "true",
      children: /* @__PURE__ */ jsxRuntime.jsx("defs", { children: /* @__PURE__ */ jsxRuntime.jsx(
        "filter",
        {
          id: definition.id,
          colorInterpolationFilters: "sRGB",
          dangerouslySetInnerHTML: { __html: definition.markup }
        }
      ) })
    },
    definition.id
  ));
}
function imgSrc(el) {
  const svg = "svgData" in el ? el.svgData : void 0;
  if (pptx.isSafeImageSrc(svg)) {
    return svg;
  }
  const raster = "imageData" in el ? el.imageData : void 0;
  return pptx.isSafeImageSrc(raster) ? raster : void 0;
}
function renderImg(el, style, filter, alt, opacity) {
  const src = imgSrc(el);
  if (!src) {
    const imagePath = "imagePath" in el ? el.imagePath : void 0;
    if (imagePath) {
      const ext = imagePath.split(".").pop()?.toLowerCase();
      if (ext === "emf" || ext === "wmf") {
        return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "w-full h-full flex flex-col items-center justify-center text-[11px] text-gray-400 bg-gray-50 border border-dashed border-gray-200 rounded", children: [
          /* @__PURE__ */ jsxRuntime.jsxs(
            "svg",
            {
              xmlns: "http://www.w3.org/2000/svg",
              width: "24",
              height: "24",
              viewBox: "0 0 24 24",
              fill: "none",
              stroke: "currentColor",
              strokeWidth: "1.5",
              strokeLinecap: "round",
              strokeLinejoin: "round",
              className: "mb-1 text-gray-300",
              children: [
                /* @__PURE__ */ jsxRuntime.jsx("rect", { x: "3", y: "3", width: "18", height: "18", rx: "2", ry: "2" }),
                /* @__PURE__ */ jsxRuntime.jsx("circle", { cx: "8.5", cy: "8.5", r: "1.5" }),
                /* @__PURE__ */ jsxRuntime.jsx("polyline", { points: "21 15 16 10 5 21" })
              ]
            }
          ),
          /* @__PURE__ */ jsxRuntime.jsxs("span", { children: [
            ext.toUpperCase(),
            " metafile"
          ] })
        ] });
      }
    }
    return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-gray-500 bg-gray-100", children: i18n.translationsEn["pptx.elementType.image"] });
  }
  const effectStyles = {
    ...filter ? { filter } : {},
    ...opacity !== void 0 ? { opacity } : {}
  };
  if (chunkK5KZYY7I_js.isImageTiled(el)) {
    const tileSrc = imgSrc(el);
    if (!tileSrc) {
      return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-gray-500 bg-gray-100", children: "Image" });
    }
    return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
      renderImageEffectDefinitions(el),
      /* @__PURE__ */ jsxRuntime.jsx(
        TiledImageLayer,
        {
          element: el,
          src: tileSrc,
          className: "pointer-events-none select-none w-full h-full",
          style: effectStyles
        }
      )
    ] });
  }
  const colorWash = pptx.getImageColorWashStyle(
    pptx$1.isImageLikeElement(el) ? el.imageEffects?.colorWash : void 0
  );
  const clrChange = "imageEffects" in el ? el.imageEffects?.clrChange : void 0;
  const duotoneColors = chunkK5KZYY7I_js.getDuotoneColors(el);
  const useDuotoneCanvas = Boolean(duotoneColors && !clrChange);
  const filterForImg = useDuotoneCanvas ? chunkK5KZYY7I_js.getImageEffectsFilter(el, { excludeDuotone: true }) : filter;
  const canvasEffectStyles = {
    ...filterForImg ? { filter: filterForImg } : {},
    ...opacity !== void 0 ? { opacity } : {}
  };
  return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    renderImageEffectDefinitions(el, useDuotoneCanvas),
    useDuotoneCanvas && duotoneColors ? /* @__PURE__ */ jsxRuntime.jsx(
      DuotoneImage,
      {
        src,
        duotone: duotoneColors,
        alt,
        className: "pointer-events-none select-none",
        style: { ...style, ...canvasEffectStyles }
      }
    ) : clrChange ? /* @__PURE__ */ jsxRuntime.jsx(
      ColorChangedImage,
      {
        src,
        clrChange,
        alt,
        className: "pointer-events-none select-none",
        style: { ...style, ...effectStyles }
      }
    ) : /* @__PURE__ */ jsxRuntime.jsx(
      "img",
      {
        src,
        alt,
        className: "pointer-events-none select-none",
        style: { ...style, ...effectStyles },
        draggable: false,
        onError: (e) => {
          e.currentTarget.style.display = "none";
        }
      }
    ),
    colorWash && /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: "pointer-events-none absolute inset-0",
        style: {
          backgroundColor: colorWash.backgroundColor,
          opacity: colorWash.opacity
        }
      }
    )
  ] });
}
function SlideBackgroundImageLayer({
  slide: modelSlide
}) {
  const slide = useLinkedContentView(modelSlide);
  if (!slide?.backgroundImage) {
    return null;
  }
  const properties = slide.backgroundImageProperties ?? {};
  const idPart = String(slide.id || "slide").replace(/[^A-Za-z0-9_-]/gu, "-");
  const backgroundElement = {
    id: `slide-background-${idPart}`,
    type: "picture",
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    ...properties,
    imageData: slide.backgroundImage
  };
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      "aria-hidden": "true",
      className: "absolute inset-0 overflow-hidden pointer-events-none select-none",
      style: { zIndex: 0 },
      children: renderImg(
        backgroundElement,
        chunkK5KZYY7I_js.getImageRenderStyle(backgroundElement),
        chunkK5KZYY7I_js.getImageEffectsFilter(backgroundElement),
        "",
        chunkK5KZYY7I_js.getImageEffectsOpacity(backgroundElement)
      )
    }
  );
}

// src/viewer/utils/display-name.ts
function withDisplayName(component, displayName) {
  component.displayName = displayName;
  return component;
}
var ElementRenderErrorReportingContext = React19.createContext(
  void 0
);
var ElementErrorBoundaryState = class extends React19__default.default.Component {
  state = { element: this.props.element, failed: false };
  static getDerivedStateFromProps(props, state) {
    return props.element !== state.element ? { element: props.element, failed: false } : null;
  }
  static getDerivedStateFromError() {
    return { failed: true };
  }
  componentDidCatch(error) {
    const { element, slideId, onElementRenderError } = this.props;
    pptx.reportElementRenderError(
      onElementRenderError,
      error,
      pptx.elementRenderErrorContext(element, slideId)
    );
  }
  render() {
    return this.state.failed ? null : this.props.children;
  }
};
function ElementRenderErrorScope({
  onElementRenderError,
  children
}) {
  const inherited = React19.useContext(ElementRenderErrorReportingContext);
  const reporter = onElementRenderError ?? inherited?.onElementRenderError;
  const scope = React19.useMemo(
    () => ({ slideId: inherited?.slideId, onElementRenderError: reporter }),
    [inherited?.slideId, reporter]
  );
  return /* @__PURE__ */ jsxRuntime.jsx(ElementRenderErrorReportingContext.Provider, { value: scope, children });
}
function ElementErrorBoundary({
  element,
  slideId,
  onElementRenderError,
  children
}) {
  const inherited = React19.useContext(ElementRenderErrorReportingContext);
  const effectiveSlideId = slideId ?? inherited?.slideId;
  const reporter = onElementRenderError ?? inherited?.onElementRenderError;
  const scope = React19.useMemo(
    () => ({ slideId: effectiveSlideId, onElementRenderError: reporter }),
    [effectiveSlideId, reporter]
  );
  return /* @__PURE__ */ jsxRuntime.jsx(ElementRenderErrorReportingContext.Provider, { value: scope, children: /* @__PURE__ */ jsxRuntime.jsx(
    ElementErrorBoundaryState,
    {
      element,
      slideId: effectiveSlideId,
      onElementRenderError: reporter,
      children
    },
    element.id
  ) });
}
var ChartFormatContext = /* @__PURE__ */ React19.createContext(null);
function useChartFormatContext() {
  return React19.useContext(ChartFormatContext);
}
var ChartPartSelectionContext = /* @__PURE__ */ React19.createContext({
  selection: null,
  setSelection: () => {
  }
});
function ChartPartSelectionProvider({
  children
}) {
  const [selection, setSelection] = React19.useState(null);
  const value = React19.useMemo(() => ({ selection, setSelection }), [selection]);
  return /* @__PURE__ */ jsxRuntime.jsx(ChartPartSelectionContext.Provider, { value, children });
}
function useChartPartSelection() {
  return React19.useContext(ChartPartSelectionContext);
}
var DEFAULT_RENDERING_3D_FLAGS = {
  smartArt3D: false,
  surfaceChart3D: false,
  barChart3D: false,
  lineChart3D: false,
  areaChart3D: false,
  pieChart3D: false
};
var Rendering3DFlagsContext = /* @__PURE__ */ React19.createContext(
  DEFAULT_RENDERING_3D_FLAGS
);
pptx.defineThreeViewElement();
function useThreeViewEvent(ref, type, handler) {
  React19.useLayoutEffect(() => {
    const host = ref.current;
    if (!host) {
      return void 0;
    }
    const listener = (event) => handler(event.detail);
    host.addEventListener(type, listener);
    return () => host.removeEventListener(type, listener);
  }, [ref, type, handler]);
}
function ThreeView({
  spec,
  interactive = true,
  selectedPart = null,
  textStyle,
  className,
  style,
  onSelect,
  onDrag,
  onStateChange,
  children
}) {
  const ref = React19.useRef(null);
  React19.useLayoutEffect(() => {
    if (ref.current) {
      ref.current.spec = spec;
    }
  }, [spec]);
  React19.useLayoutEffect(() => {
    if (ref.current) {
      ref.current.interactive = interactive;
    }
  }, [interactive]);
  React19.useLayoutEffect(() => {
    if (ref.current) {
      ref.current.selectedPart = selectedPart;
    }
  }, [selectedPart]);
  React19.useLayoutEffect(() => {
    if (ref.current) {
      ref.current.textStyle = textStyle;
    }
  }, [textStyle]);
  const handleSelectEvent = React19.useCallback(
    (detail) => onSelect?.(detail.part),
    [onSelect]
  );
  const handleDragEvent = React19.useCallback((detail) => onDrag?.(detail), [onDrag]);
  const handleStateEvent = React19.useCallback(
    (detail) => onStateChange?.(detail.state),
    [onStateChange]
  );
  useThreeViewEvent(ref, "pptx-three-select", handleSelectEvent);
  useThreeViewEvent(ref, "pptx-three-drag", handleDragEvent);
  useThreeViewEvent(ref, "pptx-three-state", handleStateEvent);
  return /* @__PURE__ */ jsxRuntime.jsx("pptx-three-view", { ref, className, style, children });
}
function useChart3DView({
  element,
  flags,
  canEdit,
  onUpdateElement,
  selection,
  setSelection,
  setDragValue
}) {
  const spec = React19.useMemo(() => pptx.resolveChartThreeViewSpec(element, flags), [element, flags]);
  const bridge = {
    elementId: element.id,
    chartData: element.chartData,
    canSelect: canEdit,
    selectedElementId: selection?.elementId ?? null,
    setSelection,
    setDragValue,
    commitChartData: onUpdateElement ? (next) => onUpdateElement({ chartData: next }) : void 0
  };
  return {
    spec,
    onSelect: (part) => pptx.applyChart3DSelect(bridge, part),
    onDrag: (detail) => pptx.applyChart3DDrag(bridge, detail)
  };
}
function useChartMarkInteraction({
  element,
  canEdit,
  onUpdateElement,
  viewModel,
  wrapperRef,
  setSelection
}) {
  const dragRef = React19.useRef(null);
  const markDragRef = React19.useRef(null);
  const [previewData, setPreviewData] = React19.useState(null);
  const [dragValue, setDragValue] = React19.useState(null);
  const endDrag = (commit) => {
    const active = dragRef.current;
    const markActive = markDragRef.current;
    dragRef.current = null;
    markDragRef.current = null;
    setPreviewData(null);
    setDragValue(null);
    if (!commit || !onUpdateElement) {
      return;
    }
    if (active?.moved && active.lastData) {
      onUpdateElement({ chartData: active.lastData });
    } else if (markActive?.moved && markActive.lastData) {
      onUpdateElement({ chartData: markActive.lastData });
    }
  };
  React19.useEffect(() => {
    if (dragValue === null) {
      return;
    }
    const onKeyDown = (e) => {
      if (e.key === "Escape") {
        endDrag(false);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  });
  const handlePointerDown = (e) => {
    if (!canEdit) {
      return;
    }
    const part = pptx.findChartPartTarget(e.target);
    if (!part) {
      return;
    }
    e.stopPropagation();
    setSelection({ elementId: element.id, part });
    if (!viewModel || !element.chartData) {
      return;
    }
    let captured = false;
    const chartKind = pptx.resolveChartKind(element.chartData.chartType ?? "bar");
    if (part.pointIndex !== void 0 && chartKind !== "unsupported") {
      const markGeometry = pptx.buildChartMarkDragGeometry({
        kind: chartKind,
        element,
        chartData: element.chartData,
        categoryLabels: element.chartData.categories,
        seriesIndex: part.seriesIndex,
        pointIndex: part.pointIndex
      });
      const startedMark = pptx.beginChartMarkDrag({
        part,
        geometry: markGeometry,
        chartData: element.chartData,
        svgWidth: viewModel.svgWidth,
        svgHeight: viewModel.svgHeight,
        clientX: e.clientX,
        clientY: e.clientY
      });
      if (startedMark) {
        markDragRef.current = startedMark;
        captured = true;
      }
    }
    if (!captured) {
      const started = pptx.beginChartValueDrag({
        part,
        viewModel,
        chartData: element.chartData,
        clientY: e.clientY
      });
      if (started) {
        dragRef.current = started;
        captured = true;
      }
    }
    if (!captured) {
      return;
    }
    e.preventDefault();
    try {
      e.currentTarget.setPointerCapture?.(e.pointerId);
    } catch {
    }
  };
  const handlePointerMove = (e) => {
    const markActive = markDragRef.current;
    if (markActive) {
      const rect = wrapperRef.current?.querySelector("svg")?.getBoundingClientRect();
      if (!rect) {
        return;
      }
      const step2 = pptx.advanceChartMarkDrag(markActive, e.clientX, e.clientY, rect);
      if (!step2) {
        return;
      }
      setPreviewData(step2.chartData);
      setDragValue(step2.value);
      return;
    }
    const active = dragRef.current;
    if (!active) {
      return;
    }
    const height = wrapperRef.current?.querySelector("svg")?.getBoundingClientRect().height ?? 0;
    const step = pptx.advanceChartValueDrag(active, e.clientY, height);
    if (!step) {
      return;
    }
    setPreviewData(step.chartData);
    setDragValue(step.value);
  };
  const handlePointerUp = () => {
    if (dragRef.current || markDragRef.current) {
      endDrag(true);
    }
  };
  return {
    previewData,
    dragValue,
    setDragValue,
    handlePointerDown,
    handlePointerMove,
    handlePointerUp
  };
}
function ChartElementView({
  element,
  editable,
  onUpdateElement,
  animationState
}) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const wrapperRef = React19.useRef(null);
  const { selection, setSelection } = useChartPartSelection();
  const [titleDraft, setTitleDraft] = React19.useState(null);
  const selectedPart = selection?.elementId === element.id ? selection.part : null;
  const canEdit = editable && Boolean(onUpdateElement);
  const chartFormat = useChartFormatContext();
  const formatsThisChart = canEdit && chartFormat?.chart?.id === element.id;
  const rendering3DFlags = React19.useContext(Rendering3DFlagsContext);
  const barFacePictureSampleVersion = React19.useSyncExternalStore(
    pptx.subscribeBarFacePicturePixelSamples,
    pptx.getBarFacePicturePixelSampleVersion,
    pptx.getBarFacePicturePixelSampleVersion
  );
  const viewModel = React19.useMemo(() => {
    return canEdit ? chunkK5KZYY7I_js.buildReactChartViewModel(element) : null;
  }, [canEdit, element, barFacePictureSampleVersion]);
  React19.useEffect(pptx.ensureChartInteractionStyles, []);
  React19.useEffect(() => {
    if (!onUpdateElement) {
      return;
    }
    if (!canEdit && selection?.elementId === element.id) {
      setSelection(null);
    }
  }, [canEdit, selection, element.id, setSelection, onUpdateElement]);
  React19.useEffect(() => {
    pptx.applyChartPartHighlight(wrapperRef.current, selectedPart);
  });
  const {
    previewData,
    dragValue,
    setDragValue,
    handlePointerDown,
    handlePointerMove,
    handlePointerUp
  } = useChartMarkInteraction({
    element,
    canEdit,
    onUpdateElement,
    viewModel,
    wrapperRef,
    setSelection
  });
  const handleDoubleClick = (e) => {
    if (!canEdit || !pptx.canDrillDown(element)) {
      return;
    }
    const target = e.target;
    if (typeof target.closest !== "function") {
      return;
    }
    if (target.closest("[data-chart-part='title']")) {
      e.stopPropagation();
      setTitleDraft(element.chartData?.title ?? "");
      return;
    }
    if (formatsThisChart) {
      e.stopPropagation();
      chartFormat?.openPane(pptx.chartFormatTargetFromEvent(e.nativeEvent, wrapperRef.current, element));
      return;
    }
    if (pptx.findChartPartTarget(e.target)) {
      e.stopPropagation();
    }
  };
  const commitTitle = () => {
    if (titleDraft !== null && element.chartData && onUpdateElement) {
      onUpdateElement({
        chartData: pptx.withChartTitle(element.chartData, titleDraft)
      });
    }
    setTitleDraft(null);
  };
  const baseChartData = previewData ?? element.chartData;
  const revealedChartData = baseChartData ? pptx.resolveRevealedChartData(baseChartData, animationState) : baseChartData;
  const renderedElement = revealedChartData === element.chartData ? element : { ...element, chartData: revealedChartData };
  const chart3D = useChart3DView({
    element: renderedElement,
    flags: rendering3DFlags,
    canEdit,
    onUpdateElement,
    selection,
    setSelection,
    setDragValue
  });
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      ref: wrapperRef,
      className: `relative w-full h-full ${canEdit ? "pptx-chart-interactive" : ""}`,
      onPointerDown: (e) => {
        if (formatsThisChart) {
          chartFormat?.setTarget(
            pptx.chartFormatTargetFromEvent(e.nativeEvent, wrapperRef.current, element)
          );
        }
        handlePointerDown(e);
      },
      onPointerMove: handlePointerMove,
      onPointerUp: handlePointerUp,
      onDoubleClick: handleDoubleClick,
      "data-pptx-touch-press": canEdit ? "dblclick" : void 0,
      onContextMenu: (e) => {
        if (onUpdateElement && chartFormat) {
          chartFormat.setTarget(
            pptx.chartFormatTargetFromEvent(e.nativeEvent, wrapperRef.current, element),
            element.id
          );
        }
      },
      children: [
        chart3D.spec ? /* @__PURE__ */ jsxRuntime.jsx(
          ThreeView,
          {
            spec: chart3D.spec,
            interactive: canEdit,
            selectedPart,
            textStyle: animationState?.textStyle,
            onSelect: chart3D.onSelect,
            onDrag: chart3D.onDrag,
            children: chunkK5KZYY7I_js.renderChartElement(renderedElement, (key) => t(key))
          }
        ) : chunkK5KZYY7I_js.renderChartElement(renderedElement, (key) => t(key)),
        dragValue !== null && /* @__PURE__ */ jsxRuntime.jsx("div", { className: "absolute top-1 right-1 z-10 rounded bg-primary/90 px-1.5 py-0.5 text-[10px] font-medium text-white pointer-events-none", children: pptx.formatAxisValue(dragValue) }),
        titleDraft !== null && /* @__PURE__ */ jsxRuntime.jsx(
          "input",
          {
            type: "text",
            autoFocus: true,
            value: titleDraft,
            className: "absolute left-1/2 top-0.5 z-10 w-3/5 -translate-x-1/2 rounded border border-border bg-background px-1 py-0.5 text-center text-[11px] text-foreground shadow",
            onChange: (e) => setTitleDraft(e.target.value),
            onPointerDown: (e) => e.stopPropagation(),
            onDoubleClick: (e) => e.stopPropagation(),
            onKeyDown: (e) => {
              if (e.key === "Enter") {
                commitTitle();
              } else if (e.key === "Escape") {
                setTitleDraft(null);
              }
              e.stopPropagation();
            },
            onBlur: commitTitle
          }
        )
      ]
    }
  );
}
function useActionAffordance(element, canInteract) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  pptx.ensureActionAffordanceStyles();
  return React19.useMemo(
    () => pptx.resolveElementActionAffordance(element, {
      canInteract,
      // Wrapped rather than passed by reference: i18next's `TFunction` is
      // heavily overloaded and does not assign to a plain key -> string.
      labels: pptx.actionAffordanceLabels((key) => t(key))
    }),
    [element, canInteract, t]
  );
}
function ActionIndicator({ title }) {
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: pptx.ACTION_INDICATOR_CLASS, title, children: /* @__PURE__ */ jsxRuntime.jsx("svg", { viewBox: "0 0 24 24", fill: "currentColor", "aria-hidden": "true", children: /* @__PURE__ */ jsxRuntime.jsx("path", { d: pptx.ACTION_INDICATOR_ICON_PATH }) }) });
}
function LinkTooltip({ label, hint }) {
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: pptx.LINK_TOOLTIP_CLASS, children: /* @__PURE__ */ jsxRuntime.jsxs("div", { className: pptx.LINK_TOOLTIP_PANEL_CLASS, children: [
    /* @__PURE__ */ jsxRuntime.jsx("div", { className: pptx.LINK_TOOLTIP_LABEL_CLASS, children: label }),
    /* @__PURE__ */ jsxRuntime.jsx("div", { className: pptx.LINK_TOOLTIP_HINT_CLASS, children: hint })
  ] }) });
}
function ActionAffordances({
  affordance
}) {
  if (!affordance.showIndicator && !affordance.showLinkTooltip) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    affordance.showIndicator && /* @__PURE__ */ jsxRuntime.jsx(ActionIndicator, { title: affordance.indicatorTitle }),
    affordance.showLinkTooltip && /* @__PURE__ */ jsxRuntime.jsx(LinkTooltip, { label: affordance.linkTooltipLabel, hint: affordance.linkTooltipHint })
  ] });
}
function ConnectorTextOverlay({
  connectorText,
  connectorTextSegments,
  connectorTextStyle
}) {
  if (!connectorText || !connectorTextSegments || connectorTextSegments.length === 0) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      className: "absolute inset-0 flex items-center justify-center overflow-hidden",
      style: {
        pointerEvents: "none",
        textAlign: (connectorTextStyle?.align === "justLow" || connectorTextStyle?.align === "dist" || connectorTextStyle?.align === "thaiDist" ? "justify" : connectorTextStyle?.align) ?? "center"
      },
      children: /* @__PURE__ */ jsxRuntime.jsx(
        "div",
        {
          className: "px-1",
          style: {
            fontFamily: connectorTextStyle?.fontFamily ?? "inherit",
            fontSize: connectorTextStyle?.fontSize ? `${connectorTextStyle.fontSize}px` : "10px",
            color: connectorTextStyle?.color ?? "#000000",
            fontWeight: connectorTextStyle?.bold ? "bold" : "normal",
            fontStyle: connectorTextStyle?.italic ? "italic" : "normal",
            textDecoration: connectorTextStyle?.underline ? "underline" : "none",
            whiteSpace: "pre-wrap",
            lineHeight: 1.2,
            maxWidth: "100%"
          },
          children: connectorTextSegments.map((seg, idx) => /* @__PURE__ */ jsxRuntime.jsx(
            "span",
            {
              style: {
                fontFamily: seg.style?.fontFamily ?? connectorTextStyle?.fontFamily ?? "inherit",
                fontSize: seg.style?.fontSize ? `${seg.style.fontSize}px` : void 0,
                color: seg.style?.color ?? connectorTextStyle?.color ?? "#000000",
                fontWeight: seg.style?.bold ? "bold" : connectorTextStyle?.bold ? "bold" : "normal",
                fontStyle: seg.style?.italic ? "italic" : connectorTextStyle?.italic ? "italic" : "normal",
                textDecoration: seg.style?.underline ? "underline" : "none"
              },
              children: seg.text
            },
            idx
          ))
        }
      )
    }
  );
}

// src/viewer/components/elements/resize-handle-classes.ts
var CORNER_HANDLES = [
  {
    handle: "nw",
    posClass: "left-0 top-0 -translate-x-1/2 -translate-y-1/2 max-md:left-px max-md:top-px",
    cursor: "cursor-nwse-resize"
  },
  {
    handle: "ne",
    posClass: "right-0 top-0 translate-x-1/2 -translate-y-1/2 max-md:right-px max-md:top-px",
    cursor: "cursor-nesw-resize"
  },
  {
    handle: "sw",
    posClass: "left-0 bottom-0 -translate-x-1/2 translate-y-1/2 max-md:left-px max-md:bottom-px",
    cursor: "cursor-nesw-resize"
  },
  {
    handle: "se",
    posClass: "right-0 bottom-0 translate-x-1/2 translate-y-1/2 max-md:right-px max-md:bottom-px",
    cursor: "cursor-nwse-resize"
  }
];
var EDGE_HANDLES = [
  {
    handle: "n",
    posClass: "top-0 left-1/2 -translate-x-1/2 -translate-y-1/2",
    cursor: "cursor-ns-resize",
    sizeClass: "w-5 h-2 max-md:w-8 max-md:h-3 rounded-sm"
  },
  {
    handle: "s",
    posClass: "bottom-0 left-1/2 -translate-x-1/2 translate-y-1/2",
    cursor: "cursor-ns-resize",
    sizeClass: "w-5 h-2 max-md:w-8 max-md:h-3 rounded-sm"
  },
  {
    handle: "e",
    posClass: "right-0 top-1/2 translate-x-1/2 -translate-y-1/2",
    cursor: "cursor-ew-resize",
    sizeClass: "w-2 h-5 max-md:w-3 max-md:h-8 rounded-sm"
  },
  {
    handle: "w",
    posClass: "left-0 top-1/2 -translate-x-1/2 -translate-y-1/2",
    cursor: "cursor-ew-resize",
    sizeClass: "w-2 h-5 max-md:w-3 max-md:h-8 rounded-sm"
  }
];
var wholeDegrees = (deg) => Math.round((deg % 360 + 360) % 360) % 360;
function startRotateKnobGesture(options) {
  const { button, elementId, rotation, onRotate } = options;
  const scope = button.closest("[data-pptx-viewport]") ?? document;
  const wrapper = scope.querySelector(pptx.elementIdSelector(elementId));
  if (!wrapper) {
    return;
  }
  const rect = wrapper.getBoundingClientRect();
  const base = options.nonRotationTransform ? ` ${options.nonRotationTransform}` : "";
  const paint = (deg) => {
    const transform = `rotate(${deg}deg)${base}`;
    wrapper.style.transform = transform;
    syncSelectionHandleOverlay(wrapper, elementId, { transform });
  };
  if (options.pointerId !== void 0) {
    button.setPointerCapture?.(options.pointerId);
  }
  const gesture = pptx.createGestureController({
    getScale: () => 1,
    getElementBox: () => ({
      x: rect.left,
      y: rect.top,
      width: rect.width,
      height: rect.height,
      rotation
    }),
    getSiblings: () => [],
    getStageOrigin: () => ({ left: 0, top: 0 }),
    onStart: () => void 0,
    onPreview: (transform) => paint(wholeDegrees(transform.rotation)),
    onEnd: (transform) => {
      const deg = transform ? wholeDegrees(transform.rotation) : rotation;
      if (deg !== rotation) {
        onRotate?.(elementId, deg);
      }
    }
  });
  gesture.begin("rotate", elementId, {
    clientX: options.pointer.clientX,
    clientY: options.pointer.clientY,
    shiftKey: false
  });
}
var appearance = { fill: "var(--color-primary)", borderColor: "#ffffff" };
var cornerSize = "var(--pptx-react-corner-default, 12px)";
var edgeLength = "var(--pptx-react-edge-length-default, 20px)";
var edgeThickness = "var(--pptx-react-edge-thickness-default, 8px)";
var rotateSize = "var(--pptx-react-rotate-default, 20px)";
var RESIZE_DEFAULT_CLASSES = "[--pptx-react-corner-default:12px] max-md:[--pptx-react-corner-default:22px] [--pptx-react-edge-length-default:20px] max-md:[--pptx-react-edge-length-default:32px] [--pptx-react-edge-thickness-default:8px] max-md:[--pptx-react-edge-thickness-default:12px]";
var ROTATE_DEFAULT_CLASSES = "[--pptx-react-rotate-default:20px] max-md:[--pptx-react-rotate-default:28px]";
var RESIZE_ARTWORK = {
  corner: /* @__PURE__ */ pptx.getSelectionControlArtworkStyle("corner", {
    ...appearance,
    width: cornerSize,
    height: cornerSize,
    radius: "9999px"
  }),
  horizontal: /* @__PURE__ */ pptx.getSelectionControlArtworkStyle("horizontal-edge", {
    ...appearance,
    width: edgeLength,
    height: edgeThickness,
    radius: "var(--radius-sm, 0.25rem)"
  }),
  vertical: /* @__PURE__ */ pptx.getSelectionControlArtworkStyle("vertical-edge", {
    ...appearance,
    width: edgeThickness,
    height: edgeLength,
    radius: "var(--radius-sm, 0.25rem)"
  })
};
var ROTATE_ARTWORK = /* @__PURE__ */ pptx.getSelectionControlArtworkStyle("rotate", {
  ...appearance,
  width: rotateSize,
  height: rotateSize,
  radius: "9999px",
  foreground: "#ffffff"
});
function selectionOutlineStyle(color) {
  const outlineColor = pptx.getSelectionOutlineColor(`var(--color-${color})`);
  return {
    outlineColor,
    "--tw-ring-color": `color-mix(in oklab, ${outlineColor} 50%, transparent)`
  };
}
function RotateHandleArtwork() {
  return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        "data-pptx-rotate-stem": true,
        className: "pointer-events-none absolute top-[calc(100%-1px)] left-1/2 h-3.5 max-md:h-2.5 w-px",
        "aria-hidden": "true",
        style: { background: pptx.getSelectionOutlineColor("var(--color-primary)") }
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        "data-pptx-handle-artwork": true,
        "aria-hidden": "true",
        className: "flex items-center justify-center border shadow",
        style: ROTATE_ARTWORK.artwork,
        children: /* @__PURE__ */ jsxRuntime.jsx(lu.LuRotateCw, { className: "w-3 h-3 max-md:w-4 max-md:h-4" })
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        "data-pptx-handle-hit": true,
        className: "absolute -inset-0.75 max-md:-inset-1.75",
        "aria-hidden": "true"
      }
    )
  ] });
}
function useRotateHandlePlacement(elementId, enabled) {
  const ref = React19.useRef(null);
  React19.useLayoutEffect(() => {
    const button = ref.current;
    if (!enabled || !button) {
      return;
    }
    return pptx.attachRotateHandlePlacement(button, {
      stem: button.querySelector("[data-pptx-rotate-stem]")
    });
  }, [elementId, enabled]);
  return ref;
}
var HANDLE_TOUCH_ACTION = {
  touchAction: "none",
  // Keep both the visible indicator and its expanded hit area in screen pixels.
  // Only the button scales; its center and the overlay remain in slide coordinates.
  scale: "var(--pptx-handle-inverse-scale, 1)"
};
function ResizeHandles({
  elementId,
  adjustmentHandles,
  onResizePointerDown,
  onAdjustmentPointerDown,
  forcePointerEvents,
  rotation,
  nonRotationTransform,
  onRotate
}) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const rotateRef = useRotateHandlePlacement(elementId, Boolean(onRotate));
  const peStyle = forcePointerEvents ? { ...HANDLE_TOUCH_ACTION, pointerEvents: "auto" } : HANDLE_TOUCH_ACTION;
  const resizeStyle = { ...HANDLE_TOUCH_ACTION, pointerEvents: "none" };
  const handleResizePointer = (e, handle) => {
    if (e.pointerType === "mouse") {
      return;
    }
    e.stopPropagation();
    e.currentTarget.setPointerCapture?.(e.pointerId);
    onResizePointerDown(elementId, e, handle);
  };
  const startRotate = (button, pointer) => startRotateKnobGesture({
    button,
    elementId,
    pointer,
    pointerId: pointer.pointerId,
    rotation: rotation ?? 0,
    ...nonRotationTransform ? { nonRotationTransform } : {},
    ...onRotate ? { onRotate } : {}
  });
  return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    [...CORNER_HANDLES, ...EDGE_HANDLES].map(({ handle, posClass, cursor }) => {
      const corner = handle.length === 2;
      const styles = RESIZE_ARTWORK[corner ? "corner" : handle === "n" || handle === "s" ? "horizontal" : "vertical"];
      return /* @__PURE__ */ jsxRuntime.jsxs(
        "button",
        {
          "data-export-ignore": "true",
          type: "button",
          "aria-label": t("pptx.selectionOverlay.resize", { handle }),
          "data-pptx-handle-kind": "resize",
          "data-pptx-compact": true,
          className: chunkK5KZYY7I_js.cn(
            "absolute z-10 group border-0 bg-transparent p-0",
            RESIZE_DEFAULT_CLASSES,
            posClass,
            cursor
          ),
          style: { ...resizeStyle, ...styles.frame },
          onPointerDown: (e) => handleResizePointer(e, handle),
          onMouseDown: (e) => {
            e.stopPropagation();
            onResizePointerDown(elementId, e, handle);
          },
          children: [
            /* @__PURE__ */ jsxRuntime.jsx(
              "div",
              {
                "data-pptx-handle-artwork": true,
                "aria-hidden": "true",
                className: "border shadow",
                style: styles.artwork
              }
            ),
            /* @__PURE__ */ jsxRuntime.jsx(
              "div",
              {
                "data-pptx-handle-hit": true,
                className: chunkK5KZYY7I_js.cn(
                  "absolute -inset-px pointer-events-auto [--pptx-handle-hit-inset:-1px]",
                  corner ? "max-md:-inset-1.5 max-md:[--pptx-handle-hit-inset:-6px]" : "max-md:-inset-2 max-md:[--pptx-handle-hit-inset:-8px]"
                ),
                style: pptx.getResizeHandleHitAreaStyle(handle)
              }
            )
          ]
        },
        handle
      );
    }),
    onRotate ? /* @__PURE__ */ jsxRuntime.jsx(
      "button",
      {
        "data-export-ignore": "true",
        ref: rotateRef,
        type: "button",
        "aria-label": t("pptx.selectionOverlay.rotate"),
        "data-pptx-handle-kind": "rotate",
        "data-pptx-compact": true,
        className: chunkK5KZYY7I_js.cn(
          "absolute left-1/2 top-0 -translate-x-1/2 -translate-y-1/2 z-20 border-0 bg-transparent p-0 cursor-grab active:cursor-grabbing",
          ROTATE_DEFAULT_CLASSES
        ),
        style: {
          ...peStyle,
          ...ROTATE_ARTWORK.frame,
          top: "calc(-24px * var(--pptx-handle-inverse-scale, 1))"
        },
        onPointerDown: (e) => {
          e.stopPropagation();
          startRotate(e.currentTarget, e);
        },
        onMouseDown: (e) => {
          e.stopPropagation();
        },
        children: /* @__PURE__ */ jsxRuntime.jsx(RotateHandleArtwork, {})
      }
    ) : null,
    adjustmentHandles.map((adjH) => /* @__PURE__ */ jsxRuntime.jsx(
      "button",
      {
        "data-export-ignore": "true",
        type: "button",
        "aria-label": t("pptx.canvas.adjustShape"),
        "data-pptx-adjust-key": adjH.key,
        "data-pptx-handle-kind": "adjust",
        "data-pptx-compact": true,
        className: "absolute h-2.5 w-2.5 max-md:h-4 max-md:w-4 rotate-45 border border-amber-700 bg-amber-300 shadow z-10",
        style: {
          left: adjH.left - 5,
          top: adjH.top - 5,
          cursor: adjH.cursor,
          ...HANDLE_TOUCH_ACTION,
          ...forcePointerEvents ? { pointerEvents: "auto" } : {}
        },
        onPointerDown: (e) => {
          if (e.pointerType === "mouse") {
            return;
          }
          e.stopPropagation();
          e.currentTarget.setPointerCapture?.(e.pointerId);
          onAdjustmentPointerDown(elementId, e, adjH);
        },
        onMouseDown: (e) => {
          e.stopPropagation();
          onAdjustmentPointerDown(elementId, e, adjH);
        }
      },
      adjH.key
    ))
  ] });
}
var ConnectorElementRendererMemo = /* @__PURE__ */ React19__default.default.memo(
  // oxlint-disable-next-line prefer-arrow-callback -- named fn gives the memo component its displayName
  function ConnectorElementRendererInner({
    el,
    isSelected,
    canInteract,
    showResizeHandles,
    showHoverBorder,
    selectionColorClass: selClr,
    opacity,
    zIndex,
    adjustmentHandles: adjH,
    onResizePointerDown,
    onAdjustmentPointerDown,
    animationState,
    textStyleOverrideCss
  }) {
    const shapeEl = pptx$1.hasShapeProperties(el) ? el : void 0;
    const viewWidth = Math.max(el.width, 0);
    const viewHeight = Math.max(el.height, 0);
    const svgWidth = Math.max(el.width, 1);
    const svgHeight = Math.max(el.height, 1);
    const ss = shapeEl?.shapeStyle;
    const strokeWidth = Math.max(0, ss?.strokeWidth ?? 2);
    const strokeColor = chunkK5KZYY7I_js.normalizeHexColor(ss?.strokeColor, chunkK5KZYY7I_js.DEFAULT_STROKE_COLOR);
    const strokePaint = chunkK5KZYY7I_js.colorWithOpacity(strokeColor, ss?.strokeOpacity);
    const dashType = chunkK5KZYY7I_js.normalizeStrokeDashType(ss?.strokeDash);
    const dashArray = chunkK5KZYY7I_js.getSvgStrokeDasharray(
      dashType,
      Math.max(strokeWidth, 1),
      ss?.customDashSegments,
      ss?.lineCap
    );
    const startArrow = ss?.connectorStartArrow;
    const endArrow = ss?.connectorEndArrow;
    const compoundLine = ss?.compoundLine;
    const markerSeed = pptx.svgIdToken(el.id);
    const startMarkerId = `${markerSeed}-sel-start`;
    const endMarkerId = `${markerSeed}-sel-end`;
    const compoundOffsets = chunkK5KZYY7I_js.getCompoundLineOffsets(compoundLine, strokeWidth);
    const compoundWidths = chunkK5KZYY7I_js.getCompoundLineWidths(compoundLine, strokeWidth);
    const strokeCap = pptx.svgLineCap(ss?.lineCap, dashArray !== void 0);
    const textEl = pptx$1.hasTextProperties(el) ? el : void 0;
    const connectorText = textEl?.text?.trim() ?? "";
    const connectorTextSegments = textEl?.textSegments;
    const connectorTextStyle = textEl?.textStyle;
    const pathGeometry = shapeEl ? chunkK5KZYY7I_js.getConnectorPathGeometry(shapeEl) : {
      pathData: `M 0 0 L ${viewWidth} ${viewHeight}`,
      startX: 0,
      startY: 0,
      endX: viewWidth,
      endY: viewHeight
    };
    const hitTargetWidth = Math.max(strokeWidth * 3, 14);
    const paintPathData = pptx.connectorSquareCapPath(
      pathGeometry.pathData,
      ss,
      strokeWidth,
      compoundOffsets.length > 1 || !!startArrow && startArrow !== "none" || !!endArrow && endArrow !== "none"
    ) ?? pathGeometry.pathData;
    const snapTransform = pptx.connectorSnapTransform(
      el,
      !pptx.connectorNeedsPath(shapeEl?.shapeType),
      compoundOffsets.length,
      strokeWidth
    );
    const selColor = selClr === "blue-400" ? "#60a5fa" : "#3b82f6";
    const lineShadow = chunkK5KZYY7I_js.buildLineShadowCss(el);
    const lineGlow = chunkK5KZYY7I_js.buildLineGlowFilter(el);
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "div",
      {
        "data-pptx-element": "true",
        "data-element-id": el.id,
        role: chunkK5KZYY7I_js.getAriaRole(el, { actionable: false }),
        "aria-label": chunkK5KZYY7I_js.getAriaLabel(el),
        "aria-roledescription": chunkK5KZYY7I_js.getAriaRoleDescription(el),
        "aria-selected": isSelected ? true : void 0,
        className: "absolute",
        style: {
          left: el.x,
          top: el.y,
          width: viewWidth,
          height: viewHeight,
          ["--pptx-selection-width"]: `${viewWidth}px`,
          ["--pptx-selection-height"]: `${viewHeight}px`,
          transform: pptx.connectorWrapperTransform(el),
          transformOrigin: "center",
          background: "transparent",
          border: "none",
          pointerEvents: "none",
          opacity,
          zIndex,
          visibility: animationState?.visible === false ? "hidden" : "visible",
          animation: animationState?.cssAnimation,
          ...lineGlow ? { filter: lineGlow } : {}
        },
        children: [
          textStyleOverrideCss && /* @__PURE__ */ jsxRuntime.jsx("style", { children: textStyleOverrideCss }),
          /* @__PURE__ */ jsxRuntime.jsxs(
            "svg",
            {
              width: svgWidth,
              height: svgHeight,
              viewBox: `0 0 ${svgWidth} ${svgHeight}`,
              preserveAspectRatio: "none",
              style: { overflow: "visible", pointerEvents: "none" },
              children: [
                /* @__PURE__ */ jsxRuntime.jsxs("defs", { children: [
                  chunkK5KZYY7I_js.renderConnectorMarker(
                    startMarkerId,
                    startArrow,
                    strokePaint,
                    ss?.connectorStartArrowWidth,
                    ss?.connectorStartArrowLength
                  ),
                  chunkK5KZYY7I_js.renderConnectorMarker(
                    endMarkerId,
                    endArrow,
                    strokePaint,
                    ss?.connectorEndArrowWidth,
                    ss?.connectorEndArrowLength
                  ),
                  lineShadow && /* @__PURE__ */ jsxRuntime.jsx("filter", { id: `${markerSeed}-line-shadow`, x: "-50%", y: "-50%", width: "200%", height: "200%", children: /* @__PURE__ */ jsxRuntime.jsx(
                    "feDropShadow",
                    {
                      dx: ss?.lineShadowOffsetX ?? 2,
                      dy: ss?.lineShadowOffsetY ?? 2,
                      stdDeviation: Math.max(0, (ss?.lineShadowBlur ?? 4) / 2),
                      floodColor: ss?.lineShadowColor ?? "#000000",
                      floodOpacity: ss?.lineShadowOpacity ?? 0.35
                    }
                  ) })
                ] }),
                isSelected && /* @__PURE__ */ jsxRuntime.jsx(
                  "path",
                  {
                    "data-export-ignore": "true",
                    d: pathGeometry.pathData,
                    fill: "none",
                    stroke: pptx.getSelectionOutlineColor(selColor),
                    strokeWidth: Math.max(strokeWidth, 2) + 6,
                    strokeOpacity: 0.35,
                    strokeLinecap: "round",
                    strokeLinejoin: "round",
                    vectorEffect: "non-scaling-stroke",
                    style: { pointerEvents: "none" }
                  }
                ),
                !isSelected && showHoverBorder && /* @__PURE__ */ jsxRuntime.jsx(
                  "path",
                  {
                    "data-export-ignore": "true",
                    d: pathGeometry.pathData,
                    fill: "none",
                    stroke: "#93c5fd",
                    strokeWidth: Math.max(strokeWidth, 2) + 4,
                    strokeOpacity: 0,
                    strokeLinecap: "round",
                    strokeLinejoin: "round",
                    vectorEffect: "non-scaling-stroke",
                    className: "transition-[stroke-opacity] duration-150 group-hover:stroke-opacity-40",
                    style: { pointerEvents: "none" }
                  }
                ),
                /* @__PURE__ */ jsxRuntime.jsx(
                  "path",
                  {
                    d: pathGeometry.pathData,
                    fill: "none",
                    stroke: "transparent",
                    strokeWidth: hitTargetWidth,
                    strokeLinecap: "round",
                    strokeLinejoin: "round",
                    style: {
                      pointerEvents: "stroke",
                      cursor: canInteract ? "move" : "default"
                    }
                  }
                ),
                compoundOffsets.map((offset, idx) => /* @__PURE__ */ jsxRuntime.jsx(
                  "path",
                  {
                    "data-pptx-line": "",
                    d: paintPathData,
                    fill: "none",
                    stroke: strokePaint,
                    strokeWidth: Math.max(compoundWidths[idx] ?? strokeWidth, 1),
                    strokeDasharray: dashArray,
                    strokeLinecap: strokeCap,
                    strokeLinejoin: "round",
                    markerStart: idx === 0 && startArrow && startArrow !== "none" ? `url(#${startMarkerId})` : void 0,
                    markerEnd: idx === compoundOffsets.length - 1 && endArrow && endArrow !== "none" ? `url(#${endMarkerId})` : void 0,
                    vectorEffect: "non-scaling-stroke",
                    filter: idx === 0 && lineShadow ? `url(#${markerSeed}-line-shadow)` : void 0,
                    style: {
                      pointerEvents: "none",
                      // Never under one device pixel on screen (shared `device-pixel-stroke`).
                      strokeWidth: pptx.connectorStrandScreenWidth(compoundWidths, strokeWidth, idx),
                      ...offset !== 0 ? {
                        transform: `translate(0, ${offset}px)`
                      } : snapTransform ? { transform: snapTransform } : {}
                    }
                  },
                  idx
                )),
                isSelected && /* @__PURE__ */ jsxRuntime.jsxs("g", { "data-export-ignore": "true", children: [
                  /* @__PURE__ */ jsxRuntime.jsx(
                    "circle",
                    {
                      cx: pathGeometry.startX,
                      cy: pathGeometry.startY,
                      r: 4,
                      fill: selColor,
                      stroke: "white",
                      strokeWidth: 1.5,
                      style: { pointerEvents: "none" }
                    }
                  ),
                  /* @__PURE__ */ jsxRuntime.jsx(
                    "circle",
                    {
                      cx: pathGeometry.endX,
                      cy: pathGeometry.endY,
                      r: 4,
                      fill: selColor,
                      stroke: "white",
                      strokeWidth: 1.5,
                      style: { pointerEvents: "none" }
                    }
                  )
                ] })
              ]
            }
          ),
          connectorTextSegments && /* @__PURE__ */ jsxRuntime.jsx(
            ConnectorTextOverlay,
            {
              connectorText,
              connectorTextSegments,
              connectorTextStyle
            }
          ),
          showResizeHandles && /* @__PURE__ */ jsxRuntime.jsx(
            ResizeHandles,
            {
              elementId: el.id,
              adjustmentHandles: adjH,
              onResizePointerDown,
              onAdjustmentPointerDown,
              forcePointerEvents: true
            }
          )
        ]
      }
    );
  }
);
var ConnectorElementRenderer = /* @__PURE__ */ withDisplayName(
  ConnectorElementRendererMemo,
  "ConnectorElementRenderer"
);
function getElementInteractionProps({
  element,
  isEditableText,
  canInteract,
  isInlineEditing,
  isActionable,
  isPresentationPassive,
  onInlineEditCancel,
  onActionClick
}) {
  const hasHoverAction = Boolean(element.actionHover);
  const highlight = pptx.resolveElementHighlightClick(element.actionClick, element.actionHover);
  const hoverLeaveStyle = highlight.hover?.leaveStyle;
  return {
    onKeyDown: (event) => {
      if (event.key === "Enter" && isEditableText && canInteract && !isInlineEditing) {
        event.preventDefault();
        event.stopPropagation();
        event.currentTarget.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
      } else if (event.key === "Escape" && isInlineEditing) {
        event.preventDefault();
        event.stopPropagation();
        onInlineEditCancel();
      } else if ((event.key === "Enter" || event.key === " ") && isActionable) {
        event.preventDefault();
        event.stopPropagation();
        event.currentTarget.click();
      }
    },
    onClick: (event) => {
      if (!element.actionClick || !onActionClick) {
        return;
      }
      const shouldTrigger = !canInteract || event.ctrlKey || event.metaKey;
      if (!shouldTrigger) {
        return;
      }
      event.stopPropagation();
      event.preventDefault();
      if (highlight.click) {
        const target = event.currentTarget;
        const { style, clearStyle, durationMs } = highlight.click;
        pptx.applyHighlightClickStyle(target, style);
        window.setTimeout(() => {
          pptx.applyHighlightClickStyle(target, clearStyle);
        }, durationMs);
      }
      onActionClick(element.id, element.actionClick);
    },
    onMouseEnter: (event) => {
      if (highlight.hover) {
        pptx.applyHighlightClickStyle(event.currentTarget, highlight.hover.enterStyle);
      }
      if (isPresentationPassive && element.actionHover && onActionClick && (element.actionHover.url || element.actionHover.targetSlideIndex !== void 0)) {
        onActionClick(element.id, element.actionHover);
      }
    },
    onMouseLeave: hasHoverAction && hoverLeaveStyle ? (event) => {
      pptx.applyHighlightClickStyle(event.currentTarget, hoverLeaveStyle);
    } : void 0,
    title: canInteract && element.actionClick ? void 0 : element.actionClick?.tooltip || element.actionHover?.tooltip || void 0
  };
}
function renderDagDuotoneFilterForElement(el) {
  if (!chunkK5KZYY7I_js.hasDagDuotoneEffect(el)) {
    return null;
  }
  const duotone = el.shapeStyle?.dagDuotone;
  if (!duotone) {
    return null;
  }
  return chunkK5KZYY7I_js.renderDagDuotoneSvgFilter(el.id, duotone.color1, duotone.color2);
}
function getContainerStyle({
  el,
  isFullscreenMedia,
  isImg,
  zIndex,
  opacity,
  animationState,
  shapeVisualStyle,
  has3DExtrusion,
  templateEditing,
  edgeBleed
}) {
  const ss = pptx$1.hasShapeProperties(el) ? el.shapeStyle : void 0;
  const isPicture = el.type === "picture" || el.type === "image";
  const blurGrowVisible = Boolean(
    ss?.blurGrow && typeof ss.blurRadius === "number" && ss.blurRadius > 0
  );
  const overflowValue = has3DExtrusion || blurGrowVisible || isPicture ? "visible" : isImg || el.type === "media" ? "hidden" : void 0;
  const painted = pptx.paintedElementSize(el);
  const fs = pptx.MEDIA_FULLSCREEN_OVERLAY_STYLE;
  const heightStyle = isFullscreenMedia ? { height: fs.height } : el.type === "table" ? pptx.elementContainerHeightStyle(el, painted.height) : { height: painted.height };
  const style = {
    left: isFullscreenMedia ? fs.left : el.x,
    top: isFullscreenMedia ? fs.top : el.y,
    width: isFullscreenMedia ? fs.width : painted.width,
    ...heightStyle,
    transform: isFullscreenMedia ? fs.transform : chunkK5KZYY7I_js.getElementTransform(el),
    transformOrigin: "center",
    overflow: overflowValue,
    clipPath: isPicture ? void 0 : isImg && !has3DExtrusion ? chunkK5KZYY7I_js.getCropShapeClipPath(el) : void 0,
    zIndex: isFullscreenMedia ? fs.zIndex : zIndex,
    visibility: animationState?.visible === false ? "hidden" : "visible",
    animation: animationState?.cssAnimation,
    background: isFullscreenMedia ? fs.background : void 0,
    transition: isFullscreenMedia ? fs.transition : void 0,
    borderColor: isFullscreenMedia ? fs.borderColor : void 0,
    ...shapeVisualStyle,
    ...isPicture ? {
      backgroundColor: "transparent",
      backgroundImage: void 0,
      backgroundRepeat: void 0,
      backgroundSize: void 0,
      backgroundPosition: void 0,
      borderRadius: void 0,
      clipPath: void 0,
      overflow: "visible"
    } : {},
    // COMPOSE the effect alpha (`a:alphaModFix` on the effect DAG) with the
    // element opacity instead of letting the spread clobber it. The other four
    // bindings multiply the two; React spread the shape style over its own
    // `opacity` key, so a half-transparent element carrying a DAG alpha
    // rendered at the DAG's alpha alone.
    opacity: pptx.getAnimationOpacity(
      animationState,
      typeof shapeVisualStyle.opacity === "number" ? (opacity ?? 1) * shapeVisualStyle.opacity : opacity
    ),
    // Editable-template affordance: a distinct amber dashed ring + slight
    // transparency so inherited master/layout shapes read as "template" while
    // edit-template mode is on. Applied after the shape style so it wins; never
    // set for normal slide content or while the mode is off.
    ...templateEditing ? { outline: "2px dashed rgb(217, 119, 6)", outlineOffset: "1px", opacity: opacity ?? 0.95 } : {}
  };
  return {
    ...style,
    ...pptx.abuttingEdgeBleedStyle(
      el,
      edgeBleed,
      style
    )
  };
}
function shapeParams(element) {
  const style = pptx$1.hasShapeProperties(element) ? element.shapeStyle : void 0;
  const strokeWidth = pptx.paintedStrokeWidth(style);
  const strokeColor = chunkK5KZYY7I_js.normalizeHexColor(style?.strokeColor, chunkK5KZYY7I_js.DEFAULT_STROKE_COLOR);
  const fillColor = chunkK5KZYY7I_js.normalizeHexColor(style?.fillColor, chunkK5KZYY7I_js.DEFAULT_FILL_COLOR);
  const hasFill = style?.fillColor !== void 0 && style.fillColor !== "transparent" || Boolean(chunkK5KZYY7I_js.buildCssGradientFromShapeStyle(style) || style?.fillGradient) || style?.fillMode === "pattern" && Boolean(style.fillPatternPreset);
  return { hf: hasFill, fc: fillColor, sw: strokeWidth, sc: strokeColor };
}
var Extrusion3DOverlayMemo = /* @__PURE__ */ React19__default.default.memo(
  // oxlint-disable-next-line prefer-arrow-callback -- named fn gives the memo component its displayName
  function Extrusion3DOverlayInner({ data }) {
    if (!data.hasExtrusion || data.panels.length === 0) {
      return null;
    }
    return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "extrusion-3d-wrapper", style: data.wrapperStyle, "aria-hidden": "true", children: [
      data.panels.map((panel) => /* @__PURE__ */ jsxRuntime.jsx(
        "div",
        {
          className: `extrusion-3d-panel extrusion-3d-panel--${panel.side}`,
          style: panel.style
        },
        panel.side
      )),
      data.materialOverlay && /* @__PURE__ */ jsxRuntime.jsx(
        "div",
        {
          className: "extrusion-3d-material-overlay",
          style: {
            position: "absolute",
            inset: 0,
            backgroundImage: data.materialOverlay,
            pointerEvents: "none",
            borderRadius: "inherit",
            transform: data.frontFaceStyle.transform,
            transformStyle: "preserve-3d",
            backfaceVisibility: "hidden",
            mixBlendMode: "normal"
          }
        }
      )
    ] });
  }
);
var Extrusion3DOverlay = /* @__PURE__ */ withDisplayName(
  Extrusion3DOverlayMemo,
  "Extrusion3DOverlay"
);
function getScopedElementHandlers(elementId, options) {
  const cellSelectHandler = options.onTableCellSelect ? (cell) => options.onTableCellSelect?.(cell, elementId) : void 0;
  const cellCommitHandler = options.onCommitCellEdit ? (rowIndex, colIndex, text, end) => options.onCommitCellEdit?.(elementId, rowIndex, colIndex, text, end) : void 0;
  const colResizeHandler = options.onResizeTableColumns ? (newWidths) => options.onResizeTableColumns?.(elementId, newWidths) : void 0;
  const rowResizeHandler = options.onResizeTableRow ? (rowIndex, newHeight) => options.onResizeTableRow?.(elementId, rowIndex, newHeight) : void 0;
  const smartArtUpdateHandler = options.onUpdateSmartArtElement ? (
    // The SmartArt and chart renderers build `updates` from the element as drawn, linked
    // content withheld; what the edit kept goes back to the model's own data.
    (updates) => options.onUpdateSmartArtElement?.(elementId, pptx.restoreLinkedContent(updates))
  ) : void 0;
  return {
    cellSelectHandler,
    cellCommitHandler,
    colResizeHandler,
    rowResizeHandler,
    smartArtUpdateHandler
  };
}
function renderOutlinePaint(paint) {
  if (paint.kind === "pattern") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "pattern",
      {
        id: paint.id,
        width: paint.width,
        height: paint.height,
        patternUnits: "userSpaceOnUse",
        children: /* @__PURE__ */ jsxRuntime.jsx("image", { href: paint.href, width: paint.width, height: paint.height })
      }
    );
  }
  if (paint.kind === "rectPath") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "pattern",
      {
        id: paint.id,
        patternUnits: "objectBoundingBox",
        patternContentUnits: "objectBoundingBox",
        width: 1,
        height: 1,
        children: /* @__PURE__ */ jsxRuntime.jsx("image", { href: paint.href, x: 0, y: 0, width: 1, height: 1, preserveAspectRatio: "none" })
      }
    );
  }
  const stops = paint.stops.map((stop, idx) => /* @__PURE__ */ jsxRuntime.jsx(
    "stop",
    {
      offset: stop.offset,
      stopColor: stop.color,
      stopOpacity: typeof stop.opacity === "number" ? stop.opacity : void 0
    },
    idx
  ));
  if (paint.kind === "radial") {
    return /* @__PURE__ */ jsxRuntime.jsx("radialGradient", { id: paint.id, cx: paint.cx, cy: paint.cy, r: paint.r, children: stops });
  }
  return /* @__PURE__ */ jsxRuntime.jsx("linearGradient", { id: paint.id, x1: paint.x1, y1: paint.y1, x2: paint.x2, y2: paint.y2, children: stops });
}
function ShapeEffectOverlay({
  element,
  animatesFill = false,
  animatesStroke = false,
  suppressReflection = false
}) {
  const fx = pptx.getComputedEffectStyle(element);
  const overlay = fx.fillOverlay;
  const reflection = suppressReflection ? void 0 : fx.reflection;
  const softEdge = pptx.getShapeEffectFilterDefs(element);
  const bevelLightingFilter = pptx.getBevelLightingSvgFilter(element);
  const strokeOutline = pptx.buildStrokeOutline(element);
  const hollowHit = pptx.buildHollowHitOutline(element);
  const fillLayer = pptx.getSilhouetteFillLayer(element);
  const overlayFill = pptx.buildSubpathFillOverlay(element);
  const subpathFill = overlayFill?.silhouette && (chunkK5KZYY7I_js.rendersCustomVectorPath(element) || chunkK5KZYY7I_js.rendersWedgeCalloutVector(element)) ? void 0 : overlayFill;
  if (!overlay && !softEdge && !bevelLightingFilter && !strokeOutline && !hollowHit && !subpathFill && !fillLayer && !reflection) {
    return null;
  }
  const fillOverlayStyle = overlay ? {
    position: "absolute",
    inset: 0,
    ...pptx$1.isImageLikeElement(element) ? chunkK5KZYY7I_js.getImageSurfaceMaskStyle(element) : {},
    background: overlay.color,
    mixBlendMode: overlay.blendMode,
    pointerEvents: "none"
  } : void 0;
  return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    fillLayer ? /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: "pptx-react-silhouette-fill",
        "aria-hidden": "true",
        style: fillLayer.style
      }
    ) : null,
    subpathFill ? /* @__PURE__ */ jsxRuntime.jsx(
      "svg",
      {
        className: "pptx-react-subpath-fill",
        "data-pptx-silhouette-fill": subpathFill.silhouette ? "" : void 0,
        "aria-hidden": "true",
        viewBox: `0 0 ${subpathFill.viewBoxWidth} ${subpathFill.viewBoxHeight}`,
        preserveAspectRatio: "none",
        style: {
          position: "absolute",
          inset: 0,
          width: "100%",
          height: "100%"
        },
        children: subpathFill.paints.map((paint, idx) => /* @__PURE__ */ jsxRuntime.jsx(
          "path",
          {
            d: paint.d,
            fill: animatesFill ? "inherit" : paint.fill,
            stroke: "none"
          },
          idx
        ))
      }
    ) : null,
    softEdge ? /* @__PURE__ */ jsxRuntime.jsx(
      "svg",
      {
        width: 0,
        height: 0,
        "aria-hidden": "true",
        style: {
          position: "absolute",
          width: 0,
          height: 0,
          overflow: "hidden"
        },
        children: /* @__PURE__ */ jsxRuntime.jsx("defs", { dangerouslySetInnerHTML: { __html: softEdge.filterMarkup } })
      }
    ) : null,
    bevelLightingFilter ? /* @__PURE__ */ jsxRuntime.jsx(
      "svg",
      {
        width: 0,
        height: 0,
        "aria-hidden": "true",
        style: {
          position: "absolute",
          width: 0,
          height: 0,
          overflow: "hidden"
        },
        children: /* @__PURE__ */ jsxRuntime.jsx("defs", { dangerouslySetInnerHTML: { __html: bevelLightingFilter.filterMarkup } })
      }
    ) : null,
    fillOverlayStyle ? /* @__PURE__ */ jsxRuntime.jsx("div", { className: "pptx-react-fill-overlay", "aria-hidden": "true", style: fillOverlayStyle }) : null,
    strokeOutline ? /* @__PURE__ */ jsxRuntime.jsxs(
      "svg",
      {
        className: "pptx-react-gradient-outline",
        "data-pptx-outline": "",
        "aria-hidden": "true",
        viewBox: pptx.strokeOutlineViewBox(element),
        preserveAspectRatio: "none",
        style: {
          position: "absolute",
          inset: 0,
          width: "100%",
          height: "100%",
          minWidth: 1,
          minHeight: 1,
          overflow: "visible",
          pointerEvents: "none"
        },
        children: [
          strokeOutline.paint ? /* @__PURE__ */ jsxRuntime.jsx("defs", { children: renderOutlinePaint(strokeOutline.paint) }) : null,
          strokeOutline.markers && /* @__PURE__ */ jsxRuntime.jsx("defs", { dangerouslySetInnerHTML: { __html: strokeOutline.markers.markup } }),
          strokeOutline.strands.map((strand, idx) => /* @__PURE__ */ jsxRuntime.jsx(
            "path",
            {
              d: strand.d ?? strokeOutline.d,
              markerStart: idx === 0 ? strokeOutline.markers?.start : void 0,
              markerEnd: idx === 0 ? strokeOutline.markers?.end : void 0,
              fill: "none",
              stroke: animatesStroke ? "inherit" : strokeOutline.stroke,
              strokeWidth: strand.strokeWidth,
              strokeDasharray: strokeOutline.dashArray,
              strokeLinecap: strokeOutline.lineCap,
              strokeLinejoin: strokeOutline.lineJoin,
              style: {
                // Never under one device pixel on screen (shared `device-pixel-stroke`).
                strokeWidth: strand.cssStrokeWidth,
                transform: strand.cssTransform ?? (strand.offset !== 0 ? `translate(0, ${strand.offset}px)` : void 0)
              }
            },
            idx
          ))
        ]
      }
    ) : null,
    hollowHit?.textCss ? /* @__PURE__ */ jsxRuntime.jsx("style", { children: hollowHit.textCss }) : null,
    hollowHit ? /* @__PURE__ */ jsxRuntime.jsx(
      "svg",
      {
        "aria-hidden": "true",
        viewBox: pptx.strokeOutlineViewBox(element),
        preserveAspectRatio: "none",
        style: {
          position: "absolute",
          inset: 0,
          width: "100%",
          height: "100%",
          minWidth: 1,
          minHeight: 1,
          overflow: "visible",
          pointerEvents: "none"
        },
        children: /* @__PURE__ */ jsxRuntime.jsx(
          "path",
          {
            d: hollowHit.d,
            fill: hollowHit.fill,
            stroke: hollowHit.stroke,
            strokeWidth: hollowHit.strokeWidth,
            style: { pointerEvents: hollowHit.pointerEvents }
          }
        )
      }
    ) : null,
    reflection ? /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: "pptx-react-reflection",
        "aria-hidden": "true",
        style: reflection,
        children: /* @__PURE__ */ jsxRuntime.jsx(StaticElementRenderer, { element, positioned: false, suppressReflection: true })
      }
    ) : null
  ] });
}
var ElementRenderer = /* @__PURE__ */ React19__default.default.memo(
  // oxlint-disable-next-line prefer-arrow-callback -- named fn gives the memo component its displayName
  function ElementRendererInner(props) {
    const element = useLinkedContentView(props.element);
    const activeSlide = useLinkedContentView(props.activeSlide);
    const allSlides = useLinkedContentView(props.allSlides);
    const tableStyleContext = useLinkedContentView(props.tableStyleContext);
    return /* @__PURE__ */ jsxRuntime.jsx(
      ElementErrorBoundary,
      {
        element: props.element,
        slideId: props.activeSlide?.id,
        onElementRenderError: props.onElementRenderError,
        children: /* @__PURE__ */ jsxRuntime.jsx(
          ElementRendererImpl,
          {
            ...props,
            element,
            activeSlide,
            allSlides,
            tableStyleContext
          }
        )
      },
      props.element.id
    );
  }
);
var ElementRendererImpl = /* @__PURE__ */ React19__default.default.memo(
  // oxlint-disable-next-line prefer-arrow-callback -- keep the implementation named in React stacks
  function ElementRendererImpl2({
    element: el,
    activeSlide,
    isSelected,
    isInlineEditing,
    inlineEditingText,
    canInteract,
    presenting,
    spellCheckEnabled,
    mediaDataUrls,
    tableEditorState,
    selectionColorClass: selClr,
    showHoverBorder,
    opacity,
    templateEditing,
    zIndex,
    edgeBleed,
    imageAltText,
    showResizeHandles,
    renderInk: doInk,
    renderGroups: doGrp,
    adjustmentHandles: adjH,
    onResizePointerDown,
    onAdjustmentPointerDown,
    onInlineEditChange,
    onInlineEditCommit,
    onInlineEditCancel,
    onTableCellSelect,
    onCommitCellEdit,
    onUpdateSmartArtElement,
    onFormatText,
    onResizeTableColumns,
    onResizeTableRow,
    findHighlights,
    onActionClick,
    onHyperlinkClick,
    animationState,
    presentationElementStates,
    allSlides,
    zoomCanvasSize,
    onZoomClick,
    sourceSlideIndex,
    fieldContext,
    tableStyleContext
  }) {
    pptx.probeElementRenderFault(el);
    const {
      cellSelectHandler,
      cellCommitHandler,
      colResizeHandler,
      rowResizeHandler,
      smartArtUpdateHandler
    } = getScopedElementHandlers(el.id, {
      onTableCellSelect,
      onCommitCellEdit,
      onResizeTableColumns,
      onResizeTableRow,
      onUpdateSmartArtElement
    });
    const chartUpdateHandler = smartArtUpdateHandler;
    const { hf, fc, sw, sc } = shapeParams(el);
    const allow = pptx.resolveElementInteractivity(el);
    const backgroundAnimationState = pptx.getBackgroundAnimationState(el, presentationElementStates);
    const effectPlacement = pptx.getShapeEffectLayerPlacement(el);
    const visualAnimationState = backgroundAnimationState ?? animationState;
    const isTxt = chunkK5KZYY7I_js.isEditableTextElement(el) && allow.textEditable;
    const txtSE = pptx$1.hasTextProperties(el) ? el.textStyle : void 0;
    const textStyleOverrideCss = pptx.buildTextStyleOverrideCss(el.id, visualAnimationState?.textStyle);
    const ss = chunkK5KZYY7I_js.getShapeVisualStyle(
      el,
      hf,
      fc,
      sw,
      sc,
      visualAnimationState?.animatesFill,
      visualAnimationState?.animatesStroke
    );
    const ts = chunkK5KZYY7I_js.getTextStyleForElement(el, chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR);
    const isImg = el.type === "picture" || el.type === "image";
    const vs = chunkK5KZYY7I_js.renderVectorShape(
      el,
      isImg ? false : hf,
      fc,
      sw,
      sc,
      visualAnimationState?.animatesFill,
      visualAnimationState?.animatesStroke
    );
    const isModel3D = el.type === "model3d";
    const isConn = chunkK5KZYY7I_js.isConnectorOrLineElement(el);
    const shapeStyle3d = pptx$1.hasShapeProperties(el) ? el.shapeStyle : void 0;
    const extrusionData = React19.useMemo(
      () => chunkK5KZYY7I_js.build3DExtrusionData(shapeStyle3d?.shape3d, shapeStyle3d?.scene3d, fc, el.width, el.height),
      [shapeStyle3d?.shape3d, shapeStyle3d?.scene3d, fc, el.width, el.height]
    );
    const actionAffordance = useActionAffordance(el, canInteract);
    const [isMediaPlaying, setIsMediaPlaying] = React19.useState(false);
    const handleMediaPlayStateChange = React19.useCallback((playing) => {
      setIsMediaPlaying(playing);
    }, []);
    if (!pptx.isElementRendered(el)) {
      return null;
    }
    if (isConn) {
      return /* @__PURE__ */ jsxRuntime.jsx(
        ConnectorElementRenderer,
        {
          el,
          isSelected,
          canInteract,
          showResizeHandles: showResizeHandles && allow.resizable,
          showHoverBorder,
          selectionColorClass: selClr,
          opacity,
          zIndex,
          adjustmentHandles: adjH,
          onResizePointerDown,
          onAdjustmentPointerDown,
          animationState,
          textStyleOverrideCss
        }
      );
    }
    const effectiveCanInteract = canInteract && allow.selectable;
    const effectiveIsInlineEditing = isInlineEditing && canInteract && allow.textEditable;
    const canEditSmartArt = effectiveCanInteract && allow.textEditable;
    const canEditChart = effectiveCanInteract;
    const hasAction = Boolean(el.actionClick && onActionClick);
    const isZoom = el.type === "zoom" && Boolean(onZoomClick);
    const aria = pptx.resolveElementAriaAttributes(el, {
      hasActionHandler: Boolean(onActionClick),
      hasHyperlinkHandler: Boolean(onHyperlinkClick),
      hasZoomHandler: Boolean(onZoomClick)
    });
    const isActionable = aria.actionable;
    const selB = isSelected ? `outline-1 -outline-offset-1 outline-${selClr} ring-2 ring-${selClr}/50` : showHoverBorder ? "outline-1 -outline-offset-1 outline-transparent hover:outline-primary/40" : "";
    const cur = effectiveIsInlineEditing ? "cursor-text" : effectiveCanInteract ? !allow.movable ? "cursor-default" : "cursor-move" : hasAction || isZoom ? "cursor-pointer" : "";
    const isPresentationPassive = presenting === true;
    const isFullscreenMedia = el.type === "media" && pptx.isMediaFullscreenActive({
      fullScreen: el.fullScreen,
      presenting: isPresentationPassive,
      playing: isMediaPlaying
    });
    const hitTargetStyle = pptx.shouldRenderHitTarget(effectiveCanInteract, isPresentationPassive) ? pptx.elementHitTargetStyle(el) : void 0;
    const isFocusable = effectiveCanInteract || isActionable;
    const backgroundLayerStyle = backgroundAnimationState ? pptx.getShapeEffectAnimationLayerStyle(el, ss, backgroundAnimationState) : void 0;
    const containerStyle = getContainerStyle({
      el,
      isFullscreenMedia,
      isImg: isImg || isModel3D,
      zIndex,
      opacity,
      animationState,
      shapeVisualStyle: backgroundAnimationState ? {} : ss,
      has3DExtrusion: extrusionData.hasExtrusion,
      templateEditing,
      edgeBleed
    });
    const interactionProps = getElementInteractionProps({
      element: el,
      isEditableText: isTxt,
      canInteract: effectiveCanInteract,
      isInlineEditing: effectiveIsInlineEditing,
      isActionable,
      isPresentationPassive,
      onInlineEditCancel,
      onActionClick
    });
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "div",
      {
        "data-pptx-element": "true",
        "data-element-id": el.id,
        "data-export-original-outline": containerStyle.outline ?? "none",
        "data-export-original-outline-offset": containerStyle.outlineOffset ?? "0px",
        "data-export-original-box-shadow": containerStyle.boxShadow ?? "none",
        "data-pptx-action": isActionable ? "click" : void 0,
        role: aria.role,
        "aria-label": aria.label,
        "aria-roledescription": aria.roleDescription,
        "aria-description": aria.description,
        "aria-hidden": aria.hidden ? true : void 0,
        "aria-selected": isSelected ? true : void 0,
        tabIndex: isFocusable ? 0 : -1,
        className: chunkK5KZYY7I_js.cn(
          "absolute",
          "focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-500",
          cur,
          // During a show this must stay EMPTY: `PRESENTATION_HIT_TEST_CSS`
          // (injected by `PresentationStage`) owns hit-testing there, because
          // it is the only form that can re-enable an action shape nested
          // inside inert scenery - an inline `pointer-events: none` on the
          // group could never do that, and React was the one binding that
          // wrote it. Off the show stage the inline rule still applies.
          pptx.inlineElementPointerEvents({
            interactive: effectiveCanInteract || isActionable,
            presenting: presenting === true
          }) === "none" ? "pointer-events-none" : "",
          // An unfilled, textless shape is a FRAME: PowerPoint hit-tests it on its
          // outline only, so its interior must not swallow clicks meant for what it
          // is drawn over. ShapeEffectOverlay paints a transparent
          // pointer-events:stroke band that opts the outline back in.
          pptx.passesClicksThroughBox(el) ? "pointer-events-none" : "",
          isFullscreenMedia ? "pointer-events-auto" : "",
          selB,
          // Shared class the tooltip's `:hover` rule keys off (see
          // `ACTION_AFFORDANCE_CSS`), replacing React's Tailwind `group/link`
          // so the four non-Tailwind bindings reveal it the same way.
          actionAffordance.showLinkTooltip && pptx.LINK_TOOLTIP_HOST_CLASS
        ),
        style: {
          // The table style's drop shadow (Themed Style 1/2) sits on the clipping frame.
          ...el.type === "table" ? pptx.tableFrameCss(el.tableData, {
            tableStyleMap: tableStyleContext?.tableStyleMap,
            colorScheme: tableStyleContext?.theme?.colorScheme,
            fontScheme: tableStyleContext?.theme?.fontScheme,
            formatScheme: tableStyleContext?.theme?.formatScheme
          }) : {},
          ...containerStyle,
          ...isSelected ? selectionOutlineStyle(selClr) : {}
        },
        ...interactionProps,
        children: [
          renderDagDuotoneFilterForElement(el),
          textStyleOverrideCss && /* @__PURE__ */ jsxRuntime.jsx("style", { children: textStyleOverrideCss }),
          hitTargetStyle && /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              "aria-hidden": "true",
              "data-pptx-hit-target": "true",
              style: hitTargetStyle
            }
          ),
          backgroundAnimationState && effectPlacement.beforeBody ? /* @__PURE__ */ jsxRuntime.jsxs("div", { "data-pptx-animation-layer": "background", style: backgroundLayerStyle, children: [
            /* @__PURE__ */ jsxRuntime.jsx(
              ShapeEffectOverlay,
              {
                element: el,
                animatesFill: visualAnimationState?.animatesFill,
                animatesStroke: visualAnimationState?.animatesStroke
              }
            ),
            extrusionData.hasExtrusion && /* @__PURE__ */ jsxRuntime.jsx(Extrusion3DOverlay, { data: extrusionData }),
            isImg ? null : vs
          ] }) : /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
            effectPlacement.beforeBody && /* @__PURE__ */ jsxRuntime.jsx(
              ShapeEffectOverlay,
              {
                element: el,
                animatesFill: visualAnimationState?.animatesFill,
                animatesStroke: visualAnimationState?.animatesStroke
              }
            ),
            extrusionData.hasExtrusion && /* @__PURE__ */ jsxRuntime.jsx(Extrusion3DOverlay, { data: extrusionData })
          ] }),
          renderBody({
            el,
            isImg,
            isEditing: effectiveIsInlineEditing,
            editText: inlineEditingText,
            spellCheck: spellCheckEnabled,
            txtSE,
            txtS: ts,
            vecShape: backgroundAnimationState && !isImg ? null : vs,
            imgStyle: chunkK5KZYY7I_js.getImageRenderStyle(el),
            imgFilter: chunkK5KZYY7I_js.getImageEffectsFilter(el),
            imgOpacity: chunkK5KZYY7I_js.getImageEffectsOpacity(el),
            imgAlt: imageAltText,
            isTxtEl: isTxt,
            media: mediaDataUrls,
            tableSt: tableEditorState,
            isSel: isSelected,
            doInk,
            doGrp,
            renderGroupChild: (child, index) => /* @__PURE__ */ jsxRuntime.jsx(
              StaticElementRenderer,
              {
                element: child,
                activeSlide,
                allSlides,
                mediaDataUrls,
                sourceSlideIndex,
                zIndex: index,
                animation: presentationElementStates?.get(child.id)?.cssAnimation,
                exposeElementId: true,
                parentGroupFill: pptx.getGroupChildParentFill(el),
                onActionClick: el.actionClick ? void 0 : onActionClick,
                actionRequiresModifier: effectiveCanInteract
              },
              child.id
            ),
            onEditChange: onInlineEditChange,
            onCommit: onInlineEditCommit,
            onCancel: onInlineEditCancel,
            onCellSel: cellSelectHandler,
            onCellCommit: cellCommitHandler,
            onColResize: colResizeHandler,
            onRowResize: rowResizeHandler,
            findHl: findHighlights,
            onHyperlinkClick,
            isPresentationPassive,
            // Same rule as the other four bindings: the hint belongs to the
            // editable canvas, not to a read-only viewer or the show stage.
            placeholderPromptMode: canInteract && !isPresentationPassive ? "edit" : "present",
            handleMediaPlayStateChange,
            presentationElementStates,
            slideElements: activeSlide?.elements,
            allSlides,
            zoomCanvasSize,
            onZoomClick,
            sourceSlideIndex,
            fieldContext,
            tableStyleContext,
            canEditSmartArt,
            onUpdateSmartArtElement: smartArtUpdateHandler,
            canEditChart,
            onUpdateChartElement: chartUpdateHandler,
            onFormatText
          }),
          effectPlacement.afterBody && /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              "data-pptx-animation-layer": backgroundAnimationState ? "background" : void 0,
              style: backgroundLayerStyle ?? { display: "contents" },
              children: /* @__PURE__ */ jsxRuntime.jsx(
                ShapeEffectOverlay,
                {
                  element: el,
                  animatesFill: visualAnimationState?.animatesFill,
                  animatesStroke: visualAnimationState?.animatesStroke
                }
              )
            }
          ),
          /* @__PURE__ */ jsxRuntime.jsx(ActionAffordances, { affordance: actionAffordance })
        ]
      }
    );
  }
);
function renderPressureStroke(circles, color, opacity, blendMode, keyPrefix) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    "g",
    {
      opacity,
      style: blendMode === "multiply" ? { mixBlendMode: "multiply" } : void 0,
      children: circles.map((c, j) => /* @__PURE__ */ jsxRuntime.jsx("circle", { cx: c.cx, cy: c.cy, r: c.r, fill: color }, `${keyPrefix}-pc-${j}`))
    }
  );
}
function renderNibMarkStroke(marks, color, opacity, blendMode, keyPrefix) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    "g",
    {
      opacity,
      style: blendMode === "multiply" ? { mixBlendMode: "multiply" } : void 0,
      children: marks.map((m, j) => /* @__PURE__ */ jsxRuntime.jsx(
        "ellipse",
        {
          cx: m.cx,
          cy: m.cy,
          rx: m.rPerp,
          ry: m.rTilt,
          transform: `rotate(${m.rotationDeg} ${m.cx} ${m.cy})`,
          fill: color
        },
        `${keyPrefix}-nib-${j}`
      ))
    }
  );
}
function renderStrokeView(view, pressureSensitive, replayStyle, key) {
  if (view.nibMarks) {
    return /* @__PURE__ */ jsxRuntime.jsx("g", { children: renderNibMarkStroke(view.nibMarks, view.color, view.opacity, view.blendMode, key) }, key);
  }
  if (pressureSensitive && view.circles) {
    return /* @__PURE__ */ jsxRuntime.jsx("g", { children: renderPressureStroke(view.circles, view.color, view.opacity, view.blendMode, key) }, key);
  }
  const style = {
    ...replayStyle ? { animation: replayStyle.animation, "--ink-path-length": replayStyle.pathLength } : {},
    ...view.blendMode === "multiply" ? { mixBlendMode: "multiply" } : {}
  };
  return /* @__PURE__ */ jsxRuntime.jsx(
    "path",
    {
      d: view.d,
      fill: "none",
      stroke: view.color,
      strokeWidth: view.width,
      strokeOpacity: view.opacity,
      strokeLinecap: "round",
      strokeLinejoin: "round",
      vectorEffect: "non-scaling-stroke",
      ...replayStyle ? {
        strokeDasharray: replayStyle.strokeDasharray,
        strokeDashoffset: replayStyle.strokeDashoffset
      } : {},
      ...Object.keys(style).length > 0 ? { style } : {}
    },
    key
  );
}
function renderInk(el, options) {
  const replay = options?.replay ?? false;
  const strokes = chunkK5KZYY7I_js.buildInkGroupStrokes(el, { color: "#000", width: 3 });
  const hasVariableStroke = strokes.some((s) => s.circles || s.nibMarks);
  const pressureSensitive = options?.pressureSensitive ?? hasVariableStroke;
  const replayStyles = replay ? chunkK5KZYY7I_js.getInkReplayStyles(el, options?.replayConfig) : null;
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "svg",
    {
      className: "w-full h-full pointer-events-none",
      viewBox: `0 0 ${Math.max(el.width, 1)} ${Math.max(el.height, 1)}`,
      preserveAspectRatio: "none",
      children: [
        replay && /* @__PURE__ */ jsxRuntime.jsx("style", { children: chunkK5KZYY7I_js.INK_REPLAY_KEYFRAMES }),
        strokes.map(
          (s, i) => renderStrokeView(s, pressureSensitive, replayStyles?.[i], `${el.id}-ink-${i}`)
        )
      ]
    }
  );
}
function renderGroup(children, parentGroupFill) {
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "relative w-full h-full pointer-events-none", children: pptx.filterRenderedElements(children).map((c, childIndex) => {
    const { hf, fc, sw, sc } = shapeParams(c);
    const baseSs = chunkK5KZYY7I_js.getShapeVisualStyle(c, hf, fc, sw, sc);
    const inheritedFill = pptx.resolveGroupChildFill(c, parentGroupFill);
    const ss = inheritedFill ? {
      ...baseSs,
      backgroundColor: inheritedFill.backgroundColor,
      backgroundImage: inheritedFill.backgroundImage,
      backgroundRepeat: inheritedFill.backgroundRepeat,
      backgroundSize: inheritedFill.backgroundSize,
      backgroundPosition: inheritedFill.backgroundPosition
    } : baseSs;
    const isI = c.type === "picture" || c.type === "image";
    const src = isI ? imgSrc(c) : void 0;
    const vs = chunkK5KZYY7I_js.renderVectorShape(c, isI ? false : hf, fc, sw, sc);
    const ts = chunkK5KZYY7I_js.getTextStyleForElement(c, chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR);
    const isTxt = chunkK5KZYY7I_js.isEditableTextElement(c);
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "div",
      {
        "data-element-id": c.id,
        className: "absolute",
        style: {
          left: c.x,
          top: c.y,
          width: Math.max(c.width, chunkK5KZYY7I_js.MIN_ELEMENT_SIZE),
          height: Math.max(c.height, chunkK5KZYY7I_js.MIN_ELEMENT_SIZE),
          transform: chunkK5KZYY7I_js.getElementTransform(c),
          transformOrigin: "center",
          ...ss,
          ...isI ? {
            backgroundColor: "transparent",
            backgroundImage: void 0,
            backgroundRepeat: void 0,
            backgroundSize: void 0,
            backgroundPosition: void 0,
            borderRadius: void 0,
            clipPath: void 0,
            overflow: "visible"
          } : {},
          // Explicit z-index preserves document order stacking within the
          // group: later children in the array (= later in p:grpSp XML)
          // render on top, matching PowerPoint's painter's algorithm.
          // Placed after ...ss to ensure it is never overwritten.
          zIndex: childIndex
        },
        children: [
          /* @__PURE__ */ jsxRuntime.jsx(ShapeEffectOverlay, { element: c }),
          c.type === "group" ? (
            // A nested group: recurse, chaining the inherited fill so a
            // `grpFill` shape under a fill-less sub-group still paints.
            renderGroup(c.children, pptx.getGroupChildParentFill(c, parentGroupFill))
          ) : isI && pptx.isSafeImageSrc(src) ? /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "absolute inset-0 pointer-events-none", style: chunkK5KZYY7I_js.getImageSurfaceStyle(c), children: [
            chunkK5KZYY7I_js.isImageTiled(c) ? /* @__PURE__ */ jsxRuntime.jsx(
              TiledImageLayer,
              {
                element: c,
                src,
                className: "pointer-events-none select-none w-full h-full"
              }
            ) : /* @__PURE__ */ jsxRuntime.jsx(
              "img",
              {
                src,
                alt: i18n.translationsEn["pptx.ink.groupChildAlt"],
                className: "pointer-events-none select-none",
                style: chunkK5KZYY7I_js.getImageRenderStyle(c),
                draggable: false
              }
            ),
            vs ? /* @__PURE__ */ jsxRuntime.jsx("div", { className: "pointer-events-none absolute inset-0", children: vs }) : null
          ] }) : /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
            vs,
            isTxt ? /* @__PURE__ */ jsxRuntime.jsx(
              "div",
              {
                className: "relative z-10 w-full h-full pointer-events-none whitespace-pre-wrap break-words leading-[1.3]",
                style: ts,
                children: chunkK5KZYY7I_js.renderTextSegments(c, chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR)
              }
            ) : null
          ] })
        ]
      },
      c.id
    );
  }) });
}
function renderContentPart(el, options) {
  if (el.inkStrokes && el.inkStrokes.length > 0) {
    const replay = options?.replay ?? false;
    const pressureSensitive = options?.pressureSensitive ?? true;
    const strokes = chunkK5KZYY7I_js.buildContentPartStrokes(el);
    const replayStyles = replay ? chunkK5KZYY7I_js.getContentPartReplayStyles(el.inkStrokes, options?.replayConfig) : null;
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "svg",
      {
        className: "w-full h-full pointer-events-none",
        viewBox: `0 0 ${Math.max(el.width, 1)} ${Math.max(el.height, 1)}`,
        preserveAspectRatio: "none",
        children: [
          replay && /* @__PURE__ */ jsxRuntime.jsx("style", { children: chunkK5KZYY7I_js.INK_REPLAY_KEYFRAMES }),
          strokes.map(
            (s, i) => renderStrokeView(s, pressureSensitive, replayStyles?.[i], `${el.id}-cp-ink-${i}`)
          )
        ]
      }
    );
  }
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: i18n.translationsEn["pptx.ink.contentPartFallback"] });
}
function ExcelIcon(color, size = 32) {
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "3",
        y: "3",
        width: "18",
        height: "18",
        rx: "2",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "3", y1: "9", x2: "21", y2: "9", stroke: color, strokeWidth: "1" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "3", y1: "15", x2: "21", y2: "15", stroke: color, strokeWidth: "1" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "9", y1: "3", x2: "9", y2: "21", stroke: color, strokeWidth: "1" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "15", y1: "3", x2: "15", y2: "21", stroke: color, strokeWidth: "1" })
  ] });
}
function WordIcon(color, size = 32) {
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "4",
        y: "2",
        width: "16",
        height: "20",
        rx: "2",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "7", y1: "7", x2: "17", y2: "7", stroke: color, strokeWidth: "1.5", strokeLinecap: "round" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "7", y1: "11", x2: "17", y2: "11", stroke: color, strokeWidth: "1.5", strokeLinecap: "round" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "7", y1: "15", x2: "13", y2: "15", stroke: color, strokeWidth: "1.5", strokeLinecap: "round" })
  ] });
}
function PdfIcon(color, size = 32) {
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "4",
        y: "2",
        width: "16",
        height: "20",
        rx: "2",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx("text", { x: "12", y: "14", textAnchor: "middle", fill: color, fontSize: "7", fontWeight: "bold", children: i18n.translationsEn["pptx.file.pdf"] })
  ] });
}
function VisioIcon(color, size = 32) {
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", children: [
    /* @__PURE__ */ jsxRuntime.jsx("rect", { x: "8", y: "2", width: "8", height: "5", rx: "1", stroke: color, strokeWidth: "1.5", fill: "none" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "12", y1: "7", x2: "12", y2: "10", stroke: color, strokeWidth: "1.5" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "6", y1: "10", x2: "18", y2: "10", stroke: color, strokeWidth: "1.5" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "6", y1: "10", x2: "6", y2: "13", stroke: color, strokeWidth: "1.5" }),
    /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "18", y1: "10", x2: "18", y2: "13", stroke: color, strokeWidth: "1.5" }),
    /* @__PURE__ */ jsxRuntime.jsx("rect", { x: "2", y: "13", width: "8", height: "5", rx: "1", stroke: color, strokeWidth: "1.5", fill: "none" }),
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "14",
        y: "13",
        width: "8",
        height: "5",
        rx: "1",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    )
  ] });
}
function MathIcon(color, size = 32) {
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "2",
        y: "4",
        width: "20",
        height: "16",
        rx: "2",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx(
      "text",
      {
        x: "12",
        y: "15",
        textAnchor: "middle",
        fill: color,
        fontSize: "9",
        fontStyle: "italic",
        fontWeight: "bold",
        children: "f(x)"
      }
    )
  ] });
}
function GenericOleIcon(color, size = 32) {
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", children: [
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "2",
        y: "5",
        width: "9",
        height: "7",
        rx: "1.5",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx(
      "rect",
      {
        x: "13",
        y: "12",
        width: "9",
        height: "7",
        rx: "1.5",
        stroke: color,
        strokeWidth: "1.5",
        fill: "none"
      }
    ),
    /* @__PURE__ */ jsxRuntime.jsx(
      "line",
      {
        x1: "11",
        y1: "8.5",
        x2: "13",
        y2: "15.5",
        stroke: color,
        strokeWidth: "1.5",
        strokeLinecap: "round"
      }
    )
  ] });
}
function getOleIcon(type, color, size = 32) {
  switch (type) {
    case "excel":
      return ExcelIcon(color, size);
    case "word":
      return WordIcon(color, size);
    case "pdf":
      return PdfIcon(color, size);
    case "visio":
      return VisioIcon(color, size);
    case "mathtype":
      return MathIcon(color, size);
    case "unknown":
    default:
      return GenericOleIcon(color, size);
  }
}
function renderOleBadge(oleType) {
  const color = pptx.getOleTypeColor(oleType);
  const shortLabel = pptx.getOleBadgeLabel(oleType);
  return /* @__PURE__ */ jsxRuntime.jsxs("svg", { width: "24", height: "24", viewBox: "0 0 24 24", className: "absolute bottom-1 right-1 z-10", children: [
    /* @__PURE__ */ jsxRuntime.jsx("rect", { x: "2", y: "2", width: "20", height: "20", rx: "3", fill: color }),
    /* @__PURE__ */ jsxRuntime.jsx(
      "text",
      {
        x: "12",
        y: "16",
        textAnchor: "middle",
        fill: "white",
        fontSize: shortLabel.length > 4 ? "6" : "10",
        fontWeight: "bold",
        children: shortLabel
      }
    )
  ] });
}
var InlineCollaborationContext = /* @__PURE__ */ React19.createContext(void 0);

// src/viewer/components/elements/useInlineListEditor.tsx
function useInlineListEditor(element, rootRef, onChange, onModelReplacement) {
  const collaboration = React19.useContext(InlineCollaborationContext);
  const initial = React19.useRef(null);
  let activationMismatch = false;
  if (!initial.current?.seed) {
    const liveRoot = initial.current ? rootRef.current : null;
    const modelBody = pptx.inlineListBodyText(
      "textSegments" in element ? element.textSegments : void 0
    );
    const connected = collaboration?.elementIds.has(element.id) && collaboration.patcher.isActive() && collaboration.patcher.beginTextEdit ? collaboration : void 0;
    const candidate = pptx.createInlineListSeed(element, { includePlain: Boolean(connected) });
    activationMismatch = Boolean(candidate && liveRoot && pptx.readEditableText(liveRoot) !== modelBody);
    const seed = activationMismatch ? void 0 : candidate;
    const activationSelection = initial.current && seed && rootRef.current ? pptx.readListActivationSelection(
      rootRef.current,
      pptx.inlineListBodyText("textSegments" in element ? element.textSegments : void 0)
    ) : void 0;
    if (!initial.current || seed) {
      initial.current = {
        element,
        seed,
        collaboration: connected,
        model: pptx.createInlineListModelObserver(element),
        activationSelection,
        children: seed && !connected ? chunkK5KZYY7I_js.renderTextSegments(
          element,
          chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR,
          void 0,
          void 0,
          void 0,
          void 0,
          void 0,
          void 0,
          void 0,
          void 0,
          seed
        ) : void 0
      };
    }
  }
  const session = initial.current;
  const onChangeRef = React19.useRef(onChange);
  onChangeRef.current = onChange;
  const onModelReplacementRef = React19.useRef(onModelReplacement);
  onModelReplacementRef.current = onModelReplacement;
  const controllerRef = React19.useRef(null);
  const retiredRef = React19.useRef(false);
  React19.useLayoutEffect(() => {
    if (!activationMismatch) {
      return;
    }
    retiredRef.current = true;
    onModelReplacementRef.current();
  }, [activationMismatch]);
  React19.useLayoutEffect(() => {
    const root = rootRef.current;
    const seed = session.seed;
    if (!root || !seed) {
      return;
    }
    retiredRef.current = false;
    if (session.collaboration) {
      const context = session.collaboration;
      const controller2 = pptx.attachCollaborationInlineEditor(root, session.element, {
        patcher: context.patcher,
        slideId: context.slideId,
        onSnapshot: (snapshot) => onChangeRef.current(snapshot.text, snapshot),
        onCancel: () => {
          retiredRef.current = true;
          onModelReplacementRef.current();
        }
      });
      if (!controller2) {
        retiredRef.current = true;
        onModelReplacementRef.current();
        return;
      }
      controllerRef.current = controller2;
      const releaseReader = context.registerReader?.(session.element.id, controller2.read);
      return () => {
        retiredRef.current = true;
        const current = context.readReadOnlyElement?.(session.element.id);
        const accepted = current && controller2.checkModel(current) && controller2.readAccepted();
        if (accepted) {
          onChangeRef.current(accepted.text, accepted);
        }
        releaseReader?.();
        controller2.dispose();
        if (controllerRef.current === controller2) {
          controllerRef.current = null;
        }
      };
    }
    for (const paragraph of seed.paragraphs) {
      const block = root.querySelector(`[data-pptx-list-paragraph="${paragraph.token}"]`);
      if (block) {
        pptx.bindInlineListParagraph(seed, block, paragraph.sourceIndex);
      }
      for (const run of paragraph.runs) {
        const node = block?.querySelector(`[data-pptx-list-run="${run.token}"]`);
        if (node) {
          pptx.bindInlineListRun(seed, node, run.segmentIndex);
        }
      }
    }
    let active = true;
    const controller = pptx.attachInlineListController(root, seed, {
      isCurrent: () => active && rootRef.current === root,
      onFormat: (snapshot) => session.model.expect(snapshot),
      onRead: (result) => {
        if (result.kind === "supported") {
          onChangeRef.current(result.snapshot.text, result.snapshot);
        } else {
          onChangeRef.current(result.text);
        }
      }
    });
    controllerRef.current = controller;
    controller.refresh();
    if (session.activationSelection) {
      root.focus();
      pptx.restoreInlineListBodySelection(seed, root, session.activationSelection);
    }
    return () => {
      active = false;
      retiredRef.current = true;
      controller.dispose();
      controllerRef.current = null;
    };
  }, [rootRef, session]);
  React19.useLayoutEffect(() => {
    const controller = controllerRef.current;
    if (!controller) {
      return;
    }
    if (controller.checkModel) {
      const owner = session.collaboration;
      const sameOwner = owner?.patcher === collaboration?.patcher && owner?.slideId === collaboration?.slideId;
      controller.checkModel(sameOwner ? element : void 0);
      return;
    }
    const change = session.model.check(element, controller.read());
    if (change.kind === "current") {
      return;
    }
    if (change.kind === "format" && controller.format(change.snapshot).kind === "supported") {
      return;
    }
    retiredRef.current = true;
    controller.dispose();
    controllerRef.current = null;
    onModelReplacementRef.current();
  }, [element, session, collaboration?.patcher, collaboration?.slideId]);
  return {
    ...session,
    connected: Boolean(session.collaboration),
    mutate: (range, apply) => controllerRef.current?.mutate?.(range, apply) ?? false,
    canCommit: () => !retiredRef.current && (!session.collaboration || controllerRef.current?.read().kind === "supported"),
    retire: () => {
      retiredRef.current = true;
      controllerRef.current?.dispose();
      controllerRef.current = null;
    },
    publish: () => {
      if (retiredRef.current) {
        return true;
      }
      if (!controllerRef.current) {
        return false;
      }
      controllerRef.current.refresh();
      return true;
    }
  };
}
function InlineTextEditor({
  initialText,
  spellCheck,
  rtl,
  textDirection: _textDirection,
  textStyle,
  textStyleRaw,
  layoutStyle,
  element,
  onCommit,
  onCancel,
  onEditChange,
  onFormatText
}) {
  const editorRef = React19.useRef(null);
  const list = useInlineListEditor(element, editorRef, onEditChange, onCancel);
  const seedRef = React19.useRef(null);
  if (seedRef.current === null) {
    seedRef.current = {
      initialText,
      hasRichSegments: Boolean(
        pptx$1.hasTextProperties(element) && element.textSegments && element.textSegments.length > 0
      )
    };
  }
  const seed = seedRef.current;
  const plainRef = React19.useRef(null);
  if (!list.seed && plainRef.current === null) {
    plainRef.current = {
      children: seed.hasRichSegments ? chunkK5KZYY7I_js.renderTextSegments(
        element,
        chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR,
        void 0,
        void 0,
        void 0,
        void 0,
        void 0,
        void 0,
        void 0,
        void 0,
        void 0,
        true
      ) : seed.initialText
    };
  }
  const extractText = React19.useCallback(() => {
    const el = editorRef.current;
    if (!el) {
      return seed.initialText;
    }
    return pptx.readEditableText(el);
  }, [seed]);
  const handleInput = React19.useCallback(() => {
    if (!list.publish()) {
      onEditChange(extractText());
    }
  }, [extractText, list, onEditChange]);
  const trimTrailingSpaceBeforeCaret = React19.useCallback(() => {
    const trimRange = pptx.spaceBeforeCaretRange(document);
    if (!trimRange) {
      return;
    }
    if (list.connected) {
      list.mutate(trimRange, () => trimRange.deleteContents());
    } else {
      trimRange.deleteContents();
    }
  }, [list]);
  React19.useEffect(() => {
    const el = editorRef.current;
    if (!el) {
      return;
    }
    el.focus();
    pptx.placeCaretAt(el, pptx.takePendingCaretPoint());
  }, []);
  const isList = Boolean(list.seed);
  const trackedRef = React19.useRef(false);
  React19.useLayoutEffect(() => {
    const el = editorRef.current;
    if (!el || isList) {
      return;
    }
    if (trackedRef.current) {
      pptx.syncLiveText(el, element);
    } else {
      trackedRef.current = true;
      pptx.trackLiveText(el, element);
    }
  }, [element, isList]);
  const mountedRef = React19.useRef(false);
  React19.useLayoutEffect(() => {
    if (!mountedRef.current) {
      mountedRef.current = true;
      return;
    }
    const pending = pptx.getPendingSelectionRestore();
    if (!pending || !editorRef.current || list.seed) {
      return;
    }
    pptx.restoreSegmentSelection(
      editorRef.current,
      pending.startSegIdx,
      pending.startOffset,
      pending.endSegIdx,
      pending.endOffset
    );
  });
  const warpStyle = chunkK5KZYY7I_js.getTextWarpStyle(textStyleRaw);
  const compensationTransform = chunkK5KZYY7I_js.getTextCompensationTransform(element);
  const warpTransform = warpStyle?.transform;
  const mergedTransform = [compensationTransform, warpTransform].filter(Boolean).join(" ") || void 0;
  const wrapperStyle = {
    ...layoutStyle,
    ...textStyle,
    ...warpStyle,
    transform: mergedTransform,
    transformOrigin: warpStyle?.transformOrigin || (compensationTransform ? chunkK5KZYY7I_js.getTextCompensationOrigin(element) : "center")
  };
  const nextInlineStyleValue = (property) => {
    if (!pptx$1.hasTextProperties(element)) {
      return true;
    }
    const result = pptx.getInlineEditorSelectionResult(element.textSegments);
    if (result.kind === "unsupported" || result.snapshot && result.snapshot.elementId !== element.id) {
      return;
    }
    if (!result.snapshot) {
      const live = pptx.elementAtLiveSelection(element);
      const run = pptx$1.hasTextProperties(live) ? live.textSegments?.[0]?.style : void 0;
      return !(run?.[property] ?? element.textStyle?.[property]);
    }
    const selection = result.selection;
    const segments = result.snapshot.textSegments ?? element.textSegments;
    const segment = selection ? segments?.[selection.startSegIdx] : list.seed ? segments?.find(
      (run) => !pptx.isBulletMarkerSegment(run) && !run.isParagraphBreak && run.text !== "\n"
    ) : segments?.[0];
    return !(segment?.style?.[property] ?? element.textStyle?.[property]);
  };
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      ref: editorRef,
      contentEditable: true,
      suppressContentEditableWarning: true,
      "data-inline-editor": true,
      spellCheck,
      dir: rtl ? "rtl" : "ltr",
      className: "relative z-10 w-full h-full whitespace-pre-wrap break-words leading-[1.3] outline-none",
      style: {
        ...wrapperStyle,
        ...list.seed ? { textDecoration: "none", textDecorationLine: "none" } : {},
        cursor: "text",
        minHeight: "1em"
      },
      onPointerDown: (e) => e.stopPropagation(),
      onMouseDown: (e) => e.stopPropagation(),
      onClick: (e) => e.stopPropagation(),
      onInput: list.seed ? void 0 : handleInput,
      onBlur: () => {
        if (pptx.isChoosingInlineSymbol(editorRef.current) || !list.canCommit()) {
          return;
        }
        handleInput();
        onCommit();
      },
      onKeyDown: (e) => {
        if (e.nativeEvent.isComposing) {
          return;
        }
        const property = onFormatText ? pptx.mapInlineTextFormatKey(e) : null;
        if (property) {
          e.preventDefault();
          e.stopPropagation();
          const value = nextInlineStyleValue(property);
          if (value !== void 0) {
            onFormatText?.({ [property]: value });
          }
          return;
        }
        const chord = pptx.mapInlineEditorChord(e.nativeEvent);
        if (chord) {
          e.preventDefault();
          e.stopPropagation();
          if (chord === "tab" || chord === "shift-tab") {
            pptx.handleInlineEditorTab(e.currentTarget, chord === "shift-tab");
            return;
          }
          if (chord === "suppress" || !list.canCommit()) {
            return;
          }
          if (!pptx.restoreEditorKeyboardFocus(e.currentTarget)) {
            handleInput();
            onCommit();
          }
          return;
        }
        if (e.key === "Enter") {
          trimTrailingSpaceBeforeCaret();
        }
      },
      onPaste: (e) => {
        if (e.nativeEvent.defaultPrevented) {
          return;
        }
        e.preventDefault();
        const text = e.clipboardData.getData("text/plain");
        document.execCommand("insertText", false, text);
      },
      children: list.seed ? list.children : plainRef.current?.children
    },
    list.seed?.paragraphs[0].token ?? "plain"
  );
}
var LazyModel3DScene = /* @__PURE__ */ React19__default.default.lazy(() => import('./Model3DScene-CCIG67DJ.js'));
function dataUrlToBlobUrl(dataUrl, mimeType) {
  return pptx.modelDataToBlobUrl(dataUrl, mimeType);
}
function PosterFallback({
  element,
  width,
  height
}) {
  const src = pptx.model3dPosterSrc(element);
  if (src) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "img",
      {
        src,
        alt: "3D Model",
        className: "pointer-events-none select-none",
        style: {
          width,
          height,
          objectFit: "contain"
        },
        draggable: false
      }
    );
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: "w-full h-full flex flex-col items-center justify-center text-[11px] text-gray-400 bg-gray-50 border border-dashed border-gray-200 rounded",
      style: { width, height },
      children: [
        /* @__PURE__ */ jsxRuntime.jsxs(
          "svg",
          {
            xmlns: "http://www.w3.org/2000/svg",
            width: "24",
            height: "24",
            viewBox: "0 0 24 24",
            fill: "none",
            stroke: "currentColor",
            strokeWidth: "1.5",
            strokeLinecap: "round",
            strokeLinejoin: "round",
            className: "mb-1 text-gray-300",
            children: [
              /* @__PURE__ */ jsxRuntime.jsx("path", { d: "M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z" }),
              /* @__PURE__ */ jsxRuntime.jsx("polyline", { points: "3.27 6.96 12 12.01 20.73 6.96" }),
              /* @__PURE__ */ jsxRuntime.jsx("line", { x1: "12", y1: "22.08", x2: "12", y2: "12" })
            ]
          }
        ),
        /* @__PURE__ */ jsxRuntime.jsx("span", { children: "3D Model" })
      ]
    }
  );
}
function Model3DRenderer({ element, width, height, interactive }) {
  const [threeAvailable, setThreeAvailable] = React19.useState(null);
  React19.useEffect(() => {
    let cancelled = false;
    import('./three.module-JBKIR2OB.js').then(() => {
      if (!cancelled) {
        setThreeAvailable(true);
      }
      return void 0;
    }).catch(() => {
      if (!cancelled) {
        setThreeAvailable(false);
      }
    });
    return () => {
      cancelled = true;
    };
  }, []);
  const blobUrl = React19.useMemo(
    () => dataUrlToBlobUrl(element.modelData, element.modelMimeType),
    [element.modelData, element.modelMimeType]
  );
  React19.useEffect(() => {
    return () => {
      if (blobUrl) {
        URL.revokeObjectURL(blobUrl);
      }
    };
  }, [blobUrl]);
  const posterFallback = /* @__PURE__ */ jsxRuntime.jsx(PosterFallback, { element, width, height });
  if (threeAvailable === null) {
    return posterFallback;
  }
  if (!threeAvailable || !blobUrl) {
    return posterFallback;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(React19.Suspense, { fallback: posterFallback, children: /* @__PURE__ */ jsxRuntime.jsx(
    LazyModel3DScene,
    {
      modelUrl: blobUrl,
      interactive,
      width,
      height,
      scene: element.scene
    }
  ) });
}
function buildEmbedInfo(el) {
  return {
    fileName: el.oleEmbeddedFileName ?? el.fileName,
    displayName: pptx.getOleDisplayName(el),
    readableSize: pptx.formatBytes(el.oleEmbeddedByteSize),
    progId: el.oleProgId,
    typeLabel: pptx.getOleTypeLabel(pptx.resolveOleType(el)),
    attachmentUrl: pptx.embeddedOleDataUrl(el.oleEmbeddedData)
  };
}
function buildTooltip(info) {
  const parts = [info.displayName, info.typeLabel];
  if (info.readableSize) {
    parts.push(info.readableSize);
  }
  if (info.progId) {
    parts.push(info.progId);
  }
  return Array.from(new Set(parts)).join(" \xB7 ");
}
function stopPointer(e) {
  e.stopPropagation();
}
function OleActionFooter({
  info,
  showActions
}) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const data = info.attachmentUrl;
  if (!showActions || data === void 0) {
    return null;
  }
  const downloadName = info.fileName ?? "embedded-object";
  const sizeSuffix = info.readableSize ? ` (${info.readableSize})` : "";
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: "absolute inset-x-0 bottom-0 z-20 flex items-center justify-between gap-2 px-2 py-1 bg-black/70 text-white text-[10px] opacity-0 transition-opacity group-hover:opacity-100 focus-within:opacity-100 pointer-coarse:opacity-100",
      onPointerDown: stopPointer,
      onMouseDown: stopPointer,
      onClick: stopPointer,
      children: [
        /* @__PURE__ */ jsxRuntime.jsxs("span", { className: "min-w-0 truncate", title: downloadName, children: [
          downloadName,
          sizeSuffix
        ] }),
        /* @__PURE__ */ jsxRuntime.jsxs("span", { className: "flex shrink-0 items-center gap-1", children: [
          /* @__PURE__ */ jsxRuntime.jsx(
            "a",
            {
              href: data,
              download: downloadName,
              className: "rounded px-1.5 py-0.5 bg-white/15 hover:bg-white/25 focus-visible:outline focus-visible:outline-1 focus-visible:outline-white",
              title: `Download ${downloadName}`,
              children: t("pptx.ole.download")
            }
          ),
          pptx.isBrowserOpenableDataUrl(data) && /* @__PURE__ */ jsxRuntime.jsx(
            "button",
            {
              type: "button",
              onClick: () => pptx.openUrlInNewTab(data),
              className: "rounded px-1.5 py-0.5 bg-white/15 hover:bg-white/25 focus-visible:outline focus-visible:outline-1 focus-visible:outline-white",
              title: `Open ${downloadName} in a new tab`,
              children: t("pptx.ole.open")
            }
          )
        ] })
      ]
    }
  );
}
function OleRenderer({
  element: el,
  showActions = true
}) {
  const oleType = pptx.resolveOleType(el);
  const ariaLabel = pptx.getOleAriaLabel(el);
  const info = buildEmbedInfo(el);
  const tooltip = buildTooltip(info);
  const previewSrc = el.previewImageData;
  if (pptx.isSafeImageSrc(previewSrc)) {
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "div",
      {
        className: "group relative w-full h-full",
        role: "img",
        "aria-label": ariaLabel,
        title: tooltip,
        children: [
          /* @__PURE__ */ jsxRuntime.jsx(
            "img",
            {
              src: previewSrc,
              alt: ariaLabel,
              className: "pointer-events-none select-none w-full h-full object-contain",
              draggable: false
            }
          ),
          renderOleBadge(oleType),
          /* @__PURE__ */ jsxRuntime.jsx(OleActionFooter, { info, showActions })
        ]
      }
    );
  }
  const color = pptx.getOleTypeColor(oleType);
  const label = pptx.getOleTypeLabel(oleType);
  const displayName = info.displayName;
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: "group relative w-full h-full flex flex-col items-center justify-center",
      role: "img",
      "aria-label": ariaLabel,
      title: tooltip,
      style: {
        border: `2px solid ${color}33`,
        borderRadius: 6,
        backgroundColor: `${color}0D`
      },
      children: [
        getOleIcon(oleType, color, 36),
        /* @__PURE__ */ jsxRuntime.jsx("span", { className: "mt-2 text-[12px] font-medium max-w-[90%] truncate", style: { color }, children: displayName }),
        /* @__PURE__ */ jsxRuntime.jsx("span", { className: "mt-0.5 text-[10px] text-white/50 max-w-[90%] truncate", children: info.readableSize ? `${label} \xB7 ${info.readableSize}` : label }),
        /* @__PURE__ */ jsxRuntime.jsx(OleActionFooter, { info, showActions })
      ]
    }
  );
}
var LINE_HEIGHT_RATIO = 1.2;
var DEFAULT_FONT_SIZE = 12;
function SmartArtInlineNodeEditor({
  initialText,
  rect,
  fontSize = DEFAULT_FONT_SIZE,
  onCommit,
  onCancel
}) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const ref = React19__default.default.useRef(null);
  const [value, setValue] = React19__default.default.useState(initialText);
  const settled = React19__default.default.useRef(false);
  React19__default.default.useEffect(() => {
    const el = ref.current;
    if (el) {
      el.focus();
      el.select();
    }
  }, []);
  const commit = () => {
    if (settled.current) {
      return;
    }
    settled.current = true;
    onCommit(value);
  };
  const cancel = () => {
    if (settled.current) {
      return;
    }
    settled.current = true;
    onCancel();
  };
  return /* @__PURE__ */ jsxRuntime.jsx(
    "textarea",
    {
      ref,
      value,
      "aria-label": t("pptx.smartArt.editNodeText"),
      spellCheck: false,
      className: "absolute z-20 resize-none rounded-sm border border-primary bg-white/95 text-center text-black shadow outline-none",
      style: {
        left: rect.left,
        top: rect.top,
        width: rect.width,
        height: rect.height,
        fontSize,
        lineHeight: `${fontSize * LINE_HEIGHT_RATIO}px`
      },
      onChange: (e) => setValue(e.target.value),
      onMouseDown: (e) => e.stopPropagation(),
      onClick: (e) => e.stopPropagation(),
      onDoubleClick: (e) => e.stopPropagation(),
      onBlur: commit,
      onKeyDown: (e) => {
        if (e.key === "Enter" && !e.shiftKey) {
          e.preventDefault();
          commit();
        } else if (e.key === "Escape") {
          e.preventDefault();
          cancel();
        }
        e.stopPropagation();
      }
    }
  );
}
function SmartArtNodeStyleBar({
  palette,
  onPickFill
}) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      className: "flex gap-1.5 px-2 py-1.5 bg-white/90 shadow-sm rounded-full border border-border",
      onMouseDown: (e) => e.stopPropagation(),
      onClick: (e) => e.stopPropagation(),
      children: pptx.smartArtNodeSwatches(palette).map((color) => /* @__PURE__ */ jsxRuntime.jsx(
        "button",
        {
          type: "button",
          "aria-label": `Set fill to ${color}`,
          "data-pptx-compact": true,
          className: "w-5 h-5 rounded-full border border-black/10 hover:scale-125 transition-transform",
          style: { background: color },
          onClick: () => onPickFill(color)
        },
        color
      ))
    }
  );
}
var NODE_ID_ATTR = "data-smartart-node-id";
var measureScreenNodeRect = (node, container) => pptx.computeInlineEditorRect(node.getBoundingClientRect(), container.getBoundingClientRect());
function findNodeIdFromEvent(target) {
  let el = target instanceof Element ? target : null;
  while (el) {
    if (el.hasAttribute(NODE_ID_ATTR)) {
      return el;
    }
    el = el.parentElement;
  }
  return null;
}
function findNodeFromMouseEvent(e, host) {
  return (host ? pptx.smartArtNodeAtPoint(host, e.clientX, e.clientY) : null) ?? findNodeIdFromEvent(e.target);
}
function useSmartArtHoverState(containerRef, measureNodeRect = measureScreenNodeRect) {
  const [hoveredNodeId, setHoveredNodeId] = React19__default.default.useState(null);
  const [hoveredNodeRect, setHoveredNodeRect] = React19__default.default.useState(null);
  const hideTimeoutRef = React19__default.default.useRef(null);
  const cancelPendingHide = React19__default.default.useCallback(() => {
    if (hideTimeoutRef.current !== null) {
      window.clearTimeout(hideTimeoutRef.current);
      hideTimeoutRef.current = null;
    }
  }, []);
  const handleMouseMove = React19__default.default.useCallback(
    (e, ignoreRef) => {
      const nodeEl = findNodeFromMouseEvent(e, containerRef.current);
      const container = containerRef.current;
      if (nodeEl && container) {
        cancelPendingHide();
        setHoveredNodeId(nodeEl.getAttribute(NODE_ID_ATTR));
        setHoveredNodeRect(measureNodeRect(nodeEl, container));
        return;
      }
      if (ignoreRef?.current && e.target instanceof Node && ignoreRef.current.contains(e.target)) {
        cancelPendingHide();
        return;
      }
      cancelPendingHide();
      hideTimeoutRef.current = window.setTimeout(() => {
        setHoveredNodeId(null);
        setHoveredNodeRect(null);
        hideTimeoutRef.current = null;
      }, 150);
    },
    [containerRef, cancelPendingHide, measureNodeRect]
  );
  const clearHover = React19__default.default.useCallback(() => {
    cancelPendingHide();
    setHoveredNodeId(null);
    setHoveredNodeRect(null);
  }, [cancelPendingHide]);
  React19__default.default.useEffect(() => cancelPendingHide, [cancelPendingHide]);
  return { hoveredNodeId, hoveredNodeRect, handleMouseMove, clearHover };
}
var EDITOR_PADDING = 4;
var LINE_HEIGHT_RATIO2 = 1.2;
var STYLE_BAR_WIDTH = 168;
var STYLE_BAR_HEIGHT = 40;
function SmartArtEditableLayer({
  smartArtData,
  canEdit,
  onCommitNodeText,
  palette,
  onChangeNodeStyle,
  measureNodeRect = measureScreenNodeRect,
  children
}) {
  const containerRef = React19__default.default.useRef(null);
  const styleBarRef = React19__default.default.useRef(null);
  const [edit, setEdit] = React19__default.default.useState(null);
  const { hoveredNodeId, hoveredNodeRect, handleMouseMove, clearHover } = useSmartArtHoverState(
    containerRef,
    measureNodeRect
  );
  const openEditor = React19__default.default.useCallback(
    (nodeEl) => {
      const container = containerRef.current;
      if (!nodeEl || !container) {
        return;
      }
      const nodeId = nodeEl.getAttribute(NODE_ID_ATTR);
      if (!nodeId) {
        return;
      }
      const textEl = nodeEl.querySelector("text");
      const textRect = textEl ? measureNodeRect(textEl, container) : null;
      const hasTextRect = textRect !== null && textRect.width > 0 && textRect.height > 0;
      const rect = hasTextRect ? textRect : measureNodeRect(nodeEl, container);
      if (!rect) {
        return;
      }
      const paddedRect = {
        left: rect.left - EDITOR_PADDING,
        top: rect.top - EDITOR_PADDING,
        width: rect.width + EDITOR_PADDING * 2,
        height: rect.height + EDITOR_PADDING * 2
      };
      const lineCount = Math.max(1, textEl?.querySelectorAll("tspan").length ?? 1);
      const fontSize = hasTextRect ? Math.max(8, textRect.height / (lineCount * LINE_HEIGHT_RATIO2)) : void 0;
      clearHover();
      setEdit({ nodeId, rect: paddedRect, fontSize });
    },
    [clearHover, measureNodeRect]
  );
  if (!canEdit) {
    return children;
  }
  const initialText = edit ? pptx.findSmartArtNodeText(smartArtData, edit.nodeId) ?? "" : "";
  const showStyleBar = !edit && hoveredNodeId !== null && hoveredNodeRect !== null && palette !== void 0 && onChangeNodeStyle !== void 0;
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      ref: containerRef,
      className: "relative h-full w-full",
      style: { cursor: hoveredNodeId ? "text" : void 0 },
      onMouseMove: (e) => handleMouseMove(e, styleBarRef),
      onMouseLeave: clearHover,
      onDoubleClick: (e) => {
        const nodeEl = findNodeFromMouseEvent(e, containerRef.current);
        if (nodeEl) {
          e.stopPropagation();
          openEditor(nodeEl);
        }
      },
      children: [
        !edit && /* @__PURE__ */ jsxRuntime.jsx("style", { children: `[data-smartart-node-id]:hover { outline: 2px solid rgba(96,165,250,0.6); outline-offset: 1px; }` }),
        children,
        showStyleBar && (() => {
          const container = containerRef.current;
          const maxLeft = Math.max(
            0,
            (container?.clientWidth ?? STYLE_BAR_WIDTH) - STYLE_BAR_WIDTH
          );
          const maxTop = Math.max(
            0,
            (container?.clientHeight ?? STYLE_BAR_HEIGHT) - STYLE_BAR_HEIGHT
          );
          return /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              ref: styleBarRef,
              style: {
                position: "absolute",
                left: Math.min(
                  maxLeft,
                  Math.max(0, hoveredNodeRect.left + hoveredNodeRect.width - STYLE_BAR_WIDTH)
                ),
                top: Math.min(maxTop, Math.max(0, hoveredNodeRect.top - 22)),
                zIndex: 10
              },
              children: /* @__PURE__ */ jsxRuntime.jsx(
                SmartArtNodeStyleBar,
                {
                  palette,
                  onPickFill: (color) => onChangeNodeStyle(hoveredNodeId, color)
                }
              )
            }
          );
        })(),
        edit && /* @__PURE__ */ jsxRuntime.jsx(
          SmartArtInlineNodeEditor,
          {
            initialText,
            rect: edit.rect,
            fontSize: edit.fontSize,
            onCommit: (text) => {
              onCommitNodeText(edit.nodeId, text);
              setEdit(null);
            },
            onCancel: () => setEdit(null)
          },
          edit.nodeId
        )
      ]
    }
  );
}
function resolvePalette(el) {
  return el.type === "smartArt" ? pptx.resolvePalette(el.smartArtData) : pptx.SMARTART_DEFAULT_PALETTE;
}
function resolveStyle(el) {
  if (el.type !== "smartArt" || !el.smartArtData) {
    return "flat";
  }
  return el.smartArtData.style ?? "flat";
}
function resolveSmartArtDataPalette(data) {
  return pptx.resolvePalette(data);
}
var LABEL_WIDTH_FRACTION = 0.82;
function smartArtNodeGroupProps(nodeId, shadow, label) {
  const props = {
    "data-smartart-node-id": nodeId,
    style: { filter: shadow, pointerEvents: "auto" }
  };
  if (label) {
    props.role = "img";
    props["aria-label"] = label;
  }
  return props;
}
function SmartArtGradient({ gradient }) {
  const stops = gradient.stops.map((stop, i) => /* @__PURE__ */ jsxRuntime.jsx(
    "stop",
    {
      offset: stop.offset,
      stopColor: stop.color,
      ...stop.opacity !== void 0 ? { stopOpacity: stop.opacity } : {}
    },
    `${gradient.id}-s${i}`
  ));
  return gradient.kind === "radial" ? /* @__PURE__ */ jsxRuntime.jsx("radialGradient", { id: gradient.id, cx: gradient.cx, cy: gradient.cy, r: gradient.r, children: stops }) : /* @__PURE__ */ jsxRuntime.jsx(
    "linearGradient",
    {
      id: gradient.id,
      x1: gradient.x1,
      y1: gradient.y1,
      x2: gradient.x2,
      y2: gradient.y2,
      children: stops
    }
  );
}
function SmartArtNodeText({
  text,
  lines: positionedLines,
  x,
  y,
  fill,
  fontSize,
  fontWeight,
  fontStyle,
  fontFamily,
  className,
  textAnchor = "middle",
  anchor = "middle",
  maxWidth
}) {
  if (positionedLines) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "text",
      {
        x,
        textAnchor,
        dominantBaseline: "central",
        fill,
        fontSize,
        fontWeight,
        fontStyle,
        fontFamily,
        className,
        children: positionedLines.map((line, i) => /* @__PURE__ */ jsxRuntime.jsx("tspan", { x, y: line.y, children: line.text }, i))
      }
    );
  }
  const source = text ?? "", lines = maxWidth !== void 0 ? pptx.centeredSvgTextLines(source, fontSize, { maxWidth: maxWidth * LABEL_WIDTH_FRACTION }).map(
    (line) => line.text
  ) : source.split("\n").filter((l) => l.length > 0), lineHeight = fontSize * 1.2;
  let startY, dominantBaseline;
  if (anchor === "bottom") {
    startY = lines.length > 0 ? y - (lines.length - 1) * lineHeight : y;
    dominantBaseline = "auto";
  } else if (anchor === "top") {
    startY = y;
    dominantBaseline = "hanging";
  } else {
    const totalHeight = lines.length * lineHeight;
    startY = lines.length > 0 ? y - totalHeight / 2 + lineHeight / 2 : y;
    dominantBaseline = "central";
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "text",
    {
      x,
      textAnchor,
      dominantBaseline,
      fill,
      fontSize,
      fontWeight,
      fontStyle,
      fontFamily,
      className,
      children: lines.map((line, i) => /* @__PURE__ */ jsxRuntime.jsx("tspan", { x, y: startY + i * lineHeight, children: line }, i))
    }
  );
}
function chromeStyleToReactCss(style) {
  const react = {};
  for (const [key, value] of Object.entries(style)) {
    react[key.replace(/-([a-z])/gu, (_match, letter) => letter.toUpperCase())] = value;
  }
  return react;
}
function wrapChrome(chrome, content, className, a11y) {
  const wrapperStyle = chromeStyleToReactCss(pptx.buildChromeStyle(chrome));
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      className: `w-full h-full ${className}`,
      style: wrapperStyle,
      role: a11y?.role,
      "aria-label": a11y?.label,
      children: content
    }
  );
}
function shapeBody(shape) {
  switch (shape.kind) {
    case "image":
      return /* @__PURE__ */ jsxRuntime.jsx(
        "image",
        {
          x: shape.x,
          y: shape.y,
          width: shape.width,
          height: shape.height,
          href: shape.imageUrl,
          onLoad: (event) => pptx.refreshSmartArtPictureImage(event, shape.pictureSource),
          preserveAspectRatio: "xMidYMid meet",
          transform: shape.transform
        }
      );
    case "ellipse":
      return /* @__PURE__ */ jsxRuntime.jsx(
        "ellipse",
        {
          cx: shape.cx,
          cy: shape.cy,
          rx: shape.width / 2,
          ry: shape.height / 2,
          fill: shape.fill,
          fillOpacity: shape.fillOpacity,
          stroke: shape.stroke,
          strokeWidth: shape.strokeWidth,
          transform: shape.transform
        }
      );
    case "path":
      return /* @__PURE__ */ jsxRuntime.jsx(
        "path",
        {
          d: shape.pathData,
          fill: shape.fill,
          fillOpacity: shape.fillOpacity,
          stroke: shape.stroke,
          strokeWidth: shape.strokeWidth,
          transform: shape.pathTransform
        }
      );
    default:
      return /* @__PURE__ */ jsxRuntime.jsx(
        "rect",
        {
          x: shape.x,
          y: shape.y,
          width: shape.width,
          height: shape.height,
          rx: shape.rx,
          fill: shape.fill,
          fillOpacity: shape.fillOpacity,
          stroke: shape.stroke,
          strokeWidth: shape.strokeWidth,
          transform: shape.transform
        }
      );
  }
}
function DrawingShapeRenderer({
  elementId,
  shapes,
  allShapes = shapes,
  style,
  palette,
  nodes,
  nodeLabels
}) {
  const viewBox = pptx.computeDrawingViewBox(allShapes);
  const rendered = pptx.projectDrawingShapes(elementId, shapes, viewBox, palette, style);
  const nodeIds = nodes ? pptx.resolveRevealedDrawingShapeNodeIds(allShapes, shapes, nodes) : void 0;
  const shadow = pptx.styleShadowFilter(style);
  return /* @__PURE__ */ jsxRuntime.jsx(
    "svg",
    {
      viewBox: `0 0 ${viewBox.width} ${viewBox.height}`,
      className: "w-full h-full pointer-events-none",
      preserveAspectRatio: "xMidYMid meet",
      "data-testid": "smartart-drawing-shapes",
      children: rendered.map((shape, i) => {
        const nodeId = nodeIds?.[i];
        const nodeLabel = nodeId ? nodeLabels?.get(nodeId) : void 0;
        const groupProps = nodeId ? smartArtNodeGroupProps(nodeId, shadow, nodeLabel) : { style: { filter: shadow } };
        return /* @__PURE__ */ jsxRuntime.jsxs("g", { ...groupProps, children: [
          nodeLabel ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: nodeLabel }) : null,
          shape.gradient ? /* @__PURE__ */ jsxRuntime.jsx("defs", { children: /* @__PURE__ */ jsxRuntime.jsx(SmartArtGradient, { gradient: shape.gradient }) }) : null,
          shapeBody(shape),
          shape.textLines.length > 0 ? /* @__PURE__ */ jsxRuntime.jsx(
            SmartArtNodeText,
            {
              x: shape.textX,
              y: shape.textY,
              lines: shape.textLines,
              fill: shape.fontColor,
              fontSize: shape.fontSize,
              fontFamily: shape.fontFamily,
              fontWeight: shape.fontWeight,
              fontStyle: shape.fontStyle,
              className: "pointer-events-none"
            }
          ) : null
        ] }, shape.key);
      })
    }
  );
}
var CONNECTOR_STROKE = "#94a3b8";
var CONNECTOR_WIDTH = 1.5;
var CONNECTOR_OPACITY = 0.5;
var DEFAULT_LABEL_COLOR = "white";
function ConnectorPath({ connector }) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    "path",
    {
      d: connector.d,
      fill: "none",
      stroke: connector.stroke ?? CONNECTOR_STROKE,
      strokeWidth: connector.strokeWidth ?? CONNECTOR_WIDTH,
      opacity: connector.opacity ?? CONNECTOR_OPACITY,
      strokeDasharray: connector.dash
    }
  );
}
function NodeShape({ node }) {
  if (node.kind === "circle") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "circle",
      {
        cx: node.cx,
        cy: node.cy,
        r: node.r,
        fill: node.fill,
        stroke: node.stroke,
        strokeWidth: node.strokeWidth,
        opacity: node.opacity
      }
    );
  }
  if (node.kind === "polygon") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "polygon",
      {
        points: node.points,
        fill: node.fill,
        stroke: node.stroke,
        strokeWidth: node.strokeWidth,
        opacity: node.opacity
      }
    );
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "rect",
    {
      x: node.x,
      y: node.y,
      width: node.width,
      height: node.height,
      rx: node.rx,
      fill: node.fill,
      stroke: node.stroke,
      strokeWidth: node.strokeWidth,
      opacity: node.opacity
    }
  );
}
function labelAnchor(node) {
  if (node.kind === "circle") {
    return {
      x: node.textX ?? node.cx,
      y: node.textY ?? node.cy,
      textAnchor: node.textAnchor ?? "middle",
      baseline: node.textBaseline ?? "middle"
    };
  }
  return { x: node.textX, y: node.textY, textAnchor: "middle", baseline: "middle" };
}
function SmartArtLayoutSvg({
  layout,
  nodeIds,
  nodeLabels
}) {
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "svg",
    {
      className: "w-full h-full pointer-events-none",
      viewBox: layout.viewBox,
      preserveAspectRatio: "xMidYMid meet",
      "data-testid": `smartart-${layout.family}`,
      "data-layout-family": layout.family,
      children: [
        layout.connectors.map((connector) => /* @__PURE__ */ jsxRuntime.jsx(ConnectorPath, { connector }, connector.key)),
        layout.nodes.map((node, i) => {
          const nodeId = nodeIds[i];
          const label = nodeId ? nodeLabels?.get(nodeId) : void 0;
          const anchor = labelAnchor(node);
          return /* @__PURE__ */ jsxRuntime.jsxs(
            "g",
            {
              ...smartArtNodeGroupProps(nodeId ?? node.key, layout.shadowFilter, label),
              children: [
                label ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: label }) : null,
                /* @__PURE__ */ jsxRuntime.jsx(NodeShape, { node }),
                node.text.length > 0 ? /* @__PURE__ */ jsxRuntime.jsx(
                  SmartArtNodeText,
                  {
                    x: anchor.x,
                    y: anchor.y,
                    text: node.text,
                    fill: node.fontColor ?? DEFAULT_LABEL_COLOR,
                    fontSize: node.fontSize,
                    fontWeight: node.fontWeight,
                    fontStyle: node.fontStyle,
                    textAnchor: anchor.textAnchor,
                    anchor: anchor.baseline,
                    className: "pointer-events-none"
                  }
                ) : null
              ]
            },
            node.key
          );
        })
      ]
    }
  );
}
function SmartArtRendererImpl({
  element,
  className = "",
  canEdit = false,
  onUpdateElement,
  animationState
}) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  if (element.type !== "smartArt" || !element.smartArtData) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: `w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none ${className}`,
        children: t("pptx.smartArt.placeholder")
      }
    );
  }
  const smartArtData = element.smartArtData;
  const { nodes, drawingShapes, chrome } = smartArtData;
  const { nodes: revealedNodes } = pptx.resolveRevealedSmartArtNodes(
    nodes,
    animationState,
    smartArtData.presLayoutVars
  );
  const revealedShapes = drawingShapes && drawingShapes.length > 0 ? pptx.resolveRevealedDrawingShapes(drawingShapes, nodes, animationState) : drawingShapes;
  if (nodes.length === 0) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: `w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none ${className}`,
        children: t("pptx.smartArt.placeholder")
      }
    );
  }
  const palette = resolvePalette(element);
  const style = resolveStyle(element);
  const a11y = pptx.buildSmartArtA11y(smartArtData);
  const nodeLabels = new Map(a11y.nodes.map((n) => [n.id, n.label]));
  const editable = canEdit && Boolean(onUpdateElement) && pptx.canDrillDown(element);
  const handleCommitNodeText = (nodeId, text) => {
    if (!onUpdateElement || !pptx.shouldCommitSmartArtNodeText(smartArtData, nodeId, text)) {
      return;
    }
    const updated = pptx$1.updateSmartArtNodeText(smartArtData, nodeId, text);
    const box = { width: element.width, height: element.height };
    const reflowed = pptx.rebuildDrawingShapesIfCleared(
      updated,
      smartArtData.layout,
      resolveSmartArtDataPalette(updated),
      style,
      element.id,
      box
    );
    onUpdateElement({ smartArtData: reflowed });
  };
  const handleChangeNodeStyle = (nodeId, fill) => {
    if (!onUpdateElement) {
      return;
    }
    const next = pptx$1.setSmartArtNodeStyle(smartArtData, nodeId, { fillColor: fill });
    if (next !== smartArtData) {
      const box = { width: element.width, height: element.height };
      const reflowed = pptx.rebuildDrawingShapesIfCleared(
        next,
        smartArtData.layout,
        resolveSmartArtDataPalette(next),
        style,
        element.id,
        box
      );
      onUpdateElement({ smartArtData: reflowed });
    }
  };
  let content;
  if (revealedShapes && revealedShapes.length > 0) {
    content = /* @__PURE__ */ jsxRuntime.jsx(
      DrawingShapeRenderer,
      {
        elementId: element.id,
        shapes: revealedShapes,
        allShapes: drawingShapes,
        style,
        palette,
        nodes,
        nodeLabels
      }
    );
  } else {
    const layout = pptx.computeSmartArtElementLayout(
      smartArtData,
      revealedNodes,
      { width: element.width, height: element.height },
      palette,
      style,
      element.id
    );
    const nodeIds = pptx.flattenNodes(revealedNodes).map((n) => n.id);
    content = /* @__PURE__ */ jsxRuntime.jsx(SmartArtLayoutSvg, { layout, nodeIds, nodeLabels });
  }
  const body = editable ? /* @__PURE__ */ jsxRuntime.jsx(
    SmartArtEditableLayer,
    {
      smartArtData,
      canEdit: editable,
      onCommitNodeText: handleCommitNodeText,
      palette,
      onChangeNodeStyle: handleChangeNodeStyle,
      measureNodeRect: pptx.measureSvgViewportRect,
      children: content
    }
  ) : content;
  return wrapChrome(chrome, body, className, { role: a11y.role, label: a11y.label });
}
function arePropsEqual(prev, next) {
  if (prev.className !== next.className) {
    return false;
  }
  if (prev.canEdit !== next.canEdit) {
    return false;
  }
  if (prev.onUpdateElement !== next.onUpdateElement) {
    return false;
  }
  if (prev.element.id !== next.element.id) {
    return false;
  }
  if (prev.element.type !== next.element.type) {
    return false;
  }
  if (prev.element.width !== next.element.width || prev.element.height !== next.element.height) {
    return false;
  }
  if (prev.element.x !== next.element.x || prev.element.y !== next.element.y) {
    return false;
  }
  const prevData = prev.element.type === "smartArt" ? prev.element.smartArtData : void 0;
  const nextData = next.element.type === "smartArt" ? next.element.smartArtData : void 0;
  if (prevData !== nextData) {
    return false;
  }
  const prevBuild = prev.animationState?.build;
  const nextBuild = next.animationState?.build;
  if (prevBuild?.kind !== nextBuild?.kind || prevBuild?.mode !== nextBuild?.mode || prevBuild?.progress !== nextBuild?.progress) {
    return false;
  }
  return sameDiagramReveal(prev.animationState?.diagramReveal, next.animationState?.diagramReveal);
}
function sameDiagramReveal(prev, next) {
  if (prev === next) {
    return true;
  }
  if (!prev || !next) {
    return false;
  }
  if (prev.mode !== next.mode || prev.descriptor.background !== next.descriptor.background) {
    return false;
  }
  const prevIds = prev.descriptor.nodeIds;
  const nextIds = next.descriptor.nodeIds;
  if (prevIds.size !== nextIds.size) {
    return false;
  }
  for (const id of prevIds) {
    if (!nextIds.has(id)) {
      return false;
    }
  }
  return true;
}
var SmartArtRenderer = /* @__PURE__ */ React19__default.default.memo(SmartArtRendererImpl, arePropsEqual);
function SmartArt3DView({
  element,
  className,
  smartArt3D,
  canEdit,
  onUpdateElement,
  animationState
}) {
  const spec = React19.useMemo(
    () => pptx.resolveSmartArtThreeViewSpec(element, smartArt3D),
    [element, smartArt3D]
  );
  if (!spec) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      SmartArtRenderer,
      {
        element,
        className,
        canEdit,
        onUpdateElement,
        animationState
      }
    );
  }
  const sceneNode = /* @__PURE__ */ jsxRuntime.jsx(ThreeView, { spec, interactive: Boolean(canEdit), textStyle: animationState?.textStyle, children: /* @__PURE__ */ jsxRuntime.jsx(SmartArtRenderer, { element, className }) });
  const editEnabled = canEdit && Boolean(onUpdateElement);
  const smartArtData = element.type === "smartArt" ? element.smartArtData : void 0;
  if (!editEnabled || !smartArtData) {
    return sceneNode;
  }
  const handleCommitNodeText = (nodeId, text) => {
    const next = pptx.commitSmartArtNodeText(element, nodeId, text);
    if (next) {
      onUpdateElement({ smartArtData: next });
    }
  };
  const handleChangeNodeStyle = (nodeId, fill) => {
    const next = pptx.commitSmartArtNodeFill(element, nodeId, fill);
    if (next) {
      onUpdateElement({ smartArtData: next });
    }
  };
  return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "relative", style: { width: element.width, height: element.height }, children: [
    sceneNode,
    /* @__PURE__ */ jsxRuntime.jsx("div", { className: "absolute inset-0", style: { zIndex: 1 }, children: /* @__PURE__ */ jsxRuntime.jsx(
      SmartArtEditableLayer,
      {
        smartArtData,
        canEdit: true,
        onCommitNodeText: handleCommitNodeText,
        palette: pptx.resolvePalette(smartArtData),
        onChangeNodeStyle: handleChangeNodeStyle,
        measureNodeRect: pptx.measureSvgViewportRect,
        children: /* @__PURE__ */ jsxRuntime.jsx("div", { className: "absolute inset-0 opacity-0", children: /* @__PURE__ */ jsxRuntime.jsx(SmartArtRenderer, { element, canEdit: false }) })
      }
    ) })
  ] });
}
function SmartArtElement({
  element,
  className,
  canEdit,
  onUpdateElement,
  animationState
}) {
  const { smartArt3D } = React19.useContext(Rendering3DFlagsContext);
  return /* @__PURE__ */ jsxRuntime.jsx(
    SmartArt3DView,
    {
      element,
      className,
      smartArt3D,
      canEdit,
      onUpdateElement,
      animationState
    }
  );
}
function groupIntoParagraphs(element, fieldContext) {
  return pptx.groupIntoParagraphs(
    element,
    fieldContext ? (seg) => {
      if (seg.fieldType) {
        const substituted = chunkK5KZYY7I_js.substituteFieldText(
          seg.text,
          seg.fieldType,
          fieldContext,
          seg.style?.language
        );
        if (substituted !== seg.text) {
          return { ...seg, text: substituted };
        }
      }
      return seg;
    } : void 0
  );
}
function getAlignmentProps(align) {
  switch (align) {
    case "center":
      return { startOffset: "50%", textAnchor: "middle" };
    case "right":
      return { startOffset: "100%", textAnchor: "end" };
    case "left":
    case "justify":
    default:
      return { startOffset: "0%", textAnchor: "start" };
  }
}
function getSegmentTspanProps(segment, element, fallbackColor, fitScale = 1) {
  const paint = pptx.resolveWarpRunPaint(
    segment,
    element.textStyle,
    fallbackColor,
    chunkK5KZYY7I_js.DEFAULT_TEXT_FONT_SIZE
  );
  return {
    fill: paint.fill,
    fontSize: paint.fontSizePx * fitScale,
    fontWeight: paint.fontWeight ?? "normal",
    fontStyle: paint.fontStyle ?? "normal",
    fontFamily: paint.fontFamily,
    textDecoration: paint.textDecoration
  };
}
function resolveSegmentFont(segment, element) {
  const s = segment.style || {};
  const family = s.fontFamily || element.textStyle?.fontFamily;
  return {
    fontFamily: family ? pptx$1.getSubstituteFontFamily(family) : chunkK5KZYY7I_js.DEFAULT_FONT_FAMILY,
    fontSizePx: s.fontSize ?? element.textStyle?.fontSize ?? chunkK5KZYY7I_js.DEFAULT_TEXT_FONT_SIZE,
    bold: s.bold ?? element.textStyle?.bold,
    italic: s.italic ?? element.textStyle?.italic
  };
}
function EnvelopeGlyph({
  glyphKey,
  glyph,
  tspanProps
}) {
  if (glyph.outlinePath) {
    return /* @__PURE__ */ jsxRuntime.jsx("path", { d: glyph.outlinePath, fill: tspanProps.fill });
  }
  if (!glyph.slices || glyph.slices.length <= 1) {
    return /* @__PURE__ */ jsxRuntime.jsx("text", { x: glyph.x, y: glyph.y, transform: glyph.transform, ...tspanProps, children: glyph.char });
  }
  return /* @__PURE__ */ jsxRuntime.jsx("g", { "data-glyph-slices": glyph.slices.length, children: glyph.slices.map((slice, si) => {
    const clipId = `${glyphKey}-s${si}`;
    return /* @__PURE__ */ jsxRuntime.jsxs(React19__default.default.Fragment, { children: [
      /* @__PURE__ */ jsxRuntime.jsx("clipPath", { id: clipId, clipPathUnits: "userSpaceOnUse", children: /* @__PURE__ */ jsxRuntime.jsx(
        "rect",
        {
          x: slice.clipX0,
          y: -1e5,
          width: Math.max(0, slice.clipX1 - slice.clipX0),
          height: 2e5
        }
      ) }),
      /* @__PURE__ */ jsxRuntime.jsx(
        "text",
        {
          x: glyph.x,
          y: glyph.y,
          transform: slice.transform,
          clipPath: `url(#${clipId})`,
          ...tspanProps,
          children: glyph.char
        }
      )
    ] }, clipId);
  }) });
}
function EnvelopeLine({
  paraSegments,
  glyphs,
  element,
  fallbackColor,
  lineIdPrefix
}) {
  return /* @__PURE__ */ jsxRuntime.jsx(jsxRuntime.Fragment, { children: glyphs.map((g, i) => /* @__PURE__ */ jsxRuntime.jsx(
    EnvelopeGlyph,
    {
      glyphKey: `${lineIdPrefix}-g${i}`,
      glyph: g,
      tspanProps: getSegmentTspanProps(paraSegments[g.segmentIndex], element, fallbackColor)
    },
    i
  )) });
}
function WarpedText({
  element,
  width,
  height,
  fallbackColor,
  fieldContext
}) {
  React19.useSyncExternalStore(
    glyphOutlineFontCache.subscribe,
    glyphOutlineFontCache.getSnapshot,
    glyphOutlineFontCache.getSnapshot
  );
  if (!pptx$1.hasTextProperties(element)) {
    return null;
  }
  const textEl = element;
  const preset = textEl.textStyle?.textWarpPreset;
  if (!preset || !pptx.shouldUseSvgWarp(preset)) {
    return null;
  }
  const paragraphs = groupIntoParagraphs(textEl, fieldContext);
  if (paragraphs.length === 0) {
    return null;
  }
  const pathIdPrefix = `warp-${pptx.svgIdToken(element.id)}`;
  const warpAdj = textEl.textStyle?.textWarpAdj;
  const warpAdj2 = textEl.textStyle?.textWarpAdj2;
  const align = textEl.textStyle?.align ?? "center";
  const { startOffset, textAnchor } = getAlignmentProps(align);
  const baseFontSize = textEl.textStyle?.fontSize ?? chunkK5KZYY7I_js.DEFAULT_TEXT_FONT_SIZE;
  const baseFontFamily = textEl.textStyle?.fontFamily ? pptx$1.getSubstituteFontFamily(textEl.textStyle.fontFamily) : chunkK5KZYY7I_js.DEFAULT_FONT_FAMILY;
  const baseFill = chunkK5KZYY7I_js.normalizeHexColor(textEl.textStyle?.color, fallbackColor);
  if (pptx.hasGlyphEnvelope(preset)) {
    const perLine = pptx.buildGlyphEnvelopeBlock(
      preset,
      paragraphs.map(
        (para) => para.segments.map((seg, i) => ({
          text: seg.text,
          font: resolveSegmentFont(seg, textEl),
          segmentIndex: i
        }))
      ),
      width,
      height,
      align,
      warpAdj,
      warpAdj2,
      getGlyphOutline,
      textEl.textStyle
    );
    return /* @__PURE__ */ jsxRuntime.jsx(
      "svg",
      {
        width,
        height,
        viewBox: `0 0 ${width} ${height}`,
        xmlns: "http://www.w3.org/2000/svg",
        style: { overflow: "visible", position: "absolute", inset: 0, pointerEvents: "none" },
        "aria-hidden": "true",
        children: paragraphs.map((para, paraIdx) => {
          const glyphs = perLine[paraIdx] ?? [];
          return /* @__PURE__ */ jsxRuntime.jsx(
            EnvelopeLine,
            {
              paraSegments: para.segments,
              glyphs,
              element: textEl,
              fallbackColor,
              lineIdPrefix: `${pathIdPrefix}-l${paraIdx}`
            },
            `envelope-line-${paraIdx}`
          );
        })
      }
    );
  }
  const layouts = pptx.warpParagraphLayouts(
    preset,
    width,
    height,
    paragraphs,
    warpAdj,
    warpAdj2,
    textEl.textStyle
  );
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "svg",
    {
      width,
      height,
      viewBox: `0 0 ${width} ${height}`,
      xmlns: "http://www.w3.org/2000/svg",
      style: {
        overflow: "visible",
        position: "absolute",
        inset: 0,
        pointerEvents: "none"
      },
      "aria-hidden": "true",
      children: [
        /* @__PURE__ */ jsxRuntime.jsx("defs", { children: paragraphs.map((_para, i) => /* @__PURE__ */ jsxRuntime.jsx(
          "path",
          {
            id: `${pathIdPrefix}-${i}`,
            d: layouts[i]?.d,
            fill: "none"
          },
          `${pathIdPrefix}-def-${i}`
        )) }),
        paragraphs.map((para, paraIdx) => /* @__PURE__ */ jsxRuntime.jsx(
          "text",
          {
            fontSize: baseFontSize,
            fontFamily: baseFontFamily,
            fill: baseFill,
            fontWeight: pptx.resolveFontWeight(textEl.textStyle?.fontFamily, textEl.textStyle?.bold),
            fontStyle: pptx.resolveFontItalic(textEl.textStyle?.fontFamily, textEl.textStyle?.italic) ? "italic" : "normal",
            children: /* @__PURE__ */ jsxRuntime.jsx(
              "textPath",
              {
                href: `#${pathIdPrefix}-${paraIdx}`,
                startOffset,
                textAnchor,
                children: para.segments.map((seg, segIdx) => /* @__PURE__ */ jsxRuntime.jsx(
                  "tspan",
                  {
                    ...getSegmentTspanProps(
                      seg,
                      textEl,
                      fallbackColor,
                      layouts[paraIdx]?.fitScale ?? 1
                    ),
                    children: seg.text
                  },
                  `${pathIdPrefix}-ts-${paraIdx}-${segIdx}`
                ))
              }
            )
          },
          `${pathIdPrefix}-txt-${paraIdx}`
        ))
      ]
    }
  );
}
function renderEquationBox(el, interactive) {
  if (!pptx$1.hasTextProperties(el) || !pptx.isEquationOnlyText(el.textSegments)) {
    return null;
  }
  const equations = (el.textSegments ?? []).flatMap((segment, index) => {
    const mathml = segment.equationXml ? pptx.convertOmmlToMathMl(segment.equationXml) : "";
    if (!mathml) {
      return [];
    }
    const math = /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        style: {
          display: "inline-block",
          verticalAlign: "middle",
          fontFamily: pptx.EQUATION_FONT_FAMILY
        },
        dangerouslySetInnerHTML: { __html: pptx.sanitizeMathMl(mathml) }
      }
    );
    if (!segment.equationNumber) {
      return [/* @__PURE__ */ jsxRuntime.jsx(React19__default.default.Fragment, { children: math }, `${el.id}-eq-${index}`)];
    }
    const label = `(${segment.equationNumber})`;
    return [
      /* @__PURE__ */ jsxRuntime.jsxs(
        "span",
        {
          style: {
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            width: "100%"
          },
          children: [
            /* @__PURE__ */ jsxRuntime.jsx("span", { style: { visibility: "hidden", whiteSpace: "nowrap" }, children: label }),
            /* @__PURE__ */ jsxRuntime.jsx("span", { style: { flex: 1, textAlign: "center" }, children: math }),
            /* @__PURE__ */ jsxRuntime.jsx("span", { style: { whiteSpace: "nowrap", fontFamily: pptx.EQUATION_FONT_FAMILY }, children: label })
          ]
        },
        `${el.id}-eq-${index}`
      )
    ];
  });
  if (equations.length === 0) {
    return null;
  }
  const style = pptx.buildEquationBlockStyle(
    pptx.buildTextBlockStyle(el, {
      fallbackColor: chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR,
      bodyLayout: true,
      pxLengths: true
    })
  );
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      className: chunkK5KZYY7I_js.cn("relative z-10 w-full h-full", interactive ? "" : "pointer-events-none"),
      style,
      children: equations
    }
  );
}
function renderTextElementBody(options) {
  const {
    el,
    vecShape,
    isTxtEl,
    txtS,
    txtSE,
    findHl,
    onHyperlinkClick,
    fieldContext,
    presentationElementStates,
    isPresentationPassive,
    placeholderPromptMode = "present",
    slideElements
  } = options;
  const isLinkedTextBox = pptx.isLinkedTextBox(el);
  const linkedSegments = pptx.getOverflowSegments(el, slideElements);
  const useSvgWarp = pptx.shouldUseSvgWarp(
    pptx$1.hasTextProperties(el) ? el.textStyle?.textWarpPreset : void 0
  );
  const scene3dStyle = pptx$1.hasTextProperties(el) ? chunkK5KZYY7I_js.buildTextBody3DSceneStyle(el.textStyle, { width: el.width, height: el.height }) : void 0;
  const rotationTransform = pptx.getTextBodyRotationTransform(el);
  const compensation = pptx.getTextCompensationStyle(el);
  const composedTransform = [rotationTransform, compensation?.transform, scene3dStyle?.transform].filter(Boolean).join(" ") || void 0;
  const transformStyle = {
    transform: composedTransform,
    // A COM-measured homography (`scene3dStyle.transformOrigin === '0 0'`)
    // MUST win over the default centred origin, or the matrix3d's baked-in
    // translation (relative to the element's own top-left) is applied from
    // the wrong pivot and the projection is wrong (see
    // `visual-3d-camera-homography`'s module doc comment). This used to be
    // hardcoded to `'center'` unconditionally, silently clobbering
    // `scene3dStyle.transformOrigin` the same way Svelte's `ElementRenderer`
    // once re-clobbered `pointerEvents` from its own interactive flag.
    transformOrigin: scene3dStyle?.transformOrigin ?? compensation?.transformOrigin ?? "center",
    ...scene3dStyle?.perspective ? { perspective: scene3dStyle.perspective } : {},
    // COM-calibrated off-axis correction for a handful of camera presets
    // (see `visual-3d-camera`'s module doc comment); only reachable when an
    // explicit `a:camera/a:rot`/`@fov`/`@zoom` override sits alongside one of
    // those presets, since the homography path above never sets it.
    ...scene3dStyle?.perspectiveOrigin ? { perspectiveOrigin: scene3dStyle.perspectiveOrigin } : {},
    ...scene3dStyle?.transformStyle ? { transformStyle: scene3dStyle.transformStyle } : {},
    ...isLinkedTextBox ? { overflow: "hidden" } : {}
  };
  const placeholderPrompt = pptx.placeholderPromptDescriptor(el, placeholderPromptMode);
  const shouldRenderText = isTxtEl || placeholderPrompt !== null;
  const equationBox = shouldRenderText ? renderEquationBox(el, Boolean(onHyperlinkClick)) : null;
  return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
    vecShape,
    equationBox,
    shouldRenderText && !equationBox && (useSvgWarp ? /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: chunkK5KZYY7I_js.cn(
          "relative z-10 w-full h-full",
          onHyperlinkClick ? "" : "pointer-events-none"
        ),
        style: { ...chunkK5KZYY7I_js.getTextLayoutStyle(el), ...transformStyle },
        children: /* @__PURE__ */ jsxRuntime.jsx(
          WarpedText,
          {
            element: el,
            width: el.width,
            height: el.height,
            fallbackColor: chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR,
            findHighlights: findHl,
            fieldContext
          }
        )
      }
    ) : /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: chunkK5KZYY7I_js.cn(
          "relative z-10 w-full h-full whitespace-pre-wrap break-words leading-[1.3]",
          onHyperlinkClick ? "" : "pointer-events-none"
        ),
        style: {
          ...chunkK5KZYY7I_js.getTextLayoutStyle(el),
          ...txtS,
          ...chunkK5KZYY7I_js.getTextWarpStyle(txtSE),
          ...transformStyle
        },
        children: chunkK5KZYY7I_js.renderTextSegments(
          el,
          chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR,
          void 0,
          findHl,
          onHyperlinkClick,
          fieldContext,
          presentationElementStates,
          linkedSegments ?? void 0,
          !isPresentationPassive,
          placeholderPrompt
        )
      }
    ))
  ] });
}
function ZoomElementRenderer({
  element,
  slides,
  canvasSize,
  isPresentationMode,
  onZoomClick,
  sourceSlideIndex
}) {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  const summaryView = pptx.buildSummaryZoomView(
    element,
    (index) => pptx.zoomTargetInfo(slides?.[index], canvasSize),
    // The tile captions and aria-labels are built in shared; without this the
    // slide subtitle and the container's aria-label stay English.
    (key, params) => t(key, params ?? {})
  );
  if (summaryView) {
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "div",
      {
        className: "zoom-element-container zoom-summary-container",
        style: summaryView.containerStyle,
        "data-zoom-type": "summary",
        "data-testid": "zoom-element",
        role: "group",
        "aria-label": summaryView.ariaLabel,
        children: [
          summaryView.tiles.map((tile) => /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              className: "zoom-summary-tile",
              style: {
                ...tile.style,
                backgroundColor: tile.backgroundColor,
                overflow: "hidden",
                border: "1px solid rgba(0, 0, 0, 0.12)",
                cursor: isPresentationMode ? "pointer" : "default"
              },
              "data-zoom-target": tile.targetSlideIndex,
              "data-section-id": tile.sectionId,
              role: isPresentationMode ? "button" : void 0,
              tabIndex: isPresentationMode ? 0 : -1,
              "aria-label": tile.ariaLabel,
              onClick: (event) => {
                if (isPresentationMode && onZoomClick) {
                  event.stopPropagation();
                  onZoomClick(
                    {
                      targetSlideIndex: tile.targetSlideIndex,
                      targetSectionId: tile.sectionId,
                      returnToParent: tile.returnToParent,
                      transitionDurationMs: tile.transitionDurationMs
                    },
                    sourceSlideIndex ?? 0
                  );
                }
              },
              onKeyDown: (event) => {
                if (isPresentationMode && onZoomClick && (event.key === "Enter" || event.key === " ")) {
                  event.preventDefault();
                  event.stopPropagation();
                  onZoomClick(
                    {
                      targetSlideIndex: tile.targetSlideIndex,
                      targetSectionId: tile.sectionId,
                      returnToParent: tile.returnToParent,
                      transitionDurationMs: tile.transitionDurationMs
                    },
                    sourceSlideIndex ?? 0
                  );
                }
              },
              children: tile.imageSrc ? /* @__PURE__ */ jsxRuntime.jsx(
                "img",
                {
                  src: tile.imageSrc,
                  alt: tile.ariaLabel,
                  draggable: false,
                  style: { width: "100%", height: "100%", objectFit: "contain" }
                }
              ) : /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
                /* @__PURE__ */ jsxRuntime.jsx("div", { children: tile.label }),
                /* @__PURE__ */ jsxRuntime.jsx("div", { children: tile.slideLabel })
              ] })
            },
            tile.key
          )),
          /* @__PURE__ */ jsxRuntime.jsx("div", { style: { position: "absolute", right: 4, bottom: 4, fontSize: 9 }, children: t("pptx.zoom.summaryZoom") })
        ]
      }
    );
  }
  const targetSlide = slides?.[element.targetSlideIndex];
  const handleClick = (e) => {
    if (!isPresentationMode || !onZoomClick) {
      return;
    }
    e.stopPropagation();
    const target = pptx.resolveZoomNavigationTarget(element);
    if (target) {
      onZoomClick(target, sourceSlideIndex ?? 0);
    }
  };
  const handleKeyDown = (e) => {
    if (!isPresentationMode || !onZoomClick) {
      return;
    }
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      e.stopPropagation();
      const target = pptx.resolveZoomNavigationTarget(element);
      if (target) {
        onZoomClick(target, sourceSlideIndex ?? 0);
      }
    }
  };
  const preview = pptx.zoomPreviewSource(element, pptx.zoomTargetInfo(targetSlide, canvasSize));
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: "zoom-element-container",
      style: {
        width: "100%",
        height: "100%",
        position: "relative",
        cursor: isPresentationMode ? "pointer" : "default",
        overflow: "hidden",
        borderRadius: "4px",
        boxShadow: "0 2px 8px rgba(0, 0, 0, 0.15)",
        transition: "box-shadow 0.2s ease, transform 0.15s ease"
      },
      "data-zoom-type": element.zoomType,
      "data-zoom-target": element.targetSlideIndex,
      "data-testid": "zoom-element",
      onClick: handleClick,
      onKeyDown: handleKeyDown,
      role: isPresentationMode ? "button" : void 0,
      tabIndex: isPresentationMode ? 0 : -1,
      "aria-label": `Zoom to slide ${element.targetSlideIndex + 1}${element.zoomType === "section" && element.targetSectionId ? ` (section: ${element.targetSectionId})` : ""}`,
      children: [
        preview ? /* @__PURE__ */ jsxRuntime.jsx(
          "img",
          {
            src: preview,
            alt: t("pptx.zoom.slidePreviewAlt", { number: element.targetSlideIndex + 1 }),
            draggable: false,
            style: { width: "100%", height: "100%", objectFit: "contain" }
          }
        ) : /* @__PURE__ */ jsxRuntime.jsx(ZoomSlideThumbnail, { targetSlide, slideIndex: element.targetSlideIndex }),
        isPresentationMode && /* @__PURE__ */ jsxRuntime.jsx(
          "div",
          {
            className: "zoom-hover-overlay",
            style: {
              position: "absolute",
              inset: 0,
              background: "transparent",
              transition: "background 0.2s ease",
              pointerEvents: "none"
            }
          }
        ),
        /* @__PURE__ */ jsxRuntime.jsx(
          "div",
          {
            style: {
              position: "absolute",
              bottom: 4,
              right: 4,
              fontSize: "9px",
              padding: "1px 4px",
              borderRadius: "2px",
              backgroundColor: "rgba(0, 0, 0, 0.5)",
              color: "#fff",
              pointerEvents: "none",
              lineHeight: "1.4"
            },
            children: element.zoomType === "section" ? t("pptx.zoom.sectionZoom") : t("pptx.zoom.slideZoom")
          }
        )
      ]
    }
  );
}
function ZoomSlideThumbnail({
  targetSlide,
  slideIndex
}) {
  const bgColor = targetSlide?.backgroundColor || "#f0f0f0";
  const slideLabel = targetSlide ? `Slide ${targetSlide.slideNumber}` : `Slide ${slideIndex + 1}`;
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      "data-testid": "zoom-thumbnail",
      style: {
        width: "100%",
        height: "100%",
        backgroundColor: bgColor,
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        border: "1px solid rgba(0, 0, 0, 0.1)"
      },
      children: [
        /* @__PURE__ */ jsxRuntime.jsx(
          "div",
          {
            style: {
              fontSize: "14px",
              fontWeight: 600,
              color: "rgba(0, 0, 0, 0.5)",
              marginBottom: "4px"
            },
            children: slideLabel
          }
        ),
        targetSlide?.sectionName && /* @__PURE__ */ jsxRuntime.jsx(
          "div",
          {
            style: {
              fontSize: "10px",
              color: "rgba(0, 0, 0, 0.4)"
            },
            children: targetSlide.sectionName
          }
        )
      ]
    }
  );
}
function CameoPreview() {
  const { t } = chunkK5KZYY7I_js.useTranslation();
  return React19__default.default.createElement("pptx-ui-cameo-preview", {
    "camera-label": t("pptx.insert.cameo"),
    "unavailable-label": t("pptx.cameo.unavailable")
  });
}
function renderBody(options) {
  const {
    el,
    isImg,
    isEditing,
    editText,
    spellCheck,
    txtSE,
    txtS,
    vecShape,
    imgStyle,
    imgFilter,
    imgOpacity,
    imgAlt,
    isTxtEl,
    media,
    tableSt,
    isSel,
    doInk,
    doGrp,
    renderGroupChild,
    onEditChange,
    onCommit,
    onCancel,
    onCellSel,
    onCellCommit,
    onColResize,
    onRowResize,
    isPresentationPassive,
    isStaticSurface,
    handleMediaPlayStateChange,
    allSlides,
    zoomCanvasSize,
    onZoomClick,
    sourceSlideIndex,
    tableStyleContext,
    onFormatText,
    canEditSmartArt,
    onUpdateSmartArtElement,
    canEditChart,
    onUpdateChartElement,
    presentationElementStates
  } = options;
  const animationState = presentationElementStates?.get(el.id);
  if (el.type === "model3d") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      Model3DRenderer,
      {
        element: el,
        width: el.width,
        height: el.height,
        interactive: !isPresentationPassive
      }
    );
  }
  if (el.type === "zoom") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      ZoomElementRenderer,
      {
        element: el,
        slides: allSlides,
        canvasSize: zoomCanvasSize,
        isPresentationMode: isPresentationPassive,
        onZoomClick,
        sourceSlideIndex
      }
    );
  }
  if (isImg) {
    return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "absolute inset-0 pointer-events-none", style: chunkK5KZYY7I_js.getImageSurfaceStyle(el), children: [
      renderImg(el, imgStyle, imgFilter, imgAlt, imgOpacity),
      !isStaticSurface && (el.type === "image" || el.type === "picture") && el.liveFeed ? /* @__PURE__ */ jsxRuntime.jsx(CameoPreview, {}) : null,
      vecShape ? /* @__PURE__ */ jsxRuntime.jsx("div", { className: "pointer-events-none absolute inset-0", children: vecShape }) : null
    ] });
  }
  if (isEditing) {
    return /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
      vecShape,
      /* @__PURE__ */ jsxRuntime.jsx(
        InlineTextEditor,
        {
          initialText: editText,
          spellCheck,
          rtl: txtSE?.rtl,
          textDirection: txtSE?.textDirection,
          textStyle: txtS,
          textStyleRaw: txtSE,
          layoutStyle: chunkK5KZYY7I_js.getTextLayoutStyle(el),
          element: el,
          onCommit,
          onCancel,
          onEditChange,
          onFormatText
        }
      )
    ] });
  }
  if (el.type === "table") {
    return chunkK5KZYY7I_js.renderTableElement(el, txtS, {
      editable: isSel,
      selectedCell: isSel ? tableSt : null,
      onSelectCell: onCellSel,
      onCommitCellEdit: onCellCommit,
      onResizeColumns: onColResize,
      onResizeRow: onRowResize,
      styleCtx: tableStyleContext
    });
  }
  if (el.type === "chart") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      ChartElementView,
      {
        element: el,
        editable: Boolean(isSel && canEditChart),
        onUpdateElement: onUpdateChartElement,
        animationState
      }
    );
  }
  if (el.type === "smartArt") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      SmartArtElement,
      {
        element: el,
        canEdit: canEditSmartArt,
        onUpdateElement: onUpdateSmartArtElement,
        animationState
      }
    );
  }
  if (el.type === "media") {
    return chunkK5KZYY7I_js.renderMediaElement(el, media, {
      // Present mode autoplays every media element on the active slide,
      // not only ones persisted with their own `autoPlay` flag (matching
      // the other four bindings' unconditional `presenting`-gated
      // `startMediaAutoplay` call): a clip inserted via Insert > Media
      // never gets that flag, so gating on `el.autoPlay` left it silently
      // paused the moment the show reached its slide.
      autoPlay: isPresentationPassive === true,
      fullScreen: isPresentationPassive && Boolean(el.fullScreen),
      isPresentationMode: isPresentationPassive,
      // A still of a slide never carries a transport, whatever the canvas
      // does. The rule is shared so the five bindings cannot drift on it.
      showTransport: pptx.mediaTransportVisible({
        presenting: isPresentationPassive === true,
        preview: isStaticSurface === true
      }),
      // ...and never the play badge / placeholder box either: a still is
      // slide content, and the transition overlay paints one (issue #147).
      preview: isStaticSurface === true,
      onPlayStateChange: handleMediaPlayStateChange,
      // PowerPoint's Normal view: a control bar while selected or hovered.
      ...pptx.mediaControlBarEnabled({
        presenting: isPresentationPassive === true,
        preview: isStaticSurface === true
      }) ? { controlBar: { selected: isSel === true } } : {}
    });
  }
  if (doInk && pptx$1.isInkElement(el)) {
    return renderInk(el, {
      replay: isPresentationPassive,
      pressureSensitive: true
    });
  }
  if (el.type === "contentPart") {
    return renderContentPart(el, {
      replay: isPresentationPassive
    });
  }
  if (el.type === "ole") {
    return /* @__PURE__ */ jsxRuntime.jsx(
      OleRenderer,
      {
        element: el,
        showActions: pptx.oleActionsVisible({
          presenting: isPresentationPassive === true,
          preview: isStaticSurface === true
        })
      }
    );
  }
  if (doGrp && el.type === "group" && el.children) {
    if (renderGroupChild) {
      return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "relative w-full h-full pointer-events-none", children: el.children.map(renderGroupChild) });
    }
    return renderGroup(el.children, pptx.getGroupChildParentFill(el));
  }
  if (chunkK5KZYY7I_js.shouldRenderFallbackLabel(el, isTxtEl)) {
    return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: chunkK5KZYY7I_js.getElementLabel(el) });
  }
  return renderTextElementBody(options);
}
function defaultTextColorForFill(fillColor) {
  const hex = String(fillColor ?? "").replace(/^#/u, "");
  if (!/^[0-9a-f]{6}$/iu.test(hex)) {
    return chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR;
  }
  const channels = [0, 2, 4].map((offset) => Number.parseInt(hex.slice(offset, offset + 2), 16) / 255).map((channel) => channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4);
  const luminance = channels[0] * 0.2126 + channels[1] * 0.7152 + channels[2] * 0.0722;
  return luminance > 0.179 ? chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR : "#ffffff";
}
function getStaticElementVisualState(element, parentGroupFill) {
  const style = pptx$1.hasShapeProperties(element) ? element.shapeStyle : void 0;
  const hasFill = style?.fillColor !== void 0 && style.fillColor !== "transparent" || Boolean(chunkK5KZYY7I_js.buildCssGradientFromShapeStyle(style) || style?.fillGradient) || style?.fillMode === "pattern" && Boolean(style.fillPatternPreset);
  const fill = chunkK5KZYY7I_js.normalizeHexColor(style?.fillColor, chunkK5KZYY7I_js.DEFAULT_FILL_COLOR);
  const strokeWidth = pptx.paintedStrokeWidth(style);
  const stroke = chunkK5KZYY7I_js.normalizeHexColor(style?.strokeColor, chunkK5KZYY7I_js.DEFAULT_STROKE_COLOR);
  const baseVisualStyle = chunkK5KZYY7I_js.getShapeVisualStyle(element, hasFill, fill, strokeWidth, stroke);
  const inheritedFill = pptx.resolveGroupChildFill(element, parentGroupFill);
  const visualStyle = inheritedFill ? {
    ...baseVisualStyle,
    backgroundColor: inheritedFill.backgroundColor,
    backgroundImage: inheritedFill.backgroundImage,
    backgroundRepeat: inheritedFill.backgroundRepeat,
    backgroundSize: inheritedFill.backgroundSize,
    backgroundPosition: inheritedFill.backgroundPosition
  } : baseVisualStyle;
  const textStyle = chunkK5KZYY7I_js.getTextStyleForElement(
    element,
    element.type === "shape" && hasFill ? defaultTextColorForFill(fill) : chunkK5KZYY7I_js.DEFAULT_TEXT_COLOR
  );
  const isImage = element.type === "picture" || element.type === "image";
  const letsTextOverflow = pptx$1.hasTextProperties(element) && Boolean(element.text?.trim());
  const shapeType = pptx$1.hasShapeProperties(element) ? element.shapeType : void 0;
  const isCallout = pptx.isWedgeCalloutPresetShape(shapeType) || String(shapeType ?? "").toLowerCase().includes("callout");
  return {
    hasFill,
    fill,
    strokeWidth,
    stroke,
    visualStyle,
    textStyle,
    isImage,
    letsTextOverflow,
    isCallout
  };
}
function getStaticElementInteractionState(element, hasActionHandler, exposeElementId) {
  const action = element.actionClick;
  const isActionable = Boolean(action && hasActionHandler);
  const contractRole = exposeElementId ? pptx.getAriaRole(element, { actionable: pptx.isElementActionable(element) }) : isActionable ? "button" : void 0;
  return { action, isActionable, contractRole };
}
function getStaticElementWrapperClassName(element, visual, positioned, isActionable) {
  const overflowClass = visual.isImage || visual.strokeWidth > 0 || element.type === "group" || chunkK5KZYY7I_js.isConnectorOrLineElement(element) || visual.isCallout || visual.letsTextOverflow ? "" : "overflow-hidden";
  const pointerClass = isActionable ? "pointer-events-auto cursor-pointer" : "pointer-events-none";
  return `${positioned ? "absolute" : "relative"} ${overflowClass} ${pointerClass}`;
}
var noop = () => {
};
var EMPTY_MEDIA_DATA_URLS = /* @__PURE__ */ new Map();
function StaticElementRendererImpl({
  element,
  activeSlide,
  allSlides,
  mediaDataUrls = EMPTY_MEDIA_DATA_URLS,
  sourceSlideIndex,
  zIndex,
  positioned = true,
  fieldContext,
  tableStyleContext,
  parentGroupFill,
  onActionClick,
  actionRequiresModifier = false,
  animation,
  imageAnimation,
  exposeElementId = false,
  suppressReflection = false
}) {
  pptx.probeElementRenderFault(element);
  if (!pptx.isElementRendered(element)) {
    return null;
  }
  const {
    hasFill,
    fill,
    strokeWidth,
    stroke,
    visualStyle,
    textStyle,
    isImage,
    letsTextOverflow,
    isCallout
  } = getStaticElementVisualState(element, parentGroupFill);
  const { action, isActionable, contractRole } = getStaticElementInteractionState(
    element,
    Boolean(onActionClick),
    exposeElementId
  );
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      "data-static-element-type": element.type,
      "data-element-id": exposeElementId ? element.id : void 0,
      "data-pptx-element": exposeElementId ? "true" : void 0,
      "data-pptx-action": isActionable ? "click" : void 0,
      className: getStaticElementWrapperClassName(
        element,
        { isImage, letsTextOverflow, isCallout, strokeWidth },
        positioned,
        isActionable
      ),
      role: contractRole,
      "aria-label": exposeElementId ? pptx.getAriaLabel(element) : void 0,
      "aria-roledescription": exposeElementId ? pptx.getAriaRoleDescription(element) : void 0,
      tabIndex: isActionable ? 0 : void 0,
      title: isActionable ? action?.tooltip || action?.url || void 0 : void 0,
      onClick: isActionable ? (event) => {
        if (actionRequiresModifier && !event.ctrlKey && !event.metaKey) {
          return;
        }
        event.stopPropagation();
        event.preventDefault();
        onActionClick?.(element.id, action);
      } : void 0,
      onKeyDown: isActionable ? (event) => {
        if (event.key !== "Enter" && event.key !== " ") {
          return;
        }
        event.preventDefault();
        event.stopPropagation();
        onActionClick?.(element.id, action);
      } : void 0,
      style: {
        left: positioned ? element.x : void 0,
        top: positioned ? element.y : void 0,
        width: positioned ? Math.max(element.width, 1) : "100%",
        height: positioned ? Math.max(element.height, 1) : "100%",
        transform: positioned ? chunkK5KZYY7I_js.getElementTransform(element) : void 0,
        transformOrigin: "center",
        zIndex,
        ...visualStyle,
        ...isImage ? {
          backgroundColor: "transparent",
          backgroundImage: void 0,
          backgroundRepeat: void 0,
          backgroundSize: void 0,
          backgroundPosition: void 0,
          borderRadius: void 0,
          clipPath: void 0,
          overflow: "visible"
        } : {},
        animation
      },
      children: [
        pptx.getShapeEffectLayerPlacement(element).beforeBody && /* @__PURE__ */ jsxRuntime.jsx(ShapeEffectOverlay, { element, suppressReflection }),
        element.type === "group" ? /* @__PURE__ */ jsxRuntime.jsx("div", { className: "relative w-full h-full", children: (element.children ?? []).map((child, index) => /* @__PURE__ */ jsxRuntime.jsx(
          StaticElementRenderer,
          {
            element: child,
            activeSlide,
            allSlides,
            mediaDataUrls,
            sourceSlideIndex,
            zIndex: index,
            fieldContext,
            tableStyleContext,
            parentGroupFill: pptx.getGroupChildParentFill(element, parentGroupFill),
            onActionClick,
            actionRequiresModifier,
            exposeElementId
          },
          child.id
        )) }) : renderBody({
          el: element,
          isImg: isImage,
          isEditing: false,
          editText: "",
          spellCheck: false,
          txtSE: pptx$1.hasTextProperties(element) ? element.textStyle : void 0,
          txtS: textStyle,
          vecShape: chunkK5KZYY7I_js.renderVectorShape(
            element,
            isImage ? false : hasFill,
            fill,
            strokeWidth,
            stroke
          ),
          imgStyle: imageAnimation ? { ...chunkK5KZYY7I_js.getImageRenderStyle(element), animation: imageAnimation } : chunkK5KZYY7I_js.getImageRenderStyle(element),
          imgFilter: chunkK5KZYY7I_js.getImageEffectsFilter(element),
          imgOpacity: chunkK5KZYY7I_js.getImageEffectsOpacity(element),
          imgAlt: "",
          isTxtEl: chunkK5KZYY7I_js.isEditableTextElement(element),
          media: mediaDataUrls,
          tableSt: null,
          isSel: false,
          doInk: true,
          doGrp: false,
          onEditChange: noop,
          onCommit: noop,
          onCancel: noop,
          isPresentationPassive: false,
          // This renderer only ever paints a STILL of a slide (presenter
          // console panes, thumbnails, previews). It is not in presentation
          // mode, so without saying so a video here would carry Chrome's
          // scrubber over a slide nobody can play.
          isStaticSurface: true,
          placeholderPromptMode: "thumbnail",
          slideElements: activeSlide?.elements,
          allSlides,
          sourceSlideIndex,
          fieldContext,
          tableStyleContext,
          canEditSmartArt: false,
          canEditChart: false
        }),
        pptx.getShapeEffectLayerPlacement(element).afterBody && /* @__PURE__ */ jsxRuntime.jsx(ShapeEffectOverlay, { element, suppressReflection })
      ]
    }
  );
}
var StaticElementRenderer = /* @__PURE__ */ withDisplayName(
  /* @__PURE__ */ React19__default.default.memo(
    // oxlint-disable-next-line prefer-arrow-callback -- keep the wrapper named in React stacks
    function StaticElementRendererBoundary(props) {
      const element = useLinkedContentView(props.element);
      const activeSlide = useLinkedContentView(props.activeSlide);
      const allSlides = useLinkedContentView(props.allSlides);
      const tableStyleContext = useLinkedContentView(props.tableStyleContext);
      return /* @__PURE__ */ jsxRuntime.jsx(
        ElementErrorBoundary,
        {
          element: props.element,
          slideId: props.activeSlide?.id,
          onElementRenderError: props.onElementRenderError,
          children: /* @__PURE__ */ jsxRuntime.jsx(
            StaticElementRendererImpl,
            {
              ...props,
              element,
              activeSlide,
              allSlides,
              tableStyleContext
            }
          )
        },
        props.element.id
      );
    }
  ),
  "StaticElementRenderer"
);
function SlideLayer({
  slide: modelSlide,
  templateElements,
  canvasSize,
  onElementRenderError
}) {
  const slide = useLinkedContentView(modelSlide);
  const safeWidth = Math.max(canvasSize.width, 1);
  const safeHeight = Math.max(canvasSize.height, 1);
  const elements = [...pptx.visibleTemplateElements(slide, templateElements), ...slide.elements];
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: "relative overflow-hidden",
      style: {
        width: safeWidth,
        height: safeHeight,
        backgroundColor: slide.backgroundColor ? chunkK5KZYY7I_js.normalizeHexColor(slide.backgroundColor, "#ffffff") : "#ffffff",
        backgroundImage: slide.backgroundImage ? `url(${slide.backgroundImage})` : slide.backgroundGradient ? slide.backgroundGradient : void 0,
        backgroundSize: slide.backgroundImage ? "cover" : void 0,
        backgroundPosition: slide.backgroundImage ? "center" : void 0
      },
      children: [
        /* @__PURE__ */ jsxRuntime.jsx(SlideBackgroundImageLayer, { slide }),
        elements.map((element, index) => /* @__PURE__ */ jsxRuntime.jsx(
          StaticElementRenderer,
          {
            element,
            activeSlide: slide,
            allSlides: [slide],
            zIndex: index,
            onElementRenderError
          },
          element.id
        ))
      ]
    }
  );
}
function FragmentedTransitionLayer({
  layer,
  slide,
  templateElements,
  canvasSize,
  scale,
  zIndex,
  layerName,
  onElementRenderError
}) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      "data-pptx-transition-layer": layerName,
      "data-pptx-transition-fragments": layer.keyframesName,
      className: "pptx-react-transition-layer absolute inset-0",
      style: { zIndex },
      children: layer.fragments.map((fragment) => /* @__PURE__ */ jsxRuntime.jsx(
        "div",
        {
          "data-pptx-transition-fragment": fragment.id,
          className: "absolute inset-0 flex items-center justify-center pointer-events-none",
          style: {
            clipPath: fragment.clipPath,
            transformOrigin: fragment.transformOrigin,
            animationName: layer.keyframesName,
            animationDuration: `${layer.durationMs}ms`,
            animationTimingFunction: layer.easing,
            animationDelay: `${fragment.delayMs}ms`,
            animationFillMode: "forwards",
            willChange: "transform, opacity",
            ...fragment.vars
          },
          children: /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              style: {
                width: canvasSize.width,
                height: canvasSize.height,
                flexShrink: 0,
                transform: `scale(${scale})`,
                transformOrigin: "center",
                ...pptx.deviceStrokeStageStyle(scale)
              },
              children: /* @__PURE__ */ jsxRuntime.jsx(
                SlideLayer,
                {
                  slide,
                  templateElements,
                  canvasSize,
                  onElementRenderError
                }
              )
            }
          )
        },
        fragment.id
      ))
    }
  );
}
function overlayEntries(plan, incomingSlide) {
  const slots = pptx.morphOverlayElementSlots(plan);
  return plan.overlayLayers.filter((layer) => layer.side === "outgoing" || incomingSlide !== void 0).flatMap((layer) => layer.elements.map((element) => ({ element, side: layer.side }))).map((entry, index) => ({ ...entry, zIndex: slots.elements.get(entry.element.id) ?? index }));
}
function MorphTransitionOverlay({
  canvasSize,
  scale,
  morphPlan,
  outgoingSlide,
  incomingSlide,
  containerRef,
  onElementRenderError
}) {
  const groupSlots = pptx.morphOverlayElementSlots(morphPlan).groups;
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      ref: containerRef,
      "data-pptx-transition-overlay": true,
      "data-pptx-transition-morph": "true",
      className: "pptx-react-transition-overlay absolute inset-0 pointer-events-none overflow-hidden",
      style: { zIndex: 40 },
      children: [
        /* @__PURE__ */ jsxRuntime.jsx("style", { children: [
          morphPlan.keyframesCss,
          pptx.buildMorphOutlineRules(morphPlan, "data-pptx-morph-outgoing"),
          pptx.buildMorphOutlineRules(morphPlan, "data-pptx-morph-lifted")
        ].filter(Boolean).join("\n") }),
        /* @__PURE__ */ jsxRuntime.jsx("div", { className: "absolute inset-0 flex items-center justify-center", children: /* @__PURE__ */ jsxRuntime.jsxs(
          "div",
          {
            style: {
              width: canvasSize.width,
              height: canvasSize.height,
              // The slide box is a flex ITEM, so it shrinks to the container
              // unless told not to. A show surface narrower than the deck's own
              // canvas (a windowed show, or a display scaled past 100%) squeezed
              // the unscaled 1280px box down to the container width and only
              // then scaled it, landing the whole outgoing slide up to ~77px to
              // the right of the live one for the length of the morph (issue
              // #161). The stage below positions its slide box absolutely and is
              // unaffected, so the two layers disagreed.
              flexShrink: 0,
              transform: `scale(${scale})`,
              transformOrigin: "center",
              ...pptx.deviceStrokeStageStyle(scale),
              position: "relative"
            },
            children: [
              overlayEntries(morphPlan, incomingSlide).map(
                ({ element, side, zIndex }) => side === "outgoing" ? /* @__PURE__ */ jsxRuntime.jsx(
                  "div",
                  {
                    "data-pptx-morph-outgoing": element.id,
                    style: { position: "absolute", inset: 0 },
                    children: /* @__PURE__ */ jsxRuntime.jsx(
                      StaticElementRenderer,
                      {
                        element,
                        onElementRenderError,
                        activeSlide: outgoingSlide,
                        allSlides: [outgoingSlide],
                        zIndex,
                        animation: morphPlan.outgoingAnimations.get(element.id),
                        imageAnimation: morphPlan.outgoingImageAnimations.get(element.id)
                      }
                    )
                  },
                  element.id
                ) : incomingSlide && /* @__PURE__ */ jsxRuntime.jsx(
                  "div",
                  {
                    "data-pptx-morph-lifted": element.id,
                    style: { position: "absolute", inset: 0 },
                    children: /* @__PURE__ */ jsxRuntime.jsx(
                      StaticElementRenderer,
                      {
                        element,
                        onElementRenderError,
                        activeSlide: incomingSlide,
                        allSlides: [incomingSlide],
                        zIndex,
                        animation: morphPlan.overlayIncomingAnimations.get(element.id)
                      }
                    )
                  },
                  element.id
                )
              ),
              incomingSlide && morphPlan.crossfadeGroups.map((group, index) => /* @__PURE__ */ jsxRuntime.jsxs(
                "div",
                {
                  "data-pptx-morph-crossfade": group.incoming.id,
                  style: {
                    ...pptx.MORPH_CROSSFADE_GROUP_STYLE,
                    zIndex: groupSlots[index] ?? morphPlan.outgoingElements.length + morphPlan.overlayIncomingElements.length + index
                  },
                  children: [
                    /* @__PURE__ */ jsxRuntime.jsx(
                      "div",
                      {
                        "data-pptx-morph-outgoing": group.outgoing.id,
                        style: { ...pptx.MORPH_CROSSFADE_HALF_STYLE, animation: group.outgoingAnimation },
                        children: /* @__PURE__ */ jsxRuntime.jsx(
                          StaticElementRenderer,
                          {
                            element: group.outgoing,
                            onElementRenderError,
                            activeSlide: outgoingSlide,
                            allSlides: [outgoingSlide],
                            zIndex: 0,
                            animation: morphPlan.outgoingAnimations.get(group.outgoing.id),
                            imageAnimation: morphPlan.outgoingImageAnimations.get(group.outgoing.id)
                          }
                        )
                      }
                    ),
                    /* @__PURE__ */ jsxRuntime.jsx(
                      "div",
                      {
                        "data-pptx-morph-lifted": group.incoming.id,
                        style: { ...pptx.MORPH_CROSSFADE_HALF_STYLE, animation: group.incomingAnimation },
                        children: /* @__PURE__ */ jsxRuntime.jsx(
                          StaticElementRenderer,
                          {
                            element: group.incoming,
                            onElementRenderError,
                            activeSlide: incomingSlide,
                            allSlides: [incomingSlide],
                            zIndex: 0,
                            animation: morphPlan.overlayIncomingAnimations.get(group.incoming.id)
                          }
                        )
                      }
                    )
                  ]
                },
                group.incoming.id
              ))
            ]
          }
        ) })
      ]
    }
  );
}
function PresentationTransitionOverlay(props) {
  const inherited = React19__default.default.useContext(ElementRenderErrorReportingContext);
  const reporter = props.onElementRenderError ?? inherited?.onElementRenderError;
  const errorReporting = React19.useMemo(() => ({ onElementRenderError: reporter }), [reporter]);
  return /* @__PURE__ */ jsxRuntime.jsx(ElementRenderErrorReportingContext.Provider, { value: errorReporting, children: /* @__PURE__ */ jsxRuntime.jsx(PresentationTransitionOverlayContent, { ...props }) });
}
function PresentationTransitionOverlayContent({
  outgoingSlide,
  templateElements,
  canvasSize,
  transition,
  durationMs,
  scale: stageScale,
  morphPlan,
  incomingSlide,
  incomingTemplateElements = templateElements,
  onComplete
}) {
  const containerRef = React19.useRef(null);
  const [containerSize, setContainerSize] = React19.useState(null);
  const resolvedStageScale = typeof stageScale === "number" && Number.isFinite(stageScale) && stageScale > 0 ? stageScale : null;
  React19.useEffect(() => {
    if (resolvedStageScale !== null) {
      return;
    }
    const el = containerRef.current;
    if (!el) {
      return;
    }
    const rect = el.getBoundingClientRect();
    setContainerSize({ width: rect.width, height: rect.height });
  }, [resolvedStageScale]);
  React19.useEffect(() => {
    const timer = window.setTimeout(onComplete, durationMs + 50);
    return () => {
      window.clearTimeout(timer);
    };
  }, [durationMs, onComplete]);
  const animations = React19.useMemo(
    () => pptx.getSlideTransitionAnimations(
      transition.type,
      durationMs,
      transition.direction,
      transition.orient,
      transition.spokes,
      transition.pattern
    ),
    [
      transition.type,
      transition.direction,
      transition.orient,
      transition.spokes,
      transition.pattern,
      durationMs
    ]
  );
  const fragmented = React19.useMemo(
    () => pptx.getFragmentedTransitionDescriptor(
      transition.type,
      durationMs,
      transition.direction,
      transition.spokes,
      transition.pattern
    ),
    [transition.type, transition.direction, transition.spokes, transition.pattern, durationMs]
  );
  const scale = React19.useMemo(() => {
    if (resolvedStageScale !== null) {
      return resolvedStageScale;
    }
    if (!containerSize) {
      return 1;
    }
    const scaleX = containerSize.width / Math.max(canvasSize.width, 1);
    const scaleY = containerSize.height / Math.max(canvasSize.height, 1);
    return Math.min(scaleX, scaleY);
  }, [resolvedStageScale, containerSize, canvasSize]);
  const outgoingZIndex = animations.outgoingOnTop ? 40 : 20;
  if (morphPlan) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      MorphTransitionOverlay,
      {
        containerRef,
        canvasSize,
        scale,
        morphPlan,
        outgoingSlide,
        incomingSlide
      }
    );
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      ref: containerRef,
      "data-pptx-transition-overlay": true,
      className: "pptx-react-transition-overlay absolute inset-0 pointer-events-none overflow-hidden",
      style: { zIndex: outgoingZIndex },
      children: [
        /* @__PURE__ */ jsxRuntime.jsx("style", { children: pptx.SLIDE_TRANSITION_KEYFRAMES }),
        !morphPlan && incomingSlide && fragmented?.incoming ? /* @__PURE__ */ jsxRuntime.jsx(
          FragmentedTransitionLayer,
          {
            layer: fragmented.incoming,
            slide: incomingSlide,
            templateElements: incomingTemplateElements,
            canvasSize,
            scale,
            zIndex: animations.outgoingOnTop ? 0 : 10,
            layerName: "incoming"
          }
        ) : !morphPlan && animations.incoming !== "none" && incomingSlide ? /* @__PURE__ */ jsxRuntime.jsx(
          "div",
          {
            "data-pptx-transition-layer": "incoming",
            className: "pptx-react-transition-layer absolute inset-0 flex items-center justify-center",
            style: {
              animation: animations.incoming,
              zIndex: animations.outgoingOnTop ? 0 : 10
            },
            children: /* @__PURE__ */ jsxRuntime.jsx(
              "div",
              {
                style: {
                  width: canvasSize.width,
                  height: canvasSize.height,
                  flexShrink: 0,
                  transform: `scale(${scale})`,
                  transformOrigin: "center",
                  ...pptx.deviceStrokeStageStyle(scale)
                },
                children: /* @__PURE__ */ jsxRuntime.jsx(
                  SlideLayer,
                  {
                    slide: incomingSlide,
                    templateElements: incomingTemplateElements,
                    canvasSize
                  }
                )
              }
            )
          }
        ) : null,
        fragmented?.outgoing ? /* @__PURE__ */ jsxRuntime.jsx(
          FragmentedTransitionLayer,
          {
            layer: fragmented.outgoing,
            slide: outgoingSlide,
            templateElements,
            canvasSize,
            scale,
            zIndex: animations.outgoingOnTop ? 10 : 0,
            layerName: "outgoing"
          }
        ) : /* @__PURE__ */ jsxRuntime.jsx(
          "div",
          {
            "data-pptx-transition-layer": "outgoing",
            className: "pptx-react-transition-layer absolute inset-0 flex items-center justify-center",
            style: {
              animation: animations.outgoing !== "none" ? animations.outgoing : void 0,
              zIndex: animations.outgoingOnTop ? 10 : 0
            },
            children: /* @__PURE__ */ jsxRuntime.jsx(
              "div",
              {
                style: {
                  width: canvasSize.width,
                  height: canvasSize.height,
                  // See the morph layer above: a flex item shrinks to its container,
                  // which offsets the whole outgoing slide on a show surface narrower
                  // than the deck's canvas.
                  flexShrink: 0,
                  transform: `scale(${scale})`,
                  transformOrigin: "center",
                  ...pptx.deviceStrokeStageStyle(scale)
                },
                children: /* @__PURE__ */ jsxRuntime.jsx(
                  SlideLayer,
                  {
                    slide: outgoingSlide,
                    templateElements,
                    canvasSize
                  }
                )
              }
            )
          }
        )
      ]
    }
  );
}
var SWIPE_THRESHOLD = 50;
function useSwipeNavigation(input) {
  const { enabled, onNext, onPrev } = input;
  const startRef = React19.useRef(null);
  const onTouchStart = React19.useCallback(
    (e) => {
      if (!enabled || e.changedTouches.length !== 1) {
        startRef.current = null;
        return;
      }
      const touch = e.changedTouches[0];
      startRef.current = { x: touch.clientX, y: touch.clientY };
    },
    [enabled]
  );
  const onTouchEnd = React19.useCallback(
    (e) => {
      const start = startRef.current;
      startRef.current = null;
      if (!enabled || start === null || e.changedTouches.length !== 1) {
        return;
      }
      const touch = e.changedTouches[0];
      const dx = touch.clientX - start.x;
      const dy = touch.clientY - start.y;
      if (Math.abs(dx) < SWIPE_THRESHOLD || Math.abs(dx) <= Math.abs(dy)) {
        return;
      }
      if (dx < 0) {
        onNext();
      } else {
        onPrev();
      }
    },
    [enabled, onNext, onPrev]
  );
  return { onTouchStart, onTouchEnd };
}
var LEFT_MIN = 120;
var LEFT_MAX = 400;
var LEFT_DEFAULT = 180;
var RIGHT_MIN = 220;
var RIGHT_MAX = 480;
var RIGHT_DEFAULT = 288;
var BOTTOM_MIN = 60;
var BOTTOM_MAX = 400;
var BOTTOM_DEFAULT = 120;
function useResizablePanels() {
  const [leftWidth, setLeftWidth] = React19.useState(LEFT_DEFAULT);
  const [rightWidth, setRightWidth] = React19.useState(RIGHT_DEFAULT);
  const [bottomHeight, setBottomHeight] = React19.useState(BOTTOM_DEFAULT);
  const onResizeLeft = React19.useCallback((delta) => {
    setLeftWidth((w) => Math.min(LEFT_MAX, Math.max(LEFT_MIN, w + delta)));
  }, []);
  const onResizeRight = React19.useCallback((delta) => {
    setRightWidth((w) => Math.min(RIGHT_MAX, Math.max(RIGHT_MIN, w - delta)));
  }, []);
  const onResizeBottom = React19.useCallback((delta) => {
    setBottomHeight((h) => Math.min(BOTTOM_MAX, Math.max(BOTTOM_MIN, h - delta)));
  }, []);
  return {
    leftWidth,
    rightWidth,
    bottomHeight,
    onResizeLeft,
    onResizeRight,
    onResizeBottom
  };
}

Object.defineProperty(exports, "MOBILE_BREAKPOINT", {
  enumerable: true,
  get: function () { return pptx.MOBILE_BREAKPOINT; }
});
Object.defineProperty(exports, "SLIDE_TRANSITION_KEYFRAMES", {
  enumerable: true,
  get: function () { return pptx.SLIDE_TRANSITION_KEYFRAMES; }
});
Object.defineProperty(exports, "TABLET_BREAKPOINT", {
  enumerable: true,
  get: function () { return pptx.TABLET_BREAKPOINT; }
});
Object.defineProperty(exports, "clearAudienceContent", {
  enumerable: true,
  get: function () { return pptx.clearAudienceContent; }
});
Object.defineProperty(exports, "computeVirtualRange", {
  enumerable: true,
  get: function () { return pptx.computeVirtualRange; }
});
Object.defineProperty(exports, "detectHyperlinkTargetType", {
  enumerable: true,
  get: function () { return pptx.detectHyperlinkTargetType; }
});
Object.defineProperty(exports, "downloadBlob", {
  enumerable: true,
  get: function () { return pptx.downloadBlob; }
});
Object.defineProperty(exports, "getSlideTransitionAnimations", {
  enumerable: true,
  get: function () { return pptx.getSlideTransitionAnimations; }
});
Object.defineProperty(exports, "loadAudienceContent", {
  enumerable: true,
  get: function () { return pptx.loadAudienceContent; }
});
Object.defineProperty(exports, "parseHyperlinkEmailUrl", {
  enumerable: true,
  get: function () { return pptx.parseHyperlinkEmailUrl; }
});
Object.defineProperty(exports, "parseHyperlinkSlideNumber", {
  enumerable: true,
  get: function () { return pptx.parseHyperlinkSlideNumber; }
});
Object.defineProperty(exports, "storeAudienceContent", {
  enumerable: true,
  get: function () { return pptx.storeAudienceContent; }
});
exports.ChartFormatContext = ChartFormatContext;
exports.ChartPartSelectionProvider = ChartPartSelectionProvider;
exports.CollaborationCursorOverlay = CollaborationCursorOverlay;
exports.CollaborationProvider = CollaborationProvider;
exports.ElementRenderErrorReportingContext = ElementRenderErrorReportingContext;
exports.ElementRenderErrorScope = ElementRenderErrorScope;
exports.ElementRenderer = ElementRenderer;
exports.FragmentedTransitionLayer = FragmentedTransitionLayer;
exports.InlineCollaborationContext = InlineCollaborationContext;
exports.LinkedContentContext = LinkedContentContext;
exports.LinkedContentScope = LinkedContentScope;
exports.MIN_TOUCH_TARGET = MIN_TOUCH_TARGET;
exports.MorphTransitionOverlay = MorphTransitionOverlay;
exports.PresentationTransitionOverlay = PresentationTransitionOverlay;
exports.RemoteSelectionOverlay = RemoteSelectionOverlay;
exports.RemoteUserCursors = RemoteUserCursors;
exports.Rendering3DFlagsContext = Rendering3DFlagsContext;
exports.ResizeHandles = ResizeHandles;
exports.SIGNATURE_BADGE_TONE = SIGNATURE_BADGE_TONE;
exports.SIGNATURE_BANNER_TONE = SIGNATURE_BANNER_TONE;
exports.SIGNATURE_ICONS = SIGNATURE_ICONS;
exports.SIGNATURE_ICON_TONE = SIGNATURE_ICON_TONE;
exports.SlideBackgroundImageLayer = SlideBackgroundImageLayer;
exports.SlideLayer = SlideLayer;
exports.StaticElementRenderer = StaticElementRenderer;
exports.ViewerOptionsContext = ViewerOptionsContext;
exports.ViewerOptionsStoreContext = ViewerOptionsStoreContext;
exports.computeToolbarVisibility = computeToolbarVisibility;
exports.createReviewCommentsHost = createReviewCommentsHost;
exports.imgSrc = imgSrc;
exports.isAudienceTab = isAudienceTab;
exports.parseAudienceNonce = parseAudienceNonce;
exports.renderStrokeView = renderStrokeView;
exports.renderToCanvas = renderToCanvas;
exports.resolveSmartArtDataPalette = resolveSmartArtDataPalette;
exports.scopeLayoutOptionsToActiveSlide = scopeLayoutOptionsToActiveSlide;
exports.useAnimationPlayback = useAnimationPlayback;
exports.useAnnotationHandlers = useAnnotationHandlers;
exports.useAudienceMode = useAudienceMode;
exports.useAutosave = useAutosave;
exports.useBroadcastFollower = useBroadcastFollower;
exports.useCanvasInteractions = useCanvasInteractions;
exports.useChartFormatContext = useChartFormatContext;
exports.useChartPartSelection = useChartPartSelection;
exports.useClearSelectionOnSlideChange = useClearSelectionOnSlideChange;
exports.useClipboardHandlers = useClipboardHandlers;
exports.useCollaboration = useCollaboration;
exports.useCollaborationDocumentSync = useCollaborationDocumentSync;
exports.useCollaborationRefusalToast = useCollaborationRefusalToast;
exports.useCollaborativeHistory = useCollaborativeHistory;
exports.useCollaborativeState = useCollaborativeState;
exports.useComments = useComments;
exports.useCompatibilityToastsState = useCompatibilityToastsState;
exports.useContentLifecycle = useContentLifecycle;
exports.useController = useController;
exports.useDerivedElementState = useDerivedElementState;
exports.useDerivedSlideState = useDerivedSlideState;
exports.useDialogCustomShows = useDialogCustomShows;
exports.useEditorHistory = useEditorHistory;
exports.useEditorOperations = useEditorOperations;
exports.useElementManipulation = useElementManipulation;
exports.useElementOperations = useElementOperations;
exports.useExportHandlers = useExportHandlers;
exports.useExportSaveAs = useExportSaveAs;
exports.useExternalContentConsent = useExternalContentConsent;
exports.useFindReplace = useFindReplace;
exports.useFollowMode = useFollowMode;
exports.useFontInjection = useFontInjection;
exports.useGroupAlignLayerHandlers = useGroupAlignLayerHandlers;
exports.useIOHandlers = useIOHandlers;
exports.useInsertElements = useInsertElements;
exports.useIsMobile = useIsMobile;
exports.useIsomorphicLayoutEffect = useIsomorphicLayoutEffect;
exports.useKeyboardInsets = useKeyboardInsets;
exports.useKeyboardShortcutWiring = useKeyboardShortcutWiring;
exports.useKeyboardShortcuts = useKeyboardShortcuts;
exports.useLayoutSwitching = useLayoutSwitching;
exports.useLinkedContentUrl = useLinkedContentUrl;
exports.useLinkedContentView = useLinkedContentView;
exports.useLoadContent = useLoadContent;
exports.useMergeShapesHandler = useMergeShapesHandler;
exports.useModalDismissDrag = useModalDismissDrag;
exports.usePointerHandlers = usePointerHandlers;
exports.usePresenceTracking = usePresenceTracking;
exports.usePresentationAnnotations = usePresentationAnnotations;
exports.usePresentationKeyboard = usePresentationKeyboard;
exports.usePresentationMode = usePresentationMode;
exports.usePresentationSetup = usePresentationSetup;
exports.usePresenterWindow = usePresenterWindow;
exports.usePrintHandlers = usePrintHandlers;
exports.usePropertyHandlers = usePropertyHandlers;
exports.useReadOnlyRecommendationState = useReadOnlyRecommendationState;
exports.useRecoveryDetection = useRecoveryDetection;
exports.useReducedMotion = useReducedMotion;
exports.useRehearsalTimings = useRehearsalTimings;
exports.useRemoteValueToast = useRemoteValueToast;
exports.useReportOnChange = useReportOnChange;
exports.useResizablePanels = useResizablePanels;
exports.useSectionOperations = useSectionOperations;
exports.useSerialize = useSerialize;
exports.useSheetDismissDrag = useSheetDismissDrag;
exports.useSignatureNotice = useSignatureNotice;
exports.useSignatureStatusView = useSignatureStatusView;
exports.useSlideManagement = useSlideManagement;
exports.useSlideNavigation = useSlideNavigation;
exports.useSwipeNavigation = useSwipeNavigation;
exports.useTableOperations = useTableOperations;
exports.useThemeHandlers = useThemeHandlers;
exports.useThemeSwitching = useThemeSwitching;
exports.useToolbarVisibility = useToolbarVisibility;
exports.useTouchGestures = useTouchGestures;
exports.useViewPreferencesSync = useViewPreferencesSync;
exports.useViewerBuildingBlocks = useViewerBuildingBlocks;
exports.useViewerCoreState = useViewerCoreState;
exports.useViewerDialogs = useViewerDialogs;
exports.useViewerIntegration = useViewerIntegration;
exports.useViewerOptions = useViewerOptions;
exports.useViewerOptionsContext = useViewerOptionsContext;
exports.useViewerState = useViewerState;
exports.useViewerUIState = useViewerUIState;
exports.useVirtualizedSlides = useVirtualizedSlides;
exports.useYjsDocumentSync = useYjsDocumentSync;
exports.useYjsProvider = useYjsProvider;
exports.useZoomNavigation = useZoomNavigation;
exports.useZoomViewport = useZoomViewport;
exports.withDisplayName = withDisplayName;
