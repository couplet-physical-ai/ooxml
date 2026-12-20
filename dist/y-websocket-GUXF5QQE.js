'use strict';

var chunkHRK7Z6M6_js = require('./chunk-HRK7Z6M6.js');
require('./chunk-PIRHQTI4.js');
require('yjs');

var messagePermissionDenied = 0;
var readAuthMessage = (decoder, y, permissionDeniedHandler2) => {
  switch (chunkHRK7Z6M6_js.readVarUint(decoder)) {
    case messagePermissionDenied:
      permissionDeniedHandler2(y, chunkHRK7Z6M6_js.readVarString(decoder));
  }
};

// ../../../../node_modules/.bun/lib0@0.2.120/node_modules/lib0/url.js
var encodeQueryParams = (params) => chunkHRK7Z6M6_js.map2(params, (val, key) => `${encodeURIComponent(key)}=${encodeURIComponent(val)}`).join("&");

// ../../../../node_modules/.bun/y-websocket@3.1.0+dd3713061a4ad7f6/node_modules/y-websocket/src/y-websocket.js
var messageSync = 0;
var messageQueryAwareness = 3;
var messageAwareness = 1;
var messageAuth = 2;
var messageHandlers = [];
messageHandlers[messageSync] = (encoder, decoder, provider, emitSynced, _messageType) => {
  chunkHRK7Z6M6_js.writeVarUint(encoder, messageSync);
  const syncMessageType = chunkHRK7Z6M6_js.readSyncMessage(
    decoder,
    encoder,
    provider.doc,
    provider
  );
  if (emitSynced && syncMessageType === chunkHRK7Z6M6_js.messageYjsSyncStep2 && !provider.synced) {
    provider.synced = true;
  }
};
messageHandlers[messageQueryAwareness] = (encoder, _decoder, provider, _emitSynced, _messageType) => {
  chunkHRK7Z6M6_js.writeVarUint(encoder, messageAwareness);
  chunkHRK7Z6M6_js.writeVarUint8Array(
    encoder,
    chunkHRK7Z6M6_js.encodeAwarenessUpdate(
      provider.awareness,
      Array.from(provider.awareness.getStates().keys())
    )
  );
};
messageHandlers[messageAwareness] = (_encoder, decoder, provider, _emitSynced, _messageType) => {
  chunkHRK7Z6M6_js.applyAwarenessUpdate(
    provider.awareness,
    chunkHRK7Z6M6_js.readVarUint8Array(decoder),
    provider
  );
};
messageHandlers[messageAuth] = (_encoder, decoder, provider, _emitSynced, _messageType) => {
  readAuthMessage(
    decoder,
    provider.doc,
    (_ydoc, reason) => permissionDeniedHandler(provider, reason)
  );
};
var messageReconnectTimeout = 3e4;
var permissionDeniedHandler = (provider, reason) => console.warn(`Permission denied to access ${provider.url}.
${reason}`);
var readMessage = (provider, buf, emitSynced) => {
  const decoder = chunkHRK7Z6M6_js.createDecoder(buf);
  const encoder = chunkHRK7Z6M6_js.createEncoder();
  const messageType = chunkHRK7Z6M6_js.readVarUint(decoder);
  const messageHandler = provider.messageHandlers[messageType];
  if (
    /** @type {any} */
    messageHandler
  ) {
    messageHandler(encoder, decoder, provider, emitSynced, messageType);
  } else {
    console.error("Unable to compute message");
  }
  return encoder;
};
var defaultShouldReconnect = (event) => !(event.code >= 4400 && event.code < 4500);
var closeWebsocketConnection = (provider, ws, event) => {
  if (ws !== null && ws === provider.ws) {
    provider.emit("connection-close", [event, provider]);
    provider.ws = null;
    ws.onmessage = null;
    ws.onopen = null;
    ws.onclose = null;
    ws.onerror = () => {
    };
    ws.close();
    provider.wsconnecting = false;
    if (provider.wsconnected) {
      provider.wsconnected = false;
      provider.synced = false;
      chunkHRK7Z6M6_js.removeAwarenessStates(
        provider.awareness,
        Array.from(provider.awareness.getStates().keys()).filter(
          (client) => client !== provider.doc.clientID
        ),
        provider
      );
      provider.emit("status", [{
        status: "disconnected"
      }]);
    }
    provider.wsUnsuccessfulReconnects++;
    let terminalClose = null;
    if (event != null && !provider.shouldReconnect(event, provider)) {
      provider.shouldConnect = false;
      terminalClose = { code: event.code, reason: event.reason };
    }
    setTimeout(
      setupWS,
      chunkHRK7Z6M6_js.min(
        chunkHRK7Z6M6_js.pow(2, provider.wsUnsuccessfulReconnects) * 100,
        provider.maxBackoffTime
      ),
      provider
    );
    if (terminalClose !== null) {
      provider.emit("closed", [terminalClose, provider]);
    }
  }
};
var setupWS = (provider) => {
  if (provider.shouldConnect && provider.ws === null) {
    const websocket = new provider._WS(provider.url, provider.protocols);
    websocket.binaryType = "arraybuffer";
    provider.ws = websocket;
    provider.wsconnecting = true;
    provider.wsconnected = false;
    provider.synced = false;
    websocket.onmessage = (event) => {
      if (provider.ws !== websocket) return;
      provider.wsLastMessageReceived = chunkHRK7Z6M6_js.getUnixTime();
      const encoder = readMessage(provider, new Uint8Array(event.data), true);
      if (chunkHRK7Z6M6_js.length(encoder) > 1) {
        websocket.send(chunkHRK7Z6M6_js.toUint8Array(encoder));
      }
    };
    websocket.onerror = (event) => {
      if (provider.ws !== websocket) return;
      provider.emit("connection-error", [event, provider]);
    };
    websocket.onclose = (event) => {
      closeWebsocketConnection(provider, websocket, event);
    };
    websocket.onopen = () => {
      if (provider.ws !== websocket) return;
      provider.wsLastMessageReceived = chunkHRK7Z6M6_js.getUnixTime();
      provider.wsconnecting = false;
      provider.wsconnected = true;
      provider.emit("status", [{
        status: "connected"
      }]);
      const encoder = chunkHRK7Z6M6_js.createEncoder();
      chunkHRK7Z6M6_js.writeVarUint(encoder, messageSync);
      chunkHRK7Z6M6_js.writeSyncStep1(encoder, provider.doc);
      websocket.send(chunkHRK7Z6M6_js.toUint8Array(encoder));
      if (provider.awareness.getLocalState() !== null) {
        const encoderAwarenessState = chunkHRK7Z6M6_js.createEncoder();
        chunkHRK7Z6M6_js.writeVarUint(encoderAwarenessState, messageAwareness);
        chunkHRK7Z6M6_js.writeVarUint8Array(
          encoderAwarenessState,
          chunkHRK7Z6M6_js.encodeAwarenessUpdate(provider.awareness, [
            provider.doc.clientID
          ])
        );
        websocket.send(chunkHRK7Z6M6_js.toUint8Array(encoderAwarenessState));
      }
    };
    provider.emit("status", [{
      status: "connecting"
    }]);
  }
};
var broadcastMessage = (provider, buf) => {
  const ws = provider.ws;
  if (provider.wsconnected && ws && ws.readyState === ws.OPEN) {
    ws.send(buf);
  }
  if (provider.bcconnected) {
    chunkHRK7Z6M6_js.publish(provider.bcChannel, buf, provider);
  }
};
var WebsocketProvider = class extends chunkHRK7Z6M6_js.ObservableV2 {
  /**
   * @param {string} serverUrl
   * @param {string} roomname
   * @param {Y.Doc} doc
   * @param {object} opts
   * @param {boolean} [opts.connect]
   * @param {awarenessProtocol.Awareness} [opts.awareness]
   * @param {Object<string,string>} [opts.params] specify url parameters
   * @param {Array<string>} [opts.protocols] specify websocket protocols
   * @param {typeof WebSocket} [opts.WebSocketPolyfill] Optionall provide a WebSocket polyfill
   * @param {number} [opts.resyncInterval] Request server state every `resyncInterval` milliseconds
   * @param {number} [opts.maxBackoffTime] Maximum amount of time to wait before trying to reconnect (we try to reconnect using exponential backoff)
   * @param {boolean} [opts.disableBc] Disable cross-tab BroadcastChannel communication
   * @param {(event: CloseEvent, provider: WebsocketProvider) => boolean} [opts.shouldReconnect] Decide whether to reconnect after the server closed the connection. By default, close codes in the 4400-4499 range are permanent - we stop reconnecting and emit a `closed` event. This is never called for connections that were closed locally (e.g. via `provider.disconnect()`).
   */
  constructor(serverUrl, roomname, doc, {
    connect = true,
    awareness = new chunkHRK7Z6M6_js.Awareness(doc),
    params = {},
    protocols = [],
    WebSocketPolyfill = WebSocket,
    resyncInterval = -1,
    maxBackoffTime = 2500,
    disableBc = false,
    shouldReconnect = defaultShouldReconnect
  } = {}) {
    super();
    while (serverUrl[serverUrl.length - 1] === "/") {
      serverUrl = serverUrl.slice(0, serverUrl.length - 1);
    }
    this.serverUrl = serverUrl;
    this.bcChannel = serverUrl + "/" + roomname;
    this.maxBackoffTime = maxBackoffTime;
    this.shouldReconnect = shouldReconnect;
    this.params = params;
    this.protocols = protocols;
    this.roomname = roomname;
    this.doc = doc;
    this._WS = WebSocketPolyfill;
    this.awareness = awareness;
    this.wsconnected = false;
    this.wsconnecting = false;
    this.bcconnected = false;
    this.disableBc = disableBc;
    this.wsUnsuccessfulReconnects = 0;
    this.messageHandlers = messageHandlers.slice();
    this._synced = false;
    this.ws = null;
    this.wsLastMessageReceived = 0;
    this.shouldConnect = connect;
    this._resyncInterval = 0;
    if (resyncInterval > 0) {
      this._resyncInterval = /** @type {any} */
      setInterval(() => {
        if (this.ws && this.ws.readyState === WebSocket.OPEN) {
          const encoder = chunkHRK7Z6M6_js.createEncoder();
          chunkHRK7Z6M6_js.writeVarUint(encoder, messageSync);
          chunkHRK7Z6M6_js.writeSyncStep1(encoder, doc);
          this.ws.send(chunkHRK7Z6M6_js.toUint8Array(encoder));
        }
      }, resyncInterval);
    }
    this._bcSubscriber = (data, origin) => {
      if (origin !== this) {
        const encoder = readMessage(this, new Uint8Array(data), false);
        if (chunkHRK7Z6M6_js.length(encoder) > 1) {
          chunkHRK7Z6M6_js.publish(this.bcChannel, chunkHRK7Z6M6_js.toUint8Array(encoder), this);
        }
      }
    };
    this._updateHandler = (update, origin) => {
      if (origin !== this) {
        const encoder = chunkHRK7Z6M6_js.createEncoder();
        chunkHRK7Z6M6_js.writeVarUint(encoder, messageSync);
        chunkHRK7Z6M6_js.writeUpdate(encoder, update);
        broadcastMessage(this, chunkHRK7Z6M6_js.toUint8Array(encoder));
      }
    };
    this.doc.on("update", this._updateHandler);
    this._awarenessUpdateHandler = ({ added, updated, removed }, _origin) => {
      const changedClients = added.concat(updated).concat(removed);
      const encoder = chunkHRK7Z6M6_js.createEncoder();
      chunkHRK7Z6M6_js.writeVarUint(encoder, messageAwareness);
      chunkHRK7Z6M6_js.writeVarUint8Array(
        encoder,
        chunkHRK7Z6M6_js.encodeAwarenessUpdate(awareness, changedClients)
      );
      broadcastMessage(this, chunkHRK7Z6M6_js.toUint8Array(encoder));
    };
    this._exitHandler = () => {
      chunkHRK7Z6M6_js.removeAwarenessStates(
        this.awareness,
        [doc.clientID],
        "app closed"
      );
    };
    if (chunkHRK7Z6M6_js.isNode && typeof process !== "undefined") {
      process.on("exit", this._exitHandler);
    }
    awareness.on("update", this._awarenessUpdateHandler);
    this._checkInterval = /** @type {any} */
    setInterval(() => {
      if (this.wsconnected && messageReconnectTimeout < chunkHRK7Z6M6_js.getUnixTime() - this.wsLastMessageReceived) {
        closeWebsocketConnection(
          this,
          /** @type {WebSocket} */
          this.ws,
          null
        );
      }
    }, messageReconnectTimeout / 10);
    if (connect) {
      this.connect();
    }
  }
  get url() {
    const encodedParams = encodeQueryParams(this.params);
    return this.serverUrl + "/" + this.roomname + (encodedParams.length === 0 ? "" : "?" + encodedParams);
  }
  /**
   * @type {boolean}
   */
  get synced() {
    return this._synced;
  }
  set synced(state) {
    if (this._synced !== state) {
      this._synced = state;
      if (state) {
        this.wsUnsuccessfulReconnects = 0;
      }
      this.emit("synced", [state]);
      this.emit("sync", [state]);
    }
  }
  destroy() {
    if (this._resyncInterval !== 0) {
      clearInterval(this._resyncInterval);
    }
    clearInterval(this._checkInterval);
    this.disconnect();
    if (chunkHRK7Z6M6_js.isNode && typeof process !== "undefined") {
      process.off("exit", this._exitHandler);
    }
    this.awareness.off("update", this._awarenessUpdateHandler);
    this.doc.off("update", this._updateHandler);
    super.destroy();
  }
  connectBc() {
    if (this.disableBc) {
      return;
    }
    if (!this.bcconnected) {
      chunkHRK7Z6M6_js.subscribe(this.bcChannel, this._bcSubscriber);
      this.bcconnected = true;
    }
    const encoderSync = chunkHRK7Z6M6_js.createEncoder();
    chunkHRK7Z6M6_js.writeVarUint(encoderSync, messageSync);
    chunkHRK7Z6M6_js.writeSyncStep1(encoderSync, this.doc);
    chunkHRK7Z6M6_js.publish(this.bcChannel, chunkHRK7Z6M6_js.toUint8Array(encoderSync), this);
    const encoderState = chunkHRK7Z6M6_js.createEncoder();
    chunkHRK7Z6M6_js.writeVarUint(encoderState, messageSync);
    chunkHRK7Z6M6_js.writeSyncStep2(encoderState, this.doc);
    chunkHRK7Z6M6_js.publish(this.bcChannel, chunkHRK7Z6M6_js.toUint8Array(encoderState), this);
    const encoderAwarenessQuery = chunkHRK7Z6M6_js.createEncoder();
    chunkHRK7Z6M6_js.writeVarUint(encoderAwarenessQuery, messageQueryAwareness);
    chunkHRK7Z6M6_js.publish(
      this.bcChannel,
      chunkHRK7Z6M6_js.toUint8Array(encoderAwarenessQuery),
      this
    );
    const encoderAwarenessState = chunkHRK7Z6M6_js.createEncoder();
    chunkHRK7Z6M6_js.writeVarUint(encoderAwarenessState, messageAwareness);
    chunkHRK7Z6M6_js.writeVarUint8Array(
      encoderAwarenessState,
      chunkHRK7Z6M6_js.encodeAwarenessUpdate(this.awareness, [
        this.doc.clientID
      ])
    );
    chunkHRK7Z6M6_js.publish(
      this.bcChannel,
      chunkHRK7Z6M6_js.toUint8Array(encoderAwarenessState),
      this
    );
  }
  disconnectBc() {
    const encoder = chunkHRK7Z6M6_js.createEncoder();
    chunkHRK7Z6M6_js.writeVarUint(encoder, messageAwareness);
    chunkHRK7Z6M6_js.writeVarUint8Array(
      encoder,
      chunkHRK7Z6M6_js.encodeAwarenessUpdate(this.awareness, [
        this.doc.clientID
      ], /* @__PURE__ */ new Map())
    );
    broadcastMessage(this, chunkHRK7Z6M6_js.toUint8Array(encoder));
    if (this.bcconnected) {
      chunkHRK7Z6M6_js.unsubscribe(this.bcChannel, this._bcSubscriber);
      this.bcconnected = false;
    }
  }
  disconnect() {
    this.shouldConnect = false;
    this.disconnectBc();
    if (this.ws !== null) {
      closeWebsocketConnection(this, this.ws, null);
    }
  }
  connect() {
    this.shouldConnect = true;
    if (!this.wsconnected && this.ws === null) {
      setupWS(this);
      this.connectBc();
    }
  }
};

exports.WebsocketProvider = WebsocketProvider;
exports.messageAuth = messageAuth;
exports.messageAwareness = messageAwareness;
exports.messageQueryAwareness = messageQueryAwareness;
exports.messageSync = messageSync;
