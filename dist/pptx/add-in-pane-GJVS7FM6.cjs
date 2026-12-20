'use strict';

var chunkAKYE7XND_cjs = require('./chunk-AKYE7XND.cjs');
var chunkHYGD5VKD_cjs = require('./chunk-HYGD5VKD.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
var lit = require('lit');

// src/ribbon/add-in-protocol.ts
var ADD_IN_PROTOCOL = "ooxml-office-add-in:1";
var ADD_IN_TEXT_LIMIT = 32768;
var ADD_IN_TIMEOUT = 1e4;
var HOST_NAMES = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };
var READ = /* @__PURE__ */ new Set(["Document.Read.User", "Document.ReadAll.User", "Document.ReadWrite.User"]);
var WRITE = /* @__PURE__ */ new Set(["Document.Write.User", "Document.ReadWrite.User"]);
function bridgeRequest(value) {
  if (!value || typeof value !== "object" || !("id" in value) || typeof value.id !== "number" || !Number.isSafeInteger(value.id) || value.id < 1 || !("method" in value) || typeof value.method !== "string" || value.method.length > 64)
    return;
  const id = value.id;
  const method = value.method;
  if (method === "setSelectedDataAsync") {
    if (!("value" in value) || typeof value.value !== "string" || value.value.length > ADD_IN_TEXT_LIMIT)
      return;
    return { id, method, value: value.value };
  }
  if (!("value" in value)) return { id, method };
}
function dispatchAddInRequest(request, permissions, selection) {
  switch (request.method) {
    case "getSelectedDataAsync": {
      if (!permissions.some((permission) => READ.has(permission)))
        return { error: "This add-in has no permission to read the selection." };
      const value = selection?.readText();
      return value !== void 0 && value.length <= ADD_IN_TEXT_LIMIT ? { value } : { error: "Text selection is unavailable or exceeds the size limit." };
    }
    case "setSelectedDataAsync":
      if (!permissions.some((permission) => WRITE.has(permission)))
        return { error: "This add-in has no permission to change the selection." };
      return request.value !== void 0 && selection?.writeText(request.value) ? { value: null } : { error: "The current selection cannot be edited as text." };
    default:
      return { error: "This Office.js operation is unsupported." };
  }
}
function isPaneHandshake(event, source) {
  const data = event.data;
  return !!source && event.source === source && event.origin === "null" && event.ports.length === 1 && !!data && typeof data === "object" && "protocol" in data && data.protocol === ADD_IN_PROTOCOL && "kind" in data && data.kind === "connect";
}

// src/ribbon/add-in-pane-resize.ts
var defaultWidth = 320;
var minimumWidth = 180;
var maximumWidth = 640;
var keyStep = 16;
var AddInPaneWidth = class {
  constructor(host, update) {
    this.host = host;
    this.update = update;
  }
  host;
  update;
  value = defaultWidth;
  min = minimumWidth;
  max = maximumWidth;
  #drag;
  layout() {
    const available = this.host.parentElement?.clientWidth;
    if (available) {
      this.max = Math.min(
        maximumWidth,
        available - Math.min(defaultWidth, Math.floor(available / 2))
      );
      this.min = Math.min(minimumWidth, this.max);
    }
    this.resize(this.value);
  }
  resize(width) {
    this.value = Math.min(this.max, Math.max(this.min, Math.round(width)));
    this.host.style.setProperty("--add-in-pane-width", `${this.value}px`);
    this.update();
  }
  direction() {
    return this.host.ownerDocument.defaultView?.getComputedStyle(this.host).direction === "rtl" ? 1 : -1;
  }
  key = (event) => {
    const direction = this.direction();
    const value = event.key === "Home" ? this.min : event.key === "End" ? this.max : event.key === "ArrowLeft" ? this.value - keyStep * direction : event.key === "ArrowRight" ? this.value + keyStep * direction : void 0;
    if (value === void 0) return;
    event.preventDefault();
    event.stopPropagation();
    this.resize(value);
  };
  press = (event) => {
    if (event.button !== 0 || !(event.currentTarget instanceof HTMLElement)) return;
    event.currentTarget.focus();
    event.currentTarget.setPointerCapture(event.pointerId);
    this.#drag = { width: this.value, start: event.clientX, direction: this.direction() };
  };
  move = (event) => {
    const drag = this.#drag;
    if (drag) this.resize(drag.width + (event.clientX - drag.start) * drag.direction);
  };
  release = () => {
    this.#drag = void 0;
  };
};

// raw-css:src/ribbon/add-in-pane.css?raw
var add_in_pane_default = ":host {\n	display: flex;\n	order: 2;\n	flex: 0 0 var(--add-in-pane-width, 320px);\n	min-inline-size: 0;\n	min-block-size: 0;\n	box-sizing: border-box;\n}\n.resize {\n	flex: 0 0 8px;\n	border-inline-end: 1px solid var(--office-border);\n	cursor: col-resize;\n	touch-action: none;\n	background: var(--office-background);\n}\n.resize:hover,\n.resize:focus-visible {\n	background: var(--office-accent);\n}\n.resize:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\noffice-ui-task-pane {\n	flex: 1;\n}\noffice-ui-task-pane::part(body) {\n	display: flex;\n	flex-direction: column;\n	padding: 0;\n}\n[role='status'] {\n	padding-inline: var(--office-space-3);\n}\niframe {\n	flex: 1;\n	width: 100%;\n	min-height: 0;\n	border: 0;\n}\n";

// src/ribbon/add-in-pane.ts
var OfficeUiAddInPane = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(add_in_pane_default);
  #options;
  #frame;
  #status = "";
  #width = new AddInPaneWidth(this, () => this.requestUpdate());
  #sizeObserver;
  #stop;
  show(options) {
    this.#options = options;
    const window = this.ownerDocument.defaultView;
    if (!window) return;
    const dock = this.parentElement;
    if (dock && window.ResizeObserver) {
      this.#sizeObserver = new window.ResizeObserver(() => this.#width.layout());
      this.#sizeObserver.observe(dock);
    }
    this.#width.layout();
    const frame = this.ownerDocument.createElement("iframe");
    frame.title = options.name;
    frame.setAttribute("sandbox", "allow-scripts");
    frame.setAttribute(
      "allow",
      "camera 'none'; microphone 'none'; geolocation 'none'; clipboard-read 'none'; clipboard-write 'none'; payment 'none'; usb 'none'"
    );
    frame.referrerPolicy = "no-referrer";
    frame.setAttribute("credentialless", "");
    frame.hidden = true;
    let port;
    let loaded = false;
    let calls = 0;
    let lastId = 0;
    const detach = () => window.removeEventListener("message", connect);
    const timer = window.setTimeout(() => {
      detach();
      frame.remove();
      this.#status = options.t("The add-in did not connect to this editor.");
      this.requestUpdate();
    }, ADD_IN_TIMEOUT);
    const connect = (event) => {
      if (!options.active() || !isPaneHandshake(event, frame.contentWindow)) return;
      port = event.ports[0];
      if (!port) return;
      detach();
      window.clearTimeout(timer);
      const channel = port;
      channel.onmessage = (message) => {
        const request = bridgeRequest(message.data);
        if (!request || request.id <= lastId || !this.isConnected) return;
        lastId = request.id;
        let result;
        try {
          result = !options.active() ? { error: "This add-in no longer has permission to run." } : ++calls <= 256 ? dispatchAddInRequest(request, options.permissions, options.selection) : { error: "This task pane reached its request limit. Reopen it to continue." };
        } catch {
          result = { error: "The editor could not handle this selection request." };
        }
        channel.postMessage({ id: request.id, ...result });
        if (calls > 256) channel.close();
      };
      channel.postMessage({
        kind: "ready",
        host: HOST_NAMES[options.product],
        hasSelection: Boolean(options.selection)
      });
      frame.hidden = false;
      this.#status = "";
      this.requestUpdate();
    };
    const revoke = () => {
      if (options.active()) return;
      this.remove();
      options.restoreFocus();
    };
    for (const scope of options.scopes) scope.addEventListener(chunkAKYE7XND_cjs.ADD_IN_RUNTIME_CHANGED, revoke);
    this.#stop = () => {
      detach();
      for (const scope of options.scopes) scope.removeEventListener(chunkAKYE7XND_cjs.ADD_IN_RUNTIME_CHANGED, revoke);
      window.clearTimeout(timer);
      port?.close();
      frame.remove();
    };
    frame.addEventListener("load", () => {
      if (loaded) {
        this.#stop?.();
        this.#stop = void 0;
        this.#status = options.t("The add-in navigated away and was disconnected.");
        this.requestUpdate();
      }
      loaded = true;
    });
    window.addEventListener("message", connect);
    this.#status = options.t("Loading add-ins\u2026");
    frame.src = options.url.href;
    this.#frame = frame;
    this.requestUpdate();
  }
  connectedCallback() {
    super.connectedCallback();
    if (this.#options && !this.#stop) this.remove();
  }
  disconnectedCallback() {
    this.#sizeObserver?.disconnect();
    this.#stop?.();
    this.#stop = void 0;
    super.disconnectedCallback();
  }
  render() {
    const options = this.#options;
    if (!options) return lit.nothing;
    const close = () => {
      this.remove();
      options.restoreFocus();
    };
    const width = this.#width;
    return lit.html`<div
				class="resize"
				role="separator"
				tabindex="0"
				aria-label=${options.t("Resize add-in pane")}
				aria-controls="add-in-content"
				aria-orientation="vertical"
				aria-valuemin=${width.min}
				aria-valuemax=${width.max}
				aria-valuenow=${width.value}
				@keydown=${width.key}
				@pointerdown=${width.press}
				@pointermove=${width.move}
				@lostpointercapture=${width.release}
			></div
			><office-ui-task-pane
				id="add-in-content"
				.label=${options.name}
				.closeLabel=${options.t("Close")}
				@office-pane-close=${close}
			>
				<p role="status" ?hidden=${!this.#status}>${this.#status}</p>
				${this.#frame}
			</office-ui-task-pane>`;
  }
};
var define = chunkTZF262D7_cjs.definer("office-ui-add-in-pane", () => OfficeUiAddInPane, [chunkHYGD5VKD_cjs.defineTaskPane]);
function openAddInPane(host, options) {
  define(host.ownerDocument.defaultView?.customElements);
  host.querySelector("office-ui-add-in-pane")?.remove();
  const dock = host.querySelector('[data-office-add-in-dock], [data-pptx-chrome="body"]') ?? host;
  const pane = host.ownerDocument.createElement("office-ui-add-in-pane");
  if (!("show" in pane) || typeof pane.show !== "function") return;
  pane.dataset.addInId = options.id;
  dock.append(pane);
  pane.show(options);
  pane.shadowRoot?.querySelector("office-ui-task-pane")?.focusHeading();
}

exports.openAddInPane = openAddInPane;
