import { isPaneHandshake, bridgeRequest, dispatchAddInRequest, HOST_NAMES } from './chunk-S6CZSDGM.js';
import { ADD_IN_RUNTIME_CHANGED } from './chunk-N5B4LMLZ.js';
import { defineTaskPane } from './chunk-MWREP5AP.js';
import './chunk-LC3J4FK3.js';
import './chunk-BLDJNF5J.js';
import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { nothing, html } from 'lit';

// src/ribbon/add-in-pane-resize.ts
var AddInPaneWidth = class {
  constructor(host, update) {
    this.host = host;
    this.update = update;
  }
  host;
  update;
  value = 320;
  min = 180;
  max = 640;
  #drag;
  layout() {
    let available = this.host.parentElement?.clientWidth;
    available && (this.max = Math.min(
      640,
      available - Math.min(320, Math.floor(available / 2))
    ), this.min = Math.min(180, this.max)), this.resize(this.value);
  }
  resize(width) {
    this.value = Math.min(this.max, Math.max(this.min, Math.round(width))), this.host.style.setProperty("--add-in-pane-width", `${this.value}px`), this.update();
  }
  direction() {
    return this.host.ownerDocument.defaultView?.getComputedStyle(this.host).direction === "rtl" ? 1 : -1;
  }
  key = (event) => {
    let direction = this.direction(), value = event.key === "Home" ? this.min : event.key === "End" ? this.max : event.key === "ArrowLeft" ? this.value - 16 * direction : event.key === "ArrowRight" ? this.value + 16 * direction : void 0;
    value !== void 0 && (event.preventDefault(), event.stopPropagation(), this.resize(value));
  };
  press = (event) => {
    event.button !== 0 || !(event.currentTarget instanceof HTMLElement) || (event.currentTarget.focus(), event.currentTarget.setPointerCapture(event.pointerId), this.#drag = { width: this.value, start: event.clientX, direction: this.direction() });
  };
  move = (event) => {
    let drag = this.#drag;
    drag && this.resize(drag.width + (event.clientX - drag.start) * drag.direction);
  };
  release = () => {
    this.#drag = void 0;
  };
};

// raw-css:src/ribbon/add-in-pane.css?raw
var add_in_pane_default = `:host {
	display: flex;
	order: 2;
	flex: 0 0 var(--add-in-pane-width, 320px);
	min-inline-size: 0;
	min-block-size: 0;
	box-sizing: border-box;
}
.resize {
	flex: 0 0 8px;
	border-inline-end: 1px solid var(--office-border);
	cursor: col-resize;
	touch-action: none;
	background: var(--office-background);
}
.resize:hover,
.resize:focus-visible {
	background: var(--office-accent);
}
.resize:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
office-ui-task-pane {
	flex: 1;
}
office-ui-task-pane::part(body) {
	display: flex;
	flex-direction: column;
	padding: 0;
}
[role='status'] {
	padding-inline: var(--office-space-3);
}
iframe {
	flex: 1;
	width: 100%;
	min-height: 0;
	border: 0;
}
`;

// src/ribbon/add-in-pane.ts
var OfficeUiAddInPane = class extends OfficeElement {
  static styles = controlStyles(add_in_pane_default);
  #options;
  #frame;
  #status = "";
  #width = new AddInPaneWidth(this, () => this.requestUpdate());
  #sizeObserver;
  #stop;
  show(options) {
    this.#options = options;
    let window = this.ownerDocument.defaultView;
    if (!window) return;
    let dock = this.parentElement;
    dock && window.ResizeObserver && (this.#sizeObserver = new window.ResizeObserver(() => this.#width.layout()), this.#sizeObserver.observe(dock)), this.#width.layout();
    let frame = this.ownerDocument.createElement("iframe");
    frame.title = options.name, frame.setAttribute("sandbox", "allow-scripts"), frame.setAttribute(
      "allow",
      "camera 'none'; microphone 'none'; geolocation 'none'; clipboard-read 'none'; clipboard-write 'none'; payment 'none'; usb 'none'"
    ), frame.referrerPolicy = "no-referrer", frame.setAttribute("credentialless", ""), frame.hidden = true;
    let port, loaded = false, calls = 0, lastId = 0, detach = () => window.removeEventListener("message", connect), timer = window.setTimeout(() => {
      detach(), frame.remove(), this.#status = options.t("The add-in did not connect to this editor."), this.requestUpdate();
    }, 1e4), connect = (event) => {
      if (!options.active() || !isPaneHandshake(event, frame.contentWindow) || (port = event.ports[0], !port)) return;
      detach(), window.clearTimeout(timer);
      let channel = port;
      channel.onmessage = (message) => {
        let request = bridgeRequest(message.data);
        if (!request || request.id <= lastId || !this.isConnected) return;
        lastId = request.id;
        let result;
        try {
          result = options.active() ? ++calls <= 256 ? dispatchAddInRequest(request, options.permissions, options.selection) : { error: "This task pane reached its request limit. Reopen it to continue." } : { error: "This add-in no longer has permission to run." };
        } catch {
          result = { error: "The editor could not handle this selection request." };
        }
        channel.postMessage({ id: request.id, ...result }), calls > 256 && channel.close();
      }, channel.postMessage({
        kind: "ready",
        host: HOST_NAMES[options.product],
        hasSelection: !!options.selection
      }), frame.hidden = false, this.#status = "", this.requestUpdate();
    }, revoke = () => {
      options.active() || (this.remove(), options.restoreFocus());
    };
    for (let scope of options.scopes) scope.addEventListener(ADD_IN_RUNTIME_CHANGED, revoke);
    this.#stop = () => {
      detach();
      for (let scope of options.scopes) scope.removeEventListener(ADD_IN_RUNTIME_CHANGED, revoke);
      window.clearTimeout(timer), port?.close(), frame.remove();
    }, frame.addEventListener("load", () => {
      loaded && (this.#stop?.(), this.#stop = void 0, this.#status = options.t("The add-in navigated away and was disconnected."), this.requestUpdate()), loaded = true;
    }), window.addEventListener("message", connect), this.#status = options.t("Loading add-ins\u2026"), frame.src = options.url.href, this.#frame = frame, this.requestUpdate();
  }
  connectedCallback() {
    super.connectedCallback(), this.#options && !this.#stop && this.remove();
  }
  disconnectedCallback() {
    this.#sizeObserver?.disconnect(), this.#stop?.(), this.#stop = void 0, super.disconnectedCallback();
  }
  render() {
    let options = this.#options;
    if (!options) return nothing;
    let close = () => {
      this.remove(), options.restoreFocus();
    }, width = this.#width;
    return html`<div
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
}, define = definer("office-ui-add-in-pane", () => OfficeUiAddInPane, [defineTaskPane]);
function openAddInPane(host, options) {
  define(host.ownerDocument.defaultView?.customElements), host.querySelector("office-ui-add-in-pane")?.remove();
  let dock = host.querySelector('[data-office-add-in-dock], [data-pptx-chrome="body"]') ?? host, pane = host.ownerDocument.createElement("office-ui-add-in-pane");
  !("show" in pane) || typeof pane.show != "function" || (pane.dataset.addInId = options.id, dock.append(pane), pane.show(options), pane.shadowRoot?.querySelector("office-ui-task-pane")?.focusHeading());
}

export { openAddInPane };
