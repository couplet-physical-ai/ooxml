import { modalActiveElement, modalFocusableElements } from './chunk-CNLG6MPB.js';
import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import { html, nothing } from 'lit';

// raw-css:src/dialog/message-dialog.css?raw
var message_dialog_default = `/* The box is a native modal <dialog>, so it enters the top layer and sits above any other modal
   dialog on the page. The host's own overlay only stands in where showModal is unavailable. */
:host {
	position: fixed;
	inset: 0;
	z-index: calc(var(--office-z-popover) + 200);
	display: flex;
	align-items: center;
	justify-content: center;
	background: var(--office-overlay);
}
:host([data-modal]) {
	position: static;
	display: contents;
	background: none;
}
:host([hidden]) {
	display: none !important;
}
dialog.box {
	box-sizing: border-box;
	width: min(calc(100vw - 2 * var(--office-space-4)), 26rem);
	max-width: none;
	max-height: var(--office-dialog-max-height);
	margin: auto;
	padding: 0;
	overflow: auto;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-lg);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow-lg);
	font-family: var(--office-font);
	font-size: var(--office-font-size);
}
dialog.box:not([open]) {
	display: none;
}
:host(:not([data-modal])) dialog.box {
	position: relative;
	inset: auto;
}
dialog.box::backdrop {
	background: var(--office-overlay);
}
dialog.box:focus {
	outline: none;
}
.content {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-3);
	padding: var(--office-space-5);
}
h2 {
	margin: 0;
	font-size: var(--office-font-size-lg);
	font-weight: 600;
}
.message {
	margin: 0;
	overflow: auto;
	white-space: pre-wrap;
	overflow-wrap: anywhere;
}
label {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
}
input {
	box-sizing: border-box;
	width: 100%;
	min-height: var(--office-control-height-lg);
	padding: var(--office-space-1) var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-background);
	color: var(--office-foreground);
	font: inherit;
}
input:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.actions {
	display: flex;
	flex-wrap: wrap;
	justify-content: flex-end;
	gap: var(--office-space-2);
}
button {
	box-sizing: border-box;
	min-width: var(--office-dialog-button-min-width);
	min-height: var(--office-control-height-lg);
	padding: var(--office-space-1-5) var(--office-space-3-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: 500 var(--office-font-size) / 1.2 var(--office-font);
	cursor: pointer;
	touch-action: manipulation;
}
button:hover {
	background: var(--office-selected);
}
button.primary {
	border-color: var(--office-accent);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
button.danger {
	border-color: var(--office-danger);
	background: var(--office-danger);
	color: var(--office-danger-foreground);
}
button.primary:hover,
button.danger:hover {
	opacity: 0.9;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (pointer: coarse), (max-width: 767px) {
	button {
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	dialog.box {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	dialog.box::backdrop {
		background: transparent;
	}
	button,
	button.primary,
	button.danger {
		border-color: ButtonText;
		background: ButtonFace;
		color: ButtonText;
	}
	button:hover {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// src/dialog/message-dialog.ts
var nextId = 0, OfficeUiMessageDialog = class extends OfficeElement {
  static resultEvent = "office-message-dialog-result";
  static styles = controlStyles(message_dialog_default);
  static properties = {
    kind: { type: String },
    tone: { type: String },
    heading: { type: String },
    message: { type: String },
    confirmLabel: { type: String, attribute: "confirm-label" },
    cancelLabel: { type: String, attribute: "cancel-label" },
    inputLabel: { type: String, attribute: "input-label" },
    passwordPrompt: { type: Boolean, attribute: false },
    value: { type: String },
    placeholder: { type: String }
  };
  settled = false;
  returnFocus = null;
  uid = `office-message-${++nextId}`;
  constructor() {
    super(), this.kind = "confirm", this.tone = "default", this.heading = "", this.message = "", this.confirmLabel = "OK", this.cancelLabel = "Cancel", this.inputLabel = "", this.passwordPrompt = false, this.value = "", this.placeholder = "", this.addEventListener("keydown", (event) => this.onKey(event));
  }
  connectedCallback() {
    let active2 = modalActiveElement(this.ownerDocument);
    this.returnFocus = active2 instanceof HTMLElement && active2 !== this.ownerDocument.body ? active2 : null, super.connectedCallback(), this.settled = false, queueMicrotask(() => {
      this.isConnected && this.focusInitial();
    });
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.finish(false);
    let target = this.returnFocus;
    this.returnFocus = null, target?.isConnected && target.focus?.();
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  /**
   * Show the box as a native modal `<dialog>`: it enters the top layer, so it sits above (and
   * takes over from) any other modal dialog the page has open, and the rest of the page goes
   * inert. Where `showModal` is missing the host's fixed overlay styling stands in.
   */
  openModal() {
    let box = this.renderRoot.querySelector("dialog.box");
    if (!(!box || box.open))
      try {
        box.showModal(), this.setAttribute("data-modal", "");
      } catch {
        box.setAttribute("open", ""), this.removeAttribute("data-modal");
      }
  }
  /** The control that takes focus when the dialog opens. */
  initialFocus() {
    return this.kind === "prompt" ? this.input : this.renderRoot.querySelector(
      this.tone === "danger" && this.kind === "confirm" ? ".cancel" : ".confirm"
    );
  }
  focusInitial() {
    this.ensureRendered(), this.openModal();
    let box = this.renderRoot.querySelector(".box");
    (this.initialFocus() ?? box)?.focus(), this.kind === "prompt" && this.input?.select();
  }
  /** A masked prompt returns its answer directly to the waiting caller.
   * Neither a public value property nor an event transports the password. */
  takePassword() {
    let input = this.input;
    if (!this.passwordPrompt || input?.type !== "password") return "";
    let answer = input.value;
    return input.value = "", answer;
  }
  /** The result event's detail; a subclass adds its own fields. */
  resultDetail(confirmed) {
    let value = confirmed && this.kind === "prompt" && !this.passwordPrompt ? this.input?.value ?? this.value : "";
    return { confirmed, value };
  }
  /** Emit the result once; later calls (a second click, removal after a click) do nothing. */
  finish(confirmed) {
    if (this.settled) return;
    this.settled = true;
    let { resultEvent } = this.constructor;
    this.fire(resultEvent, this.resultDetail(confirmed));
  }
  /** Escape, the native `cancel` and a press on the dim area outside the box: cancels. */
  dismiss(_reason) {
    this.finish(false);
  }
  /** Enter outside a button: confirms. */
  accept() {
    this.finish(true);
  }
  onKey(event) {
    if (event.key === "Escape")
      event.preventDefault(), event.stopPropagation(), this.dismiss("escape");
    else if (event.key === "Enter" && !event.isComposing) {
      if (event.composedPath()[0] instanceof HTMLButtonElement) return;
      event.preventDefault(), event.stopPropagation(), this.accept();
    } else if (event.key === "Tab") {
      let box = this.renderRoot.querySelector(".box");
      if (!box) return;
      let items = modalFocusableElements(box), current = modalActiveElement(this.ownerDocument), at = items.findIndex((item) => item === current), last = items.length - 1;
      (at < 0 || !event.shiftKey && at === last || event.shiftKey && at === 0) && (event.preventDefault(), items[at < 0 || !event.shiftKey ? 0 : last]?.focus());
    }
  }
  render() {
    let title = `${this.uid}-title`, body = `${this.uid}-body`;
    return html`
			<dialog
				class="box"
				role="alertdialog"
				aria-modal="true"
				aria-labelledby=${title}
				aria-describedby=${body}
				tabindex="-1"
				@click=${(event) => {
      event.target === event.currentTarget && this.dismiss("backdrop");
    }}
				@cancel=${(event) => {
      event.preventDefault(), this.dismiss("escape");
    }}
			>
				<div class="content">${this.renderContent(title, body)}</div>
			</dialog>
		`;
  }
  /** The box's content: heading, message, the prompt's field and the buttons. */
  renderContent(title, body) {
    let confirmClass = this.tone === "danger" ? "confirm danger" : "confirm primary", confirm = html`<button
			class=${confirmClass}
			type="button"
			@click=${() => this.finish(true)}
			>${this.confirmLabel}</button
		>`;
    return html`<h2 id=${title}>${this.heading}</h2>
			<p class="message" id=${body}>${this.message}</p>
			${this.kind === "prompt" ? html`<label
							>${this.inputLabel ? html`<span>${this.inputLabel}</span>` : nothing}<input
								type=${this.passwordPrompt ? "password" : "text"}
								.value=${this.value}
								placeholder=${this.placeholder}
								aria-label=${this.inputLabel || this.heading}
								aria-describedby=${body}
								autocomplete="off"
						/></label>` : nothing}
			<div class="actions">
				${this.confirmFirst ? confirm : nothing}${this.kind === "alert" ? nothing : html`<button class="cancel" type="button" @click=${() => this.finish(false)}
								>${this.cancelLabel}</button
							>`}${this.confirmFirst ? nothing : confirm}
			</div>`;
  }
  /**
   * Whether the confirm button comes before Cancel (in reading and Tab order), as in Windows
   * dialogs (`OK`, `Cancel`). The shared dialogs put Cancel first.
   */
  get confirmFirst() {
    return false;
  }
}, defineMessageDialog = definer("office-ui-message-dialog", () => OfficeUiMessageDialog);

// src/dialog/message-dialogs.ts
var queue = [], active = false;
function mountPoint(host) {
  let doc = typeof document > "u" ? void 0 : document;
  if (!host) return doc?.body ?? null;
  if (host instanceof ShadowRoot) return host;
  if (host instanceof Document) return host.body;
  if (host instanceof Element) {
    if (host.shadowRoot) return host.shadowRoot;
    let themed = host.closest("[data-office-theme]");
    if (themed) return themed.shadowRoot ?? themed;
    let root = host.getRootNode();
    return root instanceof ShadowRoot ? root : host.ownerDocument.body ?? null;
  }
  return doc?.body ?? null;
}
function createDialog(parent, tag) {
  let doc = parent.ownerDocument ?? (parent instanceof Document ? parent : null), registered = doc?.defaultView?.customElements?.get(tag), dialog = doc?.createElement(tag) ?? null;
  return !dialog || !registered || !(dialog instanceof registered) ? null : dialog;
}
function show(request, settle) {
  if (request.signal?.aborted) return settle(request.fallback);
  let parent = mountPoint(request.host);
  if (!parent) return settle(request.fallback);
  request.define();
  let dialog = createDialog(parent, request.tag);
  if (!dialog) return settle(request.fallback);
  request.configure(dialog);
  let { resultEvent } = dialog.constructor, close = (value) => {
    dialog.removeEventListener(resultEvent, onResult), request.signal?.removeEventListener("abort", onAbort), dialog.remove(), settle(value);
  }, onAbort = () => close(request.fallback), onResult = (event) => {
    event.stopPropagation();
    let detail = event.detail;
    close(request.result(detail));
  };
  dialog.addEventListener(resultEvent, onResult), request.signal?.addEventListener("abort", onAbort, { once: true }), parent.appendChild(dialog);
}
function next() {
  if (active) return;
  let pending = queue.shift();
  if (!pending) return;
  active = true;
  let settled = false;
  pending.run(() => {
    settled || (settled = true, active = false, next());
  });
}
function queueMessageDialog(request) {
  return new Promise((resolve) => {
    queue.push({
      run: (done) => {
        let answered = false, settle = (value) => {
          answered || (answered = true, resolve(value), done());
        };
        try {
          show(request, settle);
        } catch {
          settle(request.fallback);
        }
      }
    }), next();
  });
}
function ask(kind, options) {
  let masked;
  return queueMessageDialog({
    tag: "office-ui-message-dialog",
    define: defineMessageDialog,
    host: options.host,
    ...options.signal ? { signal: options.signal } : {},
    fallback: { confirmed: false, value: "" },
    result: (detail) => {
      if (!masked) return detail;
      let value = masked.takePassword();
      return { confirmed: detail.confirmed, value: detail.confirmed ? value : "" };
    },
    configure: (element) => {
      let dialog = element;
      if (kind === "prompt" && options.password) {
        if (typeof dialog.takePassword != "function")
          throw new Error("Masked prompts are unavailable.");
        masked = dialog, dialog.passwordPrompt = true;
      }
      dialog.kind = kind, dialog.tone = options.tone ?? "default", dialog.heading = options.title, dialog.message = options.message, options.confirmLabel && (dialog.confirmLabel = options.confirmLabel), options.cancelLabel && (dialog.cancelLabel = options.cancelLabel), options.label && (dialog.inputLabel = options.label), dialog.value = masked ? "" : options.defaultValue ?? "", dialog.placeholder = options.placeholder ?? "";
    }
  });
}
async function confirmDialog(options) {
  return (await ask("confirm", options)).confirmed;
}
async function promptDialog(options) {
  let result = await ask("prompt", options);
  return result.confirmed ? result.value : null;
}
async function alertDialog(options) {
  await ask("alert", options);
}

export { OfficeUiMessageDialog, alertDialog, confirmDialog, defineMessageDialog, promptDialog, queueMessageDialog };
