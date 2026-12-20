import { defineCommentsPane } from './chunk-TZ2VVY2T.js';
import { defineChartDataSheet } from './chunk-2TCULM42.js';
import { defineGallery, defineChartPicker } from './chunk-CKDVQ2AH.js';
import { EMPTY_MENU_STATE, typeAheadIndex, clampFlyoutPosition, nextEnabledIndex } from './chunk-U4YVPWTS.js';
import { defineCheckbox, range_control_default, rangeControl, defineRadio, defineChartFormatPane } from './chunk-3XKF7JBA.js';
import { showInTopLayer, placePopover, hideFromTopLayer } from './chunk-QHBIZZ3I.js';
import { defineDialogFooter } from './chunk-4INH5I6K.js';
import { loadFontFace, announceFontSetChange } from './chunk-XGNGEFUC.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';
import { defineTaskPane } from './chunk-MWREP5AP.js';
import { defineSwitch, defineMenuItem, defineMenuButton } from './chunk-CTSB7KYE.js';
import { defineMessageDialog } from './chunk-UBTDBINW.js';
import { modalActiveElement } from './chunk-CNLG6MPB.js';
import { glyph } from './chunk-LC3J4FK3.js';
import { composedWithin } from './chunk-5M7LW5LN.js';
import { getIcon, registerIcon } from './chunk-BLDJNF5J.js';
import { initialsOf } from './chunk-442Y4HNT.js';
import { OfficeElement, controlStyles, definer, flag, present, triState, emit } from './chunk-RC3W3CDI.js';
import { tok, OFFICE_TOKENS } from './chunk-O2P4IQXC.js';
import { html, nothing, LitElement } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import { repeat } from 'lit/directives/repeat.js';
import { signatureStringsFor, signatureStateText, interpolate } from 'ooxml-core/i18n';
import { signature } from 'ooxml-core/opc';
import { OFFICE_STANDARD_COLORS, normalizePaletteHex, buildThemePalette, hslToRgb, toHex, hexToRgbChannels, rgbToHsl } from 'ooxml-core/color';
import { unsafeStatic, html as html$1 } from 'lit/static-html.js';
import { live } from 'lit/directives/live.js';
import { keyed } from 'lit/directives/keyed.js';
import { styleMap } from 'lit/directives/style-map.js';
import { parseOfficeSymbolCode, officeSymbolFontGlyphs, OFFICE_SYMBOL_FONTS } from 'ooxml-core/text';
export { parseOfficeSymbolCode } from 'ooxml-core/text';
import { COLLABORATION_OFF_STATE, suggestRoomId, joinShareOptions, startShareOptions, shareInvitation, isValidRoomId, readShareInvitation } from 'ooxml-core/collab/light';

// raw-css:src/notices/toasts.css?raw
var toasts_default = `:host {
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	overflow-y: auto;
	max-height: 70%;
	pointer-events: none;
}
:host([hidden]) {
	display: none !important;
}
[hidden] {
	display: none !important;
}
svg {
	flex: none;
	width: var(--office-icon-size);
	height: var(--office-icon-size);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
.header,
.toast,
.overflow {
	pointer-events: auto;
}
.header {
	display: flex;
	align-items: center;
	justify-content: space-between;
	padding: 0 var(--office-space-1);
	color: var(--office-muted-foreground);
	font: 600 var(--office-font-size-xs)/1.4 var(--office-font);
}
.toast {
	box-sizing: border-box;
	display: flex;
	flex-wrap: wrap;
	align-items: flex-start;
	gap: var(--office-space-2);
	padding: var(--office-space-2) var(--office-space-2-5);
	margin-top: var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-popover);
	color: var(--office-foreground);
	box-shadow: var(--office-shadow-lg);
	font: var(--office-font-size-sm)/1.4 var(--office-font);
}
.toast svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	margin-top: var(--office-space-px);
}
.toast[data-severity='warning'] svg {
	color: var(--office-warning);
}
.toast[data-severity='info'] svg {
	color: var(--office-info);
}
.message {
	flex: 1;
	min-width: 0;
	margin: 0;
	overflow-wrap: anywhere;
}
/* Under the message, on its own row. */
details {
	flex-basis: 100%;
	min-width: 0;
	margin: 0 0 0 calc(var(--office-icon-size-md) + var(--office-space-2));
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
summary {
	cursor: pointer;
	color: var(--office-foreground);
}
summary:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
details ul {
	max-height: 12em;
	overflow-y: auto;
	margin: var(--office-space-1) 0 0;
	padding-inline-start: var(--office-space-4);
}
.overflow {
	margin: var(--office-space-2) 0 0;
	text-align: center;
	color: var(--office-muted-foreground);
	font: var(--office-font-size-xs) var(--office-font);
}
button {
	box-sizing: border-box;
	flex: none;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	min-width: var(--office-control-height);
	min-height: var(--office-control-height);
	padding: var(--office-space-0) var(--office-space-1);
	border: 0;
	border-radius: var(--office-radius);
	background: transparent;
	color: var(--office-muted-foreground);
	font: inherit;
	cursor: pointer;
	touch-action: manipulation;
}
button:hover {
	background: var(--office-surface);
	color: var(--office-foreground);
}
.dismiss-all {
	font-weight: 500;
	text-decoration: underline;
	text-underline-offset: var(--office-space-0);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
@media (pointer: coarse) {
	button {
		min-width: var(--office-target-size-touch);
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.toast {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	.toast svg,
	button {
		color: ButtonText;
	}
	button:hover {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/notices/toasts.ts
var OFFICE_TOAST_VISIBLE_LIMIT = 5, OfficeUiToasts = class extends OfficeElement {
  static requestEvent = "office-toasts-request";
  static testIdPrefix = "office-toast";
  static styles = controlStyles(toasts_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { toasts: [] };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value, this.requestUpdate("state");
  }
  willUpdate(_changed) {
    let { testIdPrefix } = this.constructor;
    this.setAttribute("data-testid", `${testIdPrefix}s`), this.toggleAttribute("hidden", this.model.toasts.length === 0);
  }
  render() {
    let { requestEvent, testIdPrefix: p } = this.constructor, s = this.model, visible2 = s.toasts.slice(0, OFFICE_TOAST_VISIBLE_LIMIT), hiddenCount = (s.overflowCount ?? 0) + s.toasts.length - visible2.length, labels = s.labels ?? {};
    return html`
			<div>
				<div class="header">
					<span>${labels.title ?? "Compatibility"}</span>
					<button
						type="button"
						class="dismiss-all"
						data-testid="${p}s-dismiss-all"
						@click=${() => this.fire(requestEvent, { id: "dismissAll" })}
						>${labels.dismissAll ?? "Dismiss all"}</button
					>
				</div>
				${visible2.map(
      (toast) => html`<div
							class="toast"
							role="status"
							data-testid=${p}
							data-code=${ifDefined(toast.code)}
							data-severity=${toast.severity}
						>
							${glyph(toast.severity === "warning" ? "warning" : "info", "icon")}
							<p class="message">${toast.message}</p>
							<button
								type="button"
								data-testid="${p}-dismiss"
								aria-label=${labels.dismiss ?? "Dismiss"}
								@click=${() => this.fire(requestEvent, { id: "dismiss", toastId: toast.id })}
								>${glyph("close", "icon")}</button
							>
							${toast.details?.length ? html`<details data-testid="${p}-details">
											<summary>${labels.details ?? "Details"}</summary>
											<ul>
												${toast.details.map((line) => html`<li>${line}</li>`)}
											</ul>
										</details>` : ""}
						</div>`
    )}
				${hiddenCount > 0 ? html`<p class="overflow">+${hiddenCount}</p>` : ""}
			</div>
		`;
  }
}, defineToasts = definer("office-ui-toasts", () => OfficeUiToasts);

// raw-css:src/notices/paste-options.css?raw
var paste_options_default = `:host {
	position: fixed;
	z-index: 1100;
	display: block;
}
:host([hidden]) {
	display: none !important;
}
.toolbar {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-0);
	padding: var(--office-space-1);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-popover);
	box-shadow: var(--office-shadow-lg);
	font: var(--office-font-size-xs)/1.2 var(--office-font);
}
button {
	box-sizing: border-box;
	min-height: var(--office-control-height);
	padding: var(--office-space-1) var(--office-space-2);
	border: 0;
	border-radius: var(--office-radius);
	background: transparent;
	color: var(--office-foreground);
	font: inherit;
	white-space: nowrap;
	cursor: pointer;
	touch-action: manipulation;
}
button:hover {
	background: var(--office-surface);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
@media (pointer: coarse) {
	button {
		min-height: var(--office-target-size-touch);
		min-width: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.toolbar {
		border-color: CanvasText;
		background: Canvas;
	}
	button {
		color: ButtonText;
	}
	button:hover {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/notices/paste-options.ts
var OfficeUiPasteOptions = class extends OfficeElement {
  static requestEvent = "office-paste-options-request";
  static dismissEvent = "office-paste-options-dismiss";
  static testIdPrefix = "office-paste-options";
  static styles = controlStyles(paste_options_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { left: 0, top: 0, options: [] };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value, this.requestUpdate("state");
  }
  disarm;
  dismiss() {
    this.fire(this.constructor.dismissEvent, void 0);
  }
  connectedCallback() {
    super.connectedCallback();
    let view = this.ownerDocument.defaultView;
    if (!view) return;
    let dismiss = (event) => {
      let toolbar2 = this.renderRoot.querySelector(".toolbar");
      toolbar2 && event.composedPath().includes(toolbar2) && (!(event instanceof KeyboardEvent) || event.key !== "Escape") || this.dismiss();
    }, timer = view.setTimeout(() => {
      view.addEventListener("pointerdown", dismiss, true), view.addEventListener("keydown", dismiss, true);
    }, 0);
    this.disarm = () => {
      view.clearTimeout(timer), view.removeEventListener("pointerdown", dismiss, true), view.removeEventListener("keydown", dismiss, true);
    };
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.disarm?.(), this.disarm = void 0;
  }
  choose(option) {
    this.fire(this.constructor.requestEvent, {
      format: option.id
    }), this.dismiss();
  }
  willUpdate() {
    let { left, top } = this.model;
    this.hostWrite(() => {
      this.style.left = `calc(${left}px + ${tok("--office-space-1")})`, this.style.top = `calc(${top}px + ${tok("--office-space-1")})`;
    });
  }
  render() {
    return html`
			<div
				class="toolbar"
				role="toolbar"
				tabindex="-1"
				aria-label=${this.model.label ?? "Paste Options"}
				@mousedown=${(event) => event.stopPropagation()}
			>
				${repeat(
      this.model.options,
      (option) => option.id,
      (option) => html`<button
							type="button"
							data-format=${option.id}
							title=${option.label}
							@click=${() => this.choose(option)}
							>${option.label}</button
						>`
    )}
			</div>
		`;
  }
}, definePasteOptions = definer("office-ui-paste-options", () => OfficeUiPasteOptions);

// raw-css:src/notices/read-only-banner.css?raw
var read_only_banner_default = `:host {
	display: block;
	flex: none;
}
:host([hidden]) {
	display: none !important;
}
[hidden] {
	display: none !important;
}
svg {
	flex: none;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
	color: var(--office-notice-accent);
}
.banner {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	padding: var(--office-space-1-5) var(--office-space-4);
	border-bottom: var(--office-border-width) solid var(--office-notice-border);
	background: var(--office-notice-background);
	color: var(--office-notice-foreground);
	font: var(--office-font-size-sm)/1.4 var(--office-font);
}
.text {
	flex: 1 1 auto;
	min-width: 0;
	margin: 0;
}
.form {
	display: flex;
	flex: none;
	align-items: center;
	gap: var(--office-space-2);
}
.sr-only {
	position: absolute;
	width: var(--office-space-px);
	height: var(--office-space-px);
	margin: calc(-1 * var(--office-space-px));
	padding: 0;
	overflow: hidden;
	clip: rect(0, 0, 0, 0);
	white-space: nowrap;
	border: 0;
}
button,
input {
	font: inherit;
}
button {
	box-sizing: border-box;
	flex: none;
	min-height: var(--office-control-height);
	padding: var(--office-space-1) var(--office-space-3);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font-weight: 500;
	cursor: pointer;
	touch-action: manipulation;
}
button.primary {
	border-color: color-mix(in srgb, var(--office-notice-accent) 50%, transparent);
}
button:hover {
	background: color-mix(in srgb, var(--office-notice-accent) 15%, transparent);
}
button:disabled {
	opacity: 0.6;
	cursor: not-allowed;
}
button:focus-visible,
input:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
input {
	box-sizing: border-box;
	min-height: var(--office-control-height);
	padding: var(--office-space-1) var(--office-space-2);
	border: var(--office-border-width) solid
		color-mix(in srgb, var(--office-notice-accent) 40%, transparent);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: var(--office-foreground);
}
.error {
	flex: none;
	color: var(--office-danger);
}
@media (pointer: coarse) {
	button,
	input {
		min-height: var(--office-target-size-touch);
		min-width: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.banner {
		border-bottom-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	svg,
	.error {
		color: CanvasText;
	}
	button,
	input {
		border-color: ButtonText;
		color: ButtonText;
		background: ButtonFace;
	}
	button:focus-visible,
	input:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/notices/read-only-banner.ts
var OfficeUiReadOnlyBanner = class extends OfficeElement {
  static requestEvent = "office-read-only-request";
  static testIdPrefix = "office-readonly";
  static styles = controlStyles(read_only_banner_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { kind: null, message: "" };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value, this.requestUpdate("state");
  }
  promptWasOpen = false;
  send(intent) {
    this.fire(this.constructor.requestEvent, intent);
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  onSubmit(event) {
    event.preventDefault(), this.send({ id: "submitPassword", password: this.input?.value ?? "" });
  }
  willUpdate() {
    let { testIdPrefix } = this.constructor;
    this.setAttribute("data-testid", `${testIdPrefix}-banner`), this.model.kind ? this.setAttribute("data-kind", this.model.kind) : this.removeAttribute("data-kind");
  }
  /** The password field takes focus when the prompt opens and is cleared when it closes. */
  updated(_changed) {
    let open = this.model.passwordPromptOpen === true;
    open && !this.promptWasOpen ? this.input?.focus() : !open && this.promptWasOpen && this.input && (this.input.value = ""), this.promptWasOpen = open;
  }
  render() {
    let { testIdPrefix: p } = this.constructor, s = this.model, l = s.labels ?? {}, open = s.passwordPromptOpen === true, failed = s.passwordError ?? null;
    return html`
			<div class="banner" role="status" part="banner">
				${glyph("lock", "icon")}
				<p class="text"
					><strong>${l.title ?? "Read-only recommended"}</strong>: <span>${s.message}</span></p
				>
				<button
					type="button"
					class="primary"
					data-testid="${p}-edit-anyway"
					?hidden=${open}
					@click=${() => this.send({ id: "editAnyway" })}
					>${l.editAnyway ?? "Edit anyway"}</button
				>
				<button
					type="button"
					data-testid="${p}-dismiss"
					?hidden=${open}
					@click=${() => this.send({ id: "dismiss" })}
					>${l.dismiss ?? "Dismiss"}</button
				>
				<form
					class="form"
					data-testid="${p}-password-form"
					?hidden=${!open}
					@submit=${this.onSubmit}
				>
					<label class="sr-only" for="password">${l.passwordLabel ?? "Password"}</label>
					<input
						id="password"
						type="password"
						autocomplete="off"
						data-testid="${p}-password-input"
						placeholder=${l.passwordPlaceholder ?? "Password"}
						aria-invalid=${String(failed !== null)}
						aria-describedby=${ifDefined(failed ? "error" : void 0)}
						?disabled=${s.checkingPassword === true}
					/>
					<button
						type="submit"
						class="primary"
						data-testid="${p}-unlock"
						?disabled=${s.checkingPassword === true}
						>${l.unlock ?? "Unlock"}</button
					>
					<button
						type="button"
						data-testid="${p}-password-cancel"
						@click=${() => this.send({ id: "cancelPassword" })}
						>${l.cancel ?? "Cancel"}</button
					>
					<span
						class="error"
						id="error"
						role="alert"
						data-testid="${p}-password-error"
						?hidden=${failed === null}
						>${failed ?? ""}</span
					>
				</form>
			</div>
		`;
  }
}, defineReadOnlyBanner = definer(
  "office-ui-read-only-banner",
  () => OfficeUiReadOnlyBanner
);

// raw-css:src/notices/signature-status.css?raw
var signature_status_default = `:host {
	display: inline-flex;
	flex: none;
	min-width: 0;
	--signature-accent: var(--office-warning);
}
:host([variant='notice']),
:host([variant='panel']) {
	display: block;
}
:host([data-state='verified']) {
	--signature-accent: var(--office-accent);
}
:host([data-state='invalid']) {
	--signature-accent: var(--office-danger);
}
:host([data-state='unsupported']) {
	--signature-accent: var(--office-muted-foreground);
}
:host([hidden]) {
	display: none !important;
}
.icon {
	flex: none;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
	color: var(--signature-accent);
}
p,
h3,
ul {
	margin: 0;
}
button {
	box-sizing: border-box;
	font: inherit;
	color: inherit;
	cursor: pointer;
	touch-action: manipulation;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
.badge {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1);
	min-height: var(--office-target-size);
	padding: 0 var(--office-space-1);
	border: 0;
	border-radius: var(--office-radius-sm);
	background: transparent;
	white-space: nowrap;
}
button.badge:hover {
	background: var(--office-background);
}
/* Read by assistive technology only: the heading the interactive badge carries as its name. */
.hidden-text {
	position: absolute;
	width: var(--office-space-px);
	height: var(--office-space-px);
	overflow: hidden;
	clip-path: inset(50%);
	white-space: nowrap;
}
.notice {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	padding: var(--office-space-1-5) var(--office-space-4);
	border-bottom: var(--office-border-width) solid var(--office-notice-border);
	background: var(--office-notice-background);
	color: var(--office-notice-foreground);
	font: var(--office-font-size-sm)/1.4 var(--office-font);
}
.notice .text {
	flex: 1 1 auto;
	min-width: 0;
}
.notice button {
	flex: none;
	min-height: var(--office-control-height);
	padding: var(--office-space-1) var(--office-space-3);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	font-weight: 500;
}
.notice .view {
	border-color: color-mix(in srgb, var(--office-notice-accent) 50%, transparent);
}
.notice .dismiss {
	padding: var(--office-space-1);
}
.notice .dismiss .icon {
	color: inherit;
}
.notice button:hover {
	background: color-mix(in srgb, var(--office-notice-accent) 15%, transparent);
}
.panel {
	display: grid;
	gap: var(--office-space-2);
	font: var(--office-font-size-sm)/1.4 var(--office-font);
	color: var(--office-foreground);
}
.heading {
	font-size: var(--office-font-size-md);
	font-weight: 600;
}
.state {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
}
.description,
.removed,
.caption {
	color: var(--office-muted-foreground);
}
.entries {
	display: grid;
	gap: var(--office-space-2);
	padding: 0;
	list-style: none;
}
.entry {
	display: flex;
	align-items: flex-start;
	gap: var(--office-space-2);
	padding: var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
}
.entry-state {
	font-weight: 600;
}
@media (pointer: coarse) {
	.badge,
	.notice button {
		min-height: var(--office-target-size-touch);
		min-width: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.notice {
		border-bottom-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	.icon {
		color: CanvasText;
	}
	.description,
	.removed,
	.caption {
		color: CanvasText;
	}
	.entry {
		border-color: CanvasText;
	}
	button {
		color: ButtonText;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/notices/signature-status.ts
var SIGNATURE_ICON = "M6 7.5a4 4 0 1 0 8 0 4 4 0 1 0-8 0M7.6 10.8 6.5 17l3.5-2 3.5 2-1.1-6.2", formatTime = (value, locale) => {
  let time = value ? Date.parse(value) : Number.NaN;
  if (Number.isFinite(time))
    try {
      return new Intl.DateTimeFormat(locale, { dateStyle: "medium", timeStyle: "short" }).format(
        time
      );
    } catch {
      return new Date(time).toISOString();
    }
}, OfficeUiSignatureStatus = class extends OfficeElement {
  static activateEvent = "office-signature-activate";
  static dismissEvent = "office-signature-dismiss";
  static styles = controlStyles(signature_status_default);
  static properties = {
    summary: { attribute: false },
    locale: { type: String },
    variant: { type: String, reflect: true },
    noActivate: { attribute: "no-activate", ...flag }
  };
  constructor() {
    super(), getIcon("signature") || registerIcon("signature", SIGNATURE_ICON), this.summary = void 0, this.locale = "en", this.variant = "badge", this.noActivate = false;
  }
  willUpdate() {
    let state = this.summary?.state ?? "unsigned";
    this.setAttribute("data-state", state), this.toggleAttribute("hidden", state === "unsigned");
  }
  send(name) {
    this.fire(this.constructor[name], {
      state: this.summary?.state ?? "unsigned"
    });
  }
  entry(signature$1) {
    let words = signatureStringsFor(this.locale), signer = signature.signerDisplayName(signature$1.signer), time = formatTime(signature$1.signingTime, this.locale), state = signatureStateText(signature$1.state, this.locale);
    return html`<li class="entry" data-state=${signature$1.state}
			>${glyph("signature", "icon")}<div
				><p class="entry-state">${state?.label ?? ""}</p>${signer ? html`<p
								><span class="caption">${words.signer}</span>
								<span class="signer">${signer}</span></p
							>` : nothing}${time ? html`<p><span class="caption">${words.signedAt}</span> <span>${time}</span></p>` : nothing}</div
			></li
		>`;
  }
  render() {
    let summary = this.summary, text = summary ? signatureStateText(summary.state, this.locale) : void 0;
    if (!summary || !text) return nothing;
    let words = signatureStringsFor(this.locale);
    return this.variant === "notice" ? html`<div class="notice" role="status" part="notice"
				>${glyph("signature", "icon")}<p class="text"
					><strong class="label">${text.label}</strong>
					<span class="description">${text.description} ${words.removedOnSave}</span></p
				>${this.noActivate ? nothing : html`<button type="button" class="view" @click=${() => this.send("activateEvent")}
								>${words.view}</button
							>`}<button
					type="button"
					class="dismiss"
					title=${words.dismiss}
					aria-label=${words.dismiss}
					@click=${() => this.send("dismissEvent")}
					>${glyph("close", "icon")}</button
				></div
			>` : this.variant === "panel" ? html`<section class="panel" part="panel" aria-label=${words.heading}
				><h3 class="heading">${words.heading}</h3
				><p class="state"
					>${glyph("signature", "icon")}<strong class="label">${text.label}</strong></p
				><p class="description">${text.description}</p>${summary.signatures.length ? html`<ul class="entries"
								>${summary.signatures.map((signature) => this.entry(signature))}</ul
							>` : nothing}<p class="removed">${words.removedOnSave}</p></section
			>` : this.noActivate ? html`<span class="badge" part="badge" title=${text.description}
				>${glyph("signature", "icon")}<span class="hidden-text">${words.heading}: </span
				><span class="label">${text.label}</span></span
			>` : html`<button
			type="button"
			class="badge"
			part="badge"
			title=${text.description}
			aria-label=${`${words.heading}: ${text.label}`}
			@click=${() => this.send("activateEvent")}
			>${glyph("signature", "icon")}<span class="label">${text.label}</span></button
		>`;
  }
}, defineSignatureStatus = definer(
  "office-ui-signature-status",
  () => OfficeUiSignatureStatus
);

// raw-css:src/notices/message-bar.css?raw
var message_bar_default = `:host {
	display: block;
	flex: none;
}
:host([hidden]) {
	display: none !important;
}
svg {
	flex: none;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
.icon {
	color: var(--office-notice-accent);
}
.bar {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	padding: var(--office-space-1-5) var(--office-space-4);
	border-bottom: var(--office-border-width) solid var(--office-notice-border);
	background: var(--office-notice-background);
	color: var(--office-notice-foreground);
	font: var(--office-font-size-sm)/1.4 var(--office-font);
}
:host([data-kind='risk']) .bar {
	border-bottom-color: color-mix(in srgb, var(--office-danger) 40%, transparent);
	background: color-mix(in srgb, var(--office-danger) 12%, var(--office-background));
	color: var(--office-foreground);
}
:host([data-kind='risk']) .icon {
	color: var(--office-danger);
}
.text {
	flex: 1 1 auto;
	min-width: 0;
	margin: 0;
	display: flex;
	flex-wrap: wrap;
	column-gap: var(--office-space-3);
}
button {
	box-sizing: border-box;
	flex: none;
	min-height: var(--office-control-height);
	padding: var(--office-space-1) var(--office-space-3);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	font-weight: 500;
	cursor: pointer;
	touch-action: manipulation;
}
button.action {
	border-color: color-mix(in srgb, var(--office-notice-accent) 50%, transparent);
	background: var(--office-background);
	color: var(--office-foreground);
}
button.close {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	padding: var(--office-space-1);
	min-width: var(--office-control-height);
}
button:hover {
	background: color-mix(in srgb, var(--office-notice-accent) 15%, transparent);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
/* A phone: the message and the close button on the first row, the actions on a row of their own. */
@media (max-width: 36rem) {
	.bar {
		flex-wrap: wrap;
		row-gap: var(--office-space-2);
	}
	.text {
		flex: 1 1
			calc(
				100% - var(--office-icon-size-md) - var(--office-target-size-touch) - 2 *
					var(--office-space-3)
			);
	}
	button.close {
		order: 1;
	}
	::slotted(*),
	button.action {
		order: 2;
	}
}
@media (pointer: coarse) {
	button {
		min-height: var(--office-target-size-touch);
		min-width: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.bar {
		border-bottom-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	.icon {
		color: CanvasText;
	}
	button {
		border-color: ButtonText;
		color: ButtonText;
		background: ButtonFace;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/notices/message-bar.ts
var OfficeUiMessageBar = class extends OfficeElement {
  static requestEvent = "office-message-bar-request";
  static testIdPrefix = "office-message-bar";
  static styles = controlStyles(message_bar_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it.
  model = { kind: "info", title: "", message: "" };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value, this.requestUpdate("state");
  }
  send(intent) {
    this.fire(this.constructor.requestEvent, intent);
  }
  willUpdate() {
    let { testIdPrefix } = this.constructor;
    this.setAttribute("data-testid", `${testIdPrefix}-bar`), this.setAttribute("data-kind", this.model.kind);
  }
  render() {
    let { testIdPrefix: p } = this.constructor, s = this.model;
    return html`
			<div class="bar" role="status" part="bar">
				${glyph(s.kind === "info" ? "help" : "shield", "icon")}
				<p class="text"
					>${s.title ? html`<strong>${s.title}</strong>` : ""}<span>${s.message}</span></p
				><slot></slot>
				${s.actionLabel ? html`<button
								type="button"
								class="action"
								data-testid="${p}-action"
								@click=${() => this.send({ id: "action" })}
								>${s.actionLabel}</button
							>` : ""}
				<button
					type="button"
					class="close"
					data-testid="${p}-close"
					aria-label=${s.closeLabel ?? "Close"}
					title=${s.closeLabel ?? "Close"}
					@click=${() => this.send({ id: "close" })}
					>${glyph("close", "close-icon")}</button
				>
			</div>
		`;
  }
}, defineMessageBar = definer("office-ui-message-bar", () => OfficeUiMessageBar);
function swatchId(label) {
  return label.split(/\s+/u).map(
    (word, index) => index === 0 ? word.toLowerCase() : word.charAt(0).toUpperCase() + word.slice(1).toLowerCase()
  ).join("");
}
var OFFICE_COLOR_SWATCHES = OFFICE_STANDARD_COLORS.map(
  (swatch) => {
    let id = swatchId(swatch.label);
    return {
      hex: swatch.hex,
      label: swatch.label,
      labelKey: `pptx.colorPicker.officeStandard.${id}`,
      id
    };
  }
), OFFICE_COLOR_SWATCH_HEXES = OFFICE_COLOR_SWATCHES.map(
  (swatch) => swatch.hex
);

// raw-css:src/ribbon/ribbon-toggle.css?raw
var ribbon_toggle_default = `:host {
	display: block;
}
label {
	display: flex;
	align-items: center;
	gap: var(--office-space-1);
	min-height: var(--office-ribbon-row-height);
	padding: 0 var(--office-space-1);
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size-sm);
	white-space: nowrap;
	cursor: pointer;
}
:host([disabled]) label {
	color: var(--office-muted-foreground);
	cursor: not-allowed;
}

@media (pointer: coarse), (max-width: 767px) {
	label {
		min-height: var(--office-target-size-touch);
		font-size: var(--office-font-size-sm);
	}
}
`;

// src/ribbon/ribbon-toggle.ts
var OfficeUiRibbonToggle = class extends OfficeElement {
  static requestEvent = "office-toggle";
  static idAttribute = "command";
  static detailKey = "command";
  /** The checkbox drawn inside; a product subclass may use its own aliased tag. */
  static checkboxTag = "office-ui-checkbox";
  static styles = controlStyles(ribbon_toggle_default);
  static properties = {
    label: { type: String },
    checked: flag,
    disabled: flag
  };
  /** `title` is a native attribute, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "title", "aria-description"];
  }
  constructor() {
    super(), this.label = "", this.checked = false, this.disabled = false;
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value), (name === "title" || name === "aria-description") && this.requestUpdate();
  }
  /** Clicking the label text presses the checkbox, which is the only control that toggles. */
  onLabelClick(event) {
    event.preventDefault();
    let checkbox = this.renderRoot.querySelector('[part="checkbox"]');
    event.target !== checkbox && checkbox?.click();
  }
  onChange(event) {
    event.stopPropagation();
    let checkbox = event.target, checked = checkbox.checked;
    checkbox.checked = present(this.checked);
    let { requestEvent, idAttribute, detailKey } = this.constructor, id = this.getAttribute(idAttribute);
    !present(this.disabled) && id && this.fire(requestEvent, { [detailKey]: id, checked });
  }
  render() {
    let checkboxTag = this.constructor.checkboxTag, tag = unsafeStatic(checkboxTag);
    return html$1`
			<label @click=${this.onLabelClick}>
				<${tag}
					part="checkbox"
					aria-label=${this.label}
					aria-description=${this.getAttribute("aria-description") ?? nothing}
					title=${this.getAttribute("title") ?? this.label}
					?checked=${present(this.checked)}
					?disabled=${present(this.disabled)}
					@input=${(event) => event.stopPropagation()}
					@change=${this.onChange}
				></${tag}
				>${this.label}</label
			>
		`;
  }
}, defineRibbonToggle = definer("office-ui-ribbon-toggle", () => OfficeUiRibbonToggle, [
  defineCheckbox
]);

// raw-css:src/form/search-field.css?raw
var search_field_default = `/* Tokens: --office-field-*. */
:host {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
	box-sizing: border-box;
	width: 100%;
	height: var(--office-field-height-lg);
	padding: 0 var(--office-space-3);
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-field-radius);
	background: var(--office-field-background);
	color: var(--office-field-placeholder);
	font: inherit;
}
:host(:focus-within) {
	border-color: var(--office-field-border-focus);
	/* A recoloured hairline border is not an indicator: against the border it replaces it stays
	   under 3:1 (WCAG 1.4.11). The box takes the shared ring, inset so it keeps its footprint. */
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
:host([variant='titlebar']) {
	height: var(--office-field-height);
	gap: var(--office-space-1-5);
	padding-inline: var(--office-space-3-5);
	border-color: var(--office-field-border);
	border-radius: var(--office-radius-md);
	background: var(--office-background);
}
:host([variant='titlebar']:focus-within) {
	border-color: var(--office-field-border-focus);
	color: var(--office-foreground);
}
:host([disabled]) {
	opacity: 0.5;
	cursor: not-allowed;
}
svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	flex: none;
}
:host([variant='titlebar']) svg {
	width: var(--office-icon-size);
	height: var(--office-icon-size);
}
input {
	min-width: 0;
	width: 100%;
	height: 100%;
	flex: 1;
	padding: 0;
	border: 0;
	outline: 0;
	background: transparent;
	color: var(--office-field-foreground);
	font: inherit;
	font-size: var(--office-font-size);
}
:host([variant='titlebar']) input {
	font-size: var(--office-font-size-xs);
	color: var(--office-foreground);
}
input::placeholder {
	color: var(--office-field-placeholder);
	opacity: 0.8;
}
input::-webkit-search-cancel-button {
	display: none;
}

@media (forced-colors: active) {
	:host {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	:host(:focus-within) {
		outline: var(--office-focus-width) solid Highlight;
		outline-offset: var(--office-focus-offset);
	}
	input {
		color: CanvasText;
	}
}
`;

// src/form/search-field.ts
var OfficeUiSearch = class extends OfficeElement {
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(search_field_default);
  static properties = {
    value: { type: String },
    placeholder: { type: String, reflect: true },
    disabled: flag,
    variant: { type: String, reflect: true }
  };
  /** `aria-label` names the inner input, so it is watched rather than declared as a property. */
  static get observedAttributes() {
    return [...super.observedAttributes, "aria-label"];
  }
  constructor() {
    super(), this.value = "", this.placeholder = null, this.disabled = false, this.variant = "";
  }
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value), name === "aria-label" && this.requestUpdate();
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  focus(options) {
    this.input?.focus(options);
  }
  select() {
    this.input?.select();
  }
  onInput(event) {
    event.stopPropagation(), this.value = event.target.value, this.dispatchEvent(new Event("input", { bubbles: true, composed: true }));
  }
  onChange(event) {
    event.stopPropagation(), this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
  }
  render() {
    return html`
			<svg
				part="icon"
				viewBox="0 0 24 24"
				fill="none"
				stroke="currentColor"
				stroke-width="2"
				stroke-linecap="round"
				aria-hidden="true"
			>
				<circle cx="11" cy="11" r="8"></circle>
				<path d="m21 21-4.35-4.35"></path>
			</svg>
			<input
				part="input"
				type="search"
				placeholder=${this.placeholder ?? ""}
				aria-label=${this.getAttribute("aria-label") ?? this.placeholder ?? ""}
				.value=${this.value}
				?disabled=${present(this.disabled)}
				@input=${this.onInput}
				@change=${this.onChange}
			/>
		`;
  }
}, defineSearchField = definer("office-ui-search", () => OfficeUiSearch);

// raw-css:src/chrome/backstage.css?raw
var backstage_default = `:host {
	position: absolute;
	inset: 0;
	z-index: 30;
	display: none;
	min-width: 0;
	background: var(--office-background);
	color: var(--office-foreground);
	font-family: var(--office-font);
}
:host([open]) {
	display: block;
}
.frame {
	display: flex;
	height: 100%;
	min-width: 0;
}
nav {
	display: flex;
	flex: 0 0 var(--office-backstage-nav-width);
	flex-direction: column;
	padding: var(--office-space-3) 0;
	overflow: auto;
	background: var(--office-backstage-nav-background);
	color: var(--office-backstage-nav-foreground);
}
nav button {
	border: 0;
	border-radius: 0;
	background: transparent;
	color: inherit;
	font: inherit;
	text-align: start;
	cursor: pointer;
}
.back {
	width: var(--office-backstage-back-size);
	min-height: var(--office-backstage-back-size);
	margin: 0 0 var(--office-space-3) var(--office-space-4);
	padding: 0;
	border: calc(var(--office-border-width-thick) * 0.75) solid currentColor;
	border-radius: 50%;
	font-size: var(--office-font-size-xl);
	text-align: center;
}
.item {
	min-height: var(--office-backstage-item-height);
	padding: var(--office-space-1-5) var(--office-space-6);
	font-size: var(--office-font-size-md);
}
.item:hover:enabled,
.item[aria-current='page'] {
	background: var(--office-backstage-item-hover);
}
.item:disabled {
	opacity: 0.55;
	cursor: default;
}
nav button:focus-visible {
	outline: var(--office-focus-width) solid currentColor;
	outline-offset: calc(-1 * var(--office-focus-width));
}
.items {
	display: flex;
	flex-direction: column;
}
.footer {
	display: flex;
	flex-direction: column;
	margin-top: auto;
	padding-top: var(--office-space-4);
}
.body {
	flex: 1;
	min-width: 0;
	overflow: auto;
	padding: var(--office-backstage-padding);
}
@media (max-width: 760px) {
	.frame {
		flex-direction: column;
	}
	nav {
		flex: none;
		flex-direction: row;
		flex-wrap: wrap;
		padding: var(--office-space-1-5);
	}
	.back {
		margin: var(--office-space-1);
	}
	.item {
		min-height: var(--office-target-size-touch);
		padding: var(--office-space-1-5) var(--office-space-3);
	}
	.items,
	.footer {
		flex-direction: row;
		flex-wrap: wrap;
		margin-top: 0;
		padding-top: 0;
	}
	.body {
		padding: var(--office-space-4);
	}
}
@media (forced-colors: active) {
	nav {
		border-inline-end: var(--office-border-width) solid CanvasText;
	}
	.item[aria-current='page'] {
		outline: var(--office-focus-width) solid Highlight;
	}
}
`;

// src/chrome/backstage.ts
var OfficeUiBackstage = class extends OfficeElement {
  static styles = controlStyles(backstage_default);
  static properties = {
    open: flag,
    items: { attribute: false },
    label: { type: String },
    backLabel: { attribute: "back-label", type: String },
    // The pages hide against `selected`, which reads as '' when unset, so it has an accessor.
    selected: { type: String, noAccessor: true }
  };
  picked = null;
  constructor() {
    super(), this.open = false, this.items = [], this.label = null, this.backLabel = null, this.addEventListener("keydown", (event) => {
      if (present(this.open)) {
        if (event.key === "Tab") return this.trapTab(event);
        event.key === "Escape" && (event.preventDefault(), event.stopPropagation(), this.requestClose("escape"));
      }
    });
  }
  /** The controls Tab visits while open, in order: back, the navigation, then the shown page. */
  tabStops() {
    let chrome = [...this.renderRoot.querySelectorAll("button:not([disabled])")], page = [...this.children].filter((child) => child instanceof HTMLElement && !child.hidden).flatMap((child) => [
      ...child.querySelectorAll(
        'a[href], button, input, select, textarea, [tabindex]:not([tabindex="-1"])'
      )
    ]).filter((control) => !control.disabled);
    return [...chrome, ...page].filter((control) => control.getClientRects().length > 0);
  }
  /** Keeps Tab inside the open File view: past the last control it returns to the first. */
  trapTab(event) {
    let stops = this.tabStops();
    if (stops.length === 0) return;
    let root = this.getRootNode(), current = this.shadowRoot?.activeElement ?? root.activeElement, index = stops.findIndex((control) => control === current || control.contains(current)), last = stops.length - 1;
    (event.shiftKey ? index > 0 : index < last) || (event.preventDefault(), stops[event.shiftKey ? last : 0]?.focus());
  }
  get selected() {
    return this.picked ?? "";
  }
  set selected(id) {
    this.picked = id, this.reflectAttribute("selected", id, {}), this.requestUpdate("selected");
  }
  /** Open on a page (default: the selected one) and focus its item. */
  show(page = this.selected || this.items.find((item) => this.page(item.id))?.id || "") {
    this.open = true, page && (this.selected = page), this.button(this.selected)?.focus();
  }
  /** Close without asking (emits `office-backstage-close` with reason `api`). */
  close() {
    present(this.open) && (this.open = false, this.fire("office-backstage-close", { reason: "api" }));
  }
  page(id) {
    return [...this.children].find(
      (child) => child instanceof HTMLElement && child.dataset.backstagePage === id
    );
  }
  button(id) {
    return [...this.renderRoot.querySelectorAll("[data-backstage-item]")].find(
      (button) => button.dataset.backstageItem === id
    ) ?? null;
  }
  choose(id) {
    this.fire("office-backstage-select", { id }, true) && this.page(id) && (this.selected = id);
  }
  requestClose(reason) {
    this.fire("office-backstage-close", { reason }, true) && (this.open = false);
  }
  onNavClick(event) {
    let item = event.target.closest?.("[data-backstage-item]");
    item && !item.disabled && this.choose(item.dataset.backstageItem);
  }
  /** Exactly the selected page of the light DOM shows. */
  syncPages() {
    for (let child of this.children)
      child instanceof HTMLElement && child.dataset.backstagePage !== void 0 && (child.hidden = child.dataset.backstagePage !== this.selected);
  }
  updated() {
    this.syncPages();
  }
  item(item) {
    return html`<button
			type="button"
			class="item"
			data-backstage-item=${item.id}
			title=${ifDefined(item.title || void 0)}
			aria-current=${ifDefined(item.id === this.selected ? "page" : void 0)}
			?disabled=${!!item.disabled}
			>${item.label}</button
		>`;
  }
  render() {
    let label = this.label ?? "File", back = this.backLabel ?? "Back";
    return html`
			<div class="frame" role="dialog" aria-modal="true" aria-label=${label}>
				<nav part="nav" aria-label=${label} @click=${this.onNavClick}>
					<button
						type="button"
						class="back"
						data-backstage="back"
						aria-label=${back}
						title="${back} (Esc)"
						@click=${() => this.requestClose("back")}
						>←</button
					>
					<div class="items"
						>${this.items.filter((item) => item.group !== "footer").map((item) => this.item(item))}</div
					>
					<div class="footer"
						>${this.items.filter((item) => item.group === "footer").map((item) => this.item(item))}</div
					>
				</nav>
				<div class="body" part="body"><slot @slotchange=${this.syncPages}></slot></div>
			</div>
		`;
  }
}, defineBackstage = definer("office-ui-backstage", () => OfficeUiBackstage);

// raw-css:src/files/cloud-files.css?raw
var cloud_files_default = `/* Tokens: --office-* (backstage look). */
:host {
	display: block;
	min-width: 0;
	color: var(--office-foreground);
	font-family: var(--office-font);
	font-size: var(--office-font-size-md);
}
h2 {
	margin: 0 0 var(--office-space-3);
	font-size: var(--office-font-size-xl);
	font-weight: var(--office-font-weight-medium);
}
p {
	margin: 0 0 var(--office-space-3);
	color: var(--office-muted-foreground);
}
button {
	min-height: var(--office-control-height-lg);
	padding: 0 var(--office-space-3);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: inherit;
	font: inherit;
	cursor: pointer;
}
button:hover:enabled {
	background: var(--office-surface);
}
button.primary {
	border-color: var(--office-accent);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
button.primary:hover:enabled {
	background: var(--office-accent-hover);
}
button:disabled {
	opacity: 0.55;
	cursor: default;
}
button:focus-visible,
[role='option']:focus-visible,
input:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.signin {
	max-width: 36em;
	padding: var(--office-space-6) 0;
}
.bar {
	display: flex;
	flex-wrap: wrap;
	align-items: center;
	gap: var(--office-space-2);
	margin-bottom: var(--office-space-3);
}
.bar .grow {
	flex: 1;
	min-width: 0;
}
.account {
	color: var(--office-muted-foreground);
}
.tabs {
	display: flex;
	flex-wrap: wrap;
	gap: var(--office-space-1);
}
.tabs button {
	border-color: transparent;
	background: transparent;
}
.tabs button[aria-pressed='true'] {
	border-bottom: var(--office-border-width-thick) solid var(--office-accent);
	border-radius: 0;
	font-weight: var(--office-font-weight-bold);
}
office-ui-search {
	flex: 1 1 12em;
	max-width: 24em;
}
.link {
	display: flex;
	gap: var(--office-space-2);
	flex: 1 1 16em;
	max-width: 32em;
}
.link input {
	flex: 1;
	min-width: 0;
	min-height: var(--office-control-height-lg);
	padding: 0 var(--office-space-2);
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-radius);
	background: var(--office-field-background);
	color: inherit;
	font: inherit;
}
nav ol {
	display: flex;
	flex-wrap: wrap;
	gap: var(--office-space-1);
	margin: 0 0 var(--office-space-2);
	padding: 0;
	list-style: none;
}
nav li + li::before {
	content: '/';
	margin-inline-end: var(--office-space-1);
	color: var(--office-muted-foreground);
}
nav button {
	min-height: var(--office-control-height);
	padding: 0 var(--office-space-1);
	border: 0;
	background: transparent;
}
nav button[aria-current='page'] {
	font-weight: var(--office-font-weight-bold);
}
.head,
.row {
	display: grid;
	grid-template-columns: minmax(0, 1fr) 9em 6em;
	gap: var(--office-space-3);
	align-items: center;
	padding: 0 var(--office-space-3);
}
.head {
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
ul {
	margin: 0;
	padding: 0;
	list-style: none;
}
.row {
	min-height: var(--office-target-size);
	border-bottom: var(--office-border-width) solid var(--office-border);
	cursor: pointer;
}
.row:hover,
.row[aria-selected='true'] {
	background: var(--office-surface);
}
.row[aria-disabled='true'] {
	opacity: 0.5;
	cursor: default;
}
.row[aria-busy='true'] {
	background: var(--office-selected);
}
.name {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
	min-width: 0;
}
.title {
	min-width: 0;
}
.title b {
	display: block;
	overflow: hidden;
	font-weight: var(--office-font-weight-medium);
	text-overflow: ellipsis;
	white-space: nowrap;
}
.title small {
	display: block;
	overflow: hidden;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
	text-overflow: ellipsis;
	white-space: nowrap;
}
.icon {
	display: inline-flex;
	flex: none;
	align-items: center;
	justify-content: center;
	width: var(--office-icon-size-lg);
	height: var(--office-icon-size-lg);
	border-radius: var(--office-radius-sm);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
	font-size: var(--office-font-size-xs);
	font-weight: var(--office-font-weight-bold);
}
.icon.docx {
	background: var(--office-word-brand);
	color: var(--office-app-brand-foreground);
}
.icon.xlsx {
	background: var(--office-excel-brand);
	color: var(--office-app-brand-foreground);
}
.icon.pptx {
	background: var(--office-powerpoint-brand);
	color: var(--office-app-brand-foreground);
}
.icon.vsdx {
	background: var(--office-visio-brand);
	color: var(--office-app-brand-foreground);
}
.icon.folder {
	background: var(--office-warning);
	color: var(--office-warning-foreground);
}
.icon.other {
	background: var(--office-muted-foreground);
	color: var(--office-background);
}
.cell {
	overflow: hidden;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
	text-overflow: ellipsis;
	white-space: nowrap;
}
.status {
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	margin-top: var(--office-space-3);
}
.error {
	margin-top: var(--office-space-3);
	padding: var(--office-space-2) var(--office-space-3);
	border: var(--office-border-width) solid var(--office-danger);
	border-radius: var(--office-radius);
	color: var(--office-danger);
}
.error:empty {
	display: none;
}
.empty {
	padding: var(--office-space-6) var(--office-space-3);
	color: var(--office-muted-foreground);
}
.skeleton {
	height: var(--office-target-size);
	margin-top: var(--office-space-1);
	border-radius: var(--office-radius);
	background: var(--office-surface);
	animation: pulse 1.2s ease-in-out infinite;
}
@keyframes pulse {
	50% {
		opacity: 0.5;
	}
}
.more {
	margin-top: var(--office-space-3);
}
@media (max-width: 600px) {
	.head {
		display: none;
	}
	.row {
		grid-template-columns: minmax(0, 1fr) auto;
		min-height: var(--office-target-size-touch);
	}
	.row .size {
		display: none;
	}
	.link input {
		font-size: var(--office-font-size-touch);
	}
}
@media (prefers-reduced-motion: reduce) {
	.skeleton {
		animation: none;
	}
}
@media (forced-colors: active) {
	.row[aria-selected='true'] {
		outline: var(--office-focus-width) solid Highlight;
	}
}
`;

// src/files/cloud-files-labels.ts
var DEFAULT_CLOUD_FILES_LABELS = {
  signInHeading: "Sign in to {provider}",
  signInText: "Sign in to open and save your files in {provider}.",
  signIn: "Sign in",
  signOut: "Sign out",
  providers: "Places",
  recent: "Recent",
  myFiles: "My files",
  location: "Location",
  searchPlaceholder: "Search files",
  openLink: "Open from a link",
  openLinkPlaceholder: "Paste a sharing link",
  openLinkButton: "Open",
  files: "Files",
  name: "Name",
  modified: "Modified",
  size: "Size",
  loadMore: "Load more",
  loading: "Loading",
  empty: "There are no files here.",
  emptySearch: "No files match your search.",
  unsupported: "This file cannot be opened here",
  opening: "Opening {name}",
  openingPercent: "Opening {name} ({percent}%)",
  cancel: "Cancel",
  folder: "Folder",
  failed: "Something went wrong."
};
function fillLabel(template, values) {
  return template.replace(/\{(\w+)\}/g, (whole, key) => values[key] ?? whole);
}
var KIND_BADGE = { docx: "W", xlsx: "X", pptx: "P", vsdx: "V" };
function entryBadge(entry) {
  return entry.type === "folder" ? "" : entry.kind ? KIND_BADGE[entry.kind] : "\u2022";
}
function formatSize(bytes) {
  if (bytes === void 0) return "";
  if (bytes < 1024) return `${bytes} B`;
  let units = ["KB", "MB", "GB", "TB"], value = bytes / 1024, unit = 0;
  for (; value >= 1024 && unit < units.length - 1; )
    value /= 1024, unit++;
  return `${value >= 10 ? Math.round(value) : Math.round(value * 10) / 10} ${units[unit]}`;
}
function formatModified(modified, locale) {
  if (modified === void 0) return "";
  try {
    return new Intl.DateTimeFormat(locale, { dateStyle: "medium" }).format(modified);
  } catch {
    return new Date(modified).toISOString().slice(0, 10);
  }
}
function messageOf(error, fallback) {
  return error instanceof Error && error.message ? error.message : fallback;
}
function row(vm, entry, index) {
  let { text } = vm, ok = vm.accepted(entry), busy = vm.opening === entry.id, blocked = entry.type === "file" && (!ok || vm.opening !== void 0 && !busy), place2 = vm.view === "files" ? void 0 : entry.location;
  return html`<li
		class="row"
		role="option"
		data-index=${index}
		data-entry=${entry.id}
		tabindex=${index === vm.focusIndex ? 0 : -1}
		aria-selected=${index === vm.focusIndex ? "true" : "false"}
		aria-disabled=${blocked ? "true" : "false"}
		aria-busy=${busy ? "true" : "false"}
		title=${ifDefined(entry.type === "file" && !ok ? text.unsupported : void 0)}
		@click=${() => vm.select(index, entry)}
		><span class="name"
			><span
				class="icon ${entry.type === "folder" ? "folder" : entry.kind ?? "other"}"
				aria-hidden="true"
				>${entryBadge(entry)}</span
			><span class="title"
				><b>${entry.name}</b>${place2 ? html`<small>${place2}</small>` : nothing}</span
			></span
		><span class="cell">${formatModified(entry.modified, vm.locale)}</span
		><span class="cell size">${entry.type === "folder" ? "" : formatSize(entry.size)}</span></li
	>`;
}
function list(vm) {
  let { text } = vm;
  return vm.loading && vm.entries.length === 0 ? html`<div aria-hidden="true"
			><div class="skeleton"></div><div class="skeleton"></div><div class="skeleton"></div
		></div>` : vm.entries.length === 0 && !vm.error ? html`<div class="empty">${vm.view === "search" ? text.emptySearch : text.empty}</div>` : html`
		<div class="head" aria-hidden="true"
			><span>${text.name}</span><span>${text.modified}</span
			><span class="size">${text.size}</span></div
		>
		<ul role="listbox" aria-label=${text.files} @keydown=${vm.keydown}
			>${vm.entries.map((entry, index) => row(vm, entry, index))}</ul
		>
		${vm.next ? html`<button class="more" type="button" ?disabled=${vm.loading} @click=${vm.loadMore}
						>${text.loadMore}</button
					>` : nothing}
	`;
}
function renderSignedOut(vm, provider) {
  let { text } = vm, values = { provider: provider.label };
  return html`<div class="signin"
		><h2>${fillLabel(text.signInHeading, values)}</h2><p>${fillLabel(text.signInText, values)}</p
		><button type="button" class="primary" @click=${vm.signIn}>${text.signIn}</button
		><div class="error" role="alert">${vm.error}</div></div
	>`;
}
function toolbar(vm, provider, account) {
  let { text } = vm, tab = (view, label) => html`<button
			type="button"
			data-view=${view}
			aria-pressed=${vm.view === view ? "true" : "false"}
			@click=${() => vm.show(view)}
			>${label}</button
		>`, switcher = vm.providers.length > 1 ? html`<div class="tabs" role="group" aria-label=${text.providers}
					>${vm.providers.map(
    (other) => html`<button
								type="button"
								data-provider=${other.id}
								aria-pressed=${other === provider ? "true" : "false"}
								@click=${() => vm.choose(other.id)}
								>${other.label}</button
							>`
  )}</div
				>` : nothing, search = provider.search ? html`<office-ui-search
				placeholder=${text.searchPlaceholder}
				.value=${vm.query}
				@input=${vm.search}
			></office-ui-search>` : nothing, signOut = provider.signOut ? html`<button type="button" data-action="sign-out" @click=${vm.signOut}
				>${text.signOut}</button
			>` : nothing;
  return html`<div class="bar"
		>${switcher}<div class="tabs"
			>${provider.recent ? tab("recent", text.recent) : nothing}${tab("files", text.myFiles)}</div
		>${search}<span class="grow"></span><span class="account">${account.name}</span> ${signOut}</div
	>`;
}
function linkField(vm) {
  let { text } = vm;
  return html`<form class="bar link" @submit=${vm.openLink}
		><input
			type="text"
			aria-label=${text.openLink}
			placeholder=${text.openLinkPlaceholder}
		/><button type="submit" ?disabled=${vm.opening !== void 0}
			>${text.openLinkButton}</button
		></form
	>`;
}
function statusLine(vm) {
  let { text, progress } = vm;
  if (!vm.opening) return nothing;
  let name = vm.entries.find((candidate) => candidate.id === vm.opening)?.name ?? text.openLink, percent3 = progress?.total && progress.total > 0 ? Math.min(100, Math.round(progress.loaded / progress.total * 100)) : void 0, message = percent3 === void 0 ? fillLabel(text.opening, { name }) : fillLabel(text.openingPercent, { name, percent: String(percent3) });
  return html`<div class="status"
		><span role="status" data-progress=${ifDefined(percent3)}>${message}</span
		><button type="button" data-action="cancel" @click=${vm.cancel}>${text.cancel}</button></div
	>`;
}
function crumbs(vm) {
  return html`<nav aria-label=${vm.text.location}
		><ol
			>${vm.path.map(
    (crumb, index) => html`<li
						><button
							type="button"
							data-crumb=${index}
							aria-current=${ifDefined(
      vm.view === "files" && index === vm.path.length - 1 ? "page" : void 0
    )}
							@click=${() => vm.enter(index)}
							>${index === 0 ? vm.text.myFiles : crumb.name}</button
						></li
					>`
  )}</ol
		></nav
	>`;
}
function renderBrowser(vm, provider, account) {
  return html`<div aria-busy=${vm.loading ? "true" : "false"}
		>${toolbar(vm, provider, account)}${provider.openLink ? linkField(vm) : nothing}${vm.view === "files" ? crumbs(vm) : nothing}${list(vm)}${statusLine(vm)} <div class="error" role="alert">${vm.error}</div></div
	>`;
}

// src/files/cloud-files.ts
var ALL_KINDS = ["docx", "xlsx", "pptx", "vsdx"], LINK_ID = "\0link", OfficeUiCloudFiles = class extends OfficeElement {
  static styles = controlStyles(cloud_files_default);
  static properties = {
    providers: { attribute: false },
    accept: { attribute: false },
    labels: { attribute: false },
    searchDelay: { type: Number, attribute: "search-delay" },
    locale: { type: String },
    active: { state: true },
    view: { state: true },
    path: { state: true },
    entries: { state: true },
    next: { state: true },
    loading: { state: true },
    error: { state: true },
    query: { state: true },
    opening: { state: true },
    progress: { state: true },
    focusIndex: { state: true }
  };
  listAbort;
  openAbort;
  searchTimer;
  accountKey = "";
  subscriptions = [];
  constructor() {
    super(), this.providers = [], this.accept = ALL_KINDS, this.labels = {}, this.searchDelay = 300, this.locale = void 0, this.active = void 0, this.view = "files", this.path = [], this.entries = [], this.next = void 0, this.loading = false, this.error = "", this.query = "", this.opening = void 0, this.progress = void 0, this.focusIndex = 0;
  }
  get text() {
    return { ...DEFAULT_CLOUD_FILES_LABELS, ...this.labels };
  }
  /** The provider being browsed: the chosen one, else the first. */
  get provider() {
    return this.providers.find((p) => p.id === this.active) ?? this.providers[0];
  }
  connectedCallback() {
    super.connectedCallback(), this.subscribe();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.unsubscribe(), this.listAbort?.abort(), this.openAbort?.abort(), clearTimeout(this.searchTimer), this.accountKey = "";
  }
  willUpdate(changed) {
    changed.has("providers") && this.isConnected && this.subscribe(), (changed.has("providers") || changed.has("active")) && this.syncAccount();
  }
  subscribe() {
    this.unsubscribe();
    for (let p of this.providers)
      this.subscriptions.push(p.subscribe?.(() => this.onAccountChange(p)) ?? (() => {
      }));
  }
  unsubscribe() {
    for (let off of this.subscriptions) off();
    this.subscriptions = [];
  }
  onAccountChange(p) {
    p === this.provider && this.syncAccount(), this.requestUpdate();
  }
  /** Reload from scratch when the browsed provider or its account changed. */
  syncAccount() {
    let p = this.provider, key = p ? `${p.id}\0${p.account()?.name ?? ""}` : "";
    key !== this.accountKey && (this.accountKey = key, this.listAbort?.abort(), this.openAbort?.abort(), this.entries = [], this.next = void 0, this.error = "", this.query = "", this.opening = void 0, this.loading = false, this.path = [{ id: void 0, name: this.text.myFiles }], this.view = p?.recent ? "recent" : "files", p?.account() && this.load());
  }
  async fetch(p, signal, page) {
    let options = { signal, ...page === void 0 ? {} : { page } };
    return this.view === "recent" ? p.recent(options) : this.view === "search" ? p.search(this.query.trim(), options) : p.list(this.path[this.path.length - 1]?.id, options);
  }
  async load(append = false) {
    let p = this.provider;
    if (!p) return;
    this.listAbort?.abort();
    let controller = new AbortController();
    this.listAbort = controller, this.loading = true, this.error = "", append || (this.entries = [], this.next = void 0, this.focusIndex = 0);
    try {
      let listing = await this.fetch(
        p,
        controller.signal,
        append ? this.next : void 0
      );
      if (controller.signal.aborted) return;
      this.entries = append ? [...this.entries, ...listing.entries] : listing.entries, this.next = listing.next;
    } catch (error) {
      controller.signal.aborted || (this.error = messageOf(error, this.text.failed));
    } finally {
      this.listAbort === controller && (this.loading = false);
    }
  }
  show(view) {
    this.view = view, this.load();
  }
  enter(index) {
    let root = this.path.slice(0, index + 1);
    this.path = root, this.show("files");
  }
  async signIn() {
    this.error = "";
    try {
      await this.provider?.signIn(), this.syncAccount();
    } catch (error) {
      this.error = messageOf(error, this.text.failed);
    }
    this.requestUpdate();
  }
  async signOut() {
    try {
      await this.provider?.signOut?.(), this.syncAccount();
    } catch (error) {
      this.error = messageOf(error, this.text.failed);
    }
    this.requestUpdate();
  }
  onSearchInput(event) {
    this.query = event.target.value, clearTimeout(this.searchTimer), this.searchTimer = setTimeout(() => {
      this.query.trim() ? this.show("search") : this.view === "search" && this.show(this.provider?.recent ? "recent" : "files");
    }, this.searchDelay);
  }
  accepted(entry) {
    return entry.type === "folder" || entry.kind !== void 0 && this.accept.includes(entry.kind);
  }
  /** Folders navigate; accepted files download and then emit `office-cloud-file-open`. */
  activate(entry) {
    if (entry.type === "folder")
      return this.path = this.view === "files" ? [...this.path, entry] : [this.path[0], entry], this.show("files");
    this.opening || !this.accepted(entry) || this.run(entry.id, (options) => this.provider.open(entry, options));
  }
  async openLink(link) {
    this.opening || !link.trim() || await this.run(LINK_ID, (options) => this.provider.openLink(link.trim(), options));
  }
  async run(id, start) {
    let controller = new AbortController();
    this.openAbort = controller, this.opening = id, this.progress = void 0, this.error = "";
    try {
      let file = await start({
        signal: controller.signal,
        onProgress: (loaded, total) => {
          controller.signal.aborted || (this.progress = total === void 0 ? { loaded } : { loaded, total });
        }
      });
      if (controller.signal.aborted) return;
      this.fire("office-cloud-file-open", {
        providerId: this.provider.id,
        file
      });
    } catch (error) {
      controller.signal.aborted || (this.error = messageOf(error, this.text.failed));
    } finally {
      this.openAbort === controller && (this.opening = void 0, this.progress = void 0);
    }
  }
  onKeydown(event) {
    let last = this.entries.length - 1, move = {
      ArrowDown: this.focusIndex + 1,
      ArrowUp: this.focusIndex - 1,
      Home: 0,
      End: last
    };
    if (event.key in move)
      event.preventDefault(), this.focusIndex = Math.max(0, Math.min(last, move[event.key])), this.renderRoot.querySelector(`[data-index="${this.focusIndex}"]`)?.focus();
    else if (event.key === "Enter" || event.key === " ") {
      let entry = this.entries[this.focusIndex];
      if (!entry) return;
      event.preventDefault(), this.activate(entry);
    }
  }
  /** The template's view of this element: its state and bound actions. */
  viewModel() {
    return {
      text: this.text,
      providers: this.providers,
      locale: this.locale,
      view: this.view,
      path: this.path,
      entries: this.entries,
      next: this.next,
      loading: this.loading,
      error: this.error,
      query: this.query,
      opening: this.opening,
      progress: this.progress,
      focusIndex: this.focusIndex,
      accepted: (entry) => this.accepted(entry),
      select: (index, entry) => {
        this.focusIndex = index, this.activate(entry);
      },
      show: (view) => this.show(view),
      enter: (index) => this.enter(index),
      loadMore: () => {
        this.load(true);
      },
      choose: (id) => {
        this.active = id;
      },
      signIn: () => {
        this.signIn();
      },
      signOut: () => {
        this.signOut();
      },
      search: (event) => this.onSearchInput(event),
      openLink: (event) => {
        event.preventDefault();
        let input = event.currentTarget.querySelector("input");
        input && this.openLink(input.value);
      },
      cancel: () => this.openAbort?.abort(),
      keydown: (event) => this.onKeydown(event)
    };
  }
  render() {
    let p = this.provider;
    if (!p) return nothing;
    let account = p.account(), vm = this.viewModel();
    return account ? renderBrowser(vm, p, account) : renderSignedOut(vm, p);
  }
}, defineCloudFiles = definer("office-ui-cloud-files", () => OfficeUiCloudFiles, [
  defineSearchField
]);

// raw-css:src/files/open-places.css?raw
var open_places_default = `:host {
	display: block;
	min-width: 0;
}
.places {
	display: flex;
	flex-wrap: wrap;
	gap: var(--office-space-1);
	margin-bottom: var(--office-space-4);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
.places button {
	position: relative;
	padding: var(--office-space-2) var(--office-space-3);
	border: 0;
	border-radius: var(--office-radius-sm) var(--office-radius-sm) 0 0;
	background: transparent;
	color: var(--office-muted-foreground);
	font: inherit;
	font-size: var(--office-font-size-md);
	font-weight: var(--office-font-weight-medium);
	cursor: pointer;
}
.places button:hover {
	color: var(--office-foreground);
	box-shadow: inset 0 calc(-1 * var(--office-border-width-thick)) 0 var(--office-border);
}
.places button[aria-selected='true'] {
	color: var(--office-foreground);
}
.places button[aria-selected='true']::after {
	position: absolute;
	right: var(--office-space-2);
	bottom: calc(-1 * var(--office-border-width));
	left: var(--office-space-2);
	height: var(--office-border-width-thick);
	border-radius: var(--office-border-width);
	background: var(--office-accent);
	content: '';
}
.places button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
.panel {
	min-width: 0;
}
slot[hidden] {
	display: none;
}
@media (forced-colors: active) {
	.places button[aria-selected='true']::after {
		background: Highlight;
	}
}
`;

// src/files/open-places.ts
var DEFAULT_OPEN_PLACES_LABELS = {
  thisDevice: "This device",
  places: "Places"
}, DEVICE_PLACE = "device", KEY_STEPS = {
  ArrowLeft: -1,
  ArrowRight: 1,
  ArrowUp: -1,
  ArrowDown: 1
}, OfficeUiOpenPlaces = class extends OfficeElement {
  static styles = controlStyles(open_places_default);
  static properties = {
    providers: { attribute: false },
    accept: { attribute: false },
    labels: { attribute: false },
    locale: { type: String },
    selected: { type: String }
  };
  constructor() {
    super(), this.providers = [], this.accept = void 0, this.labels = {}, this.locale = void 0, this.selected = DEVICE_PLACE;
  }
  get places() {
    let thisDevice = this.labels.thisDevice ?? DEFAULT_OPEN_PLACES_LABELS.thisDevice;
    return [
      { id: DEVICE_PLACE, label: thisDevice },
      ...this.providers.map((provider) => ({ id: provider.id, label: provider.label }))
    ];
  }
  /** The place shown: the chosen one while it still exists, else This device. */
  get place() {
    return this.places.some((place2) => place2.id === this.selected) ? this.selected : DEVICE_PLACE;
  }
  choose(id, focus = false) {
    id !== this.place && (this.selected = id, this.fire("office-open-place-change", { place: id })), focus && this.updateComplete.then(
      () => this.renderRoot.querySelector(`[data-place="${CSS.escape(id)}"]`)?.focus()
    );
  }
  onKeydown(event) {
    let { places } = this, index = places.findIndex((place2) => place2.id === this.place), next = event.key === "Home" ? 0 : event.key === "End" ? places.length - 1 : event.key in KEY_STEPS ? (index + KEY_STEPS[event.key] + places.length) % places.length : -1;
    next < 0 || (event.preventDefault(), this.choose(places[next].id, true));
  }
  render() {
    if (!this.providers.length) return html`<slot></slot>`;
    let current = this.place, provider = this.providers.find((candidate) => candidate.id === current);
    return html`<div
				class="places"
				role="tablist"
				aria-label=${this.labels.places ?? DEFAULT_OPEN_PLACES_LABELS.places}
				@keydown=${this.onKeydown}
				>${this.places.map(
      (place2) => html`<button
							type="button"
							role="tab"
							id=${`place-${place2.id}`}
							data-place=${place2.id}
							aria-selected=${place2.id === current ? "true" : "false"}
							aria-controls="panel"
							tabindex=${place2.id === current ? 0 : -1}
							@click=${() => this.choose(place2.id)}
							>${place2.label}</button
						>`
    )}</div
			><div id="panel" class="panel" role="tabpanel" aria-labelledby=${`place-${current}`}
				>${provider ? html`<office-ui-cloud-files
								.providers=${[provider]}
								.accept=${this.accept ?? ["docx", "xlsx", "pptx", "vsdx"]}
								.labels=${this.labels}
								.locale=${this.locale}
							></office-ui-cloud-files>` : nothing}<slot ?hidden=${provider !== void 0}></slot
			></div>`;
  }
}, defineOpenPlaces = definer("office-ui-open-places", () => OfficeUiOpenPlaces, [
  defineCloudFiles
]);

// raw-css:src/files/connected-services.css?raw
var connected_services_default = `:host {
	display: block;
	min-width: 0;
	color: var(--office-foreground);
}
.heading {
	margin: 0;
	font-size: var(--office-font-size-lg);
	font-weight: var(--office-font-weight-bold);
}
.description {
	margin: var(--office-space-1) 0 var(--office-space-3);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-md);
}
.services {
	display: grid;
	gap: var(--office-space-2);
	margin: 0;
	padding: 0;
	list-style: none;
}
.service {
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	padding: var(--office-space-3);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-surface);
}
.badge {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	flex: none;
	width: var(--office-control-height);
	height: var(--office-control-height);
	border-radius: var(--office-radius-sm);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
	font-weight: var(--office-font-weight-bold);
}
.details {
	display: grid;
	flex: 1;
	min-width: 0;
}
.name {
	font-weight: var(--office-font-weight-bold);
}
.account,
.managed {
	overflow: hidden;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
	text-overflow: ellipsis;
	white-space: nowrap;
}
.error {
	color: var(--office-danger);
	font-size: var(--office-font-size-sm);
}
button {
	flex: none;
	min-height: var(--office-control-height);
	padding: 0 var(--office-space-3);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: inherit;
	cursor: pointer;
}
button.primary {
	border-color: var(--office-accent);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
button:hover:not(:disabled) {
	background: var(--office-backstage-item-hover);
}
button.primary:hover:not(:disabled) {
	background: var(--office-accent-hover);
}
button:disabled {
	cursor: default;
	opacity: 0.6;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (max-width: 30rem) {
	.service {
		flex-wrap: wrap;
	}
}
`;

// src/files/connected-services.ts
var DEFAULT_CONNECTED_SERVICES_LABELS = {
  heading: "Connected services",
  description: "Link your storage to open and save files from every app.",
  notConnected: "Not connected",
  connect: "Connect",
  disconnect: "Disconnect",
  managed: "Managed by your organization",
  failed: "Could not update {provider}. Try again."
}, OfficeUiConnectedServices = class extends OfficeElement {
  static styles = controlStyles(connected_services_default);
  static properties = {
    providers: { attribute: false },
    labels: { attribute: false },
    headingLevel: { type: Number, attribute: "heading-level" },
    busy: { state: true },
    failed: { state: true }
  };
  subscriptions = [];
  constructor() {
    super(), this.providers = [], this.labels = {}, this.headingLevel = 2, this.busy = null, this.failed = null;
  }
  connectedCallback() {
    super.connectedCallback(), this.subscribe();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.unsubscribe();
  }
  willUpdate(changed) {
    changed.has("providers") && this.isConnected && this.subscribe();
  }
  label(key, provider) {
    let text = this.labels[key] ?? DEFAULT_CONNECTED_SERVICES_LABELS[key];
    return provider ? text.replaceAll("{provider}", provider.label) : text;
  }
  subscribe() {
    this.unsubscribe();
    for (let provider of this.providers)
      this.subscriptions.push(provider.subscribe?.(() => this.requestUpdate()) ?? (() => {
      }));
  }
  unsubscribe() {
    for (let stop of this.subscriptions.splice(0)) stop();
  }
  async toggle(provider) {
    let connect = !provider.account();
    this.busy = provider.id, this.failed = null;
    try {
      connect ? await provider.signIn() : await provider.signOut?.(), this.fire("office-connected-service-change", {
        providerId: provider.id,
        connected: !!provider.account()
      });
    } catch {
      this.failed = provider.id;
    } finally {
      this.busy = null, this.requestUpdate();
    }
  }
  row(provider) {
    let account = provider.account(), busy = this.busy === provider.id, action = account ? provider.signOut ? this.label("disconnect") : null : this.label("connect");
    return html`<li class="service" data-provider=${provider.id}>
			<span class="badge" aria-hidden="true">${provider.label.slice(0, 1)}</span>
			<span class="details">
				<span class="name">${provider.label}</span>
				<span class="account"
					>${account ? `${account.name}${account.email && account.email !== account.name ? ` (${account.email})` : ""}` : this.label("notConnected")}</span
				>
				${this.failed === provider.id ? html`<span class="error" role="alert">${this.label("failed", provider)}</span>` : nothing}
			</span>
			${action ? html`<button
							type="button"
							class=${account ? "secondary" : "primary"}
							?disabled=${busy}
							aria-busy=${busy ? "true" : "false"}
							aria-label=${`${action} ${provider.label}`}
							@click=${() => {
      this.toggle(provider);
    }}
						>
							${action}
						</button>` : html`<span class="managed">${this.label("managed")}</span>`}
		</li>`;
  }
  render() {
    if (!this.providers.length) return nothing;
    let level = Math.min(6, Math.max(1, Math.round(this.headingLevel) || 2));
    return html`<section aria-labelledby="heading">
			<div id="heading" class="heading" role="heading" aria-level=${level}
				>${this.label("heading")}</div
			>
			<p class="description">${this.label("description")}</p>
			<ul class="services">
				${this.providers.map((provider) => this.row(provider))}
			</ul>
		</section>`;
  }
}, defineConnectedServices = definer(
  "office-ui-connected-services",
  () => OfficeUiConnectedServices
);

// src/files/save-progress-label.ts
var SAVE_PROGRESS_TEXT = {
  /** Before any fragment is confirmed; most files upload in one request, so this is common. */
  uploadingStart: "Saving\u2026",
  uploading: "Saving\u2026 {percent}%",
  checking: "Checking for changes\u2026",
  downloading: "Getting the latest version\u2026 {percent}%",
  downloadingUnknown: "Getting the latest version\u2026",
  merging: "Combining edits\u2026"
}, percent = (loaded, total) => String(Math.max(0, Math.min(100, Math.round(loaded / total * 100))));
function saveProgressLabel(progress, t = (text) => text) {
  switch (progress.phase) {
    case "uploading":
      return progress.loaded > 0 && progress.total > 0 ? t(SAVE_PROGRESS_TEXT.uploading).replace(
        "{percent}",
        percent(progress.loaded, progress.total)
      ) : t(SAVE_PROGRESS_TEXT.uploadingStart);
    case "checking":
      return t(SAVE_PROGRESS_TEXT.checking);
    case "downloading":
      return progress.total ? t(SAVE_PROGRESS_TEXT.downloading).replace(
        "{percent}",
        percent(progress.loaded, progress.total)
      ) : t(SAVE_PROGRESS_TEXT.downloadingUnknown);
    case "merging":
      return t(SAVE_PROGRESS_TEXT.merging);
  }
}
function saveProgressStepChanged(previous, next) {
  return !previous || previous.phase !== next.phase ? true : (next.phase === "uploading" || next.phase === "downloading") && (previous.phase === "uploading" || previous.phase === "downloading") && next.total && previous.total ? Math.floor(next.loaded / next.total * 10) !== Math.floor(previous.loaded / previous.total * 10) : false;
}

// raw-css:src/chrome/find-bar.css?raw
var find_bar_default = `:host {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
	min-height: var(--office-find-bar-height);
	padding: var(--office-space-1) var(--office-space-2) var(--office-space-1) var(--office-space-3);
	border-bottom: var(--office-border-width) solid var(--office-border);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: var(--office-font-size-sm) var(--office-font);
}
:host(:not([open])) {
	display: none;
}
.find-content {
	flex: 1;
	min-width: 0;
}
.replace-fields {
	display: flex;
	align-items: center;
	flex-wrap: wrap;
	gap: var(--office-space-2);
	margin-top: var(--office-space-2);
}
.replace-fields label {
	flex: 0 1 auto;
}
.replace-fields label:first-child {
	flex: 1;
}
.replace-fields textarea {
	min-width: var(--office-find-replace-field-min-width);
	width: 100%;
	box-sizing: border-box;
	min-height: var(--office-input-height);
	padding: var(--office-space-1);
	font: inherit;
	color: inherit;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
}
.replace-fields office-ui-select {
	min-width: var(--office-find-replace-select-min-width);
}
.find-error {
	color: var(--office-danger);
	margin-bottom: 0;
}
[role='search'] {
	display: flex;
	flex: 1;
	align-items: center;
	gap: var(--office-space-1);
	min-width: 0;
	max-width: var(--office-find-max-width);
}
label {
	display: flex;
	flex: 1;
	align-items: center;
	gap: var(--office-space-1-5);
	min-width: 0;
}
input {
	flex: 1;
	min-width: 0;
	min-height: var(--office-input-height);
	padding: var(--office-space-0) var(--office-space-1-5);
	font: inherit;
	color: inherit;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
}
button {
	min-height: var(--office-input-height);
	padding: var(--office-space-0) var(--office-space-2);
	font: inherit;
	color: inherit;
	cursor: pointer;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
}
button:disabled {
	opacity: 0.5;
	cursor: default;
}
.status {
	flex: 1;
	min-width: 0;
	overflow: hidden;
	white-space: nowrap;
	text-overflow: ellipsis;
	color: var(--office-muted-foreground);
}
.close {
	margin-inline-start: auto;
	width: var(--office-target-size);
	padding: 0;
	border-color: transparent;
	background: transparent;
	font-size: var(--office-font-size-xl);
	line-height: 1;
}
input:focus-visible,
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
@media (max-width: 760px) {
	:host {
		flex-wrap: wrap;
	}
	[role='search'] {
		flex-wrap: wrap;
	}
}
`;
function findReplaceFields(state) {
  return html`<div class="replace-fields">
		<label
			>Replace with
			<textarea
				rows="2"
				aria-label="Replace with"
				spellcheck="false"
				maxlength=${ifDefined(state.replacementMaxlength > 0 ? String(state.replacementMaxlength) : void 0)}
				.value=${live(state.replacement)}
				?disabled=${state.disabled}
				@input=${(event) => state.options({ replacement: event.target.value })}
			></textarea>
		</label>
		<label
			>Search in
			<office-ui-select
				aria-label="Search scope"
				.value=${state.scope}
				.options=${state.scopeOptions}
				?disabled=${state.disabled}
				@change=${(event) => state.options({ scope: event.currentTarget.value })}
			></office-ui-select
		></label>
		<label class="match-case"
			><office-ui-checkbox
				aria-label="Match case"
				.checked=${state.matchCase}
				?disabled=${state.disabled || state.matchCaseDisabled}
				@change=${(event) => state.options({ matchCase: event.currentTarget.checked })}
			></office-ui-checkbox
			>Match case</label
		>
		<button
			type="button"
			data-action="replace"
			?disabled=${state.disabled || state.replaceDisabled}
			@click=${() => state.replace("current")}
			>Replace</button
		>
		<button
			type="button"
			data-action="replace-all"
			?disabled=${state.disabled || state.replaceAllDisabled}
			@click=${() => state.replace("all")}
			>Replace All</button
		>
	</div>`;
}

// src/chrome/find-bar.ts
var OfficeUiFindBar = class extends OfficeElement {
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(find_bar_default);
  static properties = {
    open: flag,
    disabled: flag,
    navigationDisabled: { attribute: "navigation-disabled", ...flag },
    label: { type: String },
    inputLabel: { attribute: "input-label", type: String },
    placeholder: { type: String },
    maxlength: { type: String },
    previousLabel: { attribute: "previous-label", type: String },
    nextLabel: { attribute: "next-label", type: String },
    closeLabel: { attribute: "close-label", type: String },
    value: { attribute: false },
    status: { attribute: false },
    statusTitle: { attribute: false },
    replaceMode: { attribute: "replace-mode", ...flag },
    replacement: { attribute: false },
    replacementMaxlength: { attribute: "replacement-maxlength", type: Number },
    scope: { attribute: false },
    scopeOptions: { attribute: false },
    matchCase: { attribute: "match-case", ...flag },
    matchCaseDisabled: { attribute: "match-case-disabled", ...flag },
    replaceDisabled: { attribute: "replace-disabled", ...flag },
    replaceAllDisabled: { attribute: "replace-all-disabled", ...flag },
    error: { attribute: false }
  };
  constructor() {
    super(), this.open = false, this.disabled = false, this.navigationDisabled = false, this.label = null, this.inputLabel = null, this.placeholder = null, this.maxlength = null, this.previousLabel = null, this.nextLabel = null, this.closeLabel = null, this.value = "", this.status = "", this.statusTitle = "", this.replaceMode = false, this.replacement = "", this.replacementMaxlength = 0, this.scope = "", this.scopeOptions = [], this.matchCase = true, this.matchCaseDisabled = false, this.replaceDisabled = false, this.replaceAllDisabled = false, this.error = "", this.addEventListener("keydown", (event) => {
      event.key === "Escape" && !event.defaultPrevented && this.onKey(event);
    });
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  /** Open, focus the field and select its query. */
  show() {
    this.open = true, this.input?.focus(), this.input?.select();
  }
  /** Close and emit `office-find-close`. */
  close() {
    present(this.open) && (this.open = false, this.fire("office-find-close", {}));
  }
  step(direction) {
    present(this.navigationDisabled) || this.fire("office-find-step", { direction });
  }
  onInput(event) {
    this.value = event.target.value, this.fire("office-find-input", { query: this.value });
  }
  onKey(event) {
    event.isComposing || (event.key === "Enter" ? (event.preventDefault(), this.step(event.shiftKey ? "previous" : "next")) : event.key === "Escape" && (event.preventDefault(), event.stopPropagation(), this.value ? (this.value = "", this.fire("office-find-input", { query: "" }), present(this.replaceMode) || this.input?.focus()) : this.close()));
  }
  replaceOptions(next) {
    present(this.disabled) || (next.replacement !== void 0 && (this.replacement = next.replacement), next.scope !== void 0 && (this.scope = next.scope), next.matchCase !== void 0 && !present(this.matchCaseDisabled) && (this.matchCase = next.matchCase), this.fire("office-find-options", {
      replacement: this.replacement,
      scope: this.scope,
      matchCase: this.matchCase
    }));
  }
  render() {
    let max = Number(this.maxlength), disabled = present(this.disabled), stuck = present(this.navigationDisabled) || disabled, close = this.closeLabel ?? "Close Find";
    return html`
			<div class="find-content">
				<div role="search" aria-label=${this.label ?? "Find"}>
					<label>
						Find
						<input
							type="search"
							autocomplete="off"
							spellcheck="false"
							aria-describedby="status"
							aria-label=${this.inputLabel ?? "Find"}
							placeholder=${this.placeholder ?? ""}
							maxlength=${ifDefined(Number.isInteger(max) && max > 0 ? String(max) : void 0)}
							.value=${live(this.value)}
							?disabled=${disabled}
							@input=${this.onInput}
							@keydown=${this.onKey}
						/>
					</label>
					<button
						type="button"
						data-action="previous"
						aria-label=${this.previousLabel ?? "Previous result"}
						?disabled=${stuck}
						@click=${() => this.step("previous")}
						>Previous</button
					>
					<button
						type="button"
						data-action="next"
						aria-label=${this.nextLabel ?? "Next result"}
						?disabled=${stuck}
						@click=${() => this.step("next")}
						>Next</button
					>
					<span
						id="status"
						class="status"
						role="status"
						aria-live="polite"
						aria-atomic="true"
						title=${this.statusTitle}
						>${this.status}</span
					>
				</div>
				${present(this.replaceMode) ? findReplaceFields({
      replacement: this.replacement,
      replacementMaxlength: this.replacementMaxlength,
      scope: this.scope,
      scopeOptions: this.scopeOptions,
      matchCase: this.matchCase,
      matchCaseDisabled: present(this.matchCaseDisabled),
      disabled,
      replaceDisabled: present(this.replaceDisabled),
      replaceAllDisabled: present(this.replaceAllDisabled),
      options: (next) => this.replaceOptions(next),
      replace: (mode) => {
        !disabled && !present(mode === "current" ? this.replaceDisabled : this.replaceAllDisabled) && this.fire("office-find-replace", { mode });
      }
    }) : null}
				${this.error ? html`<p class="find-error" role="alert">${this.error}</p>` : null}
			</div>
			<button
				type="button"
				class="close"
				data-action="close"
				aria-label=${close}
				title="${close} (Esc)"
				@click=${this.close}
				>×</button
			>
		`;
  }
}, defineFindBar = definer("office-ui-find-bar", () => OfficeUiFindBar);

// raw-css:src/chrome/print-preview.css?raw
var print_preview_default = `:host {
	display: block;
	max-width: var(--office-print-preview-width);
	font: var(--office-font-size-sm) var(--office-font);
	color: var(--office-foreground);
}
.sheet {
	padding: var(--office-space-3);
	border: var(--office-border-width) solid var(--office-border);
	background: var(--office-paper);
	box-shadow: var(--office-shadow-sm);
}
.sheet > * {
	display: block;
	width: 100%;
	height: auto;
}
.empty {
	color: var(--office-muted-foreground);
}
.nav {
	display: flex;
	align-items: center;
	justify-content: center;
	gap: var(--office-space-2);
	margin-top: var(--office-space-2);
}
.nav[hidden] {
	display: none;
}
button {
	min-width: var(--office-target-size);
	min-height: var(--office-target-size);
	font: inherit;
	color: inherit;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
	cursor: pointer;
}
button:disabled {
	opacity: 0.5;
	cursor: default;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
`;

// src/chrome/print-preview.ts
var OfficeUiPrintPreview = class extends OfficeElement {
  static styles = controlStyles(print_preview_default);
  static properties = {
    // `pages` clamps the index and `index` clamps itself to the pages, so both have accessors.
    label: { type: String },
    emptyLabel: { attribute: "empty-label", type: String }
  };
  list = [];
  current = 0;
  clone;
  constructor() {
    super(), this.label = null, this.emptyLabel = null;
  }
  get pages() {
    return this.list;
  }
  set pages(value) {
    this.list = value, this.current = Math.min(this.current, Math.max(0, value.length - 1)), this.requestUpdate("pages");
  }
  get index() {
    return this.current;
  }
  set index(value) {
    let next = Math.max(0, Math.min(this.list.length - 1, Math.trunc(value) || 0));
    next !== this.current && (this.current = next, this.requestUpdate("index"));
  }
  go(index) {
    let before = this.current;
    this.index = index, this.current !== before && this.fire("office-print-preview-page", { index: this.current });
  }
  /** The shown page is an inert copy: no tabindex, no inline style. */
  willUpdate(changed) {
    if (!changed.has("pages") && !changed.has("index") && this.clone !== void 0)
      return;
    let page = this.list[this.current];
    if (!page) {
      this.clone = void 0;
      return;
    }
    let clone = this.ownerDocument.importNode(page, true);
    clone instanceof Element && (clone.removeAttribute("style"), clone.removeAttribute("tabindex"), clone.querySelectorAll("[tabindex]").forEach((node) => node.removeAttribute("tabindex"))), this.clone = clone;
  }
  render() {
    let total = this.list.length, label = this.label ?? "Print preview";
    return html`
			<div
				class="sheet"
				role="img"
				aria-label=${total > 1 ? `${label}, page ${this.current + 1} of ${total}` : label}
				>${this.clone ?? html`<p class="empty">${this.emptyLabel ?? "Nothing to print."}</p>`}</div
			>
			<div class="nav" ?hidden=${total < 2}>
				<button
					type="button"
					aria-label="Previous page"
					?disabled=${this.current === 0}
					@click=${() => this.go(this.current - 1)}
					>‹</button
				>
				<span>${this.current + 1} of ${total}</span>
				<button
					type="button"
					aria-label="Next page"
					?disabled=${this.current >= total - 1}
					@click=${() => this.go(this.current + 1)}
					>›</button
				>
			</div>
		`;
  }
}, definePrintPreview = definer("office-ui-print-preview", () => OfficeUiPrintPreview);

// src/ribbon/auto-collapse.ts
var SHORT_VIEWPORT_MEDIA = "(max-height: 500px)";
function resolveCollapsed(shortViewport, userChoice) {
  return userChoice ?? shortViewport;
}

// src/ribbon/ribbon-tab-cue-loader.ts
var RibbonTabCueLoader = class {
  controller;
  ribbon;
  load;
  constructor(ribbon, load = () => import('./ribbon-tab-cue-X3TCVZSJ.js')) {
    this.ribbon = ribbon, this.load = load;
  }
  ensure() {
    if (this.controller || !this.ribbon.hasAttribute("overflow-label")) return;
    let controller = this.controller = new AbortController(), { signal } = controller;
    this.load().then(
      ({ wireRibbonTabCue }) => {
        signal.aborted || signal.addEventListener("abort", wireRibbonTabCue(this.ribbon), { once: true });
      },
      () => {
        this.controller === controller && (this.controller = void 0);
      }
    );
  }
  stop() {
    this.controller?.abort(), this.controller = void 0;
  }
};

// src/ribbon/ribbon-tab-model.ts
function tabsFromItems(items) {
  return items.map((item) => ({
    id: item.id,
    label: item.label,
    contextual: item.contextual === true,
    ...item.keytip ? { keytip: item.keytip } : {},
    ...item.title ? { title: item.title } : {}
  }));
}
function tabsFromPanels(panels) {
  return panels.map((panel) => {
    let id = panel.dataset.ribbonTab;
    return panel.setAttribute("role", "tabpanel"), panel.setAttribute("aria-label", panel.dataset.label ?? id), {
      id,
      label: panel.dataset.label ?? id,
      contextual: panel.dataset.contextual !== void 0,
      ...panel.dataset.tabKeytip ? {
        keytip: panel.dataset.tabKeytip,
        ...panel.id ? { keytipPanel: panel.id } : {}
      } : {}
    };
  });
}
function tabForKey(tabs, at, key) {
  if (key === "Home") return tabs[0];
  if (key === "End") return tabs.at(-1);
  let step = { ArrowRight: 1, ArrowLeft: -1 }[key];
  return step ? tabs[(at + step + tabs.length) % tabs.length] : void 0;
}
function revealTab(active) {
  let list2 = active?.parentElement;
  if (!active || !list2 || list2.scrollWidth <= list2.clientWidth) return;
  let tab = active.getBoundingClientRect(), view = list2.getBoundingClientRect();
  tab.left < view.left ? list2.scrollLeft -= view.left - tab.left : tab.right > view.right && (list2.scrollLeft += tab.right - view.right);
}

// raw-css:src/ribbon/ribbon-tabs.css?raw
var ribbon_tabs_default = `:host {
	display: block;
	min-width: 0;
}
.head {
	display: flex;
	align-items: stretch;
	min-width: 0;
	border-bottom: var(--office-border-width) solid var(--office-border);
}
.file {
	flex: none;
	min-height: var(--office-ribbon-tab-height);
	margin: 0 var(--office-space-1) 0 0;
	padding: var(--office-space-1-5) var(--office-space-4);
	border: 0;
	border-radius: 0;
	background: var(--office-accent);
	color: var(--office-accent-foreground);
	font: inherit;
	font-size: var(--office-font-size);
	cursor: pointer;
}
.file:hover {
	background: var(--office-accent-hover);
}
.file[hidden] {
	display: none;
}
[role='tablist'] {
	display: flex;
	flex: 0 1 auto;
	align-items: stretch;
	min-width: 0;
	overflow-x: auto;
	scrollbar-width: none;
	scroll-snap-type: x proximity;
	scroll-padding-inline: var(--office-space-4);
	overscroll-behavior-x: contain;
	-webkit-overflow-scrolling: touch;
}
[role='tablist']::-webkit-scrollbar {
	display: none;
}
[role='tab'] {
	scroll-snap-align: start;
	position: relative;
	flex: none;
	min-height: var(--office-ribbon-tab-height);
	padding: var(--office-space-1-5) var(--office-space-3);
	border: 0;
	border-radius: 0;
	background: transparent;
	color: var(--office-muted-foreground);
	font: inherit;
	font-size: var(--office-font-size);
	cursor: pointer;
}
[role='tab']:hover {
	color: var(--office-foreground);
	background: var(--office-surface);
}
/*
 * When the tabs do not fit (a phone, or a host's add-in tabs) the strip scrolls: the edge with more
 * tabs fades out and the chevron in the end slot pages through them (ribbon-tab-cue.ts sets the
 * attributes). A tab under the fade stays focusable; the arrow keys scroll it into view. The fade is
 * as wide as the chevron (a target); a mask reads only alpha, so its opaque stop is plain black.
 */
:host([data-tabs-end]) [role='tablist'] {
	mask-image: linear-gradient(to right, black calc(100% - var(--office-target-size)), transparent);
}
:host([data-tabs-start]) [role='tablist'] {
	mask-image: linear-gradient(to left, black calc(100% - var(--office-target-size)), transparent);
}
:host([data-tabs-start][data-tabs-end]) [role='tablist'] {
	mask-image: linear-gradient(
		to right,
		transparent,
		black var(--office-target-size),
		black calc(100% - var(--office-target-size)),
		transparent
	);
}
[role='tab'][aria-selected='true'] {
	color: var(--office-accent-ink);
}
[role='tab'][aria-selected='true']::after {
	content: '';
	position: absolute;
	inset: auto 0 0;
	height: var(--office-tab-indicator-width);
	background: var(--office-accent);
}
[role='tab'][data-contextual],
[role='tab'][data-contextual][aria-selected='true'] {
	color: var(--office-ribbon-contextual);
}
[role='tab'][data-contextual][aria-selected='true']::after {
	background: var(--office-ribbon-contextual);
}
[role='tab']:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
/* The File tab is filled with the accent, and \`--office-ring\` is a shade of the accent: the ring
   was drawn in the colour it sat on, so focus showed nothing at all. */
.file:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring-on-accent);
	outline-offset: calc(-1 * var(--office-focus-width));
}
slot[name='end'] {
	display: flex;
	flex: none;
}
::slotted(.tab-scroll-more) {
	flex: none;
	align-self: center;
	inline-size: var(--office-target-size);
	block-size: var(--office-target-size);
	margin-inline: var(--office-space-1);
	padding: 0;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size-lg);
	cursor: pointer;
}
::slotted(.tab-scroll-more[hidden]) {
	display: none;
}
::slotted(.tab-scroll-more:focus-visible) {
	outline: var(--office-focus-width) solid var(--office-ring);
}
::slotted([slot='search']) {
	align-self: center;
}
/* The auto start margin keeps the actions, and the collapse button after them, at the right end of
   the tab row even while the slot is empty. */
slot[name='actions'] {
	display: flex;
	flex: none;
	align-items: center;
	gap: var(--office-space-1);
	margin-inline: auto var(--office-space-1);
}

.collapse {
	flex: none;
	align-self: center;
	width: var(--office-target-size);
	height: var(--office-target-size);
	margin-inline: 0 var(--office-space-1);
	padding: 0;
	border: 0;
	border-radius: var(--office-radius-sm);
	background: none;
	color: var(--office-muted-foreground);
	cursor: pointer;
}
.collapse[hidden] {
	display: none;
}
.collapse:hover {
	background: var(--office-surface);
}
.collapse:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
}
.collapse .glyph {
	width: var(--office-icon-size);
	height: var(--office-icon-size);
	fill: none;
	stroke: currentColor;
	stroke-width: 1.5;
	transform: rotate(90deg);
}
.collapse[aria-pressed='true'] .glyph {
	transform: rotate(-90deg);
}
:host([collapsed][peek]) {
	position: relative;
}
:host([collapsed][peek]) ::slotted([data-ribbon-tab]:not([hidden])) {
	position: absolute;
	inset: 100% 0 auto;
	z-index: 60;
	border-bottom: var(--office-border-width) solid var(--office-border);
	background: var(--office-background);
	box-shadow: var(--office-shadow);
}

@media (max-width: 760px), (pointer: coarse) {
	.file,
	[role='tab'] {
		min-height: var(--office-target-size-touch);
	}
	[role='tab'] {
		min-width: var(--office-target-size-touch);
	}
}
@media (pointer: coarse) {
	.collapse {
		width: var(--office-target-size-touch);
		height: var(--office-target-size-touch);
	}
}
@media (max-width: 760px), (pointer: coarse) {
	.file {
		min-width: var(--office-ribbon-file-min-width);
	}
}
/* A phone portrait row cannot hold the tabs and the actions: the tabs keep the first row (File, a
   scrolling tab strip and its chevron) and the actions wrap under them. The strip has no basis, so
   the chevron never wraps onto a row of its own; the zero-height break ends the first row. */
@media (max-width: 520px) {
	.head {
		flex-wrap: wrap;
	}
	.head::after {
		content: '';
		order: 1;
		flex-basis: 100%;
	}
	[role='tablist'] {
		flex: 1 1 0;
	}
	slot[name='actions'] {
		order: 2;
	}
	.collapse {
		order: 3;
	}
}
@media (forced-colors: active) {
	.file {
		border: var(--office-border-width) solid ButtonText;
	}
	[role='tab'][aria-selected='true'],
	[role='tab'][data-contextual][aria-selected='true'] {
		color: CanvasText;
	}
	[role='tab'][aria-selected='true']::after,
	[role='tab'][data-contextual][aria-selected='true']::after {
		background: Highlight;
	}
}
`;

// src/ribbon/ribbon-tabs.ts
var OfficeUiRibbon = class extends OfficeElement {
  static styles = controlStyles(ribbon_tabs_default);
  static properties = {
    // The default selection is the first panel, so `selected` has an accessor below.
    selected: { type: String, noAccessor: true },
    label: { type: String },
    fileLabel: { attribute: "file-label", type: String },
    noFile: { attribute: "no-file", ...flag },
    fileExpanded: { attribute: "file-expanded", type: String },
    fileKeytip: { attribute: "file-keytip", type: String },
    collapsible: flag,
    collapsed: flag,
    peek: flag,
    collapseLabel: { attribute: "collapse-label", type: String },
    items: { attribute: false },
    tabs: { state: true }
  };
  tabCue = new RibbonTabCueLoader(this);
  chosen = null;
  constructor() {
    super(), this.label = null, this.fileLabel = null, this.noFile = false, this.fileExpanded = null, this.fileKeytip = null, this.collapsible = false, this.collapsed = false, this.peek = false, this.collapseLabel = null, this.items = null, this.tabs = [];
  }
  get selected() {
    if (this.items)
      return this.items.some((item) => item.id === this.chosen) ? this.chosen ?? "" : "";
    let shown = this.shown();
    return shown.find((panel) => panel.dataset.ribbonTab === this.chosen)?.dataset.ribbonTab ?? shown[0]?.dataset.ribbonTab ?? "";
  }
  set selected(tab) {
    this.chosen = tab, this.reflectAttribute("selected", tab, {}), this.requestUpdate("selected");
  }
  /**
   * Focus the File button (for example when the backstage it opened closes); the selected tab
   * when `no-file` removed File.
   */
  focusFile() {
    let file = this.fileButton();
    file ? file.focus() : this.focusTab();
  }
  /** Focus the selected tab. */
  focusTab() {
    this.renderRoot.querySelector('[role="tab"][aria-selected="true"]')?.focus();
  }
  /** The rendered tab button of `tab`, or null before the first render. */
  tabButton(tab) {
    return this.renderRoot.querySelector(`[role="tab"][data-tab="${tab}"]`);
  }
  /** The rendered File button, or null before the first render and while `no-file` hides it. */
  fileButton() {
    return this.noFile ? null : this.renderRoot.querySelector(".file");
  }
  /**
   * Hide or show the tab of panel `tab` for one reason (`contextual`, `custom`, ...). The tab shows
   * only while no reason hides it, so a table's tools and a customisation do not undo each other.
   */
  setTabHidden(tab, reason, hidden) {
    let panel = this.panels().find((item) => item.dataset.ribbonTab === tab);
    if (!panel) return;
    let reasons = new Set((panel.dataset.tabHiddenBy ?? "").split(" ").filter(Boolean));
    hidden ? reasons.add(reason) : reasons.delete(reason), reasons.size ? panel.dataset.tabHiddenBy = [...reasons].join(" ") : delete panel.dataset.tabHiddenBy, panel.toggleAttribute("data-tab-hidden", reasons.size > 0);
  }
  panels() {
    return [...this.children].filter(
      (child) => child instanceof HTMLElement && !!child.dataset.ribbonTab
    );
  }
  /** The panels that have a tab: those not marked `data-tab-hidden`. */
  shown() {
    return this.panels().filter((panel) => panel.dataset.tabHidden === void 0);
  }
  /** Read the tabs off the panels (on connection and whenever the slotted panels change). */
  build() {
    this.tabs = this.items ? tabsFromItems(this.items) : tabsFromPanels(this.shown());
  }
  /** The user's own collapse choice; it wins over the automatic one on short viewports. */
  userCollapsed;
  shortQuery;
  /** Collapses to the tab row on a short viewport (phone landscape) unless the user chose. */
  applyAuto = () => {
    if (!this.collapsible) return;
    let next = resolveCollapsed(this.shortQuery?.matches ?? false, this.userCollapsed);
    next !== this.collapsed && (this.collapsed = next, this.peek = false);
  };
  setCollapsed(value) {
    this.userCollapsed = value, value !== this.collapsed && (this.collapsed = value, this.peek = false, this.fire("office-ribbon-collapse", { collapsed: value }));
  }
  onOutside = (event) => {
    event.composedPath().includes(this) || (this.peek = false);
  };
  onTabDoubleClick(event) {
    this.collapsible && event.target.closest?.('[role="tab"]') && this.setCollapsed(!this.collapsed);
  }
  /** A command run from an overlaid panel closes it; a menu opener keeps it open. */
  onPanelClick(event) {
    if (!this.collapsed || !this.peek) return;
    let button = event.target.closest?.("button");
    button && !button.hasAttribute("aria-haspopup") && !button.closest('[role="tablist"]') && (this.peek = false);
  }
  willUpdate(changed) {
    if (changed.has("items") && this.build(), changed.has("collapsible") && this.applyAuto(), changed.has("peek")) {
      let doc = this.ownerDocument;
      this.peek ? doc.addEventListener("pointerdown", this.onOutside, true) : doc.removeEventListener("pointerdown", this.onOutside, true);
    }
  }
  choose(tab) {
    this.collapsible && this.collapsed && (this.peek = true), !(tab === this.selected && !this.items) && this.fire("office-ribbon-select", { tab }, true) && (this.selected = tab);
  }
  onTabClick(event) {
    let tab = event.target.closest?.('[role="tab"]');
    tab && this.choose(tab.dataset.tab);
  }
  /** Ctrl+F1 and Escape work from anywhere in the ribbon, panels included. */
  onHostKey = (event) => {
    this.collapsible && event.key === "F1" && event.ctrlKey ? (event.preventDefault(), this.setCollapsed(!this.collapsed)) : event.key === "Escape" && this.peek && (this.peek = false);
  };
  onKey(event) {
    let tabs = [...this.renderRoot.querySelectorAll('[role="tab"]')], focused = event.target.closest?.('[role="tab"]'), at = focused ? tabs.indexOf(focused) : tabs.findIndex((tab) => tab.dataset.tab === this.selected), next = tabForKey(tabs, at, event.key);
    if (!next) return;
    event.preventDefault();
    let id = next.dataset.tab;
    this.items?.some((item) => item.id === id && item.activateOnFocus === false) || this.choose(id), this.items ? next.focus() : this.focusTab();
  }
  /** Rebuild the tab row when a panel's label or visibility flag changes. */
  watcher;
  connectedCallback() {
    this.build(), super.connectedCallback(), this.addEventListener("keydown", this.onHostKey), this.shortQuery = this.ownerDocument.defaultView?.matchMedia?.(SHORT_VIEWPORT_MEDIA), this.shortQuery?.addEventListener("change", this.applyAuto), this.tabCue.ensure(), this.applyAuto();
    let Observer = this.ownerDocument.defaultView?.MutationObserver;
    this.watcher = Observer ? new Observer(() => this.build()) : void 0, this.watcher?.observe(this, {
      attributes: true,
      subtree: true,
      attributeFilter: ["data-tab-hidden", "data-label"]
    });
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.removeEventListener("keydown", this.onHostKey), this.watcher?.disconnect(), this.tabCue.stop(), this.shortQuery?.removeEventListener("change", this.applyAuto), this.ownerDocument.removeEventListener("pointerdown", this.onOutside, true), this.watcher = void 0;
  }
  /** The selection and tab row the active tab was last scrolled into view for. */
  revealed;
  /** Exactly one panel shows. */
  updated() {
    let selected = this.selected;
    this.isConnected && this.tabCue.ensure();
    let hideAll = this.collapsed && !this.peek;
    if (!this.items)
      for (let panel of this.panels())
        panel.hidden = hideAll || panel.dataset.ribbonTab !== selected;
    this.revealed?.selected === selected && this.revealed.tabs === this.tabs || (this.revealed = { selected, tabs: this.tabs }, revealTab(this.tabButton(selected)));
  }
  render() {
    let selected = this.selected;
    return html`
			<div class="head" part="head">
				<slot name="quick-access"></slot>
				<button
					class="file"
					part="file"
					type="button"
					aria-haspopup="dialog"
					aria-expanded=${String(this.fileExpanded === "true")}
					data-keytip=${ifDefined(this.noFile ? void 0 : this.fileKeytip ?? void 0)}
					?hidden=${present(this.noFile)}
					@click=${() => this.fire("office-ribbon-file", {})}
					>${this.fileLabel ?? "File"}</button
				>
				<div
					role="tablist"
					part="tabs"
					aria-label=${this.label ?? "Ribbon"}
					@click=${this.onTabClick}
					@keydown=${this.onKey}
					@dblclick=${this.onTabDoubleClick}
				>
					${this.tabs.map(
      (tab) => html`<button
								type="button"
								role="tab"
								id="tab-${tab.id}"
								data-tab=${tab.id}
								data-contextual=${ifDefined(tab.contextual ? "" : void 0)}
								data-keytip=${ifDefined(tab.keytip)}
								data-keytip-panel=${ifDefined(tab.keytipPanel)}
								title=${ifDefined(tab.title)}
								aria-selected=${String(tab.id === selected)}
								tabindex=${tab.id === selected ? 0 : -1}
								>${tab.label}</button
							>`
    )}
				</div>
				<slot name="search"></slot>
				<slot name="end"></slot>
				<slot name="actions" part="actions"></slot>
				<button
					class="collapse"
					part="collapse"
					type="button"
					aria-pressed=${String(this.collapsed)}
					aria-label=${this.collapseLabel ?? "Collapse the ribbon"}
					title=${this.collapseLabel ?? "Collapse the ribbon"}
					?hidden=${!this.collapsible}
					@click=${() => this.setCollapsed(!this.collapsed)}
				>
					${glyph("chevronLeft", "glyph")}
				</button>
			</div>
			<slot @slotchange=${this.build} @click=${this.onPanelClick}></slot>
		`;
  }
}, defineRibbon = definer("office-ui-ribbon", () => OfficeUiRibbon);

// raw-css:src/ribbon/ribbon-actions.css?raw
var ribbon_actions_default = `:host {
	display: inline-flex;
	flex: none;
	align-items: center;
	gap: var(--office-space-1-5);
	padding-inline-start: var(--office-space-2);
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size);
}
[hidden] {
	display: none !important;
}
.glyph {
	flex: none;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
.glyph:not([data-painted]) {
	display: none;
}
.mode {
	position: relative;
	display: inline-flex;
	align-items: center;
	height: var(--office-control-height-md);
}
.mode > .glyph {
	position: absolute;
	inset-inline-start: var(--office-space-2);
	pointer-events: none;
}
.mode-select {
	height: var(--office-control-height-md);
	padding: 0 var(--office-space-1-5) 0 calc(var(--office-space-2) * 2 + var(--office-icon-size-md));
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
	color: var(--office-foreground);
	font: inherit;
	cursor: pointer;
}
button {
	position: relative;
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1-5);
	height: var(--office-control-height-md);
	padding: 0 var(--office-space-2-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: var(--office-foreground);
	font: inherit;
	white-space: nowrap;
	cursor: pointer;
}
.comments:hover {
	background: var(--office-surface);
}
.comments[aria-pressed='true'] {
	background: var(--office-selected);
}
.badge {
	min-width: var(--office-space-4);
	padding: 0 var(--office-space-1);
	border-radius: var(--office-radius-full);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
	font-size: var(--office-font-size-2xs);
	line-height: var(--office-space-4);
	text-align: center;
}
.share {
	padding: 0 var(--office-space-3);
	border-color: var(--office-accent);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
.share:hover,
.share[aria-pressed='true'] {
	/* Darkened here rather than read from --office-accent-hover, which resolves where the theme
	   is installed and so would miss a product's own accent. */
	filter: brightness(0.88);
}
.mode-select:focus-visible,
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
/* Narrow windows keep the icons and drop the labels, as Office's simplified layout does. */
@media (max-width: 900px) {
	.label {
		display: none;
	}
	button {
		padding: 0 var(--office-space-1-5);
	}
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.comments[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// src/ribbon/ribbon-actions.ts
var OfficeUiRibbonActions = class extends OfficeElement {
  static modeEvent = "office-ribbon-mode";
  static commentsEvent = "office-ribbon-comments";
  static shareEvent = "office-ribbon-share";
  static styles = controlStyles(ribbon_actions_default);
  static properties = {
    modes: { attribute: false },
    mode: { type: String },
    modeLabel: { attribute: "mode-label", type: String },
    commentsLabel: { attribute: "comments-label", type: String },
    commentsTitle: { attribute: "comments-title", type: String },
    commentsPressed: { attribute: "comments-pressed", ...flag },
    commentsCount: { attribute: "comments-count", type: Number },
    noComments: { attribute: "no-comments", ...flag },
    shareLabel: { attribute: "share-label", type: String },
    shareTitle: { attribute: "share-title", type: String },
    sharePressed: { attribute: "share-pressed", ...flag },
    noShare: { attribute: "no-share", ...flag }
  };
  constructor() {
    super(), this.modes = [], this.mode = "", this.modeLabel = "Editing mode", this.commentsLabel = "Comments", this.commentsTitle = null, this.commentsPressed = false, this.commentsCount = 0, this.noComments = false, this.shareLabel = "Share", this.shareTitle = null, this.sharePressed = false, this.noShare = false;
  }
  /** The rendered control of a part, or null before the first render. */
  control(part) {
    return this.renderRoot.querySelector(`[part="${part}"]`);
  }
  onMode(event) {
    event.stopPropagation();
    let select = event.target, mode = select.value;
    select.value = this.mode, mode !== this.mode && this.fire(this.events().modeEvent, { mode });
  }
  events() {
    return this.constructor;
  }
  updated() {
    let select = this.control("mode-select");
    select && select.value !== this.mode && (select.value = this.mode);
  }
  render() {
    let modes = this.modes ?? [], count = Number(this.commentsCount) || 0, commentsTitle = this.commentsTitle ?? this.commentsLabel, shareTitle = this.shareTitle ?? this.shareLabel;
    return html`<label class="mode" part="mode" ?hidden=${modes.length === 0}>${glyph("pencil", "glyph")}<select class="mode-select" part="mode-select" aria-label=${this.modeLabel} title=${this.modeLabel} @change=${this.onMode}>${modes.map((option) => html`<option value=${option.value} ?selected=${option.value === this.mode}>${option.label}</option>`)}</select></label><button class="comments" part="comments" type="button" aria-label=${this.commentsLabel} title=${count > 0 ? `${commentsTitle} (${count})` : commentsTitle} aria-pressed=${String(present(this.commentsPressed))} ?hidden=${present(this.noComments)} @click=${() => this.fire(this.events().commentsEvent, {})}>${glyph("message", "glyph")}<span class="label">${this.commentsLabel}</span>${count > 0 ? html`<span class="badge" aria-hidden="true">${count}</span>` : ""}</button><button class="share" part="share" type="button" aria-label=${this.shareLabel} title=${shareTitle} aria-pressed=${String(present(this.sharePressed))} ?hidden=${present(this.noShare)} @click=${() => this.fire(this.events().shareEvent, {})}>${glyph("share", "glyph")}<span class="label">${this.shareLabel}</span></button>`;
  }
}, defineRibbonActions = definer("office-ui-ribbon-actions", () => OfficeUiRibbonActions);

// raw-css:src/ribbon/button.css?raw
var button_default = `:host {
	display: inline-flex;
	vertical-align: middle;
}
button {
	box-sizing: border-box;
	position: relative;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: var(--office-space-1-5);
	min-width: var(--office-target-size);
	min-height: var(--office-target-size);
	padding: 0 var(--office-space-2);
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size-sm);
	cursor: pointer;
	white-space: nowrap;
}
:host([variant='stacked']) button {
	flex-direction: column;
	padding: var(--office-space-1) var(--office-space-2);
}
button:hover:not(:disabled) {
	background: var(--office-surface);
}
button:active:not(:disabled) {
	background: var(--office-selected);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
button[aria-pressed='true'],
button[aria-expanded='true'] {
	border-color: var(--office-accent);
	background: var(--office-surface);
}
:host([active]) button {
	background: var(--office-command-active);
	color: var(--office-accent-ink);
}
button:disabled {
	opacity: 0.5;
	cursor: not-allowed;
}
img.glyph,
svg {
	width: var(--office-icon-size-ml);
	height: var(--office-icon-size-ml);
	flex: none;
	color: var(--office-command-icon-color);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
img.glyph {
	object-fit: contain;
}
svg.glyph:not([data-painted]) {
	display: none;
}
.label[hidden],
.caret[hidden],
.badge[hidden] {
	display: none;
}
/* Office trails a menu chevron after the last line of the label. */
.caret {
	display: inline-block;
	width: var(--office-icon-size-xs);
	height: var(--office-icon-size-xs);
	margin-inline-start: var(--office-space-0);
	vertical-align: middle;
	color: var(--office-muted-foreground);
}
.badge {
	position: absolute;
	top: 0;
	inset-inline-end: 0;
	padding: 0 var(--office-space-0);
	border-radius: var(--office-radius-full);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
	font-size: var(--office-font-size-3xs);
}

/* Large ribbon command: a big glyph above a two-line label. */
:host([size='large']) button {
	flex-direction: column;
	justify-content: flex-start;
	gap: var(--office-space-0);
	min-width: var(--office-command-large-min-width);
	max-width: var(--office-command-large-max-width);
	height: var(--office-command-large-height);
	padding: var(--office-space-0) var(--office-space-1);
	border: 0;
	white-space: normal;
	text-align: center;
	line-height: var(--office-line-height-tight);
}
:host([size='large']) .glyph {
	width: var(--office-command-large-icon);
	height: var(--office-command-large-icon);
}

/* Small ribbon command: icon and label in one row. */
:host([size='small']) button {
	justify-content: flex-start;
	min-width: 0;
	height: var(--office-control-height);
	min-height: var(--office-control-height);
	padding: 0 var(--office-space-1-5);
	border: 0;
	text-align: start;
}
:host([size='small']) .glyph {
	width: var(--office-command-small-icon);
	height: var(--office-command-small-icon);
}

/* Tall, label-less tool tiles (pens, erasers). */
:host([icon-only][tall]) button {
	min-width: var(--office-command-tall-min-width);
	height: var(--office-command-tall-height);
	padding: var(--office-space-1);
}
:host([icon-only][tall]) svg.glyph {
	width: var(--office-command-tall-icon);
	height: var(--office-command-tall-icon);
}
:host([icon-only][tall][active]) button {
	box-shadow: inset 0 0 0 var(--office-border-width) var(--office-accent);
}

@media (pointer: coarse), (max-width: 767px) {
	:host([size='small']) button {
		min-height: var(--office-target-size-touch);
	}
	:host([icon-only]) button {
		min-width: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	button {
		border-color: ButtonText;
		color: ButtonText;
		background: ButtonFace;
	}
	img.glyph,
	svg {
		color: ButtonText;
	}
	button:disabled {
		color: GrayText;
		border-color: GrayText;
	}
	button[aria-pressed='true'],
	button[aria-expanded='true'],
	:host([active]) button,
	:host([icon-only][tall][active]) button {
		/* No text backplate: it would paint Canvas behind the HighlightText label. */
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
		box-shadow: none;
	}
	button[aria-pressed='true'] svg,
	button[aria-expanded='true'] svg,
	:host([active]) button img.glyph,
	svg {
		forced-color-adjust: none;
		color: HighlightText;
	}
}
`;

// src/ribbon/button.ts
var asAttribute = (value) => value === void 0 ? void 0 : String(value), OfficeUiButton = class extends OfficeElement {
  static requestEvent = "office-command";
  static idAttribute = "command";
  static detailKey = "command";
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(button_default);
  static properties = { disabled: flag, pressed: triState };
  /** Everything else is an attribute, as it always was (see `OfficeElement.watched`). */
  static watched = [
    "label",
    "icon",
    "icon-image",
    "command",
    "badge",
    "caret",
    "keyshortcuts",
    "size",
    "variant",
    "active",
    "tall",
    "icon-only",
    "expanded",
    "title",
    "aria-description"
  ];
  constructor() {
    super(), this.disabled = false;
  }
  /** The registered icon to draw; a product subclass may map names onto its glyph set. */
  iconName() {
    return this.getAttribute("icon");
  }
  /** The tooltip: `title`, else the label of an icon-only button; a product may always show it. */
  tooltip(label, iconOnly) {
    return this.getAttribute("title") ?? (iconOnly ? label : "");
  }
  /** Whether the trailing menu chevron shows. */
  showsCaret() {
    let caret = this.getAttribute("caret");
    return caret !== null && caret !== "false";
  }
  onKeydown(event) {
    (event.key === " " || event.key === "Enter") && !event.ctrlKey && !event.metaKey && !event.altKey && event.stopPropagation();
  }
  onClick() {
    let { requestEvent, idAttribute, detailKey } = this.constructor, id = this.getAttribute(idAttribute);
    !present(this.disabled) && id && this.fire(requestEvent, { [detailKey]: id });
  }
  render() {
    let label = this.getAttribute("label") ?? "", image = this.getAttribute("icon-image"), png = image && image.length <= 2 * 1024 * 1024 && /^data:image\/png;base64,[a-z0-9+/]+={0,2}$/i.test(image) ? image : void 0, iconOnly = this.hasAttribute("icon-only"), badge = this.getAttribute("badge") ?? "", expanded = this.getAttribute("expanded"), tooltip = this.tooltip(label, iconOnly);
    return html`<button
			part="button"
			type="button"
			?disabled=${present(this.disabled)}
			title=${tooltip || nothing}
			aria-label=${ifDefined(iconOnly && label ? label : void 0)}
			aria-description=${this.getAttribute("aria-description") ?? nothing}
			aria-keyshortcuts=${ifDefined(this.getAttribute("keyshortcuts") || void 0)}
			aria-pressed=${ifDefined(asAttribute(this.pressed))}
			aria-expanded=${ifDefined(expanded === null ? void 0 : String(expanded !== "false"))}
			@click=${this.onClick}
			@keydown=${this.onKeydown}
			>${png ? html`<img class="glyph" src=${png} alt="" />` : glyph(this.iconName())}<span
				class="label"
				?hidden=${iconOnly}
				>${label}${glyph("chevronDown", "caret", !this.showsCaret())}</span
			><span class="badge" aria-hidden="true" ?hidden=${!badge}>${badge}</span></button
		>`;
  }
}, defineButton = definer("office-ui-button", () => OfficeUiButton);

// raw-css:src/ribbon/ribbon-group.css?raw
var ribbon_group_default = `:host {
	display: inline-flex;
	flex: none;
	align-self: stretch;
}
.group {
	position: relative;
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	justify-content: space-between;
	min-height: var(--office-ribbon-group-height);
	padding: var(--office-ribbon-group-padding);
}
/* Office draws a hairline between groups; a product may stop it short of the top and bottom. */
.group::after {
	content: '';
	position: absolute;
	top: var(--office-ribbon-separator-inset);
	bottom: var(--office-ribbon-separator-inset);
	inset-inline-end: 0;
	width: var(--office-border-width);
	background: var(--office-ribbon-separator);
}
:host(:last-child) .group::after {
	content: none;
}
.row {
	display: flex;
	align-items: flex-start;
	gap: var(--office-space-1);
	flex: 1;
}
/* One-line groups centre their commands on the whole group box. */
:host([data-compact-row]) .row {
	align-items: center;
}
/* Several small drop-down galleries stack in columns of three. A grid, not a wrapping flex column:
   Safari and Firefox size a column-wrap flex container as one column wide, so the later columns
   spilled over the next group there. */
:host([data-stack]) .row {
	display: grid;
	grid-auto-flow: column;
	grid-template-rows: repeat(3, max-content);
	grid-auto-columns: max-content;
	align-content: start;
	justify-content: start;
	max-height: var(--office-ribbon-stack-max-height);
	gap: var(--office-space-0);
}
/* An inline gallery with several small drop-downs beside it: three rows, the gallery spans them. */
:host([data-stack-beside]) .row {
	display: grid;
	grid-auto-flow: column;
	grid-template-rows: repeat(3, auto);
	align-items: center;
	gap: var(--office-space-0) var(--office-space-1);
}
:host([data-stack-beside]) ::slotted([data-stack-span]) {
	grid-row: 1 / span 3;
}
/* Small commands three to a column (PowerPoint's Arrange group). A product sets \`data-stack-small\`
   and flattens the wrappers around its buttons; the group's own measuring never touches it. */
:host([data-stack-small]:not([data-collapsed])) .row {
	display: grid;
	grid-auto-flow: column;
	grid-template-rows: repeat(3, minmax(var(--office-control-height), auto));
	grid-auto-columns: max-content;
	align-items: center;
	align-content: center;
	justify-items: start;
	gap: var(--office-border-width) var(--office-space-0);
}
::slotted(*) {
	flex-shrink: 0;
}
.foot {
	position: relative;
	display: flex;
	align-items: center;
	justify-content: center;
	padding: var(--office-ribbon-caption-padding);
}
.caption {
	color: var(--office-muted-foreground);
	font-size: var(--office-ribbon-caption-size);
	line-height: var(--office-ribbon-caption-line-height);
	text-align: center;
	white-space: nowrap;
}
.launcher {
	position: absolute;
	inset-inline-end: var(--office-launcher-inset-end);
	bottom: var(--office-launcher-inset-bottom);
	display: inline-grid;
	place-items: center;
	width: var(--office-launcher-width);
	height: var(--office-launcher-height);
	padding: 0;
	border: 0;
	border-radius: var(--office-radius-xs);
	background: transparent;
	color: var(--office-muted-foreground);
	cursor: pointer;
}
.launcher:hover:not(:disabled) {
	background: var(--office-surface);
	color: var(--office-foreground);
}
.launcher:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
}
.launcher:disabled {
	opacity: 0.45;
	cursor: not-allowed;
}
.launcher[hidden] {
	display: none;
}
.launcher svg {
	width: var(--office-icon-size-xs);
	height: var(--office-icon-size-xs);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}

/* Collapsed (narrow window): the group is one button; its commands open in a popup. */
.face {
	display: none;
}
:host([data-collapsed]) .face {
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: flex-start;
	gap: var(--office-space-0);
	min-width: var(--office-collapsed-group-min-width);
	min-height: var(--office-command-large-height);
	padding: var(--office-space-0) var(--office-space-1-5);
	border: 0;
	border-radius: var(--office-radius);
	background: transparent;
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size-sm);
	cursor: pointer;
}
.face > span {
	min-inline-size: min-content;
	max-inline-size: var(--office-collapsed-group-label-max);
	line-height: 1.15;
	white-space: normal;
	text-wrap: balance;
	overflow-wrap: normal;
	word-break: keep-all;
}
:host([data-collapsed]) .face:hover,
:host([data-open]) .face {
	background: var(--office-selected);
}
.face:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.face svg {
	flex: none;
	width: var(--office-command-large-icon);
	height: var(--office-command-large-icon);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
	color: var(--office-command-icon-color);
}
.face svg.chev {
	width: var(--office-icon-size-xs);
	height: var(--office-icon-size-xs);
	color: currentColor;
}
:host([data-collapsed]) .foot,
:host([data-collapsed]) .row {
	display: none;
}
:host([data-collapsed][data-open]) .row {
	display: flex;
	flex-wrap: wrap;
	position: fixed;
	/* In the top layer (see updated()) the UA's popover inset and margin would centre it. */
	inset: auto;
	margin: 0;
	overflow: visible;
	top: var(--office-ribbon-collapse-y);
	left: var(--office-ribbon-collapse-x);
	z-index: var(--office-z-popover);
	box-sizing: border-box;
	max-width: calc(100vw - 2 * var(--office-space-2));
	padding: var(--office-space-2);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	box-shadow: var(--office-shadow);
}

@media (forced-colors: active) {
	.group::after {
		background: CanvasText;
	}
	.caption,
	.launcher {
		color: CanvasText;
	}
	:host([data-collapsed][data-open]) .row {
		border-color: CanvasText;
	}
}
`;

// src/ribbon/ribbon-group.ts
var breakAfterSlash = (label) => label.split(/(?<=\/)/u).map((part, index) => index ? html`<wbr />${part}` : part);
function tokenPx(el, name, fallback) {
  let value = el.ownerDocument.defaultView?.getComputedStyle(el).getPropertyValue(name).trim(), px = value?.endsWith("px") ? parseFloat(value) : NaN;
  return Number.isFinite(px) ? px : fallback;
}
var OfficeUiRibbonGroup = class extends OfficeElement {
  static launcherEvent = "office-command";
  static collapseEvent = "office-ribbon-collapse-toggle";
  static styles = controlStyles(ribbon_group_default);
  /** The group is configured by attributes, as it always was (see `OfficeElement.watched`). */
  static watched = [
    "label",
    "launcher",
    "launcher-label",
    "launcher-disabled",
    "icon",
    "data-open"
  ];
  observer;
  /** The launcher's event detail; null emits nothing. */
  launcherDetail() {
    let command = this.getAttribute("launcher");
    return command ? { command } : null;
  }
  /** The registered icon on the collapsed face; a product subclass may map names. */
  iconName() {
    return this.getAttribute("icon") ?? "grid";
  }
  connectedCallback() {
    super.connectedCallback(), this.observe();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.observer?.disconnect();
  }
  observe() {
    if (this.observer?.disconnect(), !this.isConnected) return;
    let Observer = this.ownerDocument.defaultView?.ResizeObserver;
    Observer && (this.observer ??= new Observer(() => this.measure()));
    let slot = this.renderRoot.querySelector("slot");
    for (let el of slot?.assignedElements() ?? []) this.observer?.observe(el);
    this.measure();
  }
  measure() {
    let children = [...this.children], stackable = children.filter((el) => {
      let gallery = el.matches('[mode="dropdown"]') ? el : el.querySelector('[mode="dropdown"]');
      return gallery !== null && !gallery.hasAttribute("data-command-large");
    });
    this.toggleAttribute(
      "data-stack",
      stackable.length > 1 && stackable.length === children.length
    );
    let inline = children.filter(
      (el) => el.matches('[mode="inline"]') || el.querySelector('[mode="inline"]') !== null
    ), beside = inline.length > 0 && stackable.length > 1 && stackable.length + inline.length === children.length;
    this.toggleAttribute("data-stack-beside", beside);
    for (let el of children) el.toggleAttribute("data-stack-span", beside && inline.includes(el));
    let tallest = Math.max(0, ...children.map((el) => el.getBoundingClientRect().height));
    tallest > 0 && this.toggleAttribute(
      "data-compact-row",
      tallest <= tokenPx(this, "--office-ribbon-compact-row-max", 36)
    );
  }
  onLauncher() {
    if (this.hasAttribute("launcher-disabled")) return;
    let detail = this.launcherDetail();
    detail && this.fire(this.constructor.launcherEvent, detail);
  }
  /** The overflow controller listens for this and owns which popup is open. */
  onFace() {
    this.fire(this.constructor.collapseEvent, void 0);
  }
  /**
   * An open collapsed group shows its commands in the top layer, so a host ancestor with a
   * transform or layout containment cannot become the popup's containing block and shift it away
   * from the group's button (the overflow controller places it with viewport coordinates).
   */
  updated() {
    let row2 = this.renderRoot.querySelector(".row");
    if (!row2 || typeof row2.showPopover != "function") return;
    let open = this.hasAttribute("data-open") && this.hasAttribute("data-collapsed");
    open && !row2.matches(":popover-open") ? (row2.popover = "manual", row2.showPopover()) : !open && row2.hasAttribute("popover") && (row2.matches(":popover-open") && row2.hidePopover(), row2.removeAttribute("popover"));
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.setAttribute("aria-label", this.getAttribute("label") ?? "");
  }
  render() {
    let label = this.getAttribute("label") ?? "", launcherLabel = this.getAttribute("launcher-label") ?? `${label} options`;
    return html`
			<div class="group">
				<button
					class="face"
					type="button"
					aria-haspopup="true"
					aria-label=${label}
					aria-expanded=${String(this.hasAttribute("data-open"))}
					title=${label}
					@click=${this.onFace}
					>${glyph(this.iconName(), "face-icon")}<span>${breakAfterSlash(label)}</span>${glyph("chevronDown", "chev")}</button
				>
				<div class="row">
					<slot @slotchange=${this.observe}></slot>
				</div>
				<div class="foot">
					<span class="caption">${label}</span>
					<button
						class="launcher"
						type="button"
						aria-label=${launcherLabel}
						title=${launcherLabel}
						?hidden=${!this.hasAttribute("launcher")}
						?disabled=${this.hasAttribute("launcher-disabled")}
						@click=${this.onLauncher}
						>${glyph("launcher", "launcher-icon")}</button
					>
				</div>
			</div>
		`;
  }
}, defineRibbonGroup = definer("office-ui-ribbon-group", () => OfficeUiRibbonGroup);

// raw-css:src/ribbon/ribbon-section.css?raw
var ribbon_section_default = `/* Fill the ribbon row as a group does, so a group's caption keeps its place inside a section. */
:host {
	display: inline-flex;
	align-self: stretch;
	align-items: stretch;
}
::slotted(*) {
	flex: none;
}
`;

// src/ribbon/ribbon-section.ts
var COLUMN_STYLE = { display: "flex", flexDirection: "column", gap: tok("--office-space-0") };
function setOptional(el, name, value) {
  value === void 0 ? el.removeAttribute(name) : el.setAttribute(name, String(value));
}
function syncCommand(el, command, idAttribute) {
  el.setAttribute(idAttribute, command.id), el.setAttribute("label", command.label), el.setAttribute("title", command.title ?? command.label), el.setAttribute("icon", command.icon), command.badge ? el.setAttribute("badge", String(command.badge)) : el.removeAttribute("badge"), command.size && el.setAttribute("size", command.size);
  for (let name of ["disabled", "active", "compact", "hidden", "caret"])
    el.toggleAttribute(name, command[name] === true);
  setOptional(el, "pressed", command.pressed), setOptional(el, "expanded", command.expanded);
}
var OfficeUiRibbonSection = class extends OfficeElement {
  static styles = controlStyles(ribbon_section_default);
  static groupTag = "office-ui-ribbon-group";
  static commandTag = "office-ui-button";
  static groupIdAttribute = "data-ribbon-group";
  static commandIdAttribute = "command";
  #groups = [];
  #groupNodes = /* @__PURE__ */ new Map();
  #commandNodes = /* @__PURE__ */ new Map();
  render() {
    return html`<slot></slot>`;
  }
  get groups() {
    return this.#groups;
  }
  set groups(value) {
    this.#groups = value ?? [], this.#render();
  }
  connectedCallback() {
    super.connectedCallback(), this.#render();
  }
  /**
   * The groups and commands are light-DOM children keyed by id and patched in place (so focus
   * and a product's tags and id attributes survive), which a shadow template cannot express.
   */
  #render() {
    let statics = this.constructor, doc = this.ownerDocument, model = this.#groups, wantedGroups = new Set(model.map((group) => group.id)), wantedCommands = new Set(model.flatMap((g) => g.commands.map((c) => c.id)));
    for (let [id, el] of this.#commandNodes)
      wantedCommands.has(id) || (el.remove(), this.#commandNodes.delete(id));
    for (let [id, group] of this.#groupNodes)
      wantedGroups.has(id) || (group.el.remove(), this.#groupNodes.delete(id));
    for (let [index, group] of model.entries()) {
      let node = this.#groupNodes.get(group.id);
      node || (node = { el: doc.createElement(statics.groupTag), columns: /* @__PURE__ */ new Map() }, this.#groupNodes.set(group.id, node)), node.el.setAttribute(statics.groupIdAttribute, group.id), node.el.setAttribute("label", group.label), this.children[index] !== node.el && this.insertBefore(node.el, this.children[index] ?? null);
      let offsets = /* @__PURE__ */ new Map();
      for (let command of group.commands) {
        let parent = node.el;
        if (command.column !== void 0) {
          let column = node.columns.get(command.column);
          column || (column = doc.createElement("div"), Object.assign(column.style, COLUMN_STYLE), node.columns.set(command.column, column), node.el.append(column)), parent = column;
        }
        let el = this.#commandNodes.get(command.id);
        el || (el = doc.createElement(statics.commandTag), this.#commandNodes.set(command.id, el)), syncCommand(el, command, statics.commandIdAttribute);
        let offset = offsets.get(parent) ?? 0;
        parent.children[offset] !== el && parent.insertBefore(el, parent.children[offset] ?? null), offsets.set(parent, offset + 1);
      }
    }
  }
}, defineRibbonSection = definer(
  "office-ui-ribbon-section",
  () => OfficeUiRibbonSection,
  [defineRibbonGroup, defineButton]
);

// raw-css:src/chrome/ruler.css?raw
var ruler_default = `:host {
	display: block;
	position: relative;
	box-sizing: border-box;
	background: var(--office-background);
	color: var(--office-muted-foreground);
	overflow: hidden;
	font-size: var(--office-font-size-3xs);
	font-family: var(--office-font);
}
:host(:not([orientation='vertical'])) {
	height: var(--office-ruler-size);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
:host([orientation='vertical']) {
	width: var(--office-ruler-size);
	border-inline-end: var(--office-border-width) solid var(--office-border);
}
canvas {
	position: relative;
	display: block;
	width: 100%;
	height: 100%;
}
.margin {
	position: absolute;
	top: 0;
	bottom: 0;
	background: var(--office-selected);
}
:host([orientation='vertical']) .margin {
	top: auto;
	bottom: auto;
	left: 0;
	right: 0;
}
.marker {
	position: absolute;
	z-index: 1;
	width: 0;
	height: 0;
	margin-left: calc(var(--office-space-1) * -1);
	border-right: var(--office-space-1) solid transparent;
	border-left: var(--office-space-1) solid transparent;
	cursor: ew-resize;
	touch-action: none;
	pointer-events: auto;
}
.marker::after {
	content: '';
	position: absolute;
	inset: calc(var(--office-space-1-5) * -1);
	margin-left: calc(var(--office-space-1) * -1);
}
.marker.top {
	top: var(--office-space-px);
	border-top: var(--office-space-1-5) solid var(--office-accent);
}
.marker.bottom {
	bottom: var(--office-space-px);
	border-bottom: var(--office-space-1-5) solid var(--office-accent);
}
:host([orientation='vertical']) .marker {
	margin-top: calc(var(--office-space-1) * -1);
	margin-left: 0;
	border: 0;
	border-top: var(--office-space-1) solid transparent;
	border-bottom: var(--office-space-1) solid transparent;
	cursor: ns-resize;
}
:host([orientation='vertical']) .marker.top {
	top: auto;
	left: var(--office-space-px);
	border-left: var(--office-space-1-5) solid var(--office-accent);
}
:host([orientation='vertical']) .marker.bottom {
	right: var(--office-space-px);
	bottom: auto;
	border-right: var(--office-space-1-5) solid var(--office-accent);
}
`;

// src/chrome/ruler.ts
function rulerDivisions(unitPixels) {
  return unitPixels >= 192 ? 16 : unitPixels >= 96 ? 8 : unitPixels >= 48 ? 4 : 2;
}
var OfficeUiRuler = class extends OfficeElement {
  static styles = controlStyles(ruler_default);
  static properties = {
    orientation: { type: String, reflect: true },
    origin: { type: Number },
    scale: { type: Number },
    direction: { type: String },
    density: { type: Number },
    extent: { type: Number },
    marginStart: { type: Number },
    marginEnd: { type: Number },
    zoom: { type: Number },
    labelsWithinMargins: { type: Boolean },
    label: { type: String },
    markers: { attribute: false }
  };
  frame = 0;
  zoomApplied = false;
  observer;
  constructor() {
    super(), this.orientation = "", this.origin = 0, this.scale = 96, this.direction = "", this.density = 1, this.extent = 0, this.marginStart = 0, this.marginEnd = 0, this.zoom = 1, this.labelsWithinMargins = false, this.label = "", this.markers = [];
  }
  connectedCallback() {
    super.connectedCallback();
    let Observer = this.ownerDocument.defaultView?.ResizeObserver;
    this.observer = Observer ? new Observer(() => this.schedule()) : void 0, this.observer?.observe(this), this.schedule();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.observer?.disconnect(), this.frame && this.ownerDocument.defaultView?.cancelAnimationFrame?.(this.frame), this.frame = 0;
  }
  schedule() {
    if (this.frame || !this.isConnected) return;
    let view = this.ownerDocument.defaultView;
    this.frame = view?.requestAnimationFrame?.(() => this.draw()) ?? 0, this.frame || this.draw();
  }
  willUpdate() {
    this.label ? (this.removeAttribute("aria-hidden"), this.setAttribute("role", "img"), this.setAttribute("aria-label", this.label)) : (this.setAttribute("aria-hidden", "true"), this.getAttribute("role") === "img" && this.removeAttribute("role"), this.removeAttribute("aria-label"));
  }
  updated() {
    this.extent > 0 && this.style.setProperty(
      this.orientation === "vertical" ? "height" : "width",
      `${this.extent}px`
    ), this.zoom !== 1 && this.zoom > 0 ? (this.style.setProperty("zoom", String(this.zoom)), this.zoomApplied = true) : this.zoomApplied && (this.style.removeProperty("zoom"), this.zoomApplied = false), this.schedule();
  }
  get zoomFactor() {
    return this.zoom > 0 ? this.zoom : 1;
  }
  pointerPosition(event) {
    let box = this.getBoundingClientRect();
    return (this.orientation === "vertical" ? event.clientY - box.top : event.clientX - box.left) / this.zoomFactor;
  }
  emit(type, detail) {
    this.dispatchEvent(new CustomEvent(type, { detail, bubbles: true, composed: true }));
  }
  dragMarker(event, name) {
    if (event.button !== 0) return;
    event.preventDefault();
    let marker = event.currentTarget;
    marker.setPointerCapture?.(event.pointerId);
    let move = (e) => this.emit("ruler-marker-move", { name, position: this.pointerPosition(e) }), finish = (e) => {
      marker.removeEventListener("pointermove", move), marker.removeEventListener("pointerup", finish), marker.removeEventListener("pointercancel", finish), this.emit(e.type === "pointerup" ? "ruler-marker-commit" : "ruler-marker-cancel", {
        name,
        position: this.pointerPosition(e)
      });
    };
    marker.addEventListener("pointermove", move), marker.addEventListener("pointerup", finish), marker.addEventListener("pointercancel", finish);
  }
  draw() {
    this.frame = 0;
    let canvas = this.renderRoot.querySelector("canvas");
    if (!canvas) return;
    let view = this.ownerDocument.defaultView, vertical = this.orientation === "vertical", reverse = this.direction === "reverse", box = this.getBoundingClientRect(), length = (vertical ? this.offsetHeight : this.offsetWidth) || (vertical ? box.height : box.width), thickness = (vertical ? this.offsetWidth || box.width : this.offsetHeight || box.height) || parseFloat(OFFICE_TOKENS["--office-ruler-size"]), ratio = (view?.devicePixelRatio ?? 1) * this.zoomFactor;
    canvas.width = Math.max(1, Math.round((vertical ? thickness : length) * ratio)), canvas.height = Math.max(1, Math.round((vertical ? length : thickness) * ratio));
    let context = canvas.getContext?.("2d");
    if (!context || !length) return;
    context.scale(ratio, ratio);
    let style = view?.getComputedStyle(this), ink = style?.color || OFFICE_TOKENS["--office-muted-foreground"];
    context.strokeStyle = ink, context.fillStyle = ink, context.lineWidth = 1, context.font = `${style?.fontSize || OFFICE_TOKENS["--office-font-size-3xs"]} ${style?.fontFamily || OFFICE_TOKENS["--office-font"]}`;
    let origin = Number.isFinite(this.origin) ? this.origin : 0, unit = Math.max(1, Number.isFinite(this.scale) ? this.scale : 96), density = this.density > 0 && this.density <= 1 ? this.density : 1, divisions = Math.max(1, Math.round(rulerDivisions(unit) * density)), step = unit / divisions, sign = reverse ? -1 : 1, a = (0 - origin) / (sign * step), b = (length - origin) / (sign * step), first = Math.floor(Math.min(a, b)) - 1, last = Math.ceil(Math.max(a, b)) + 1;
    context.beginPath();
    for (let index = first; index <= last; index++) {
      let at = Math.round(origin + sign * index * step) + 0.5, tick = index % divisions === 0 ? thickness : index % (divisions / 2) === 0 ? thickness * 0.5 : thickness * 0.3;
      if (vertical ? (context.moveTo(thickness, at), context.lineTo(thickness - tick, at)) : (context.moveTo(at, thickness), context.lineTo(at, thickness - tick)), index % divisions !== 0 || this.labelsWithinMargins && (index < 0 || at < this.marginStart || at > length - this.marginEnd))
        continue;
      let label = String(index / divisions);
      vertical ? (context.save(), context.translate(9, at - 2), context.rotate(-Math.PI / 2), context.fillText(label, 0, 0), context.restore()) : context.fillText(label, at + 2, 9);
    }
    context.stroke();
  }
  render() {
    let vertical = this.orientation === "vertical", band = (side, size) => size > 0 ? html`<div
						class="margin"
						data-margin=${side}
						style="${side === "start" ? vertical ? "top" : "left" : vertical ? "bottom" : "right"}:0;${vertical ? "height" : "width"}:${size}px"
					></div>` : nothing;
    return html`${band("start", this.marginStart)}${band("end", this.marginEnd)}<canvas
			></canvas>${this.markers.map(
      (marker) => html`<div
						class="marker ${marker.edge === "top" ? "top" : "bottom"}"
						data-marker=${marker.name}
						style="${vertical ? "top" : "left"}:${marker.position}px"
						aria-label=${marker.label ?? nothing}
						@pointerdown=${(event) => this.dragMarker(event, marker.name)}
					></div>`
    )}`;
  }
}, defineRuler = definer("office-ui-ruler", () => OfficeUiRuler);

// src/chrome/account-profile.ts
var DEFAULT_OFFICE_PROFILE = { displayName: "", avatarColor: "#6366f1" }, OFFICE_AVATAR_SWATCHES = [
  "#6366f1",
  "#c2431f",
  "#0891b2",
  "#16a34a",
  "#ca8a04",
  "#db2777",
  "#64748b"
], OFFICE_PROFILE_STORAGE_KEY = "ooxml-office-profile", COLOR = /^#[0-9a-f]{6}$/i;
function sanitizeOfficeProfile(raw) {
  let value = raw && typeof raw == "object" ? raw : {}, displayName = typeof value.displayName == "string" ? value.displayName.trim().slice(0, 64) : "", avatarColor = typeof value.avatarColor == "string" && COLOR.test(value.avatarColor) ? value.avatarColor : DEFAULT_OFFICE_PROFILE.avatarColor, initial = typeof value.initial == "string" && value.initial.trim() ? value.initial.trim().slice(0, 2) : void 0;
  return { displayName, avatarColor, ...initial ? { initial } : {} };
}
function profileInitials(profile) {
  return (profile.initial ?? initialsOf(profile.displayName)).toUpperCase();
}
var defaultStorage = () => {
  try {
    return typeof localStorage > "u" ? void 0 : localStorage;
  } catch {
    return;
  }
};
function readOfficeProfile(storage = defaultStorage(), key = OFFICE_PROFILE_STORAGE_KEY) {
  try {
    let raw = storage?.getItem(key);
    return raw ? sanitizeOfficeProfile(JSON.parse(raw)) : { ...DEFAULT_OFFICE_PROFILE };
  } catch {
    return { ...DEFAULT_OFFICE_PROFILE };
  }
}
function writeOfficeProfile(profile, storage = defaultStorage(), key = OFFICE_PROFILE_STORAGE_KEY) {
  try {
    storage?.setItem(key, JSON.stringify(sanitizeOfficeProfile(profile)));
  } catch {
  }
}
function clearOfficeProfile(storage = defaultStorage(), key = OFFICE_PROFILE_STORAGE_KEY) {
  try {
    storage?.removeItem(key);
  } catch {
  }
}

// raw-css:src/chrome/account.css?raw
var account_default = `:host {
	display: block;
	font-family: var(--office-font);
	font-size: var(--office-font-size);
}
h2 {
	margin: 0 0 var(--office-space-3);
	font-size: var(--office-font-size-lg);
	font-weight: 600;
}
.who {
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	margin-bottom: var(--office-space-3);
}
.avatar {
	display: grid;
	place-items: center;
	width: var(--office-avatar-size);
	height: var(--office-avatar-size);
	border-radius: 50%;
	color: var(--office-accent-foreground);
	font-weight: var(--office-font-weight-bold);
	font-size: var(--office-font-size-xl);
	flex: none;
}
.name {
	font-size: var(--office-font-size-md);
	font-weight: 600;
}
.note {
	margin: var(--office-space-0) 0 0;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
}
label {
	display: grid;
	gap: var(--office-space-1);
	max-width: var(--office-account-field-width);
	margin-bottom: var(--office-space-3);
}
input {
	min-height: var(--office-field-height);
	box-sizing: border-box;
	padding: var(--office-space-0) var(--office-space-1-5);
	font: inherit;
	color: inherit;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-background);
}
.swatches {
	display: flex;
	flex-wrap: wrap;
	gap: var(--office-space-1-5);
	margin: var(--office-space-1) 0 var(--office-space-3);
}
.swatches button {
	width: var(--office-target-size);
	height: var(--office-target-size);
	padding: 0;
	border: var(--office-border-width-thick) solid transparent;
	border-radius: 50%;
	cursor: pointer;
}
.swatches button[aria-checked='true'] {
	border-color: var(--office-foreground);
	box-shadow: inset 0 0 0 var(--office-border-width-thick) var(--office-background);
}
.swatches button:focus-visible,
input:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
@media (forced-colors: active) {
	.swatches button {
		forced-color-adjust: none;
	}
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.swatches button[aria-checked='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
img.avatar {
	object-fit: cover;
}
.actions {
	display: flex;
	flex-wrap: wrap;
	align-items: center;
	gap: var(--office-space-3);
	margin-bottom: var(--office-space-3);
}
.actions button {
	min-height: var(--office-field-height);
	font: inherit;
}
`;

// src/chrome/account.ts
var httpsUrl = (value) => {
  try {
    return value && new URL(value).protocol === "https:" ? new URL(value).href : void 0;
  } catch {
    return;
  }
}, OfficeUiAccount = class extends OfficeElement {
  static styles = controlStyles(account_default);
  current = { ...DEFAULT_OFFICE_PROFILE };
  static properties = {
    hostProfile: { attribute: false },
    hostLabels: { attribute: false }
  };
  constructor() {
    super(), this.hostProfile = void 0, this.hostLabels = { heading: "Account", manage: "Manage Account", signOut: "Sign Out" };
  }
  renderHost(host) {
    let avatar = httpsUrl(host.avatarUrl), manage = httpsUrl(host.manageUrl), labels = this.hostLabels;
    return html`
			<h2>${labels.heading}</h2>
			<div class="who" part="host-profile">
				${avatar ? html`<img class="avatar" alt="" src=${avatar} referrerpolicy="no-referrer" />` : html`<div
								class="avatar"
								aria-hidden="true"
								style="background:${this.current.avatarColor}"
								>${profileInitials({ ...this.current, displayName: host.name })}</div
							>`}
				<div>
					<div class="name">${host.name}</div>
					${host.email ? html`<p class="note">${host.email}</p>` : ""}
					${host.organization ? html`<p class="note">${host.organization}</p>` : ""}
				</div>
			</div>
			<div class="actions">
				${manage ? html`<a href=${manage} target="_blank" rel="noopener noreferrer">${labels.manage}</a>` : ""}
				${host.canSignOut ? html`<button type="button" @click=${() => this.fire("office-account-sign-out", {})}
								>${labels.signOut}</button
							>` : ""}
			</div>
			<slot name="sign-in"></slot>
			<slot></slot>
		`;
  }
  get profile() {
    return { ...this.current };
  }
  set profile(value) {
    this.current = sanitizeOfficeProfile(value), this.requestUpdate("profile");
  }
  change(next) {
    this.profile = next, this.fire("office-profile-change", { profile: this.profile });
  }
  onSwatchKey(event) {
    let step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key];
    if (!step) return;
    event.preventDefault();
    let colors = OFFICE_AVATAR_SWATCHES, at = Math.max(0, colors.indexOf(this.current.avatarColor)), color = colors[(at + step + colors.length) % colors.length];
    this.change({ ...this.current, avatarColor: color }), this.renderRoot.querySelector(`[data-color="${color}"]`)?.focus();
  }
  render() {
    if (this.hostProfile) return this.renderHost(this.hostProfile);
    let { displayName, avatarColor } = this.current, known = OFFICE_AVATAR_SWATCHES.includes(avatarColor);
    return html`
			<h2>User Information</h2>
			<div class="who">
				<div class="avatar" aria-hidden="true" style="background:${avatarColor}"
					>${profileInitials(this.current)}</div
				>
				<div>
					<div class="name">${displayName || "No display name"}</div>
					<p class="note">Stored on this device only. Never sent anywhere.</p>
				</div>
			</div>
			<label>
				Display name
				<input
					type="text"
					maxlength="64"
					autocomplete="name"
					.value=${displayName}
					@change=${(event) => this.change({
      ...this.current,
      displayName: event.target.value.trim()
    })}
				/>
			</label>
			<div id="color-label">Avatar colour</div>
			<div
				class="swatches"
				role="radiogroup"
				aria-labelledby="color-label"
				@keydown=${this.onSwatchKey}
			>
				${OFFICE_AVATAR_SWATCHES.map((color, index) => {
      let checked = color === avatarColor;
      return html`<button
						type="button"
						role="radio"
						aria-label=${color}
						aria-checked=${String(checked)}
						tabindex=${checked || !known && index === 0 ? 0 : -1}
						data-color=${color}
						style="background:${color}"
						@click=${() => this.change({ ...this.current, avatarColor: color })}
					></button>`;
    })}
			</div>
			<slot name="sign-in"></slot>
			<slot></slot>
		`;
  }
}, defineAccount = definer("office-ui-account", () => OfficeUiAccount);

// raw-css:src/icon.css?raw
var icon_default = `:host {
	display: inline-flex;
	width: 1em;
	height: 1em;
}
svg {
	width: 1em;
	height: 1em;
	fill: none;
	stroke: currentColor;
	stroke-width: 1.5;
	stroke-linecap: round;
	stroke-linejoin: round;
}
`;

// src/icon.ts
var OfficeUiIcon = class extends OfficeElement {
  static styles = controlStyles(icon_default);
  static properties = {
    name: { type: String },
    label: { type: String }
  };
  constructor() {
    super(), this.name = "", this.label = "";
  }
  willUpdate() {
    this.label ? (this.setAttribute("role", "img"), this.setAttribute("aria-label", this.label), this.removeAttribute("aria-hidden")) : (this.removeAttribute("role"), this.removeAttribute("aria-label"), this.setAttribute("aria-hidden", "true"));
  }
  render() {
    return glyph(this.name, "icon");
  }
}, defineIcon = definer("office-ui-icon", () => OfficeUiIcon);

// raw-css:src/menu/command-search.css?raw
var command_search_default = `:host {
	display: inline-flex;
	align-items: center;
	min-width: 0;
	font-family: var(--office-font);
}
.field {
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
	width: 100%;
	min-width: 0;
	height: var(--office-target-size);
	padding: 0 var(--office-space-2);
	box-sizing: border-box;
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-radius);
	color: var(--office-muted-foreground);
}
.field:hover,
.field:focus-within {
	background: var(--office-background);
}
.field:focus-within {
	border-color: var(--office-field-border-focus);
	/* A hairline border's new colour never reaches 3:1 against the colour it replaces
	   (WCAG 1.4.11), so the box carries the shared ring. Inset: the field fills its own box. */
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
input {
	flex: 1;
	min-width: 0;
	border: 0;
	outline: 0;
	background: transparent;
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size);
}
svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	flex: none;
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
ul {
	position: fixed;
	inset: auto;
	margin: 0;
	padding: var(--office-space-1);
	min-width: var(--office-search-popup-min-width);
	max-height: var(--office-search-popup-max-height);
	overflow: auto;
	box-sizing: border-box;
	list-style: none;
	background: var(--office-background);
	color: var(--office-foreground);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--_office-look-menu-radius, var(--office-radius));
	box-shadow: var(--_office-look-menu-shadow, var(--office-shadow));
	font-size: var(--office-font-size-sm);
}
ul[hidden] {
	display: none;
}
li {
	display: flex;
	flex-direction: column;
	justify-content: center;
	min-height: var(--office-target-size);
	padding: var(--office-space-0) var(--office-space-2-5);
	border-radius: var(--office-radius-sm);
	cursor: pointer;
}
li[data-active] {
	background: var(--office-surface);
}
li[aria-disabled='true'] {
	cursor: not-allowed;
	color: var(--office-muted-foreground);
}
li small {
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
li.empty {
	cursor: default;
	color: var(--office-muted-foreground);
}

@media (forced-colors: active) {
	.field,
	ul {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	li[data-active] {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// src/menu/command-search.ts
var uid = 0, OfficeUiCommandSearch = class extends OfficeElement {
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(command_search_default);
  static properties = {
    placeholder: { type: String },
    label: { type: String },
    limit: { type: String },
    found: { state: true },
    active: { state: true },
    isOpen: { state: true }
  };
  items = [];
  uid = `office-command-search-${++uid}`;
  constructor() {
    super(), this.placeholder = null, this.label = null, this.limit = null, this.found = [], this.active = -1, this.isOpen = false;
  }
  get commands() {
    return this.items.map((item) => ({ ...item }));
  }
  set commands(value) {
    this.items = (Array.isArray(value) ? value : []).filter((item) => item && typeof item.id == "string").map((item) => ({ ...item, label: String(item.label ?? "") })), this.isOpen && this.search();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.hide();
  }
  get input() {
    return this.renderRoot.querySelector("input");
  }
  get list() {
    return this.renderRoot.querySelector("ul");
  }
  search() {
    let query = (this.input?.value ?? "").trim().toLowerCase();
    if (!query) return this.hide();
    let limit = Math.max(1, Number(this.limit) || 8), rank = (item) => (item.disabled ? 2 : 0) + (item.label.toLowerCase().startsWith(query) ? 0 : 1);
    this.found = this.items.map((item, order) => ({ item, order })).filter(
      ({ item }) => `${item.label} ${item.keywords ?? ""} ${item.description ?? ""}`.toLowerCase().includes(query)
    ).sort((a, b) => rank(a.item) - rank(b.item) || a.order - b.order).map(({ item }) => item).slice(0, limit), this.active = this.found.findIndex((item) => !item.disabled), this.isOpen = true;
  }
  hide() {
    this.isOpen = false;
  }
  move(step) {
    let enabled = this.found.map((item, index) => item.disabled ? -1 : index).filter((i) => i >= 0);
    if (!enabled.length) return;
    let at = enabled.indexOf(this.active);
    this.active = enabled[(at + step + enabled.length) % enabled.length];
  }
  choose(index) {
    let item = this.found[index];
    !item || item.disabled || (this.input && (this.input.value = ""), this.hide(), this.fire("office-command", { command: item.id }));
  }
  onKey(event) {
    event.key === "ArrowDown" || event.key === "ArrowUp" ? (event.preventDefault(), this.isOpen ? this.move(event.key === "ArrowDown" ? 1 : -1) : this.search()) : event.key === "Enter" ? (event.preventDefault(), this.choose(this.active)) : event.key === "Escape" && (event.preventDefault(), event.stopPropagation(), this.isOpen ? this.hide() : this.input && (this.input.value = ""));
  }
  /** The listbox is a top-layer popover below the field: show or hide it as `isOpen` changes. */
  updated(changed) {
    let list2 = this.list;
    if (!(!list2 || !changed.has("isOpen"))) {
      if (this.isOpen) {
        let box = this.input?.getBoundingClientRect();
        box && (list2.style.left = `${Math.round(box.left)}px`, list2.style.top = `${Math.round(box.bottom + 4)}px`), list2.hasAttribute("popover") && !list2.matches(":popover-open") && list2.showPopover?.();
      } else if (list2.hasAttribute("popover"))
        try {
          list2.hidePopover?.();
        } catch {
        }
    }
  }
  optionTemplates() {
    return this.found.length ? this.found.map((item, index) => {
      let detail = item.disabled ? item.title ?? "Not available" : item.description;
      return html`<li
				id="${this.uid}-${index}"
				data-index=${index}
				role="option"
				aria-selected=${String(index === this.active)}
				aria-disabled=${ifDefined(item.disabled ? "true" : void 0)}
				?data-active=${index === this.active}
				><span>${item.label}</span>${detail ? html`<small>${detail}</small>` : ""}</li
			>`;
    }) : html`<li class="empty" role="option" aria-disabled="true">No matching commands</li>`;
  }
  render() {
    let placeholder = this.placeholder ?? "Tell me what you want to do", popover = typeof HTMLElement.prototype.showPopover == "function", activeId = this.isOpen && this.found.length && this.active >= 0 ? `${this.uid}-${this.active}` : void 0;
    return html`
			<div class="field">
				${glyph("search", "icon")}
				<input
					type="search"
					autocomplete="off"
					spellcheck="false"
					role="combobox"
					aria-autocomplete="list"
					aria-expanded=${String(this.isOpen)}
					aria-controls="${this.uid}-list"
					aria-label=${this.label ?? placeholder}
					aria-activedescendant=${ifDefined(activeId)}
					placeholder=${placeholder}
					@input=${this.search}
					@keydown=${this.onKey}
					@blur=${this.hide}
				/>
			</div>
			<ul
				id="${this.uid}-list"
				role="listbox"
				popover=${ifDefined(popover ? "manual" : void 0)}
				?hidden=${!popover && !this.isOpen}
				@pointerdown=${(event) => event.preventDefault()}
				@click=${(event) => {
      let item = event.target.closest("li[data-index]");
      item && this.choose(Number(item.dataset.index));
    }}
				>${this.isOpen ? this.optionTemplates() : ""}</ul
			>
		`;
  }
}, defineCommandSearch = definer("office-ui-command-search", () => OfficeUiCommandSearch);

// raw-css:src/menu/context-menu.css?raw
var context_menu_default = `:host {
	display: contents;
}
:host([data-controlled]) {
	display: block;
	position: fixed;
	z-index: var(--office-z-popover);
	color: var(--office-popover-foreground);
	font: var(--office-font-size-sm) / var(--office-line-height) var(--office-font);
}
:host([data-controlled][hidden]) {
	display: none;
}

/* Children mode: a popover panel around the slotted menu items. */
.panel {
	position: fixed;
	inset: auto;
	margin: 0;
	min-width: var(--office-context-menu-min-width);
	padding: var(--office-space-1);
	box-sizing: border-box;
	background: var(--office-background);
	color: var(--office-foreground);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--_office-look-menu-radius, var(--office-radius));
	box-shadow: var(--_office-look-menu-shadow, var(--office-shadow));
	font-family: var(--office-font);
}
.panel[hidden] {
	display: none;
}

/* Controlled mode: the host is the fixed box; rows are drawn here from \`state\`. */
.menu {
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	min-width: var(--office-menu-min-width);
	max-height: calc(100vh - 2 * var(--office-space-2));
	overflow-y: auto;
	padding: var(--office-space-1-5) 0;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-popover);
	color: inherit;
	box-shadow: var(--office-shadow-lg);
	-webkit-user-select: none;
	user-select: none;
}
.menu:focus {
	outline: none;
}
.item {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
	width: 100%;
	min-height: var(--office-field-height);
	padding: var(--office-space-1-5) var(--office-space-3);
	border: 0;
	background: transparent;
	color: inherit;
	font: inherit;
	text-align: start;
	white-space: nowrap;
	cursor: pointer;
}
.item:hover:not(:disabled),
.item:focus:not(:disabled) {
	background: var(--office-selected);
	outline: none;
}
.item:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
.item:disabled {
	opacity: 0.45;
	cursor: default;
}
.item.danger {
	color: var(--office-danger);
}
.item svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	flex: none;
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
.check {
	flex: none;
	width: var(--office-icon-size);
	text-align: center;
}
.shortcut {
	margin-inline-start: auto;
	padding-inline-start: var(--office-space-4);
	color: var(--office-muted-foreground);
}
.separator {
	height: var(--office-border-width);
	margin: var(--office-space-1) 0;
	background: var(--office-border);
}
.heading {
	padding: var(--office-space-1-5) var(--office-space-3) var(--office-space-0);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-2xs);
	font-weight: var(--office-font-weight-bold);
	letter-spacing: 0.06em;
	text-transform: uppercase;
}

@media (pointer: coarse) {
	.item {
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.panel,
	.menu {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
		box-shadow: none;
	}
	.item,
	.item.danger {
		color: CanvasText;
	}
	.item:disabled {
		color: GrayText;
		opacity: 1;
	}
	.item:hover:not(:disabled),
	.item:focus:not(:disabled) {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
	.separator {
		background: CanvasText;
	}
	.heading {
		color: CanvasText;
	}
}
`;

// src/menu/context-menu.ts
var ITEMS = "office-ui-menu-item:not([disabled]):not([hidden])", TYPE_AHEAD_MS = 700, openMenus = /* @__PURE__ */ new WeakMap(), stateChanged = (next, old) => JSON.stringify(next) !== JSON.stringify(old), OfficeUiContextMenu = class extends OfficeElement {
  static requestEvent = "office-menu-request";
  static closeEvent = "office-menu-close";
  static markerPattern = /^data-[a-z0-9-]+$/;
  static styles = controlStyles(context_menu_default);
  static properties = {
    label: { type: String },
    open: { attribute: "data-open", ...flag }
  };
  model = EMPTY_MENU_STATE;
  controlled = false;
  returnFocus = null;
  outside;
  active = -1;
  focused = false;
  query = "";
  queryTimer;
  markers = [];
  listening = false;
  opener = null;
  constructor() {
    super(), this.label = null, this.open = false, this.addEventListener("office-command", () => this.close());
  }
  // ---- Shared -------------------------------------------------------------------------
  get panel() {
    return this.renderRoot.querySelector(".panel");
  }
  get rows() {
    return [...this.renderRoot.querySelectorAll(".item")];
  }
  config() {
    return this.constructor;
  }
  connectedCallback() {
    let reconnect = this.hasUpdated;
    this.controlled && (this.opener = this.deepActive()), super.connectedCallback(), this.controlled && reconnect && this.settle();
  }
  disconnectedCallback() {
    if (super.disconnectedCallback(), this.close(), !this.controlled) return;
    this.stopListening(), clearTimeout(this.queryTimer), this.focused = false;
    let opener = this.opener;
    this.opener = null;
    let active = this.ownerDocument.activeElement;
    opener?.isConnected && (!active || active === this.ownerDocument.body) && opener.focus({ preventScroll: true });
  }
  typeAhead(items, from, key) {
    return this.query += key, clearTimeout(this.queryTimer), this.queryTimer = setTimeout(() => this.query = "", TYPE_AHEAD_MS), typeAheadIndex(items, from, this.query);
  }
  isTypeAhead(event) {
    return event.key.length === 1 && event.key !== " " && !event.ctrlKey && !event.metaKey && !event.altKey;
  }
  // ---- Children mode ------------------------------------------------------------------
  items() {
    return [...this.querySelectorAll(ITEMS)];
  }
  /** Show at client coordinates; focus the first enabled item. */
  openAt(x, y, opener = this.deepActive()) {
    let doc = this.ownerDocument, panel = this.panel;
    if (!panel) return;
    this.returnFocus = opener, panel.hasAttribute("popover") ? this.open || panel.showPopover?.() : (this.outside ??= (event) => {
      event.composedPath().includes(this) || this.close();
    }, doc.addEventListener("pointerdown", this.outside, true)), this.open = true;
    let view = doc.defaultView, { left, top } = clampFlyoutPosition({
      x,
      y,
      width: panel.offsetWidth,
      height: panel.offsetHeight,
      viewportWidth: view?.innerWidth ?? x,
      viewportHeight: view?.innerHeight ?? y,
      margin: 4
    });
    panel.style.left = `${Math.round(left)}px`, panel.style.top = `${Math.round(top)}px`, this.items()[0]?.focus();
  }
  close() {
    if (!this.open) return;
    let panel = this.panel;
    if (panel?.hasAttribute("popover"))
      try {
        panel.hidePopover?.();
      } catch {
      }
    this.closed(true);
  }
  closed(restoreFocus) {
    this.open && (this.open = false, this.outside && this.ownerDocument.removeEventListener("pointerdown", this.outside, true), restoreFocus && this.returnFocus?.focus?.(), this.returnFocus = null);
  }
  onChildKey(event) {
    let items = this.items(), from = items.findIndex(
      (item) => item === event.target || item.contains(event.target)
    ), move = (index) => {
      event.preventDefault(), items[(index + items.length) % items.length]?.focus();
    };
    if (event.key === "ArrowDown") move(from + 1);
    else if (event.key === "ArrowUp") move(from - 1);
    else if (event.key === "Home") move(0);
    else if (event.key === "End") move(items.length - 1);
    else if (event.key === "Escape" || event.key === "Tab")
      event.key === "Escape" && event.preventDefault(), this.close();
    else if (this.isTypeAhead(event)) {
      let labels = items.map((item) => ({
        label: item.getAttribute("label") ?? item.textContent ?? ""
      })), target = this.typeAhead(labels, from, event.key);
      target >= 0 && move(target);
    }
  }
  // ---- Controlled mode ----------------------------------------------------------------
  get state() {
    return this.model;
  }
  set state(value) {
    let old = this.model;
    this.model = value, this.controlled || (this.controlled = true, this.toggleAttribute("data-controlled", true), this.isConnected && (this.opener = this.deepActive())), stateChanged(value, old) && this.requestUpdate("state", old);
  }
  deepActive() {
    let node = this.ownerDocument.activeElement;
    for (; node?.shadowRoot?.activeElement; ) node = node.shadowRoot.activeElement;
    return node instanceof HTMLElement && node !== this.ownerDocument.body ? node : null;
  }
  willUpdate(changed) {
    if (this.controlled && changed.has("state")) {
      let { items, markers, zIndex } = this.model;
      this.toggleAttribute("hidden", items.length === 0), this.applyMarkers(markers ?? []), this.hostWrite(() => {
        zIndex !== void 0 ? this.style.zIndex = String(zIndex) : this.style.removeProperty("z-index");
      });
      let same = items[this.active];
      this.active = same && !same.disabled ? this.active : nextEnabledIndex(items, -1, 1);
    }
  }
  updated(changed) {
    this.controlled && changed.has("state") && this.settle();
  }
  /** Position the open menu, listen for dismissal and keep focus on the active row. */
  settle() {
    let { items, autoFocus } = this.model;
    if (items.length === 0) {
      this.stopListening(), this.focused = false;
      return;
    }
    this.isConnected && (this.place(), this.listen(), !this.focused && autoFocus !== false ? (this.focused = true, this.focusRow(nextEnabledIndex(items, -1, 1))) : this.focused && this.active >= 0 && this.rows[this.active]?.focus({ preventScroll: true }));
  }
  applyMarkers(next) {
    for (let name of this.markers) this.removeAttribute(name);
    let pattern = this.config().markerPattern;
    this.markers = next.filter((name) => pattern.test(name));
    for (let name of this.markers) this.setAttribute(name, "true");
  }
  place() {
    let view = this.ownerDocument.defaultView;
    this.style.left = `${this.model.x}px`, this.style.top = `${this.model.y}px`;
    let box = this.getBoundingClientRect(), { left, top } = clampFlyoutPosition({
      x: this.model.x,
      y: this.model.y,
      width: box.width,
      height: box.height,
      viewportWidth: view?.innerWidth ?? box.right,
      viewportHeight: view?.innerHeight ?? box.bottom
    });
    this.style.left = `${left}px`, this.style.top = `${top}px`;
  }
  focusRow(index) {
    if (index < 0) return;
    this.active = index;
    let rows = this.rows;
    rows.forEach((row2, at) => row2.tabIndex = at === index ? 0 : -1), rows[index]?.focus({ preventScroll: true });
  }
  onRowKey(event) {
    let items = this.model.items, target = -2;
    event.key === "ArrowDown" ? target = nextEnabledIndex(items, this.active, 1) : event.key === "ArrowUp" ? target = nextEnabledIndex(items, this.active, -1) : event.key === "Home" ? target = nextEnabledIndex(items, -1, 1) : event.key === "End" ? target = nextEnabledIndex(items, items.length, -1) : this.isTypeAhead(event) && (target = this.typeAhead(items, this.active, event.key)), target !== -2 && (event.preventDefault(), this.focusRow(target));
  }
  onRowOver(event) {
    let row2 = event.target?.closest("button"), index = row2 ? this.rows.indexOf(row2) : -1;
    index >= 0 && !row2?.disabled && index !== this.active && this.focusRow(index);
  }
  dismiss(reason) {
    this.fire(this.config().closeEvent, { reason });
  }
  onDocumentKey = (event) => {
    openMenus.get(this.ownerDocument)?.at(-1) === this && (event.key === "Escape" ? (event.preventDefault(), event.stopPropagation(), this.dismiss("escape")) : event.key === "Tab" && this.dismiss("tab"));
  };
  onDocumentPointer = (event) => {
    event.composedPath().includes(this) || this.dismiss("outside");
  };
  listen() {
    if (this.listening) return;
    this.listening = true;
    let doc = this.ownerDocument;
    openMenus.set(doc, [...openMenus.get(doc) ?? [], this]), doc.addEventListener("keydown", this.onDocumentKey, true), doc.addEventListener("pointerdown", this.onDocumentPointer, true);
  }
  stopListening() {
    if (!this.listening) return;
    this.listening = false;
    let doc = this.ownerDocument;
    openMenus.set(
      doc,
      (openMenus.get(doc) ?? []).filter((menu) => menu !== this)
    ), doc.removeEventListener("keydown", this.onDocumentKey, true), doc.removeEventListener("pointerdown", this.onDocumentPointer, true);
  }
  // ---- Templates ----------------------------------------------------------------------
  row(item, index) {
    let checkable = item.checked !== void 0;
    return html`<button
			type="button"
			class=${item.danger ? "item danger" : "item"}
			data-item-id=${item.id}
			title=${ifDefined(item.title)}
			aria-keyshortcuts=${ifDefined(item.shortcut)}
			role=${checkable ? "menuitemcheckbox" : "menuitem"}
			aria-checked=${ifDefined(checkable ? String(item.checked) : void 0)}
			aria-disabled=${ifDefined(item.disabled ? "true" : void 0)}
			tabindex=${index === this.active ? 0 : -1}
			?disabled=${!!item.disabled}
			@click=${() => this.fire(this.config().requestEvent, { id: item.id })}
			>${checkable ? html`<span class="check" aria-hidden="true">${item.checked ? "\u2713" : ""}</span>` : ""}${item.icon ? glyph(item.icon, "icon") : ""}${item.label}${item.shortcut ? html`<span class="shortcut" aria-hidden="true">${item.shortcut}</span>` : ""}</button
		>`;
  }
  /** Rows with their rules and headings; a heading opens a labelled group for the rows after it. */
  rowTemplates() {
    let out = [], group, closeGroup = () => {
      group && (out.push(
        html`<div role="group" aria-label=${group.heading}>
					<div class="heading" aria-hidden="true">${group.heading}</div>${group.rows}</div
				>`
      ), group = void 0);
    };
    return this.model.items.forEach((item, index) => {
      (item.separatorBefore || item.heading) && closeGroup(), item.separatorBefore && out.push(html`<div class="separator" role="separator"></div>`), item.heading && (group = { heading: item.heading, rows: [] }), (group ? group.rows : out).push(this.row(item, index));
    }), closeGroup(), out;
  }
  render() {
    if (this.controlled)
      return html`
				<div
					class="menu"
					role="menu"
					aria-orientation="vertical"
					aria-label=${this.model.label}
					tabindex="-1"
					?hidden=${this.model.items.length === 0}
					@keydown=${this.onRowKey}
					@pointerover=${this.onRowOver}
					@contextmenu=${(event) => event.preventDefault()}
					>${this.rowTemplates()}</div
				>
			`;
    let popover = typeof HTMLElement.prototype.showPopover == "function";
    return html`
			<div
				class="panel"
				role="menu"
				aria-label=${this.label ?? "Context menu"}
				popover=${ifDefined(popover ? "auto" : void 0)}
				?hidden=${!popover && !present(this.open)}
				@toggle=${(event) => event.newState === "closed" && this.closed(false)}
				@keydown=${this.onChildKey}
			>
				<slot></slot>
			</div>
		`;
  }
}, defineContextMenu = definer("office-ui-context-menu", () => OfficeUiContextMenu);

// raw-css:src/menu/menu-separator.css?raw
var menu_separator_default = `:host {
	display: block;
	height: var(--office-border-width);
	margin: var(--office-space-1) var(--office-space-1-5);
	background: var(--office-border);
}

@media (forced-colors: active) {
	:host {
		background: CanvasText;
	}
}
`;

// src/menu/menu-separator.ts
var OfficeUiMenuSeparator = class extends OfficeElement {
  static styles = controlStyles(menu_separator_default);
  willUpdate() {
    this.setAttribute("role", "separator");
  }
}, defineMenuSeparator = definer("office-ui-menu-separator", () => OfficeUiMenuSeparator);
function orderedList(host, control, disabled) {
  let ids = String(host.draft[control.key] ?? "").split(",").filter(Boolean), choices = new Map(control.choices.map((choice) => [choice.value, choice.label])), shown = ids.filter((id) => choices.has(id)), available = control.choices.filter((choice) => !ids.includes(choice.value)), set = (ids2) => host.set(control.key, ids2.join(",")), add = (event) => {
    if (!(event.currentTarget instanceof HTMLButtonElement)) return;
    let select = event.currentTarget.parentElement?.querySelector("select");
    !select?.value || !choices.has(select.value) || ids.includes(select.value) || (set([...ids, select.value]), select.disabled ? select.closest(".ordered-list")?.querySelector("li:last-child button")?.focus() : select.focus());
  }, move = (event, id, target) => {
    if (!target || !(event.currentTarget instanceof HTMLButtonElement)) return;
    let button = event.currentTarget;
    set(ids.map((value) => value === id ? target : value === target ? id : value)), button.focus();
  }, remove = (event, id) => {
    if (!(event.currentTarget instanceof HTMLButtonElement)) return;
    let list2 = event.currentTarget.closest(".ordered-list");
    set(ids.filter((value) => value !== id)), list2?.querySelector("select")?.focus();
  };
  return html`<div class="ordered-list" data-key=${control.key}>
		${shown.length ? html`<ol role="list" aria-label=${control.label}>
						${repeat(
    shown,
    (id) => id,
    (id, index) => {
      let command = choices.get(id) ?? id, label = (text) => interpolate(text, { command });
      return html`<li>
									<span>${command}</span>
									<button
										type="button"
										aria-label=${label(control.moveUpLabel)}
										title=${label(control.moveUpLabel)}
										?disabled=${disabled}
										aria-disabled=${index === 0 ? "true" : "false"}
										@click=${(event) => move(event, id, shown[index - 1])}
										>↑</button
									>
									<button
										type="button"
										aria-label=${label(control.moveDownLabel)}
										title=${label(control.moveDownLabel)}
										?disabled=${disabled}
										aria-disabled=${index === shown.length - 1 ? "true" : "false"}
										@click=${(event) => move(event, id, shown[index + 1])}
										>↓</button
									>
									<button
										type="button"
										aria-label=${label(control.removeLabel)}
										title=${label(control.removeLabel)}
										?disabled=${disabled}
										@click=${(event) => remove(event, id)}
										>×</button
									>
								</li>`;
    }
  )}
					</ol>` : html`<p class="desc">${control.emptyLabel}</p>`}
		<div class="row ordered-list-add">
			<label class="label" for=${`choices-${control.key}`}>${control.availableLabel}</label>
			<select id=${`choices-${control.key}`} ?disabled=${disabled || !available.length}>
				${repeat(
    available,
    (choice) => choice.value,
    (choice) => html`<option value=${choice.value}>${choice.label}</option>`
  )}
			</select>
			<button type="button" ?disabled=${disabled || !available.length} @click=${add}
				>${control.addLabel}</button
			>
		</div>
	</div>`;
}

// src/dialog/options-controls.ts
function clampOptionNumber(raw, min, max) {
  let parsed = Number(raw);
  return Number.isFinite(parsed) && raw.trim() !== "" ? Math.min(max, Math.max(min, parsed)) : void 0;
}
function optionRow(host, control) {
  let { draft } = host, value = draft[control.key], disabled = !!(!!control.disabled || control.enabledBy && draft[control.enabledBy] !== true);
  if (control.kind === "ordered-list") return orderedList(host, control, disabled);
  let info = control.info ? html`<span class="info" title=${control.info} role="img" aria-label=${control.info}>i</span>` : "", label = html`<span class="label">${control.label}${info}</span>`, body;
  if (control.kind === "toggle")
    body = html`${label}<input
				type="checkbox"
				.checked=${value === true}
				?disabled=${disabled}
				@change=${(event) => host.set(control.key, event.target.checked)}
			/>`;
  else if (control.kind === "select") {
    let current = String(value ?? control.choices[0]?.value ?? "");
    body = html`${label}<select
				aria-label=${control.label}
				?disabled=${disabled}
				@change=${(event) => host.set(control.key, event.target.value)}
			>
				${control.choices.map(
      (choice) => html`<option value=${choice.value} .selected=${choice.value === current}
							>${choice.label}</option
						>`
    )}
			</select>`;
  } else control.kind === "number" ? body = html`${label}<span class="number"
				><input
					type="number"
					min=${control.min}
					max=${control.max}
					step=${ifDefined(control.step ? String(control.step) : void 0)}
					aria-label=${control.label}
					.value=${value === void 0 ? "" : String(value)}
					?disabled=${disabled}
					@change=${(event) => {
    let field = event.target, next = clampOptionNumber(field.value, control.min, control.max);
    next === void 0 ? field.value = String(draft[control.key] ?? "") : (field.value = String(next), host.set(control.key, next));
  }}
				/>${control.unit ? html`<span class="unit">${control.unit}</span>` : ""}</span
			>` : body = html`${label}<input
				type="text"
				maxlength=${ifDefined(control.maxLength ? String(control.maxLength) : void 0)}
				aria-label=${control.label}
				.value=${value === void 0 ? "" : String(value)}
				?disabled=${disabled}
				@input=${(event) => host.set(control.key, event.target.value)}
			/>`;
  return html`<label
		class="row${control.indent ? " indent" : ""}"
		data-key=${control.key}
		?data-disabled=${disabled}
		title=${ifDefined(control.disabled)}
		>${body}</label
	>`;
}

// raw-css:src/dialog/options-dialog.css?raw
var options_dialog_default = `:host {
	display: contents;
}
office-ui-dialog {
	--office-dialog-width: var(--office-options-width);
	--office-dialog-max-width: var(--office-options-width);
	--office-dialog-max-height: 88vh;
}
.custom {
	max-height: calc(88vh - var(--office-options-chrome-height));
	overflow: auto;
	font-size: var(--office-font-size-sm);
}
.layout {
	display: grid;
	grid-template-columns: var(--office-options-nav-width) minmax(0, 1fr);
	height: var(--office-options-height);
	max-height: calc(88vh - var(--office-options-chrome-height));
	margin: calc(-1 * var(--office-space-4));
	font-size: var(--office-font-size-sm);
}
nav {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-0);
	padding: var(--office-space-2);
	border-inline-end: var(--office-border-width) solid var(--office-border);
	overflow: auto;
}
nav button {
	padding: var(--office-space-2) var(--office-space-2-5);
	border: 0;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	text-align: start;
	white-space: nowrap;
	cursor: pointer;
}
nav button:hover {
	background: var(--office-selected);
}
nav button[aria-selected='true'] {
	background: color-mix(in srgb, var(--office-accent) 14%, transparent);
	color: var(--office-accent-ink);
	font-weight: 600;
}
nav button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
[role='tabpanel'] {
	min-width: 0;
	padding: var(--office-space-3-5) var(--office-space-5);
	overflow: auto;
}
.lead {
	margin: 0 0 var(--office-space-3);
	font-weight: 600;
}
.unavailable {
	margin: 0 0 var(--office-space-3);
	color: var(--office-muted-foreground);
}
section {
	margin: 0 0 var(--office-space-4);
}
h3 {
	margin: 0 0 var(--office-space-1);
	padding-bottom: var(--office-space-0);
	border-bottom: var(--office-border-width) solid var(--office-border);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-2xs);
	font-weight: 700;
	letter-spacing: 0.04em;
	text-transform: uppercase;
}
.desc {
	margin: 0 0 var(--office-space-2);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.row {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-3);
	min-height: var(--office-options-row-height);
	padding: var(--office-space-0) 0;
	cursor: pointer;
}
.row.indent {
	padding-inline-start: var(--office-space-6);
}
.row[data-disabled] {
	color: var(--office-muted-foreground);
	cursor: default;
}
.label {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1);
	min-width: 0;
}
input[type='text'],
input[type='number'],
select {
	box-sizing: border-box;
	max-width: 55%;
	padding: var(--office-space-1) var(--office-space-1-5);
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-field-radius);
	background: var(--office-field-background);
	color: var(--office-field-foreground);
	font: inherit;
}
input[type='text']:focus-visible,
input[type='number']:focus-visible,
select:focus-visible {
	border-color: var(--office-field-border-focus);
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
input[type='text'] {
	width: var(--office-options-text-width);
}
input[type='number'] {
	width: var(--office-options-number-width);
	text-align: end;
}
input:disabled,
select:disabled {
	opacity: 0.55;
}
input[type='checkbox'] {
	flex: none;
	width: var(--office-options-check-size);
	height: var(--office-options-check-size);
	margin: 0;
	appearance: none;
	display: inline-grid;
	place-content: center;
	box-sizing: border-box;
	border: var(--office-border-width) solid var(--office-checkbox-border);
	border-radius: var(--office-checkbox-radius);
	background: var(--office-checkbox-background);
	cursor: inherit;
}
input[type='checkbox']:checked {
	border-color: var(--office-checkbox-accent);
	background: var(--office-checkbox-accent);
}
input[type='checkbox']:checked::after {
	content: '';
	width: calc(var(--office-options-check-size) * 0.7);
	height: calc(var(--office-options-check-size) * 0.7);
	background: var(--office-checkbox-accent-foreground);
	clip-path: polygon(14% 52%, 0 66%, 38% 100%, 100% 22%, 86% 8%, 38% 72%);
}
input[type='checkbox']:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (forced-colors: active) {
	input[type='checkbox']:checked {
		background: Highlight;
	}
	input[type='checkbox']:checked::after {
		background: HighlightText;
	}
}
.number {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1-5);
}
.unit {
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
}
.info {
	display: inline-grid;
	place-items: center;
	flex: none;
	width: var(--office-info-size);
	height: var(--office-info-size);
	border: var(--office-border-width) solid currentColor;
	border-radius: 50%;
	font-size: var(--office-font-size-3xs);
	font-style: normal;
	color: var(--office-accent-ink);
	opacity: 0.75;
	cursor: help;
}
.actions {
	display: flex;
	flex: 1;
	justify-content: flex-end;
	gap: var(--office-space-2);
}
.actions button,
.ordered-list button,
.section-action {
	min-width: var(--office-dialog-button-min-width);
	min-height: var(--office-control-height-md);
	padding: 0 var(--office-space-3);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-surface);
	color: inherit;
	font: inherit;
	font-size: var(--office-font-size-sm);
	cursor: pointer;
}
.actions button:hover,
.section-action:hover,
.ordered-list button:hover:not(:disabled, [aria-disabled='true']) {
	background: var(--office-selected);
}
.ordered-list ol {
	margin: var(--office-space-2) 0 0;
	padding: 0;
	list-style: none;
}
.ordered-list li {
	display: flex;
	align-items: center;
	gap: var(--office-space-1);
	padding: var(--office-space-0) 0;
}
.ordered-list li span,
.ordered-list-add label {
	flex: 1;
}
.ordered-list-add {
	flex-wrap: wrap;
	cursor: auto;
}
.ordered-list li button {
	min-width: var(--office-control-height-md);
	padding: 0 var(--office-space-1);
}
.ordered-list button:is(:disabled, [aria-disabled='true']) {
	opacity: 0.55;
	cursor: default;
}
.ordered-list button:focus-visible,
.section-action:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.actions .primary {
	border-color: var(--office-accent);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
.actions .primary:hover {
	background: var(--office-accent);
	filter: brightness(1.08);
}
@media (max-width: 767px) {
	.layout {
		grid-template-columns: minmax(0, 1fr);
		grid-template-rows: auto minmax(0, 1fr);
	}
	nav {
		flex-direction: row;
		border-inline-end: 0;
		border-bottom: var(--office-border-width) solid var(--office-border);
	}
	nav button,
	.actions button,
	.ordered-list button,
	.section-action {
		min-height: var(--office-target-size-touch);
	}
	.ordered-list li button {
		min-width: var(--office-target-size-touch);
	}
	.row {
		min-height: var(--office-target-size-touch);
	}
	input[type='text'],
	input[type='number'],
	select {
		min-height: var(--office-target-size-touch);
	}
	.actions {
		flex-wrap: wrap;
	}
}
@media (forced-colors: active) {
	nav button[aria-selected='true'] {
		outline: var(--office-border-width) solid Highlight;
	}
}
`;

// src/dialog/options-dialog.ts
var DEFAULT_LABELS = {
  ok: "OK",
  cancel: "Cancel",
  reset: "Reset all options",
  categories: "Categories",
  close: "Close"
}, OfficeUiOptionsDialog = class extends OfficeElement {
  static styles = controlStyles(options_dialog_default);
  static properties = {
    open: flag,
    live: flag,
    customBody: { ...flag, attribute: "custom-body" },
    heading: { type: String },
    categories: { attribute: false },
    defaults: { attribute: false },
    labels: { attribute: false },
    // `values` keeps a private copy and `category` validates its id, so both have accessors.
    active: { state: true }
  };
  committed = {};
  draftValues = {};
  constructor() {
    super(), this.open = false, this.live = false, this.customBody = false, this.heading = null, this.categories = [], this.defaults = null, this.labels = {}, this.active = "";
  }
  get draft() {
    return this.draftValues;
  }
  get values() {
    return { ...this.committed };
  }
  set values(value) {
    this.committed = { ...value }, (!present(this.open) || present(this.live)) && (this.draftValues = { ...value }), this.requestUpdate("values");
  }
  /** The selected category id. */
  get category() {
    return this.active;
  }
  set category(id) {
    this.categories.some((category) => category.id === id) && (this.active = id);
  }
  show() {
    this.open = true;
  }
  /** Closes without applying: the draft is dropped and `office-options-cancel` is emitted. */
  close() {
    let wasOpen = present(this.open);
    this.open = false, wasOpen && this.fire("office-options-cancel", {});
  }
  commit() {
    let changed = Object.keys(this.draftValues).filter(
      (key) => this.draftValues[key] !== this.committed[key]
    );
    this.committed = { ...this.draftValues }, this.fire("office-options-change", { values: { ...this.committed }, changed }), this.open = false;
  }
  resetAll() {
    if (present(this.live)) {
      this.fire("office-options-reset", {});
      return;
    }
    this.draftValues = { ...this.draftValues, ...this.defaults }, this.requestUpdate();
  }
  /** Panes the product slots in sit outside the dialog's own focus trap: let Tab walk through them. */
  onPaneKey(event) {
    if (event.key !== "Tab") return;
    let origin = event.composedPath()[0];
    origin instanceof Node && !this.renderRoot.contains(origin) && event.stopPropagation();
  }
  onNavKey(event) {
    let tabs = [...this.renderRoot.querySelectorAll('nav [role="tab"]')], at = tabs.findIndex((tab) => tab.getAttribute("aria-selected") === "true"), step = { ArrowDown: 1, ArrowRight: 1, ArrowUp: -1, ArrowLeft: -1 }[event.key], target = event.key === "Home" ? tabs[0] : event.key === "End" ? tabs.at(-1) : step ? tabs[(at + step + tabs.length) % tabs.length] : void 0;
    target && (event.preventDefault(), this.category = target.dataset.category, this.renderRoot.querySelector('nav [aria-selected="true"]')?.focus());
  }
  /** Native controls and popups follow the theme: dark when `--office-background` is dark. */
  syncColorScheme() {
    let probe = this.ownerDocument.createElement("span");
    probe.style.cssText = "display:none;background-color:var(--office-background)", this.renderRoot.append(probe);
    let match = /\d+(\.\d+)?/g, background = "";
    try {
      background = getComputedStyle(probe).backgroundColor;
    } catch {
    }
    if (probe.remove(), !background) return;
    let [r = 255, g = 255, b = 255] = (background.match(match) ?? []).slice(0, 3).map(Number);
    this.style.colorScheme = 0.2126 * r + 0.7152 * g + 0.0722 * b < 128 ? "dark" : "light";
  }
  updated(changed) {
    changed.has("open") && present(this.open) && this.syncColorScheme(), changed.has("active") && this.active && this.fire("office-options-category", { id: this.active });
  }
  willUpdate(changed) {
    this.categories.some((category) => category.id === this.active) || (this.active = this.categories[0]?.id ?? ""), changed.has("open") && present(this.open) && (this.draftValues = { ...this.committed });
  }
  set(key, next) {
    this.draftValues[key] = next, present(this.live) && (this.committed[key] = next), this.fire("office-option-input", { key, value: next }), this.requestUpdate();
  }
  pane(category) {
    return category ? html`
			${category.description ? html`<p class="lead">${category.description}</p>` : ""}
			${category.disabled ? html`<p class="unavailable">${category.disabled}</p>` : ""}
			${category.sections.map(
      (section) => html`<section>
						<h3>${section.title}</h3>
						${section.description ? html`<p class="desc">${section.description}</p>` : ""}
						${section.controls.map((control) => optionRow(this, control))}
						${section.action ? html`<button
										type="button"
										class="section-action"
										aria-haspopup="dialog"
										@click=${() => section.action?.run()}
										>${section.action.label}</button
									>` : ""}
						${section.slot ? html`<slot name=${section.slot}></slot>` : ""}
					</section>`
    )}
			${category.custom ? html`<slot name="pane-${category.id}"></slot>` : ""}
		` : "";
  }
  render() {
    let category = this.categories.find((entry) => entry.id === this.active), text = { ...DEFAULT_LABELS, ...this.labels };
    return html`
			<office-ui-dialog
				heading=${this.heading ?? "Options"}
				close-label=${text.close}
				?open=${present(this.open)}
				@office-dialog-close=${(event) => {
      event.defaultPrevented || (present(this.live) ? this.commit() : this.close());
    }}
			>
				${present(this.customBody) ? html`<div class="custom" @keydown=${this.onPaneKey}><slot name="body"></slot></div>` : this.layout(category, text)}
			</office-ui-dialog>
		`;
  }
  layout(category, text) {
    return html`
			<div class="layout">
				<nav
					role="tablist"
					aria-orientation="vertical"
					aria-label=${text.categories}
					@keydown=${this.onNavKey}
				>
					${this.categories.map(
      (entry) => html`<button
								type="button"
								role="tab"
								id="tab-${entry.id}"
								data-category=${entry.id}
								aria-controls="pane"
								aria-selected=${String(entry.id === this.active)}
								tabindex=${entry.id === this.active ? 0 : -1}
								@click=${() => this.category = entry.id}
								>${entry.label}</button
							>`
    )}
				</nav>
				<div
					role="tabpanel"
					id="pane"
					@keydown=${this.onPaneKey}
					aria-labelledby=${ifDefined(category ? `tab-${category.id}` : void 0)}
					>${this.pane(category)}</div
				>
			</div>
			<div slot="footer" class="actions">
				${this.defaults ? html`<button type="button" class="reset" data-action="reset" @click=${this.resetAll}>
								${text.reset}
							</button>` : ""}
				<button type="button" data-action="cancel" @click=${this.close}>${text.cancel}</button>
				<button type="button" class="primary" data-action="ok" @click=${this.commit}>
					${text.ok}
				</button>
			</div>
		`;
  }
}, defineOptionsDialog = definer(
  "office-ui-options-dialog",
  () => OfficeUiOptionsDialog,
  [defineDialog]
);

// raw-css:src/ribbon/ribbon-stack.css?raw
var ribbon_stack_default = `:host {
	display: inline-flex;
	flex-direction: column;
	align-items: flex-start;
	justify-content: flex-start;
	gap: var(--office-space-px);
	align-self: stretch;
}
:host([orientation='horizontal']) {
	flex-direction: row;
	align-items: center;
	gap: var(--office-space-0);
	align-self: auto;
}
::slotted(*) {
	flex-shrink: 0;
}
`;

// src/ribbon/ribbon-stack.ts
var OfficeUiRibbonStack = class extends OfficeElement {
  static styles = controlStyles(ribbon_stack_default);
  render() {
    return html`<slot></slot>`;
  }
}, defineRibbonStack = definer("office-ui-ribbon-stack", () => OfficeUiRibbonStack);

// raw-css:src/ribbon/ribbon-toolbar.css?raw
var ribbon_toolbar_default = `:host {
	display: flex;
	flex-wrap: wrap;
	align-items: stretch;
	gap: var(--office-space-0);
	padding: var(--office-space-0) var(--office-space-1);
	background: var(--office-surface);
	border-bottom: var(--office-border-width) solid var(--office-border);
}

@media (forced-colors: active) {
	:host {
		border-bottom-color: CanvasText;
		background: Canvas;
	}
}
`;

// src/ribbon/ribbon-toolbar.ts
var ITEM = "office-ui-button, office-ui-menu-button, office-ui-select, office-ui-checkbox, office-ui-switch", OfficeUiToolbar = class extends OfficeElement {
  static styles = controlStyles(ribbon_toolbar_default);
  constructor() {
    super(), this.addEventListener("keydown", (event) => this.onKey(event));
  }
  items() {
    return [...this.querySelectorAll(ITEM)].filter(
      (el) => !el.hasAttribute("disabled")
    );
  }
  onKey(event) {
    let vertical = this.getAttribute("aria-orientation") === "vertical", next = vertical ? "ArrowDown" : "ArrowRight";
    if (![next, vertical ? "ArrowUp" : "ArrowLeft", "Home", "End"].includes(event.key)) return;
    let items = this.items(), from = items.findIndex((el) => el === event.target || el.contains(event.target));
    if (from < 0 || items.length === 0) return;
    event.preventDefault();
    let index = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : (from + (event.key === next ? 1 : -1) + items.length) % items.length;
    items[index]?.focus();
  }
  willUpdate() {
    this.setAttribute("role", "toolbar");
  }
  render() {
    return html`<slot></slot>`;
  }
}, defineToolbar = definer("office-ui-toolbar", () => OfficeUiToolbar);

// src/form/select-menu.ts
var SELECT_OPTION_ATTRIBUTES = [
  "value",
  "disabled",
  "label",
  "selected",
  "hidden",
  "data-display-label",
  "data-description",
  "style"
];
function collectSelectChoices(options) {
  return options.map((option) => {
    let parent = option.parentElement, group = parent?.localName === "optgroup" ? parent : null;
    return {
      value: option.value,
      label: option.label || option.textContent?.trim() || "",
      disabled: option.disabled || !!group?.disabled,
      hidden: !!option.hidden || !!group?.hidden,
      group: group?.label ?? "",
      ...option.dataset.displayLabel ? { displayLabel: option.dataset.displayLabel } : {},
      ...option.dataset.description ? { description: option.dataset.description } : {},
      ...option.style.fontFamily ? { fontFamily: option.style.fontFamily } : {}
    };
  });
}
function tokenPx2(el, name, fallback) {
  let value = el.ownerDocument.defaultView?.getComputedStyle(el).getPropertyValue(name).trim(), px = value?.endsWith("px") ? parseFloat(value) : NaN;
  return Number.isFinite(px) ? px : fallback;
}
function positionSelectMenu(menu, trigger, host) {
  let view = menu.ownerDocument.defaultView, rect = trigger.getBoundingClientRect(), margin = tokenPx2(host, "--office-space-2", 8), gap = tokenPx2(host, "--office-space-1", 4), width = Math.max(0, view.innerWidth - margin * 2), below = Math.max(0, view.innerHeight - rect.bottom - gap - margin), above = Math.max(0, rect.top - gap - margin);
  menu.style.minWidth = `${Math.min(rect.width, width)}px`, menu.style.maxWidth = `${width}px`;
  let cap = host.getAttribute("data-font-picker") === "family" ? tokenPx2(host, "--office-font-picker-max-height", 320) : tokenPx2(host, "--office-select-max-height", 240);
  menu.style.maxHeight = `${cap}px`;
  let preferred = menu.getBoundingClientRect().height, flip = below < preferred && above > below;
  menu.style.maxHeight = `${Math.min(cap, flip ? above : below)}px`;
  let { height, width: menuWidth } = menu.getBoundingClientRect();
  menu.style.top = `${Math.max(margin, flip ? rect.top - gap - height : rect.bottom + gap)}px`, menu.style.left = `${Math.max(margin, Math.min(rect.left, view.innerWidth - menuWidth - margin))}px`;
}
function nextSelectActive(choices, active, step) {
  for (let i = 0; i < choices.length; i++)
    if (active = (active + step + choices.length) % choices.length, !choices[active].disabled && !choices[active].hidden) return active;
  return active;
}
var SELECT_PAGE_SIZE = 8;
function pageSelectActive(choices, active, direction) {
  let usable = (index) => !choices[index]?.disabled && !choices[index]?.hidden, last = choices.length - 1, target = Math.max(0, Math.min(last, Math.max(active, 0) + direction * SELECT_PAGE_SIZE));
  for (let index = target; index >= 0 && index <= last; index -= direction)
    if (usable(index)) return index;
  return active;
}

// raw-css:src/form/select.css?raw
var select_default = `/*
 * \`variant="ribbon-font"\` and \`variant="ribbon-icon"\` are the compact ribbon combo and icon
 * picker; \`data-font-picker="family"\` widens and lengthens the popup. Moved from pptx-viewer
 * (\`select-styles.ts\`, \`select-ribbon-styles.ts\`) and expressed in tokens.
 */
:host {
	display: inline-block;
	box-sizing: border-box;
	min-width: 0;
	max-width: 100%;
	color: var(--office-foreground);
	font: inherit;
	font-size: var(--office-font-size-sm);
	vertical-align: middle;
}
:host([disabled]) {
	opacity: 0.5;
	cursor: not-allowed;
}
button {
	box-sizing: border-box;
	width: 100%;
	min-height: var(--office-field-height);
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2-5);
	padding: var(--office-space-1) var(--office-space-1-5);
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-field-radius);
	background: var(--office-select-background);
	color: inherit;
	font: inherit;
	font-size: inherit;
	text-align: start;
	cursor: pointer;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
button:disabled {
	cursor: not-allowed;
}
.value {
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}
.chevron svg {
	display: none;
}
.chevron {
	flex: none;
	width: var(--office-chevron-size);
	height: var(--office-chevron-size);
	margin: 0 var(--office-space-0) var(--office-space-0) 0;
	border-right: calc(var(--office-border-width) * 1.5) solid currentColor;
	border-bottom: calc(var(--office-border-width) * 1.5) solid currentColor;
	transform: rotate(45deg);
}
:host([open]) .chevron {
	margin: var(--office-space-0) var(--office-space-0) 0 0;
	transform: rotate(225deg);
}

.menu {
	box-sizing: border-box;
	position: fixed;
	margin: 0;
	padding: var(--office-space-1);
	min-width: var(--office-select-menu-min-width);
	max-height: min(var(--office-select-max-height), 50vh);
	overflow: auto;
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-field-radius);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow);
	font: inherit;
	font-size: inherit;
}
.menu:not(:popover-open):not([data-fallback-open]) {
	display: none;
}
.option {
	display: block;
	box-sizing: border-box;
	width: 100%;
	padding: var(--office-space-1-5) var(--office-space-2);
	border-radius: var(--office-radius-sm);
	cursor: pointer;
	white-space: nowrap;
}
.group {
	padding: var(--office-space-1-5) var(--office-space-2) var(--office-space-0);
	color: var(--office-muted-foreground);
	font-size: 0.9em;
	font-weight: var(--office-font-weight-bold);
}
.option:not([aria-disabled='true']):hover,
.option[data-active]:not([aria-selected='true']) {
	background: var(--office-select-option-active);
}
.option[aria-selected='true'] {
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
.option[aria-selected='true']:hover {
	filter: brightness(1.08);
}
.option[aria-disabled='true'] {
	opacity: 0.45;
	cursor: not-allowed;
}
.description {
	flex: none;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-2xs);
}

/* Ribbon variants */
:host([variant^='ribbon-'][disabled]) {
	opacity: 0.4;
}
:host([variant^='ribbon-']) button {
	height: var(--office-ribbon-combo-height);
	min-height: var(--office-ribbon-combo-height);
	padding: var(--office-space-1) var(--office-space-2);
	gap: var(--office-space-1);
	border: var(--office-border-width) solid
		color-mix(in oklab, var(--office-border) 60%, transparent);
	border-radius: var(--office-radius-sm);
	font-size: var(--office-font-size-sm);
	background: color-mix(in oklab, var(--office-background) 60%, transparent);
	color: var(--office-foreground);
}
:host([variant^='ribbon-']) .value {
	flex: 1;
	min-width: 0;
}
:host([variant^='ribbon-']) .chevron {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	margin: 0;
	border: 0;
	transform: none;
}
:host([variant^='ribbon-']) .chevron svg {
	display: block;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
}
:host([variant='ribbon-font']) .chevron {
	color: var(--office-muted-foreground);
}
:host([variant='ribbon-font'][data-font-picker='size']) button {
	padding-inline: var(--office-space-1-5);
}
:host([variant='ribbon-icon']) button {
	width: var(--office-ribbon-icon-select-width);
	gap: var(--office-space-1-5);
	padding: var(--office-space-1-5) var(--office-space-2-5);
	border: 0;
	background: var(--office-surface);
	justify-content: center;
}
:host([variant='ribbon-icon']) :is(.value, .chevron) {
	display: none;
}
::slotted(svg[slot='icon']) {
	display: block;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	flex: none;
}
:host([variant^='ribbon-']) button:hover:not(:disabled) {
	background: var(--office-selected);
}
:host([variant^='ribbon-']) .menu {
	width: var(--office-select-ribbon-menu-width);
	padding: var(--office-space-1) 0;
	border-radius: var(--office-radius-lg);
	font-size: var(--office-font-size-sm);
}
:host([data-font-picker='family']) .menu {
	width: var(--office-font-picker-width);
}
:host([variant^='ribbon-']) .option {
	display: flex;
	justify-content: space-between;
	gap: var(--office-space-3);
	padding: var(--office-space-1-5) var(--office-space-3);
	border-radius: 0;
}
:host([variant^='ribbon-']) .option[aria-selected='true'] {
	background: transparent;
	color: var(--office-foreground);
}
:host([variant^='ribbon-']) .option:hover,
:host([variant^='ribbon-']) .option[data-active] {
	background: var(--office-surface);
	filter: none;
}
:host([variant^='ribbon-']) .group {
	padding: var(--office-space-2) var(--office-space-3) var(--office-space-1);
	text-transform: uppercase;
	letter-spacing: 0.02em;
	font-size: var(--office-font-size-2xs);
}

@media (pointer: coarse), (max-width: 767px) {
	button,
	:host([variant^='ribbon-']) button {
		min-height: var(--office-target-size-touch);
	}
	:host([variant^='ribbon-']) button {
		height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	button,
	.menu {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	.option[aria-selected='true'],
	.option[data-active],
	.option:not([aria-disabled='true']):hover,
	:host([variant^='ribbon-']) .option[aria-selected='true'],
	:host([variant^='ribbon-']) .option[data-active],
	:host([variant^='ribbon-']) .option:hover {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// src/form/select.ts
var uid2 = 0, OfficeUiSelect = class extends OfficeElement {
  static formAssociated = true;
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(select_default);
  static properties = {
    // `value` and `options` are derived from the `<option>` children, so they have accessors.
    value: { type: String, reflect: true, noAccessor: true },
    disabled: flag,
    open: flag,
    active: { state: true },
    choices: { state: true },
    opened: { state: true }
  };
  /** Attributes the trigger renders from: a change repaints it (a relabel on a language switch). */
  static watched = [
    "aria-label",
    "aria-description",
    "variant",
    "data-font-picker",
    "commit-on-reselect"
  ];
  internals;
  observer;
  menuId = `office-ui-select-options-${++uid2}`;
  requested = null;
  data = [];
  refreshFrame = 0;
  search = "";
  searchTimer = 0;
  defaultValue = "";
  constructor() {
    super(), this.disabled = false, this.open = false, this.active = -1, this.choices = [], this.opened = false;
    try {
      this.internals = this.attachInternals();
    } catch {
      this.internals = void 0;
    }
    let Observer = this.ownerDocument.defaultView?.MutationObserver;
    this.observer = Observer ? new Observer(() => {
      let view = this.ownerDocument.defaultView;
      this.refreshFrame || !view || (this.refreshFrame = view.requestAnimationFrame(() => {
        this.refreshFrame = 0, this.refresh();
      }));
    }) : void 0;
  }
  /** The `<option>` children, or the programmatic options when there are none. */
  get options() {
    let children = [...this.querySelectorAll("option")];
    return children.length ? children : this.data;
  }
  set options(next) {
    this.data = [...next], this.refresh();
  }
  get value() {
    let requested = this.requested, choices = this.choices.length ? this.choices : this.collect();
    return requested !== null && this.getAttribute("variant") === "ribbon-font" || requested !== null && (!choices.length || choices.some((c) => c.value === requested)) ? requested : [...this.querySelectorAll("option")].find((option) => option.selected)?.value ?? choices.find((choice) => !choice.disabled && !choice.hidden)?.value ?? choices[0]?.value ?? requested ?? "";
  }
  set value(next) {
    this.requested = String(next ?? ""), this.requestUpdate("value", void 0);
  }
  get selectedIndex() {
    return this.options.findIndex((option) => option.value === this.value);
  }
  set selectedIndex(index) {
    this.value = this.options[index]?.value ?? "";
  }
  get menu() {
    return this.renderRoot.querySelector(".menu");
  }
  get trigger() {
    return this.renderRoot.querySelector("button");
  }
  focus(options) {
    this.trigger?.focus(options);
  }
  formResetCallback() {
    this.value = this.defaultValue;
  }
  formDisabledCallback(disabled) {
    this.disabled = disabled;
  }
  connectedCallback() {
    this.defaultValue = this.getAttribute("value") ?? "", this.observer?.observe(this, {
      childList: true,
      subtree: true,
      attributes: true,
      characterData: true,
      attributeFilter: SELECT_OPTION_ATTRIBUTES
    }), this.choices = this.collect(), super.connectedCallback();
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.open = false, this.closePopup();
    let view = this.ownerDocument.defaultView;
    view?.clearTimeout(this.searchTimer), this.searchTimer = 0, this.search = "", this.observer?.disconnect(), this.refreshFrame && view?.cancelAnimationFrame(this.refreshFrame), this.refreshFrame = 0;
  }
  collect() {
    let children = [...this.querySelectorAll("option")];
    return children.length ? collectSelectChoices(children) : this.data.map((option) => ({
      value: option.value,
      label: option.label,
      disabled: option.disabled === true,
      hidden: false,
      group: ""
    }));
  }
  /** Re-read the choices after the `<option>` children or the `options` data changed. */
  refresh() {
    this.choices = this.collect(), this.requestUpdate();
  }
  isUsable(choice) {
    return !!choice && !choice.disabled && !choice.hidden;
  }
  show() {
    if (this.choices = this.collect(), present(this.disabled) || this.open || !this.choices.some((c) => this.isUsable(c))) return;
    let selected = this.choices.findIndex((c) => c.value === this.value && this.isUsable(c));
    this.active = selected >= 0 ? selected : this.choices.findIndex((c) => this.isUsable(c)), this.opened = true, this.open = true;
  }
  close() {
    this.open = false;
  }
  /** The popup is a top-layer popover: show or hide it as `open` changes. */
  openPopup() {
    let menu = this.menu;
    if (!menu) return;
    typeof menu.showPopover == "function" && menu.showPopover(), this.position();
    let view = this.ownerDocument.defaultView;
    this.ownerDocument.addEventListener("pointerdown", this.onOutside, true), view?.addEventListener("resize", this.position), view?.addEventListener("scroll", this.onScroll, true);
  }
  closePopup() {
    let view = this.ownerDocument.defaultView;
    view?.clearTimeout(this.searchTimer), this.search = "";
    try {
      this.menu?.matches(":popover-open") && this.menu.hidePopover();
    } catch {
    }
    this.ownerDocument.removeEventListener("pointerdown", this.onOutside, true), view?.removeEventListener("resize", this.position), view?.removeEventListener("scroll", this.onScroll, true);
  }
  onOutside = (event) => {
    event.composedPath().includes(this) || this.close();
  };
  /**
   * A scroll that carries the trigger out of its scroll container's visible area closes the
   * list, as a native select does, rather than leaving it floating over the ribbon; any other
   * scroll re-places it. Scrolling inside the list itself changes nothing.
   */
  onScroll = (event) => {
    let { menu, trigger } = this;
    if (!this.open || !menu || !trigger) return;
    let source = event.target;
    if (!(source === this || source instanceof Node && (source === menu || menu.contains(source)))) {
      if (source instanceof Element && composedContains(source, this)) {
        let box = trigger.getBoundingClientRect(), clip = source.getBoundingClientRect();
        if (box.top < clip.top - 1 || box.bottom > clip.bottom + 1) {
          this.close();
          return;
        }
      }
      this.position();
    }
  };
  position = () => {
    let { menu, trigger } = this;
    this.open && menu && trigger && positionSelectMenu(menu, trigger, this);
  };
  move(step) {
    this.open || this.show(), this.open && (this.active = nextSelectActive(this.choices, this.active, step));
  }
  commit(index) {
    let choice = this.choices[index];
    if (!choice || !this.isUsable(choice)) return;
    let changed = this.value !== choice.value;
    this.value = choice.value, this.close(), this.trigger?.focus(), (changed || this.hasAttribute("commit-on-reselect")) && (this.dispatchEvent(new Event("input", { bubbles: true, composed: true })), this.dispatchEvent(new Event("change", { bubbles: true, composed: true })));
  }
  onKeyDown(event) {
    if (present(this.disabled)) return;
    let stop = () => {
      event.preventDefault(), event.stopPropagation();
    };
    event.key === "ArrowDown" || event.key === "ArrowUp" ? (stop(), this.move(event.key === "ArrowDown" ? 1 : -1)) : event.key === "Home" || event.key === "End" ? (stop(), this.show(), this.active = event.key === "Home" ? nextSelectActive(this.choices, -1, 1) : nextSelectActive(this.choices, 0, -1)) : event.key === "PageUp" || event.key === "PageDown" ? (stop(), this.show(), this.active = pageSelectActive(this.choices, this.active, event.key === "PageDown" ? 1 : -1)) : event.key === "Enter" || event.key === " " ? (stop(), this.open ? this.commit(this.active) : this.show()) : event.key === "Escape" && this.open ? (stop(), this.close(), this.trigger?.focus()) : event.key === "Tab" ? this.close() : event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey && (event.stopPropagation(), this.typeAhead(event.key));
  }
  typeAhead(key) {
    let view = this.ownerDocument.defaultView;
    this.search += key.toLocaleLowerCase(), view?.clearTimeout(this.searchTimer), this.searchTimer = view?.setTimeout(() => {
      this.search = "";
    }, 700) ?? 0, this.show();
    let index = this.choices.findIndex(
      (choice) => this.isUsable(choice) && choice.label.toLocaleLowerCase().startsWith(this.search)
    );
    index >= 0 && (this.active = index);
  }
  willUpdate() {
    this.choices = this.collect(), this.requested === null && this.choices.length && (this.requested = this.value, this.requestUpdate("value", void 0)), this.internals?.setFormValue?.(present(this.disabled) ? null : this.value), present(this.disabled) && this.open && (this.open = false);
  }
  updated(changed) {
    changed.has("open") && (this.open ? this.openPopup() : changed.get("open") !== void 0 && this.closePopup()), this.open && (this.position(), this.menu?.querySelector("[data-active]")?.scrollIntoView?.({ block: "nearest" }));
  }
  optionTemplates() {
    let previousGroup = "";
    return this.choices.map((choice, index) => {
      if (choice.hidden) return "";
      let heading = choice.group && choice.group !== previousGroup ? html`<div class="group" role="presentation">${choice.group}</div>` : "";
      previousGroup = choice.group;
      let text = choice.displayLabel ?? choice.label, note = choice.description ? html`<span class="description">${choice.description}</span>` : "";
      return html`${heading}<div
					class="option"
					role="option"
					id="${this.menuId}-${index}"
					data-index=${index}
					?data-active=${this.open && index === this.active}
					aria-selected=${String(choice.value === this.value)}
					aria-disabled=${String(choice.disabled)}
					style=${styleMap({ "font-family": choice.fontFamily })}
					>${text}${note}</div
				>`;
    });
  }
  render() {
    let value = this.value, shown = this.choices.find((choice) => choice.value === value), name = this.getAttribute("aria-label"), open = present(this.open), native = typeof HTMLElement.prototype.showPopover == "function";
    return html`
			<button
				part="trigger"
				type="button"
				role="combobox"
				aria-haspopup="listbox"
				aria-expanded=${String(open)}
				aria-controls=${this.menuId}
				aria-label=${ifDefined(name ?? void 0)}
				aria-description=${ifDefined(this.getAttribute("aria-description") ?? void 0)}
				aria-activedescendant=${ifDefined(
      open && this.active >= 0 ? `${this.menuId}-${this.active}` : void 0
    )}
				?disabled=${present(this.disabled)}
				@click=${() => this.open ? this.close() : this.show()}
				@keydown=${this.onKeyDown}
			>
				<slot name="icon"></slot>
				<span class="value" part="value">${shown?.displayLabel ?? shown?.label ?? value}</span>
				<span class="chevron" part="indicator" aria-hidden="true">
					<svg
						viewBox="0 0 24 24"
						fill="none"
						stroke="currentColor"
						stroke-width="2"
						stroke-linecap="round"
						stroke-linejoin="round"
					>
						<path d="m6 9 6 6 6-6"></path>
					</svg>
				</span>
			</button>
			<div
				class="menu"
				id=${this.menuId}
				role="listbox"
				popover="manual"
				part="popup"
				?data-fallback-open=${open && !native}
				@pointerdown=${(event) => {
      event.target.closest("[data-index]") && event.preventDefault();
    }}
				@click=${(event) => {
      let target = event.target.closest("[data-index]");
      target && this.commit(Number(target.dataset.index));
    }}
			>
				${this.querySelector('[slot="custom"]') ? html`<slot name="custom"></slot>` : ""}
				${this.opened ? keyed(value, this.optionTemplates()) : ""}
			</div>
		`;
  }
}, defineSelect = definer("office-ui-select", () => OfficeUiSelect);
function composedContains(ancestor, node) {
  for (let current = node; current; ) {
    if (current === ancestor) return true;
    current = current instanceof ShadowRoot ? current.host : current.parentNode;
  }
  return false;
}

// raw-css:src/chrome/status-bar.css?raw
var status_bar_default = `:host {
	display: flex;
	align-items: center;
	gap: var(--office-space-3);
	min-height: var(--office-status-bar-height);
	padding: 0 var(--office-space-2);
	font-size: var(--office-font-size-xs);
	background: var(--office-surface);
	color: var(--office-foreground);
	border-top: var(--office-border-width) solid var(--office-border);
	font-family: var(--office-font);
}
::slotted([slot='end']) {
	margin-inline-start: auto;
}
.bar {
	display: contents;
}
[hidden] {
	display: none !important;
}
:host([data-controlled]) {
	display: block;
	flex: none;
	padding: 0;
	gap: 0;
}
:host([data-controlled]) .bar {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-1);
	width: 100%;
	min-height: var(--office-status-bar-height);
	padding: var(--office-space-0) var(--office-space-2);
	color: var(--office-muted-foreground);
}
:host([data-controlled]) ::slotted([slot='end']) {
	margin-inline-start: 0;
}
.items {
	display: flex;
	flex: 0 1 auto;
	align-items: center;
	min-width: 0;
	overflow: hidden;
}
.item {
	flex: 0 1 auto;
	min-width: 0;
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}
/* The page counter is the one text that stays whole. */
.item[aria-live] {
	flex: none;
}
.item + .item::before {
	content: '';
	display: inline-block;
	width: var(--office-border-width);
	height: var(--office-space-3);
	margin: 0 var(--office-space-2);
	vertical-align: middle;
	background: var(--office-border);
	opacity: var(--office-status-bar-separator-opacity);
}
.item.sr,
.item.sr::before {
	position: absolute;
	width: var(--office-space-px);
	height: var(--office-space-px);
	margin: calc(-1 * var(--office-space-px));
	padding: 0;
	overflow: hidden;
	clip-path: inset(50%);
	white-space: nowrap;
	border: 0;
}
.item.sr::before {
	display: none;
}
.item.saving {
	color: var(--office-warning);
}
.item.error {
	color: var(--office-danger);
}
.spacer {
	flex: 1;
}
.toggles,
.group {
	display: flex;
	align-items: center;
	gap: var(--office-space-0);
}
/* The cards look (look.ts) turns the view switcher and the zoom into pills. */
.group {
	border-radius: var(--_office-look-pill, 0);
	background: var(--_office-look-pill-track, transparent);
}
.group button {
	border-radius: var(--_office-look-pill, var(--office-radius-sm));
}
.sep {
	flex: none;
	width: var(--office-border-width);
	height: var(--office-space-3);
	margin: 0 var(--office-space-0);
	background: var(--office-border);
	opacity: var(--office-status-bar-separator-opacity);
}
.bar button {
	box-sizing: border-box;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: var(--office-space-1);
	min-width: var(--office-control-height-xs);
	min-height: var(--office-control-height-xs);
	padding: var(--office-space-1);
	border: 0;
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: inherit;
	font: inherit;
	cursor: pointer;
	touch-action: manipulation;
}
.bar .text-action {
	display: inline-block;
	padding-inline: 0 var(--office-space-1);
}
.bar .text-action:focus-visible {
	outline-offset: calc(-1 * var(--office-focus-width));
}
.bar button:hover {
	background: var(--office-selected);
	color: var(--office-foreground);
}
.bar button[aria-pressed='true'] {
	color: var(--office-accent-ink);
}
.bar button:active {
	opacity: 0.8;
}
.bar button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.bar svg {
	flex: none;
	width: var(--office-icon-size);
	height: var(--office-icon-size);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
.toggle svg,
.zoom-step svg {
	width: var(--office-icon-size-sm);
	height: var(--office-icon-size-sm);
}
.zoom-fit {
	min-width: var(--office-zoom-value-width);
	font-variant-numeric: tabular-nums;
}
@media (max-width: 767px) {
	.narrow-hide,
	.toggle .label {
		display: none !important;
	}
}
@media (pointer: coarse) {
	.bar button {
		min-width: var(--office-touch-target, 44px);
		min-height: var(--office-touch-target, 44px);
	}
}
@media (forced-colors: active) {
	:host {
		background: Canvas;
		color: CanvasText;
		border-top-color: CanvasText;
	}
	.bar button {
		color: ButtonText;
	}
	.bar button:hover {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
	.bar button[aria-pressed='true'] {
		border: var(--office-border-width) solid Highlight;
	}
	.bar button:focus-visible {
		outline-color: Highlight;
	}
	.sep,
	.item + .item::before {
		background: CanvasText;
	}
}
`;

// src/chrome/status-bar.ts
var zoomPercentText = (percent3) => `${Math.round(percent3)}%`, zoomFitName = (percent3, fitLabel) => `${zoomPercentText(percent3)}, ${fitLabel}`, OfficeUiStatusBar = class extends OfficeElement {
  static activateEvent = "office-status-activate";
  static styles = controlStyles(status_bar_default);
  static properties = {
    // Setting `state` marks the bar controlled, so it has an accessor below.
    label: { type: String },
    hasCollaboration: { state: true }
  };
  model;
  constructor() {
    super(), this.label = null, this.hasCollaboration = false;
  }
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value ?? void 0, this.toggleAttribute("data-controlled", this.model !== void 0), this.requestUpdate("state");
  }
  activate(id) {
    this.fire(this.constructor.activateEvent, { id });
  }
  /** Keep native activation out of the host document's navigation shortcuts. */
  onKeydown(event) {
    let { key, ctrlKey, metaKey, altKey } = event;
    (key === " " || key === "Enter") && !ctrlKey && !metaKey && !altKey && event.stopPropagation();
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.hasAttribute("aria-label") || this.setAttribute("aria-label", this.label ?? "Status");
  }
  button(className, spec) {
    return html`<button
			type="button"
			class=${className}
			data-id=${spec.id}
			title=${spec.label}
			aria-label=${spec.label}
			aria-pressed=${ifDefined(spec.pressed === void 0 ? void 0 : String(spec.pressed))}
			?hidden=${spec.hidden === true}
			?disabled=${spec.disabled === true}
			@click=${() => this.activate(spec.id)}
			@keydown=${this.onKeydown}
			>${glyph(spec.icon, "icon")}${spec.text ? html`<span class="label">${spec.text}</span>` : ""}</button
		>`;
  }
  zoomStep(id, label, icon) {
    return html`<button
			type="button"
			class="zoom-step"
			data-id=${id}
			title=${label}
			aria-label=${label}
			@click=${() => this.activate(id)}
			@keydown=${this.onKeydown}
			>${glyph(icon, "icon")}</button
		>`;
  }
  render() {
    let state = this.model, items = state?.items ?? [], toggles = state?.toggles ?? [], views = state?.views || [], zoom = state?.zoom, viewsHidden = views.every((spec) => spec.hidden === true), togglesHidden = toggles.every((spec) => spec.hidden === true), zoomHidden = !zoom || zoom.hidden === true, percent3 = zoom ? zoomPercentText(zoom.percent) : "", fitName = zoom ? zoomFitName(zoom.percent, zoom.fitLabel) : "";
    return html`
			<div class="bar" part="bar">
				<span class="items" ?hidden=${items.length === 0}>
					${repeat(
      items,
      (spec) => spec.id,
      (spec) => spec.action ? html`<button
										type="button"
										class="item text-action"
										data-item=${spec.id}
										title=${ifDefined(spec.title)}
										@click=${() => this.activate(spec.id)}
										@keydown=${this.onKeydown}
										>${spec.text}</button
									>` : html`<span
										class="item${spec.tone === "saving" ? " saving" : ""}${spec.tone === "error" ? " error" : ""}${spec.narrowHide ? " narrow-hide" : ""}${spec.srOnly ? " sr" : ""}"
										data-item=${spec.id}
										title=${ifDefined(spec.title)}
										aria-live=${ifDefined(spec.live ? "polite" : void 0)}
										>${spec.text}</span
									>`
    )}
				</span>
				<slot></slot>
				<span class="spacer" ?hidden=${!state}></span>
				<slot name="summary"></slot>
				<span class="toggles" ?hidden=${togglesHidden}>
					${repeat(
      toggles,
      (spec) => spec.id,
      (spec) => this.button("toggle", spec)
    )}
				</span>
				<i class="sep tight" aria-hidden="true" ?hidden=${viewsHidden || togglesHidden}></i>
				<div class="group views" part="views" ?hidden=${viewsHidden}>
					${repeat(
      views,
      (spec) => spec.id,
      (spec) => this.button("view", spec)
    )}
				</div>
				<i class="sep tight" aria-hidden="true" ?hidden=${!this.hasCollaboration}></i>
				<slot
					name="collaboration"
					@slotchange=${(event) => this.hasCollaboration = event.target.assignedNodes().length > 0}
				></slot>
				<slot name="end"></slot>
				<i class="sep tight" aria-hidden="true" ?hidden=${zoomHidden}></i>
				<div class="group zoom" part="zoom" ?hidden=${zoomHidden}>
					${this.zoomStep("zoomOut", zoom?.outLabel ?? "", zoom?.outIcon ?? "minus")}
					<button
						type="button"
						class="zoom-fit"
						data-id="zoomFit"
						title=${zoom?.fitLabel ?? ""}
						aria-label=${fitName}
						@click=${() => this.activate("zoomFit")}
						@keydown=${this.onKeydown}
						>${percent3}</button
					>${this.zoomStep("zoomIn", zoom?.inLabel ?? "", zoom?.inIcon ?? "plus")}</div
				>
			</div>
		`;
  }
}, defineStatusBar = definer("office-ui-status-bar", () => OfficeUiStatusBar);

// raw-css:src/chrome/status-item.css?raw
var status_item_default = `:host {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1);
	white-space: nowrap;
}
.label {
	color: var(--office-muted-foreground);
}
button {
	all: unset;
	display: inline-flex;
	gap: var(--office-space-1);
	align-items: center;
	cursor: pointer;
	padding: 0 var(--office-space-1);
	min-height: var(--office-target-size);
	border-radius: var(--office-radius-sm);
}
button:hover {
	background: var(--office-background);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
}
@media (forced-colors: active) {
	.label {
		color: GrayText;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
span.wrap {
	display: inline-flex;
	gap: var(--office-space-1);
}
`;

// src/chrome/status-item.ts
var OfficeUiStatusItem = class extends OfficeElement {
  static shadowRootOptions = { ...LitElement.shadowRootOptions, delegatesFocus: true };
  static styles = controlStyles(status_item_default);
  static properties = {
    label: { type: String },
    value: { type: String, reflect: true },
    interactive: flag
  };
  constructor() {
    super(), this.label = "", this.value = "", this.interactive = false;
  }
  render() {
    let content = html`${this.label ? html`<span class="label">${this.label}</span>` : ""}<span
				class="value"
				>${this.value}</span
			>`;
    return this.interactive ? html`<button
					type="button"
					class="wrap"
					@click=${() => this.fire("office-status-activate", { id: this.getAttribute("id") ?? "" })}
					>${content}</button
				>` : html`<span class="wrap">${content}</span>`;
  }
}, defineStatusItem = definer("office-ui-status-item", () => OfficeUiStatusItem);

// raw-css:src/chrome/tab-strip.css?raw
var tab_strip_default = `:host {
	position: relative;
	display: flex;
	align-items: stretch;
	min-width: 0;
	min-height: var(--office-tab-height);
	gap: var(--office-space-0);
	padding: 0 var(--office-space-1-5);
	background: var(--office-surface);
	color: var(--office-muted-foreground);
	border-top: var(--office-border-width) solid var(--office-border);
	font-size: var(--office-font-size-sm);
	font-family: var(--office-font);
}
.step {
	flex: none;
	display: inline-grid;
	place-items: center;
	width: var(--office-target-size);
	min-height: var(--office-target-size);
	padding: 0;
	border: 0;
	background: transparent;
	color: inherit;
	cursor: pointer;
}
.step:disabled {
	opacity: 0.4;
	cursor: default;
}
.add {
	font-size: var(--office-font-size-xl);
	line-height: 1;
}
.add[hidden] {
	display: none;
}
.list {
	display: flex;
	align-items: stretch;
	min-width: 0;
	overflow-x: auto;
	scrollbar-width: thin;
}
.tab {
	flex: none;
	max-width: var(--office-tab-max-width);
	min-height: var(--office-target-size);
	margin-top: calc(-1 * var(--office-space-px));
	padding: var(--office-space-0) var(--office-space-3-5);
	overflow: hidden;
	white-space: nowrap;
	text-overflow: ellipsis;
	border: var(--office-border-width) solid transparent;
	border-top: 0;
	border-radius: 0 0 var(--office-radius) var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.tab:hover {
	color: var(--office-foreground);
}
.tab[aria-selected='true'] {
	border-color: var(--office-border);
	background: var(--office-background);
	color: var(--office-accent-ink);
	font-weight: 600;
	box-shadow: inset 0 var(--office-border-width-thick) 0 var(--office-accent);
}
:host([plain]) .tab[aria-selected='true'] {
	border-color: transparent;
	background: transparent;
	box-shadow: none;
}
::slotted([slot='after-tabs']) {
	align-self: center;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-focus-width));
}
svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
@media (forced-colors: active) {
	:host {
		border-top-color: CanvasText;
	}
	.tab[aria-selected='true'],
	:host([plain]) .tab[aria-selected='true'] {
		background: Highlight;
		color: HighlightText;
		forced-color-adjust: none;
	}
}

:host([reorderable]) .tab {
	touch-action: none;
}
.tab.dragging {
	opacity: 0.6;
}
.marker {
	position: absolute;
	top: var(--office-space-1);
	bottom: var(--office-space-1);
	width: var(--office-border-width-thick);
	margin-left: calc(-0.5 * var(--office-border-width-thick));
	background: var(--office-accent);
	pointer-events: none;
}
`;

// src/chrome/tab-drag.ts
function slotAt(tabs, clientX) {
  for (let i = 0; i < tabs.length; i++) {
    let box = tabs[i].getBoundingClientRect();
    if (clientX < box.left + box.width / 2) return i;
  }
  return tabs.length;
}
function indexAfterDrop(from, slot) {
  return slot > from ? slot - 1 : slot;
}
function wireTabDrag(host) {
  let { area } = host, doc = area.ownerDocument, state, marker, stop = (event) => event.stopPropagation(), swallowClick = () => {
    area.addEventListener("click", stop, { capture: true, once: true }), setTimeout(() => area.removeEventListener("click", stop, true), 0);
  }, clear = () => {
    marker?.remove(), marker = void 0, state?.tab.classList.remove(host.draggingClass), state = void 0, doc.removeEventListener("keydown", onKey, true);
  }, onKey = (event) => {
    event.key !== "Escape" || !state || (event.preventDefault(), event.stopPropagation(), state.dragging && swallowClick(), clear());
  }, onDown = (event) => {
    if (event.button !== 0) return;
    let tab = event.target.closest?.(host.tabSelector);
    !tab || !host.canDrag(tab) || (state = { tab, x: event.clientX, pointer: event.pointerId, dragging: false, slot: -1 }, doc.addEventListener("keydown", onKey, true));
  }, onMove = (event) => {
    if (!state || event.pointerId !== state.pointer) return;
    if (!state.dragging) {
      if (Math.abs(event.clientX - state.x) < 5) return;
      state.dragging = true, state.tab.classList.add(host.draggingClass);
      try {
        area.setPointerCapture?.(event.pointerId);
      } catch {
      }
    }
    let list2 = host.tabs(), [lo, hi] = host.limit?.(state.tab) ?? [0, list2.length];
    state.slot = Math.max(lo, Math.min(hi, slotAt(list2, event.clientX))), marker ??= doc.createElement("div"), marker.className = host.markerClass, marker.setAttribute("aria-hidden", "true");
    let box = host.markerBox.getBoundingClientRect(), rect = (list2[state.slot] ?? list2[list2.length - 1])?.getBoundingClientRect(), x = rect ? state.slot < list2.length ? rect.left : rect.right : 0;
    marker.style.left = `${x - box.left + host.markerBox.scrollLeft}px`, host.markerParent.append(marker);
  }, onUp = (event) => {
    if (!state || event.pointerId !== state.pointer) return;
    let { dragging, tab, slot } = state;
    clear(), !(!dragging || slot < 0) && (swallowClick(), host.drop(tab, slot));
  }, onCancel = (event) => {
    state && event.pointerId === state.pointer && clear();
  };
  return area.addEventListener("pointerdown", onDown), area.addEventListener("pointermove", onMove), area.addEventListener("pointerup", onUp), area.addEventListener("pointercancel", onCancel), () => {
    clear(), area.removeEventListener("pointerdown", onDown), area.removeEventListener("pointermove", onMove), area.removeEventListener("pointerup", onUp), area.removeEventListener("pointercancel", onCancel);
  };
}

// src/chrome/tab-strip.ts
var KEY_STEPS2 = {
  ArrowLeft: -1,
  ArrowRight: 1,
  ArrowUp: -1,
  ArrowDown: 1
}, OfficeUiTabStrip = class extends OfficeElement {
  static styles = controlStyles(tab_strip_default);
  static properties = {
    // `tabs` is sanitised and copied, `selected` reads as '' when unset: both have accessors.
    selected: { type: String, noAccessor: true },
    label: { type: String },
    previousLabel: { attribute: "previous-label", type: String },
    nextLabel: { attribute: "next-label", type: String },
    addLabel: { attribute: "add-label", type: String },
    addTitle: { attribute: "add-title", type: String },
    addDisabled: { attribute: "add-disabled", ...flag },
    disabled: flag,
    reorderable: flag,
    horizontalKeysOnly: { attribute: "horizontal-keys-only", ...flag }
  };
  disposeDrag;
  items = [];
  picked = null;
  constructor() {
    super(), this.label = null, this.previousLabel = null, this.nextLabel = null, this.addLabel = null, this.addTitle = null, this.addDisabled = false, this.disabled = false, this.reorderable = false, this.horizontalKeysOnly = false;
  }
  get tabs() {
    return this.items.map((tab) => ({ ...tab }));
  }
  set tabs(value) {
    let old = this.items;
    this.items = (Array.isArray(value) ? value : []).filter((tab) => tab && typeof tab.id == "string").map((tab) => ({
      id: tab.id,
      label: String(tab.label ?? ""),
      ...tab.title === void 0 ? {} : { title: String(tab.title) },
      ...tab.group === void 0 ? {} : { group: String(tab.group) }
    })), this.requestUpdate("tabs", old);
  }
  get selected() {
    return this.picked ?? "";
  }
  set selected(id) {
    let old = this.selected;
    this.picked = id === null ? null : String(id), this.reflectAttribute("selected", this.picked, {}), this.requestUpdate("selected", old);
  }
  index() {
    return this.items.findIndex((tab) => tab.id === this.selected);
  }
  move(delta, focus) {
    let target = this.items[Math.max(0, Math.min(this.items.length - 1, this.index() + delta))];
    target && this.choose(target.id, focus);
  }
  choose(id, focus) {
    present(this.disabled) || (id !== this.selected && this.fire("office-tab-select", { id }, true) && (this.selected = id), focus && [...this.renderRoot.querySelectorAll(".tab")].find((tab) => tab.dataset.id === this.selected)?.focus());
  }
  onListClick(event) {
    let tab = event.target.closest(".tab");
    tab?.dataset.id !== void 0 && this.choose(tab.dataset.id, false);
  }
  onKey(event) {
    if (!(present(this.horizontalKeysOnly) && (event.key === "ArrowUp" || event.key === "ArrowDown")))
      if (event.key === "Home" || event.key === "End") {
        event.preventDefault();
        let target = event.key === "Home" ? this.items[0] : this.items[this.items.length - 1];
        target && this.choose(target.id, true);
      } else KEY_STEPS2[event.key] !== void 0 && (event.preventDefault(), this.move(KEY_STEPS2[event.key], true));
  }
  connectedCallback() {
    super.connectedCallback(), this.hasUpdated && this.wireDrag();
  }
  disconnectedCallback() {
    this.disposeDrag?.(), this.disposeDrag = void 0, super.disconnectedCallback();
  }
  wireDrag() {
    let list2 = this.renderRoot.querySelector(".list");
    if (!list2 || this.disposeDrag) return;
    let tabs = () => [...list2.querySelectorAll(".tab")], groupOf = (tab) => this.items.find((item) => item.id === tab.dataset.id)?.group;
    this.disposeDrag = wireTabDrag({
      area: list2,
      tabs,
      tabSelector: ".tab",
      canDrag: (tab) => present(this.reorderable) && !present(this.disabled) && !!tab.dataset.id,
      draggingClass: "dragging",
      markerClass: "marker",
      markerParent: this.renderRoot,
      markerBox: this,
      limit: (tab) => {
        let group = groupOf(tab), same = tabs().filter((other) => groupOf(other) === group), first = tabs().indexOf(same[0]);
        return [first, first + same.length];
      },
      drop: (tab, slot) => {
        let from = tabs().indexOf(tab), index = indexAfterDrop(from, slot);
        from >= 0 && index !== from && this.fire("office-tab-reorder", { id: tab.dataset.id, index });
      }
    });
  }
  firstUpdated(_changed) {
    this.wireDrag();
  }
  /** Only a new selection or tab list scrolls the selected tab into view (it forces layout). */
  updated(changed) {
    !changed.has("selected") && !changed.has("tabs") || this.renderRoot.querySelector('.tab[aria-selected="true"]')?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  }
  render() {
    let disabled = present(this.disabled), index = this.index(), previous = this.previousLabel || "Previous", next = this.nextLabel || "Next";
    return html`
			<button
				type="button"
				class="step"
				aria-label=${previous}
				title=${previous}
				?disabled=${disabled || index <= 0}
				@click=${() => this.move(-1, false)}
				>${glyph("chevronLeft", "icon")}</button
			>
			<button
				type="button"
				class="step"
				aria-label=${next}
				title=${next}
				?disabled=${disabled || index < 0 || index >= this.items.length - 1}
				@click=${() => this.move(1, false)}
				>${glyph("chevronRight", "icon")}</button
			>
			<div
				class="list"
				role="tablist"
				aria-label=${this.label ?? "Tabs"}
				@click=${this.onListClick}
				@keydown=${this.onKey}
			>
				${this.items.map((item, at) => {
      let selected = item.id === this.selected;
      return html`<button
						type="button"
						class="tab"
						role="tab"
						data-id=${item.id}
						title=${item.title ?? item.label}
						aria-selected=${String(selected)}
						tabindex=${selected || index < 0 && at === 0 ? 0 : -1}
						?disabled=${disabled}
						>${item.label}</button
					>`;
    })}
			</div>
			<slot name="after-tabs"></slot>
			<button
				type="button"
				class="step add"
				aria-label=${this.addLabel ?? "Add"}
				title=${this.addTitle ?? this.addLabel ?? ""}
				?hidden=${!this.addLabel}
				?disabled=${disabled || present(this.addDisabled)}
				@click=${() => !present(this.addDisabled) && this.fire("office-command", { command: "tab-add" })}
				>+</button
			>
		`;
  }
}, defineTabStrip = definer("office-ui-tab-strip", () => OfficeUiTabStrip);

// raw-css:src/chrome/format-section.css?raw
var format_section_default = `:host {
	display: block;
	min-width: 0;
	color: var(--office-foreground);
	font-family: var(--office-font);
	font-size: var(--office-font-size-sm);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
:host([hidden]) {
	display: none;
}
summary {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
	/* The cards look (look.ts) sets the private properties; the fallbacks are the default look. */
	min-height: var(--_office-look-heading-height, var(--office-target-size));
	padding: var(--office-space-1);
	border-radius: var(--_office-look-control-radius, var(--office-radius-sm));
	font-size: var(--_office-look-heading-size, inherit);
	cursor: pointer;
	list-style: none;
	-webkit-user-select: none;
	user-select: none;
	font-weight: var(--office-font-weight-bold);
}
summary::-webkit-details-marker {
	display: none;
}
summary:hover {
	background: var(--office-surface);
}
summary:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(-1 * var(--office-border-width));
}
.chevron {
	flex: none;
	width: var(--office-icon-size-sm);
	height: var(--office-icon-size-sm);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
	transition: transform 120ms ease;
}
details[open] > summary .chevron {
	transform: rotate(90deg);
}
.label {
	flex: 1;
	min-width: 0;
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}
.badge {
	flex: none;
	padding: 0 var(--office-space-1);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-xs);
	font-weight: normal;
}
.body {
	padding: var(--office-space-1) var(--office-space-1) var(--office-space-3);
}
@media (prefers-reduced-motion: reduce) {
	.chevron {
		transition: none;
	}
}
@media (forced-colors: active) {
	summary:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/chrome/format-section.ts
var OfficeUiFormatSection = class extends OfficeElement {
  static toggleEvent = "office-section-toggle";
  static styles = controlStyles(format_section_default);
  static properties = {
    label: { type: String },
    open: flag,
    mixed: flag,
    mixedLabel: { type: String, attribute: "mixed-label" }
  };
  constructor() {
    super(), this.label = "", this.open = false, this.mixed = false, this.mixedLabel = "";
  }
  focus(options) {
    this.shadowRoot?.querySelector("summary")?.focus(options);
  }
  onToggle(event) {
    event.preventDefault();
    let open = !this.open, type = this.constructor.toggleEvent;
    this.fire(type, { open }, true) && (this.open = open);
  }
  render() {
    let mixed = this.mixed ? html`<span class="badge" part="badge">${this.mixedLabel || "Mixed"}</span>` : nothing;
    return html`<details ?open=${this.open}
			><summary part="heading" @click=${(event) => this.onToggle(event)}
				>${glyph("chevronRight", "chevron", true)}<span class="label" part="label"
					>${this.label}</span
				>${mixed}</summary
			><div class="body" part="body"><slot></slot></div
		></details>`;
  }
}, defineFormatSection = definer("office-ui-format-section", () => OfficeUiFormatSection);

// src/chrome/title-bar-types.ts
var OFFICE_TITLE_BAR_SEARCH_LIMIT = 8;
function matchTitleBarCommands(search, query) {
  if (search.match) return search.match(query);
  let needle = query.trim().toLowerCase();
  return (search.commands ?? []).filter((entry) => entry.label.toLowerCase().includes(needle));
}

// raw-css:src/chrome/title-bar.css?raw
var title_bar_default = `:host {
	display: block;
	flex: none;
}
:host([data-empty]) {
	display: none !important;
}
[hidden] {
	display: none !important;
}
.bar {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	gap: var(--office-space-1);
	width: 100%;
	height: var(--office-title-bar-height);
	padding: 0 var(--office-space-2);
	border-bottom: var(--office-border-width) solid var(--office-title-bar-border);
	background: var(--office-title-bar-background);
	color: var(--office-title-bar-foreground);
	font: var(--office-font-size-xs)/var(--office-line-height-tight) var(--office-font);
	-webkit-user-select: none;
	user-select: none;
}
:host([placement='belowRibbon']) .bar {
	height: auto;
	min-height: var(--office-title-bar-below-height);
	padding-block: var(--office-space-0);
}
.mark {
	flex: none;
	display: flex;
	align-items: center;
	justify-content: center;
	width: var(--office-title-bar-mark-size);
	height: var(--office-title-bar-mark-size);
	border-radius: var(--office-radius-sm);
	background: var(--office-title-bar-mark-background);
	color: var(--office-title-bar-mark-foreground);
	font-size: var(--office-font-size-2xs);
	font-weight: var(--office-font-weight-bold);
}
.autosave {
	flex: none;
	display: flex;
	align-items: center;
	gap: var(--office-space-1-5);
	padding: 0 var(--office-space-0) 0 var(--office-space-1-5);
	white-space: nowrap;
}
.label,
.dot,
.status {
	color: var(--office-muted-foreground);
	white-space: nowrap;
}
.sep {
	flex: none;
	width: var(--office-border-width);
	height: var(--office-space-4);
	margin: 0 var(--office-space-1);
	background: var(--office-title-bar-border);
}
.qat {
	display: flex;
	align-items: center;
	gap: var(--office-space-0);
	min-width: 0;
}
.qat button,
.search-toggle,
.results button {
	box-sizing: border-box;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: var(--office-space-1);
	min-width: var(--office-control-height-md);
	min-height: var(--office-control-height-md);
	padding: var(--office-space-1);
	border: 0;
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: var(--office-muted-foreground);
	font: inherit;
	cursor: pointer;
	touch-action: manipulation;
}
.qat button:hover:not(:disabled),
.search-toggle:hover:not(:disabled) {
	background: var(--office-selected);
}
.qat button:active:not(:disabled),
.search-toggle:active:not(:disabled) {
	opacity: 0.7;
}
.qat button:disabled {
	opacity: 0.4;
	cursor: not-allowed;
}
.qat small {
	font-size: var(--office-font-size-xs);
	white-space: nowrap;
}
svg {
	flex: none;
	width: var(--office-icon-size);
	height: var(--office-icon-size);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
.file {
	display: flex;
	align-items: baseline;
	gap: var(--office-space-1-5);
	min-width: 0;
	padding: 0 var(--office-space-1);
	flex: 0 1 auto;
}
/* \`centered\`: the file name sits in the middle of the bar, as in Visio's window title. */
@media (min-width: 761px) {
	:host([centered]) .bar {
		position: relative;
	}
	:host([centered]) .file {
		position: absolute;
		inset-inline-start: 50%;
		transform: translateX(-50%);
	}
	:host([centered][dir='rtl']) .file {
		transform: translateX(50%);
	}
}
.name {
	max-width: var(--office-title-bar-name-max-width);
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
	color: var(--office-title-bar-name-foreground);
	font-size: var(--office-font-size-sm);
	font-weight: var(--office-font-weight-medium);
}
.status.saving {
	color: var(--office-warning);
}
.status.error {
	color: var(--office-danger);
}
.search {
	position: relative;
	flex: 1;
	display: flex;
	justify-content: center;
	min-width: 0;
	padding: 0 var(--office-space-2);
}
.box {
	position: relative;
	width: 100%;
	max-width: var(--office-title-bar-search-max-width);
	min-width: 0;
}
.box > [part='search'] {
	width: 100%;
}
.results {
	position: absolute;
	z-index: var(--office-z-popover);
	top: calc(100% + var(--office-space-1));
	right: 0;
	left: 0;
	max-height: var(--office-title-bar-results-max-height);
	overflow-y: auto;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-lg);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow-lg);
}
.heading {
	padding: var(--office-space-1-5) var(--office-space-3);
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-2xs);
	font-weight: var(--office-font-weight-bold);
	letter-spacing: 0.05em;
	text-transform: uppercase;
}
.empty {
	padding: var(--office-space-2) var(--office-space-3);
	color: var(--office-muted-foreground);
}
.results button {
	display: flex;
	width: 100%;
	justify-content: flex-start;
	gap: var(--office-space-2);
	padding: var(--office-space-1-5) var(--office-space-3);
	border-radius: 0;
	color: inherit;
	text-align: start;
}
.results button:hover,
.results button[aria-selected='true'] {
	background: var(--office-title-bar-result-selected);
}
.results .cat {
	margin-inline-start: auto;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-2xs);
	text-transform: capitalize;
}
.results .content {
	border-top: var(--office-border-width) solid var(--office-border);
}
.end {
	flex: none;
	/* Without a search box nothing else pushes the account to the far edge. */
	margin-inline-start: auto;
	display: flex;
	align-items: center;
	justify-content: flex-end;
	gap: var(--office-space-1);
}
.sr {
	position: absolute;
	width: var(--office-space-px);
	height: var(--office-space-px);
	overflow: hidden;
	clip-path: inset(50%);
	white-space: nowrap;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (max-width: 767px), (max-width: 1023px) and (max-height: 520px) {
	:host(:not([placement='belowRibbon'], [mobile-quick-access])) {
		display: none !important;
	}
	:host([mobile-quick-access]) .bar > :not(.mark, .qat, .file) {
		display: none;
	}
	:host([mobile-quick-access]) .file {
		flex: 1;
	}
	:host([mobile-quick-access][centered]) .file {
		position: static;
		transform: none;
	}
	:host([mobile-quick-access]) .status {
		overflow: hidden;
		text-overflow: ellipsis;
	}
}
/* Keep room for the document at the short viewports used for reflow. */
@media (max-width: 1023px) and (max-height: 280px) {
	:host([mobile-quick-access]:not([placement='belowRibbon'])) {
		display: none !important;
	}
}
@media (max-width: 1100px) {
	.qat small {
		display: none;
	}
	.name {
		max-width: var(--office-title-bar-name-max-width-narrow);
	}
}
@media (pointer: coarse) {
	.qat button,
	.search-toggle,
	.results button {
		min-width: var(--office-target-size-touch);
		min-height: var(--office-target-size-touch);
	}
	.bar {
		height: auto;
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.bar {
		border-bottom-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	.mark {
		border: var(--office-border-width) solid CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	.label,
	.dot,
	.status,
	.name,
	.qat button,
	.search-toggle,
	.results button {
		color: CanvasText;
	}
	.sep {
		background: CanvasText;
	}
	.qat button:hover:not(:disabled),
	.search-toggle:hover:not(:disabled),
	.results button:hover,
	.results button[aria-selected='true'] {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
	.qat button:disabled {
		color: GrayText;
		opacity: 1;
	}
	.results {
		border-color: CanvasText;
		background: Canvas;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/chrome/title-bar.ts
var EMPTY = { fileName: "" }, OfficeUiTitleBar = class extends OfficeElement {
  static autosaveEvent = "office-autosave-toggle";
  static commandEvent = "office-command";
  static searchEvent = "office-command-search";
  /** Inner controls; a product subclass may use its own aliased tags. */
  static switchTag = "office-ui-switch";
  static searchTag = "office-ui-search";
  static styles = controlStyles(title_bar_default);
  static properties = {
    placement: { type: String, noAccessor: true },
    stop: { state: true },
    found: { state: true },
    active: { state: true },
    resultsOpen: { state: true },
    searchExpanded: { state: true },
    live: { state: true }
  };
  model = EMPTY;
  wasCollapsed = false;
  constructor() {
    super(), this.stop = "", this.found = [], this.active = 0, this.resultsOpen = false, this.searchExpanded = false, this.live = "";
  }
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value ?? EMPTY, this.requestUpdate("state");
  }
  /** Read from the attribute, so a subclass that intercepts attribute changes still sees it. */
  get placement() {
    return this.getAttribute("placement") === "belowRibbon" ? "belowRibbon" : "titleBar";
  }
  set placement(value) {
    this.getAttribute("placement") !== value && this.setAttribute("placement", value), this.requestUpdate("placement");
  }
  /** The search field inside the bar, for hosts that move focus to it (Alt+Q). */
  get searchField() {
    return this.ensureRendered(), this.renderRoot.querySelector('[part="search"]');
  }
  /** A Quick Access button was pressed; subclasses may route by id. */
  activate(id) {
    this.fire(this.constructor.commandEvent, { command: id });
  }
  /** Called after every render; subclasses mirror state onto the host here. */
  rendered() {
  }
  // ---- Quick Access Toolbar -------------------------------------------------------------
  enabledButtons() {
    return [...this.renderRoot.querySelectorAll(".qat button:not(:disabled)")];
  }
  onQatFocus(event) {
    let target = event.target.closest("button");
    target?.dataset.command && (this.stop = target.dataset.command);
  }
  onQatKey(event) {
    if (event.ctrlKey || event.metaKey || event.altKey) return;
    let list2 = this.enabledButtons(), index = list2.findIndex((b) => b === event.target.closest("button")), last = list2.length - 1, next = {
      ArrowRight: (index + 1) % list2.length,
      ArrowLeft: (index + last) % list2.length,
      Home: 0,
      End: last
    }[event.key] ?? -1;
    next >= 0 && index >= 0 && (event.preventDefault(), list2[next]?.focus()), (next >= 0 || event.key === " " || event.key === "Enter") && event.stopPropagation();
  }
  quickAccess() {
    let qa = this.model.quickAccess, items = qa?.items ?? [], enabled = items.filter((item) => item.disabled !== true), current = enabled.find((item) => item.id === this.stop) ?? enabled[0];
    return html`<div
			class="qat"
			role="toolbar"
			part="quick-access"
			aria-label=${qa?.label ?? ""}
			?hidden=${items.length === 0}
			@focusin=${this.onQatFocus}
			@keydown=${this.onQatKey}
		>
			${repeat(
      items,
      (item) => item.id,
      (item) => html`<button
						type="button"
						data-command=${item.id}
						aria-label=${item.label}
						title=${ifDefined(item.title)}
						tabindex=${item === current ? 0 : -1}
						?disabled=${item.disabled === true}
						@click=${() => this.activate(item.id)}
						>${glyph(item.icon, "icon")}${qa?.showLabels === true ? html`<small>${item.label}</small>` : ""}</button
					>`
    )}
		</div>`;
  }
  // ---- Command search -------------------------------------------------------------------
  get query() {
    return this.searchField?.value ?? "";
  }
  openResults() {
    let search = this.model.search, query = this.query;
    if (!search || !query.trim()) return this.closeResults();
    this.found = [...matchTitleBarCommands(search, query)].slice(0, 8), this.active = Math.min(this.active, Math.max(this.found.length - 1, 0)), this.resultsOpen = true, this.live = this.found.length > 0 ? search.heading : search.empty;
  }
  closeResults() {
    this.resultsOpen = false, this.live = "", this.found = [];
  }
  expandSearch() {
    this.searchExpanded = true, this.isUpdatePending && this.performUpdate(), this.searchField?.focus();
  }
  onSearchFocus() {
    this.model.search?.collapsed && !this.searchExpanded && (this.searchExpanded = true), this.openResults();
  }
  commit(entry) {
    let query = this.query;
    this.searchField.value = "", this.closeResults(), this.model.search?.collapsed && (this.searchExpanded = false), this.fire(
      this.constructor.searchEvent,
      entry ? { query, command: entry.id } : { query }
    );
  }
  onSearchKey(event) {
    let { key, ctrlKey, metaKey } = event, field = this.searchField;
    key === "Enter" && field.value.trim() ? this.commit(this.found[this.active]) : key === "Escape" && field.value ? (field.value = "", this.closeResults()) : key === "Escape" && this.model.search?.collapsed && this.searchExpanded ? (this.searchExpanded = false, this.isUpdatePending && this.performUpdate(), this.renderRoot.querySelector(".search-toggle")?.focus()) : (key === "ArrowDown" || key === "ArrowUp") && this.found.length > 0 && (event.preventDefault(), this.active = (this.active + (key === "ArrowDown" ? 1 : this.found.length - 1)) % this.found.length), !ctrlKey && !metaKey && event.stopPropagation();
  }
  onSearchBlur(event) {
    let next = event.relatedTarget, box = this.renderRoot.querySelector(".box");
    (!next || !box?.contains(next)) && (this.closeResults(), this.model.search?.collapsed && (this.searchExpanded = false));
  }
  results(search) {
    if (!search || !this.resultsOpen)
      return html`<div class="results" role="listbox" hidden></div>
				<div class="sr" role="status"></div>`;
    let query = this.query, pick = (event, run) => {
      event.preventDefault(), run();
    };
    return html`
			<div class="results" role="listbox" ?hidden=${!this.resultsOpen}>
				${this.found.length > 0 ? html`<div class="heading">${search.heading}</div> ${this.found.map(
      (entry, index) => html`<button
											type="button"
											role="option"
											tabindex="-1"
											aria-selected=${String(index === this.active)}
											@mousedown=${(event) => pick(event, () => this.commit(entry))}
											@mouseenter=${() => this.active = index}
											><span>${entry.label}</span
											><span class="cat">${entry.category ?? ""}</span></button
										>`
    )}` : html`<div class="empty">${search.empty}</div>`}
				${search.content ? html`<button
								type="button"
								class="content"
								tabindex="-1"
								@mousedown=${(event) => pick(event, () => this.commit())}
								>${glyph(search.contentIcon ?? "search", "icon")}<span
									>${search.content(query)}</span
								></button
							>` : ""}
			</div>
			<div class="sr" role="status">${this.live}</div>
		`;
  }
  searchBox() {
    let search = this.model.search, collapsed = !!search?.collapsed && !this.searchExpanded, tag = unsafeStatic(this.constructor.searchTag);
    return html`<span class="search" ?hidden=${!search}>
			<button
				type="button"
				class="search-toggle"
				part="search-toggle"
				aria-label=${search?.label ?? ""}
				title=${search?.label ?? ""}
				aria-expanded=${String(!collapsed)}
				?hidden=${!search || !collapsed}
				@click=${this.expandSearch}
				>${glyph(search?.contentIcon ?? "search", "icon")}</button
			>
			<div class="box" ?hidden=${!search || collapsed} @focusout=${this.onSearchBlur}>
				${html$1`<${tag}
					variant="titlebar"
					part="search"
					placeholder=${ifDefined(search?.placeholder)}
					aria-label=${ifDefined(search?.label)}
					@input=${() => {
      this.active = 0, this.openResults();
    }}
					@focusin=${this.onSearchFocus}
					@keydown=${this.onSearchKey}
				></${tag}>`}
				${this.results(search)}
			</div>
		</span>`;
  }
  // ---- AutoSave, mark and file name -----------------------------------------------------
  autosave() {
    let autosave = this.model.autosave, tag = unsafeStatic(this.constructor.switchTag);
    return html`<span class="autosave" ?hidden=${!autosave}>
				<span class="label">${autosave?.label ?? ""}</span>
				${html$1`<${tag}
					class="switch"
					part="autosave-switch"
					aria-label=${autosave?.toggleLabel ?? ""}
					title=${autosave ? autosave.title ?? autosave.toggleLabel : ""}
					.checked=${autosave?.enabled === true}
					?disabled=${autosave?.available === false}
					@change=${(event) => {
      this.fire(this.constructor.autosaveEvent, null), event.target.checked = this.model.autosave?.enabled === true;
    }}
				></${tag}>`}
				<span class="label">${autosave?.stateLabel ?? ""}</span>
			</span>
			<i class="sep" aria-hidden="true" ?hidden=${!autosave}></i>`;
  }
  willUpdate(changed) {
    let items = this.model.quickAccess?.items ?? [];
    this.toggleAttribute("data-empty", this.placement === "belowRibbon" && items.length === 0);
    let nextCollapsed = !!this.model.search?.collapsed;
    nextCollapsed !== this.wasCollapsed && (this.wasCollapsed = nextCollapsed, this.searchExpanded = false), changed.has("state") && this.resultsOpen && this.openResults();
  }
  updated() {
    this.rendered();
  }
  render() {
    let state = this.model, below = this.placement === "belowRibbon", items = state.quickAccess?.items ?? [];
    return below ? html`<div class="bar" part="bar">${this.quickAccess()}</div>` : html`
			<div class="bar" part="bar">
				<span class="mark" aria-hidden="true" ?hidden=${!state.appMark}
					>${state.appMark ?? ""}</span
				>
				${this.autosave()} ${this.quickAccess()}
				<i class="sep" aria-hidden="true" ?hidden=${items.length === 0}></i>
				<span class="file">
					<span class="name" part="file-name">${state.fileName}</span>
					<span class="dot" aria-hidden="true" ?hidden=${!state.status}>•</span>
					<span
						class="status${state.tone === "saving" ? " saving" : ""}${state.tone === "error" ? " error" : ""}"
						?hidden=${!state.status}
						>${state.status ?? ""}</span
					>
				</span>
				${this.searchBox()}
				<div class="end">
					<slot name="actions"></slot>
					<slot name="collaboration"></slot>
					<slot name="account"></slot>
				</div>
			</div>
		`;
  }
}, defineTitleBar = definer("office-ui-title-bar", () => OfficeUiTitleBar, [
  defineSearchField,
  defineSwitch
]);

// raw-css:src/form/zoom-slider.css?raw
var zoom_slider_default = `:host {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-0);
	font-size: var(--office-font-size-xs);
	color: var(--office-foreground);
	font-family: var(--office-font);
}
button {
	box-sizing: border-box;
	display: inline-grid;
	place-items: center;
	min-width: var(--office-target-size);
	min-height: var(--office-target-size);
	padding: 0;
	border: var(--office-border-width) solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	color: inherit;
	font: inherit;
	font-size: var(--office-font-size-lg);
	line-height: 1;
	cursor: pointer;
}
button:hover:not(:disabled) {
	background: var(--office-background);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
}
button:disabled {
	opacity: 0.5;
	cursor: not-allowed;
}
input {
	width: var(--office-zoom-slider-width);
	min-width: var(--office-zoom-slider-min-width);
	margin: 0 var(--office-space-0);
}
output {
	min-width: var(--office-zoom-value-width);
	text-align: center;
	font-variant-numeric: tabular-nums;
}
svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
:host(:not([fit])) .fit {
	display: none;
}

@media (pointer: coarse), (max-width: 767px) {
	input {
		flex: 1;
	}
}
@media (forced-colors: active) {
	button {
		color: ButtonText;
	}
	button:disabled {
		color: GrayText;
	}
}
`;

// src/form/zoom-slider.ts
var clampTo = (value, min, max) => Math.min(max, Math.max(min, Math.round(value))), finite = (value, fallback) => Number.isFinite(value) ? value : fallback, OfficeUiZoomSlider = class extends OfficeElement {
  static styles = controlStyles(zoom_slider_default, range_control_default);
  static properties = {
    // `value` clamps to the range, so it has a hand-written accessor below.
    value: { type: Number, reflect: true, noAccessor: true },
    min: { type: Number },
    max: { type: Number },
    step: { type: Number },
    disabled: flag,
    fit: { type: String, reflect: true },
    label: { type: String },
    outLabel: { type: String, attribute: "out-label" },
    inLabel: { type: String, attribute: "in-label" },
    sliderLabel: { type: String, attribute: "slider-label" }
  };
  requested = 100;
  constructor() {
    super(), this.min = 10, this.max = 400, this.step = 10, this.disabled = false, this.fit = null, this.label = null, this.outLabel = null, this.inLabel = null, this.sliderLabel = null;
  }
  get value() {
    return clampTo(this.requested, this.low, this.high);
  }
  set value(next) {
    let old = this.value;
    this.requested = finite(Number(next), 100), this.requestUpdate("value", old);
  }
  get low() {
    return finite(this.min, 10);
  }
  get high() {
    return Math.max(this.low, finite(this.max, 400));
  }
  /** Office buttons snap to the next multiple of `step`, so 67% steps to 70%, not 77%. */
  stepBy(direction) {
    let step = Math.max(1, finite(this.step, 10)), current = this.value, next = direction > 0 ? Math.floor(current / step) * step + step : Math.ceil(current / step) * step - step;
    this.commit(next, "change");
  }
  commit(next, type) {
    if (present(this.disabled)) return;
    let value = clampTo(next, this.low, this.high);
    value === this.value && type === "change" || (this.value = value, this.dispatchEvent(new Event("input", { bubbles: true, composed: true })), type === "change" && this.dispatchEvent(new Event("change", { bubbles: true, composed: true })));
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.setAttribute("aria-label", this.label ?? "Zoom");
  }
  render() {
    let { value } = this, disabled = present(this.disabled), fit = this.fit || "Fit", out = this.outLabel || "Zoom out", inn = this.inLabel || "Zoom in";
    return html`
			<button
				type="button"
				aria-label=${out}
				title=${out}
				?disabled=${disabled || value <= this.low}
				@click=${() => this.stepBy(-1)}
				>−</button
			>
			${rangeControl({
      label: this.sliderLabel || "Zoom",
      value,
      valueText: `${value}%`,
      min: this.low,
      max: this.high,
      disabled,
      onInput: (next) => this.commit(next, "input"),
      onChange: () => this.dispatchEvent(new Event("change", { bubbles: true, composed: true }))
    })}
			<button
				type="button"
				aria-label=${inn}
				title=${inn}
				?disabled=${disabled || value >= this.high}
				@click=${() => this.stepBy(1)}
				>+</button
			>
			<output>${value}%</output>
			<button
				class="fit"
				type="button"
				aria-label=${fit}
				title=${fit}
				?disabled=${disabled}
				@click=${() => this.fire("office-command", { command: "zoom-fit" })}
				>${glyph("fitPage", "fit-icon")}</button
			>
		`;
  }
}, defineZoomSlider = definer("office-ui-zoom-slider", () => OfficeUiZoomSlider);

// raw-css:src/form/symbol-picker.css?raw
var symbol_picker_default = `/* Tokens: --office-field-*, --office-border, --office-selected. */
:host {
	display: grid;
	gap: var(--office-space-2);
	color: var(--office-foreground);
	font: inherit;
}
.grid {
	display: grid;
	grid-template-columns: repeat(auto-fill, minmax(2.5em, 1fr));
	gap: var(--office-space-0);
	max-height: 15em;
	overflow: auto;
}
.symbol {
	min-width: 2.5em;
	height: 2.5em;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-field-background);
	color: var(--office-field-foreground);
	font-size: var(--office-font-size-lg);
	cursor: pointer;
}
.symbol:hover:not(:disabled),
.symbol:focus-visible {
	background: var(--office-selected);
	border-color: var(--office-field-border-focus);
}
.code {
	display: flex;
	align-items: end;
	gap: var(--office-space-2);
}
label {
	display: grid;
	gap: var(--office-space-1);
	font-size: var(--office-font-size-sm);
}
select,
input {
	width: fit-content;
	max-width: 100%;
	height: var(--office-field-height);
	padding: 0 var(--office-space-2);
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-field-radius);
	background: var(--office-field-background);
	color: var(--office-field-foreground);
	font: inherit;
}
input {
	width: 9ch;
}
select:focus,
input:focus {
	border-color: var(--office-field-border-focus);
	outline: none;
}
.preview {
	min-width: 2.5em;
	height: var(--office-field-height);
	font-size: var(--office-font-size-lg);
	line-height: var(--office-field-height);
	text-align: center;
}
.insert {
	height: var(--office-field-height);
	padding: 0 var(--office-space-3);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-field-background);
	color: var(--office-field-foreground);
	font: inherit;
	cursor: pointer;
}
button:disabled,
select:disabled,
input:disabled {
	opacity: 0.5;
	cursor: default;
}
`;
var OFFICE_SYMBOLS = [
  "\xA9",
  "\xAE",
  "\u2122",
  "\xA7",
  "\xB6",
  "\u2020",
  "\u2021",
  "\u2022",
  "\u2026",
  "\u2013",
  "\xB0",
  "\xB1",
  "\xD7",
  "\xF7",
  "\u2260",
  "\u2264",
  "\u2265",
  "\u2248",
  "\u221E",
  "\u221A",
  "\u2211",
  "\u03C0",
  "\u03A9",
  "\xB5",
  "\u20AC",
  "\xA3",
  "\xA5",
  "\xA2",
  "\u2190",
  "\u2192",
  "\u2191",
  "\u2193",
  "\u2194",
  "\u21D2",
  "\u2713",
  "\u2717",
  "\u2605",
  "\u2606",
  "\u25CF",
  "\u25CB",
  "\u25A0",
  "\u25A1",
  "\u25B2",
  "\u25BC",
  "\u25C6",
  "\u2665",
  "\u263A",
  "\xBD"
], codeOf = (symbol) => `U+${symbol.codePointAt(0).toString(16).toUpperCase().padStart(4, "0")}`, OfficeUiSymbolPicker = class extends OfficeElement {
  static styles = controlStyles(symbol_picker_default);
  static properties = {
    symbols: { attribute: false },
    label: { type: String },
    fontLabel: { type: String },
    disabled: flag,
    code: { state: true },
    font: { state: true }
  };
  constructor() {
    super(), this.symbols = OFFICE_SYMBOLS, this.label = null, this.fontLabel = null, this.disabled = false, this.code = "", this.font = "";
  }
  pick(symbol) {
    present(this.disabled) || emit(this, "office-symbol-pick", { symbol, code: codeOf(symbol) });
  }
  onCode(event) {
    event.stopPropagation(), this.code = event.target.value;
  }
  insertCode() {
    let symbol = parseOfficeSymbolCode(this.code);
    symbol && this.pick(symbol);
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.setAttribute("aria-label", this.label ?? "Symbols");
  }
  render() {
    let disabled = present(this.disabled), typed = parseOfficeSymbolCode(this.code), symbols = this.font ? officeSymbolFontGlyphs(this.font) : this.symbols ?? [];
    return html`<select
				aria-label=${this.fontLabel ?? "Font"}
				?disabled=${disabled}
				@change=${(event) => {
      event.target instanceof HTMLSelectElement && (this.font = event.target.value);
    }}
			>
				<option value="">Unicode</option>
				${OFFICE_SYMBOL_FONTS.map((font) => html`<option value=${font}>${font}</option>`)} </select
			><div class="grid" part="grid"
				>${symbols.map(
      (symbol) => html`<button
							type="button"
							class="symbol"
							title=${`${symbol} ${codeOf(symbol)}`}
							aria-label=${`${symbol} ${codeOf(symbol)}`}
							?disabled=${disabled}
							@click=${() => this.pick(symbol)}
							>${symbol}</button
						>`
    )}</div
			><div class="code" part="code"
				><label
					>Character code<input
						type="text"
						spellcheck="false"
						maxlength="8"
						placeholder="00A9"
						.value=${this.code}
						?disabled=${disabled}
						@input=${this.onCode}
						@keydown=${(event) => {
      event.key === "Enter" && (event.preventDefault(), this.insertCode());
    }} /></label
				><span class="preview" aria-live="polite">${typed ?? ""}</span
				><button
					type="button"
					class="insert"
					?disabled=${disabled || !typed}
					@click=${() => this.insertCode()}
					>Insert</button
				></div
			>`;
  }
}, defineSymbolPicker = definer("office-ui-symbol-picker", () => OfficeUiSymbolPicker);
function pickOfficeSymbol(host, labels) {
  let doc = host.ownerDocument, registry = doc.defaultView?.customElements;
  defineDialog(registry), defineSymbolPicker(registry);
  let dialog = doc.createElement("office-ui-dialog");
  dialog.heading = labels.heading, dialog.closeLabel = labels.close;
  let picker = doc.createElement("office-ui-symbol-picker");
  return picker.label = labels.heading, picker.fontLabel = labels.font ?? null, dialog.append(picker), new Promise((resolve) => {
    picker.addEventListener("office-symbol-pick", (event) => {
      resolve(event.detail.symbol), dialog.close();
    }), dialog.addEventListener("office-dialog-close", () => {
      resolve(void 0), queueMicrotask(() => dialog.remove());
    }), host.append(dialog), dialog.show();
  });
}

// raw-css:src/form/color-grid.css?raw
var color_grid_default = `/* Tokens: --office-space-*, --office-color-swatch-gap, --office-border, --office-selected,
   --office-field-border-focus. */
:host {
	display: block;
	color: var(--office-foreground);
	font: var(--office-font-size-sm) / var(--office-line-height-tight) var(--office-font);
}
:host([hidden]) {
	display: none;
}
.grid {
	box-sizing: border-box;
	display: grid;
	gap: var(--office-space-1);
	padding: var(--office-space-1);
	width: max-content;
	/* In a pane narrower than the grid, the swatches shrink instead of overflowing it. */
	max-width: 100%;
}
.heading {
	padding: var(--office-space-0) var(--office-space-1);
	background: var(--office-selected);
	color: var(--office-foreground);
	font-weight: var(--office-font-weight-bold);
}
.cells {
	display: grid;
	grid-template-columns: repeat(var(--_columns, 10), minmax(0, var(--office-space-4)));
	gap: var(--office-color-swatch-gap);
}
/* The five variant rows sit flush under one another, as in Office. */
.variants {
	display: grid;
	gap: 0;
}
.swatch {
	box-sizing: border-box;
	width: 100%;
	aspect-ratio: 1;
	padding: 0;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: 0;
	background: var(--swatch);
	cursor: pointer;
}
.swatch:hover:not(:disabled),
.swatch:focus-visible,
.swatch[aria-checked='true'] {
	outline: var(--office-space-0) solid var(--office-field-border-focus);
	outline-offset: var(--office-space-px);
	position: relative;
	z-index: 1;
}
.command {
	box-sizing: border-box;
	display: flex;
	align-items: center;
	width: 100%;
	min-height: var(--office-control-height-md);
	padding: 0 var(--office-space-2);
	border: 0;
	border-radius: var(--office-radius-sm);
	background: transparent;
	color: inherit;
	font: inherit;
	text-align: start;
	cursor: pointer;
}
.command:hover:not(:disabled),
.command:focus-visible,
.command[aria-checked='true'] {
	background: var(--office-selected);
	outline: none;
}
button:disabled {
	opacity: 0.4;
	cursor: not-allowed;
}
@media (forced-colors: active) {
	.swatch {
		forced-color-adjust: none;
		border-color: CanvasText;
	}
	.swatch:focus-visible,
	.swatch[aria-checked='true'] {
		outline-color: Highlight;
	}
}
`;

// src/form/color-grid.ts
var COLUMNS = 10, OfficeUiColorGrid = class extends OfficeElement {
  static styles = controlStyles(color_grid_default);
  static properties = {
    themeColors: { attribute: false },
    themeNames: { attribute: false },
    palette: { attribute: false },
    selectedTheme: { attribute: false },
    variantLabel: { attribute: false },
    extraColors: { attribute: false },
    standardColors: { attribute: false },
    recentColors: { attribute: false },
    recentLabel: { attribute: false },
    value: { type: String },
    label: { type: String },
    noneLabel: { attribute: "none-label", type: String },
    automaticLabel: { attribute: "automatic-label", type: String },
    moreLabel: { attribute: "more-label", type: String },
    themeHeading: { attribute: "theme-heading", type: String },
    standardHeading: { attribute: "standard-heading", type: String },
    recentHeading: { attribute: "recent-heading", type: String },
    disabled: flag
  };
  constructor() {
    super(), this.themeColors = null, this.themeNames = null, this.variantLabel = null, this.palette = null, this.selectedTheme = null, this.extraColors = [], this.standardColors = OFFICE_STANDARD_COLORS, this.recentColors = [], this.recentLabel = null, this.value = null, this.label = null, this.noneLabel = null, this.automaticLabel = null, this.moreLabel = null, this.themeHeading = "Theme Colors", this.standardHeading = "Standard Colors", this.recentHeading = "Recent Colors", this.disabled = false;
  }
  /** Focus the current choice, or the first item. */
  focus(options) {
    let items = this.items();
    (items.find((item) => item.getAttribute("aria-checked") === "true") ?? items[0])?.focus(
      options
    );
  }
  items() {
    return [...this.renderRoot.querySelectorAll("button:not(:disabled)")];
  }
  pick(color, source, label, more = {}) {
    present(this.disabled) || emit(this, "office-color-pick", { color, source, label, ...more });
  }
  more() {
    present(this.disabled) || emit(this, "office-color-more", {});
  }
  onKey(event) {
    let items = this.items(), current = items.indexOf(event.target);
    if (current < 0) return;
    let at = (item) => ({
      row: Number(item.dataset.row),
      column: Number(item.dataset.column)
    }), from = at(items[current]), inRow = (row2) => items.filter((item) => at(item).row === row2), rows = [...new Set(items.map((item) => at(item).row))], vertical = (step) => {
      let target = rows[rows.indexOf(from.row) + step];
      if (target !== void 0)
        return inRow(target).reduce(
          (best, item) => Math.abs(at(item).column - from.column) < Math.abs(at(best).column - from.column) ? item : best
        );
    }, next = event.key === "ArrowRight" ? items[current + 1] : event.key === "ArrowLeft" ? items[current - 1] : event.key === "ArrowDown" ? vertical(1) : event.key === "ArrowUp" ? vertical(-1) : event.key === "Home" ? items[0] : event.key === "End" ? items.at(-1) : void 0;
    ["ArrowRight", "ArrowLeft", "ArrowDown", "ArrowUp", "Home", "End"].includes(event.key) && (!next && (event.key === "ArrowDown" || event.key === "ArrowUp") || (event.preventDefault(), event.stopPropagation(), next?.focus()));
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.setAttribute("aria-label", this.label ?? "Colors");
  }
  render() {
    let disabled = present(this.disabled), value = this.value ? normalizePaletteHex(this.value) ?? this.value : null, position = this.selectedTheme, checked = (item, source, column) => position ? source === "theme" && column === position.column && item.variant?.kind === position.variant?.kind && item.variant?.percent === position.variant?.percent : value === item.hex, row2 = 0, command = (text, name2, checked2, run) => html`<button
				type="button"
				class="command"
				data-command=${name2}
				data-row=${row2++}
				data-column="0"
				role=${checked2 === void 0 ? "button" : "menuitemradio"}
				aria-checked=${checked2 === void 0 ? nothing : String(checked2)}
				?disabled=${disabled}
				@click=${run}
				>${text}</button
			>`, swatch = (item, source, column) => html`<button
				type="button"
				class="swatch"
				role="menuitemradio"
				data-color=${item.hex}
				data-source=${source}
				data-row=${row2}
				data-column=${column}
				title=${item.label}
				aria-label=${item.label}
				aria-checked=${String(checked(item, source, column))}
				style=${`--swatch:${item.hex}`}
				?disabled=${disabled}
				@click=${() => this.pick(
      item.hex,
      source,
      item.label,
      source === "theme" ? { theme: { column, ...item.variant ? { variant: item.variant } : {} } } : source === "extra" ? { index: column } : {}
    )}
			></button>`, cells = (items, source, columns = COLUMNS) => {
      let result = html`<div class="cells" data-cells=${source} style=${`--_columns:${columns}`}
				>${items.map(
        (item, index) => item ? swatch(item, source, index) : html`<span></span>`
      )}</div
			>`;
      return row2++, result;
    }, palette = this.palette ?? buildThemePalette(this.themeColors ?? void 0, this.themeNames ?? void 0), extra = (this.extraColors ?? []).slice(0, COLUMNS), name = this.palette ? null : this.variantLabel, standard = this.standardColors ?? OFFICE_STANDARD_COLORS, variants = (index) => palette.map((column) => {
      let item = column.variants[index];
      return item && name ? { ...item, label: name(column.name, item.variant) } : item;
    }), recent = (this.recentColors ?? []).map((hex) => normalizePaletteHex(hex)).filter((hex) => !!hex).slice(0, COLUMNS).map((hex) => {
      let upper = hex.toUpperCase();
      return { hex, label: this.recentLabel?.(upper) ?? upper };
    }), automatic = this.automaticLabel, none = this.noneLabel, more = this.moreLabel;
    return html`<div class="grid" part="grid" @keydown=${this.onKey}
			>${automatic ? command(
      automatic,
      "automatic",
      value === "automatic",
      () => this.pick("automatic", "automatic", automatic)
    ) : nothing}${none ? command(none, "none", value === "none", () => this.pick("none", "none", none)) : nothing}
			${palette.length ? html`<div class="heading">${this.themeHeading}</div>
							${cells(
      palette.map((column) => column.base),
      "theme",
      palette.length
    )}
							<div class="variants"
								>${[0, 1, 2, 3, 4].map(
      (index) => cells(variants(index), "theme", palette.length)
    )}</div
							>` : nothing}
			${extra.length ? cells(extra, "extra") : nothing}
			${standard.length ? html`<div class="heading">${this.standardHeading}</div> ${cells(standard, "standard")}` : nothing}
			${recent.length ? html`<div class="heading">${this.recentHeading}</div> ${cells(recent, "recent")}` : nothing}
			${more ? command(more, "more", void 0, () => this.more()) : nothing}</div
		>`;
  }
}, defineColorGrid = definer("office-ui-color-grid", () => OfficeUiColorGrid);

// raw-css:src/form/color-custom.css?raw
var color_custom_default = `/* Tokens: --office-space-*, --office-border, --office-field-*, --office-foreground. */
:host {
	display: block;
	color: var(--office-foreground);
	font: var(--office-font-size-sm) / var(--office-line-height-tight) var(--office-font);
}
:host([hidden]) {
	display: none;
}
.custom {
	display: flex;
	flex-wrap: wrap;
	gap: var(--office-space-4);
	align-items: flex-start;
}
.picker {
	display: flex;
	gap: var(--office-space-3);
}
/* Hue runs across; saturation falls to grey at the bottom, as in Office. */
.square {
	position: relative;
	width: calc(var(--office-space-4) * 13);
	height: calc(var(--office-space-4) * 10);
	border: var(--office-border-width) solid var(--office-border);
	background:
		linear-gradient(to top, hsl(0 0% 50%), hsl(0 0% 50% / 0)),
		linear-gradient(
			to right,
			hsl(0 100% 50%),
			hsl(60 100% 50%),
			hsl(120 100% 50%),
			hsl(180 100% 50%),
			hsl(240 100% 50%),
			hsl(300 100% 50%),
			hsl(360 100% 50%)
		);
	cursor: crosshair;
	touch-action: none;
}
:host(:dir(rtl)) .square {
	background:
		linear-gradient(to top, hsl(0 0% 50%), hsl(0 0% 50% / 0)),
		linear-gradient(
			to left,
			hsl(0 100% 50%),
			hsl(60 100% 50%),
			hsl(120 100% 50%),
			hsl(180 100% 50%),
			hsl(240 100% 50%),
			hsl(300 100% 50%),
			hsl(360 100% 50%)
		);
}
.cross {
	position: absolute;
	box-sizing: border-box;
	width: var(--office-space-3);
	height: var(--office-space-3);
	margin: calc(var(--office-space-3) / -2);
	border: var(--office-space-0) solid var(--office-foreground);
	border-radius: 50%;
	box-shadow: 0 0 0 var(--office-space-px) var(--office-surface);
	pointer-events: none;
}
.slider {
	position: relative;
	width: var(--office-space-4);
	height: calc(var(--office-space-4) * 10);
	border: var(--office-border-width) solid var(--office-border);
	background: linear-gradient(to top, hsl(0 0% 0%), var(--_pure), hsl(0 0% 100%));
	cursor: ns-resize;
	touch-action: none;
}
.thumb {
	position: absolute;
	inset-inline: calc(var(--office-space-1) * -1);
	height: var(--office-space-1);
	margin-top: calc(var(--office-space-1) / -2);
	border: var(--office-border-width) solid var(--office-foreground);
	background: var(--office-surface);
	pointer-events: none;
}
.square:focus-visible,
.slider:focus-visible {
	outline: var(--office-space-0) solid var(--office-field-border-focus);
	outline-offset: var(--office-space-0);
}
.fields {
	display: grid;
	grid-template-columns: auto auto;
	gap: var(--office-space-1) var(--office-space-3);
	align-content: start;
}
label {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2);
}
.hex,
.preview {
	grid-column: 1 / -1;
}
input {
	box-sizing: border-box;
	width: calc(var(--office-space-4) * 4);
	min-height: var(--office-control-height-md);
	padding: 0 var(--office-space-1);
	border: var(--office-border-width) solid var(--office-field-border);
	border-radius: var(--office-radius-sm);
	background: var(--office-field-background);
	color: inherit;
	font: inherit;
}
.hex input {
	width: calc(var(--office-space-4) * 6);
}
input:focus-visible {
	outline: none;
	border-color: var(--office-field-border-focus);
}
input[aria-invalid='true'] {
	border-color: var(--office-danger);
}
.preview {
	display: grid;
	grid-template-columns: auto 1fr;
	align-items: center;
	gap: 0 var(--office-space-2);
	margin-top: var(--office-space-2);
}
.swatch {
	grid-column: 2;
	height: var(--office-space-5);
	border: var(--office-border-width) solid var(--office-border);
	background: var(--_swatch);
}
.swatch[data-preview='current'] {
	border-top: 0;
}
.preview span:first-child {
	grid-row: 1;
}
.preview span:last-child {
	grid-row: 2;
	grid-column: 1;
}
[aria-disabled='true'],
input:disabled {
	opacity: 0.4;
	cursor: not-allowed;
}
@media (forced-colors: active) {
	.square,
	.slider,
	.swatch {
		forced-color-adjust: none;
		border-color: CanvasText;
	}
}
`;

// src/form/color-custom.ts
var SCALE = 255, CHANNELS = [
  ["red", "Red"],
  ["green", "Green"],
  ["blue", "Blue"],
  ["hue", "Hue"],
  ["sat", "Sat"],
  ["lum", "Lum"]
], clamp = (value, max = 1) => Math.min(max, Math.max(0, value)), OfficeUiColorCustom = class extends OfficeElement {
  static styles = controlStyles(color_custom_default);
  static properties = {
    value: { type: String, noAccessor: true },
    current: { type: String },
    label: { type: String },
    disabled: flag,
    hsl: { state: true },
    typed: { state: true },
    bad: { state: true }
  };
  constructor() {
    super(), this.current = null, this.label = null, this.disabled = false, this.hsl = { h: 0, s: 0, l: 0 }, this.typed = null, this.bad = null;
  }
  get value() {
    let { r, g, b } = hslToRgb(this.hsl.h, this.hsl.s, this.hsl.l);
    return `#${toHex(r)}${toHex(g)}${toHex(b)}`.toLowerCase();
  }
  set value(next) {
    let color = normalizePaletteHex(next ?? "");
    if (!color || color === this.value) return;
    let rgb = hexToRgbChannels(color);
    this.hsl = rgbToHsl(rgb.r, rgb.g, rgb.b), this.typed = null, this.bad = null;
  }
  set(next) {
    present(this.disabled) || (this.hsl = { ...this.hsl, ...next }, this.typed = null, this.bad = null, emit(this, "office-color-change", { color: this.value }));
  }
  fromSquare(event) {
    let box = event.currentTarget.getBoundingClientRect();
    !box.width || !box.height || this.set({
      h: clamp((event.clientX - box.left) / box.width) * 359.999,
      s: 1 - clamp((event.clientY - box.top) / box.height)
    });
  }
  fromSlider(event) {
    let box = event.currentTarget.getBoundingClientRect();
    box.height && this.set({ l: 1 - clamp((event.clientY - box.top) / box.height) });
  }
  drag(move) {
    return (event) => {
      if (present(this.disabled) || event.button > 0) return;
      let target = event.currentTarget;
      target.setPointerCapture?.(event.pointerId), target.focus(), move.call(this, event);
      let onMove = (next) => move.call(this, next), stop = () => {
        target.removeEventListener("pointermove", onMove), target.removeEventListener("pointerup", stop), target.removeEventListener("pointercancel", stop);
      };
      target.addEventListener("pointermove", onMove), target.addEventListener("pointerup", stop), target.addEventListener("pointercancel", stop);
    };
  }
  squareKey(event) {
    let step = event.shiftKey ? 10 : 1, { h, s } = this.hsl, next = event.key === "ArrowRight" ? { h: clamp(h + step * (360 / SCALE), 359.999) } : event.key === "ArrowLeft" ? { h: clamp(h - step * (360 / SCALE), 359.999) } : event.key === "ArrowUp" ? { s: clamp(s + step / SCALE) } : event.key === "ArrowDown" ? { s: clamp(s - step / SCALE) } : event.key === "Home" ? { h: 0 } : event.key === "End" ? { h: 359.999 } : void 0;
    next && (event.preventDefault(), event.stopPropagation(), this.set(next));
  }
  sliderKey(event) {
    let step = (event.shiftKey ? 10 : 1) / SCALE, { l } = this.hsl, next = event.key === "ArrowUp" || event.key === "ArrowRight" ? clamp(l + step) : event.key === "ArrowDown" || event.key === "ArrowLeft" ? clamp(l - step) : event.key === "Home" ? 0 : event.key === "End" ? 1 : void 0;
    next !== void 0 && (event.preventDefault(), event.stopPropagation(), this.set({ l: next }));
  }
  channels() {
    let { r, g, b } = hslToRgb(this.hsl.h, this.hsl.s, this.hsl.l);
    return {
      red: r,
      green: g,
      blue: b,
      hue: Math.round(this.hsl.h / 360 * SCALE),
      sat: Math.round(this.hsl.s * SCALE),
      lum: Math.round(this.hsl.l * SCALE)
    };
  }
  onChannel(name, event) {
    let input = event.target, value = Number(input.value);
    if (present(this.disabled)) return;
    if (input.value.trim() === "" || !Number.isInteger(value) || value < 0 || value > SCALE) {
      this.bad = name;
      return;
    }
    if (name === "hue") return this.set({ h: Math.min(359.999, value / SCALE * 360) });
    if (name === "sat") return this.set({ s: value / SCALE });
    if (name === "lum") return this.set({ l: value / SCALE });
    let rgb = { ...this.channels(), [name]: value }, next = rgbToHsl(rgb.red, rgb.green, rgb.blue);
    this.set(next.s === 0 ? { ...next, h: this.hsl.h } : next);
  }
  onHex(event) {
    if (present(this.disabled)) return;
    let text = event.target.value, color = /^#?[0-9a-f]{6}$/i.test(text.trim()) ? normalizePaletteHex(text) : void 0;
    if (!color) {
      this.typed = text;
      return;
    }
    let rgb = hexToRgbChannels(color);
    this.set(rgbToHsl(rgb.r, rgb.g, rgb.b));
  }
  /** Whether the fields hold a colour (a half-typed hex or an out-of-range channel does not). */
  get valid() {
    return this.typed === null && this.bad === null;
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.setAttribute("aria-label", this.label ?? "Custom color");
  }
  render() {
    let disabled = present(this.disabled), { h, s, l } = this.hsl, values = this.channels(), color = this.value, current = normalizePaletteHex(this.current ?? "");
    return html`<div class="custom" part="custom">
			<div class="picker">
				<div
					class="square"
					role="slider"
					tabindex=${disabled ? -1 : 0}
					aria-label="Hue and saturation"
					aria-valuemin="0"
					aria-valuemax=${SCALE}
					aria-valuenow=${values.hue}
					aria-valuetext=${`Hue ${values.hue}, saturation ${values.sat}`}
					aria-disabled=${String(disabled)}
					@pointerdown=${this.drag(this.fromSquare)}
					@keydown=${this.squareKey}
					><span
						class="cross"
						style=${`inset-inline-start:${h / 360 * 100}%;top:${(1 - s) * 100}%`}
					></span
				></div>
				<div
					class="slider"
					role="slider"
					tabindex=${disabled ? -1 : 0}
					aria-label="Luminance"
					aria-orientation="vertical"
					aria-valuemin="0"
					aria-valuemax=${SCALE}
					aria-valuenow=${values.lum}
					aria-disabled=${String(disabled)}
					style=${`--_pure:hsl(${h} ${s * 100}% 50%)`}
					@pointerdown=${this.drag(this.fromSlider)}
					@keydown=${this.sliderKey}
					><span class="thumb" style=${`top:${(1 - l) * 100}%`}></span
				></div>
			</div>
			<div class="fields">
				<label class="hex"
					><span>Hex</span
					><input
						type="text"
						maxlength="7"
						spellcheck="false"
						data-color-field="hex"
						placeholder="#RRGGBB"
						aria-invalid=${String(this.typed !== null)}
						.value=${this.typed ?? color.toUpperCase()}
						?disabled=${disabled}
						@input=${this.onHex}
				/></label>
				${CHANNELS.map(
      ([name, text]) => html`<label
							><span>${text}</span
							><input
								type="number"
								min="0"
								max=${SCALE}
								step="1"
								data-color-field=${name}
								aria-invalid=${String(this.bad === name)}
								.value=${String(values[name])}
								?disabled=${disabled}
								@input=${(event) => this.onChannel(name, event)}
						/></label>`
    )}
				<div class="preview" aria-hidden="true">
					<span>New</span>
					<span class="swatch" data-preview="new" style=${`--_swatch:${color}`}></span>
					<span
						class="swatch"
						data-preview="current"
						style=${`--_swatch:${current ?? "transparent"}`}
					></span>
					<span>Current</span>
				</div>
			</div>
		</div>`;
  }
}, defineColorCustom = definer("office-ui-color-custom", () => OfficeUiColorCustom);

// raw-css:src/dialog/progress-dialog.css?raw
var progress_dialog_default = `:host {
	display: none;
	position: fixed;
	inset: 0;
	/* Above popovers and the File backstage the job is started from. */
	z-index: calc(var(--office-z-popover) + 100);
	align-items: center;
	justify-content: center;
}
:host([open]) {
	display: flex;
}
.backdrop {
	position: absolute;
	inset: 0;
	background: var(--office-overlay);
}
.box {
	position: relative;
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	gap: var(--office-space-3);
	width: min(calc(100vw - 2 * var(--office-space-4)), 24rem);
	padding: var(--office-space-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-lg);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow-lg);
	font-family: var(--office-font);
}
h2 {
	margin: 0;
	font-size: var(--office-font-size);
	font-weight: 600;
}
.track {
	height: var(--office-space-2-5);
	overflow: hidden;
	border-radius: var(--office-radius-full);
	background: var(--office-selected);
}
.fill {
	height: 100%;
	border-radius: inherit;
	background: var(--office-accent);
	transition: width 300ms ease-out;
}
.row {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: var(--office-space-2);
	font-size: var(--office-font-size-xs);
	color: var(--office-muted-foreground);
}
.percent {
	font-variant-numeric: tabular-nums;
}
.actions {
	display: flex;
	justify-content: flex-end;
}
button {
	box-sizing: border-box;
	min-height: var(--office-control-height-lg);
	padding: var(--office-space-1-5) var(--office-space-3-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: 500 var(--office-font-size) / 1.2 var(--office-font);
	cursor: pointer;
}
button:hover {
	background: var(--office-selected);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (prefers-reduced-motion: reduce) {
	.fill {
		transition: none;
	}
}
@media (pointer: coarse) {
	button {
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.fill {
		background: Highlight;
	}
	.track {
		border: var(--office-border-width) solid CanvasText;
	}
}
`;

// src/dialog/progress-dialog.ts
function percent2(value) {
  return Number.isFinite(value) ? Math.min(100, Math.max(0, Math.round(value))) : 0;
}
var OfficeUiProgressDialog = class extends OfficeElement {
  static cancelEvent = "office-progress-cancel";
  static testIdPrefix = "office-progress";
  static styles = controlStyles(progress_dialog_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { open: false, title: "", progress: 0, status: "" };
  wasOpen = false;
  returnFocus = null;
  constructor() {
    super(), this.addEventListener("keydown", (event) => this.onKey(event)), this.addEventListener("mousedown", (event) => this.onPress(event));
  }
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value, this.requestUpdate("state");
  }
  get cancelButton() {
    return this.renderRoot.querySelector("button");
  }
  onKey(event) {
    this.model.open && (event.key === "Tab" || event.key === "Escape") && (event.preventDefault(), event.stopPropagation(), this.cancelButton?.focus());
  }
  onPress(event) {
    if (!this.model.open) return;
    let cancel = this.cancelButton;
    cancel && event.composedPath().includes(cancel) || event.preventDefault();
  }
  cancel() {
    this.fire(this.constructor.cancelEvent, {});
  }
  willUpdate() {
    this.toggleAttribute("open", this.model.open);
  }
  updated(_changed) {
    let open = this.model.open;
    if (open && !this.wasOpen) {
      let active = modalActiveElement(this.ownerDocument);
      this.returnFocus = active && active !== this.ownerDocument.body ? active : null, this.cancelButton?.focus();
    } else if (!open && this.wasOpen) {
      let target = this.returnFocus;
      this.returnFocus = null, target?.focus?.();
    }
    this.wasOpen = open;
  }
  render() {
    let { testIdPrefix: p } = this.constructor, s = this.model;
    if (!s.open) return html``;
    let value = percent2(s.progress);
    return html`
			<div class="backdrop"></div>
			<div
				class="box"
				role="dialog"
				aria-modal="true"
				aria-labelledby="title"
				aria-describedby="status"
				data-testid="${p}-dialog"
			>
				<h2 id="title">${s.title}</h2>
				<div
					class="track"
					role="progressbar"
					aria-labelledby="title"
					aria-valuemin="0"
					aria-valuemax="100"
					aria-valuenow=${value}
					data-testid="${p}-bar"
				>
					<div class="fill" style="width:${value}%"></div>
				</div>
				<div class="row">
					<span id="status" aria-live="polite">${s.status}</span>
					<span class="percent" aria-hidden="true">${value}%</span>
				</div>
				<div class="actions">
					<button type="button" data-testid="${p}-cancel" @click=${() => this.cancel()}
						>${s.cancelLabel ?? "Cancel"}</button
					>
				</div>
			</div>
		`;
  }
}, defineProgressDialog = definer(
  "office-ui-progress-dialog",
  () => OfficeUiProgressDialog
);

// raw-css:src/dialog/share-dialog.css?raw
var share_dialog_default = `:host {
	display: contents;
}
:host([hidden]) {
	display: none !important;
}
.body {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-3);
	width: min(calc(100vw - 4 * var(--office-space-4)), 28rem);
	font-family: var(--office-font);
	font-size: var(--office-font-size);
	color: var(--office-popover-foreground);
}
p {
	margin: 0;
}
.description {
	color: var(--office-foreground);
}
.hint {
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
}
.error {
	color: var(--office-danger);
	font-size: var(--office-font-size-sm);
}
.tabs {
	display: flex;
	gap: var(--office-space-1);
	border-bottom: var(--office-border-width) solid var(--office-border);
}
.tab {
	min-width: 0;
	min-height: var(--office-control-height);
	margin-bottom: calc(-1 * var(--office-border-width));
	padding: var(--office-space-1) var(--office-space-3);
	border: 0;
	border-bottom: var(--office-border-width-thick) solid transparent;
	border-radius: 0;
	background: none;
	color: var(--office-muted-foreground);
}
.tab[aria-selected='true'] {
	border-bottom-color: var(--office-accent);
	color: var(--office-foreground);
	font-weight: 600;
}
.field {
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
input:focus-visible,
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.copy-row {
	display: flex;
	gap: var(--office-space-2);
}
.copy-row input {
	flex: 1;
	min-width: 0;
}
.status {
	display: flex;
	align-items: center;
	flex-wrap: wrap;
	gap: var(--office-space-2);
}
.dot {
	width: 0.625rem;
	height: 0.625rem;
	border-radius: 50%;
	background: var(--office-muted-foreground);
}
.status[data-status='connected'] .dot {
	background: var(--office-accent);
}
.status[data-status='connecting'] .dot,
.status[data-status='disconnected'] .dot {
	background: var(--office-warning);
}
.status[data-status='error'] .dot {
	background: var(--office-danger);
}
.count {
	margin-inline-start: auto;
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-sm);
}
.details {
	display: grid;
	grid-template-columns: auto 1fr;
	gap: var(--office-space-1) var(--office-space-3);
	margin: 0;
	font-size: var(--office-font-size-sm);
}
.details dt {
	color: var(--office-muted-foreground);
}
.details dd {
	margin: 0;
	overflow-wrap: anywhere;
}
.people {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
}
.people ul {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
	max-height: 12rem;
	margin: 0;
	padding: 0;
	overflow: auto;
	list-style: none;
}
.people li {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
}
.avatar {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	flex: none;
	width: 1.75rem;
	height: 1.75rem;
	border-radius: 50%;
	background: var(--share-person);
	color: var(--office-app-brand-foreground);
	font-size: var(--office-font-size-xs);
	font-weight: 600;
}
.you {
	color: var(--office-muted-foreground);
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
button:disabled {
	opacity: 0.5;
	cursor: default;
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
button.primary:hover:not(:disabled),
button.danger:hover {
	opacity: 0.9;
}
.copy {
	min-width: 0;
}
@media (pointer: coarse), (max-width: 767px) {
	button {
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	.avatar,
	.dot {
		forced-color-adjust: none;
	}
	button,
	button.primary,
	button.danger {
		border-color: ButtonText;
		background: ButtonFace;
		color: ButtonText;
	}
	.tab[aria-selected='true'] {
		border-bottom-color: Highlight;
	}
}
`;

// src/dialog/share-dialog-locales.ts
var SHARE_DIALOG_LOCALES = ["en", "fr", "de", "es", "zh-CN"], en = {
  title: "Share",
  activeTitle: "Sharing",
  description: "Edit together with other people. Everyone in the same session sees changes as they are made.",
  createTab: "Start a session",
  joinTab: "Join a session",
  roomName: "Session name",
  yourName: "Your name",
  serverUrl: "Server (optional)",
  serverPlaceholder: "wss://collab.example.com",
  serverHint: "Without a server, only other windows and tabs of this browser can join.",
  invitation: "Invitation link or session name",
  invitationPlaceholder: "Paste a link or type a session name",
  start: "Start sharing",
  join: "Join",
  cancel: "Cancel",
  close: "Close",
  stop: "Stop sharing",
  link: "Invitation link",
  copy: "Copy",
  copied: "Copied",
  linkHint: "Send this link to the people you want to edit with.",
  session: "Session",
  server: "Server",
  noServer: "This browser only",
  people: "People in this session",
  you: "(you)",
  peopleCount: "{count} in this session",
  invalidRoom: "Use 1 to 128 letters, digits, hyphens or underscores for the session name.",
  missingKey: "This peer-to-peer invitation is missing its session key. Open the full share link you were sent.",
  statusOff: "Not sharing.",
  statusConnecting: "Connecting...",
  statusConnected: "Connected.",
  statusJoining: "Joining the session...",
  statusDisconnected: "Disconnected. Changes are kept and sent when the connection returns.",
  statusError: "The connection failed. Changes are kept and sent when the connection returns."
}, fr = {
  title: "Partager",
  activeTitle: "Partage en cours",
  description: "Modifiez \xE0 plusieurs. Toutes les personnes de la m\xEAme session voient les modifications au fur et \xE0 mesure.",
  createTab: "D\xE9marrer une session",
  joinTab: "Rejoindre une session",
  roomName: "Nom de la session",
  yourName: "Votre nom",
  serverUrl: "Serveur (facultatif)",
  serverPlaceholder: "wss://collab.example.com",
  serverHint: "Sans serveur, seuls les autres onglets et fen\xEAtres de ce navigateur peuvent rejoindre la session.",
  invitation: "Lien d'invitation ou nom de session",
  invitationPlaceholder: "Collez un lien ou saisissez un nom de session",
  start: "Commencer le partage",
  join: "Rejoindre",
  cancel: "Annuler",
  close: "Fermer",
  stop: "Arr\xEAter le partage",
  link: "Lien d'invitation",
  copy: "Copier",
  copied: "Copi\xE9",
  linkHint: "Envoyez ce lien aux personnes avec qui vous voulez modifier.",
  session: "Session",
  server: "Serveur",
  noServer: "Ce navigateur uniquement",
  people: "Personnes dans cette session",
  you: "(vous)",
  peopleCount: "{count} dans cette session",
  invalidRoom: "Utilisez de 1 \xE0 128 lettres, chiffres, traits d\u2019union ou traits de soulignement pour le nom de la session.",
  missingKey: "Il manque la cl\xE9 de session \xE0 cette invitation pair \xE0 pair. Ouvrez le lien de partage complet que vous avez re\xE7u.",
  statusOff: "Aucun partage.",
  statusConnecting: "Connexion...",
  statusConnected: "Connect\xE9.",
  statusJoining: "Connexion \xE0 la session...",
  statusDisconnected: "D\xE9connect\xE9. Les modifications sont conserv\xE9es et envoy\xE9es au retour de la connexion.",
  statusError: "La connexion a \xE9chou\xE9. Les modifications sont conserv\xE9es et envoy\xE9es au retour de la connexion."
}, de = {
  title: "Freigeben",
  activeTitle: "Freigegeben",
  description: "Gemeinsam mit anderen bearbeiten. Alle in derselben Sitzung sehen \xC4nderungen, sobald sie entstehen.",
  createTab: "Sitzung starten",
  joinTab: "Sitzung beitreten",
  roomName: "Sitzungsname",
  yourName: "Ihr Name",
  serverUrl: "Server (optional)",
  serverPlaceholder: "wss://collab.example.com",
  serverHint: "Ohne Server k\xF6nnen nur andere Fenster und Tabs dieses Browsers beitreten.",
  invitation: "Einladungslink oder Sitzungsname",
  invitationPlaceholder: "Link einf\xFCgen oder Sitzungsnamen eingeben",
  start: "Freigabe starten",
  join: "Beitreten",
  cancel: "Abbrechen",
  close: "Schlie\xDFen",
  stop: "Freigabe beenden",
  link: "Einladungslink",
  copy: "Kopieren",
  copied: "Kopiert",
  linkHint: "Senden Sie diesen Link an die Personen, mit denen Sie bearbeiten m\xF6chten.",
  session: "Sitzung",
  server: "Server",
  noServer: "Nur dieser Browser",
  people: "Personen in dieser Sitzung",
  you: "(Sie)",
  peopleCount: "{count} in dieser Sitzung",
  invalidRoom: "Verwenden Sie f\xFCr den Sitzungsnamen 1 bis 128 Buchstaben, Ziffern, Binde- oder Unterstriche.",
  missingKey: "Dieser Peer-to-Peer-Einladung fehlt der Sitzungsschl\xFCssel. \xD6ffnen Sie den vollst\xE4ndigen Freigabelink, den Sie erhalten haben.",
  statusOff: "Keine Freigabe.",
  statusConnecting: "Verbindung wird hergestellt...",
  statusConnected: "Verbunden.",
  statusJoining: "Sitzung wird beigetreten...",
  statusDisconnected: "Getrennt. \xC4nderungen bleiben erhalten und werden gesendet, sobald die Verbindung zur\xFCck ist.",
  statusError: "Die Verbindung ist fehlgeschlagen. \xC4nderungen bleiben erhalten und werden gesendet, sobald die Verbindung zur\xFCck ist."
}, es = {
  title: "Compartir",
  activeTitle: "Compartiendo",
  description: "Edite junto con otras personas. Todos los participantes de la misma sesi\xF3n ven los cambios a medida que se hacen.",
  createTab: "Iniciar una sesi\xF3n",
  joinTab: "Unirse a una sesi\xF3n",
  roomName: "Nombre de la sesi\xF3n",
  yourName: "Su nombre",
  serverUrl: "Servidor (opcional)",
  serverPlaceholder: "wss://collab.example.com",
  serverHint: "Sin servidor, solo pueden unirse otras ventanas y pesta\xF1as de este explorador.",
  invitation: "V\xEDnculo de invitaci\xF3n o nombre de sesi\xF3n",
  invitationPlaceholder: "Pegue un v\xEDnculo o escriba un nombre de sesi\xF3n",
  start: "Empezar a compartir",
  join: "Unirse",
  cancel: "Cancelar",
  close: "Cerrar",
  stop: "Dejar de compartir",
  link: "V\xEDnculo de invitaci\xF3n",
  copy: "Copiar",
  copied: "Copiado",
  linkHint: "Env\xEDe este v\xEDnculo a las personas con las que quiere editar.",
  session: "Sesi\xF3n",
  server: "Servidor",
  noServer: "Solo este explorador",
  people: "Personas en esta sesi\xF3n",
  you: "(usted)",
  peopleCount: "{count} en esta sesi\xF3n",
  invalidRoom: "Use de 1 a 128 letras, d\xEDgitos, guiones o guiones bajos para el nombre de la sesi\xF3n.",
  missingKey: "A esta invitaci\xF3n punto a punto le falta la clave de sesi\xF3n. Abra el v\xEDnculo para compartir completo que recibi\xF3.",
  statusOff: "Sin compartir.",
  statusConnecting: "Conectando...",
  statusConnected: "Conectado.",
  statusJoining: "Uni\xE9ndose a la sesi\xF3n...",
  statusDisconnected: "Desconectado. Los cambios se conservan y se env\xEDan cuando vuelva la conexi\xF3n.",
  statusError: "Error de conexi\xF3n. Los cambios se conservan y se env\xEDan cuando vuelva la conexi\xF3n."
}, zhCN = {
  title: "\u5171\u4EAB",
  activeTitle: "\u6B63\u5728\u5171\u4EAB",
  description: "\u4E0E\u4ED6\u4EBA\u4E00\u8D77\u7F16\u8F91\u3002\u540C\u4E00\u4F1A\u8BDD\u4E2D\u7684\u6BCF\u4E2A\u4EBA\u90FD\u4F1A\u5B9E\u65F6\u770B\u5230\u66F4\u6539\u3002",
  createTab: "\u5F00\u59CB\u4F1A\u8BDD",
  joinTab: "\u52A0\u5165\u4F1A\u8BDD",
  roomName: "\u4F1A\u8BDD\u540D\u79F0",
  yourName: "\u4F60\u7684\u59D3\u540D",
  serverUrl: "\u670D\u52A1\u5668\uFF08\u53EF\u9009\uFF09",
  serverPlaceholder: "wss://collab.example.com",
  serverHint: "\u6CA1\u6709\u670D\u52A1\u5668\u65F6\uFF0C\u53EA\u6709\u6B64\u6D4F\u89C8\u5668\u7684\u5176\u4ED6\u7A97\u53E3\u548C\u6807\u7B7E\u9875\u53EF\u4EE5\u52A0\u5165\u3002",
  invitation: "\u9080\u8BF7\u94FE\u63A5\u6216\u4F1A\u8BDD\u540D\u79F0",
  invitationPlaceholder: "\u7C98\u8D34\u94FE\u63A5\u6216\u952E\u5165\u4F1A\u8BDD\u540D\u79F0",
  start: "\u5F00\u59CB\u5171\u4EAB",
  join: "\u52A0\u5165",
  cancel: "\u53D6\u6D88",
  close: "\u5173\u95ED",
  stop: "\u505C\u6B62\u5171\u4EAB",
  link: "\u9080\u8BF7\u94FE\u63A5",
  copy: "\u590D\u5236",
  copied: "\u5DF2\u590D\u5236",
  linkHint: "\u5C06\u6B64\u94FE\u63A5\u53D1\u9001\u7ED9\u8981\u4E00\u8D77\u7F16\u8F91\u7684\u4EBA\u3002",
  session: "\u4F1A\u8BDD",
  server: "\u670D\u52A1\u5668",
  noServer: "\u4EC5\u6B64\u6D4F\u89C8\u5668",
  people: "\u6B64\u4F1A\u8BDD\u4E2D\u7684\u4EBA\u5458",
  you: "\uFF08\u4F60\uFF09",
  peopleCount: "\u6B64\u4F1A\u8BDD\u4E2D\u6709 {count} \u4EBA",
  invalidRoom: "\u4F1A\u8BDD\u540D\u79F0\u8BF7\u4F7F\u7528 1 \u5230 128 \u4E2A\u5B57\u6BCD\u3001\u6570\u5B57\u3001\u8FDE\u5B57\u7B26\u6216\u4E0B\u5212\u7EBF\u3002",
  missingKey: "\u6B64\u70B9\u5BF9\u70B9\u9080\u8BF7\u7F3A\u5C11\u4F1A\u8BDD\u5BC6\u94A5\u3002\u8BF7\u6253\u5F00\u4F60\u6536\u5230\u7684\u5B8C\u6574\u5171\u4EAB\u94FE\u63A5\u3002",
  statusOff: "\u672A\u5171\u4EAB\u3002",
  statusConnecting: "\u6B63\u5728\u8FDE\u63A5...",
  statusConnected: "\u5DF2\u8FDE\u63A5\u3002",
  statusJoining: "\u6B63\u5728\u52A0\u5165\u4F1A\u8BDD...",
  statusDisconnected: "\u5DF2\u65AD\u5F00\u8FDE\u63A5\u3002\u66F4\u6539\u4F1A\u4FDD\u7559\uFF0C\u5E76\u5728\u8FDE\u63A5\u6062\u590D\u540E\u53D1\u9001\u3002",
  statusError: "\u8FDE\u63A5\u5931\u8D25\u3002\u66F4\u6539\u4F1A\u4FDD\u7559\uFF0C\u5E76\u5728\u8FDE\u63A5\u6062\u590D\u540E\u53D1\u9001\u3002"
}, SHARE_DIALOG_LABELS = { en, fr, de, es, "zh-CN": zhCN };
function shareDialogLabels(locale) {
  let tag = (locale ?? "").trim();
  if (tag in SHARE_DIALOG_LABELS) return SHARE_DIALOG_LABELS[tag];
  if (/^zh(-|$)/iu.test(tag)) return zhCN;
  let base = tag.split("-")[0]?.toLowerCase() ?? "";
  return SHARE_DIALOG_LABELS[base] ?? en;
}

// src/dialog/share-dialog.ts
var OfficeUiShareDialog = class extends OfficeElement {
  static startEvent = "office-share-start";
  static stopEvent = "office-share-stop";
  static closeEvent = "office-share-close";
  static styles = controlStyles(share_dialog_default);
  static properties = {
    open: flag,
    state: { attribute: false },
    defaults: { attribute: false },
    invitation: { type: String },
    location: { attribute: false },
    labels: { attribute: false },
    error: { type: String },
    note: { type: String },
    noServer: { attribute: "no-server", ...flag },
    roomPrefix: { attribute: "room-prefix", type: String },
    view: { state: true },
    fields: { state: true },
    joinText: { state: true },
    copied: { state: true }
  };
  /** The server of the session this dialog started, for its invitation link. */
  sessionServer = null;
  wasOpen = false;
  constructor() {
    super(), this.open = false, this.state = COLLABORATION_OFF_STATE, this.defaults = {}, this.invitation = "", this.location = null, this.labels = {}, this.error = "", this.note = "", this.noServer = false, this.roomPrefix = "room", this.view = "create", this.fields = { roomId: "", userName: "", serverUrl: "" }, this.joinText = "", this.copied = false;
  }
  get text() {
    return { ...SHARE_DIALOG_LABELS.en, ...this.labels };
  }
  /** Seed the form each time the dialog opens, so it never shows a stale session name. */
  willUpdate() {
    if (this.open && !this.wasOpen) {
      let defaults = this.defaults ?? {};
      this.fields = {
        roomId: defaults.roomId || suggestRoomId(this.roomPrefix || "room"),
        userName: defaults.userName ?? "",
        serverUrl: defaults.serverUrl ?? ""
      }, this.joinText = this.invitation, this.view = this.invitation ? "join" : "create", this.copied = false;
    }
    this.wasOpen = this.open, this.state?.active || (this.sessionServer = null);
  }
  /** The options the current form describes, or null while it is incomplete. */
  formOptions() {
    return this.view === "join" ? joinShareOptions({
      invitation: this.joinText,
      userName: this.fields.userName,
      serverUrl: this.fields.serverUrl
    }) : startShareOptions(this.fields);
  }
  /** The invitation link of the live session, or '' when not sharing. */
  invitationLink() {
    let roomId = this.state?.roomId;
    if (!this.state?.active || !roomId) return "";
    let serverUrl = this.sessionServer ?? this.defaults?.serverUrl ?? "", page = this.location ?? this.ownerDocument.defaultView?.location;
    return shareInvitation(
      { roomId, serverUrl },
      page ? { origin: page.origin, pathname: page.pathname } : void 0
    );
  }
  submit(event) {
    event.preventDefault();
    let options = this.formOptions();
    options && (this.sessionServer = options.serverUrl ?? "", this.fire(this.constructor.startEvent, { options }));
  }
  close() {
    this.open = false, this.fire(this.constructor.closeEvent, {});
  }
  async copy() {
    let link = this.invitationLink();
    try {
      await this.ownerDocument.defaultView?.navigator.clipboard.writeText(link), this.copied = !0;
    } catch {
      this.renderRoot.querySelector(".link input")?.select();
    }
  }
  edit(key, event) {
    this.fields = { ...this.fields, [key]: event.target.value };
  }
  status() {
    let t = this.text, state = this.state ?? COLLABORATION_OFF_STATE;
    return state.status === "connected" ? state.synced ? t.statusConnected : t.statusJoining : state.status === "connecting" ? t.statusConnecting : state.status === "disconnected" ? t.statusDisconnected : state.status === "error" ? t.statusError : t.statusOff;
  }
  field(label, key, placeholder = "") {
    return html`<label class="field"
			><span>${label}</span
			><input
				type="text"
				data-key=${key}
				autocomplete="off"
				spellcheck="false"
				maxlength=${key === "roomId" ? 128 : 256}
				placeholder=${placeholder}
				.value=${this.fields[key]}
				@input=${(event) => this.edit(key, event)}
		/></label>`;
  }
  renderForm() {
    let t = this.text, room = this.fields.roomId.trim(), badRoom = this.view === "create" && room.length > 0 && !isValidRoomId(room), missingKey = this.view === "join" && readShareInvitation(this.joinText).kind === "missing-secret", ready = this.formOptions() !== null, tab = (view, label) => html`<button
				type="button"
				role="tab"
				class="tab"
				data-view=${view}
				aria-selected=${String(this.view === view)}
				@click=${() => this.view = view}
				>${label}</button
			>`;
    return html`<form class="body" @submit=${(event) => this.submit(event)}>
			<p class="description">${t.description}</p>
			<div class="tabs" role="tablist">${tab("create", t.createTab)}${tab("join", t.joinTab)}</div>
			${this.view === "join" ? html`<label class="field"
							><span>${t.invitation}</span
							><input
								type="text"
								data-key="invitation"
								autocomplete="off"
								spellcheck="false"
								placeholder=${t.invitationPlaceholder}
								.value=${this.joinText}
								@input=${(event) => this.joinText = event.target.value}
						/></label>` : this.field(t.roomName, "roomId")}${badRoom ? html`<p class="error" role="alert">${t.invalidRoom}</p>` : nothing}${missingKey ? html`<p class="error" role="alert">${t.missingKey}</p>` : nothing}
			${this.field(t.yourName, "userName")}
			${this.noServer ? nothing : html`${this.field(t.serverUrl, "serverUrl", t.serverPlaceholder)}<p class="hint"
								>${t.serverHint}</p
							>`}
			${this.error ? html`<p class="error" role="alert">${this.error}</p>` : nothing}
			${this.note ? html`<p class="hint">${this.note}</p>` : nothing}
			<div class="actions">
				<button type="button" class="cancel" @click=${() => this.close()}>${t.cancel}</button
				><button type="submit" class="primary" data-share="start" ?disabled=${!ready}
					>${this.view === "join" ? t.join : t.start}</button
				>
			</div>
		</form>`;
  }
  renderActive() {
    let t = this.text, state = this.state, people = state.people ?? [], server = this.sessionServer ?? this.defaults?.serverUrl ?? "";
    return html`<div class="body">
			<p class="status" role="status" data-status=${state.status}
				><span class="dot" aria-hidden="true"></span>${this.status()}<span class="count"
					>${t.peopleCount.replace("{count}", String(people.length))}</span
				></p
			>
			<div class="link field">
				<span>${t.link}</span>
				<div class="copy-row">
					<input type="text" readonly aria-label=${t.link} .value=${this.invitationLink()} /><button
						type="button"
						class="copy"
						@click=${() => {
      this.copy();
    }}
						>${this.copied ? t.copied : t.copy}</button
					>
				</div>
				<p class="hint">${t.linkHint}</p>
			</div>
			<dl class="details">
				<dt>${t.session}</dt>
				<dd><code>${state.roomId ?? ""}</code></dd>
				<dt>${t.server}</dt>
				<dd>${server ? html`<code>${server}</code>` : t.noServer}</dd>
			</dl>
			<div class="people">
				<span class="people-label">${t.people}</span>
				<ul aria-label=${t.people}>
					${people.map(
      (person) => html`<li
								><span
									class="avatar"
									aria-hidden="true"
									style=${`--share-person:${person.color || "var(--office-accent)"}`}
									>${initialsOf(person.name)}</span
								><span class="name">${person.name}</span
								>${person.self ? html`<span class="you">${t.you}</span>` : nothing}</li
							>`
    )}
				</ul>
			</div>
			${this.error ? html`<p class="error" role="alert">${this.error}</p>` : nothing}
			${this.note ? html`<p class="hint">${this.note}</p>` : nothing}
			<div class="actions">
				<button
					type="button"
					class="danger"
					data-share="stop"
					@click=${() => this.fire(this.constructor.stopEvent, {})}
					>${t.stop}</button
				><button type="button" class="primary" @click=${() => this.close()}>${t.close}</button>
			</div>
		</div>`;
  }
  render() {
    defineDialog(this.ownerDocument.defaultView?.customElements);
    let t = this.text, active = !!this.state?.active;
    return html`<office-ui-dialog
			?open=${this.open}
			heading=${active ? t.activeTitle : t.title}
			close-label=${t.close}
			@office-dialog-close=${(event) => {
      event.stopPropagation(), this.close();
    }}
			>${active ? this.renderActive() : this.renderForm()}</office-ui-dialog
		>`;
  }
}, defineShareDialog = definer("office-ui-share-dialog", () => OfficeUiShareDialog);

// src/keytips.ts
var BADGE_CSS = "position:fixed;inset:auto;margin:0;padding:0;border:0;background:transparent;overflow:visible;pointer-events:none", TIP_CSS = `position:fixed;transform:translate(-50%,-30%);min-width:${tok("--office-icon-size")};padding:${tok("--office-space-px")} ${tok("--office-space-1")};border:${tok("--office-border-width")} solid ${tok("--office-keytip-border")};border-radius:${tok("--office-radius-xs")};background:${tok("--office-keytip-background")};color:${tok("--office-keytip-foreground")};font:${tok("--office-font-weight-bold")} ${tok("--office-font-size-xs")}/${tok("--office-icon-size")} ${tok("--office-font")};text-align:center;box-shadow:${tok("--office-shadow-sm")}`, isDisabled = (el) => el.hasAttribute("disabled") || el.getAttribute("aria-disabled") === "true" || el.matches("office-ui-menu-button[command][main-disabled]") && !!el.getAttribute("command"), visible = (el) => {
  let box = el.getBoundingClientRect();
  return box.width > 0 && box.height > 0;
};
function deepTips(root) {
  let found = [...root.querySelectorAll("[data-keytip]")];
  for (let host of root.querySelectorAll("*")) {
    let shadow = host.shadowRoot;
    if (!shadow) continue;
    let inner = deepTips(shadow);
    if (inner.length) {
      for (let el of inner) hostOf.set(el, host);
      found.push(...inner);
    }
  }
  return found;
}
var hostOf = /* @__PURE__ */ new WeakMap();
function activate(el) {
  (el.shadowRoot?.querySelector(".main, button") ?? el).click();
}
function attachKeyTips(scope) {
  let doc = (scope instanceof ShadowRoot ? scope.host : scope).ownerDocument, view = doc.defaultView, layer = doc.createElement("div");
  layer.setAttribute("aria-hidden", "true"), layer.style.cssText = BADGE_CSS;
  let topLayer = typeof layer.showPopover == "function";
  topLayer ? layer.setAttribute("popover", "manual") : layer.hidden = true, scope.append(layer);
  let levels = [], typed = "", altAlone = false, tipsAt = (container) => deepTips(container ?? scope).filter((el) => ((hostOf.get(el) ?? el.parentElement)?.closest("[data-keytip-level]") ?? null) === container && visible(el)), current = () => tipsAt(levels.at(-1) ?? null), render = () => {
    handle.active && layer.replaceChildren(
      ...current().map((el) => {
        let box = el.getBoundingClientRect(), tip = doc.createElement("span");
        return tip.textContent = el.dataset.keytip, tip.style.cssText = `${TIP_CSS};left:${Math.round(box.left + box.width / 2)}px;top:${Math.round(box.bottom - 4)}px;opacity:${isDisabled(el) || typed && !el.dataset.keytip.startsWith(typed) ? "0.45" : "1"}`, tip;
      })
    );
  }, show = () => {
    topLayer && !layer.matches(":popover-open") ? layer.showPopover?.() : layer.hidden = false, render();
  }, stop = () => {
    if (levels = [], typed = "", topLayer)
      try {
        layer.hidePopover?.();
      } catch {
      }
    else layer.hidden = true;
    layer.replaceChildren(), handle.active = false;
  }, start = () => {
    levels = [], typed = "", handle.active = true, show();
  }, choose = (el) => {
    if (typed = "", isDisabled(el)) return render();
    let panel = el.dataset.keytipPanel;
    activate(el);
    let next = panel ? [...scope.querySelectorAll("[data-keytip-level]")].find((el2) => el2.id === panel) ?? null : null;
    next ? (levels.push(next), view?.requestAnimationFrame ? view.requestAnimationFrame(render) : render()) : stop();
  }, onKeyDown = (event) => {
    let key = event;
    if (key.key === "Alt") {
      altAlone = !key.ctrlKey && !key.metaKey && !key.shiftKey;
      return;
    }
    if (altAlone = false, !handle.active) return;
    if (key.key === "Escape") {
      key.preventDefault(), key.stopPropagation(), typed = "", levels.length ? (levels.pop(), render()) : stop();
      return;
    }
    if (key.key.length !== 1 || key.ctrlKey || key.metaKey) return stop();
    key.preventDefault(), key.stopPropagation(), typed += key.key.toUpperCase();
    let candidates = current().filter((el) => el.dataset.keytip.toUpperCase().startsWith(typed)), exact = candidates.find((el) => el.dataset.keytip.toUpperCase() === typed);
    exact ? choose(exact) : candidates.length || (typed = ""), render();
  }, onKeyUp = (event) => {
    let key = event;
    key.key !== "Alt" || !altAlone || (altAlone = false, key.preventDefault(), handle.active ? stop() : start());
  }, onPointer = () => {
    handle.active && stop();
  }, target = scope;
  target.addEventListener("keydown", onKeyDown, true), target.addEventListener("keyup", onKeyUp, true), target.addEventListener("pointerdown", onPointer, true), view?.addEventListener("blur", onPointer);
  let handle = {
    active: false,
    start() {
      handle.active || start();
    },
    stop() {
      stop();
    },
    dispose() {
      stop(), target.removeEventListener("keydown", onKeyDown, true), target.removeEventListener("keyup", onKeyUp, true), target.removeEventListener("pointerdown", onPointer, true), view?.removeEventListener("blur", onPointer), layer.remove();
    }
  };
  return handle;
}

// src/ribbon/keytip-run.ts
var clash = (used, key) => used.some((other) => other.startsWith(key) || key.startsWith(other));
function assignKeyTips(targets, label) {
  let used = [];
  for (let target of targets)
    target.key && !clash(used, target.key) ? used.push(target.key) : target.key = "";
  for (let target of targets.filter((item) => !item.key)) {
    let source = label(target).toUpperCase().replace(/[^A-Z0-9]/g, "") || "ZZ", key = "";
    for (let a = 0; a < source.length && !key; a++)
      for (let b = a + 1; b < source.length && !key; b++) {
        let candidate = source[a] + source[b];
        clash(used, candidate) || (key = candidate);
      }
    for (let n = 10; !key; n++) clash(used, String(n)) || (key = String(n));
    used.push(key), target.key = key;
  }
}
function runKeyTips(root, targets, onDone, className) {
  let doc = root.ownerDocument, shown = targets.map((target) => {
    let node = doc.createElement("span");
    node.className = className, node.textContent = target.key, node.setAttribute("aria-hidden", "true");
    let box = target.element.getBoundingClientRect();
    return node.style.position = "fixed", node.style.left = `${box.left + box.width / 2}px`, node.style.top = `${box.bottom - 10}px`, root.append(node), { node, target };
  }), typed = "", stop = () => {
    for (let { node } of shown) node.remove();
    root.removeEventListener("keydown", onKey, true), root.removeEventListener("pointerdown", stop, true), onDone();
  };
  function onKey(event) {
    if (event.key === "Alt" || event.key === "Shift") return;
    if (event.preventDefault(), event.stopPropagation(), event.key === "Escape" || event.ctrlKey || event.metaKey) return stop();
    typed += event.key.toUpperCase();
    let matches = shown.filter(({ target }) => target.key.startsWith(typed));
    if (!matches.length) return stop();
    for (let { node, target } of shown) node.hidden = !target.key.startsWith(typed);
    let exact = matches.find(({ target }) => target.key === typed);
    exact && (stop(), exact.target.activate());
  }
  return root.addEventListener("keydown", onKey, true), root.addEventListener("pointerdown", stop, true), stop;
}

// raw-css:src/ribbon/scroll-more.css?raw
var scroll_more_default = `/* In the top layer the panel is a popover: drop the UA's centring inset, margin and colour. */
.ribbon-popover.ribbon-overflow-panel:where([popover]) {
	inset: auto;
	margin: 0;
	color: inherit;
}
.ribbon-popover.ribbon-overflow-panel {
	box-sizing: border-box;
	display: flex;
	max-width: calc(100vw - 12px);
	overflow-x: auto;
	overscroll-behavior-x: contain;
	scrollbar-width: thin;
}

.ribbon-scroll-more {
	position: sticky;
	right: 0;
	z-index: 2;
	flex: none;
	align-self: center;
	margin-left: auto;
	width: 28px;
	height: 40px;
	padding: 0;
	border: 1px solid var(--office-border, #c8c6c4);
	border-radius: 4px;
	background: var(--office-background, #fff);
	color: var(--office-foreground, #201f1e);
	font-size: 20px;
	line-height: 1;
	cursor: pointer;
}
/* A fade into the chevron: content scrolling under it dims out instead of being cut off by the box. */
.ribbon-scroll-more::before {
	content: '';
	position: absolute;
	top: -1px;
	right: calc(100% + 1px);
	bottom: -1px;
	width: 32px;
	background: linear-gradient(to right, transparent, var(--office-background, #fff));
	pointer-events: none;
}

@media (pointer: coarse) {
	.ribbon-scroll-more {
		width: var(--office-target-size-touch, 44px);
		height: var(--office-target-size-touch, 44px);
	}
	/* The ribbon grows to fit 44px targets instead of clipping them. */
	.ribbon-panel {
		height: auto !important;
		min-height: 104px;
		-webkit-overflow-scrolling: touch;
	}
	.ribbon-panel .ribbon-group button,
	.ribbon-panel .ribbon-group select,
	.ribbon-panel .ribbon-group input,
	.ribbon-panel .ribbon-group .ribbon-overflow-button {
		min-width: var(--office-target-size-touch, 44px);
		min-height: var(--office-target-size-touch, 44px);
	}
}
`;

// src/ribbon/scroll-more.ts
var STYLE_ID = "office-ui-ribbon-touch-style", CLASS = "ribbon-scroll-more";
function ensureRibbonTouchStyle(node) {
  let root = node.getRootNode(), doc = node.ownerDocument ?? node, host = root instanceof ShadowRoot ? root : doc.head;
  if (!host || host.querySelector(`#${STYLE_ID}`)) return;
  let style = doc.createElement("style");
  style.id = STYLE_ID, style.textContent = scroll_more_default, host.append(style);
}
function syncScrollMore(panel, label = "More") {
  if (panel.querySelector(`:scope > .${CLASS}`)?.remove(), panel.hidden || panel.scrollWidth <= panel.clientWidth + 1) return;
  ensureRibbonTouchStyle(panel);
  let doc = panel.ownerDocument, text = typeof label == "function" ? label(panel) : label, button = doc.createElement("button");
  button.type = "button", button.className = CLASS, button.setAttribute("aria-label", text), button.title = text, button.textContent = "\u203A", button.addEventListener("mousedown", (event) => event.preventDefault()), button.addEventListener("click", () => {
    let end = panel.scrollWidth - panel.clientWidth - 2, left = panel.scrollLeft >= end ? 0 : panel.scrollLeft + panel.clientWidth * 0.8;
    panel.scrollTo({ left, behavior: "smooth" });
  }), panel.append(button);
}

// src/ribbon/overflow.ts
function createRibbonOverflow(options) {
  let closeOpen, open;
  function overflowButton(group) {
    let doc = group.ownerDocument, button = doc.createElement("button");
    button.type = "button", button.className = "ribbon-overflow-button ribbon-large", button.setAttribute("aria-haspopup", "true");
    let name = options.groupIcons[group.dataset.label ?? ""] ?? options.fallbackIcon;
    return button.append(
      options.icon(doc, name, 28),
      doc.createElement("span"),
      options.icon(doc, "caret", 12)
    ), button.addEventListener("mousedown", (event) => event.preventDefault()), button.addEventListener("click", () => toggleGroup(group, button)), button;
  }
  function toggleGroup(group, button) {
    let wasOpen = button.getAttribute("aria-expanded") === "true";
    if (closeOpen?.(), wasOpen) return;
    let ribbon = group.closest(options.ribbon);
    if (!ribbon) return;
    let doc = group.ownerDocument, pop = doc.createElement("div");
    pop.className = "ribbon-popover ribbon-overflow-panel";
    let content = doc.createElement("div");
    content.className = `${group.className} ribbon-overflow-content`, content.dataset.label = group.dataset.label ?? "", content.dataset.caption = group.dataset.caption ?? "", content.setAttribute("role", "group"), content.setAttribute("aria-label", group.getAttribute("aria-label") ?? ""), options.naturalWidth && (content.style.width = `${group.dataset.natural ?? 200}px`);
    let moved = [...group.children].filter((child) => child !== button);
    content.append(...moved), pop.append(content), ribbon.append(pop), options.naturalWidth && widenToFit(content), showInTopLayer(pop), placePopover(pop, button.getBoundingClientRect()), syncScrollMore(pop, options.moreLabel), button.setAttribute("aria-expanded", "true");
    let active = modalActiveElement(doc);
    (!active || active === doc.body) && button.focus({ preventScroll: true }), open = pop;
    let outside = (event) => {
      let path = event.composedPath();
      !path.some(
        (node) => node instanceof HTMLElement && node.classList.contains("ribbon-popover")
      ) && !path.includes(button) && closeOpen?.();
    }, nested = () => [pop.getRootNode(), doc].some(
      (root) => [...root.querySelectorAll(".ribbon-popover")].some(
        (node) => node !== pop && !node.hidden
      )
    ), escape = (event) => {
      event.key === "Escape" && (nested() || event.composedPath().some(
        (node) => node !== pop && node instanceof Element && node.matches(".ribbon-popover")
      ) || (event.preventDefault(), event.stopPropagation(), closeOpen?.(), button.focus()));
    };
    pop.addEventListener("click", (event) => {
      let command = event.target.closest(options.command), popup = command?.getAttribute("aria-haspopup");
      command && (!popup || popup === "false") && setTimeout(() => closeOpen?.(), 0);
    });
    let resized = () => closeOpen?.();
    doc.addEventListener("pointerdown", outside, true), doc.addEventListener("keydown", escape, true), doc.defaultView?.addEventListener("resize", resized), closeOpen = () => {
      doc.removeEventListener("pointerdown", outside, true), doc.removeEventListener("keydown", escape, true), doc.defaultView?.removeEventListener("resize", resized);
      let focused = modalActiveElement(doc), usedCommand = composedWithin(focused ?? void 0, pop);
      group.prepend(...moved), hideFromTopLayer(pop), pop.remove(), usedCommand && button.focus({ preventScroll: true }), button.removeAttribute("aria-expanded"), closeOpen = open = void 0;
    };
  }
  function widenToFit(content) {
    content.scrollWidth > content.clientWidth && (content.style.width = `${content.scrollWidth}px`);
    let limit = (content.ownerDocument.defaultView?.innerWidth ?? 1024) - 32;
    for (; content.scrollHeight > content.clientHeight + 1; ) {
      let before = content.offsetWidth;
      if (before >= limit || (content.style.width = `${Math.min(limit, before + 24)}px`, content.offsetWidth <= before)) break;
    }
  }
  function reserveCaptions(panel) {
    let sizer = panel.ownerDocument.createElement("span");
    sizer.className = "ribbon-caption-sizer", panel.append(sizer);
    for (let group of panel.querySelectorAll(":scope > .ribbon-group")) {
      sizer.textContent = group.dataset.caption ?? "";
      let launcher = group.querySelector(":scope > .ribbon-launcher") ? 32 : 12;
      group.style.minWidth = `${Math.ceil(sizer.offsetWidth) + launcher}px`;
    }
    sizer.remove();
  }
  function fitPanel(panel) {
    if (panel.hidden || !panel.clientWidth || (ensureRibbonTouchStyle(panel), panel.querySelector(":scope > .ribbon-scroll-more")?.remove(), closeOpen && panel.dataset.fittedWidth === String(panel.clientWidth))) return;
    panel.dataset.fittedWidth = String(panel.clientWidth), closeOpen?.(), options.reserveCaptions && reserveCaptions(panel);
    for (let group of panel.querySelectorAll(".ribbon-group[data-collapsed]"))
      group.removeAttribute("data-collapsed");
    let groups = [...panel.querySelectorAll(":scope > .ribbon-group")].filter(
      (group) => group.offsetWidth > 0
    );
    if (options.naturalWidth)
      for (let group of groups) group.dataset.natural = String(Math.ceil(group.offsetWidth));
    let foldOrder = [...groups].reverse(), priority = options.groupPriority, preferExpanded = options.preferExpanded, rank = (group) => (preferExpanded?.(group, panel) ? 1e6 : 0) + (priority?.(group) ?? 0);
    (priority || preferExpanded) && foldOrder.sort((a, b) => rank(a) - rank(b));
    for (let group of foldOrder) {
      if (panel.scrollWidth <= panel.clientWidth) break;
      let width = group.offsetWidth, button = group.querySelector(":scope > .ribbon-overflow-button");
      button || (button = overflowButton(group), group.append(button));
      let label = group.dataset.caption ?? group.dataset.label ?? "", span = button.querySelector("span");
      options.setCaption ? options.setCaption(span, label) : span.textContent = label, button.setAttribute("aria-label", label), button.title = label, group.setAttribute("data-collapsed", ""), group.offsetWidth >= width && group.removeAttribute("data-collapsed");
    }
    if (panel.scrollWidth <= panel.clientWidth) {
      let restoreOrder = priority ? [...groups].sort((a, b) => priority(b) - priority(a)) : groups, floor = -1 / 0;
      for (let group of restoreOrder) {
        if (!group.hasAttribute("data-collapsed")) continue;
        let level = priority?.(group) ?? 0;
        level < floor || (group.removeAttribute("data-collapsed"), !(panel.scrollWidth <= panel.clientWidth) && (group.setAttribute("data-collapsed", ""), priority && (floor = level)));
      }
    }
    syncScrollMore(panel, options.moreLabel);
  }
  let panelsOf2 = (root) => root.querySelectorAll(".ribbon-panel");
  return {
    fitPanel,
    attach(root) {
      if (typeof ResizeObserver > "u") return () => {
      };
      let observer = new ResizeObserver((entries) => {
        for (let entry of entries) fitPanel(entry.target);
      });
      for (let panel of panelsOf2(root)) observer.observe(panel);
      let frame = 0, mutations = new MutationObserver(() => {
        frame || (frame = requestAnimationFrame(() => {
          frame = 0, refitVisible(), mutations.takeRecords();
        }));
      }), refitVisible = () => {
        for (let panel of panelsOf2(root)) {
          if (panel.hidden || panel.querySelector('[aria-expanded="true"].ribbon-overflow-button'))
            continue;
          let more = panel.querySelector(":scope > .ribbon-scroll-more"), clipped = panel.scrollWidth - (more?.offsetWidth ?? 0) > panel.clientWidth, unfolded = panel.querySelector(":scope > .ribbon-group:not([data-collapsed])");
          clipped && unfolded && fitPanel(panel);
        }
      };
      for (let panel of panelsOf2(root))
        mutations.observe(panel, { childList: true, subtree: true });
      return () => {
        observer.disconnect(), mutations.disconnect(), frame && cancelAnimationFrame(frame);
      };
    },
    refit(root) {
      for (let panel of panelsOf2(root)) fitPanel(panel);
    },
    close: (scope) => {
      (!scope || composedWithin(open, scope)) && closeOpen?.();
    }
  };
}

// src/ribbon/group-overflow.ts
var GROUP = "office-ui-ribbon-group", TOGGLE = "office-ribbon-collapse-toggle", panelsOf = (ribbon) => [...ribbon.children].filter(
  (child) => child instanceof HTMLElement && !!child.dataset.ribbonTab
), groupsOf = (panel) => [...panel.querySelectorAll(GROUP)].filter(
  (group) => group.parentElement?.closest(GROUP) === null && group.getBoundingClientRect().width > 0
), faceOf = (group) => group.shadowRoot?.querySelector(".face") ?? null;
function fitRibbonGroups(panel, options = {}) {
  for (let group of panel.querySelectorAll(`${GROUP}[data-collapsed]`))
    group.removeAttribute("data-open"), group.removeAttribute("data-collapsed");
  panel.querySelector(":scope > .ribbon-scroll-more")?.remove();
  let width = panel.ownerDocument.defaultView?.innerWidth ?? Number.POSITIVE_INFINITY;
  if (panel.hidden || width < (options.minWidth ?? 0)) return [];
  let overflows = () => panel.scrollWidth - panel.clientWidth > 1, collapsed = [];
  if (!overflows()) return collapsed;
  for (let group of groupsOf(panel).reverse()) {
    let icon = group.getAttribute("icon") ?? options.icon?.(group);
    if (icon && group.setAttribute("icon", icon), group.setAttribute("data-collapsed", ""), collapsed.push(group.getAttribute("label") ?? ""), !overflows()) break;
  }
  return syncScrollMore(panel, options.moreLabel), collapsed;
}
function place(group) {
  let face = faceOf(group);
  if (!face) return;
  let rect = face.getBoundingClientRect(), width = group.ownerDocument.defaultView?.innerWidth ?? 1024;
  group.style.setProperty("--office-ribbon-collapse-y", `${Math.round(rect.bottom + 2)}px`), group.style.setProperty("--office-ribbon-collapse-x", `${Math.round(rect.left)}px`);
  let popup = group.shadowRoot?.querySelector(".row")?.getBoundingClientRect(), left = Math.max(4, Math.min(rect.left, width - (popup?.width ?? 0) - 8));
  group.style.setProperty("--office-ribbon-collapse-x", `${Math.round(left)}px`);
}
function attachRibbonGroupOverflow(ribbon, options = {}) {
  let doc = ribbon.ownerDocument, view = doc.defaultView, frame = 0, fitted = -1, openGroup = () => ribbon.querySelector(`${GROUP}[data-open]`), close = () => {
    for (let group of ribbon.querySelectorAll(`${GROUP}[data-open]`))
      group.removeAttribute("data-open");
  }, visible2 = () => panelsOf(ribbon).find((panel) => !panel.hidden), refit = () => {
    let panel = visible2();
    for (let other of panelsOf(ribbon)) other !== panel && fitRibbonGroups(other, options);
    fitted = panel?.clientWidth ?? -1, panel && fitRibbonGroups(panel, options);
  }, schedule = (force) => {
    !force && openGroup() && fitted === visible2()?.clientWidth || frame || !view || (frame = view.requestAnimationFrame(() => {
      frame = 0, refit(), watch();
    }));
  }, watch = () => {
  }, toggle = (event) => {
    let group = event.composedPath().find((node) => node instanceof HTMLElement && node.localName === GROUP);
    if (!group?.hasAttribute("data-collapsed")) return;
    let wasOpen = group.hasAttribute("data-open");
    close(), !wasOpen && (group.setAttribute("data-open", ""), place(group));
  }, nested = (group) => [...group.querySelectorAll("*")].some(
    (el) => el.localName.startsWith("office-ui-") && el.open === true
  ), outside = (event) => {
    let open = openGroup();
    open && !event.composedPath().includes(open) && !nested(open) && close();
  }, escape = (event) => {
    let open = openGroup();
    event.key !== "Escape" || !open || nested(open) || event.composedPath().some((node) => node.localName === "office-ui-dialog") || (event.stopPropagation(), close(), faceOf(open)?.focus());
  }, command = (event) => {
    let open = openGroup();
    open && event.composedPath().includes(open) && queueMicrotask(close);
  }, onSelect = () => schedule(true), resize = view && "ResizeObserver" in view ? new view.ResizeObserver(() => schedule(false)) : void 0, mutation = view && "MutationObserver" in view ? new view.MutationObserver(() => schedule(true)) : void 0;
  return resize?.observe(ribbon), watch = () => {
    mutation?.disconnect(), mutation?.observe(ribbon, { childList: true });
    for (let panel of panelsOf(ribbon))
      mutation?.observe(panel, { attributes: true, attributeFilter: ["hidden"] });
  }, watch(), ribbon.addEventListener(TOGGLE, toggle), ribbon.addEventListener("office-command", command, true), ribbon.addEventListener("change", command, true), ribbon.addEventListener("office-ribbon-select", onSelect), doc.addEventListener("pointerdown", outside, true), doc.addEventListener("keydown", escape, true), schedule(true), {
    refit,
    close,
    destroy() {
      frame && view?.cancelAnimationFrame(frame), frame = 0, resize?.disconnect(), mutation?.disconnect(), ribbon.removeEventListener(TOGGLE, toggle), ribbon.removeEventListener("office-command", command, true), ribbon.removeEventListener("change", command, true), ribbon.removeEventListener("office-ribbon-select", onSelect), doc.removeEventListener("pointerdown", outside, true), doc.removeEventListener("keydown", escape, true);
      for (let panel of panelsOf(ribbon))
        for (let group of panel.querySelectorAll(`${GROUP}[data-collapsed]`))
          group.removeAttribute("data-open"), group.removeAttribute("data-collapsed");
    }
  };
}

// src/dialog/options-categories.ts
var UNAVAILABLE = {
  proofing: {
    id: "proofing",
    label: "Proofing",
    description: "Change how {product} corrects and formats your text.",
    reason: "Not available yet. Needs rich text formatting."
  },
  language: {
    id: "language",
    label: "Language",
    description: "Set the Office Language Preferences.",
    reason: "Not available yet. The display language is fixed."
  },
  accessibility: {
    id: "accessibility",
    label: "Accessibility",
    description: "Make {product} easier to work with.",
    reason: "Not available yet. There are no accessibility settings to change."
  },
  advanced: {
    id: "advanced",
    label: "Advanced",
    description: "Advanced options for working with {product}.",
    reason: "Not available yet. The editing behaviour is fixed."
  },
  ribbon: {
    id: "ribbon",
    label: "Customize Ribbon",
    description: "Customize the Ribbon and keyboard shortcuts.",
    reason: "Not available yet. The ribbon layout is fixed."
  }
};
function optionText(context, text) {
  return context.t(text).replace("{product}", context.product);
}
function unavailableCategory(context, kind, text = {}) {
  let entry = UNAVAILABLE[kind];
  return {
    id: entry.id,
    label: context.t(entry.label),
    description: optionText(context, text.description ?? entry.description),
    sections: [],
    disabled: optionText(context, text.reason ?? entry.reason)
  };
}
function unavailableControl(context, control, reason) {
  return { ...control, disabled: context.t(reason) };
}
function userInterfaceSection(context) {
  let { t } = context;
  return {
    id: "ui",
    title: t("User Interface options"),
    controls: [
      {
        kind: "toggle",
        key: "miniToolbar",
        label: t("Show Mini Toolbar on selection"),
        disabled: t("Not available yet. Needs rich text formatting.")
      },
      {
        kind: "toggle",
        key: "livePreview",
        label: t("Enable Live Preview"),
        disabled: t(
          "Not available yet. Styles are applied on click; hover previews are not drawn yet."
        )
      },
      {
        kind: "select",
        key: "screenTips",
        label: t("ScreenTip style"),
        choices: [{ value: "descriptions", label: t("Show feature descriptions in ScreenTips") }],
        disabled: t("Not available yet. ScreenTips always describe the command.")
      }
    ]
  };
}
function personalizeSection(context, controls, description) {
  return {
    id: "personalize",
    title: context.t("Personalize your copy of Microsoft Office"),
    ...description ? { description } : {},
    controls
  };
}
function optionsLabels(context) {
  let { t } = context;
  return {
    ok: t("OK"),
    cancel: t("Cancel"),
    reset: t("Reset all options"),
    categories: t("Categories"),
    close: t("Close")
  };
}

// src/form/color-input/live-color-leaves.ts
function isContainer(value) {
  if (Array.isArray(value))
    return true;
  if (typeof value != "object" || value === null)
    return false;
  let proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}
function childOf(value, key) {
  return isContainer(value) ? value[key] : void 0;
}
function hasChild(value, key) {
  return isContainer(value) && Object.hasOwn(value, key);
}
function diffLeaves(before, beforeHas, after, afterHas, path, out) {
  if (!(beforeHas === afterHas && Object.is(before, after))) {
    if (before === void 0 && isContainer(after)) {
      out.created.push(path);
      for (let key of Object.keys(after))
        diffLeaves(void 0, false, childOf(after, key), true, [...path, key], out);
      return;
    }
    if (isContainer(before) && isContainer(after) && Array.isArray(before) === Array.isArray(after)) {
      let keys = /* @__PURE__ */ new Set([...Object.keys(before), ...Object.keys(after)]);
      for (let key of keys)
        diffLeaves(
          childOf(before, key),
          hasChild(before, key),
          childOf(after, key),
          hasChild(after, key),
          [...path, key],
          out
        );
      return;
    }
    out.changed.push(path);
  }
}
var isAncestor = (ancestor, path) => ancestor.every((segment, index) => path[index] === segment);
function recordLiveColorLeaves(leaves, value, patch) {
  let diff = { changed: [], created: [] };
  for (let [key, next] of Object.entries(patch))
    diffLeaves(childOf(value, key), hasChild(value, key), next, true, [key], diff);
  for (let path of diff.created) {
    let id = `created:${JSON.stringify(path)}`;
    leaves.has(id) || leaves.set(id, { path, present: false, value: void 0, created: true });
  }
  for (let path of diff.changed) {
    if ([...leaves.values()].some(
      (leaf) => !leaf.created && isAncestor(leaf.path, path)
    ))
      continue;
    let holder = value;
    for (let segment of path.slice(0, -1))
      holder = childOf(holder, segment);
    let last = path[path.length - 1];
    leaves.set(JSON.stringify(path), {
      path,
      present: hasChild(holder, last),
      value: childOf(holder, last)
    });
  }
}
function writeLeaf(container, path, leaf) {
  let [head, ...rest] = path, copy = Array.isArray(container) ? [...container] : { ...isContainer(container) ? container : {} }, record = copy;
  return rest.length > 0 ? record[head] = writeLeaf(record[head], rest, leaf) : leaf.present ? record[head] = leaf.value : Array.isArray(copy) ? record[head] = void 0 : delete record[head], copy;
}
function isEmptyContainer(value) {
  return isContainer(value) && Object.keys(value).length === 0;
}
function liveColorRevertPatch(value, leaves) {
  let patch = {}, entry = (head) => Object.hasOwn(patch, head) ? patch[head] : childOf(value, head), all = [...leaves];
  for (let leaf of all.filter((candidate) => !candidate.created)) {
    let [head, ...rest] = leaf.path;
    head !== void 0 && (patch[head] = rest.length === 0 ? leaf.present ? leaf.value : void 0 : writeLeaf(entry(head), rest, leaf));
  }
  let created = all.filter((candidate) => candidate.created).sort((left, right) => right.path.length - left.path.length);
  for (let leaf of created) {
    let [head, ...rest] = leaf.path;
    if (head === void 0)
      continue;
    let held = entry(head);
    for (let segment of rest)
      held = childOf(held, segment);
    isEmptyContainer(held) && (patch[head] = rest.length === 0 ? void 0 : writeLeaf(entry(head), rest, leaf));
  }
  return patch;
}

// src/form/color-input/live-color-input.ts
function normalizeColor(color) {
  return color.trim().toLowerCase();
}
function createLiveColorInput(options) {
  let drag, carriedOn = (source) => drag && drag.key === source.key && (source.value === drag.last || drag.colors.has(normalizeColor(source.color))) ? drag : void 0, leave = (source) => {
    let stale = drag;
    if (drag = void 0, !stale || source && stale.key === source.key)
      return false;
    let now = stale.leaves.size > 0 ? options.lookup(stale.key) : void 0;
    return now !== void 0 && options.preview(liveColorRevertPatch(now, stale.leaves.values()), stale.key), true;
  }, settle = (hex, picked) => {
    let source = options.read(), current = source ? carriedOn(source) : void 0;
    if (!current && (leave(source) || !picked) || !source)
      return;
    drag = void 0;
    let base = source.value;
    if (current && current.leaves.size > 0) {
      let revert = liveColorRevertPatch(source.value, current.leaves.values());
      options.preview(revert, current.key), base = { ...source.value, ...revert };
    }
    let start = current ? current.start : source.color, moved = normalizeColor(hex) !== normalizeColor(start);
    (moved || picked) && options.remember(hex);
    let patch = moved ? options.patch(base, hex) : void 0;
    patch && options.commit(patch, source.key, hex);
  };
  return {
    input(hex) {
      let source = options.read(), current = source ? carriedOn(source) : void 0;
      if (current || leave(source), !source)
        return;
      current ??= {
        key: source.key,
        start: source.color,
        colors: /* @__PURE__ */ new Set([normalizeColor(source.color)]),
        leaves: /* @__PURE__ */ new Map(),
        last: source.value
      }, drag = current, current.last = source.value, current.colors.add(normalizeColor(hex));
      let patch = options.patch(source.value, hex);
      patch && (recordLiveColorLeaves(current.leaves, source.value, patch), options.preview(patch, current.key));
    },
    change: (hex) => settle(hex, true),
    blur(hex) {
      drag && settle(hex, false);
    }
  };
}
function handleLiveColorEvent(control, event) {
  let target = event.target, hex = typeof target?.value == "string" ? target.value.trim() : "";
  hex && (event.type === "input" ? control.input(hex) : event.type === "change" ? control.change(hex) : event.type === "blur" && control.blur(hex));
}

// src/fonts/availability.ts
function browserFontSource() {
  return typeof document > "u" ? void 0 : document.fonts;
}
function isFontFamilyAvailable(family, source = browserFontSource()) {
  if (!source)
    return false;
  try {
    let escaped = family.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
    return source.check(`12px "${escaped}"`);
  } catch {
    return false;
  }
}
async function scanAvailableFontFamilies(families, source = browserFontSource()) {
  if (!source)
    return /* @__PURE__ */ new Set();
  try {
    return await source.ready, new Set(families.filter((family) => isFontFamilyAvailable(family, source)));
  } catch {
    return /* @__PURE__ */ new Set();
  }
}

// src/fonts/custom-fonts.ts
var CUSTOM_FONT_EXTENSIONS = [".ttf", ".otf", ".woff", ".woff2"], CUSTOM_FONT_ACCEPT = [
  ...CUSTOM_FONT_EXTENSIONS,
  "font/ttf",
  "font/otf",
  "font/woff",
  "font/woff2"
].join(","), WEIGHT_SUFFIXES = [
  [/thin|hairline/iu, "100"],
  [/extralight|ultralight/iu, "200"],
  [/light/iu, "300"],
  [/medium/iu, "500"],
  [/semibold|demibold/iu, "600"],
  [/extrabold|ultrabold/iu, "800"],
  [/black|heavy/iu, "900"],
  [/bold/iu, "700"]
], STYLE_TOKENS = [
  "extralight",
  "ultralight",
  "extrabold",
  "ultrabold",
  "semibold",
  "demibold",
  "hairline",
  "oblique",
  "regular",
  "italic",
  "medium",
  "normal",
  "light",
  "black",
  "heavy",
  "bold",
  "book",
  "thin"
];
function stripTrailingSeparators(value) {
  let end = value.length;
  for (; end > 0; ) {
    let ch = value[end - 1];
    if (ch !== "-" && ch !== "_" && !/\s/u.test(ch))
      break;
    end -= 1;
  }
  return value.slice(0, end);
}
function stripTrailingStyleToken(value) {
  for (let token of STYLE_TOKENS)
    if (value.length >= token.length && value.slice(value.length - token.length).toLowerCase() === token)
      return value.slice(0, value.length - token.length);
  return value;
}
function deriveCustomFontDescriptor(fileName) {
  let stem = fileName.replace(/\.[^.]+$/u, ""), italic = /(?:italic|oblique)(?![a-z])/iu.test(stem), weight = "400";
  for (let [pattern, value] of WEIGHT_SUFFIXES)
    if (pattern.test(stem)) {
      weight = value;
      break;
    }
  let family = stem, previous;
  do
    previous = family, family = stripTrailingStyleToken(stripTrailingSeparators(family));
  while (family !== previous);
  return family = family.replace(/[-_]+/gu, " ").replace(/\s+/gu, " ").trim(), { family, weight, style: italic ? "italic" : "normal" };
}
async function registerCustomFont(file, target) {
  let fontSet = target ?? (typeof document > "u" ? void 0 : document.fonts);
  if (!fontSet || typeof FontFace > "u")
    return null;
  let descriptor = deriveCustomFontDescriptor(file.name);
  if (!descriptor.family)
    return null;
  let face = await loadFontFace(descriptor.family, await file.arrayBuffer(), {
    weight: descriptor.weight,
    style: descriptor.style
  });
  return face ? (fontSet.add(face), announceFontSetChange(fontSet), {
    family: descriptor.family,
    descriptor,
    dispose: () => {
      fontSet.delete(face) && announceFontSetChange(fontSet);
    }
  }) : null;
}
function createFontFaceScope(target) {
  let registrations = /* @__PURE__ */ new Set(), disposed = false;
  return {
    async register(file) {
      if (disposed) return null;
      let registration = await registerCustomFont(file, target);
      return registration ? disposed ? (registration.dispose(), null) : (registrations.add(registration), registration) : null;
    },
    dispose() {
      if (!disposed) {
        disposed = true;
        for (let registration of registrations) registration.dispose();
        registrations.clear();
      }
    }
  };
}

// src/controls.ts
var CHROME_DEFINERS = [
  defineIcon,
  defineButton,
  defineCheckbox,
  defineSwitch,
  defineSelect,
  defineRibbonGroup,
  defineRibbonStack,
  defineMenuItem,
  defineMenuSeparator,
  defineMenuButton,
  defineContextMenu,
  defineCommandSearch,
  defineToolbar,
  defineDialog,
  defineStatusBar,
  defineStatusItem,
  defineZoomSlider,
  defineTabStrip,
  defineTaskPane,
  defineFormatSection,
  defineOptionsDialog,
  defineAccount,
  defineRibbon,
  defineRibbonActions,
  defineFindBar,
  defineRuler,
  defineBackstage,
  definePrintPreview,
  defineRadio,
  defineSearchField,
  defineRibbonToggle,
  defineDialogFooter,
  defineToasts,
  defineReadOnlyBanner,
  defineSignatureStatus,
  defineMessageBar,
  definePasteOptions,
  defineTitleBar,
  defineRibbonSection,
  defineGallery,
  defineCommentsPane,
  defineSymbolPicker,
  defineColorGrid,
  defineColorCustom,
  defineChartPicker,
  defineProgressDialog,
  defineMessageDialog,
  defineShareDialog,
  defineCloudFiles,
  defineOpenPlaces,
  defineConnectedServices
];
function withChartEditing(chrome) {
  return [...chrome, defineChartFormatPane, defineChartDataSheet];
}
var CONTROL_DEFINERS = /* @__PURE__ */ withChartEditing(CHROME_DEFINERS);
function registerControls(registry) {
  for (let define of CHROME_DEFINERS) define(registry);
}

export { CONTROL_DEFINERS, CUSTOM_FONT_ACCEPT, CUSTOM_FONT_EXTENSIONS, DEFAULT_CLOUD_FILES_LABELS, DEFAULT_CONNECTED_SERVICES_LABELS, DEFAULT_OFFICE_PROFILE, DEFAULT_OPEN_PLACES_LABELS, DEVICE_PLACE, OFFICE_AVATAR_SWATCHES, OFFICE_COLOR_SWATCHES, OFFICE_COLOR_SWATCH_HEXES, OFFICE_PROFILE_STORAGE_KEY, OFFICE_SYMBOLS, OFFICE_TITLE_BAR_SEARCH_LIMIT, OFFICE_TOAST_VISIBLE_LIMIT, OfficeUiCloudFiles, OfficeUiConnectedServices, OfficeUiFormatSection, OfficeUiOpenPlaces, OfficeUiShareDialog, OfficeUiSignatureStatus, SAVE_PROGRESS_TEXT, SHARE_DIALOG_LABELS, SHARE_DIALOG_LOCALES, assignKeyTips, attachKeyTips, attachRibbonGroupOverflow, clampOptionNumber, clearOfficeProfile, createFontFaceScope, createLiveColorInput, createRibbonOverflow, defineAccount, defineBackstage, defineButton, defineCloudFiles, defineColorCustom, defineColorGrid, defineCommandSearch, defineConnectedServices, defineContextMenu, defineFindBar, defineFormatSection, defineIcon, defineMenuSeparator, defineMessageBar, defineOpenPlaces, defineOptionsDialog, definePasteOptions, definePrintPreview, defineProgressDialog, defineReadOnlyBanner, defineRibbon, defineRibbonActions, defineRibbonGroup, defineRibbonSection, defineRibbonStack, defineRibbonToggle, defineRuler, defineSearchField, defineSelect, defineShareDialog, defineSignatureStatus, defineStatusBar, defineStatusItem, defineSymbolPicker, defineTabStrip, defineTitleBar, defineToasts, defineToolbar, defineZoomSlider, deriveCustomFontDescriptor, fitRibbonGroups, handleLiveColorEvent, isFontFamilyAvailable, liveColorRevertPatch, optionText, optionsLabels, personalizeSection, pickOfficeSymbol, profileInitials, readOfficeProfile, recordLiveColorLeaves, registerControls, registerCustomFont, rulerDivisions, runKeyTips, sanitizeOfficeProfile, saveProgressLabel, saveProgressStepChanged, scanAvailableFontFamilies, shareDialogLabels, unavailableCategory, unavailableControl, userInterfaceSection, wireTabDrag, writeOfficeProfile, zoomFitName };
