import { glyph } from './chunk-LC3J4FK3.js';
import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import { html } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import { repeat } from 'lit/directives/repeat.js';

// raw-css:src/dialog/dialog-footer.css?raw
var dialog_footer_default = `:host {
	display: block;
	flex: 1 1 auto;
	min-width: 0;
}
:host([hidden]) {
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
.footer {
	box-sizing: border-box;
	display: flex;
	flex-wrap: wrap;
	justify-content: flex-end;
	gap: var(--office-space-2);
}
button {
	box-sizing: border-box;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: var(--office-space-1-5);
	min-width: var(--office-control-height);
	min-height: var(--office-control-height-lg);
	padding: var(--office-space-1-5) var(--office-space-3-5);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: 500 var(--office-font-size)/1.2 var(--office-font);
	cursor: pointer;
	touch-action: manipulation;
}
button:hover:not(:disabled) {
	background: var(--office-selected);
}
button.primary {
	border-color: var(--office-accent);
	background: var(--office-accent);
	color: var(--office-accent-foreground);
}
button.primary:hover:not(:disabled) {
	opacity: 0.9;
	background: var(--office-accent);
}
button.warning {
	border-color: var(--office-warning);
	background: var(--office-warning);
	color: var(--office-warning-foreground);
}
button.warning:hover:not(:disabled) {
	opacity: 0.9;
	background: var(--office-warning);
}
button.danger {
	border-color: var(--office-danger);
	background: var(--office-danger);
	color: var(--office-danger-foreground);
}
button.danger:hover:not(:disabled) {
	opacity: 0.9;
	background: var(--office-danger);
}
button.start {
	margin-right: auto;
}
button.busy::before {
	content: '';
	width: var(--office-icon-size-sm);
	height: var(--office-icon-size-sm);
	border: var(--office-border-width-thick) solid currentColor;
	border-right-color: transparent;
	border-radius: 50%;
	animation: office-footer-spin var(--office-duration-spin) linear infinite;
}
@keyframes office-footer-spin {
	to {
		transform: rotate(360deg);
	}
}
@media (prefers-reduced-motion: reduce) {
	button.busy::before {
		animation: none;
	}
}
button:disabled {
	cursor: not-allowed;
	opacity: 0.55;
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
@media (pointer: coarse), (max-width: 767px) {
	button {
		min-width: var(--office-target-size-touch);
		min-height: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	button,
	button.primary,
	button.warning,
	button.danger {
		border-color: ButtonText;
		background: ButtonFace;
		color: ButtonText;
	}
	button:hover:not(:disabled) {
		forced-color-adjust: none;
		background: Highlight;
		color: HighlightText;
	}
	button.primary {
		border-width: var(--office-border-width-thick);
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/dialog/dialog-footer.ts
var OfficeUiDialogFooter = class extends OfficeElement {
  static requestEvent = "office-dialog-footer-request";
  static testIdPrefix = "office-dialog-footer";
  static styles = controlStyles(dialog_footer_default);
  // A product subclass overrides `state` with its own accessor, so Lit is not told about it: its
  // first update would read the property before the subclass's fields exist.
  model = { actions: [] };
  get state() {
    return this.model;
  }
  set state(value) {
    this.model = value, this.requestUpdate("state");
  }
  /** Move keyboard focus to an action, for example the primary one when a dialog opens. */
  focusAction(id) {
    this.renderRoot.querySelector(`button[data-action="${id}"]`)?.focus();
  }
  classes(action) {
    return [
      action.variant === "secondary" ? "" : action.variant ?? "",
      action.align === "start" ? "start" : "",
      action.busy ? "busy" : ""
    ].filter(Boolean).join(" ");
  }
  render() {
    let { requestEvent } = this.constructor;
    return html`
			<div class="footer" part="footer">
				${repeat(
      this.model.actions,
      (action) => action.id,
      (action) => html`<button
							type="button"
							class=${this.classes(action)}
							data-action=${action.id}
							data-testid=${ifDefined(action.testId)}
							title=${ifDefined(action.title)}
							aria-busy=${ifDefined(action.busy ? "true" : void 0)}
							?disabled=${action.disabled === true || action.busy === true}
							@click=${() => this.fire(requestEvent, { id: action.id })}
							>${action.icon ? glyph(action.icon, "icon") : ""}${action.label}</button
						>`
    )}
			</div>
		`;
  }
}, defineDialogFooter = definer("office-ui-dialog-footer", () => OfficeUiDialogFooter);

export { defineDialogFooter };
