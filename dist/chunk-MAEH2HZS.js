import { OfficeElement, valueOn, flag, present } from './chunk-RC3W3CDI.js';
import { html } from 'lit';

var OfficeUiCheckable = class extends OfficeElement {
  static formAssociated = true;
  static properties = {
    checked: flag,
    disabled: flag,
    value: valueOn
  };
  internals;
  defaultChecked = false;
  constructor() {
    super(), this.checked = false, this.disabled = false, this.value = "on";
    try {
      this.internals = this.attachInternals();
    } catch {
      this.internals = void 0;
    }
    this.addEventListener("click", (event) => {
      present(this.disabled) ? event.preventDefault() : this.toggle();
    }), this.addEventListener("keydown", (event) => {
      !(event.key === " " || this.semantics === "switch" && event.key === "Enter") || present(this.disabled) || (event.preventDefault(), this.toggle());
    });
  }
  connectedCallback() {
    this.defaultChecked = present(this.checked), super.connectedCallback();
  }
  formResetCallback() {
    this.checked = this.defaultChecked;
  }
  formDisabledCallback(disabled) {
    this.disabled = disabled;
  }
  toggle() {
    this.checked = !present(this.checked), this.dispatchEvent(new Event("input", { bubbles: true, composed: true })), this.dispatchEvent(new Event("change", { bubbles: true, composed: true }));
  }
  /** The host carries the semantics: role, state, tab stop and form value. */
  willUpdate() {
    let checked = present(this.checked), disabled = present(this.disabled);
    this.setAttribute("role", this.semantics), this.setAttribute("aria-checked", String(checked)), this.setAttribute("aria-disabled", String(disabled)), this.setAttribute("tabindex", disabled ? "-1" : "0"), this.internals?.setFormValue?.(checked && !disabled ? this.value : null);
  }
  /** The tick, shown through CSS when `checked`. */
  renderCheck() {
    return html`<svg
			viewBox="0 0 16 16"
			fill="none"
			stroke="currentColor"
			stroke-width="2"
			stroke-linecap="round"
			stroke-linejoin="round"
			aria-hidden="true"
		>
			<path d="m3 8 3.2 3.2L13 4.5"></path>
		</svg>`;
  }
};

export { OfficeUiCheckable };
