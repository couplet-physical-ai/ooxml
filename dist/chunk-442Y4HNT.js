import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import { html } from 'lit';

// raw-css:src/presence/presence.css?raw
var presence_default = `:host {
	display: inline-flex;
	align-items: center;
}
ul {
	display: flex;
	margin: 0;
	padding: 0;
	list-style: none;
}
li {
	margin-inline-start: calc(-1 * var(--office-space-1-5));
}
li:first-child {
	margin-inline-start: 0;
}
button,
.more {
	box-sizing: border-box;
	display: inline-grid;
	place-items: center;
	width: var(--office-target-size);
	height: var(--office-target-size);
	padding: 0;
	border-radius: 50%;
	border: var(--office-border-width-thick) solid var(--office-avatar-color);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: 600 var(--office-font-size-xs) var(--office-font);
	cursor: pointer;
}
.more {
	cursor: default;
	border-color: var(--office-border);
}
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: calc(var(--office-focus-offset) / 2);
	z-index: 1;
}
button[data-status='idle'] {
	opacity: 0.7;
}
button[data-status='away'] {
	opacity: 0.45;
	border-style: dashed;
}
@media (forced-colors: active) {
	button,
	.more {
		border-color: CanvasText;
		background: Canvas;
		color: CanvasText;
	}
	button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/presence/presence.ts
function participantsFromAwareness(states, selfId) {
  let out = [];
  for (let state of states) {
    let user = state?.user, id = String(user?.id ?? state?.clientId ?? "");
    !id || !user?.name || out.push({
      id,
      name: user.name,
      ...user.color ? { color: user.color } : {},
      ...user.status ? { status: user.status } : {},
      ...id === selfId || user.self ? { self: true } : {}
    });
  }
  return out;
}
var initialsOf = (name) => {
  let parts = name.trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return "?";
  let first = [...parts[0] ?? ""][0] ?? "?", last = parts.length > 1 ? [...parts[parts.length - 1] ?? ""][0] ?? "" : "";
  return (first + last).toUpperCase();
}, OfficeUiPresence = class extends OfficeElement {
  static styles = controlStyles(presence_default);
  static properties = {
    // `participants` keeps the local user first, so it has an accessor.
    max: { type: String },
    label: { type: String }
  };
  people = [];
  constructor() {
    super(), this.max = null, this.label = null;
  }
  get participants() {
    return this.people;
  }
  set participants(next) {
    this.people = [...next].sort((a, b) => +!!b.self - +!!a.self), this.requestUpdate("participants");
  }
  get visible() {
    let n = Number(this.max ?? 4);
    return Number.isFinite(n) && n >= 1 ? Math.floor(n) : 4;
  }
  willUpdate() {
    this.setAttribute("role", "group"), this.setAttribute("aria-label", this.label ?? `${this.people.length} collaborators`);
  }
  person(person) {
    let status = person.status && person.status !== "active" ? `, ${person.status}` : "";
    return html`<li>
			<button
				type="button"
				data-id=${person.id}
				data-status=${person.status ?? "active"}
				style=${person.color ? `--office-avatar-color:${person.color}` : ""}
				aria-label="${person.name}${person.self ? " (you)" : ""}${status}"
				title=${person.name}
				@click=${() => this.fire("office-presence-select", { id: person.id })}
				>${initialsOf(person.name)}</button
			>
		</li>`;
  }
  render() {
    let shown = this.people.slice(0, this.visible), hidden = this.people.length - shown.length, names = this.people.slice(shown.length).map((p) => p.name).join(", ");
    return html`<ul role="list">
			${shown.map((person) => this.person(person))}
			${hidden > 0 ? html`<li>
							<span class="more" title=${names} aria-label="${hidden} more: ${names}"
								>+${hidden}</span
							>
						</li>` : ""}
		</ul>`;
  }
}, definePresence = definer("office-ui-presence", () => OfficeUiPresence);

export { OfficeUiPresence, definePresence, initialsOf, participantsFromAwareness };
