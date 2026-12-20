import { placePopupAt } from './chunk-7X42NJZ3.js';
import { parseSvgPreview } from './chunk-WC5W64BE.js';
import { createIconSvg, paintIcon } from './chunk-BLDJNF5J.js';
import { withTokens, OfficeElement, controlStyles, present, definer } from './chunk-RC3W3CDI.js';
import { html, render, nothing } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import { repeat } from 'lit/directives/repeat.js';
import { unsafeStatic, html as html$1 } from 'lit/static-html.js';

// raw-css:src/ribbon/gallery-host.css?raw
var gallery_host_default = `:host {
	display: inline-flex;
	position: relative;
	flex: none;
}
`;

// raw-css:src/ribbon/gallery.css?raw
var gallery_default = `[data-office-gallery] {
	display: inline-flex;
	position: relative;
	flex: none;
	color: var(--office-foreground);
}
[data-office-gallery] .gallery-view {
	display: contents;
}
[data-office-gallery] button {
	box-sizing: border-box;
	font: inherit;
	color: inherit;
	cursor: pointer;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
}
[data-office-gallery] button:hover:not(:disabled) {
	background: var(--office-selected);
}
[data-office-gallery] button:disabled {
	opacity: 0.4;
	cursor: not-allowed;
}
[data-office-gallery] button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
[data-office-gallery] .trigger {
	display: inline-flex;
	align-items: center;
	gap: var(--office-space-1-5);
	min-height: var(--office-gallery-trigger-height);
	padding: 0 var(--office-space-1-5);
	font-size: var(--office-font-size-sm);
	white-space: nowrap;
}
[data-office-gallery]:not([mode='inline']) .trigger {
	border-color: transparent;
	background: transparent;
}
[data-office-gallery] .trigger svg {
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: currentColor;
	stroke-width: var(--office-icon-stroke);
	stroke-linecap: round;
	stroke-linejoin: round;
}
[data-office-gallery][mode='inline'] .trigger,
[data-office-gallery][chevron-only] .trigger {
	align-self: stretch;
	padding: 0 var(--office-space-1);
}
[data-office-gallery] .strip {
	display: flex;
	gap: var(--office-space-0);
	padding: var(--office-space-0);
	align-items: center;
}
[data-office-gallery] .tile {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	flex: none;
	padding: var(--office-space-0);
}
[data-office-gallery] .tile[aria-pressed='true'] {
	border: var(--office-border-width-thick) solid var(--office-accent);
	background: color-mix(in srgb, var(--office-accent) 15%, var(--office-background));
}
[data-office-gallery] .tile svg {
	max-width: 100%;
	max-height: 100%;
}
[data-office-gallery][mode='inline'] .strip {
	/* A ribbon that runs out of room shows fewer tiles before it folds a group (the rest stay
	   behind More), as Office does; unset, the strip keeps every tile. */
	max-width: var(--office-ribbon-strip-max, none);
	overflow-x: var(--office-ribbon-strip-overflow, visible);
	gap: 0;
	border: var(--office-border-width) solid var(--office-border);
	border-inline-end: 0;
	border-radius: var(--office-radius-sm) 0 0 var(--office-radius-sm);
	background: var(--office-gallery-strip-background);
}
/* A tile the capped strip clips (gallery-strip-fit.ts) is behind More, as in Office. */
[data-office-gallery][mode='inline'] .strip > .tile[data-strip-clipped] {
	visibility: hidden;
}
[data-office-gallery][mode='inline'] .trigger {
	border-radius: 0 var(--office-radius-sm) var(--office-radius-sm) 0;
	background: var(--office-gallery-strip-background);
}
[data-office-gallery] .trigger.command {
	border-color: transparent;
	background: transparent;
	justify-content: flex-start;
}
[data-office-gallery] .trigger.command:hover:not(:disabled) {
	border-color: var(--office-border);
	background: var(--office-selected);
}
[data-office-gallery] .trigger.command svg {
	color: var(--office-command-icon-color);
}
[data-office-gallery] .trigger.command-large {
	flex-direction: column;
	align-items: center;
	justify-content: flex-start;
	gap: var(--office-space-0);
	min-width: var(--office-gallery-command-min-width);
	max-width: var(--office-gallery-command-max-width);
	height: var(--office-gallery-command-height);
	padding: var(--office-space-1);
	font-size: var(--office-font-size-2xs);
	line-height: var(--office-line-height-tight);
	white-space: normal;
	text-align: center;
}
[data-office-gallery] .trigger.command-large svg {
	width: var(--office-gallery-command-icon);
	height: var(--office-gallery-command-icon);
}
[data-office-gallery] .popup {
	box-sizing: border-box;
	position: fixed;
	z-index: var(--office-z-popover);
	max-width: calc(100vw - var(--office-space-4));
	max-height: var(--office-gallery-popup-max-height);
	overflow: auto;
	padding: var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow-lg);
}
[data-office-gallery] .popup[hidden] {
	display: none;
}
[data-office-gallery] .grid {
	display: grid;
	gap: var(--office-space-1);
	width: max-content;
	max-width: 100%;
}
[data-office-gallery] .heading {
	margin: var(--office-space-1) 0 var(--office-space-1-5);
	font-size: var(--office-font-size-xs);
	font-weight: var(--office-font-weight-bold);
}
[data-office-gallery] .section + .section {
	margin-top: var(--office-space-2-5);
}
[data-office-gallery][mode='panel'] {
	display: block;
}
[data-office-gallery][mode='panel'] .grid {
	width: 100%;
}
[data-office-gallery][mode='panel']:not([compact]) .tile {
	flex-direction: column;
	gap: var(--office-space-1);
	width: 100% !important;
	height: auto !important;
	min-height: var(--office-target-size-touch);
	padding: var(--office-space-1);
}
/* A compact panel's tiles share its width, so a row of touch-size tiles never runs past a narrow
   pane; the preview keeps its size in the middle. */
[data-office-gallery][mode='panel'][compact] .tile {
	width: 100% !important;
	min-width: 0;
}
[data-office-gallery][mode='panel'] .tile-label {
	font-size: var(--office-font-size-xs);
}
[data-office-gallery][mode='panel'] .tile svg {
	width: var(--office-gallery-preview-width);
	height: var(--office-gallery-preview-height);
}
/* A labelled list (Borders): one entry per row, its preview beside its name. */
[data-office-gallery] .section.list .grid {
	gap: 0;
	width: auto;
	min-width: 12rem;
}
[data-office-gallery] .section.list .tile {
	justify-content: flex-start;
	gap: var(--office-space-2);
	width: 100%;
	padding: var(--office-space-0) var(--office-space-2);
	border-color: transparent;
	background: transparent;
	font-size: var(--office-font-size-sm);
	text-align: start;
	white-space: nowrap;
}
[data-office-gallery] .section.list .tile svg {
	flex: none;
	width: var(--office-gallery-preview-width);
	height: var(--office-gallery-preview-height);
}
/* The colour dialog behind a footer command (More Colors): opened by script, never seen itself. */
[data-office-gallery] .footer-color-input {
	position: absolute;
	inset-inline-start: 0;
	bottom: 0;
	width: 1px;
	height: 1px;
	padding: 0;
	border: 0;
	opacity: 0;
	pointer-events: none;
}
[data-office-gallery] .footer {
	display: flex;
	flex-direction: column;
	margin-top: var(--office-space-2);
	padding-top: var(--office-space-1);
	border-top: var(--office-border-width) solid var(--office-border);
}
[data-office-gallery] .footer-item,
[data-office-gallery] .tile-menu-item {
	display: block;
	padding: var(--office-space-1) var(--office-space-2);
	border-color: transparent;
	background: transparent;
	font-size: var(--office-font-size-sm);
	text-align: start;
	white-space: nowrap;
}
[data-office-gallery] .tile-menu {
	box-sizing: border-box;
	position: fixed;
	z-index: calc(var(--office-z-popover) + 1);
	display: flex;
	flex-direction: column;
	min-width: 12rem;
	padding: var(--office-space-1);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-popover);
	color: var(--office-popover-foreground);
	box-shadow: var(--office-shadow-lg);
}
@media (pointer: coarse), (max-width: 1023px) {
	[data-office-gallery] .trigger,
	[data-office-gallery] .tile {
		min-height: var(--office-target-size-touch);
		min-width: var(--office-target-size-touch);
	}
}
@media (forced-colors: active) {
	[data-office-gallery] button,
	[data-office-gallery] .popup {
		color: ButtonText;
		background: Canvas;
		border-color: ButtonText;
	}
	[data-office-gallery] button:disabled {
		color: GrayText;
		opacity: 1;
	}
	[data-office-gallery] button:focus-visible,
	[data-office-gallery] .tile[aria-pressed='true'] {
		outline: var(--office-focus-width) solid Highlight;
		border-color: Highlight;
	}
}
`;

// src/ribbon/gallery-styles.ts
var GALLERY_LIGHT_CSS = withTokens(gallery_default), injected = /* @__PURE__ */ new WeakSet();
function attachGalleryStyles(host) {
  let root = host.getRootNode();
  if (injected.has(root)) return;
  let doc = host.ownerDocument, Sheet = doc.defaultView?.CSSStyleSheet;
  if (Sheet && "adoptedStyleSheets" in root && "replaceSync" in Sheet.prototype)
    try {
      let sheet = new Sheet();
      sheet.replaceSync(GALLERY_LIGHT_CSS), root.adoptedStyleSheets = [...root.adoptedStyleSheets, sheet], injected.add(root);
      return;
    } catch {
    }
  let style = doc.createElement("style");
  style.dataset.officeGalleryStyles = "", style.textContent = GALLERY_LIGHT_CSS, (root.nodeType === 9 ? doc.head : root).append(style), injected.add(root);
}

// src/ribbon/gallery-strip-fit.ts
var STRIP_CLIPPED_ATTRIBUTE = "data-strip-clipped";
function markClippedTiles(strip) {
  let box = strip.getBoundingClientRect();
  for (let tile of strip.querySelectorAll(":scope > .tile")) {
    let rect = tile.getBoundingClientRect(), clipped = box.width > 0 && (rect.right > box.right + 0.5 || rect.left < box.left - 0.5);
    tile.toggleAttribute(STRIP_CLIPPED_ATTRIBUTE, clipped);
  }
}
var StripFit = class {
  #strip = null;
  #observer;
  observe(strip) {
    strip !== this.#strip && (this.disconnect(), this.#strip = strip, strip && typeof ResizeObserver == "function" && (this.#observer = new ResizeObserver(() => markClippedTiles(strip)), this.#observer.observe(strip))), strip && markClippedTiles(strip);
  }
  disconnect() {
    this.#observer?.disconnect(), this.#observer = void 0, this.#strip = null;
  }
};

// src/ribbon/gallery.ts
var OfficeUiGallery = class extends OfficeElement {
  static pickEvent = "office-gallery-pick";
  static previewEvent = "office-gallery-preview";
  static previewEndEvent = "office-gallery-preview-end";
  /** Hover time before the first preview shows, so sweeping across the strip does not flash. */
  static previewDelayMs = 120;
  /** Grace before a preview ends, so moving between tiles does not flash the original. */
  static previewEndDelayMs = 60;
  static triggerAttribute = "data-gallery";
  static popupAttribute = "data-gallery-popup";
  static itemAttribute = "data-gallery-item";
  static compactAttribute = null;
  static styles = controlStyles(gallery_host_default);
  /** `mode`, `chevron-only`, `icon` and `compact` are read from the attributes. */
  static get observedAttributes() {
    return [...super.observedAttributes, "mode", "chevron-only", "icon", "compact"];
  }
  model;
  locked = false;
  opened = false;
  previewing;
  previewStartTimer;
  previewEndTimer;
  menu;
  attributeChangedCallback(name, old, value) {
    super.attributeChangedCallback(name, old, value), name === "mode" && value === "panel" && this.close(), this.requestUpdate();
  }
  get state() {
    return this.model;
  }
  set state(value) {
    let next = value ?? void 0, json = next ? JSON.stringify(next) : "";
    this.stateJson === json && this.hasUpdated || (this.stateJson = json, this.model = next, this.pruneParsed(next), this.requestUpdate("state"));
  }
  stateJson = "";
  /** The parsed preview of each tile, kept while its markup is unchanged so Lit leaves it alone. */
  parsed = /* @__PURE__ */ new Map();
  parsedPreview(slot, item) {
    if (!item.preview) return null;
    let key = `${slot}::${item.id}`, cached = this.parsed.get(key);
    if (cached?.markup === item.preview) return cached.node;
    let node = parseSvgPreview(this.ownerDocument, item.preview);
    return this.parsed.set(key, { markup: item.preview, node }), node;
  }
  /** Forget previews of tiles the new state no longer has. */
  pruneParsed(state) {
    let keep = /* @__PURE__ */ new Set();
    for (let item of state?.inline ?? []) keep.add(`inline::${item.id}`);
    for (let section of state?.sections ?? [])
      for (let item of section.items) keep.add(`${section.title ?? ""}::${item.id}`);
    for (let key of this.parsed.keys()) keep.has(key) || this.parsed.delete(key);
  }
  get disabled() {
    return this.locked;
  }
  set disabled(value) {
    this.locked = present(value), this.requestUpdate("disabled");
  }
  get open() {
    return this.opened;
  }
  set open(value) {
    let next = present(value) && !this.unavailable() && this.getAttribute("mode") !== "panel";
    if (next !== this.opened && (this.opened = next, this.cleanup(), this.requestUpdate("open"), next && this.isConnected)) {
      let doc = this.ownerDocument;
      doc.addEventListener("pointerdown", this.onOutside, true), doc.addEventListener("keydown", this.onEscape), doc.defaultView?.addEventListener("resize", this.position), doc.addEventListener("scroll", this.position, true), this.position();
    }
  }
  close() {
    this.endPreview(true), this.closeMenu(), this.open = false;
  }
  /** Close the popup and menu but leave a running preview for the pick that follows to settle. */
  dismiss() {
    clearTimeout(this.previewStartTimer), this.previewStartTimer = void 0, this.closeMenu(), this.open = false;
  }
  // ---- Preview and context menu ---------------------------------------------------------
  canPreview() {
    return this.model?.preview === true && !this.model.command && !this.unavailable() && this.getAttribute("mode") !== "panel";
  }
  startPreview(itemId) {
    if (!this.canPreview() || this.menu || (clearTimeout(this.previewEndTimer), this.previewing === itemId)) return;
    clearTimeout(this.previewStartTimer);
    let show = () => {
      let state = this.model;
      !state || !this.canPreview() || (this.previewing = itemId, this.fire(this.constructor.previewEvent, {
        gallery: state.id,
        itemId
      }));
    }, statics = this.constructor;
    this.previewing !== void 0 ? show() : this.previewStartTimer = setTimeout(show, statics.previewDelayMs);
  }
  endPreview(immediate = false) {
    if (clearTimeout(this.previewStartTimer), this.previewStartTimer = void 0, clearTimeout(this.previewEndTimer), this.previewEndTimer = void 0, this.previewing === void 0) return;
    let end = () => {
      this.previewEndTimer = void 0;
      let state = this.model;
      this.previewing !== void 0 && (this.previewing = void 0, this.fire(this.constructor.previewEndEvent, {
        gallery: state?.id ?? ""
      }));
    }, statics = this.constructor;
    immediate ? end() : this.previewEndTimer = setTimeout(end, statics.previewEndDelayMs);
  }
  findItem(itemId) {
    for (let section of this.model?.sections ?? []) {
      let found = section.items.find((item) => item.id === itemId);
      if (found) return found;
    }
    return this.model?.inline?.find((item) => item.id === itemId);
  }
  openMenu(itemId, x, y) {
    this.unavailable() || !this.findItem(itemId)?.actions?.length || (this.endPreview(true), this.menu = { itemId, x, y }, this.ownerDocument.addEventListener("pointerdown", this.onMenuOutside, true), this.requestUpdate());
  }
  closeMenu() {
    this.menu && (this.menu = void 0, this.ownerDocument.removeEventListener("pointerdown", this.onMenuOutside, true), this.requestUpdate());
  }
  onMenuOutside = (event) => {
    event.composedPath().some((node) => node.classList?.contains("tile-menu")) || this.closeMenu();
  };
  onTileContextMenu(event, itemId) {
    this.findItem(itemId)?.actions?.length && (event.preventDefault(), event.stopPropagation(), this.openMenu(itemId, event.clientX, event.clientY));
  }
  onMenuKey(event) {
    let items = Array.from(
      event.currentTarget.querySelectorAll("button")
    ), index = items.indexOf(event.target);
    if (event.key === "Escape") {
      event.preventDefault(), event.stopPropagation();
      let itemId = this.menu?.itemId;
      this.closeMenu();
      let statics = this.constructor;
      this.querySelector(`[${statics.itemAttribute}="${itemId}"]`)?.focus();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault(), event.stopPropagation();
      let step = event.key === "ArrowDown" ? 1 : -1;
      items[(index + step + items.length) % items.length]?.focus();
    } else event.key === "Tab" && this.closeMenu();
  }
  menuTemplate() {
    let menu = this.menu, item = menu ? this.findItem(menu.itemId) : void 0;
    return !menu || !item?.actions?.length ? "" : html`<div
			class="tile-menu"
			role="menu"
			aria-label=${item.label}
			style="left:${menu.x}px;top:${menu.y}px"
			@keydown=${this.onMenuKey}
		>
			${item.actions.map(
      (action) => html`<button
						type="button"
						role="menuitem"
						class="tile-menu-item"
						data-gallery-action=${action.id}
						@click=${() => this.pick(menu.itemId, action.id)}
						>${action.label}</button
					>`
    )}
		</div>`;
  }
  get trigger() {
    return this.ensureRendered(), this.querySelector(".trigger");
  }
  /** The open popup; while closed it is not in the DOM, so this is a detached hidden placeholder. */
  get popup() {
    this.ensureRendered();
    let open = this.querySelector(".popup");
    if (open) return open;
    let attribute = this.constructor.popupAttribute, id = this.state?.id;
    return id === void 0 ? this.closedPopup.removeAttribute(attribute) : this.closedPopup.setAttribute(attribute, id), this.closedPopup;
  }
  closedPopup = Object.assign(this.ownerDocument.createElement("div"), {
    className: "popup",
    hidden: true
  });
  /** The trigger glyph: `command.icon` for a command, else the `icon` attribute. */
  triggerIcon() {
    let name = this.model?.command?.icon ?? this.getAttribute("icon");
    if (!name) return null;
    let svg = this.iconNode ??= createIconSvg(this.ownerDocument);
    return paintIcon(svg, name) ? svg : null;
  }
  iconNode;
  emptyIcon;
  stripFit = new StripFit();
  connectedCallback() {
    this.setAttribute("data-office-gallery", ""), attachGalleryStyles(this), super.connectedCallback(), this.markHost();
  }
  /** Host attributes (never written before the element is connected). */
  markHost() {
    this.isConnected && (this.toggleAttribute("data-command", !!this.model?.command), this.toggleAttribute("data-command-large", !!this.model?.command?.large));
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.stripFit.disconnect(), this.close(), this.cleanup(), clearTimeout(this.previewStartTimer), clearTimeout(this.previewEndTimer);
  }
  unavailable() {
    let state = this.model;
    return this.locked || !state || state.disabled === true || !state.sections.some((section) => section.items.length > 0);
  }
  pick(itemId, action) {
    let state = this.model;
    this.unavailable() || !state || !(state.sections.some((section) => section.items.some((item) => item.id === itemId)) || state.footer?.some((entry) => entry.id === itemId)) || (this.dismiss(), this.getAttribute("mode") !== "panel" && this.trigger.focus(), this.fire(
      this.constructor.pickEvent,
      action === void 0 ? { gallery: state.id, itemId } : { gallery: state.id, itemId, action }
    ), this.endPreview(true));
  }
  onTrigger() {
    if (this.model?.command) {
      this.pick(this.model.sections[0]?.items[0]?.id ?? "");
      return;
    }
    this.open = !this.open;
  }
  onKey(event) {
    let panel = this.getAttribute("mode") === "panel";
    if (panel || this.open) {
      let tile = event.target.closest(".tile"), section = tile?.closest(".section"), items = Array.from(
        (panel ? section : this.popup)?.querySelectorAll(
          ".tile:not(:disabled)"
        ) ?? []
      ), index = tile ? items.indexOf(tile) : -1, columns = this.model?.sections[Array.from(this.querySelectorAll(".section")).indexOf(section)]?.columns ?? 1, delta = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: columns, ArrowUp: -columns }[event.key], next = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : delta === void 0 ? -1 : (index + delta + items.length) % items.length;
      if (index >= 0 && next >= 0) {
        event.preventDefault(), event.stopPropagation(), items[next]?.focus(), panel && !this.hasAttribute("compact") && items[next]?.click();
        return;
      }
      if (panel) return;
    }
    let trigger = this.trigger;
    event.key === "Escape" && this.open && (event.stopPropagation(), event.preventDefault(), this.close(), trigger.focus()), event.key === "ArrowDown" && event.target === trigger && (event.stopPropagation(), event.preventDefault(), this.open = true, this.popup.querySelector("button:not(:disabled)")?.focus()), (event.key === "Enter" || event.key === " ") && event.stopPropagation();
  }
  /** The Menu key and Shift+F10 open a tile's context menu where the tile is. */
  onTileKey(event, itemId) {
    if (event.key !== "ContextMenu" && !(event.key === "F10" && event.shiftKey) || !this.findItem(itemId)?.actions?.length) return;
    event.preventDefault(), event.stopPropagation();
    let box = event.currentTarget.getBoundingClientRect();
    this.openMenu(itemId, box.left, box.bottom);
  }
  onOutside = (event) => {
    event.composedPath().includes(this) || this.close();
  };
  onEscape = (event) => {
    event.key === "Escape" && (event.stopPropagation(), this.close(), this.trigger.focus());
  };
  position = () => {
    let window = this.ownerDocument.defaultView, popup = this.querySelector(".popup");
    if (!window || !popup) return;
    let placement = placePopupAt(popup, this.trigger.getBoundingClientRect());
    if (!placement) return;
    let { left, top } = placement, placed = popup.getBoundingClientRect();
    placed.width > 0 && (placed.left !== left || placed.top !== top) && (popup.style.left = `${2 * left - placed.left}px`, popup.style.top = `${2 * top - placed.top}px`);
  };
  cleanup() {
    let doc = this.ownerDocument;
    doc.removeEventListener("pointerdown", this.onOutside, true), doc.removeEventListener("keydown", this.onEscape), doc.defaultView?.removeEventListener("resize", this.position), doc.removeEventListener("scroll", this.position, true);
  }
  // ---- Light-DOM template ---------------------------------------------------------------
  tile(slot, item, width, height, disabled, listed = false) {
    let { itemAttribute, compactAttribute } = this.constructor, preview = this.parsedPreview(slot, item);
    return html$1`<button
			type="button"
			class="tile"
			${unsafeStatic(compactAttribute ?? "")}
			${unsafeStatic(itemAttribute)}=${item.id}
			?disabled=${disabled}
			aria-pressed=${String(item.applied === true)}
			aria-label=${item.label}
			title=${item.title ?? item.label}
			style=${listed ? `--office-gallery-preview-width:${width}px;--office-gallery-preview-height:${height}px` : `width:${width + 6}px;height:${height + 6}px;--office-gallery-preview-width:${width}px;--office-gallery-preview-height:${height}px`}
			@click=${() => this.pick(item.id)}
			@pointerenter=${(event) => {
      event.pointerType !== "touch" && this.startPreview(item.id);
    }}
			@pointerleave=${() => this.endPreview()}
			@focus=${(event) => {
      event.currentTarget.matches(":focus-visible") && this.startPreview(item.id);
    }}
			@blur=${() => this.endPreview()}
			@contextmenu=${(event) => this.onTileContextMenu(event, item.id)}
			@keydown=${(event) => this.onTileKey(event, item.id)}
		>${preview}${listed || this.getAttribute("mode") === "panel" && !this.hasAttribute("compact") ? html`<span class="tile-label">${item.label}</span>` : ""}</button>`;
  }
  lightTemplate() {
    let statics = this.constructor, state = this.model, disabled = this.unavailable(), title = state?.label ?? "";
    if (this.getAttribute("mode") === "panel")
      return html`<div class="gallery-panel" role="group" aria-label=${title} @keydown=${this.onKey}
				>${(state?.sections ?? []).map((section) => this.section(section, disabled))}</div
			>`;
    let inline = this.getAttribute("mode") === "inline" && !this.hasAttribute("chevron-only"), chevronOnly = this.hasAttribute("chevron-only"), command = state?.command, first = state?.sections[0], inlineItems = state?.inline ?? first?.items ?? [], triggerTitle = command ? command.hint ?? title : inline ? state?.moreLabel ?? `More ${title}` : title, icon = this.triggerIcon() ?? (this.emptyIcon ??= createIconSvg(this.ownerDocument)), trigger = html$1`<button
			type="button"
			class="trigger${command ? " command" : ""}${command?.large ? " command-large" : ""}"
			${unsafeStatic(statics.compactAttribute ?? "")}
			${unsafeStatic(statics.triggerAttribute)}=${ifDefined(state?.id)}
			title=${disabled ? state?.disabledReason ?? triggerTitle : triggerTitle}
			aria-label=${command ? title : triggerTitle}
			aria-description=${ifDefined(disabled ? state?.disabledReason : void 0)}
			aria-pressed=${ifDefined(command?.pressed)}
			aria-haspopup=${ifDefined(command ? void 0 : "dialog")}
			aria-expanded=${ifDefined(command || !state ? void 0 : String(this.opened))}
			?disabled=${!state || disabled}
			@click=${this.onTrigger}
		>${command || !inline && !chevronOnly ? html`${icon}<span>${title}</span>` : ""}${command ? "" : html`<span aria-hidden="true">⌄</span>`}</button>`, popup = html$1`<div
			class="popup"
			role="dialog"
			aria-label=${title}
			${unsafeStatic(statics.popupAttribute)}=${ifDefined(state?.id)}
		>${(state?.sections ?? []).map((section) => this.section(section, disabled))}${this.footer(disabled)}</div>`;
    return html`<span class="gallery-view" @keydown=${this.onKey}>
			<div class="strip" ?hidden=${!inline} style=${inline ? "" : "display:none"}>
				${inline ? repeat(
      inlineItems,
      (item) => item.id,
      (item) => this.tile(
        "inline",
        item,
        first?.tileWidth ?? 40,
        first?.tileHeight ?? 30,
        disabled
      )
    ) : ""}
			</div>
			${trigger}${this.opened ? popup : ""}${this.menuTemplate()}${state?.footer?.some((entry) => entry.input === "color") ? html`<input
							type="color"
							class="footer-color-input"
							tabindex="-1"
							aria-hidden="true"
							@change=${this.onColorInput}
						/>` : ""}
		</span>`;
  }
  /** Footer commands; one that asks for a colour first (see {@link OfficeGalleryAction.input}) does that. */
  footer(disabled) {
    let entries = (this.model?.footer ?? []).filter(
      (entry) => entry.input !== "eyedropper" || eyeDropperCtor(this.ownerDocument) !== void 0
    );
    return entries.length === 0 ? "" : html`<div class="footer" role="group">
			${entries.map(
      (entry) => html`<button
						type="button"
						class="footer-item"
						data-gallery-footer=${entry.id}
						?disabled=${disabled}
						@click=${() => this.onFooter(entry)}
						>${entry.label}</button
					>`
    )}
		</div>`;
  }
  onFooter(entry) {
    if (entry.input === "color") {
      let input = this.querySelector(".footer-color-input");
      if (!input) return;
      input.dataset.galleryFooterInput = entry.id, input.value = /^#[0-9a-f]{6}$/iu.test(entry.value ?? "") ? entry.value : "#000000", this.dismiss(), input.click();
      return;
    }
    if (entry.input === "eyedropper") {
      let Dropper = eyeDropperCtor(this.ownerDocument);
      if (!Dropper) return;
      this.dismiss(), new Dropper().open().then((result) => this.pickColor(entry.id, result.sRGBHex)).catch(() => {
      });
      return;
    }
    this.pick(entry.id);
  }
  /** A footer command's colour arrived: pick it with the colour as its `action`. */
  pickColor(entryId, color) {
    let hex = color.trim().toLowerCase();
    /^#[0-9a-f]{6}$/u.test(hex) && this.pick(entryId, hex);
  }
  onColorInput = (event) => {
    let input = event.currentTarget, entryId = input.dataset.galleryFooterInput;
    entryId && this.pickColor(entryId, input.value);
  };
  section(section, disabled) {
    let listed = section.list === true;
    return html`<section class="section${listed ? " list" : ""}">
			${section.title ? html`<div class="heading">${section.title}</div>` : ""}
			<div
				class="grid"
				style="grid-template-columns:repeat(${listed ? 1 : section.columns}, minmax(0, 1fr))"
			>
				${repeat(
      section.items,
      (item) => item.id,
      (item) => this.tile(
        section.title ?? "",
        item,
        section.tileWidth,
        section.tileHeight,
        disabled,
        listed
      )
    )}
			</div>
		</section>`;
  }
  /** The tiles are light-DOM children of the host, shown through this slot. */
  render() {
    return html`<slot></slot>`;
  }
  updated() {
    if (this.model && this.unavailable() && this.opened && this.close(), this.detachedFirstRender) return;
    render(this.lightTemplate(), this, { host: this }), this.markHost(), this.stripFit.observe(
      this.getAttribute("mode") === "inline" ? this.querySelector(":scope > .gallery-view > .strip") : null
    ), this.opened && this.position();
    let menu = this.querySelector(".tile-menu");
    menu && !menu.contains(this.ownerDocument.activeElement) && menu.querySelector("button")?.focus();
  }
};
function eyeDropperCtor(doc) {
  let view = doc.defaultView;
  return typeof view?.EyeDropper == "function" ? view.EyeDropper : void 0;
}
var defineGallery = definer("office-ui-gallery", () => OfficeUiGallery);

// raw-css:src/dialog/chart-picker.css?raw
var chart_picker_default = `:host {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-3);
	font-family: var(--office-font);
	font-size: var(--office-font-size);
	color: var(--office-foreground);
}
/* Keep the current chart preview and grouping on screen when the catalogue is long. */
:host([change-only]) office-ui-gallery {
	max-height: min(45vh, 28rem);
	overflow: auto;
	overscroll-behavior: contain;
}
@media (min-width: 760px) {
	:host([change-only]) {
		display: grid;
		grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
		grid-template-rows: auto auto 1fr;
		align-items: start;
	}
	:host([change-only]) office-ui-gallery {
		grid-row: 1 / 4;
		max-height: min(65vh, 32rem);
	}
	:host([change-only]) .preview {
		grid-column: 2;
		grid-row: 1;
	}
	:host([change-only]) .field {
		grid-column: 2;
		grid-row: 2;
	}
}
[hidden] {
	display: none !important;
}
.field {
	display: flex;
	flex-direction: column;
	gap: var(--office-space-1);
}
.field > span {
	font-size: var(--office-font-size-sm);
	color: var(--office-muted-foreground);
}
.field small {
	color: var(--office-muted-foreground);
	font-size: var(--office-font-size-2xs);
}
input,
select,
textarea {
	box-sizing: border-box;
	width: 100%;
	min-height: var(--office-control-height-md);
	padding: var(--office-space-1) var(--office-space-2);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
	color: inherit;
	font: inherit;
}
textarea {
	font-family: ui-monospace, 'Cascadia Mono', Consolas, monospace;
	resize: vertical;
}
input:focus-visible,
select:focus-visible,
textarea:focus-visible,
button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: 0;
}
.preview {
	display: flex;
	align-items: center;
	justify-content: center;
	aspect-ratio: 360 / 220;
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--office-background);
}
.preview svg {
	max-width: 100%;
	height: auto;
}
`;

// src/dialog/chart-picker.ts
var ENGLISH = {
  chartType: "Chart type",
  grouping: "Grouping",
  title: "Chart title",
  data: "Chart data",
  dataHint: "One row per line, values separated by tabs or commas. The first row names the series.",
  preview: "Preview"
}, TILE = { width: 96, height: 60 }, PREVIEW = { width: 360, height: 220 }, OfficeUiChartPicker = class extends OfficeElement {
  static styles = controlStyles(chart_picker_default);
  static properties = {
    changeOnly: { type: Boolean, attribute: "change-only", reflect: true }
  };
  choice = { type: "", grouping: "", title: "" };
  typeList = [];
  groupingList = [];
  grouped = [];
  text = ENGLISH;
  draw;
  constructor() {
    super(), this.changeOnly = false;
  }
  get types() {
    return this.typeList;
  }
  set types(value) {
    this.typeList = value, !this.choice.type && value[0] && (this.choice = { ...this.choice, type: value[0].id }), this.requestUpdate("types");
  }
  get groupings() {
    return this.groupingList;
  }
  set groupings(value) {
    this.groupingList = value, !this.choice.grouping && value[0] && (this.choice = { ...this.choice, grouping: value[0].id }), this.requestUpdate("groupings");
  }
  get groupedTypes() {
    return this.grouped;
  }
  set groupedTypes(value) {
    this.grouped = value, this.requestUpdate("groupedTypes");
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...ENGLISH, ...value }, this.requestUpdate("labels");
  }
  get drawPreview() {
    return this.draw;
  }
  set drawPreview(value) {
    this.draw = value, this.requestUpdate("drawPreview");
  }
  get value() {
    return { ...this.choice };
  }
  set value(value) {
    this.choice = { ...value }, this.requestUpdate("value");
  }
  edit(patch) {
    this.choice = { ...this.choice, ...patch }, this.requestUpdate("value"), this.fire("office-chart-change", this.value);
  }
  picked(event) {
    let id = event.detail.itemId;
    this.typeList.some((type) => type.id === id) && this.edit({ type: id });
  }
  svg(value, tile) {
    try {
      return this.draw?.(value, PREVIEW, tile) ?? "";
    } catch {
      return "";
    }
  }
  updated() {
    let gallery = this.renderRoot.querySelector(
      "office-ui-gallery"
    );
    gallery && (gallery.state = {
      id: "chart-type",
      label: this.text.chartType,
      sections: [
        {
          columns: this.changeOnly ? 3 : 4,
          tileWidth: TILE.width,
          tileHeight: TILE.height,
          items: this.typeList.map((type) => ({
            id: type.id,
            label: type.label,
            applied: type.id === this.choice.type,
            preview: this.svg({ ...this.choice, type: type.id, title: "" }, true)
          }))
        }
      ]
    });
    let preview = this.renderRoot.querySelector(".preview");
    if (preview) {
      let node = parseSvgPreview(this.ownerDocument, this.svg(this.choice, false));
      preview.replaceChildren(...node ? [node] : []);
    }
  }
  render() {
    defineGallery(this.ownerDocument.defaultView?.customElements);
    let text = this.text, hasGrouping = this.groupingList.length > 0 && this.grouped.includes(this.choice.type);
    return html`<office-ui-gallery
				mode="panel"
				@office-gallery-pick=${(event) => this.picked(event)}
			></office-ui-gallery
			>${hasGrouping ? html`<label class="field"
							><span>${text.grouping}</span
							><select
								data-key="grouping"
								aria-label=${text.grouping}
								@change=${(event) => this.edit({ grouping: event.target.value })}
								>${this.groupingList.map(
      (grouping) => html`<option
											value=${grouping.id}
											?selected=${grouping.id === this.choice.grouping}
											>${grouping.label}</option
										>`
    )}</select
							></label
						>` : nothing}${this.changeOnly ? nothing : html`<label class="field"
							><span>${text.title}</span
							><input
								data-key="title"
								type="text"
								aria-label=${text.title}
								.value=${this.choice.title}
								@input=${(event) => this.edit({ title: event.target.value })}
						/></label>`}${this.choice.data === void 0 || this.changeOnly ? nothing : html`<label class="field"
							><span>${text.data}</span
							><textarea
								data-key="data"
								rows="5"
								spellcheck="false"
								aria-label=${text.data}
								.value=${this.choice.data}
								@input=${(event) => this.edit({ data: event.target.value })}
							></textarea
							><small>${text.dataHint}</small></label
						>`} <div class="preview" role="img" aria-label=${text.preview}></div>`;
  }
}, defineChartPicker = definer("office-ui-chart-picker", () => OfficeUiChartPicker);

export { defineChartPicker, defineGallery };
