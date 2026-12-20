import { addInSession, MANIFEST_TAB_PREFIX, addInConsent, addInIssueLabels, addInIcon } from './chunk-VUP3QQWQ.js';
import './chunk-YFBHUERS.js';
import { mountedAddInRestore } from './chunk-5TRTA4XT.js';
import './chunk-5BZ4E2YZ.js';
import './chunk-KT26QDBU.js';
import { ADD_IN_RUNTIME_REFRESHED, ADD_IN_RUNTIME_CHANGED } from './chunk-N5B4LMLZ.js';
import './chunk-XWEBDG7R.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';
import { isModalFocused } from './chunk-CNLG6MPB.js';
import { glyph } from './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { html, nothing } from 'lit';

// src/ribbon/add-in-install-feedback.ts
function addInInstallFeedback(host, addIn, t) {
  let { manifest } = addIn, status = host.querySelector("[data-office-add-in-status]");
  status || (status = host.ownerDocument.createElement("div"), status.dataset.officeAddInStatus = "", status.setAttribute("role", "status"), status.style.cssText = "position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)", host.append(status)), status.textContent = "";
  let region = status;
  if (host.ownerDocument.defaultView?.requestAnimationFrame(() => {
    region.textContent = t("{name} installed.").replace("{name}", manifest.name);
  }), isModalFocused(host.ownerDocument)) return false;
  let ribbon = host.querySelector("office-ui-ribbon, pptx-ui-ribbon-tabs"), prefix = `${MANIFEST_TAB_PREFIX}${manifest.id}.`, tab = [
    ...ribbon?.shadowRoot?.querySelectorAll('[role="tab"]') ?? []
  ].find(({ dataset }) => dataset.tab?.startsWith(prefix));
  return tab ? (tab.click(), tab.focus(), true) : false;
}

// src/ribbon/add-in-marketplace.ts
var idPattern = /^WA\d{1,16}$/i;
function marketplaceAssetId(input) {
  let value = input.trim();
  if (idPattern.test(value)) return value.toUpperCase();
  if (value.length > 2048 || !/^https:\/\//i.test(value) || /[\\\s]/.test(value)) return;
  let url;
  try {
    url = new URL(value);
  } catch {
    return;
  }
  if (url.username || url.password || url.port || value.split("/")[2]?.includes("@")) return;
  let tail = url.pathname.split("/").filter(Boolean).at(-1) ?? "", ids = (() => {
    switch (url.hostname) {
      case "appsource.microsoft.com":
      case "marketplace.microsoft.com":
        return /\/(?:product|marketplace\/apps)\/office\//i.test(url.pathname) ? [tail] : [];
      case "store.office.com":
        return /\/app\.aspx$/i.test(url.pathname) ? url.searchParams.getAll("assetid") : [];
      case "go.microsoft.com":
        return /^\/fwlink\/?$/i.test(url.pathname) ? url.searchParams.getAll("templateid") : [];
      default:
        return [];
    }
  })(), [id] = ids;
  if (ids.length === 1 && id && idPattern.test(id)) return id.toUpperCase();
}
var hostNames = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };
function renderAddInDetails(addIn, t) {
  let { manifest } = addIn, { permissions, origins } = addInConsent(addIn, void 0, t), icons = manifest.icons.slice(0, 8), unplaced = manifest.tabs.flatMap(
    ({ groups }) => groups.flatMap(
      ({ commands }) => commands.filter(
        (command) => command.kind === "inactive" && command.issue.kind === "unsupported" && command.issue.feature === "built-in ribbon tab"
      )
    )
  ), placementReason = `unplaced-${manifest.id}`;
  return html`<dl>
			<dt>${t("Declared publisher")}</dt><dd>${manifest.publisher}</dd>
			<dt>${t("Supported hosts")}</dt
			><dd>${manifest.hosts.map((host) => hostNames[host]).join(", ")}</dd>
			<dt>${t("Requirements")}</dt>
			<dd
				>${[
    ...new Set(
      manifest.requirements.map(
        ({ name, minVersion, maxVersion }) => `${name} ${minVersion}${maxVersion ? ` - ${maxVersion}` : ""}`
      )
    )
  ].join(", ") || t("None")}</dd
			>
			<dt>${t("Icons")}</dt>
			<dd
				>${icons.length ? icons.map(
    (icon) => icon.kind === "package" && icon.preview ? html`<img
											src=${icon.preview}
											width="32"
											height="32"
											alt=${t("Icon preview")}
										/>` : html`<span class="icon-placeholder">
											${glyph("addIns", "tile-icon")}
											${icon.kind === "remote" ? new URL(icon.url).hostname : t("Icon preview unavailable")}
										</span>`
  ) : t("None")}</dd
			>
			<dt>${t("Origins this add-in may load")}</dt><dd>${origins || t("None")}</dd>
		</dl>
		${unplaced.length ? html` <p id=${placementReason}
							>${t("This editor cannot add commands to built-in ribbon tabs.")}</p
						>
						<ul
							>${unplaced.map(
    (command) => html`
									<li
										><button type="button" disabled aria-describedby=${placementReason}
											>${command.label}</button
										></li
									>
								`
  )}</ul
						>` : nothing}
		<p>${t("This add-in requests:")}</p>
		<ul
			>${permissions.map((permission) => html`<li>${permission}</li>`)}</ul
		>`;
}
function renderAddInConsent(addIn, previous, t, options) {
  let { manifest } = addIn, { description, update } = addInConsent(addIn, previous, t), already = previous?.digest === addIn.digest;
  return html`<section aria-labelledby="consent-title" class="consent">
		<h3 id="consent-title" tabindex="-1">${t("Review add-in permissions")}</h3>
		<p class="tile-name">${manifest.name} (${manifest.version})</p><p>${description}</p>
		${update ? html`<p>${update}</p>` : nothing} ${renderAddInDetails(addIn, t)}
		<p
			>${t(options.persistent ? "Save this add-in in host preferences." : "Install for this editor session.")}</p
		>
		<p>${options.reason ?? t("This add-in runs only when opened.")}</p>
		${addInIssueLabels(manifest, t).map((line) => html`<p>${line}</p>`)}
		${already ? html`<p>${t("This add-in is already installed.")}</p>` : nothing}
	</section>`;
}
function renderAddInConsentActions(addIn, previous, t, actions) {
  let label = t(previous ? "Update" : "Install"), already = previous?.digest === addIn.digest;
  return html`<button type="button" slot="footer" ?disabled=${actions.busy} @click=${actions.cancel}
			>${t("Cancel")}</button
		><button
			type="button"
			slot="footer"
			class="primary"
			aria-label=${`${label} ${addIn.manifest.name}`}
			?disabled=${already || actions.busy}
			@click=${actions.confirm}
			>${label}</button
		>`;
}
var MARKETPLACE = "https://marketplace.microsoft.com/en-us/marketplace/apps?product=office", LOCAL_INSTALL_REASON_ID = "upload-unavailable";
function handoffUrl(link) {
  try {
    let url = new URL(link);
    if (url.protocol === "https:" && !url.username && !url.password) return url.href;
  } catch {
  }
}
function tile(label, actions, details, icon) {
  return html`<li class="tile"
		>${icon ? html`<img class="tile-icon" src=${icon} alt="" />` : glyph("addIns", "tile-icon")}<div
			class="tile-body"
		>
			<p class="tile-name">${label}</p>
			<div class="tile-actions">${actions}</div>${details}
		</div></li
	>`;
}
function renderAddInList({ session, pivot, query, busy, open, change, read }) {
  let { installed, tabs, catalog, storefront, t, locale, product, launcher } = session, filter = query.trim().toLocaleLowerCase(locale), matches = (label) => label.toLocaleLowerCase(locale).includes(filter), action = (label, name, run, disabledReason) => html`<button
			type="button"
			aria-label=${`${t(label)} ${name}`}
			?disabled=${busy || !!disabledReason}
			aria-describedby=${disabledReason ?? nothing}
			@click=${run}
			>${t(label)}</button
		>`, installedIds = new Set(tabs.map(({ id }) => id)), tiles = [];
  switch (pivot) {
    case "My Add-ins":
      tiles = tabs.filter(({ label }) => matches(label)).map(({ id, label, open: tab }) => {
        let remove = catalog.find((entry) => entry.id === id)?.remove;
        return tile(label, [
          action("Open", label, () => open(tab)),
          remove ? action("Remove", label, () => change(remove)) : nothing
        ]);
      });
      for (let addIn of installed.values()) {
        let { manifest } = addIn;
        if (!matches(manifest.name)) continue;
        let { reason } = launcher.pane(addIn), reasonId = `pane-unavailable-${manifest.id}`;
        tiles.push(
          tile(
            `${manifest.name} (${manifest.version})`,
            [
              action(
                "Open",
                manifest.name,
                () => open(() => {
                  launcher.open(addIn, void 0, session.restoreFocus);
                }),
                reason ? reasonId : void 0
              ),
              action("Remove", manifest.name, () => change(() => session.remove(manifest.id)))
            ],
            html`${reason ? html`<p id=${reasonId}>${reason}</p>` : nothing}
							${addInIssueLabels(manifest, t).map((line) => html`<p>${line}</p>`)}
							<details class="tile-details"
								><summary>${t("Add-in details")}</summary>
								${renderAddInDetails(addIn, t)}
							</details>`,
            addInIcon(manifest)
          )
        );
      }
      break;
    case "Admin Managed":
      tiles = catalog.filter(({ id, label }) => !installedIds.has(id) && matches(label)).map(
        ({ label, install }) => tile(
          label,
          action("Install", label, () => change(install))
        )
      );
      break;
    case "Store":
      if (storefront === "off") break;
      if (storefront.kind === "catalog") {
        tiles = storefront.entries.filter(({ label }) => matches(label)).map(
          (offer) => tile(
            offer.label,
            action(
              "Install",
              offer.label,
              () => read((signal) => offer.read(signal)),
              product === "visio" ? LOCAL_INSTALL_REASON_ID : void 0
            )
          )
        );
        break;
      }
      let handoff = handoffUrl(storefront.url ?? MARKETPLACE);
      if (handoff)
        return html`<p
						>${t("Browse add-ins for Microsoft Office. This editor runs add-ins supplied by its host.")}</p
					>
					<a href=${handoff} target="_blank" rel="noopener noreferrer"
						>${storefront.label ?? t("Browse Microsoft Marketplace")}</a
					>`;
      break;
  }
  return tiles.length ? html`<ul class="tiles"
				>${tiles}</ul
			>` : html`<p class="empty"
				>${t(filter ? "No matching add-ins." : "No add-ins are available in this editor.")}</p
			>`;
}

// src/dialog/add-ins-browser.ts
var ADD_IN_PIVOTS = ["My Add-ins", "Admin Managed", "Store"];
function renderAddInBrowser(options) {
  let { session } = options, { t, storefront, product } = session, pivots = storefront === "off" ? ADD_IN_PIVOTS.slice(0, 2) : ADD_IN_PIVOTS, unsupported = product === "visio", reason = t("Local add-in installation is unavailable in Visio."), search = t("Search add-ins");
  return html`<div
			class="pivots"
			role="tablist"
			aria-label=${t("Office Add-ins")}
			@keydown=${(event) => options.key(event, pivots)}
		>
			${pivots.map(
    (pivot, index) => html`<button
						type="button"
						role="tab"
						id=${`pivot-${index}`}
						aria-selected=${String(options.pivot === pivot)}
						aria-controls="list"
						tabindex=${options.pivot === pivot ? 0 : -1}
						@click=${() => options.select(pivot)}
						>${t(pivot)}</button
					>`
  )}
		</div>
		<div id="list" role="tabpanel" aria-labelledby=${`pivot-${pivots.indexOf(options.pivot)}`}>
			<div class="tools">
				<input
					type="search"
					aria-label=${search}
					placeholder=${search}
					maxlength="120"
					.value=${options.query}
					@input=${options.search}
				/>
				<button
					id="upload"
					class="link"
					type="button"
					?disabled=${unsupported || options.busy}
					aria-describedby=${unsupported ? LOCAL_INSTALL_REASON_ID : options.error ? "add-in-error" : nothing}
					@click=${options.pick}
					>${t("Upload My Add-in")}</button
				>
				<input
					hidden
					type="file"
					accept=".xml,.json,.zip"
					aria-label=${t("Choose a local add-in file")}
					?disabled=${unsupported || options.busy}
					@change=${options.upload}
				/>
			</div>
			${options.alert}
			${unsupported ? html`<p class="empty" id=${LOCAL_INSTALL_REASON_ID}>${reason}</p>` : nothing}
			${options.marketplace}
			${renderAddInList({
    session,
    pivot: options.pivot,
    query: options.query,
    busy: options.busy,
    open: options.open,
    change: options.change,
    read: options.read
  })}
		</div>`;
}
function renderMarketplaceForm(session, busy, resolve) {
  if (!session.resolver || session.product === "visio") return nothing;
  let { t } = session;
  return html`<form class="tools" @submit=${resolve}>
		<label for="marketplace-link">${t("Add from Marketplace link")}</label>
		<input id="marketplace-link" type="text" maxlength="2048" ?disabled=${busy} />
		<button type="submit" ?disabled=${busy}>${t("Review add-in")}</button>
	</form>`;
}

// raw-css:src/dialog/add-ins-dialog.css?raw
var add_ins_dialog_default = `:host {
	display: contents;
}
office-ui-dialog {
	z-index: 1201;
}
office-ui-dialog::part(box) {
	width: min(760px, calc(100vw - 32px));
	min-width: 0;
	max-width: none;
	height: min(540px, calc(100dvh - 32px));
	box-shadow: var(--office-shadow-lg);
}
office-ui-dialog::part(body) {
	flex: 1;
	min-height: 0;
	overflow-wrap: anywhere;
}
.pivots,
.tools,
.tile-actions {
	display: flex;
	gap: var(--office-space-3);
	align-items: center;
	flex-wrap: wrap;
}
.pivots {
	border-bottom: var(--office-border-width) solid var(--office-border);
	margin-bottom: var(--office-space-4);
}
button,
input[type='search'] {
	box-sizing: border-box;
	min-height: var(--office-target-size);
	border: var(--office-border-width) solid var(--office-control-border);
	border-radius: var(--office-radius);
	padding: var(--office-space-1) var(--office-space-3);
	color: var(--office-foreground);
	background: var(--office-background);
	font: inherit;
}
button {
	cursor: pointer;
}
button:disabled {
	color: var(--office-muted-foreground);
	cursor: default;
}
button:enabled:hover {
	background: var(--office-surface);
}
button:focus-visible,
input:focus-visible,
a:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}
.pivots button {
	border: 0;
	border-bottom: var(--office-border-width-thick) solid transparent;
	border-radius: 0;
	text-transform: uppercase;
}
.pivots button[aria-selected='true'] {
	border-color: var(--office-accent);
	font-weight: var(--office-font-weight-bold);
}
@media (forced-colors: active) {
	.pivots button[aria-selected='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
input[type='search'] {
	flex: 1 1 14rem;
	min-width: 0;
	background: var(--office-field-background);
	color: var(--office-field-foreground);
}
a,
a:visited,
button.link:enabled {
	color: var(--office-accent-ink);
}
button.link {
	border-color: transparent;
	text-decoration: underline;
	text-underline-offset: 0.15em;
}
.tiles {
	list-style: none;
	display: grid;
	grid-template-columns: repeat(auto-fit, minmax(min(100%, 250px), 1fr));
	gap: var(--office-space-3);
	padding: 0;
	margin: var(--office-space-4) 0;
}
.tile {
	display: flex;
	align-items: flex-start;
	gap: var(--office-space-3);
	padding: var(--office-space-4);
	border: var(--office-border-width) solid var(--office-border);
	border-radius: var(--office-radius-md);
	background: var(--office-surface);
}
.icon-placeholder {
	display: flex;
	align-items: center;
	gap: var(--office-space-2);
}
.tile-icon {
	object-fit: contain;
	flex: none;
	width: var(--office-icon-size-md);
	height: var(--office-icon-size-md);
	fill: none;
	stroke: var(--office-accent-ink);
	stroke-width: var(--office-icon-stroke);
}
.tile-name,
dt {
	font-weight: var(--office-font-weight-bold);
}
.tile-name {
	margin: 0;
}
.tile-actions,
.tile-details {
	margin-top: var(--office-space-3);
}
.tile-details summary {
	cursor: pointer;
}
.tile-details[open] > :not(summary) {
	margin-inline-start: var(--office-space-4);
}
.empty,
.status {
	color: var(--office-muted-foreground);
}
.error {
	color: var(--office-danger);
}
.error:empty,
.status:empty {
	margin: 0;
}
h3 {
	font-size: var(--office-font-size-lg);
	margin: 0 0 var(--office-space-4);
}
h3:focus {
	outline: none;
}
dd {
	margin: var(--office-space-1) 0 var(--office-space-3);
}
button.primary:enabled {
	background: var(--office-accent);
	border-color: var(--office-accent);
	color: var(--office-accent-foreground);
}
button.primary:enabled:hover {
	filter: brightness(0.92);
}
[slot='footer'] {
	min-width: var(--office-dialog-button-min-width);
}
@media (forced-colors: active) {
	.pivots button[aria-selected='true'] {
		border-bottom-color: Highlight;
	}
}
`;

// src/dialog/add-ins-dialog.ts
var OfficeUiAddInsDialog = class extends OfficeElement {
  static styles = controlStyles(add_ins_dialog_default);
  #session;
  #pivot = "My Add-ins";
  #query = "";
  #message = "";
  #error = "";
  #preview;
  #pending;
  #afterClose;
  #settingsEvents = new AbortController();
  show(options, restoreFocus) {
    this.#session = addInSession(options, restoreFocus), this.#session.syncTabs(), options.host.addEventListener(ADD_IN_RUNTIME_REFRESHED, () => this.requestUpdate(), {
      signal: this.#settingsEvents.signal
    });
    for (let scope of options.scopes)
      scope.addEventListener(ADD_IN_RUNTIME_CHANGED, () => this.requestUpdate(), {
        signal: this.#settingsEvents.signal
      });
    this.#pivot = options.mode === "getAddIns" && this.#session.storefront !== "off" ? "Store" : "My Add-ins", this.requestUpdate(), this.shell?.show(), this.renderRoot.querySelector('input[type="search"]')?.focus();
    let mounted = mountedAddInRestore(options.host);
    this.#session.restore && this.restore(this.#session, mounted ? () => mounted : this.#session.restore);
  }
  async restore(session, restore) {
    let pending = this.#pending = new AbortController();
    this.requestUpdate();
    try {
      await restore(pending.signal), pending.signal.aborted || session.syncTabs();
    } catch {
      this.#error = session.t("Could not load saved add-ins.");
    } finally {
      this.#pending = void 0, pending.signal.aborted || this.requestUpdate();
    }
  }
  get shell() {
    return this.renderRoot.querySelector("office-ui-dialog");
  }
  disconnectedCallback() {
    super.disconnectedCallback(), this.#pending?.abort(), this.#settingsEvents.abort();
  }
  close() {
    this.remove(), this.#afterClose ? this.#afterClose() : this.#session?.restoreFocus();
  }
  pivot(pivot) {
    this.#pivot = pivot, this.#message = "", this.#error = "", this.requestUpdate();
  }
  pivotKey(event, pivots) {
    let index = pivots.indexOf(this.#pivot), target = event.key === "Home" ? pivots[0] : event.key === "End" ? pivots.at(-1) : event.key === "ArrowRight" ? pivots[(index + 1) % pivots.length] : event.key === "ArrowLeft" ? pivots[(index + pivots.length - 1) % pivots.length] : void 0;
    target && (event.preventDefault(), this.pivot(target), this.renderRoot.querySelector('[aria-selected="true"]')?.focus());
  }
  upload = (event) => {
    let input = event.currentTarget;
    if (!(input instanceof HTMLInputElement)) return;
    let file = input.files?.[0];
    input.value = "", file && this.read(() => file);
  };
  resolve = (event) => {
    event.preventDefault();
    let session = this.#session;
    if (!session?.resolver || this.#pending) return;
    let input = this.renderRoot.querySelector("#marketplace-link"), assetId = marketplaceAssetId(input?.value ?? "");
    if (!assetId) {
      this.showError(session.t("Enter a Microsoft Marketplace link or asset ID.")), input?.focus();
      return;
    }
    let resolver = session.resolver;
    this.read((signal) => resolver(assetId, signal), "#marketplace-link");
  };
  async read(source, returnFocus = "#upload") {
    let session = this.#session;
    if (!session || session.product === "visio" || this.#pending) return;
    let pending = this.#pending = new AbortController();
    this.#error = "", this.#message = session.t("Loading add-ins\u2026"), this.requestUpdate();
    let manifestReader;
    try {
      if (manifestReader = await import('./add-in-manifest-file-J7JLC62F.js'), pending.signal.aborted || !this.shell?.open) return;
      let file = await source(pending.signal);
      if (pending.signal.aborted || !this.shell?.open) return;
      let { addIn, bytes } = await manifestReader.readAddInInput(file, {
        ...session.manifestOptions(),
        host: session.product
      });
      if (pending.signal.aborted || !this.shell?.open) return;
      this.#preview = { addIn, bytes, previous: session.installed.get(addIn.manifest.id) }, this.#message = "", this.#error = "";
    } catch (error) {
      this.#message = "", this.showError(
        session.t(manifestReader?.addInError(error) ?? "Could not update the add-in.")
      );
    } finally {
      if (this.#pending = void 0, this.shell?.open) {
        this.requestUpdate();
        let focus = this.#preview ? "#consent-title" : returnFocus;
        this.renderRoot.querySelector(focus)?.focus();
      }
    }
  }
  confirm() {
    let preview = this.#preview, session = this.#session;
    !preview || !session || this.change(async () => {
      await session.install(preview), this.#afterClose = () => {
        addInInstallFeedback(session.host, preview.addIn, session.t) || session.restoreFocus();
      };
    });
  }
  cancel() {
    this.#preview = void 0, this.#message = "", this.#error = "", this.requestUpdate(), this.renderRoot.querySelector('input[type="search"]')?.focus();
  }
  async change(run) {
    if (!this.#pending) {
      this.#pending = new AbortController(), this.#message = "", this.#error = "", this.requestUpdate();
      try {
        await run(), this.shell?.close();
      } catch {
        this.showError(this.#session?.t("Could not update the add-in.") ?? "");
      } finally {
        this.#pending = void 0, this.shell?.open && this.requestUpdate();
      }
    }
  }
  showError(message) {
    this.#error = message, this.requestUpdate(), this.updateComplete.then(
      () => this.renderRoot.querySelector('[role="alert"]')?.scrollIntoView?.({ block: "nearest" })
    );
  }
  renderError() {
    return html`<p id="add-in-error" class="error" role="alert">${this.#error}</p>`;
  }
  render() {
    let session = this.#session;
    if (!session) return nothing;
    let { t } = session;
    return html`<office-ui-dialog
			.heading=${t("Office Add-ins")}
			.closeLabel=${t("Close dialog")}
			@office-dialog-closed=${(event) => {
      event.target === event.currentTarget && this.close();
    }}
		>
			${this.#preview ? html`${this.renderError()}${renderAddInConsent(
      this.#preview.addIn,
      this.#preview.previous,
      t,
      {
        persistent: !!session.restore,
        reason: session.launcher.pane(this.#preview.addIn).reason
      }
    )}` : renderAddInBrowser({
      session,
      pivot: this.#pivot,
      query: this.#query,
      busy: !!this.#pending,
      error: this.#error,
      alert: this.renderError(),
      marketplace: this.#pivot === "My Add-ins" ? renderMarketplaceForm(session, !!this.#pending, this.resolve) : nothing,
      select: (pivot) => this.pivot(pivot),
      key: (event, pivots) => this.pivotKey(event, pivots),
      search: (event) => {
        event.currentTarget instanceof HTMLInputElement && (this.#query = event.currentTarget.value, this.requestUpdate());
      },
      pick: () => this.renderRoot.querySelector('input[type="file"]')?.click(),
      upload: this.upload,
      open: (tab) => {
        this.#afterClose = tab, this.shell?.close();
      },
      change: (change) => {
        this.change(change);
      },
      read: (read) => {
        this.read(read);
      }
    })}
			<p class="status" role="status">${this.#message}</p>
			${this.#preview ? renderAddInConsentActions(this.#preview.addIn, this.#preview.previous, t, {
      cancel: () => this.cancel(),
      confirm: () => this.confirm(),
      busy: !!this.#pending
    }) : html`<button type="button" slot="footer" @click=${() => this.shell?.close()}
							>${t("Close")}</button
						>`}
		</office-ui-dialog>`;
  }
}, defineAddInsDialog = definer("office-ui-add-ins-dialog", () => OfficeUiAddInsDialog, [
  defineDialog
]);
function mountAddInsDialog(options, restoreFocus, dialogParent) {
  let { host } = options, registry = host.ownerDocument.defaultView?.customElements;
  defineAddInsDialog(registry);
  let dialog = host.ownerDocument.createElement("office-ui-add-ins-dialog");
  if (!(!("show" in dialog) || typeof dialog.show != "function"))
    return dialogParent.append(dialog), dialog.show(options, restoreFocus), dialog;
}

export { OfficeUiAddInsDialog, defineAddInsDialog, mountAddInsDialog };
