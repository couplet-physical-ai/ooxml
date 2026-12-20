'use strict';

var chunkPP5P3VID_cjs = require('./chunk-PP5P3VID.cjs');
var chunkZNJIQQX4_cjs = require('./chunk-ZNJIQQX4.cjs');
require('./chunk-2IHRYW64.cjs');
var chunkAKYE7XND_cjs = require('./chunk-AKYE7XND.cjs');
var chunkRJOR6XNG_cjs = require('./chunk-RJOR6XNG.cjs');
var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
var lit = require('lit');

// src/ribbon/add-in-install-feedback.ts
function addInInstallFeedback(host, addIn, t) {
  const { manifest } = addIn;
  let status = host.querySelector("[data-office-add-in-status]");
  if (!status) {
    status = host.ownerDocument.createElement("div");
    status.dataset.officeAddInStatus = "";
    status.setAttribute("role", "status");
    status.style.cssText = "position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)";
    host.append(status);
  }
  status.textContent = "";
  const region = status;
  host.ownerDocument.defaultView?.requestAnimationFrame(() => {
    region.textContent = t("{name} installed.").replace("{name}", manifest.name);
  });
  if (chunkRC3VAESC_cjs.isModalFocused(host.ownerDocument)) return false;
  const ribbon = host.querySelector("office-ui-ribbon, pptx-ui-ribbon-tabs");
  const prefix = `${chunkPP5P3VID_cjs.MANIFEST_TAB_PREFIX}${manifest.id}.`;
  const tab = [
    ...ribbon?.shadowRoot?.querySelectorAll('[role="tab"]') ?? []
  ].find(({ dataset }) => dataset.tab?.startsWith(prefix));
  if (!tab) return false;
  tab.click();
  tab.focus();
  return true;
}

// src/ribbon/add-in-marketplace.ts
var idPattern = /^WA\d{1,16}$/i;
function marketplaceAssetId(input) {
  const value = input.trim();
  if (idPattern.test(value)) return value.toUpperCase();
  if (value.length > 2048 || !/^https:\/\//i.test(value) || /[\\\s]/.test(value)) return;
  let url;
  try {
    url = new URL(value);
  } catch {
    return;
  }
  if (url.username || url.password || url.port || value.split("/")[2]?.includes("@")) return;
  const tail = url.pathname.split("/").filter(Boolean).at(-1) ?? "";
  const ids = (() => {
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
  })();
  const [id] = ids;
  if (ids.length === 1 && id && idPattern.test(id)) return id.toUpperCase();
}
var hostNames = { word: "Word", excel: "Excel", powerpoint: "PowerPoint" };
function renderAddInDetails(addIn, t) {
  const { manifest } = addIn;
  const { permissions, origins } = chunkPP5P3VID_cjs.addInConsent(addIn, void 0, t);
  const icons = manifest.icons.slice(0, 8);
  const unplaced = manifest.tabs.flatMap(
    ({ groups }) => groups.flatMap(
      ({ commands }) => commands.filter(
        (command) => command.kind === "inactive" && command.issue.kind === "unsupported" && command.issue.feature === "built-in ribbon tab"
      )
    )
  );
  const placementReason = `unplaced-${manifest.id}`;
  return lit.html`<dl>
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
    (icon) => icon.kind === "package" && icon.preview ? lit.html`<img
											src=${icon.preview}
											width="32"
											height="32"
											alt=${t("Icon preview")}
										/>` : lit.html`<span class="icon-placeholder">
											${chunkYKQC6SDC_cjs.glyph("addIns", "tile-icon")}
											${icon.kind === "remote" ? new URL(icon.url).hostname : t("Icon preview unavailable")}
										</span>`
  ) : t("None")}</dd
			>
			<dt>${t("Origins this add-in may load")}</dt><dd>${origins || t("None")}</dd>
		</dl>
		${unplaced.length ? lit.html` <p id=${placementReason}
							>${t("This editor cannot add commands to built-in ribbon tabs.")}</p
						>
						<ul
							>${unplaced.map(
    (command) => lit.html`
									<li
										><button type="button" disabled aria-describedby=${placementReason}
											>${command.label}</button
										></li
									>
								`
  )}</ul
						>` : lit.nothing}
		<p>${t("This add-in requests:")}</p>
		<ul
			>${permissions.map((permission) => lit.html`<li>${permission}</li>`)}</ul
		>`;
}
function renderAddInConsent(addIn, previous, t, options) {
  const { manifest } = addIn;
  const { description, update } = chunkPP5P3VID_cjs.addInConsent(addIn, previous, t);
  const already = previous?.digest === addIn.digest;
  return lit.html`<section aria-labelledby="consent-title" class="consent">
		<h3 id="consent-title" tabindex="-1">${t("Review add-in permissions")}</h3>
		<p class="tile-name">${manifest.name} (${manifest.version})</p><p>${description}</p>
		${update ? lit.html`<p>${update}</p>` : lit.nothing} ${renderAddInDetails(addIn, t)}
		<p
			>${t(options.persistent ? "Save this add-in in host preferences." : "Install for this editor session.")}</p
		>
		<p>${options.reason ?? t("This add-in runs only when opened.")}</p>
		${chunkPP5P3VID_cjs.addInIssueLabels(manifest, t).map((line) => lit.html`<p>${line}</p>`)}
		${already ? lit.html`<p>${t("This add-in is already installed.")}</p>` : lit.nothing}
	</section>`;
}
function renderAddInConsentActions(addIn, previous, t, actions) {
  const label = t(previous ? "Update" : "Install");
  const already = previous?.digest === addIn.digest;
  return lit.html`<button type="button" slot="footer" ?disabled=${actions.busy} @click=${actions.cancel}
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
var MARKETPLACE = "https://marketplace.microsoft.com/en-us/marketplace/apps?product=office";
var LOCAL_INSTALL_REASON_ID = "upload-unavailable";
function handoffUrl(link) {
  try {
    const url = new URL(link);
    if (url.protocol === "https:" && !url.username && !url.password) return url.href;
  } catch {
  }
}
function tile(label, actions, details, icon) {
  return lit.html`<li class="tile"
		>${icon ? lit.html`<img class="tile-icon" src=${icon} alt="" />` : chunkYKQC6SDC_cjs.glyph("addIns", "tile-icon")}<div
			class="tile-body"
		>
			<p class="tile-name">${label}</p>
			<div class="tile-actions">${actions}</div>${details}
		</div></li
	>`;
}
function renderAddInList({ session, pivot, query, busy, open, change, read }) {
  const { installed, tabs, catalog, storefront, t, locale, product, launcher } = session;
  const filter = query.trim().toLocaleLowerCase(locale);
  const matches = (label) => label.toLocaleLowerCase(locale).includes(filter);
  const action = (label, name, run, disabledReason) => lit.html`<button
			type="button"
			aria-label=${`${t(label)} ${name}`}
			?disabled=${busy || Boolean(disabledReason)}
			aria-describedby=${disabledReason ?? lit.nothing}
			@click=${run}
			>${t(label)}</button
		>`;
  const installedIds = new Set(tabs.map(({ id }) => id));
  let tiles = [];
  switch (pivot) {
    case "My Add-ins":
      tiles = tabs.filter(({ label }) => matches(label)).map(({ id, label, open: tab }) => {
        const remove = catalog.find((entry) => entry.id === id)?.remove;
        return tile(label, [
          action("Open", label, () => open(tab)),
          remove ? action("Remove", label, () => change(remove)) : lit.nothing
        ]);
      });
      for (const addIn of installed.values()) {
        const { manifest } = addIn;
        if (!matches(manifest.name)) continue;
        const { reason } = launcher.pane(addIn);
        const reasonId = `pane-unavailable-${manifest.id}`;
        tiles.push(
          tile(
            `${manifest.name} (${manifest.version})`,
            [
              action(
                "Open",
                manifest.name,
                () => open(() => void launcher.open(addIn, void 0, session.restoreFocus)),
                reason ? reasonId : void 0
              ),
              action("Remove", manifest.name, () => change(() => session.remove(manifest.id)))
            ],
            lit.html`${reason ? lit.html`<p id=${reasonId}>${reason}</p>` : lit.nothing}
							${chunkPP5P3VID_cjs.addInIssueLabels(manifest, t).map((line) => lit.html`<p>${line}</p>`)}
							<details class="tile-details"
								><summary>${t("Add-in details")}</summary>
								${renderAddInDetails(addIn, t)}
							</details>`,
            chunkPP5P3VID_cjs.addInIcon(manifest)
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
      const handoff = handoffUrl(storefront.url ?? MARKETPLACE);
      if (handoff) {
        return lit.html`<p
						>${t("Browse add-ins for Microsoft Office. This editor runs add-ins supplied by its host.")}</p
					>
					<a href=${handoff} target="_blank" rel="noopener noreferrer"
						>${storefront.label ?? t("Browse Microsoft Marketplace")}</a
					>`;
      }
      break;
  }
  return tiles.length ? lit.html`<ul class="tiles"
				>${tiles}</ul
			>` : lit.html`<p class="empty"
				>${t(filter ? "No matching add-ins." : "No add-ins are available in this editor.")}</p
			>`;
}

// src/dialog/add-ins-browser.ts
var ADD_IN_PIVOTS = ["My Add-ins", "Admin Managed", "Store"];
function renderAddInBrowser(options) {
  const { session } = options;
  const { t, storefront, product } = session;
  const pivots = storefront === "off" ? ADD_IN_PIVOTS.slice(0, 2) : ADD_IN_PIVOTS;
  const unsupported = product === "visio";
  const reason = t("Local add-in installation is unavailable in Visio.");
  const search = t("Search add-ins");
  return lit.html`<div
			class="pivots"
			role="tablist"
			aria-label=${t("Office Add-ins")}
			@keydown=${(event) => options.key(event, pivots)}
		>
			${pivots.map(
    (pivot, index) => lit.html`<button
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
					aria-describedby=${unsupported ? LOCAL_INSTALL_REASON_ID : options.error ? "add-in-error" : lit.nothing}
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
			${unsupported ? lit.html`<p class="empty" id=${LOCAL_INSTALL_REASON_ID}>${reason}</p>` : lit.nothing}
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
  if (!session.resolver || session.product === "visio") return lit.nothing;
  const { t } = session;
  return lit.html`<form class="tools" @submit=${resolve}>
		<label for="marketplace-link">${t("Add from Marketplace link")}</label>
		<input id="marketplace-link" type="text" maxlength="2048" ?disabled=${busy} />
		<button type="submit" ?disabled=${busy}>${t("Review add-in")}</button>
	</form>`;
}

// raw-css:src/dialog/add-ins-dialog.css?raw
var add_ins_dialog_default = ":host {\n	display: contents;\n}\noffice-ui-dialog {\n	z-index: 1201;\n}\noffice-ui-dialog::part(box) {\n	width: min(760px, calc(100vw - 32px));\n	min-width: 0;\n	max-width: none;\n	height: min(540px, calc(100dvh - 32px));\n	box-shadow: var(--office-shadow-lg);\n}\noffice-ui-dialog::part(body) {\n	flex: 1;\n	min-height: 0;\n	overflow-wrap: anywhere;\n}\n.pivots,\n.tools,\n.tile-actions {\n	display: flex;\n	gap: var(--office-space-3);\n	align-items: center;\n	flex-wrap: wrap;\n}\n.pivots {\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	margin-bottom: var(--office-space-4);\n}\nbutton,\ninput[type='search'] {\n	box-sizing: border-box;\n	min-height: var(--office-target-size);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius);\n	padding: var(--office-space-1) var(--office-space-3);\n	color: var(--office-foreground);\n	background: var(--office-background);\n	font: inherit;\n}\nbutton {\n	cursor: pointer;\n}\nbutton:disabled {\n	color: var(--office-muted-foreground);\n	cursor: default;\n}\nbutton:enabled:hover {\n	background: var(--office-surface);\n}\nbutton:focus-visible,\ninput:focus-visible,\na:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.pivots button {\n	border: 0;\n	border-bottom: var(--office-border-width-thick) solid transparent;\n	border-radius: 0;\n	text-transform: uppercase;\n}\n.pivots button[aria-selected='true'] {\n	border-color: var(--office-accent);\n	font-weight: var(--office-font-weight-bold);\n}\n@media (forced-colors: active) {\n	.pivots button[aria-selected='true'] {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\ninput[type='search'] {\n	flex: 1 1 14rem;\n	min-width: 0;\n	background: var(--office-field-background);\n	color: var(--office-field-foreground);\n}\na,\na:visited,\nbutton.link:enabled {\n	color: var(--office-accent-ink);\n}\nbutton.link {\n	border-color: transparent;\n	text-decoration: underline;\n	text-underline-offset: 0.15em;\n}\n.tiles {\n	list-style: none;\n	display: grid;\n	grid-template-columns: repeat(auto-fit, minmax(min(100%, 250px), 1fr));\n	gap: var(--office-space-3);\n	padding: 0;\n	margin: var(--office-space-4) 0;\n}\n.tile {\n	display: flex;\n	align-items: flex-start;\n	gap: var(--office-space-3);\n	padding: var(--office-space-4);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n}\n.icon-placeholder {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n}\n.tile-icon {\n	object-fit: contain;\n	flex: none;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: var(--office-accent-ink);\n	stroke-width: var(--office-icon-stroke);\n}\n.tile-name,\ndt {\n	font-weight: var(--office-font-weight-bold);\n}\n.tile-name {\n	margin: 0;\n}\n.tile-actions,\n.tile-details {\n	margin-top: var(--office-space-3);\n}\n.tile-details summary {\n	cursor: pointer;\n}\n.tile-details[open] > :not(summary) {\n	margin-inline-start: var(--office-space-4);\n}\n.empty,\n.status {\n	color: var(--office-muted-foreground);\n}\n.error {\n	color: var(--office-danger);\n}\n.error:empty,\n.status:empty {\n	margin: 0;\n}\nh3 {\n	font-size: var(--office-font-size-lg);\n	margin: 0 0 var(--office-space-4);\n}\nh3:focus {\n	outline: none;\n}\ndd {\n	margin: var(--office-space-1) 0 var(--office-space-3);\n}\nbutton.primary:enabled {\n	background: var(--office-accent);\n	border-color: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\nbutton.primary:enabled:hover {\n	filter: brightness(0.92);\n}\n[slot='footer'] {\n	min-width: var(--office-dialog-button-min-width);\n}\n@media (forced-colors: active) {\n	.pivots button[aria-selected='true'] {\n		border-bottom-color: Highlight;\n	}\n}\n";

// src/dialog/add-ins-dialog.ts
var OfficeUiAddInsDialog = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(add_ins_dialog_default);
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
    this.#session = chunkPP5P3VID_cjs.addInSession(options, restoreFocus);
    this.#session.syncTabs();
    options.host.addEventListener(chunkAKYE7XND_cjs.ADD_IN_RUNTIME_REFRESHED, () => this.requestUpdate(), {
      signal: this.#settingsEvents.signal
    });
    for (const scope of options.scopes)
      scope.addEventListener(chunkAKYE7XND_cjs.ADD_IN_RUNTIME_CHANGED, () => this.requestUpdate(), {
        signal: this.#settingsEvents.signal
      });
    this.#pivot = options.mode === "getAddIns" && this.#session.storefront !== "off" ? "Store" : "My Add-ins";
    this.requestUpdate();
    this.shell?.show();
    this.renderRoot.querySelector('input[type="search"]')?.focus();
    const mounted = chunkZNJIQQX4_cjs.mountedAddInRestore(options.host);
    if (this.#session.restore)
      void this.restore(this.#session, mounted ? () => mounted : this.#session.restore);
  }
  async restore(session, restore) {
    const pending = this.#pending = new AbortController();
    this.requestUpdate();
    try {
      await restore(pending.signal);
      if (!pending.signal.aborted) session.syncTabs();
    } catch {
      this.#error = session.t("Could not load saved add-ins.");
    } finally {
      this.#pending = void 0;
      if (!pending.signal.aborted) this.requestUpdate();
    }
  }
  get shell() {
    return this.renderRoot.querySelector("office-ui-dialog");
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    this.#pending?.abort();
    this.#settingsEvents.abort();
  }
  close() {
    this.remove();
    if (this.#afterClose) this.#afterClose();
    else this.#session?.restoreFocus();
  }
  pivot(pivot) {
    this.#pivot = pivot;
    this.#message = "";
    this.#error = "";
    this.requestUpdate();
  }
  pivotKey(event, pivots) {
    const index = pivots.indexOf(this.#pivot);
    const target = event.key === "Home" ? pivots[0] : event.key === "End" ? pivots.at(-1) : event.key === "ArrowRight" ? pivots[(index + 1) % pivots.length] : event.key === "ArrowLeft" ? pivots[(index + pivots.length - 1) % pivots.length] : void 0;
    if (!target) return;
    event.preventDefault();
    this.pivot(target);
    this.renderRoot.querySelector('[aria-selected="true"]')?.focus();
  }
  upload = (event) => {
    const input = event.currentTarget;
    if (!(input instanceof HTMLInputElement)) return;
    const file = input.files?.[0];
    input.value = "";
    if (file) void this.read(() => file);
  };
  resolve = (event) => {
    event.preventDefault();
    const session = this.#session;
    if (!session?.resolver || this.#pending) return;
    const input = this.renderRoot.querySelector("#marketplace-link");
    const assetId = marketplaceAssetId(input?.value ?? "");
    if (!assetId) {
      this.showError(session.t("Enter a Microsoft Marketplace link or asset ID."));
      input?.focus();
      return;
    }
    const resolver = session.resolver;
    void this.read((signal) => resolver(assetId, signal), "#marketplace-link");
  };
  async read(source, returnFocus = "#upload") {
    const session = this.#session;
    if (!session || session.product === "visio" || this.#pending) return;
    const pending = this.#pending = new AbortController();
    this.#error = "";
    this.#message = session.t("Loading add-ins\u2026");
    this.requestUpdate();
    let manifestReader;
    try {
      manifestReader = await import('./add-in-manifest-file-OTI6K7V2.cjs');
      if (pending.signal.aborted || !this.shell?.open) return;
      const file = await source(pending.signal);
      if (pending.signal.aborted || !this.shell?.open) return;
      const { addIn, bytes } = await manifestReader.readAddInInput(file, {
        ...session.manifestOptions(),
        host: session.product
      });
      if (pending.signal.aborted || !this.shell?.open) return;
      this.#preview = { addIn, bytes, previous: session.installed.get(addIn.manifest.id) };
      this.#message = "";
      this.#error = "";
    } catch (error) {
      this.#message = "";
      this.showError(
        session.t(manifestReader?.addInError(error) ?? "Could not update the add-in.")
      );
    } finally {
      this.#pending = void 0;
      if (this.shell?.open) {
        this.requestUpdate();
        const focus = this.#preview ? "#consent-title" : returnFocus;
        this.renderRoot.querySelector(focus)?.focus();
      }
    }
  }
  confirm() {
    const preview = this.#preview;
    const session = this.#session;
    if (!preview || !session) return;
    void this.change(async () => {
      await session.install(preview);
      this.#afterClose = () => {
        if (!addInInstallFeedback(session.host, preview.addIn, session.t)) session.restoreFocus();
      };
    });
  }
  cancel() {
    this.#preview = void 0;
    this.#message = "";
    this.#error = "";
    this.requestUpdate();
    this.renderRoot.querySelector('input[type="search"]')?.focus();
  }
  async change(run) {
    if (this.#pending) return;
    this.#pending = new AbortController();
    this.#message = "";
    this.#error = "";
    this.requestUpdate();
    try {
      await run();
      this.shell?.close();
    } catch {
      this.showError(this.#session?.t("Could not update the add-in.") ?? "");
    } finally {
      this.#pending = void 0;
      if (this.shell?.open) this.requestUpdate();
    }
  }
  showError(message) {
    this.#error = message;
    this.requestUpdate();
    void this.updateComplete.then(
      () => this.renderRoot.querySelector('[role="alert"]')?.scrollIntoView?.({ block: "nearest" })
    );
  }
  renderError() {
    return lit.html`<p id="add-in-error" class="error" role="alert">${this.#error}</p>`;
  }
  render() {
    const session = this.#session;
    if (!session) return lit.nothing;
    const { t } = session;
    return lit.html`<office-ui-dialog
			.heading=${t("Office Add-ins")}
			.closeLabel=${t("Close dialog")}
			@office-dialog-closed=${(event) => {
      if (event.target === event.currentTarget) this.close();
    }}
		>
			${this.#preview ? lit.html`${this.renderError()}${renderAddInConsent(
      this.#preview.addIn,
      this.#preview.previous,
      t,
      {
        persistent: Boolean(session.restore),
        reason: session.launcher.pane(this.#preview.addIn).reason
      }
    )}` : renderAddInBrowser({
      session,
      pivot: this.#pivot,
      query: this.#query,
      busy: Boolean(this.#pending),
      error: this.#error,
      alert: this.renderError(),
      marketplace: this.#pivot === "My Add-ins" ? renderMarketplaceForm(session, Boolean(this.#pending), this.resolve) : lit.nothing,
      select: (pivot) => this.pivot(pivot),
      key: (event, pivots) => this.pivotKey(event, pivots),
      search: (event) => {
        if (!(event.currentTarget instanceof HTMLInputElement)) return;
        this.#query = event.currentTarget.value;
        this.requestUpdate();
      },
      pick: () => this.renderRoot.querySelector('input[type="file"]')?.click(),
      upload: this.upload,
      open: (tab) => {
        this.#afterClose = tab;
        this.shell?.close();
      },
      change: (change) => void this.change(change),
      read: (read) => void this.read(read)
    })}
			<p class="status" role="status">${this.#message}</p>
			${this.#preview ? renderAddInConsentActions(this.#preview.addIn, this.#preview.previous, t, {
      cancel: () => this.cancel(),
      confirm: () => this.confirm(),
      busy: Boolean(this.#pending)
    }) : lit.html`<button type="button" slot="footer" @click=${() => this.shell?.close()}
							>${t("Close")}</button
						>`}
		</office-ui-dialog>`;
  }
};
var defineAddInsDialog = chunkTZF262D7_cjs.definer("office-ui-add-ins-dialog", () => OfficeUiAddInsDialog, [
  chunkRJOR6XNG_cjs.defineDialog
]);
function mountAddInsDialog(options, restoreFocus, dialogParent) {
  const { host } = options;
  const registry = host.ownerDocument.defaultView?.customElements;
  defineAddInsDialog(registry);
  const dialog = host.ownerDocument.createElement("office-ui-add-ins-dialog");
  if (!("show" in dialog) || typeof dialog.show !== "function") return;
  dialogParent.append(dialog);
  dialog.show(options, restoreFocus);
  return dialog;
}

exports.OfficeUiAddInsDialog = OfficeUiAddInsDialog;
exports.defineAddInsDialog = defineAddInsDialog;
exports.mountAddInsDialog = mountAddInsDialog;
