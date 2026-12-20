import { TeamsLitElement } from './chunk-HTV3INCR.js';
import { withTokens, definer } from './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { unsafeCSS, nothing, html } from 'lit';
import { detectContentKind, contentUrl, filterFiles } from 'ooxml-core/teams';

// raw-css:src/teams/app/add-tab-dialog.css?raw
var add_tab_dialog_default = ":host{font:var(--office-font-size) var(--office-font);color:var(--office-foreground)}dialog{box-sizing:border-box;border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-lg);width:min(54em,94vw);max-height:90vh;color:inherit;background:var(--office-popover);box-shadow:var(--office-shadow-teams);padding:0}dialog::backdrop{background:var(--office-overlay)}header,.app-heading,footer{align-items:center;gap:var(--office-space-3);display:flex}header{padding:var(--office-space-4) var(--office-space-5);border-bottom:var(--office-border-width) solid var(--office-teams-divider);justify-content:space-between}h1,h2{font-size:var(--office-font-size-lg);margin:0}section,form{padding:var(--office-space-5)}form{gap:var(--office-space-3);display:grid}.apps{gap:var(--office-space-3);grid-template-columns:repeat(auto-fit,minmax(10em,1fr));display:grid}button,input{font:inherit;color:inherit;border:var(--office-border-width) solid var(--office-field-border);border-radius:var(--office-radius);background:var(--office-field-background);padding:var(--office-space-2) var(--office-space-3)}button{cursor:pointer}button:hover:not(:disabled){background:var(--office-selected)}button:disabled{opacity:.5;cursor:default}.app{text-align:start;justify-items:start;gap:var(--office-space-2);padding:var(--office-space-4);display:grid}.app-heading h2{flex:1}.badge{border-radius:var(--office-radius-md);width:2.6em;height:2.6em;color:var(--office-call-foreground);background:var(--office-file-other);font-weight:var(--office-font-weight-bold);place-items:center;display:grid}.badge[data-kind=docx]{background:var(--office-file-docx)}.badge[data-kind=xlsx]{background:var(--office-file-xlsx)}.badge[data-kind=pptx]{background:var(--office-file-pptx)}.badge[data-kind=vsdx]{background:var(--office-file-vsdx)}label{gap:var(--office-space-2);display:grid}input{min-width:0}.search-status[data-empty]{margin:0}small,.hint,section>p{color:var(--office-teams-text-subtle);line-height:1.5}small{display:block}.files{padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius);max-height:18em;margin:0;overflow:auto}.file{align-items:center;gap:var(--office-space-3);padding:var(--office-space-3);border-radius:var(--office-radius);cursor:pointer;display:flex}.file:has(input:checked){background:var(--office-teams-brand-subtle)}.file strong{overflow-wrap:anywhere}[role=alert]{color:var(--office-danger)}footer{justify-content:flex-end}.post-choice{align-items:center;gap:var(--office-space-2);display:flex}button.primary{color:var(--office-teams-brand-foreground);border-color:var(--office-teams-brand);background:var(--office-teams-brand)}button.primary:hover:not(:disabled){background:var(--office-teams-brand-hover)}:focus-visible{outline:var(--office-focus-width) solid var(--office-ring);outline-offset:var(--office-focus-offset)}@media (forced-colors:active){.file:has(input:checked){forced-color-adjust:none;color:highlighttext;background:highlight;border-color:highlight}}";

// src/teams/app/add-tab-dialog.ts
var APPS = [
  { id: "docx", label: "app.word", kind: "docx", letter: "W" },
  { id: "xlsx", label: "app.excel", kind: "xlsx", letter: "X" },
  { id: "pptx", label: "app.powerpoint", kind: "pptx", letter: "P" },
  { id: "vsdx", label: "app.visio", kind: "vsdx", letter: "V" },
  { id: "markdown", label: "app.markdown", kind: "markdown", letter: "M" },
  { id: "site", label: "app.site", kind: "website", letter: "H" },
  { id: "text", label: "app.text", kind: "text", letter: "T" },
  { id: "website", label: "app.website", kind: null, letter: "\u2197" }
], fileKey = (file) => JSON.stringify([file.messageId, file.name, file.url]), TeamsAddTabDialog = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(add_tab_dialog_default));
  static properties = {
    open: { type: Boolean },
    client: { attribute: false },
    channelId: { attribute: false },
    channelName: { attribute: false },
    files: { attribute: false },
    add: { attribute: false },
    app: { state: true },
    query: { state: true },
    selectedKey: { state: true },
    name: { state: true },
    url: { state: true },
    error: { state: true },
    postToChannel: { state: true }
  };
  owner = null;
  context = "";
  contextName = "";
  constructor() {
    super(), this.open = false, this.client = null, this.channelId = "", this.channelName = "", this.files = [], this.add = null, this.app = null, this.query = "", this.selectedKey = "", this.name = "", this.url = "", this.error = "", this.postToChannel = true;
  }
  willUpdate(changed) {
    changed.has("open") && this.open && (this.owner = this.client, this.context = this.channelId, this.contextName = this.channelName, this.app = null, this.query = "", this.selectedKey = "", this.name = "", this.url = "", this.error = "", this.postToChannel = true);
  }
  updated(changed) {
    let dialog = this.renderRoot.querySelector("dialog");
    if (this.open && !dialog.open ? dialog.showModal() : !this.open && dialog.open && dialog.close(), changed.has("app") && this.open) {
      let previousApp = changed.has("open") ? null : changed.get("app"), pickerTarget = previousApp ? `[data-app="${previousApp}"]` : "[data-first-app]";
      this.renderRoot.querySelector(this.app ? "[data-configure]" : pickerTarget)?.focus();
    }
  }
  close() {
    this.dispatchEvent(new CustomEvent("teams-add-tab-close", { bubbles: true, composed: true }));
  }
  /** The browser reports a close late: one that a reopened dialog has overtaken is not a close. */
  closed(event) {
    this.open && !event.currentTarget.open && this.close();
  }
  get current() {
    return !!this.owner && this.owner === this.client && this.context === this.channelId && this.owner.getState().selectedChannelId === this.context && this.owner.getState().channels.some((channel) => channel.id === this.context);
  }
  eligible(kind) {
    return this.files.filter(
      (file) => detectContentKind(file.name, file.mime) === kind && !!contentUrl(file.url, this.ownerDocument.baseURI)
    );
  }
  get selected() {
    let app = APPS.find((entry) => entry.id === this.app);
    return app?.kind ? this.eligible(app.kind).find((file) => fileKey(file) === this.selectedKey) : void 0;
  }
  availableLabel(kind) {
    return this.tn("addTab.sharedFiles", this.eligible(kind).length);
  }
  choose(app) {
    this.app = app, this.query = "", this.selectedKey = "", this.name = "", this.url = "", this.error = "";
  }
  submit(event) {
    if (event.preventDefault(), this.error = "", !this.current || !this.owner || !this.add) {
      this.error = this.t("addTab.channelChanged");
      return;
    }
    if (this.app === "website" && !contentUrl(this.url, this.ownerDocument.baseURI)) {
      this.error = this.t("addTab.invalidUrl");
      return;
    }
    let content = this.app === "website" ? { type: "website", url: this.url } : this.selected ? { type: "file", attachment: this.selected } : null;
    if (!content) {
      this.error = this.t("addTab.chooseShared");
      return;
    }
    this.add(this.name, content, this.context, this.owner, this.postToChannel) || (this.error = this.t("addTab.invalid"));
  }
  render() {
    let app = APPS.find((entry) => entry.id === this.app), files = app?.kind ? filterFiles(this.eligible(app.kind), this.query) : [];
    return html`<dialog
			aria-label=${this.t("addTab.title")}
			@cancel=${this.close}
			@close=${this.closed}
		>
			<header>
				<h1>${this.t("addTab.title")}</h1>
				<button type="button" aria-label=${this.t("addTab.close")} @click=${this.close}>×</button>
			</header>
			${app ? html`<form @submit=${this.submit}>
							<div class="app-heading">
								<span class="badge" data-kind=${app.kind ?? "other"}>${app.letter}</span>
								<h2>${this.t(app.label)}</h2>
								<button
									type="button"
									@click=${() => {
      this.app = null, this.error = "";
    }}
								>
									${this.t("common.back")}
								</button>
							</div>
							<label
								>${this.t("addTab.name")}<input
									data-configure
									name="name"
									maxlength="80"
									required
									.value=${this.name}
									@input=${(event) => {
      this.name = event.target.value, this.error = "";
    }}
							/></label>
							${app.kind ? html`<label
												>${this.t("addTab.searchFiles")}<input
													type="search"
													.value=${this.query}
													@input=${(event) => this.query = event.target.value}
											/></label>
											<fieldset class="files">
												<legend>${this.t("addTab.chooseFile")}</legend>
												${files.map(
      (file) => html`<label class="file"
															><input
																type="radio"
																name="shared-file"
																.value=${fileKey(file)}
																.checked=${this.selectedKey === fileKey(file)}
																@change=${() => {
        this.selectedKey = fileKey(file), this.name = file.name, this.error = "";
      }}
															/><span
																><strong>${file.name}</strong
																><small
																	>${this.t("addTab.sharedBy", { author: file.author })}</small
																></span
															></label
														>`
    )}
												<p class="hint search-status" role="status" ?data-empty=${files.length > 0}>
													${files.length ? nothing : this.query.trim() ? this.t("files.noMatch") : this.t("addTab.noFiles", { app: this.t(app.label) })}
												</p>
											</fieldset>
											${this.selected ? html`<p class="hint">${this.t("addTab.selected", { name: this.selected.name })}</p>` : this.selectedKey ? html`<p role="alert">${this.t("addTab.noLongerShared")}</p>` : nothing}` : html`<label
												>${this.t("addTab.websiteUrl")}<input
													type="url"
													required
													maxlength="2048"
													placeholder="https://example.com"
													.value=${this.url}
													@input=${(event) => {
      this.url = event.target.value, this.error = "";
    }}
											/></label>
											<p class="hint">${this.t("addTab.embedHint")}</p>`}
							${this.current ? nothing : html`<p role="alert">${this.t("addTab.channelChanged")}</p>`}
							${this.error ? html`<p role="alert">${this.error}</p>` : nothing}
							<label class="post-choice"
								><input
									type="checkbox"
									.checked=${this.postToChannel}
									@change=${(event) => this.postToChannel = event.target.checked}
								/>${this.t("addTab.postToChannel")}</label
							>
							<footer>
								<button type="button" @click=${this.close}>${this.t("common.cancel")}</button
								><button
									type="submit"
									class="primary"
									?disabled=${!this.current || !this.name.trim() || (app.kind ? !this.selected : !this.url.trim())}
								>
									${this.t("common.save")}
								</button>
							</footer>
						</form>` : html`<section>
							<h2>${this.t("addTab.chooseApp")}</h2>
							<p>${this.t("addTab.pinTo", { channel: this.contextName })}</p>
							<div class="apps">
								${APPS.map(
      (entry, index) => html`<button
											type="button"
											class="app"
											data-app=${entry.id}
											aria-label=${this.t("addTab.choose", { app: this.t(entry.label) })}
											?data-first-app=${index === 0}
											?autofocus=${index === 0}
											@click=${() => this.choose(entry.id)}
										>
											<span class="badge" data-kind=${entry.kind ?? "other"}>${entry.letter}</span
											><strong>${this.t(entry.label)}</strong>
											<small
												>${entry.kind ? this.availableLabel(entry.kind) : this.t("addTab.addAddress")}</small
											>
										</button>`
    )}
							</div>
							<p class="hint">${this.t("addTab.fileHint")}</p>
						</section>`}
		</dialog>`;
  }
}, defineTeamsAddTabDialog = definer("teams-add-tab-dialog", () => TeamsAddTabDialog);

export { TeamsAddTabDialog, defineTeamsAddTabDialog };
