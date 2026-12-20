import { prefetchLinkId, settlePrefetchedWebfonts } from './chunk-47WTSTKU.js';
import { defineButton, defineSignatureStatus, defineShareDialog, shareDialogLabels } from './chunk-H3QEETLK.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';

// src/detached-styles.ts
var pending = /* @__PURE__ */ new WeakMap(), sheets = /* @__PURE__ */ new WeakMap();
function releaseDetachedStyles(element) {
  let doc = element.ownerDocument, view = doc.defaultView;
  if (!view) return;
  let removed = pending.get(doc);
  if (!removed) {
    let waiting = /* @__PURE__ */ new Set();
    pending.set(doc, removed = waiting), view.setTimeout(() => {
      pending.delete(doc), [...waiting].some((node) => !node.isConnected) && changeStyles(doc, view);
    });
  }
  removed.add(element);
}
function changeStyles(doc, view) {
  if (!("adoptedStyleSheets" in doc) || typeof view.CSSStyleSheet != "function") return;
  let sheet = sheets.get(doc);
  if (!sheet) {
    try {
      sheet = new view.CSSStyleSheet();
    } catch {
      return;
    }
    sheets.set(doc, sheet);
  }
  doc.adoptedStyleSheets.includes(sheet) || (doc.adoptedStyleSheets = [...doc.adoptedStyleSheets, sheet]), sheet.replaceSync(sheet.cssRules.length ? "" : ":not(*) {}");
}

// src/files/recover-dialog.ts
var RecoverDialog = class {
  constructor(root, done, locale = () => {
  }, translate = (text) => text, heading = "Recover Drawing", restored = "Restored {name}. Save a copy to keep it.") {
    this.done = done;
    this.locale = locale;
    this.translate = translate;
    this.heading = heading;
    this.restored = restored;
    defineButton(), defineDialog();
    let doc = root.ownerDocument;
    this.dialog = doc.createElement("office-ui-dialog"), this.dialog.className = "recover-dialog", this.#message = doc.createElement("p"), this.dialog.append(this.#message);
    for (let [name, command] of [
      ["Keep for later", "later"],
      ["Discard", "discard"],
      ["Restore", "restore"]
    ]) {
      let button = doc.createElement("office-ui-button");
      button.slot = "footer", button.dataset.recoveryLabel = name, button.setAttribute("command", `recover-${command}`), button.addEventListener("office-command", () => {
        this.#choose(command);
      }), this.dialog.append(button);
    }
    root.append(this.dialog);
  }
  done;
  locale;
  translate;
  heading;
  restored;
  dialog;
  #message;
  #offer;
  show(offer) {
    this.#offer = offer;
    let when = new Date(offer.savedAt).toLocaleString(this.locale());
    this.dialog.setAttribute("heading", this.translate(this.heading));
    for (let button of this.dialog.querySelectorAll("[data-recovery-label]"))
      button.setAttribute("label", this.translate(button.dataset.recoveryLabel ?? ""));
    this.#message.textContent = this.translate(
      "A copy of {name} with unsaved changes was kept on this device on {time}. Restore it?"
    ).replace(/\{(name|time)\}/g, (_, key) => key === "name" ? offer.name : when), this.dialog.show();
  }
  close() {
    this.#offer = void 0, this.dialog.open && this.dialog.close();
  }
  async #choose(choice) {
    let offer = this.#offer;
    if (this.#offer = void 0, this.dialog.close(), !(!offer || choice === "later"))
      try {
        choice === "restore" ? (await offer.restore(), this.done(this.translate(this.restored).replace("{name}", () => offer.name))) : (await offer.discard(), this.done(
          this.translate("Discarded the kept copy of {name}.").replace("{name}", () => offer.name)
        ));
      } catch (error) {
        this.done(
          error instanceof Error ? error.message : this.translate("The kept copy could not be restored."),
          true
        );
      }
  }
};

// src/notices/signature-chrome.ts
function signaturePanel(doc, summary, locale) {
  if (!summary || summary.state === "unsigned") return [];
  defineSignatureStatus();
  let panel = doc.createElement("office-ui-signature-status");
  return panel.variant = "panel", panel.locale = locale, panel.summary = summary, panel.dataset.testid = "signature-panel", [panel];
}
function createSignatureChrome(doc, open) {
  defineSignatureStatus();
  let make = (variant) => {
    let element = doc.createElement("office-ui-signature-status");
    return element.variant = variant, element.dataset.testid = `signature-${variant}`, element.addEventListener("office-signature-activate", () => {
      element.noActivate || open();
    }), element;
  }, badge = make("badge"), notice = make("notice"), shown, dismissed = false;
  return notice.addEventListener("office-signature-dismiss", () => {
    dismissed = true, notice.summary = void 0;
  }), {
    badge,
    notice,
    update(summary, locale) {
      summary !== shown && (dismissed = false), shown = summary, badge.locale = notice.locale = locale, badge.summary = summary, notice.summary = dismissed ? void 0 : summary;
    },
    setActivatable(activatable) {
      badge.noActivate = notice.noActivate = !activatable;
    }
  };
}

// src/fonts/webfonts-lazy.ts
var OFF = { href: null, families: [], unavailable: [], timedOut: false }, request;
function loadRequest() {
  return request ??= import('./webfont-request-MQ5JFEEB.js').catch((error) => {
    throw request = void 0, error;
  });
}
function prefetchWebfontsLazily(options, currentBase) {
  if (options.base === null) {
    options.document.getElementById(prefetchLinkId(options.linkId))?.remove();
    return;
  }
  loadRequest().then(
    (m) => {
      currentBase() === options.base && m.prefetchWebfonts(options);
    },
    () => {
    }
  );
}
async function prepareWebfontsLazily(options, currentBase) {
  if (options.base === null)
    return settlePrefetchedWebfonts(options.document, options.linkId, null), OFF;
  try {
    let request2 = await loadRequest();
    return currentBase() !== options.base ? OFF : await request2.prepareWebfonts(options);
  } catch {
    return OFF;
  }
}

// src/dialog/share-controller.ts
var message = (cause) => cause instanceof Error ? cause.message : String(cause);
function attachShareDialog(setup) {
  let doc = setup.container.ownerDocument ?? setup.container;
  defineShareDialog(doc.defaultView?.customElements);
  let element = doc.createElement("office-ui-share-dialog");
  element.roomPrefix = setup.roomPrefix;
  let relocalize = () => {
    let locale = setup.locale?.(), labels = shareDialogLabels(locale);
    element.labels = labels, element.note = setup.note?.(locale) ?? "";
  }, refresh = () => {
    element.state = setup.host.state();
  };
  return element.addEventListener("office-share-start", (event) => {
    let { options } = event.detail;
    element.error = "";
    try {
      Promise.resolve(setup.host.start(options)).then(refresh).catch((cause) => {
        element.error = message(cause), refresh();
      });
    } catch (cause) {
      element.error = message(cause);
    }
    refresh();
  }), element.addEventListener("office-share-stop", () => {
    element.error = "";
    try {
      setup.host.stop();
    } catch (cause) {
      element.error = message(cause);
    }
    refresh();
  }), setup.container.append(element), relocalize(), refresh(), {
    element,
    open(invitation = "") {
      relocalize(), refresh(), element.defaults = setup.defaults?.() ?? {}, element.invitation = invitation, element.error = "", element.open = true;
    },
    refresh,
    relocalize,
    destroy() {
      element.remove();
    }
  };
}

// src/embedding/own-clipboard.ts
var OWN_CLIPBOARD = 'office-ui-find-bar, input[type="search"], [data-backstage-page^="host."]';
function hasOwnClipboard(event) {
  return event.composedPath().some((node) => node instanceof Element && !!node.closest(OWN_CLIPBOARD));
}
function refuseDragOut(event, own) {
  let data = event.dataTransfer;
  if (!data) return;
  let types = [...data.types];
  if (!types.some(own) || types.includes("Files")) {
    event.preventDefault();
    return;
  }
  for (let type of types) own(type) || data.clearData(type);
}

// src/files/connected-services-labels.ts
function connectedServicesLabels(t) {
  return {
    heading: t("Connected services"),
    description: t("Link your storage to open and save files from every app."),
    notConnected: t("Not connected"),
    connect: t("Connect"),
    disconnect: t("Disconnect"),
    managed: t("Managed by your organization"),
    failed: t("Could not update {provider}. Try again.")
  };
}

export { RecoverDialog, attachShareDialog, connectedServicesLabels, createSignatureChrome, hasOwnClipboard, prefetchWebfontsLazily, prepareWebfontsLazily, refuseDragOut, releaseDetachedStyles, signaturePanel };
