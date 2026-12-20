import { addInPreferences, ADD_IN_PREFERENCES_CHANGED, localAddIns } from './chunk-MNEZYV7R.mjs';
import { ADD_IN_RUNTIME_CHANGED } from './chunk-WK3CT4IH.mjs';
import { defineDialog } from './chunk-BTTTFDZY.mjs';
import { modalActiveElement } from './chunk-SC6PWKD6.mjs';
import { composedWithin } from './chunk-YHPDOBDI.mjs';
import { normalizeLocale } from 'ooxml-core/i18n';

// src/dialog/office-service-dialog.ts
function showOfficeServiceDialog(host, heading, closeLabel) {
  const doc = host.ownerDocument;
  defineDialog(doc.defaultView?.customElements);
  const dialog = doc.createElement("office-ui-dialog");
  dialog.heading = heading;
  dialog.closeLabel = closeLabel;
  dialog.style.setProperty("z-index", "1201");
  dialog.addEventListener("office-dialog-closed", (event) => {
    if (event.target === dialog) dialog.remove();
  });
  host.append(dialog);
  return dialog;
}
function officeServiceLink(doc, label, url) {
  const link = doc.createElement("a");
  link.textContent = label;
  link.href = url;
  link.target = "_blank";
  link.rel = "noopener noreferrer";
  return link;
}

// src/ribbon/add-in-dialog.ts
var LOAD_ERRORS = {
  en: "Could not load add-ins.",
  fr: "Impossible de charger les compl\xE9ments.",
  de: "Add-Ins konnten nicht geladen werden.",
  es: "No se pudieron cargar los complementos.",
  "zh-CN": "\u65E0\u6CD5\u52A0\u8F7D\u52A0\u8F7D\u9879\u3002",
  ja: "\u30A2\u30C9\u30A4\u30F3\u3092\u8AAD\u307F\u8FBC\u3081\u307E\u305B\u3093\u3067\u3057\u305F\u3002",
  ko: "\uCD94\uAC00 \uAE30\uB2A5\uC744 \uBD88\uB7EC\uC624\uC9C0 \uBABB\uD588\uC2B5\uB2C8\uB2E4."
};
var LOAD_ERROR_LOCALES = Object.keys(LOAD_ERRORS);
var RESTORE = /* @__PURE__ */ Symbol.for("office-ui.mounted-add-in-restore");
var OPENING = /* @__PURE__ */ Symbol.for("office-ui.add-ins-opening");
var OPEN_DIALOG = /* @__PURE__ */ Symbol.for("office-ui.add-ins-open-dialog");
function addInScopes(host, opener) {
  const scopes = [];
  const start = opener instanceof HTMLElement && composedWithin(opener, host) ? opener : host;
  for (let current = start; current; ) {
    scopes.push(current);
    const parent = current instanceof ShadowRoot ? current.host : current.parentNode;
    current = parent instanceof HTMLElement || parent instanceof ShadowRoot ? parent : null;
  }
  return scopes;
}
function officeAddInsMount(control) {
  const editor = control.closest("[data-pptx-editor-chrome], [data-pptx-viewer]");
  if (editor) return editor;
  const root = control.getRootNode();
  return root instanceof ShadowRoot ? root : control.parentElement;
}
function mountedAddInRestore(host) {
  return host[RESTORE];
}
function watchOfficeAddIns(host, t, product, locale, selection, syncTabs) {
  const scopes = addInScopes(host, host.querySelector("office-ui-ribbon, pptx-ui-ribbon-tabs"));
  const listeners = new AbortController();
  let pending;
  let activeStore = addInPreferences(scopes);
  let runtimeRefresh;
  const options = () => ({
    host,
    mode: "myAddIns",
    t,
    product,
    manifestLocale: locale(),
    scopes,
    ...selection && { selection },
    ...syncTabs && { syncTabs }
  });
  const restore = () => {
    pending?.abort();
    delete host[RESTORE];
    const store = addInPreferences(scopes);
    const changed = activeStore !== store;
    if (changed) {
      activeStore = store;
      localAddIns(host).clear();
      host.querySelector("office-ui-add-in-pane")?.remove();
      host[OPEN_DIALOG]?.deref()?.remove();
      delete host[OPEN_DIALOG];
    }
    if (!store && !changed && !localAddIns(host).size) return;
    runtimeRefresh?.abort();
    const { signal } = pending = new AbortController();
    host[RESTORE] = (async () => {
      const files = store ? await store.read(product) : [];
      if (signal.aborted || !changed && !files.length && !localAddIns(host).size) return;
      const { restoreMountedAddIns } = await import('./add-ins-session-UQRXEJPR.mjs');
      await restoreMountedAddIns(options(), signal, files, changed);
    })();
    void host[RESTORE].catch(() => {
    });
  };
  const refreshRuntime = () => {
    runtimeRefresh?.abort();
    if (!localAddIns(host).size && !host[RESTORE]) return;
    const { signal } = runtimeRefresh = new AbortController();
    void (async () => {
      await host[RESTORE];
      if (signal.aborted) return;
      const { refreshMountedAddIns } = await import('./add-ins-session-UQRXEJPR.mjs');
      await refreshMountedAddIns(options(), signal);
    })().catch(() => {
    });
  };
  for (const scope of scopes) {
    scope.addEventListener(ADD_IN_PREFERENCES_CHANGED, restore, { signal: listeners.signal });
    scope.addEventListener(ADD_IN_RUNTIME_CHANGED, refreshRuntime, { signal: listeners.signal });
  }
  restore();
  return () => {
    listeners.abort();
    runtimeRefresh?.abort();
    pending?.abort();
    delete host[RESTORE];
  };
}
async function openOfficeAddIns(host, mode, t, product, locale, selection, syncTabs, dialogParent = host) {
  const pending = host;
  if (pending[OPENING] || pending[OPEN_DIALOG]?.deref()?.isConnected) return;
  const opener = modalActiveElement(host.ownerDocument);
  const scopes = addInScopes(host, opener);
  const restore = addInReturnFocus(opener);
  pending[OPENING] = true;
  try {
    const { mountAddInsDialog } = await import('./add-ins-dialog-MRVNLYND.mjs');
    if (host.isConnected && dialogParent.isConnected) {
      const dialog = mountAddInsDialog(
        {
          host,
          mode,
          t,
          product,
          manifestLocale: locale,
          scopes,
          ...selection && { selection },
          ...syncTabs && { syncTabs }
        },
        restore,
        dialogParent
      );
      if (dialog) pending[OPEN_DIALOG] = new WeakRef(dialog);
    }
  } catch {
    if (!host.isConnected || !dialogParent.isConnected) return;
    const dialog = showOfficeServiceDialog(dialogParent, t("Office Add-ins"), t("Close"));
    pending[OPEN_DIALOG] = new WeakRef(dialog);
    dialog.setAttribute("data-office-add-ins-fallback", "");
    const status = host.ownerDocument.createElement("p");
    status.setAttribute("role", "status");
    status.textContent = LOAD_ERRORS[normalizeLocale(locale, LOAD_ERROR_LOCALES, "en")];
    dialog.append(status);
    dialog.addEventListener("office-dialog-closed", (event) => {
      if (event.target === dialog) restore();
    });
    dialog.show();
  } finally {
    delete pending[OPENING];
  }
}
function addInReturnFocus(opener) {
  const root = opener?.getRootNode();
  const control = root instanceof ShadowRoot && root.host instanceof HTMLElement ? root.host : opener;
  const group = control?.closest("[data-ribbon-group], .ribbon-group");
  const pop = control?.closest(".ribbon-overflow-panel");
  const collapsed = pop?.parentElement?.querySelector(
    '.ribbon-overflow-button[aria-expanded="true"]'
  );
  return () => {
    if (opener instanceof HTMLElement && opener.isConnected) {
      opener.focus({ preventScroll: true });
      if (modalActiveElement(opener.ownerDocument) === opener) return;
    }
    if (collapsed?.isConnected && collapsed.getClientRects().length) {
      collapsed.focus({ preventScroll: true });
      return;
    }
    const face = group?.querySelector(
      ':scope > .ribbon-overflow-button, :scope > [data-pptx-chrome="ribbon-collapse"]'
    ) ?? group?.shadowRoot?.querySelector("button.face");
    face?.focus({ preventScroll: true });
  };
}

export { mountedAddInRestore, officeAddInsMount, officeServiceLink, openOfficeAddIns, showOfficeServiceDialog, watchOfficeAddIns };
