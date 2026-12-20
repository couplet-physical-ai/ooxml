import { showOfficeServiceDialog } from './chunk-5BZ4E2YZ.js';
import { localAddIns } from './chunk-KT26QDBU.js';
import { ADD_IN_RUNTIME_CHANGED } from './chunk-N5B4LMLZ.js';
import { addInPreferences, ADD_IN_PREFERENCES_CHANGED } from './chunk-XWEBDG7R.js';
import { modalActiveElement } from './chunk-CNLG6MPB.js';
import { composedWithin } from './chunk-5M7LW5LN.js';
import { normalizeLocale } from 'ooxml-core/i18n';

var LOAD_ERRORS = {
  en: "Could not load add-ins.",
  fr: "Impossible de charger les compl\xE9ments.",
  de: "Add-Ins konnten nicht geladen werden.",
  es: "No se pudieron cargar los complementos.",
  "zh-CN": "\u65E0\u6CD5\u52A0\u8F7D\u52A0\u8F7D\u9879\u3002",
  ja: "\u30A2\u30C9\u30A4\u30F3\u3092\u8AAD\u307F\u8FBC\u3081\u307E\u305B\u3093\u3067\u3057\u305F\u3002",
  ko: "\uCD94\uAC00 \uAE30\uB2A5\uC744 \uBD88\uB7EC\uC624\uC9C0 \uBABB\uD588\uC2B5\uB2C8\uB2E4."
}, LOAD_ERROR_LOCALES = Object.keys(LOAD_ERRORS), RESTORE = /* @__PURE__ */ Symbol.for("office-ui.mounted-add-in-restore"), OPENING = /* @__PURE__ */ Symbol.for("office-ui.add-ins-opening"), OPEN_DIALOG = /* @__PURE__ */ Symbol.for("office-ui.add-ins-open-dialog");
function addInScopes(host, opener) {
  let scopes = [], start = opener instanceof HTMLElement && composedWithin(opener, host) ? opener : host;
  for (let current = start; current; ) {
    scopes.push(current);
    let parent = current instanceof ShadowRoot ? current.host : current.parentNode;
    current = parent instanceof HTMLElement || parent instanceof ShadowRoot ? parent : null;
  }
  return scopes;
}
async function defineOfficeAddInsDialog(registry = globalThis.customElements) {
  if (!registry) return;
  let { defineAddInsDialog } = await import('./add-ins-dialog-JEYDMXTD.js');
  defineAddInsDialog(registry);
}
function mountedAddInRestore(host) {
  return host[RESTORE];
}
function watchOfficeAddIns(host, t, product, locale, selection, syncTabs) {
  let scopes = addInScopes(host, host.querySelector("office-ui-ribbon, pptx-ui-ribbon-tabs")), listeners = new AbortController(), pending, activeStore = addInPreferences(scopes), runtimeRefresh, options = () => ({
    host,
    mode: "myAddIns",
    t,
    product,
    manifestLocale: locale(),
    scopes,
    ...selection && { selection },
    ...syncTabs && { syncTabs }
  }), restore = () => {
    pending?.abort(), delete host[RESTORE];
    let store = addInPreferences(scopes), changed = activeStore !== store;
    if (changed && (activeStore = store, localAddIns(host).clear(), host.querySelector("office-ui-add-in-pane")?.remove(), host[OPEN_DIALOG]?.deref()?.remove(), delete host[OPEN_DIALOG]), !store && !changed && !localAddIns(host).size) return;
    runtimeRefresh?.abort();
    let { signal } = pending = new AbortController();
    host[RESTORE] = (async () => {
      let files = store ? await store.read(product) : [];
      if (signal.aborted || !changed && !files.length && !localAddIns(host).size) return;
      let { restoreMountedAddIns } = await import('./add-ins-session-ZVH25WMS.js');
      await restoreMountedAddIns(options(), signal, files, changed);
    })(), host[RESTORE].catch(() => {
    });
  }, refreshRuntime = () => {
    if (runtimeRefresh?.abort(), !localAddIns(host).size && !host[RESTORE]) return;
    let { signal } = runtimeRefresh = new AbortController();
    (async () => {
      if (await host[RESTORE], signal.aborted) return;
      let { refreshMountedAddIns } = await import('./add-ins-session-ZVH25WMS.js');
      await refreshMountedAddIns(options(), signal);
    })().catch(() => {
    });
  };
  for (let scope of scopes)
    scope.addEventListener(ADD_IN_PREFERENCES_CHANGED, restore, { signal: listeners.signal }), scope.addEventListener(ADD_IN_RUNTIME_CHANGED, refreshRuntime, { signal: listeners.signal });
  return restore(), () => {
    listeners.abort(), runtimeRefresh?.abort(), pending?.abort(), delete host[RESTORE];
  };
}
async function openOfficeAddIns(host, mode, t, product, locale, selection, syncTabs, dialogParent = host) {
  let pending = host;
  if (pending[OPENING] || pending[OPEN_DIALOG]?.deref()?.isConnected) return;
  let opener = modalActiveElement(host.ownerDocument), scopes = addInScopes(host, opener), restore = addInReturnFocus(opener);
  pending[OPENING] = true;
  try {
    let { mountAddInsDialog } = await import('./add-ins-dialog-JEYDMXTD.js');
    if (host.isConnected && dialogParent.isConnected) {
      let dialog = mountAddInsDialog(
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
      dialog && (pending[OPEN_DIALOG] = new WeakRef(dialog));
    }
  } catch {
    if (!host.isConnected || !dialogParent.isConnected) return;
    let dialog = showOfficeServiceDialog(dialogParent, t("Office Add-ins"), t("Close"));
    pending[OPEN_DIALOG] = new WeakRef(dialog), dialog.setAttribute("data-office-add-ins-fallback", "");
    let status = host.ownerDocument.createElement("p");
    status.setAttribute("role", "status"), status.textContent = LOAD_ERRORS[normalizeLocale(locale, LOAD_ERROR_LOCALES, "en")], dialog.append(status), dialog.addEventListener("office-dialog-closed", (event) => {
      event.target === dialog && restore();
    }), dialog.show();
  } finally {
    delete pending[OPENING];
  }
}
function addInReturnFocus(opener) {
  let root = opener?.getRootNode(), control = root instanceof ShadowRoot && root.host instanceof HTMLElement ? root.host : opener, group = control?.closest("[data-ribbon-group], .ribbon-group"), collapsed = control?.closest(".ribbon-overflow-panel")?.parentElement?.querySelector(
    '.ribbon-overflow-button[aria-expanded="true"]'
  );
  return () => {
    if (opener instanceof HTMLElement && opener.isConnected && (opener.focus({ preventScroll: true }), modalActiveElement(opener.ownerDocument) === opener))
      return;
    if (collapsed?.isConnected && collapsed.getClientRects().length) {
      collapsed.focus({ preventScroll: true });
      return;
    }
    (group?.querySelector(
      ':scope > .ribbon-overflow-button, :scope > [data-pptx-chrome="ribbon-collapse"]'
    ) ?? group?.shadowRoot?.querySelector("button.face"))?.focus({ preventScroll: true });
  };
}

export { defineOfficeAddInsDialog, mountedAddInRestore, openOfficeAddIns, watchOfficeAddIns };
