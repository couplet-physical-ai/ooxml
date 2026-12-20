import { sameRecoveryVersion } from './chunk-YCUAR3BN.js';
export { setOfficeAddInPreferences } from './chunk-XWEBDG7R.js';
import { cloudFileKind } from 'ooxml-core/embedding';

// src/suite/tab-state.ts
var EMPTY_SUITE_STATE = { tabs: [], active: null };
function parseSuiteState(value) {
  if (!value || typeof value != "object") return EMPTY_SUITE_STATE;
  let raw = value;
  if (!Array.isArray(raw.tabs)) return EMPTY_SUITE_STATE;
  let tabs = [];
  for (let item of raw.tabs) {
    if (!item || typeof item != "object") continue;
    let { id, app, framework, pinned } = item;
    typeof id != "string" || typeof app != "string" || typeof framework != "string" || tabs.some((tab) => tab.id === id) || tabs.push({ id, app, framework, pinned: pinned === true });
  }
  let active = tabs.some((tab) => tab.id === raw.active) ? raw.active : null;
  return { tabs: pinnedFirst(tabs), active };
}
function openSuiteTab(state, app, framework, id) {
  return { tabs: [...state.tabs, { id, app, framework, pinned: false }], active: id };
}
function activateSuiteTab(state, id) {
  return { tabs: state.tabs, active: id && state.tabs.some((t) => t.id === id) ? id : null };
}
function closeSuiteTab(state, id) {
  let index = state.tabs.findIndex((tab) => tab.id === id);
  if (index < 0) return state;
  let tabs = state.tabs.filter((tab) => tab.id !== id);
  if (state.active !== id) return { tabs, active: state.active };
  let next = tabs[index] ?? tabs[index - 1];
  return { tabs, active: next ? next.id : null };
}
function setSuiteTabFramework(state, id, framework) {
  return {
    tabs: state.tabs.map((tab) => tab.id === id ? { ...tab, framework } : tab),
    active: state.active
  };
}
function suiteTabTitles(tabs, nameOf) {
  let seen = /* @__PURE__ */ new Map(), titles = /* @__PURE__ */ new Map();
  for (let tab of tabs) {
    let count = (seen.get(tab.app) ?? 0) + 1;
    seen.set(tab.app, count), titles.set(tab.id, count === 1 ? nameOf(tab.app) : `${nameOf(tab.app)} ${count}`);
  }
  return titles;
}
function newSuiteTabId(tabs) {
  let n = tabs.length + 1;
  for (; tabs.some((tab) => tab.id === `t${n}`); ) n++;
  return `t${n}`;
}
function pinnedFirst(tabs) {
  return [...tabs.filter((t) => t.pinned), ...tabs.filter((t) => !t.pinned)];
}
function pinSuiteTab(state, id, pinned) {
  let tab = state.tabs.find((t) => t.id === id);
  if (!tab || tab.pinned === pinned) return state;
  let rest = state.tabs.filter((t) => t.id !== id), moved = { ...tab, pinned }, pinnedCount = rest.filter((t) => t.pinned).length;
  return rest.splice(pinnedCount, 0, moved), { tabs: rest, active: state.active };
}
function moveSuiteTab(state, id, beforeId) {
  let tab = state.tabs.find((t) => t.id === id);
  if (!tab || beforeId === id) return state;
  let rest = state.tabs.filter((t) => t.id !== id), pinnedCount = rest.filter((t) => t.pinned).length, wanted = beforeId === null ? rest.length : rest.findIndex((t) => t.id === beforeId);
  if (wanted < 0) return state;
  let index = tab.pinned ? Math.min(wanted, pinnedCount) : Math.max(wanted, pinnedCount);
  return rest.splice(index, 0, tab), { tabs: rest, active: state.active };
}
function without(state, keep, anchor) {
  let tabs = state.tabs.filter(keep);
  return { tabs, active: tabs.some((t) => t.id === state.active) ? state.active : anchor };
}
function closeOtherSuiteTabs(state, id) {
  return without(state, (t) => t.id === id || t.pinned, id);
}
function closeSuiteTabsToRight(state, id) {
  let at = state.tabs.findIndex((t) => t.id === id);
  return at < 0 ? state : without(state, (t, i) => i <= at || t.pinned, id);
}

// src/suite/document-store-db.ts
var DOCUMENTS = "documents", INFO_STORE = "info", RECOVERY_STORE = "recovery";
function infoRecord(doc) {
  let { bytes, cloud, ...rest } = doc, info = { ...rest, size: bytes.length };
  if (cloud) {
    let { baseline: _baseline, ...source } = cloud;
    info.cloud = source;
  }
  return info;
}
function openDocumentDatabase(name) {
  return new Promise((resolve, reject) => {
    let request = indexedDB.open(name, 4);
    request.onupgradeneeded = (event) => {
      let db = request.result, has = (store) => db.objectStoreNames.contains(store);
      if (has(DOCUMENTS) || db.createObjectStore(DOCUMENTS, { keyPath: "id" }), has(RECOVERY_STORE) || db.createObjectStore(RECOVERY_STORE, { keyPath: "id" }), has("cloud") && db.deleteObjectStore("cloud"), has(INFO_STORE)) return;
      let info = db.createObjectStore(INFO_STORE, { keyPath: "id" });
      if (event.oldVersion < 1) return;
      let cursor = request.transaction.objectStore(DOCUMENTS).openCursor();
      cursor.onsuccess = () => {
        let entry = cursor.result;
        entry && (info.put(infoRecord(entry.value)), entry.continue());
      };
    }, request.onsuccess = () => resolve(request.result), request.onerror = () => reject(request.error);
  });
}

// src/suite/document-store.ts
function suiteFileKind(name) {
  let kind = cloudFileKind(name);
  if (kind) return kind;
  throw new Error("Choose a Word, Excel, PowerPoint or Visio document.");
}
function cloudSource(source, bytes) {
  let { driveId, itemId, parentId, name, eTag, kind, access } = source.file, pending = bytes.length !== source.baseline.length || bytes.some((value, i) => value !== source.baseline[i]);
  if (pending && access !== "write") throw new Error("This connected document is read-only.");
  let file = source.providerId && source.providerId !== "onedrive" ? structuredClone(source.file) : {
    name,
    kind,
    access,
    ...driveId ? { driveId } : {},
    ...itemId ? { itemId } : {},
    ...eTag ? { eTag } : {},
    ...parentId ? { parentId } : {}
  };
  for (let key of ["webUrl", "accessToken", "refreshToken", "downloadUrl"]) delete file[key];
  return {
    ...source.providerId ? { providerId: source.providerId } : {},
    ...source.providerLabel ? { providerLabel: source.providerLabel } : {},
    file,
    // IndexedDB structured-clones the record when it is put, so no defensive copy is needed here.
    baseline: source.baseline,
    pending
  };
}
var SuiteDocumentStore = class {
  db;
  constructor(name = "ooxml-suite-documents") {
    this.db = openDocumentDatabase(name);
  }
  /**
   * Every document with its bytes. Prefer `listInfo()`, which reads no bytes, and `get(id)` for
   * the one document that is opened.
   */
  async list() {
    let db = await this.db;
    return new Promise((resolve, reject) => {
      let request = db.transaction(DOCUMENTS).objectStore(DOCUMENTS).getAll();
      request.onsuccess = () => resolve(request.result), request.onerror = () => reject(request.error);
    });
  }
  /** The library without reading any document bytes (see `SuiteDocumentInfo`). */
  async listInfo() {
    let db = await this.db;
    return new Promise((resolve, reject) => {
      let request = db.transaction(INFO_STORE).objectStore(INFO_STORE).getAll();
      request.onsuccess = () => resolve(request.result), request.onerror = () => reject(request.error);
    });
  }
  /** Connected documents without reading any document bytes (see `SuiteCloudRecord`). */
  async listCloud() {
    return (await this.listInfo()).flatMap(
      ({ id, name, kind, revision, cloud }) => cloud ? [{ id, name, kind, revision, cloud }] : []
    );
  }
  async get(id) {
    let db = await this.db;
    return new Promise((resolve, reject) => {
      let request = db.transaction(DOCUMENTS).objectStore(DOCUMENTS).get(id);
      request.onsuccess = () => request.result ? resolve(request.result) : reject(new Error("Document not found")), request.onerror = () => reject(request.error);
    });
  }
  /** Bind recovery to a library file and its current saved revision, independent of its name. */
  recovery(id, revision) {
    let use = async (mode, work) => {
      let expected = revision(), db = await this.db;
      return new Promise((resolve, reject) => {
        let tx = db.transaction([INFO_STORE, RECOVERY_STORE], mode), info = tx.objectStore(INFO_STORE).get(id), result;
        info.onsuccess = () => {
          info.result?.revision === expected && expected === revision() && (result = work(tx.objectStore(RECOVERY_STORE), expected));
        }, tx.oncomplete = () => resolve(result?.result), tx.onabort = () => reject(tx.error);
      });
    };
    return {
      readRecovery: async (name) => {
        let source = revision(), entry = await use("readonly", (store) => store.get(id));
        if (!(!entry || source !== revision()))
          return {
            id: name,
            bytes: entry.bytes,
            savedAt: entry.savedAt,
            ...entry.requiresCopy || entry.revision !== source ? { requiresCopy: true } : {}
          };
      },
      writeRecovery: async (entry) => {
        await use(
          "readwrite",
          (store, source) => store.put({ ...entry, id, revision: source })
        );
      },
      clearRecovery: async () => {
        await use("readwrite", (store) => store.delete(id));
      },
      replaceRecovery: async (_name, expected, next) => {
        let replaced = false;
        return await use("readwrite", (store, source) => {
          let request = store.get(id);
          return request.onsuccess = () => {
            let current = request.result;
            sameRecoveryVersion(current, expected) && (next ? store.put({ ...next, id, revision: source }) : store.delete(id), replaced = true);
          }, request;
        }), replaced;
      }
    };
  }
  async create(name, bytes, extra = {}) {
    let doc = {
      id: crypto.randomUUID(),
      name,
      kind: suiteFileKind(name),
      bytes,
      revision: 1,
      modified: Date.now(),
      ...extra
    };
    return await this.commit([{ document: doc, expected: 0 }]), doc;
  }
  /** Remove one library copy and cached embedded children atomically. Returns snapshots for Undo. */
  async remove(id, expected) {
    let db = await this.db;
    return new Promise((resolve, reject) => {
      let tx = db.transaction([DOCUMENTS, INFO_STORE, RECOVERY_STORE], "readwrite"), records = tx.objectStore(DOCUMENTS), index = tx.objectStore(INFO_STORE), removed = [], failure;
      tx.oncomplete = () => resolve(removed), tx.onabort = () => reject(failure ?? tx.error ?? new Error("Removal failed"));
      let request = index.getAll();
      request.onsuccess = () => {
        let all = request.result;
        if (all.find((d) => d.id === id)?.revision !== expected) {
          failure = new Error("This file changed in another session. Refresh before removing it."), tx.abort();
          return;
        }
        let ids = /* @__PURE__ */ new Set([id]), count = 0;
        for (; count !== ids.size; ) {
          count = ids.size;
          for (let doc of all) doc.parent && ids.has(doc.parent.id) && ids.add(doc.id);
        }
        for (let doc of all) {
          if (!ids.has(doc.id)) continue;
          let read = records.get(doc.id);
          read.onsuccess = () => {
            read.result && removed.push(read.result), records.delete(doc.id), index.delete(doc.id), tx.objectStore(RECOVERY_STORE).delete(doc.id);
          };
        }
      };
    });
  }
  /** All replacements succeed together, including child and parent when saving an embedding. */
  async commit(changes) {
    changes = changes.map(({ document, expected }) => ({
      document: document.cloud ? { ...document, cloud: cloudSource(document.cloud, document.bytes) } : document,
      expected
    }));
    let db = await this.db;
    return new Promise((resolve, reject) => {
      let tx = db.transaction([DOCUMENTS, INFO_STORE], "readwrite"), records = tx.objectStore(DOCUMENTS), index = tx.objectStore(INFO_STORE), failure;
      tx.oncomplete = () => resolve(), tx.onabort = () => reject(failure ?? tx.error ?? new Error("Save failed"));
      for (let { document, expected } of changes) {
        let request = records.get(document.id);
        request.onsuccess = () => {
          if ((request.result?.revision ?? 0) !== expected) {
            failure = new Error(
              `${document.name} changed in another session. Reopen it before saving.`
            ), tx.abort();
            return;
          }
          records.put(document), index.put(infoRecord(document));
        };
      }
    });
  }
};

// src/suite/attachment-store.ts
var SuiteAttachmentStore = class {
  db;
  constructor(name = "ooxml-suite-attachments") {
    this.db = new Promise((resolve, reject) => {
      let request = indexedDB.open(name, 1);
      request.onupgradeneeded = () => request.result.createObjectStore("files", { keyPath: "id" }), request.onsuccess = () => resolve(request.result), request.onerror = () => reject(request.error);
    });
  }
  async create(name, mime, bytes) {
    let file = { id: crypto.randomUUID(), name, mime, bytes }, db = await this.db;
    return await new Promise((resolve, reject) => {
      let tx = db.transaction("files", "readwrite");
      tx.objectStore("files").put(file), tx.oncomplete = () => resolve(), tx.onabort = () => reject(tx.error ?? new Error("The attachment could not be stored."));
    }), file;
  }
  async get(id) {
    let db = await this.db;
    return new Promise((resolve, reject) => {
      let request = db.transaction("files").objectStore("files").get(id);
      request.onsuccess = () => request.result ? resolve(request.result) : reject(new Error("This attachment is not available in the current local profile.")), request.onerror = () => reject(request.error);
    });
  }
};

// src/suite/add-in-preferences-store.ts
function createAddInPreferencesStore(name) {
  let store, load = () => store ??= import('./add-in-preferences-idb-IQM3AGTH.js').then(
    (idb) => idb.createAddInPreferencesStore(name)
  );
  return {
    read: async (host) => (await load()).read(host),
    write: async (host, id, bytes) => (await load()).write(host, id, bytes)
  };
}

// src/suite/building-blocks-store.ts
function createBuildingBlocksStore(name) {
  let store, load = () => store ??= import('./building-blocks-idb-L7NGE4X3.js').then((idb) => idb.createBuildingBlocksStore(name));
  return {
    read: async () => (await load()).read(),
    write: async (value) => (await load()).write(value)
  };
}

export { EMPTY_SUITE_STATE, SuiteAttachmentStore, SuiteDocumentStore, activateSuiteTab, closeOtherSuiteTabs, closeSuiteTab, closeSuiteTabsToRight, createAddInPreferencesStore, createBuildingBlocksStore, moveSuiteTab, newSuiteTabId, openSuiteTab, parseSuiteState, pinSuiteTab, pinnedFirst, setSuiteTabFramework, suiteFileKind, suiteTabTitles };
