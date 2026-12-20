import { recoveryStoreOf } from 'ooxml-core/embedding';

// src/files/recovery-store.ts
function sameRecoveryVersion(current, expected) {
  return !current || !expected ? current === expected : current.savedAt === expected.savedAt && current.bytes.byteLength === expected.bytes.byteLength && current.bytes.every((value, index) => expected.bytes[index] === value);
}
var RecoverySlot = class {
  #owned;
  accept(entry) {
    this.#owned = entry;
  }
  async replace(store, name, next) {
    let expected = this.#owned;
    return !next && !expected || expected && name !== expected.name || (next && expected?.requiresCopy && (next = { ...next, requiresCopy: true }), !await replaceRecovery(store, name, expected, next)) ? false : (this.#owned = next, true);
  }
};
async function replaceRecovery(store, name, expected, next) {
  return store.replace ? store.replace(name, expected, next) : sameRecoveryVersion(await store.get(name), expected) ? (next ? await store.put(next) : await store.delete(name), true) : false;
}
function indexedDbRecoveryStore(databaseName, storeName, factory) {
  let idb;
  try {
    idb = factory ?? globalThis.indexedDB;
  } catch {
    return;
  }
  if (!idb) return;
  let storage = idb, opened, database = () => (opened ??= new Promise((resolve, reject) => {
    let request = storage.open(databaseName, 1);
    request.onupgradeneeded = () => request.result.createObjectStore(storeName, { keyPath: "name" }), request.onsuccess = () => resolve(request.result), request.onerror = () => reject(request.error);
  }), opened), run = async (mode, work) => {
    let transaction = (await database()).transaction(storeName, mode), request = work(transaction.objectStore(storeName));
    return new Promise((resolve, reject) => {
      transaction.oncomplete = () => resolve(request.result), transaction.onabort = () => reject(transaction.error);
    });
  };
  return {
    get: async (name) => {
      let entry = await run("readonly", (store) => store.get(name));
      if (entry && typeof entry == "object" && "bytes" in entry && entry.bytes instanceof Uint8Array && "savedAt" in entry && typeof entry.savedAt == "number" && Number.isFinite(entry.savedAt))
        return {
          name,
          bytes: entry.bytes,
          savedAt: entry.savedAt,
          ..."requiresCopy" in entry && entry.requiresCopy === true ? { requiresCopy: true } : {}
        };
    },
    put: async (entry) => {
      await run("readwrite", (store) => store.put(entry));
    },
    delete: async (name) => {
      await run("readwrite", (store) => store.delete(name));
    },
    replace: async (name, expected, next) => {
      let transaction = (await database()).transaction(storeName, "readwrite"), store = transaction.objectStore(storeName), request = store.get(name);
      return new Promise((resolve, reject) => {
        let accepted = false;
        request.onsuccess = () => {
          let current = request.result;
          current && !(current.bytes instanceof Uint8Array) || sameRecoveryVersion(current, expected) && (next ? store.put(next) : store.delete(name), accepted = true);
        }, transaction.oncomplete = () => resolve(accepted), transaction.onabort = () => reject(transaction.error);
      });
    }
  };
}
function storageRecoveryStore(storage) {
  let recovery = recoveryStoreOf(storage);
  if (!recovery) return;
  let toHost = (entry) => ({
    id: entry.name,
    savedAt: entry.savedAt,
    bytes: entry.bytes,
    ...entry.requiresCopy ? { requiresCopy: true } : {}
  });
  return {
    get: async (name) => {
      let entry = await recovery.readRecovery(name);
      return entry && {
        name,
        savedAt: entry.savedAt,
        bytes: entry.bytes,
        ...entry.requiresCopy ? { requiresCopy: true } : {}
      };
    },
    put: (entry) => recovery.writeRecovery(toHost(entry)),
    delete: (name) => recovery.clearRecovery(name),
    ...recovery.replaceRecovery ? {
      replace: (name, expected, next) => recovery.replaceRecovery(name, expected && toHost(expected), next && toHost(next))
    } : {}
  };
}

export { RecoverySlot, indexedDbRecoveryStore, replaceRecovery, sameRecoveryVersion, storageRecoveryStore };
