// src/suite/building-blocks-idb.ts
var STORE = "values", KEY = "docx-building-blocks";
function openDatabase(name) {
  return new Promise((resolve) => {
    let request = indexedDB.open(name, 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE), request.onerror = () => resolve(void 0), request.onblocked = () => resolve(void 0), request.onsuccess = () => {
      let db = request.result;
      db.onversionchange = () => db.close(), resolve(db);
    };
  }).catch(() => {
  });
}
function createBuildingBlocksStore(name) {
  let memory, opening, database = () => {
    let current = opening ??= openDatabase(name);
    return current.then((db) => {
      !db && opening === current && (opening = void 0), db?.addEventListener("close", () => {
        opening === current && (opening = void 0);
      });
    }), current;
  }, run = (db, mode, act) => new Promise((resolve, reject) => {
    let tx = db.transaction(STORE, mode), request = act(tx.objectStore(STORE));
    tx.oncomplete = () => resolve(request.result), tx.onabort = tx.onerror = () => reject(tx.error ?? new Error("Building blocks store failed."));
  });
  return {
    async read() {
      let db = typeof indexedDB > "u" ? void 0 : await database();
      return db ? run(db, "readonly", (store) => store.get(KEY)) : structuredClone(memory);
    },
    async write(value) {
      let db = typeof indexedDB > "u" ? void 0 : await database();
      if (!db) {
        memory = structuredClone(value);
        return;
      }
      await run(db, "readwrite", (store) => store.put(value, KEY));
    }
  };
}

export { createBuildingBlocksStore };
