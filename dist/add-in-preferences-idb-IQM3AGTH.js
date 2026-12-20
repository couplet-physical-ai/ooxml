// src/suite/add-in-preferences-idb.ts
var overLimit = (count, bytes) => count > 32 || bytes > 16777216, limitError = () => new Error("Add-in preference limit reached.");
function openDatabase(name, closed) {
  return new Promise((resolve) => {
    let request = indexedDB.open(name, 1), blocked = false;
    request.onupgradeneeded = () => request.result.createObjectStore("installs"), request.onerror = () => resolve(void 0), request.onblocked = () => {
      blocked = true, resolve(void 0);
    }, request.onsuccess = () => {
      let db = request.result;
      blocked ? db.close() : (db.onversionchange = () => {
        db.close(), closed();
      }, db.onclose = closed, resolve(db));
    };
  }).catch(() => {
  });
}
function transaction(db, mode, run) {
  return new Promise((resolve, reject) => {
    let tx = db.transaction("installs", mode);
    tx.onabort = () => reject(tx.error ?? limitError());
    let result = run(tx.objectStore("installs"), tx);
    tx.oncomplete = () => resolve(result);
  });
}
var productRange = (host) => IDBKeyRange.bound(`${host}:`, `${host};`, false, true);
function createAddInPreferencesStore(name) {
  let memory = /* @__PURE__ */ new Map(), opening, database = () => {
    let current = opening ??= openDatabase(name, () => {
      opening === current && (opening = void 0);
    });
    return current;
  };
  return {
    async read(host) {
      let db = await database();
      return db ? transaction(db, "readonly", (store) => {
        let files = [], total = 0, request = store.openCursor(productRange(host));
        return request.onsuccess = () => {
          let cursor = request.result;
          if (!cursor || files.length >= 32 || total >= 16777216) return;
          let bytes = cursor.value;
          bytes instanceof Uint8Array && total + bytes.byteLength <= 16777216 && (total += bytes.byteLength, files.push(bytes)), cursor.continue();
        }, files;
      }) : [...memory].filter(([key]) => key.startsWith(`${host}:`)).map(([, bytes]) => bytes.slice());
    },
    async write(host, id, bytes) {
      let db = await database(), key = `${host}:${id}`, count = 1, total = bytes?.byteLength ?? 0;
      if (!db) {
        if (!bytes) {
          memory.delete(key);
          return;
        }
        for (let [record, value] of memory)
          record !== key && (record.startsWith(`${host}:`) && count++, total += value.byteLength);
        if (overLimit(count, total)) throw limitError();
        memory.set(key, bytes.slice());
        return;
      }
      return transaction(db, "readwrite", (store, tx) => {
        if (!bytes) {
          store.delete(key);
          return;
        }
        let request = store.openCursor();
        request.onsuccess = () => {
          let cursor = request.result;
          if (overLimit(count, total)) tx.abort();
          else if (!cursor) store.put(bytes, key);
          else {
            let value = cursor.value;
            cursor.key !== key && value instanceof Uint8Array && (typeof cursor.key == "string" && cursor.key.startsWith(`${host}:`) && count++, total += value.byteLength), cursor.continue();
          }
        };
      });
    }
  };
}

export { createAddInPreferencesStore };
