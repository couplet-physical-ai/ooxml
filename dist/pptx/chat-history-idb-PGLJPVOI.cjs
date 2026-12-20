'use strict';

var chunkA5MANNJR_cjs = require('./chunk-A5MANNJR.cjs');

// src/pptx/ai/chat-history-idb.ts
var CHAT_STORE = "chats";
var DECK_INDEX = "deckId";
function requestToPromise(request) {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error("IndexedDB request failed."));
  });
}
function transactionDone(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error ?? new Error("IndexedDB transaction failed."));
    tx.onabort = () => reject(tx.error ?? new Error("IndexedDB transaction aborted."));
  });
}
function openChatDb(dbName) {
  const idb = typeof indexedDB !== "undefined" ? indexedDB : void 0;
  if (!idb) {
    throw new Error("IndexedDB is not available in this environment.");
  }
  return new Promise((resolve, reject) => {
    const open = idb.open(dbName, 1);
    open.onupgradeneeded = () => {
      const db = open.result;
      if (!db.objectStoreNames.contains(CHAT_STORE)) {
        const store = db.createObjectStore(CHAT_STORE, { keyPath: "id" });
        store.createIndex(DECK_INDEX, "deckId", { unique: false });
      }
    };
    open.onsuccess = () => resolve(open.result);
    open.onerror = () => reject(open.error ?? new Error("Failed to open IndexedDB."));
    open.onblocked = () => reject(new Error("IndexedDB open blocked by another connection."));
  });
}
async function readAll(db, deckId) {
  const tx = db.transaction(CHAT_STORE, "readonly");
  const store = tx.objectStore(CHAT_STORE);
  const source = deckId === void 0 ? store.getAll() : store.index(DECK_INDEX).getAll(IDBKeyRange.only(deckId));
  const rows = await requestToPromise(source);
  await transactionDone(tx);
  return rows;
}
function createIdbBackend(db) {
  return {
    async list(deckId) {
      const rows = await readAll(db, deckId);
      return rows.map(chunkA5MANNJR_cjs.toChatSummary).sort((a, b) => b.updatedAt - a.updatedAt);
    },
    async load(id) {
      const tx = db.transaction(CHAT_STORE, "readonly");
      const row = await requestToPromise(
        tx.objectStore(CHAT_STORE).get(id)
      );
      await transactionDone(tx);
      return row ?? null;
    },
    async save(chat) {
      const tx = db.transaction(CHAT_STORE, "readwrite");
      tx.objectStore(CHAT_STORE).put(chat);
      await transactionDone(tx);
    },
    async remove(id) {
      const tx = db.transaction(CHAT_STORE, "readwrite");
      tx.objectStore(CHAT_STORE).delete(id);
      await transactionDone(tx);
    },
    async clear(deckId) {
      const tx = db.transaction(CHAT_STORE, "readwrite");
      const store = tx.objectStore(CHAT_STORE);
      if (deckId === void 0) {
        store.clear();
      } else {
        const ids = await requestToPromise(
          store.index(DECK_INDEX).getAllKeys(IDBKeyRange.only(deckId))
        );
        for (const id of ids) {
          store.delete(id);
        }
      }
      await transactionDone(tx);
    }
  };
}

exports.CHAT_STORE = CHAT_STORE;
exports.createIdbBackend = createIdbBackend;
exports.openChatDb = openChatDb;
