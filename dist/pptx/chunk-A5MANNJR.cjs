'use strict';

// src/pptx/ai/chat-history-store.ts
function toChatSummary(chat) {
  return {
    id: chat.id,
    title: chat.title,
    deckId: chat.deckId,
    createdAt: chat.createdAt,
    updatedAt: chat.updatedAt,
    messageCount: chat.messages.length
  };
}
function getLocalStorage() {
  const ls = typeof localStorage !== "undefined" ? localStorage : void 0;
  if (!ls) {
    throw new Error("localStorage is not available in this environment.");
  }
  return ls;
}
function createLocalStorageBackend(namespace) {
  const indexKey = `${namespace}:index`;
  const chatKey = (id) => `${namespace}:chat:${id}`;
  const readIndex = (ls) => {
    const raw = ls.getItem(indexKey);
    if (!raw) {
      return [];
    }
    try {
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  };
  const readChat = (ls, id) => {
    const raw = ls.getItem(chatKey(id));
    if (!raw) {
      return null;
    }
    try {
      return JSON.parse(raw);
    } catch {
      return null;
    }
  };
  return {
    async list(deckId) {
      const ls = getLocalStorage();
      const summaries = [];
      for (const id of readIndex(ls)) {
        const chat = readChat(ls, id);
        if (chat && (deckId === void 0 || chat.deckId === deckId)) {
          summaries.push(toChatSummary(chat));
        }
      }
      return summaries.sort((a, b) => b.updatedAt - a.updatedAt);
    },
    async load(id) {
      return readChat(getLocalStorage(), id);
    },
    async save(chat) {
      const ls = getLocalStorage();
      const ids = readIndex(ls);
      if (!ids.includes(chat.id)) {
        ids.push(chat.id);
        ls.setItem(indexKey, JSON.stringify(ids));
      }
      ls.setItem(chatKey(chat.id), JSON.stringify(chat));
    },
    async remove(id) {
      const ls = getLocalStorage();
      const ids = readIndex(ls).filter((existing) => existing !== id);
      ls.setItem(indexKey, JSON.stringify(ids));
      ls.removeItem(chatKey(id));
    },
    async clear(deckId) {
      const ls = getLocalStorage();
      const ids = readIndex(ls);
      const keep = [];
      for (const id of ids) {
        const chat = readChat(ls, id);
        if (deckId !== void 0 && chat && chat.deckId !== deckId) {
          keep.push(id);
        } else {
          ls.removeItem(chatKey(id));
        }
      }
      ls.setItem(indexKey, JSON.stringify(keep));
    }
  };
}
async function resolveBackend(dbName, namespace) {
  try {
    const { openChatDb, createIdbBackend } = await import('./chat-history-idb-PGLJPVOI.cjs');
    const db = await openChatDb(dbName);
    return createIdbBackend(db);
  } catch {
    return createLocalStorageBackend(namespace);
  }
}
function createChatHistoryStore(options) {
  const dbName = options?.dbName ?? "pptx-ai-chats";
  const namespace = options?.namespace ?? dbName;
  let backendPromise = null;
  const backend = () => {
    backendPromise ??= resolveBackend(dbName, namespace);
    return backendPromise;
  };
  return {
    async listChats(opts) {
      return (await backend()).list(opts?.deckId);
    },
    async loadChat(id) {
      return (await backend()).load(id);
    },
    async saveChat(chat) {
      const now = Date.now();
      const normalized = {
        ...structuredClone(chat),
        createdAt: chat.createdAt || now,
        updatedAt: now
      };
      await (await backend()).save(normalized);
    },
    async deleteChat(id) {
      await (await backend()).remove(id);
    },
    async clearChats(opts) {
      await (await backend()).clear(opts?.deckId);
    }
  };
}

exports.createChatHistoryStore = createChatHistoryStore;
exports.toChatSummary = toChatSummary;
