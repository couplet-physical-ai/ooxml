// src/dialog/local-preference.ts
function localPreference(key, read) {
  let fallback;
  return {
    get() {
      if (fallback) return fallback.value;
      let value;
      try {
        value = JSON.parse(globalThis.localStorage?.getItem(key) ?? "null");
      } catch {
      }
      return read(value);
    },
    set(value) {
      try {
        let storage = globalThis.localStorage;
        if (storage) {
          storage.setItem(key, JSON.stringify(value)), fallback = void 0;
          return;
        }
      } catch {
      }
      fallback = { value };
    }
  };
}

export { localPreference };
