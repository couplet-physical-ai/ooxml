import { nameHostFonts, announceFontSetChange } from './chunk-XGNGEFUC.js';
import { isFontFace, isHostFontBytes, weightOf, keyOf } from './chunk-MZW4NEOO.js';

// src/fonts/host-fonts.ts
var FORMATS = /* @__PURE__ */ new Set(["truetype", "opentype", "woff", "woff2"]);
function bufferOf(data) {
  return data.buffer instanceof ArrayBuffer ? data : new Uint8Array(data);
}
function buildFace(font) {
  if (typeof FontFace > "u") return null;
  let family = font.family.trim();
  try {
    if (isHostFontBytes(font)) {
      let file = font;
      return new FontFace(family, bufferOf(file.data), {
        weight: file.bold ? "700" : "400",
        style: file.italic ? "italic" : "normal"
      });
    }
    let url = font, format = url.format && FORMATS.has(url.format) ? ` format("${url.format}")` : "";
    return new FontFace(family, `url("${url.src.trim()}")${format}`, {
      weight: weightOf(url),
      style: url.style === "italic" ? "italic" : "normal"
    });
  } catch {
    return null;
  }
}
var settled = (result) => Promise.resolve(result);
function createHostFonts(target, options = {}) {
  let announces = options.announce !== false, fontSet = () => (typeof target == "function" ? target() : target) ?? (typeof document > "u" ? void 0 : document.fonts) ?? void 0, entries = /* @__PURE__ */ new Map(), generation = 0, pendingChange = false, disposed = false, families = [], ready = settled({ changed: false, families: [], failed: [] }), remove = (entry) => {
    entry.owned && entry.face && fontSet()?.delete(entry.face), entry.face = null, entry.owned = false;
  }, start = (source) => {
    let set = fontSet(), entry = {
      family: source.family.trim(),
      source,
      face: null,
      owned: false,
      loading: Promise.resolve()
    };
    if (!set) return entry;
    if (isFontFace(source)) {
      try {
        entry.owned = !set.has(source), entry.owned && set.add(source);
      } catch {
        return entry.owned = false, entry;
      }
      return entry.face = source, entry.loading = source.load().then(
        () => {
        },
        () => remove(entry)
      ), entry;
    }
    let face = buildFace(source);
    return face && (entry.face = face, entry.loading = face.load().then(
      () => {
        if (!(entry.face !== face || disposed))
          try {
            fontSet()?.add(face), entry.owned = !0;
          } catch {
            entry.face = null;
          }
      },
      () => {
        entry.face = null;
      }
    )), entry;
  };
  return {
    get ready() {
      return ready;
    },
    get families() {
      return families;
    },
    set(fonts) {
      if (disposed) return settled({ changed: false, families: [], failed: [] });
      let mine = ++generation;
      announces && nameHostFonts(fontSet, fonts);
      let next = /* @__PURE__ */ new Map();
      for (let font of fonts ?? []) {
        if (!font) continue;
        let key = keyOf(font);
        key === null || next.has(key) || next.set(key, entries.get(key) ?? start(font));
      }
      let changed = next.size !== entries.size;
      for (let [key, entry] of entries)
        next.get(key) !== entry && (changed = true, remove(entry));
      entries = next, changed && (pendingChange = true);
      let list = [...next.values()];
      return ready = Promise.all(list.map((entry) => entry.loading)).then(() => {
        let loaded = list.filter((entry) => entry.face !== null), result = {
          changed: false,
          families: [...new Set(loaded.map((entry) => entry.family))],
          failed: list.filter((entry) => entry.face === null).map((entry) => entry.family)
        };
        return mine !== generation || disposed || (families = result.families, result.changed = pendingChange, pendingChange = false, result.changed && announces && announceFontSetChange(fontSet())), result;
      }), ready;
    },
    async pdfFonts() {
      let files = [];
      for (let entry of entries.values()) {
        let font = entry.source;
        if (isFontFace(font)) continue;
        if (isHostFontBytes(font)) {
          files.push(font);
          continue;
        }
        let src = font.src.trim();
        if (!/^(?:data:|blob:)/iu.test(src)) continue;
        let { readLocalFontBytes } = await import('./pdf-font-faces-S6FQY4ON.js'), data = await readLocalFontBytes(src);
        if (!data) continue;
        let weight = Number.parseInt(weightOf(font), 10);
        files.push({
          family: entry.family,
          bold: weight >= 600,
          italic: font.style === "italic",
          data
        });
      }
      return files;
    },
    async printFonts() {
      let faces = [...entries.values()].map((entry) => entry.source).filter(isFontFace);
      return [...await this.pdfFonts(), ...faces];
    },
    dispose() {
      if (disposed) return;
      disposed = true, generation++, announces && nameHostFonts(fontSet, null);
      let owned = [...entries.values()].some((entry) => entry.owned);
      for (let entry of entries.values()) remove(entry);
      owned && announces && announceFontSetChange(fontSet()), entries.clear(), families = [];
    }
  };
}
function mergePdfFonts(host, extra) {
  let seen = /* @__PURE__ */ new Set(), out = [];
  for (let file of [...host, ...extra]) {
    let key = `${file.family.toLowerCase()}|${file.bold ? 1 : 0}|${file.italic ? 1 : 0}`;
    seen.has(key) || (seen.add(key), out.push(file));
  }
  return out;
}

export { createHostFonts, mergePdfFonts };
