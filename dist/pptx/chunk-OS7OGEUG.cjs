'use strict';

var chunk76RHZUC6_cjs = require('./chunk-76RHZUC6.cjs');

// src/fonts/custom-fonts.ts
var CUSTOM_FONT_EXTENSIONS = [".ttf", ".otf", ".woff", ".woff2"];
var CUSTOM_FONT_ACCEPT = [
  ...CUSTOM_FONT_EXTENSIONS,
  "font/ttf",
  "font/otf",
  "font/woff",
  "font/woff2"
].join(",");
var WEIGHT_SUFFIXES = [
  [/thin|hairline/iu, "100"],
  [/extralight|ultralight/iu, "200"],
  [/light/iu, "300"],
  [/medium/iu, "500"],
  [/semibold|demibold/iu, "600"],
  [/extrabold|ultrabold/iu, "800"],
  [/black|heavy/iu, "900"],
  [/bold/iu, "700"]
];
var STYLE_TOKENS = [
  "extralight",
  "ultralight",
  "extrabold",
  "ultrabold",
  "semibold",
  "demibold",
  "hairline",
  "oblique",
  "regular",
  "italic",
  "medium",
  "normal",
  "light",
  "black",
  "heavy",
  "bold",
  "book",
  "thin"
];
function stripTrailingSeparators(value) {
  let end = value.length;
  while (end > 0) {
    const ch = value[end - 1];
    if (ch !== "-" && ch !== "_" && !/\s/u.test(ch)) {
      break;
    }
    end -= 1;
  }
  return value.slice(0, end);
}
function stripTrailingStyleToken(value) {
  for (const token of STYLE_TOKENS) {
    if (value.length >= token.length && value.slice(value.length - token.length).toLowerCase() === token) {
      return value.slice(0, value.length - token.length);
    }
  }
  return value;
}
function deriveCustomFontDescriptor(fileName) {
  const stem = fileName.replace(/\.[^.]+$/u, "");
  const italic = /(?:italic|oblique)(?![a-z])/iu.test(stem);
  let weight = "400";
  for (const [pattern, value] of WEIGHT_SUFFIXES) {
    if (pattern.test(stem)) {
      weight = value;
      break;
    }
  }
  let family = stem;
  let previous;
  do {
    previous = family;
    family = stripTrailingStyleToken(stripTrailingSeparators(family));
  } while (family !== previous);
  family = family.replace(/[-_]+/gu, " ").replace(/\s+/gu, " ").trim();
  return { family, weight, style: italic ? "italic" : "normal" };
}
async function registerCustomFont(file, target) {
  const fontSet = target ?? (typeof document === "undefined" ? void 0 : document.fonts);
  if (!fontSet || typeof FontFace === "undefined") {
    return null;
  }
  const descriptor = deriveCustomFontDescriptor(file.name);
  if (!descriptor.family) {
    return null;
  }
  const face = await chunk76RHZUC6_cjs.loadFontFace(descriptor.family, await file.arrayBuffer(), {
    weight: descriptor.weight,
    style: descriptor.style
  });
  if (!face) return null;
  fontSet.add(face);
  chunk76RHZUC6_cjs.announceFontSetChange(fontSet);
  return {
    family: descriptor.family,
    descriptor,
    dispose: () => {
      if (fontSet.delete(face)) chunk76RHZUC6_cjs.announceFontSetChange(fontSet);
    }
  };
}
function createFontFaceScope(target) {
  const registrations = /* @__PURE__ */ new Set();
  let disposed = false;
  return {
    async register(file) {
      if (disposed) return null;
      const registration = await registerCustomFont(file, target);
      if (!registration) return null;
      if (disposed) {
        registration.dispose();
        return null;
      }
      registrations.add(registration);
      return registration;
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      for (const registration of registrations) registration.dispose();
      registrations.clear();
    }
  };
}

exports.CUSTOM_FONT_ACCEPT = CUSTOM_FONT_ACCEPT;
exports.CUSTOM_FONT_EXTENSIONS = CUSTOM_FONT_EXTENSIONS;
exports.createFontFaceScope = createFontFaceScope;
exports.deriveCustomFontDescriptor = deriveCustomFontDescriptor;
exports.registerCustomFont = registerCustomFont;
