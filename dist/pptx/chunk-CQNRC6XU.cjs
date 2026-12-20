'use strict';

// src/export/pdf-font-faces.ts
var MAX_FACES = 200;
var MAX_FONT_BYTES = 32 * 1024 * 1024;
var unquote = (value) => value.trim().replace(/^(['"])(.*)\1$/s, "$2");
function readDeclaration(body, name) {
  const start = new RegExp(`(?:^|[;{\\s])${name}\\s*:`, "i").exec(body);
  if (!start) return "";
  let depth = 0;
  let quote = "";
  let index = start.index + start[0].length;
  for (; index < body.length; index++) {
    const ch = body[index];
    if (quote) {
      if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === "(") depth++;
    else if (ch === ")") depth--;
    else if (ch === ";" && depth <= 0) break;
  }
  return body.slice(start.index + start[0].length, index).trim();
}
function parseLocalFontFaces(css) {
  const faces = [];
  for (const match of css.matchAll(/@font-face\s*\{([^}]*)\}/g)) {
    if (faces.length >= MAX_FACES) break;
    const body = match[1];
    const read = (name) => new RegExp(`(?:^|[;{\\s])${name}\\s*:\\s*([^;]*)`, "i").exec(body)?.[1]?.trim();
    const family = unquote(read("font-family") ?? "");
    const src = readDeclaration(body, "src");
    const url = [...src.matchAll(/url\(\s*(['"]?)([^'")]+)\1\s*\)/g)].map((m) => m[2]).find((candidate) => /^(data:|blob:)/i.test(candidate));
    if (!family || !url) continue;
    const weight = (read("font-weight") ?? "normal").toLowerCase();
    const style = (read("font-style") ?? "normal").toLowerCase();
    faces.push({
      family,
      bold: weight === "bold" || Number.parseInt(weight, 10) >= 600,
      italic: style.startsWith("italic") || style.startsWith("oblique"),
      url
    });
  }
  return faces;
}
function decodeDataUrl(url) {
  const comma = url.indexOf(",");
  if (comma < 0) return void 0;
  const meta = url.slice(5, comma);
  const payload = url.slice(comma + 1);
  if (!/;base64$/i.test(meta)) return void 0;
  if (payload.length * 3 / 4 > MAX_FONT_BYTES) return void 0;
  try {
    const binary = atob(payload);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes;
  } catch {
    return void 0;
  }
}
async function readLocalFontBytes(url) {
  if (/^data:/i.test(url)) return decodeDataUrl(url);
  try {
    const response = await fetch(url);
    const buffer = await response.arrayBuffer();
    return buffer.byteLength > MAX_FONT_BYTES ? void 0 : new Uint8Array(buffer);
  } catch {
    return void 0;
  }
}
async function collectLocalFontFiles(doc) {
  const styles = doc.querySelectorAll("style");
  let css = "";
  for (let i = 0; i < styles.length; i++) {
    const text = styles[i].textContent ?? "";
    if (text.includes("@font-face")) css += `${text}
`;
  }
  const files = [];
  const seen = /* @__PURE__ */ new Set();
  for (const face of parseLocalFontFaces(css)) {
    const key = `${face.family.toLowerCase()}|${face.bold}|${face.italic}`;
    if (seen.has(key)) continue;
    seen.add(key);
    const data = await readLocalFontBytes(face.url);
    if (data) files.push({ family: face.family, bold: face.bold, italic: face.italic, data });
  }
  return files;
}

exports.collectLocalFontFiles = collectLocalFontFiles;
exports.parseLocalFontFaces = parseLocalFontFaces;
exports.readLocalFontBytes = readLocalFontBytes;
