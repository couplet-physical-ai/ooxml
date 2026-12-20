'use strict';

var chunkCQNRC6XU_cjs = require('./chunk-CQNRC6XU.cjs');
var chunkWB5OUFFX_cjs = require('./chunk-WB5OUFFX.cjs');
var chunkOUZ46KJO_cjs = require('./chunk-OUZ46KJO.cjs');
require('./chunk-IFTSGHU2.cjs');
var chunkOCRITRAE_cjs = require('./chunk-OCRITRAE.cjs');
require('./chunk-23WEOWLT.cjs');
var chunkKCPJIUXR_cjs = require('./chunk-KCPJIUXR.cjs');
require('./chunk-G4WRLFMJ.cjs');
require('./chunk-TZF262D7.cjs');
var chunkFI2ATACZ_cjs = require('./chunk-FI2ATACZ.cjs');
var write = require('ooxml-core/pdf/write');
var pdfExport = require('ooxml-core/pptx/pdf-export');

// src/export/pdf-image.ts
var PDF_MAX_IMAGE_SIDE = 2048;
async function deflate(bytes, view) {
  const Compression = view.CompressionStream;
  if (!Compression) return void 0;
  const stream = new Blob([Uint8Array.from(bytes)]).stream().pipeThrough(new Compression("deflate"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
async function rgbaToPdfImage(rgba, width, height, view) {
  const rgb = new Uint8Array(width * height * 3);
  const alpha = new Uint8Array(width * height);
  let translucent = false;
  for (let pixel = 0; pixel < width * height; pixel++) {
    rgb[pixel * 3] = rgba[pixel * 4];
    rgb[pixel * 3 + 1] = rgba[pixel * 4 + 1];
    rgb[pixel * 3 + 2] = rgba[pixel * 4 + 2];
    alpha[pixel] = rgba[pixel * 4 + 3];
    if (alpha[pixel] !== 255) translucent = true;
  }
  const packed = await deflate(rgb, view);
  const packedAlpha = translucent ? await deflate(alpha, view) : void 0;
  return {
    width,
    height,
    data: packed ?? rgb,
    ...packed ? { filter: "FlateDecode" } : {},
    ...translucent ? {
      alpha: {
        data: packedAlpha ?? alpha,
        ...packedAlpha ? { filter: "FlateDecode" } : {}
      }
    } : {}
  };
}
async function drawableToPdfImage(doc, source, naturalWidth, naturalHeight, maxSide = PDF_MAX_IMAGE_SIDE) {
  const view = doc.defaultView;
  if (!view || !(naturalWidth > 0 && naturalHeight > 0)) return void 0;
  try {
    const scale = Math.min(1, maxSide / Math.max(naturalWidth, naturalHeight, 1));
    const width = Math.max(1, Math.round(naturalWidth * scale));
    const height = Math.max(1, Math.round(naturalHeight * scale));
    const canvas = doc.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const context = canvas.getContext("2d");
    if (!context) return void 0;
    context.drawImage(source, 0, 0, width, height);
    const rgba = context.getImageData(0, 0, width, height).data;
    return await rgbaToPdfImage(rgba, width, height, view);
  } catch {
    return void 0;
  }
}
async function decodePdfImage(doc, href, maxSide = PDF_MAX_IMAGE_SIDE) {
  const view = doc.defaultView;
  if (!view || !(href.startsWith("data:image/") || href.startsWith("blob:"))) return void 0;
  try {
    const image = new view.Image();
    await new Promise((resolve, reject) => {
      image.onload = () => resolve();
      image.onerror = () => reject(new Error("picture"));
      image.src = href;
    });
    return await drawableToPdfImage(doc, image, image.naturalWidth, image.naturalHeight, maxSide);
  } catch {
    return void 0;
  }
}
function cssColor(value) {
  try {
    const color = write.parseColor(value);
    return color && color.a > 0 ? color : null;
  } catch {
    return void 0;
  }
}
function cssMatrix(value) {
  const text = value.trim();
  if (!text || text === "none") return [1, 0, 0, 1, 0, 0];
  const two = /^matrix\(([^)]*)\)$/.exec(text);
  if (two) {
    const v = two[1].split(",").map(Number);
    return v.length === 6 && v.every(Number.isFinite) ? [v[0], v[1], v[2], v[3], v[4], v[5]] : void 0;
  }
  const three = /^matrix3d\(([^)]*)\)$/.exec(text);
  if (three) {
    const m = three[1].split(",").map(Number);
    if (m.length !== 16 || !m.every(Number.isFinite)) return void 0;
    const flat = Math.abs(m[3]) < 1e-9 && Math.abs(m[7]) < 1e-9 && Math.abs(m[11]) < 1e-9 && Math.abs(m[15] - 1) < 1e-9 && Math.abs(m[8]) < 1e-9 && Math.abs(m[9]) < 1e-9;
    return flat ? [m[0], m[1], m[4], m[5], m[12], m[13]] : void 0;
  }
  return void 0;
}
function cssOrigin(value, width, height) {
  const parts = value.trim().split(/\s+/);
  const read = (part, size) => {
    if (!part) return size / 2;
    if (part.endsWith("%")) return Number.parseFloat(part) / 100 * size;
    const parsed = Number.parseFloat(part);
    return Number.isFinite(parsed) ? parsed : size / 2;
  };
  return [read(parts[0], width), read(parts[1], height)];
}
function roundedRectPath(x, y, w, h, radii = [0, 0, 0, 0]) {
  const limit = Math.min(w, h) / 2;
  const [tl, tr, br, bl] = radii.map((r) => Math.max(0, Math.min(r, limit)));
  if (!(tl || tr || br || bl))
    return `M ${x} ${y} L ${x + w} ${y} L ${x + w} ${y + h} L ${x} ${y + h} Z`;
  const k = 0.5522847498;
  return [
    `M ${x + tl} ${y}`,
    `L ${x + w - tr} ${y}`,
    tr ? `C ${x + w - tr + tr * k} ${y} ${x + w} ${y + tr - tr * k} ${x + w} ${y + tr}` : "",
    `L ${x + w} ${y + h - br}`,
    br ? `C ${x + w} ${y + h - br + br * k} ${x + w - br + br * k} ${y + h} ${x + w - br} ${y + h}` : "",
    `L ${x + bl} ${y + h}`,
    bl ? `C ${x + bl - bl * k} ${y + h} ${x} ${y + h - bl + bl * k} ${x} ${y + h - bl}` : "",
    `L ${x} ${y + tl}`,
    tl ? `C ${x} ${y + tl - tl * k} ${x + tl - tl * k} ${y} ${x + tl} ${y}` : "",
    "Z"
  ].filter(Boolean).join(" ");
}
function cornerRadius(value) {
  const parts = value.trim().split(/\s+/).map(Number.parseFloat);
  const [rx = 0, ry = rx] = parts;
  if (!Number.isFinite(rx) || !Number.isFinite(ry)) return void 0;
  if (value.includes("%")) return void 0;
  return Math.abs(rx - ry) < 0.5 ? rx : void 0;
}
var length = (value, size) => {
  const parsed = Number.parseFloat(value);
  if (!Number.isFinite(parsed)) return void 0;
  return value.trim().endsWith("%") ? parsed / 100 * size : parsed;
};
function clipPathData(value, width, height) {
  let text = value.trim();
  if (!text || text === "none") return null;
  text = text.replace(/(?<!\s)\s+border-box$/, "");
  const call = /^([a-z]+)\((.*)\)$/s.exec(text);
  if (!call) return void 0;
  const [, kind, rawArgs] = call;
  let args = rawArgs.trim();
  let evenOdd = false;
  const rule = /^(evenodd|nonzero)\s*,\s*/.exec(args);
  if (rule) {
    evenOdd = rule[1] === "evenodd";
    args = args.slice(rule[0].length);
  }
  switch (kind) {
    case "path": {
      const d = /^(['"])(.*)\1$/s.exec(args)?.[2];
      return d === void 0 ? void 0 : { d, evenOdd };
    }
    case "polygon": {
      const points = args.split(",").map((pair) => pair.trim().split(/\s+/));
      const coords = [];
      for (const [index, pair] of points.entries()) {
        const x = length(pair[0] ?? "", width), y = length(pair[1] ?? "", height);
        if (x === void 0 || y === void 0) return void 0;
        coords.push(`${index ? "L" : "M"} ${x} ${y}`);
      }
      return coords.length ? { d: `${coords.join(" ")} Z`, evenOdd } : void 0;
    }
    case "inset": {
      if (/round/.test(args)) return void 0;
      const v = args.split(/\s+/).map((part, i) => length(part, i % 2 ? width : height));
      if (v.some((part) => part === void 0)) return void 0;
      const [top = 0, right = top, bottom = top, left = right] = v;
      return {
        d: roundedRectPath(left, top, width - left - right, height - top - bottom),
        evenOdd
      };
    }
    case "circle":
    case "ellipse": {
      const at = /^(.*?)\s*at\s+(\S+)\s+(\S+)$/.exec(args);
      const radii = (at ? at[1] : args).trim().split(/\s+/).filter(Boolean);
      const cx = at ? length(at[2], width) : width / 2;
      const cy = at ? length(at[3], height) : height / 2;
      const diagonal = Math.hypot(width, height) / Math.SQRT2;
      const rx = kind === "circle" ? length(radii[0] ?? "50%", diagonal) : length(radii[0] ?? "50%", width);
      const ry = kind === "circle" ? rx : length(radii[1] ?? "50%", height);
      if ([cx, cy, rx, ry].some((n) => n === void 0 || !Number.isFinite(n))) return void 0;
      const k = 0.5522847498;
      const [X, Y, RX, RY] = [cx, cy, rx, ry];
      return {
        d: [
          `M ${X + RX} ${Y}`,
          `C ${X + RX} ${Y + RY * k} ${X + RX * k} ${Y + RY} ${X} ${Y + RY}`,
          `C ${X - RX * k} ${Y + RY} ${X - RX} ${Y + RY * k} ${X - RX} ${Y}`,
          `C ${X - RX} ${Y - RY * k} ${X - RX * k} ${Y - RY} ${X} ${Y - RY}`,
          `C ${X + RX * k} ${Y - RY} ${X + RX} ${Y - RY * k} ${X + RX} ${Y}`,
          "Z"
        ].join(" "),
        evenOdd
      };
    }
    default:
      return void 0;
  }
}
function splitTopLevel(value) {
  const out = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < value.length; i++) {
    const ch = value[i];
    if (ch === "(") depth++;
    else if (ch === ")") depth--;
    else if (ch === "," && depth === 0) {
      out.push(value.slice(start, i).trim());
      start = i + 1;
    }
  }
  out.push(value.slice(start).trim());
  return out.filter(Boolean);
}
function linearGradientShading(value, width, height) {
  const call = /^linear-gradient\((.*)\)$/s.exec(value.trim());
  if (!call || !(width > 0 && height > 0)) return void 0;
  const parts = splitTopLevel(call[1]);
  let angle = 180;
  const head = parts[0] ?? "";
  if (/^-?[\d.]+(deg|turn|rad|grad)$/.test(head)) {
    const n = Number.parseFloat(head);
    angle = head.endsWith("turn") ? n * 360 : head.endsWith("grad") ? n * 0.9 : head.endsWith("rad") ? n * 180 / Math.PI : n;
    parts.shift();
  } else if (head.startsWith("to ")) {
    const sides = head.slice(3).split(/\s+/);
    const dx2 = sides.includes("right") ? 1 : sides.includes("left") ? -1 : 0;
    const dy2 = sides.includes("bottom") ? 1 : sides.includes("top") ? -1 : 0;
    angle = Math.atan2(dx2 * height, -dy2 * width) * 180 / Math.PI;
    if (!dx2 && !dy2) return void 0;
    parts.shift();
  }
  const stops = [];
  for (const part of parts) {
    const match = /^(.*?)(?:\s+(-?[\d.]+)%)?(?:\s+(-?[\d.]+)%)?$/s.exec(part);
    if (!match) return void 0;
    const color = cssColor(match[1]);
    if (color === void 0) return void 0;
    const c = color ?? { r: 0, g: 0, b: 0, a: 0 };
    const first = match[2] === void 0 ? void 0 : Number(match[2]) / 100;
    stops.push({ offset: first ?? Number.NaN, ...c });
    if (match[3] !== void 0) stops.push({ offset: Number(match[3]) / 100, ...c });
  }
  if (stops.length < 2) return void 0;
  if (Number.isNaN(stops[0].offset)) stops[0].offset = 0;
  if (Number.isNaN(stops[stops.length - 1].offset)) stops[stops.length - 1].offset = 1;
  for (let i = 1; i < stops.length; i++) {
    if (!Number.isNaN(stops[i].offset)) continue;
    let j = i;
    while (Number.isNaN(stops[j].offset)) j++;
    const from = stops[i - 1].offset, to = stops[j].offset;
    for (let k = i; k < j; k++) stops[k].offset = from + (to - from) * (k - i + 1) / (j - i + 1);
  }
  for (let i = 1; i < stops.length; i++)
    stops[i].offset = Math.max(stops[i].offset, stops[i - 1].offset);
  const rad = angle * Math.PI / 180;
  const dx = Math.sin(rad), dy = -Math.cos(rad);
  const half = (Math.abs(width * dx) + Math.abs(height * dy)) / 2;
  const cx = width / 2, cy = height / 2;
  const opacities = stops.map((stop) => stop.a);
  return {
    shading: {
      kind: "axial",
      coords: [cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half],
      stops: stops.map(({ offset, r, g, b }) => ({
        offset: Math.min(1, Math.max(0, offset)),
        r,
        g,
        b
      }))
    },
    opacity: opacities.reduce((sum, a) => sum + a, 0) / opacities.length,
    variableOpacity: opacities.some((a) => Math.abs(a - opacities[0]) > 0.01)
  };
}

// src/pptx/export/pdf-vector-box.ts
var FILL_REASON = "boxFillAsPicture";
var BORDER_REASON = "borderAsPicture";
var SHADOW_REASON = "shadowAsPicture";
var px = (value) => Number.parseFloat(value) || 0;
function paintBox(style, box, matrix, clips, alpha, boxShadow, collapsed = false) {
  if (boxShadow && boxShadow !== "none") return { items: [], raster: SHADOW_REASON };
  const radii = [
    style.borderTopLeftRadius,
    style.borderTopRightRadius,
    style.borderBottomRightRadius,
    style.borderBottomLeftRadius
  ].map(cornerRadius);
  if (radii.some((r) => r === void 0)) return { items: [], raster: BORDER_REASON };
  const corner = radii;
  const { x, y, width: w, height: h } = box;
  if (!(w > 0 && h > 0)) return { items: [] };
  const outline = roundedRectPath(x, y, w, h, corner);
  const base = { matrix, clips, alpha };
  const items = [];
  let image;
  const background = cssColor(style.backgroundColor);
  if (background === void 0) return { items: [], raster: FILL_REASON };
  if (background) items.push({ kind: "path", ...base, d: outline, fill: background });
  const layers = style.backgroundImage && style.backgroundImage !== "none" ? splitTopLevel(style.backgroundImage) : [];
  if (layers.length > 1) return { items: [], raster: FILL_REASON };
  const layer = layers[0];
  if (layer?.startsWith("linear-gradient(")) {
    const gradient = linearGradientShading(layer, w, h);
    if (!gradient || gradient.variableOpacity) return { items: [], raster: FILL_REASON };
    items.push({
      kind: "path",
      ...base,
      d: outline,
      shading: {
        shading: gradient.shading,
        matrices: [[1, 0, 0, 1, x, y]],
        opacity: gradient.opacity
      }
    });
  } else if (layer) {
    const href = /^url\(\s*(['"]?)([^'")]+)\1\s*\)$/.exec(layer)?.[2];
    const size = style.backgroundSize.trim();
    const stretched = size === "100% 100%" || size === "cover" || size === "contain";
    if (!href || !/^(data:image\/|blob:)/.test(href) || !stretched)
      return { items: [], raster: FILL_REASON };
    const item = {
      kind: "image",
      matrix,
      clips: [...clips, { matrix, d: outline }],
      alpha,
      x,
      y,
      width: w,
      height: h,
      image: { width: 0, height: 0, data: new Uint8Array() }
    };
    items.push(item);
    image = {
      href,
      fit: size === "cover" ? "cover" : size === "contain" ? "contain" : "fill",
      item
    };
  }
  const sides = ["Top", "Right", "Bottom", "Left"].map((side) => ({
    width: px(style.getPropertyValue(`border-${side.toLowerCase()}-width`)),
    style: style.getPropertyValue(`border-${side.toLowerCase()}-style`),
    color: style.getPropertyValue(`border-${side.toLowerCase()}-color`)
  }));
  const drawn = sides.filter((s) => s.width > 0 && s.style !== "none" && s.style !== "hidden");
  const shift = (width) => collapsed ? width / 2 : 0;
  if (drawn.length) {
    const first = drawn[0];
    const uniform = drawn.length === 4 && drawn.every(
      (s) => s.width === first.width && s.style === first.style && s.color === first.color
    );
    const simple = drawn.every((s) => /^(solid|dashed|dotted)$/.test(s.style));
    if (!simple) return { items: [], raster: BORDER_REASON };
    if (uniform) {
      const color = cssColor(first.color);
      if (color === void 0) return { items: [], raster: BORDER_REASON };
      if (color) {
        const bw = first.width;
        const inset = collapsed ? 0 : bw / 2;
        const stroke = {
          color,
          width: bw,
          dash: first.style === "dashed" ? [bw * 3, bw * 3] : first.style === "dotted" ? [0, bw * 2] : [],
          cap: first.style === "dotted" ? 1 : 0,
          join: 0
        };
        items.push({
          kind: "path",
          ...base,
          d: roundedRectPath(
            x + inset,
            y + inset,
            w - 2 * inset,
            h - 2 * inset,
            corner.map((r) => Math.max(0, r - inset))
          ),
          stroke
        });
      }
    } else {
      if (corner.some((r) => r > 0) || drawn.some((s) => s.style !== "solid"))
        return { items: [], raster: BORDER_REASON };
      const [top, right, bottom, left] = sides;
      const rects = [
        [top, x, y - shift(top.width), w, top.width],
        [right, x + w - right.width + shift(right.width), y, right.width, h],
        [bottom, x, y + h - bottom.width + shift(bottom.width), w, bottom.width],
        [left, x - shift(left.width), y, left.width, h]
      ];
      for (const [side, rx, ry, rw, rh] of rects) {
        if (!side || !(side.width > 0) || side.style !== "solid") continue;
        const color = cssColor(side.color);
        if (color === void 0) return { items: [], raster: BORDER_REASON };
        if (color)
          items.push({ kind: "path", ...base, d: roundedRectPath(rx, ry, rw, rh), fill: color });
      }
    }
  }
  return { items, ...image ? { image } : {} };
}

// src/pptx/export/pdf-vector-media.ts
var HAVE_CURRENT_DATA = 2;
function shownVideoPoster(video) {
  if (!video.getAttribute("poster")) return void 0;
  const noFrame = video.readyState < HAVE_CURRENT_DATA;
  const notStarted = video.paused && video.played.length === 0 && video.currentTime === 0;
  return noFrame || notStarted ? video.poster || video.getAttribute("poster") || void 0 : void 0;
}
async function videoPicture(doc, video) {
  const frame = () => drawableToPdfImage(doc, video, video.videoWidth, video.videoHeight);
  const poster = shownVideoPoster(video);
  if (!poster) return frame();
  return await decodePdfImage(doc, poster) ?? frame();
}

// src/pptx/export/pdf-vector-timeout.ts
var RASTER_TIMEOUT_MS = 2e4;
var IMAGE_TIMEOUT_MS = 15e3;
var FONTS_TIMEOUT_MS = 5e3;
function settleWithin(work, ms, fallback) {
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve(fallback), ms);
    Promise.resolve(work).then(
      (value) => {
        clearTimeout(timer);
        resolve(value);
      },
      () => {
        clearTimeout(timer);
        resolve(fallback);
      }
    );
  });
}
function multiply(outer, inner) {
  const [a, b, c, d, e, f] = outer;
  const [A, B, C, D, E, F] = inner;
  return [
    a * A + c * B,
    b * A + d * B,
    a * C + c * D,
    b * C + d * D,
    a * E + c * F + e,
    b * E + d * F + f
  ];
}
var PROPERTIES = [
  "fill",
  "fill-opacity",
  "fill-rule",
  "stroke",
  "stroke-width",
  "stroke-opacity",
  "stroke-dasharray",
  "stroke-linecap",
  "stroke-linejoin",
  "opacity",
  "font-family",
  "font-size",
  "font-weight",
  "font-style",
  "text-anchor",
  "dominant-baseline",
  "text-decoration",
  "letter-spacing",
  "clip-path",
  "filter",
  "mask",
  "marker-start",
  "marker-end",
  "stop-color",
  "stop-opacity"
];
var localUrl = (value) => value.replace(/url\(\s*(?:['"][^#'")]*|[^#'")\s][^#'")]*)?#([^'")]+)['"]?\s*\)/g, "url(#$1)");
function copyStyles(live, copy, view) {
  const style = view.getComputedStyle(live);
  for (const name of PROPERTIES) {
    let value = style.getPropertyValue(name).trim();
    if (!value) continue;
    if (name === "text-decoration") value = style.getPropertyValue("text-decoration-line");
    if (value === "normal" && name === "letter-spacing") continue;
    if ((name === "clip-path" || name === "filter" || name === "mask") && value === "none") {
      copy.removeAttribute(name);
      continue;
    }
    copy.setAttribute(name, localUrl(value));
  }
  if (style.display === "none" || style.visibility === "hidden")
    copy.setAttribute("display", "none");
  copy.removeAttribute("style");
  copy.removeAttribute("class");
}
var REFERENCE = /url\(#([^)]+)\)/g;
function normalizeInlineSvg(svg) {
  const doc = svg.ownerDocument;
  const view = doc.defaultView;
  const copy = svg.cloneNode(true);
  const live = [svg, ...Array.from(svg.querySelectorAll("*"))];
  const copies = [copy, ...Array.from(copy.querySelectorAll("*"))];
  live.forEach((node, index) => {
    const target = copies[index];
    if (target) copyStyles(node, target, view);
  });
  for (const node of Array.from(copy.querySelectorAll('[display="none"]'))) {
    if (!node.closest("defs, clipPath, linearGradient, radialGradient, marker, pattern, mask, symbol"))
      node.remove();
  }
  const present = new Set(Array.from(copy.querySelectorAll("[id]")).map((node) => node.id));
  const wanted = /* @__PURE__ */ new Set();
  for (const node of [copy, ...Array.from(copy.querySelectorAll("*"))]) {
    for (const attr of Array.from(node.attributes)) {
      for (const match of attr.value.matchAll(REFERENCE)) wanted.add(match[1]);
      if ((attr.localName === "href" || attr.name === "xlink:href") && attr.value.startsWith("#"))
        wanted.add(attr.value.slice(1));
    }
  }
  let defs;
  for (const id of wanted) {
    if (present.has(id)) continue;
    const source = doc.getElementById(id);
    if (!source || svg.contains(source)) continue;
    defs ??= copy.insertBefore(
      doc.createElementNS("http://www.w3.org/2000/svg", "defs"),
      copy.firstChild
    );
    const borrowed = source.cloneNode(true);
    const sourceNodes = [source, ...Array.from(source.querySelectorAll("*"))];
    const borrowedNodes = [borrowed, ...Array.from(borrowed.querySelectorAll("*"))];
    sourceNodes.forEach((node, index) => {
      const target = borrowedNodes[index];
      if (target) copyStyles(node, target, view);
    });
    defs.appendChild(borrowed);
    present.add(id);
  }
  return copy;
}

// src/pptx/export/pdf-vector-collect-parts.ts
var FILTER_REASON = "filterAsPicture";
var BLEND_REASON = "blendAsPicture";
var THREE_D_REASON = "threeDAsPicture";
var MEDIA_REASON = "mediaAsPicture";
var TEXT_SHADOW_REASON = "textShadowAsPicture";
var SEARCHABLE_NOTE = "searchableText";
var OPACITY_NOTE = "groupOpacity";
var SVG_REASON = "svgAsPicture";
var FILL_TEXT_REASON = "fillTextAsPicture";
var MEDIA_TAGS = /* @__PURE__ */ new Set(["canvas", "video"]);
var OPAQUE_TAGS = /* @__PURE__ */ new Set(["iframe", "object", "embed", "math"]);
var px2 = (value) => Number.parseFloat(value) || 0;
function placeholderImage(matrix, clips, alpha, box) {
  return {
    kind: "image",
    matrix,
    clips,
    alpha,
    x: box.x,
    y: box.y,
    width: box.w,
    height: box.h,
    image: { width: 0, height: 0, data: new Uint8Array() }
  };
}
function paintedBounds(matrix, box, pad, width, height) {
  const corners = [
    [box.x, box.y],
    [box.x + box.w, box.y],
    [box.x, box.y + box.h],
    [box.x + box.w, box.y + box.h]
  ].map(([cx, cy]) => [
    matrix[0] * cx + matrix[2] * cy + matrix[4],
    matrix[1] * cx + matrix[3] * cy + matrix[5]
  ]);
  const x0 = Math.max(0, Math.floor(Math.min(...corners.map((c) => c[0])) - pad));
  const y0 = Math.max(0, Math.floor(Math.min(...corners.map((c) => c[1])) - pad));
  const x1 = Math.min(width, Math.ceil(Math.max(...corners.map((c) => c[0])) + pad));
  const y1 = Math.min(height, Math.ceil(Math.max(...corners.map((c) => c[1])) + pad));
  return x1 > x0 && y1 > y0 ? { x: x0, y: y0, w: x1 - x0, h: y1 - y0 } : void 0;
}
var effectPad = (reason, box) => reason === FILTER_REASON || reason === THREE_D_REASON || reason === SHADOW_REASON ? Math.min(200, 24 + 0.25 * Math.max(box.w, box.h)) : 2;
function subtreeRasterReason(el, style, clipReadable) {
  if (style.filter && style.filter !== "none") return FILTER_REASON;
  if (style.mixBlendMode && style.mixBlendMode !== "normal" || hasMask(style) || !clipReadable)
    return BLEND_REASON;
  if (OPAQUE_TAGS.has(el.localName) || el.shadowRoot) return MEDIA_REASON;
  if (style.backgroundClip === "text" || style.getPropertyValue("-webkit-background-clip") === "text")
    return FILL_TEXT_REASON;
  return void 0;
}
function hasMask(style) {
  const mask = style.getPropertyValue("mask-image") || style.getPropertyValue("-webkit-mask-image");
  const backdrop = style.getPropertyValue("backdrop-filter") || style.getPropertyValue("-webkit-backdrop-filter");
  return !!mask && mask !== "none" || !!backdrop && backdrop !== "none";
}
var hasText = (el) => !!el.textContent?.trim();
var hasOwnText = (el) => Array.from(el.childNodes).some((node) => node.nodeType === 3 && !!node.data.trim());
function paddingBox(style, box) {
  return {
    x: box.x + px2(style.borderLeftWidth),
    y: box.y + px2(style.borderTopWidth),
    w: box.w - px2(style.borderLeftWidth) - px2(style.borderRightWidth),
    h: box.h - px2(style.borderTopWidth) - px2(style.borderBottomWidth)
  };
}
function contentBox(style, box) {
  const inner = paddingBox(style, box);
  return {
    x: inner.x + px2(style.paddingLeft),
    y: inner.y + px2(style.paddingTop),
    w: inner.w - px2(style.paddingLeft) - px2(style.paddingRight),
    h: inner.h - px2(style.paddingTop) - px2(style.paddingBottom)
  };
}
var boxClip = (matrix, box) => ({
  matrix,
  d: roundedRectPath(box.x, box.y, box.w, box.h)
});
function isCollapsedCell(el, style, view) {
  const table = style.display === "table-cell" ? el.closest("table") : null;
  return !!table && view.getComputedStyle(table).borderCollapse === "collapse";
}
function inlineSvgItem(el, style, matrix, clips, alpha, content) {
  const copy = normalizeInlineSvg(el);
  if (copy.querySelector("[filter], [mask], foreignObject, pattern")) return void 0;
  const hrefs = write.collectSvgImages(copy);
  try {
    const stand = { width: 1, height: 1, data: new Uint8Array(3) };
    write.drawSvgSubtree(new write.PdfVectorPage(10, 10), copy, new Map(hrefs.map((href) => [href, stand])));
  } catch (error) {
    if (error instanceof write.PdfFallback) return void 0;
    throw error;
  }
  const images = /* @__PURE__ */ new Map();
  return {
    item: {
      kind: "svg",
      matrix: multiply(
        matrix,
        multiply([1, 0, 0, 1, content.x, content.y], write.viewBoxMatrix(el, content.w, content.h))
      ),
      clips: style.overflow === "visible" ? clips : [...clips, boxClip(matrix, content)],
      alpha,
      svg: copy,
      images
    },
    hrefs,
    images
  };
}
function fitImage(item, image, fit) {
  const ratio = image.width / image.height;
  if (!(ratio > 0)) return;
  const boxRatio = item.width / item.height;
  const wide = fit === "cover" ? ratio > boxRatio : ratio < boxRatio;
  const w = wide ? item.height * ratio : item.width;
  const h = wide ? item.height : item.width / ratio;
  item.x += (item.width - w) / 2;
  item.y += (item.height - h) / 2;
  item.width = w;
  item.height = h;
}

// src/pptx/export/pdf-vector-raster.ts
function setStyle(saved, el, property, value) {
  const styled = el;
  if (!styled.style) return;
  saved.push({
    el: styled,
    property,
    value: styled.style.getPropertyValue(property),
    priority: styled.style.getPropertyPriority(property)
  });
  styled.style.setProperty(property, value, "important");
}
function restore(saved) {
  for (const { el, property, value, priority } of saved.reverse()) {
    if (value) el.style.setProperty(property, value, priority);
    else el.style.removeProperty(property);
  }
}
function isolateLive(stage, target, mode) {
  const saved = [];
  try {
    hideAllBut(saved, stage, target, mode);
  } catch (error) {
    restore(saved);
    throw error;
  }
  return () => restore(saved);
}
function hideAllBut(saved, stage, target, mode) {
  if (target !== stage) setStyle(saved, stage, "visibility", "hidden");
  setStyle(saved, target, "visibility", "visible");
  if (mode !== "subtree")
    for (const child of Array.from(target.children)) setStyle(saved, child, "visibility", "hidden");
  for (const el of Array.from(stage.querySelectorAll("*"))) {
    if (el === target || el.parentElement === target) continue;
    if (mode === "subtree" && target.contains(el)) continue;
    const declared = el.style?.getPropertyValue("visibility");
    if (declared && declared !== "hidden") setStyle(saved, el, "visibility", "hidden");
  }
  if (mode === "shadow") {
    setStyle(saved, target, "color", "transparent");
    setStyle(saved, target, "-webkit-text-fill-color", "transparent");
    setStyle(saved, target, "background-color", "transparent");
    setStyle(saved, target, "background-image", "none");
    for (const side of ["top", "right", "bottom", "left"])
      setStyle(saved, target, `border-${side}-color`, "transparent");
    setStyle(saved, target, "box-shadow", "none");
    setStyle(saved, target, "text-decoration-color", "transparent");
  }
}
var noFallback = () => Promise.reject(new Error("No picture fallback for this capture."));
async function rasterizeIsolated(stage, target, mode, rect, naturalWidth, naturalHeight, options) {
  const tiles = await rasterizeIsolatedTiles(
    stage,
    target,
    mode,
    rect,
    naturalWidth,
    naturalHeight,
    {
      ...options,
      maxCanvasDim: Number.POSITIVE_INFINITY
    }
  );
  return tiles?.[0]?.image;
}
async function rasterizeIsolatedTiles(stage, target, mode, rect, naturalWidth, naturalHeight, options) {
  const doc = stage.ownerDocument;
  const output = {
    width: Math.max(1, Math.round(rect.width * options.scale)),
    height: Math.max(1, Math.round(rect.height * options.scale))
  };
  const maxDim = options.maxCanvasDim ?? chunkWB5OUFFX_cjs.getMaxCanvasDimension();
  const plan = chunkOUZ46KJO_cjs.computeExportTilePlan(
    output.width,
    output.height,
    maxDim,
    Number.isFinite(maxDim) ? chunkOCRITRAE_cjs.maxCanvasAreaFor(maxDim) : Number.POSITIVE_INFINITY
  );
  const sx = output.width / Math.max(rect.width, Number.EPSILON);
  const sy = output.height / Math.max(rect.height, Number.EPSILON);
  let restoreLive = () => {
  };
  try {
    restoreLive = isolateLive(stage, target, mode);
    const work = (async () => {
      const body = await chunkOUZ46KJO_cjs.buildForeignObjectSvgBody(
        stage,
        doc,
        {
          width: naturalWidth,
          untransformedRoot: true,
          height: naturalHeight,
          ...options.externalFonts ? { externalFonts: options.externalFonts() } : {}
        }
      );
      const tiles = [];
      for (const tile of plan.tiles) {
        const placed = plan.tiled ? { x: tile.x / sx, y: tile.y / sy, width: tile.width / sx, height: tile.height / sy } : { x: 0, y: 0, width: rect.width, height: rect.height };
        const { canvas } = await chunkWB5OUFFX_cjs.rasterizeWindow(
          body,
          { ...placed, x: rect.x + placed.x, y: rect.y + placed.y },
          { width: tile.width, height: tile.height },
          void 0,
          {
            html2canvasFallback: options.html2canvasFallback ?? noFallback,
            onStrategyFailed: () => void 0
          }
        );
        const image = await drawableToPdfImage(doc, canvas, canvas.width, canvas.height, 8192);
        chunkOCRITRAE_cjs.releaseCanvas(canvas);
        if (!image) return void 0;
        tiles.push({ image, ...placed });
      }
      return tiles;
    })();
    return await settleWithin(work, RASTER_TIMEOUT_MS * plan.tiles.length, void 0);
  } catch {
    return void 0;
  } finally {
    restoreLive();
  }
}

// src/pptx/export/pdf-vector-raster-isolate.ts
var SHADOW_ONLY_DECLARATIONS = [
  "color:transparent",
  "-webkit-text-fill-color:transparent",
  "background-color:transparent",
  "background-image:none",
  "border-top-color:transparent",
  "border-right-color:transparent",
  "border-bottom-color:transparent",
  "border-left-color:transparent",
  "box-shadow:none",
  "text-decoration-color:transparent"
];
var VISIBILITY = /* @__PURE__ */ new Set(["visible", "hidden", "collapse"]);
function isolatedVisibilities(tree, target, mode) {
  const { parents, visibility, declared } = tree;
  const out = [];
  const inside = [];
  for (let i = 0; i < parents.length; i++) {
    const parent = parents[i] ?? -1;
    const own = visibility[i] ?? "";
    const set = declared[i] ?? "";
    inside.push(i === target || parent >= 0 && inside[parent] === true);
    let value;
    if (i === target) value = "visible";
    else if (!inside[i] || mode !== "subtree") value = "hidden";
    else if (VISIBILITY.has(set)) value = set;
    else if (own && own !== (visibility[parent] ?? "")) value = own;
    else value = out[parent] ?? "visible";
    out.push(value);
  }
  return out;
}
function shownSubtrees(parents, shown) {
  const any = shown.map((value) => value === "visible");
  for (let i = any.length - 1; i > 0; i--) {
    const parent = parents[i] ?? -1;
    if (any[i] && parent >= 0) any[parent] = true;
  }
  return any;
}
function isolatedMarkup(template, target, mode, options = {}) {
  const { prune = true } = options;
  const shown = isolatedVisibilities(template, target, mode);
  const anyShown = shownSubtrees(template.parents, shown);
  const leaveOut = (element) => prune && template.prunable[element] === true && !anyShown[element];
  const shadow = options.shadowStyle ?? SHADOW_ONLY_DECLARATIONS.map((declaration) => `;${declaration}!important`).join("");
  const { chunks, ops } = template;
  const out = [];
  for (let k = 0; k < ops.length; k++) {
    out.push(chunks[k] ?? "");
    const op = ops[k];
    if (op.kind === "style") {
      out.push(`visibility:${shown[op.element]}!important`);
      if (op.element === target && mode === "shadow") out.push(shadow);
    } else if (op.kind === "open" && leaveOut(op.element)) {
      k = op.end;
    }
  }
  out.push(chunks[ops.length] ?? "");
  return out.join("");
}

// src/pptx/export/pdf-vector-raster-live.ts
var RASTER_VISIBILITY_ATTRIBUTE = "data-pdf-raster-visibility";
function markDeclaredVisibility(stage) {
  const marked = [];
  const unmark = () => {
    for (const el of marked) el.removeAttribute(RASTER_VISIBILITY_ATTRIBUTE);
  };
  try {
    for (const el of [stage, ...stage.querySelectorAll("*")]) {
      const declared = el.style?.getPropertyValue("visibility");
      if (!declared) continue;
      el.setAttribute(RASTER_VISIBILITY_ATTRIBUTE, declared);
      marked.push(el);
    }
  } catch (error) {
    unmark();
    throw error;
  }
  return unmark;
}
function shadowTargetStyle(stage, target, readComputedStyle = (el) => window.getComputedStyle(el)) {
  const restoreLive = isolateLive(stage, target, "shadow");
  let text;
  try {
    text = chunkFI2ATACZ_cjs.withAuthoredStrokeWidths(stage, () => chunkOUZ46KJO_cjs.buildInlineStyleText(readComputedStyle(target)));
  } finally {
    restoreLive();
  }
  const scratch = target.cloneNode(false);
  scratch.setAttribute("style", text);
  chunkKCPJIUXR_cjs.prepareExportClone(scratch);
  const out = [];
  for (let i = 0; i < scratch.style.length; i++) {
    const property = scratch.style.item(i);
    out.push(`;${property}:${scratch.style.getPropertyValue(property)}!important`);
  }
  return out.join("").replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

// src/pptx/export/pdf-vector-raster-template.ts
var OUT_OF_FLOW = /* @__PURE__ */ new Set(["absolute", "fixed"]);
var SCROLLS = /* @__PURE__ */ new Set(["auto", "scroll", "overlay"]);
var COUNTERS = ["counter-reset", "counter-increment", "counter-set"];
function styleValue(el, property) {
  return el.style?.getPropertyValue(property) ?? "";
}
function referencedFromOutside(subtree, markup, start, end) {
  const ids = [subtree, ...subtree.querySelectorAll("[id]")].map((el) => el.getAttribute("id")).filter((id) => !!id);
  for (const id of ids) {
    const needle = `#${id}`;
    for (let at = markup.indexOf(needle); at >= 0; at = markup.indexOf(needle, at + 1))
      if (at < start || at >= end) return true;
  }
  return false;
}
function buildIsolatedTemplate(clone, targetAttribute) {
  const doc = clone.ownerDocument;
  const elements = [clone, ...clone.querySelectorAll("*")];
  const index = new Map(elements.map((el, i) => [el, i]));
  const parents = [];
  const visibility = [];
  const declared = [];
  const counted = [];
  const targets = /* @__PURE__ */ new Map();
  elements.forEach((el, i) => {
    parents.push(el.parentElement ? index.get(el.parentElement) ?? -1 : -1);
    visibility.push(styleValue(el, "visibility"));
    declared.push(el.getAttribute(RASTER_VISIBILITY_ATTRIBUTE) ?? "");
    el.removeAttribute(RASTER_VISIBILITY_ATTRIBUTE);
    counted.push(COUNTERS.some((property) => !["", "none"].includes(styleValue(el, property))));
    const tag = el.getAttribute(targetAttribute);
    if (tag !== null) {
      targets.set(tag, i);
      el.removeAttribute(targetAttribute);
    }
  });
  for (let i = elements.length - 1; i > 0; i--) if (counted[i]) counted[parents[i]] = true;
  const nonce = `p${crypto.randomUUID().replaceAll("-", "")}`;
  const candidates = /* @__PURE__ */ new Set();
  elements.forEach((el, i) => {
    const parent = el.parentElement;
    if (!parent || i === 0 || counted[i] || !OUT_OF_FLOW.has(styleValue(el, "position"))) return;
    if (SCROLLS.has(styleValue(parent, "overflow-x")) || SCROLLS.has(styleValue(parent, "overflow-y")))
      return;
    candidates.add(i);
    parent.insertBefore(doc.createComment(`${nonce}b${i}`), el);
    parent.insertBefore(doc.createComment(`${nonce}e${i}`), el.nextSibling);
  });
  elements.forEach((el, i) => {
    const own = el.getAttribute("style");
    el.setAttribute("style", `${own ? `${own};` : ""}--${nonce}-${i}:0`);
  });
  const markup = new XMLSerializer().serializeToString(clone);
  const chunks = [];
  const ops = [];
  const opened = [];
  const ranges = /* @__PURE__ */ new Map();
  const marker = new RegExp(`--${nonce}-(\\d+):0|<!--${nonce}([be])(\\d+)-->`, "gu");
  let at = 0;
  for (const match of markup.matchAll(marker)) {
    const found = match.index ?? 0;
    chunks.push(markup.slice(at, found));
    at = found + match[0].length;
    if (match[1] !== void 0) {
      ops.push({ kind: "style", element: Number(match[1]) });
      continue;
    }
    const element = Number(match[3]);
    if (match[2] === "b") {
      opened.push({ op: ops.length, start: at });
      ops.push({ kind: "open", element, end: -1 });
      continue;
    }
    const open = opened.pop();
    const openOp = open && ops[open.op];
    if (!open || openOp?.kind !== "open" || openOp.element !== element)
      throw new Error("The clone markers are out of order.");
    openOp.end = ops.length;
    ranges.set(element, [open.start, found]);
    ops.push({ kind: "close", element });
  }
  chunks.push(markup.slice(at));
  if (ops.filter((op) => op.kind === "style").length !== elements.length)
    throw new Error("A clone element lost its style slot.");
  const prunable = elements.map((el, i) => {
    const range = ranges.get(i);
    return !!range && candidates.has(i) && !referencedFromOutside(el, markup, range[0], range[1]);
  });
  return {
    template: { parents, visibility, declared, prunable, chunks, ops },
    targets
  };
}

// src/pptx/export/pdf-vector-raster-batch.ts
var RASTER_TARGET_ATTRIBUTE = "data-pdf-raster-target";
async function prepareIsolatedRasterBase(stage, targets, options = {}) {
  const doc = stage.ownerDocument;
  let unmark = () => {
  };
  try {
    unmark = markDeclaredVisibility(stage);
    for (const [target, tag] of targets) target.setAttribute(RASTER_TARGET_ATTRIBUTE, tag);
    const prepared = await settleWithin(
      chunkOUZ46KJO_cjs.prepareForeignObjectClone(stage, doc, {
        untransformedRoot: true,
        ...options.readComputedStyle ? { readComputedStyle: options.readComputedStyle } : {},
        ...options.externalFonts ? { externalFonts: options.externalFonts() } : {}
      }),
      RASTER_TIMEOUT_MS,
      void 0
    );
    if (!prepared) return void 0;
    return {
      ...buildIsolatedTemplate(prepared.clone, RASTER_TARGET_ATTRIBUTE),
      fontFaceCss: prepared.fontFaceCss,
      allEmbedded: prepared.allEmbedded
    };
  } finally {
    unmark();
    for (const target of targets.keys()) target.removeAttribute(RASTER_TARGET_ATTRIBUTE);
  }
}
var liveStageOnly = () => Promise.reject(new Error("Drawn from the live stage instead."));
async function rasterizeIsolatedBatch(stage, requests, naturalWidth, naturalHeight, options) {
  const doc = stage.ownerDocument;
  const tags = /* @__PURE__ */ new Map();
  for (const { target } of requests) if (!tags.has(target)) tags.set(target, String(tags.size));
  const base = requests.length ? await prepareIsolatedRasterBase(stage, tags, options).catch(() => void 0) : void 0;
  const one = (request) => rasterizeIsolated(
    stage,
    request.target,
    request.mode,
    request.rect,
    naturalWidth,
    naturalHeight,
    options
  );
  const out = [];
  for (const request of requests) {
    const target = base?.allEmbedded ? base.targets.get(tags.get(request.target)) : void 0;
    if (!base || target === void 0) {
      out.push(await one(request));
      continue;
    }
    const { rect, mode } = request;
    const output = {
      width: Math.max(1, Math.round(rect.width * options.scale)),
      height: Math.max(1, Math.round(rect.height * options.scale))
    };
    let shadowStyle;
    try {
      if (mode === "shadow")
        shadowStyle = shadowTargetStyle(stage, request.target, options.readComputedStyle);
    } catch {
      out.push(await one(request));
      continue;
    }
    const work = (async () => {
      const markup = isolatedMarkup(base.template, target, mode, {
        ...shadowStyle === void 0 ? {} : { shadowStyle }
      });
      const body = {
        bodyMarkup: chunkOUZ46KJO_cjs.foreignObjectBodyMarkup(markup, base.fontFaceCss, {
          width: naturalWidth,
          height: naturalHeight
        }),
        allEmbedded: true,
        naturalWidth,
        naturalHeight
      };
      const { canvas } = await chunkWB5OUFFX_cjs.rasterizeWindow(body, rect, output, void 0, {
        html2canvasFallback: liveStageOnly
      });
      return await drawableToPdfImage(doc, canvas, canvas.width, canvas.height, 8192);
    })();
    out.push(await settleWithin(work, RASTER_TIMEOUT_MS, void 0) ?? await one(request));
  }
  return out;
}
function externalFontCache(doc) {
  let key;
  let value;
  return () => {
    const links = Array.from(
      doc.querySelectorAll('link[rel="stylesheet"]'),
      (link) => link.getAttribute("href")
    ).join("\n");
    if (value === void 0 || links !== key) {
      key = links;
      value = chunkOUZ46KJO_cjs.collectExternalFontFaceCss(doc, chunkOUZ46KJO_cjs.fetchAsDataUrl);
    }
    return value;
  };
}
var COMPLEX_SCRIPT = new RegExp(
  "[\u0590-\u08FF\u0900-\u0DFF\u0F00-\u0FFF\u1000-\u109F\u1780-\u17FF\u1800-\u18AF\uA840-\uA87F\uFB1D-\uFDFF\uFE70-\uFEFF\u200F\u202B\u202E]|\u200D|\\p{M}",
  "u"
);
var needsShaping = (text) => COMPLEX_SCRIPT.test(text);
var MAX_TEXT_TOKENS = 2e4;
function rectsOf(range) {
  return Array.from(range.getClientRects()).filter((rect) => rect.width > 0 && rect.height > 0);
}
function applyTextTransform(text, transform) {
  switch (transform) {
    case "uppercase":
      return text.toUpperCase();
    case "lowercase":
      return text.toLowerCase();
    case "capitalize":
      return text.replace(
        /(^|\s)(\S)/g,
        (_, space, ch) => space + ch.toUpperCase()
      );
    default:
      return text;
  }
}
function ascentRatio(family, bold, italic, fonts) {
  const font = fonts?.has(family) ? fonts.pick(family, bold, italic, "x") : void 0;
  if (font) {
    const ascent = font.font.ascent, descent = Math.abs(font.font.descent);
    if (ascent > 0 && ascent + descent > 0) return ascent / (ascent + descent);
  }
  return 0.81;
}
function measureTextNode(node, style, context, tokenBudget) {
  const raw = node.data;
  if (!raw.trim()) return { items: [], tokens: 0 };
  const vertical = !/^horizontal/.test(style.writingMode || "horizontal-tb");
  const display = applyTextTransform(raw, style.textTransform);
  const shaping = needsShaping(display);
  const weight = style.fontWeight;
  const bold = weight === "bold" || Number.parseInt(weight, 10) >= 600;
  const italic = /italic|oblique/.test(style.fontStyle);
  const family = style.fontFamily;
  const noFont = !shaping && !context.invisible && !write.canWritePdfText(display.replace(/\s+/g, " ").trim(), family, bold, italic, context.fonts);
  const picture = vertical || shaping || noFont;
  const color = cssColor(style.getPropertyValue("-webkit-text-fill-color") || style.color);
  if (color === void 0) return { items: [], tokens: 0, raster: "textColourAsPicture" };
  const doc = node.ownerDocument;
  const range = doc.createRange();
  const pre = /^(pre|pre-wrap|break-spaces)$/.test(style.whiteSpace);
  const tokens = [];
  const k = context.scale;
  const token = (start, end, r) => ({
    start,
    end,
    left: (r.left - context.originX) / k,
    right: (r.right - context.originX) / k,
    top: (r.top - context.originY) / k,
    height: r.height / k
  });
  const words = [...raw.matchAll(/\S+/g)];
  if (words.length > tokenBudget) return { items: [], tokens: words.length };
  for (const word of words) {
    const start = word.index;
    const end = start + word[0].length;
    range.setStart(node, start);
    range.setEnd(node, end);
    const rects = rectsOf(range);
    if (rects.length === 1 && (!vertical || end - start === 1)) {
      const r = rects[0];
      tokens.push(token(start, end, r));
      continue;
    }
    if (!rects.length) continue;
    for (let i = start; i < end; i++) {
      range.setStart(node, i);
      range.setEnd(node, i + 1);
      const r = rectsOf(range)[0];
      if (r) tokens.push(token(i, i + 1, r));
    }
  }
  range.detach?.();
  if (!tokens.length) return { items: [], tokens: words.length };
  const size = Number.parseFloat(style.fontSize) || 16;
  const ratio = ascentRatio(family, bold, italic, context.fonts);
  const decoration = style.textDecorationLine || "";
  const justify = /justify/.test(style.textAlign);
  const items = [];
  const flush = (group2) => {
    const first = group2[0], last = group2[group2.length - 1];
    const text = pre ? display.slice(first.start, last.end) : group2.map(
      (token2, i) => (i && token2.start !== group2[i - 1].end ? " " : "") + display.slice(token2.start, token2.end)
    ).join("");
    const height = Math.max(...group2.map((token2) => token2.height));
    items.push({
      kind: "text",
      matrix: context.matrix,
      clips: context.clips,
      alpha: context.alpha,
      text,
      x: first.left,
      baseline: first.top + height * ratio,
      width: last.right - first.left,
      size,
      family,
      bold,
      italic,
      color: color ?? { r: 0, g: 0, b: 0, a: 0 },
      ...decoration.includes("underline") ? { underline: true } : {},
      ...decoration.includes("line-through") ? { strike: true } : {},
      ...context.invisible || picture || !color ? { invisible: true } : {}
    });
  };
  let group = [];
  for (const token2 of tokens) {
    const previous = group[group.length - 1];
    const sameLine = previous && !vertical && Math.abs(token2.top - previous.top) < Math.max(token2.height, previous.height) * 0.5 && token2.left >= previous.right - 1 && !justify && // Characters of a broken word join without spaces; words join with one.
    (token2.start === previous.end || display.slice(previous.end, token2.start).trim() === "");
    if (previous && !sameLine) {
      flush(group);
      group = [];
    }
    group.push(token2);
  }
  if (group.length) flush(group);
  return {
    items,
    tokens: words.length,
    ...picture && !context.invisible ? {
      raster: vertical ? "verticalTextAsPicture" : shaping ? "complexScriptAsPicture" : "noFontTextAsPicture"
    } : {}
  };
}

// src/pptx/export/pdf-vector-link-rects.ts
function joinLinkRects(a, b, writingMode) {
  const vertical = /^(vertical|sideways)/.test(writingMode);
  const [lineStart, lineEnd, start, end] = vertical ? [0, 2, 1, 3] : [1, 3, 0, 2];
  const tolerance = 0.25;
  if (Math.abs(a[lineStart] - b[lineStart]) >= tolerance || Math.abs(a[lineEnd] - b[lineEnd]) >= tolerance || a[start] > b[end] + tolerance || b[start] > a[end] + tolerance) {
    return void 0;
  }
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
}

// src/pptx/export/pdf-vector-transforms.ts
var PROPERTIES2 = ["transform", "translate", "rotate", "scale"];
function individualMatrix(style) {
  let m = [1, 0, 0, 1, 0, 0];
  const translate = style.getPropertyValue("translate").trim();
  if (translate && translate !== "none") {
    const [x = "0", y = "0", z] = translate.split(/\s+/);
    if (z || !/px$|^0$/.test(x) || !/px$|^0$/.test(y)) return void 0;
    m = multiply(m, [1, 0, 0, 1, Number.parseFloat(x), Number.parseFloat(y)]);
  }
  const rotate = style.getPropertyValue("rotate").trim();
  if (rotate && rotate !== "none") {
    if (!/^-?[\d.]+deg$/.test(rotate)) return void 0;
    const a = Number.parseFloat(rotate) * Math.PI / 180;
    m = multiply(m, [Math.cos(a), Math.sin(a), -Math.sin(a), Math.cos(a), 0, 0]);
  }
  const scale = style.getPropertyValue("scale").trim();
  if (scale && scale !== "none") {
    const [x = "1", y = x, z] = scale.split(/\s+/);
    if (z && z !== "1") return void 0;
    m = multiply(m, [Number.parseFloat(x), 0, 0, Number.parseFloat(y), 0, 0]);
  }
  return m;
}
var isIdentity = (m) => m[0] === 1 && m[1] === 0 && m[2] === 0 && m[3] === 1 && m[4] === 0 && m[5] === 0;
function neutraliseTransforms(stage, view, read) {
  const found = [];
  const boxes = Array.from(stage.querySelectorAll("*")).filter(
    // SVG content keeps its own (attribute) transforms: the SVG converter applies them.
    (el) => !el.parentElement?.closest("svg")
  );
  for (const el of boxes) {
    const style = view.getComputedStyle(el);
    const main = cssMatrix(style.transform);
    const individual = individualMatrix(style);
    if (main && individual && isIdentity(main) && isIdentity(individual)) continue;
    const local = main && individual ? multiply(individual, main) : void 0;
    found.push({ el, ...local ? { local } : {}, origin: style.transformOrigin });
  }
  const saved = [];
  for (const { el } of found) {
    const styled = el;
    if (!styled.style) continue;
    for (const property of PROPERTIES2) {
      saved.push({
        el: styled,
        property,
        value: styled.style.getPropertyValue(property),
        priority: styled.style.getPropertyPriority(property)
      });
      styled.style.setProperty(property, "none", "important");
    }
  }
  try {
    const stageRect = stage.getBoundingClientRect();
    const scale = stage.offsetWidth > 0 ? stageRect.width / stage.offsetWidth : 1;
    const measure = {
      originX: stageRect.left,
      originY: stageRect.top,
      scale: scale > 0 ? scale : 1
    };
    const transforms = /* @__PURE__ */ new Map();
    for (const entry of found) {
      if (!entry.local) {
        transforms.set(entry.el, {});
        continue;
      }
      const rect = entry.el.getBoundingClientRect();
      const [ox0, oy0] = cssOrigin(
        entry.origin,
        rect.width / measure.scale,
        rect.height / measure.scale
      );
      const ox = (rect.left - measure.originX) / measure.scale + ox0;
      const oy = (rect.top - measure.originY) / measure.scale + oy0;
      transforms.set(entry.el, {
        local: multiply(multiply([1, 0, 0, 1, ox, oy], entry.local), [1, 0, 0, 1, -ox, -oy])
      });
    }
    return read(transforms, measure);
  } finally {
    for (const { el, property, value, priority } of saved.reverse()) {
      if (value) el.style.setProperty(property, value, priority);
      else el.style.removeProperty(property);
    }
  }
}

// src/pptx/export/pdf-vector-collect.ts
async function collectSlide(stage, options) {
  const doc = stage.ownerDocument;
  const view = doc.defaultView;
  const items = [];
  const notes = new chunkWB5OUFFX_cjs.PdfDiagnosticSet();
  const pending = [];
  const rasters = [];
  const svgImages = [];
  let previousLink;
  let tokens = 0;
  let picture;
  let pictures = 0;
  const W = options.canvasWidth, H = options.canvasHeight;
  const layoutW = stage.offsetWidth || W, layoutH = stage.offsetHeight || H;
  const sx = W / layoutW, sy = H / layoutH;
  let measure = { originX: 0, originY: 0, scale: 1 };
  let transforms = /* @__PURE__ */ new Map();
  const boxOf = (el) => {
    const rect = el.getBoundingClientRect();
    const k = measure.scale;
    return {
      x: (rect.left - measure.originX) / k,
      y: (rect.top - measure.originY) / k,
      w: rect.width / k,
      h: rect.height / k
    };
  };
  const raster = (target, mode, matrix, box, pad, reason) => {
    notes.add(reason);
    const bounds = paintedBounds(matrix, box, pad, W, H);
    if (!bounds) return;
    const item = placeholderImage(write.IDENTITY, [], 1, bounds);
    items.push(item);
    rasters.push({ item, target, mode });
  };
  const walk = (el, ctx) => {
    if (picture || chunkKCPJIUXR_cjs.isExportIgnoredElement(el) || options.ignoreElement?.(el)) return;
    const style = view.getComputedStyle(el);
    if (style.display === "none") return;
    const box = boxOf(el);
    let matrix = ctx.matrix;
    const transform = transforms.get(el);
    let reason;
    if (transform?.local) matrix = multiply(matrix, transform.local);
    else if (transform && !ctx.invisible) reason = THREE_D_REASON;
    const opacity = Number.parseFloat(style.opacity);
    const alpha = ctx.alpha * (Number.isFinite(opacity) ? opacity : 1);
    if (alpha <= 1e-3) return;
    if (opacity < 1 && el.childElementCount > 1 && !ctx.invisible) notes.add(OPACITY_NOTE);
    const clip = clipPathData(style.clipPath, box.w, box.h);
    if (!ctx.invisible) reason ??= subtreeRasterReason(el, style, clip !== void 0);
    if (reason) {
      raster(el, "subtree", matrix, box, effectPad(reason, box), reason);
      if (hasText(el)) notes.add(SEARCHABLE_NOTE);
      walkChildren(el, { matrix, clips: ctx.clips, alpha, invisible: true }, style);
      return;
    }
    const visible = style.visibility === "visible";
    const clipMatrix = multiply(matrix, [1, 0, 0, 1, box.x, box.y]);
    const clips = clip ? [...ctx.clips, { matrix: clipMatrix, d: clip.d, evenOdd: clip.evenOdd }] : ctx.clips;
    const link = visible && el.getAttribute("data-pptx-hyperlink");
    if (link) {
      const { originX, originY, scale } = measure;
      for (const { left, top, right, bottom } of el.getClientRects()) {
        if (right <= left || bottom <= top) continue;
        const item = {
          kind: "link",
          url: link,
          matrix,
          clips,
          alpha,
          rect: [
            (left - originX) / scale,
            (top - originY) / scale,
            (right - originX) / scale,
            (bottom - originY) / scale
          ]
        };
        const writingMode = style.writingMode;
        const previous = previousLink?.item;
        if (previous?.url === link && previousLink?.writingMode === writingMode && previous.clips === clips && previous.matrix.every((value, index) => value === matrix[index])) {
          const joined = joinLinkRects(previous.rect, item.rect, writingMode);
          if (joined) {
            previous.rect = joined;
            continue;
          }
        }
        items.push(item);
        previousLink = { item, writingMode };
      }
    }
    if (visible && !ctx.invisible) {
      const shadow = el === stage ? "none" : el.getAttribute("data-export-original-box-shadow") ?? style.boxShadow;
      const geometry = { x: box.x, y: box.y, width: box.w, height: box.h };
      const collapsed = isCollapsedCell(el, style, view);
      const paint = paintBox(style, geometry, matrix, clips, alpha, shadow, collapsed);
      if (paint.raster) {
        const own = hasOwnText(el);
        raster(
          el,
          own ? "subtree" : "self",
          matrix,
          box,
          effectPad(paint.raster, box),
          paint.raster
        );
        if (own) {
          notes.add(SEARCHABLE_NOTE);
          walkChildren(el, { matrix, clips, alpha, invisible: true }, style);
          return;
        }
      } else {
        items.push(...paint.items);
        if (paint.image) {
          const { href, fit, item } = paint.image;
          const failure = "backgroundPictureMissing";
          pending.push({ item, fit, load: () => decodePdfImage(doc, href), failure });
        }
      }
    }
    const tag = el.localName;
    const content = contentBox(style, box);
    if (tag === "img" || MEDIA_TAGS.has(tag)) {
      if (!visible || ctx.invisible || !(content.w > 0 && content.h > 0)) return;
      const media = el;
      const natural = tag === "img" ? [media.naturalWidth, media.naturalHeight] : [media.width, media.height];
      if (tag !== "img") notes.add(MEDIA_REASON);
      const item = placeholderImage(matrix, [...clips, boxClip(matrix, content)], alpha, content);
      items.push(item);
      const fit = style.objectFit === "cover" ? "cover" : style.objectFit === "contain" ? "contain" : "fill";
      const load = () => tag === "video" ? videoPicture(doc, media) : drawableToPdfImage(doc, media, natural[0] ?? 0, natural[1] ?? 0);
      pending.push({
        item,
        fit,
        load,
        failure: "pictureMissing",
        ...tag !== "img" ? { frame: true } : {}
      });
      return;
    }
    if (tag === "svg") {
      if (ctx.invisible) {
        walkChildren(el, { ...ctx, matrix, clips, alpha }, style);
        return;
      }
      const svg = inlineSvgItem(el, style, matrix, clips, alpha, content);
      if (!svg) {
        raster(el, "subtree", matrix, box, 24, SVG_REASON);
        return;
      }
      svgImages.push({ hrefs: svg.hrefs, map: svg.images });
      items.push(svg.item);
      return;
    }
    const overflow = style.overflowX !== "visible" || style.overflowY !== "visible";
    const childClips = overflow ? [...clips, boxClip(matrix, paddingBox(style, box))] : clips;
    walkChildren(el, { matrix, clips: childClips, alpha, invisible: ctx.invisible }, style);
  };
  const walkChildren = (el, ctx, style) => {
    if (el.localName === "svg" && ctx.invisible) return;
    const children = Array.from(el.childNodes).map((node, index) => {
      let z = 0;
      if (node.nodeType === 1) {
        const cs = view.getComputedStyle(node);
        if (cs.position !== "static" && cs.zIndex !== "auto")
          z = Number.parseInt(cs.zIndex, 10) || 0;
      }
      return { node, z, index };
    });
    children.sort((a, b) => a.z - b.z || a.index - b.index);
    let shadowDone = false;
    let textPicture = false;
    for (const { node } of children) {
      if (picture) return;
      if (node.nodeType === 1) {
        walk(node, ctx);
        continue;
      }
      if (node.nodeType !== 3 || style.visibility !== "visible") continue;
      const text = node;
      const shadowed = style.textShadow && style.textShadow !== "none";
      if (!shadowDone && !ctx.invisible && shadowed && text.data.trim()) {
        shadowDone = true;
        raster(el, "shadow", ctx.matrix, boxOf(el), 24, TEXT_SHADOW_REASON);
      }
      const result = measureTextNode(
        text,
        style,
        {
          matrix: ctx.matrix,
          clips: ctx.clips,
          alpha: ctx.alpha,
          ...measure,
          ...options.fonts ? { fonts: options.fonts } : {},
          invisible: ctx.invisible
        },
        MAX_TEXT_TOKENS - tokens
      );
      tokens += result.tokens;
      if (tokens > MAX_TEXT_TOKENS) {
        picture = "slideTooMuchText";
        return;
      }
      if (result.raster) {
        if (!textPicture) raster(el, "subtree", ctx.matrix, boxOf(el), 4, result.raster);
        else notes.add(result.raster);
        textPicture = true;
        items.push(...result.items.map((item) => ({ ...item, invisible: true })));
      } else items.push(...result.items);
    }
  };
  if (doc.fonts) await settleWithin(doc.fonts.ready, FONTS_TIMEOUT_MS, void 0);
  chunkFI2ATACZ_cjs.withAuthoredStrokeWidths(
    stage,
    () => neutraliseTransforms(stage, view, (found, stageMeasure) => {
      transforms = found;
      measure = stageMeasure;
      walk(stage, { matrix: [sx, 0, 0, sy, 0, 0], clips: [], alpha: 1, invisible: false });
    })
  );
  if (!picture && rasters.length > (options.maxRasters ?? 32)) picture = "slideTooManyEffects";
  if (picture) {
    return {
      items: items.filter((item) => item.kind === "text" || item.kind === "link").map((item) => item.kind === "text" ? { ...item, invisible: true } : item),
      diagnostics: [{ code: picture }, { code: SEARCHABLE_NOTE }],
      pictures: 0,
      picture
    };
  }
  const failed = /* @__PURE__ */ new Set();
  for (const request of pending) {
    const image = await settleWithin(request.load(), IMAGE_TIMEOUT_MS, void 0);
    if (!image) {
      failed.add(request.item);
      notes.add(request.failure);
      continue;
    }
    if (request.frame) pictures++;
    request.item.image = image;
    if (request.fit && request.fit !== "fill") fitImage(request.item, image, request.fit);
  }
  for (const { hrefs, map } of svgImages)
    for (const href of hrefs.slice(0, 500)) {
      const image = await settleWithin(decodePdfImage(doc, href), IMAGE_TIMEOUT_MS, void 0);
      if (image) map.set(href, image);
    }
  const images = await rasterizeIsolatedBatch(
    stage,
    rasters.map(({ item, target, mode }) => ({
      target,
      mode,
      rect: { x: item.x / sx, y: item.y / sy, width: item.width / sx, height: item.height / sy }
    })),
    layoutW,
    layoutH,
    {
      scale: (options.rasterScale ?? 2) * sx,
      ...options.html2canvasFallback ? { html2canvasFallback: options.html2canvasFallback } : {},
      ...options.externalFonts ? { externalFonts: options.externalFonts } : {}
    }
  );
  rasters.forEach(({ item }, i) => {
    const image = images[i];
    if (image) {
      item.image = image;
      pictures++;
    } else {
      failed.add(item);
      notes.add("effectMissing");
    }
  });
  return {
    items: items.filter((item) => !failed.has(item)),
    diagnostics: notes.toArray(),
    pictures
  };
}
async function optimizeSlideImages(items, cache, doc) {
  const encodeJpeg = doc ? canvasJpegEncoder(doc) : void 0;
  let downsampled = 0;
  for (const item of items) {
    if (item.kind !== "image") continue;
    const source = item.image;
    const [a, b, c, d] = item.matrix;
    let width = item.width * Math.hypot(a, b);
    let height = item.height * Math.hypot(c, d);
    const hit = cache.get(source);
    if (hit && hit.width >= width && hit.height >= height) {
      item.image = hit.resource;
      continue;
    }
    width = Math.max(width, hit?.width ?? 0);
    height = Math.max(height, hit?.height ?? 0);
    const result = await write.optimizePdfPicture(source, width, height, {
      optimizeFor: "minimumSize",
      ...encodeJpeg && { encodeJpeg }
    });
    cache.set(source, { width, height, resource: result.resource });
    item.image = result.resource;
    if (result.downsampled) downsampled++;
  }
  return downsampled;
}
function canvasJpegEncoder(doc) {
  return async (width, height, rgb, quality) => {
    const canvas = doc.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const context = canvas.getContext("2d");
    if (!context) throw new Error("No canvas");
    const rgba = new Uint8ClampedArray(width * height * 4);
    for (let i = 0, j = 0; i < rgb.length; i += 3, j += 4) {
      rgba[j] = rgb[i];
      rgba[j + 1] = rgb[i + 1];
      rgba[j + 2] = rgb[i + 2];
      rgba[j + 3] = 255;
    }
    context.putImageData(new ImageData(rgba, width, height), 0, 0);
    const blob = await new Promise(
      (resolve) => canvas.toBlob(resolve, "image/jpeg", quality)
    );
    if (!blob) throw new Error("No JPEG");
    return new Uint8Array(await blob.arrayBuffer());
  };
}

// src/pptx/export/pdf-vector-export.ts
async function exportSlidesVectorPdf(options) {
  const indexes = chunkOUZ46KJO_cjs.selectPdfSlides(options.slides, options);
  if (!indexes.length) throw new Error("There are no slides to export.");
  const localFonts = await chunkCQNRC6XU_cjs.collectLocalFontFiles(options.document);
  const fonts = new write.PdfFontSet([...options.fonts ?? [], ...localFonts], {
    embedAll: options.publication?.pdfA === true
  });
  const W = options.canvasSize.width, H = options.canvasSize.height;
  const externalFonts = externalFontCache(options.document);
  const reports = [];
  const optimizedImages = /* @__PURE__ */ new Map();
  const slideSize = options.slideSize && options.slideSize.widthEmu > 0 && options.slideSize.heightEmu > 0 ? options.slideSize : void 0;
  const publication = options.publication;
  const paper = publication?.layout && publication.layout !== "slides" ? {
    notesWidthEmu: (publication.paper?.width ?? 816) * 9525,
    notesHeightEmu: (publication.paper?.height ?? 1056) * 9525,
    ...publication.notesMaster && { notesMaster: publication.notesMaster }
  } : {};
  function* outlineSlides() {
    for (const [progress, index] of indexes.entries()) {
      options.onProgress?.(progress, indexes.length);
      const slide = options.slides[index];
      const { title, body } = chunkOUZ46KJO_cjs.resolveSlideOutlineElements({
        elements: slide.elements?.filter((element) => !element.hidden) ?? []
      });
      reports.push({ index, mode: "vector", pictures: 0, diagnostics: [] });
      yield {
        index,
        title: title ? chunkOUZ46KJO_cjs.readElementParagraphs(title).map((row) => row.text).join(" ") : "",
        body: body.flatMap(chunkOUZ46KJO_cjs.readElementParagraphs)
      };
    }
    options.onProgress?.(indexes.length, indexes.length);
  }
  const { bytes, pages, level } = publication?.outline ? pdfExport.writePptxPdfOutline({
    slides: outlineSlides(),
    fonts,
    width: (publication.paper?.width ?? 816) * 0.75,
    height: (publication.paper?.height ?? 1056) * 0.75,
    title: options.title,
    properties: publication.includeProperties ? publication.properties : void 0,
    pdfA: publication.pdfA,
    tagged: publication.tagged,
    signal: options.signal,
    onMissingGlyphs() {
      const report = reports.at(-1);
      if (report && !report.diagnostics.length)
        report.diagnostics.push({ code: "unsearchableText" });
    }
  }) : await pdfExport.writePptxPdfPages({
    data: { ...options.canvasSize, ...slideSize, ...paper, slides: options.slides },
    indexes,
    ...publication?.layout && { layout: publication.layout },
    ...options.orderedSlideIndexes !== void 0 && { preserveRepeatedSlides: true },
    ...publication?.pdfA && { pdfA: true },
    ...publication?.tagged && { tagged: true },
    ...publication?.includeProperties && publication.properties && { properties: publication.properties },
    paintNotes(page, slideBox, index, section) {
      return pdfExport.paintPptxPdfNotes({
        page,
        slideBox,
        section,
        slide: options.slides[index],
        fonts,
        master: publication?.notesMaster,
        onMissingGlyphs: () => reports.at(-1)?.diagnostics.push({ code: "unsearchableText" })
      });
    },
    title: options.title,
    signal: options.signal,
    onProgress: options.onProgress,
    async prepareSlide(index) {
      const mounted = await options.mountSlide(index);
      if (!mounted && publication) throw new Error("Unable to capture a selected slide.");
      if (!mounted) return void 0;
      const stage = "stage" in mounted ? mounted.stage : mounted;
      const html2canvasFallback = ("stage" in mounted ? mounted.html2canvasFallback : void 0) ?? options.html2canvasFallback;
      const collected = publication?.pictures ? { items: [], pictures: 0, diagnostics: [] } : await collectSlide(stage, {
        canvasWidth: W,
        canvasHeight: H,
        fonts,
        externalFonts,
        ...options.rasterScale ? { rasterScale: options.rasterScale } : {},
        ...html2canvasFallback ? { html2canvasFallback } : {},
        ...options.ignoreElement ? { ignoreElement: options.ignoreElement } : {}
      });
      let items = collected.items;
      let mode = "vector";
      if (collected.picture || publication?.pictures) {
        mode = "picture";
        const stageWidth = stage.offsetWidth || W;
        const stageHeight = stage.offsetHeight || H;
        const tiles = await rasterizeIsolatedTiles(
          stage,
          stage,
          "subtree",
          { x: 0, y: 0, width: stageWidth, height: stageHeight },
          stageWidth,
          stageHeight,
          {
            scale: (options.rasterScale ?? 2) * W / stageWidth,
            ...html2canvasFallback ? { html2canvasFallback } : {},
            externalFonts
          }
        );
        const image = tiles?.length ? tiles : void 0;
        items = image ? [
          ...image.map((tile) => ({
            kind: "image",
            matrix: write.IDENTITY,
            clips: [],
            alpha: 1,
            x: tile.x * W / stageWidth,
            y: tile.y * H / stageHeight,
            width: tile.width * W / stageWidth,
            height: tile.height * H / stageHeight,
            image: tile.image
          })),
          ...items
        ] : items;
        if (!image && publication)
          throw new Error("Unable to capture the selected slide picture.");
        if (!image) collected.diagnostics.push({ code: "slideNotCaptured" });
      }
      if (options.optimizeFor === "minimumSize")
        await optimizeSlideImages(items, optimizedImages, options.document);
      reports.push({
        index,
        mode,
        pictures: mode === "vector" ? collected.pictures : 0,
        diagnostics: collected.diagnostics
      });
      return { items, fonts };
    },
    onSlideRendered(index, { diagnostics }) {
      const report = reports.at(-1);
      if (report?.index === index)
        report.diagnostics = chunkWB5OUFFX_cjs.distinctPdfDiagnostics([...report.diagnostics, ...diagnostics]);
    }
  });
  if (publication?.pdfA && level !== "U")
    throw new Error(
      "The selected content cannot be exported as PDF/A-2u with the available fonts."
    );
  const embedded = new Set(
    pages.flatMap(
      (page) => [...page.embeddedFonts.values()].filter((font) => font !== fonts.textLayer).map((font) => font.family)
    )
  );
  return {
    blob: new Blob([bytes], { type: "application/pdf" }),
    bytes,
    slides: reports,
    diagnostics: chunkWB5OUFFX_cjs.distinctPdfDiagnostics(reports.flatMap((report) => report.diagnostics)),
    embeddedFonts: [...embedded]
  };
}

exports.exportSlidesVectorPdf = exportSlidesVectorPdf;
