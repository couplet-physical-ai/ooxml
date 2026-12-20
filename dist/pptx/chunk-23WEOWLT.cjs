'use strict';

var chunkFI2ATACZ_cjs = require('./chunk-FI2ATACZ.cjs');
var pptx = require('ooxml-core/pptx');
var drawingml = require('ooxml-core/drawingml');
var color = require('ooxml-core/color');
var geometry = require('ooxml-core/geometry');
var diagram = require('ooxml-core/diagram');

function resolveLiveCustomGeometryPath(element) {
  const el = element;
  if (!el.pathData || !el.pathWidth || !el.pathHeight) {
    return void 0;
  }
  const overrides = el.shapeAdjustments;
  if (overrides && Object.keys(overrides).length > 0 && el.customGeometryRawData) {
    const live = pptx.evaluateCustomGeometryPathData(
      el.customGeometryRawData,
      el.pathWidth,
      el.pathHeight,
      overrides
    );
    if (live) {
      return live;
    }
  }
  return { pathData: el.pathData, pathWidth: el.pathWidth, pathHeight: el.pathHeight };
}
var CUSTOM_CLIP_CACHE_LIMIT = 128;
var MAX_CACHED_CLIP_LENGTH = 8192;
var customClipCache = /* @__PURE__ */ new Map();
function getResolvedShapeClipPathFor(shapeType, width, height, adjustments) {
  if (!shapeType) {
    return void 0;
  }
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    return pptx.getShapeClipPath(shapeType);
  }
  if (adjustments && Object.keys(adjustments).length > 0) {
    const adjusted = pptx.getAdjustmentAwareClipPath(shapeType, width, height, adjustments);
    if (adjusted !== void 0) {
      return adjusted;
    }
  }
  const fromPreset = pptx.getShapeClipPathFromPreset(shapeType, width, height, adjustments);
  if (fromPreset !== void 0) {
    return fromPreset;
  }
  const cloud = pptx.getCloudPathForRendering(shapeType, width, height);
  if (cloud !== void 0) {
    return cloud;
  }
  return pptx.getShapeClipPath(shapeType);
}
function buildCustomGeometryClipPath(pathData, pathWidth, pathHeight, elemWidth, elemHeight) {
  if (!pathData || !Number.isFinite(pathWidth) || !Number.isFinite(pathHeight) || pathWidth <= 0 || pathHeight <= 0 || !Number.isFinite(elemWidth) || !Number.isFinite(elemHeight) || elemWidth <= 0 || elemHeight <= 0) {
    return void 0;
  }
  const sx = elemWidth / pathWidth;
  const sy = elemHeight / pathHeight;
  const key = pathData.length <= MAX_CACHED_CLIP_LENGTH ? `${sx},${sy}:${pathData}` : void 0;
  if (key !== void 0) {
    const cached = customClipCache.get(key);
    if (cached !== void 0) {
      customClipCache.delete(key);
      customClipCache.set(key, cached);
      return cached;
    }
  }
  const round2 = (n) => {
    const r = Math.round(n * 100) / 100;
    return Object.is(r, -0) ? "0" : String(r);
  };
  const tokens = pathData.match(/[MLCQZAHVmlcqzahv][^MLCQZAHVmlcqzahv]*/g) ?? [];
  const out = [];
  for (const token of tokens) {
    const cmd = token[0];
    const upper = cmd.toUpperCase();
    if (upper === "Z") {
      out.push("Z");
      continue;
    }
    const nums = (token.slice(1).match(/-?[\d.]+(?:e-?\d+)?/gi) ?? []).map(Number);
    if (upper === "A") {
      const parts = [];
      for (let i = 0; i + 6 < nums.length; i += 7) {
        parts.push(
          round2(nums[i] * sx),
          round2(nums[i + 1] * sy),
          String(nums[i + 2]),
          String(nums[i + 3]),
          String(nums[i + 4]),
          round2(nums[i + 5] * sx),
          round2(nums[i + 6] * sy)
        );
      }
      out.push(`A ${parts.join(" ")}`);
      continue;
    }
    const scaled = nums.map((n, i) => round2(n * (i % 2 === 0 ? sx : sy)));
    out.push(`${upper} ${scaled.join(" ")}`);
  }
  if (out.length === 0) {
    return void 0;
  }
  const clipped = `path('${out.join(" ")}')`;
  if (key !== void 0 && clipped.length <= MAX_CACHED_CLIP_LENGTH) {
    customClipCache.set(key, clipped);
    if (customClipCache.size > CUSTOM_CLIP_CACHE_LIMIT) {
      const oldest = customClipCache.keys().next().value;
      if (oldest !== void 0) customClipCache.delete(oldest);
    }
  }
  return clipped;
}
function getResolvedShapeClipPath(element, width, height) {
  const w = typeof width === "number" ? width : element.width;
  const h = typeof height === "number" ? height : element.height;
  const live = resolveLiveCustomGeometryPath(element);
  if (live) {
    const customClip = buildCustomGeometryClipPath(
      live.pathData,
      live.pathWidth,
      live.pathHeight,
      w,
      h
    );
    if (customClip) {
      return customClip;
    }
  }
  const shapeType = element.shapeType;
  if (!shapeType) {
    return void 0;
  }
  const adjustments = element.shapeAdjustments;
  return getResolvedShapeClipPathFor(shapeType, w, h, adjustments);
}
var IDENTITY_RECT_PRESETS = /* @__PURE__ */ new Set(["rect", "flowchartprocess"]);
function isIdentityRectClip(element) {
  const custom = element;
  if (custom.pathData && custom.pathWidth && custom.pathHeight) {
    return false;
  }
  const shapeType = element.shapeType;
  return shapeType !== void 0 && IDENTITY_RECT_PRESETS.has(shapeType.toLowerCase());
}

// src/pptx/constants.ts
var DEFAULT_CANVAS_WIDTH = 1280;
var DEFAULT_CANVAS_HEIGHT = 720;
var DEFAULT_TEXT_COLOR = "#111827";
var DEFAULT_FILL_COLOR = "#3b82f6";
var DEFAULT_STROKE_COLOR = "#1f2937";
var HYPERLINK_COLOR = "#0563C1";
var DEFAULT_FONT_FAMILY = '"Segoe UI", "Helvetica Neue", Arial, sans-serif';
var DEFAULT_TEXT_FONT_SIZE = 24;
var DEFAULT_BODY_INSET_LR_PX = 91440 / 9525;
var DEFAULT_BODY_INSET_TB_PX = 45720 / 9525;
function connectorStrandScreenWidth(widths, strokeWidth, idx) {
  return widths.length > 1 ? chunkFI2ATACZ_cjs.screenBorderWidth(widths[idx] ?? strokeWidth) : chunkFI2ATACZ_cjs.screenStrokeWidth(strokeWidth, 1);
}
function svgLineCap(lineCap, dashed = false) {
  switch (lineCap) {
    case "flat":
      return "butt";
    case "sq":
      return dashed ? "butt" : "square";
    case "rnd":
      return "round";
    default:
      return "butt";
  }
}
function connectorKind(shapeType) {
  const t = (shapeType ?? "").toLowerCase();
  if (t.includes("bentconnector")) {
    return "bent";
  }
  if (t.includes("curvedconnector")) {
    return "curved";
  }
  return "straight";
}
function connectorNeedsPath(shapeType) {
  return connectorKind(shapeType) !== "straight";
}

// src/pptx/render/device-pixel-exact.ts
var EMU_PER_PX = 9525;
var EMU_PER_MASTER_UNIT = 1587.5;
var MASTER_UNITS_PER_PX = EMU_PER_PX / EMU_PER_MASTER_UNIT;
function exactPx(model, emu) {
  if (typeof emu !== "number" || !Number.isFinite(emu)) {
    return model;
  }
  return Math.round(emu / EMU_PER_PX) === Math.round(model) ? Math.round(emu / EMU_PER_MASTER_UNIT) / MASTER_UNITS_PER_PX : model;
}
function exactDeviceBox(element) {
  return {
    x: exactPx(element.x, element.xEmu),
    y: exactPx(element.y, element.yEmu),
    width: exactPx(element.width, element.widthEmu),
    height: exactPx(element.height, element.heightEmu)
  };
}

// src/pptx/render/device-pixel-group.ts
var parents = /* @__PURE__ */ new WeakMap();
function registerGroupChildren(group) {
  if (group.type !== "group") {
    return;
  }
  for (const child of group.children) {
    parents.set(child, group);
  }
}
var EMU_PER_PX2 = 9525;
function exactOrigin(group) {
  const emuX = group.xEmu;
  const emuY = group.yEmu;
  return {
    x: typeof emuX === "number" && Math.round(emuX / EMU_PER_PX2) === Math.round(group.x) ? emuX / EMU_PER_PX2 : group.x,
    y: typeof emuY === "number" && Math.round(emuY / EMU_PER_PX2) === Math.round(group.y) ? emuY / EMU_PER_PX2 : group.y
  };
}
function snapPlacement(element) {
  const own = exactDeviceBox(element);
  let group = parents.get(element);
  if (!group) {
    return { x: element.x, y: element.y, exact: own };
  }
  let shownX = 0;
  let shownY = 0;
  let trueX = 0;
  let trueY = 0;
  for (let depth = 0; group && depth < 64; depth++) {
    if (group.rotation || group.flipHorizontal || group.flipVertical) {
      return void 0;
    }
    const origin = exactOrigin(group);
    shownX += group.x;
    shownY += group.y;
    trueX += origin.x;
    trueY += origin.y;
    group = parents.get(group);
  }
  return {
    // Chromium snaps an inline `<svg>` root (every stroke overlay and connector)
    // to a whole stage pixel, so that is where the painted stroke really starts.
    x: Math.round(shownX + element.x),
    y: Math.round(shownY + element.y),
    exact: {
      x: trueX + element.x,
      y: trueY + element.y,
      width: element.width,
      height: element.height
    }
  };
}

// src/pptx/render/connector-markers.ts
var ARROW_MARKER_SIZE = { sm: 2, med: 3, lg: 5 };
function markerPath(type, arrowWidth, arrowLength) {
  const markerWidth = ARROW_MARKER_SIZE[arrowLength ?? "med"] ?? 3;
  const markerHeight = ARROW_MARKER_SIZE[arrowWidth ?? "med"] ?? 3;
  const box = { markerWidth, markerHeight, refX: 10 };
  switch (type) {
    case "diamond":
      return { shape: "path", d: "M5 0 L10 5 L5 10 L0 5 Z", ...box, refX: 5 };
    case "oval":
      return { shape: "circle", ...box, refX: 5 };
    case "stealth":
      return { shape: "path", d: "M0 0 L10 5 L0 10 L3 5 Z", ...box };
    case "arrow":
      return { shape: "path", d: "M1 1 L9 5 L1 9", strokeOnly: true, ...box, refX: 9 };
    // triangle / fallback
    default:
      return { shape: "path", d: "M0 0 L10 5 L0 10 Z", ...box };
  }
}
function normalizeArrow(a) {
  return a && a !== "none" ? a : void 0;
}

// src/pptx/render/svg-id.ts
var SVG_ID_UNSAFE = /[^A-Za-z0-9.-]/gu;
function svgIdToken(value) {
  return value.replace(SVG_ID_UNSAFE, (char) => `_${char.codePointAt(0).toString(16)}_`);
}

// src/pptx/render/reflection.ts
function clampUnit(value) {
  return value < 0 ? 0 : value > 1 ? 1 : value;
}
var ALGN_TRANSFORM_ORIGIN = {
  tl: "left top",
  t: "center top",
  tr: "right top",
  l: "left top",
  ctr: "center top",
  r: "right top",
  bl: "left bottom",
  b: "center bottom",
  br: "right bottom"
};
function buildReflectionMaskGradient(cssAngleDeg, startOpacity, endOpacity, fadeLength, blurRadius, holdPx) {
  const effectiveFadeLength = fadeLength + blurRadius * 2;
  const midOpacity = (startOpacity + endOpacity) / 2;
  const midPoint = Math.round(effectiveFadeLength * 0.5);
  const holdStop = holdPx > 0 ? `, rgba(0,0,0,${startOpacity}) ${holdPx}px` : "";
  if (blurRadius > 0) {
    return `linear-gradient(${cssAngleDeg}deg, rgba(0,0,0,${startOpacity}) 0px${holdStop}, rgba(0,0,0,${midOpacity}) ${midPoint}px, rgba(0,0,0,${endOpacity}) ${effectiveFadeLength}px)`;
  }
  return `linear-gradient(${cssAngleDeg}deg, rgba(0,0,0,${startOpacity}) 0px${holdStop}, rgba(0,0,0,${endOpacity}) ${fadeLength}px)`;
}
function getReflectionWrapperStyle(style, elementHeight) {
  if (!style) {
    return void 0;
  }
  const hasReflection = typeof style.reflectionStartOpacity === "number" && style.reflectionStartOpacity > 0 || typeof style.reflectionDistance === "number" && style.reflectionDistance > 0 || typeof style.reflectionBlurRadius === "number" && style.reflectionBlurRadius > 0;
  if (!hasReflection) {
    return void 0;
  }
  const distance = style.reflectionDistance ?? 0;
  const startOpacity = clampUnit(
    typeof style.reflectionStartOpacity === "number" ? style.reflectionStartOpacity : 0.5
  );
  const endOpacity = clampUnit(
    typeof style.reflectionEndOpacity === "number" ? style.reflectionEndOpacity : 0
  );
  const fadeLength = typeof style.reflectionEndPosition === "number" ? Math.round(style.reflectionEndPosition * Math.max(elementHeight, 1)) : 100;
  const blurRadius = typeof style.reflectionBlurRadius === "number" ? Math.max(0, style.reflectionBlurRadius) : 0;
  const holdPx = typeof style.reflectionStartPosition === "number" && style.reflectionStartPosition > 0 ? Math.round(Math.min(clampUnit(style.reflectionStartPosition) * fadeLength, fadeLength - 1)) : 0;
  const fadeDirectionDeg = style.reflectionFadeDirection ?? 90;
  const cssAngleDeg = ((fadeDirectionDeg + 90) % 360 + 360) % 360;
  const scaleX = (style.reflectionScaleX ?? 1e5) / 1e5;
  const scaleY = (style.reflectionScaleY ?? -1e5) / 1e5;
  const skewX = (style.reflectionSkewX ?? 0) / 6e4;
  const skewY = (style.reflectionSkewY ?? 0) / 6e4;
  const rotation = (style.reflectionRotation ?? 0) / 6e4;
  const transformParts = [`scale(${scaleX}, ${scaleY})`];
  if (skewX !== 0 || skewY !== 0) {
    transformParts.push(`skew(${skewX}deg, ${skewY}deg)`);
  }
  if (rotation !== 0) {
    transformParts.push(`rotate(${rotation}deg)`);
  }
  const maskImage = buildReflectionMaskGradient(
    cssAngleDeg,
    startOpacity,
    endOpacity,
    fadeLength,
    blurRadius,
    holdPx
  );
  return {
    position: "absolute",
    left: "0",
    top: `calc(100% + ${Math.round(distance)}px)`,
    width: "100%",
    height: "100%",
    transform: transformParts.join(" "),
    transformOrigin: ALGN_TRANSFORM_ORIGIN[style.reflectionAlignment ?? "ctr"] ?? "center top",
    maskImage,
    WebkitMaskImage: maskImage,
    pointerEvents: "none"
  };
}
function getTextReflectionWrapperStyle(style, elementHeight) {
  if (!style?.textReflection) {
    return void 0;
  }
  return getReflectionWrapperStyle(
    {
      reflectionStartOpacity: style.textReflectionStartOpacity ?? 0.5,
      reflectionEndOpacity: style.textReflectionEndOpacity ?? 0,
      reflectionDistance: style.textReflectionOffset ?? 0,
      reflectionBlurRadius: style.textReflectionBlur ?? 0,
      reflectionFadeDirection: style.textReflectionFadeDirection,
      reflectionScaleX: style.textReflectionScaleX,
      reflectionScaleY: style.textReflectionScaleY,
      reflectionSkewX: style.textReflectionSkewX,
      reflectionSkewY: style.textReflectionSkewY,
      reflectionRotation: style.textReflectionRotation,
      reflectionAlignment: style.textReflectionAlignment
    },
    elementHeight
  );
}

// src/pptx/render/svg-attr-escape.ts
function escapeSvgAttr(value) {
  return String(value).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// src/pptx/render/chart-format/chart-area-outer-effects.ts
var PX_PER_PT = 96 / 72;
function chartAreaEffectStyle(data) {
  const format = data?.elementFormats?.chartArea;
  const effects = format && !format.reset ? format.effects : void 0;
  if (!effects || !effects.shadow && !(effects.glow && effects.glow.radius > 0)) {
    return void 0;
  }
  const fill = format?.fill?.kind ?? (data?.style?.chartAreaFill === "none" ? "none" : "automatic");
  const line = format?.line?.kind ?? (data?.style?.chartAreaBorder ? "solid" : "automatic");
  if (fill === "none" && line !== "solid" && line !== "gradient") {
    return void 0;
  }
  const style = {};
  if (effects.shadow) {
    const s = effects.shadow;
    style.shadowColor = s.color;
    style.shadowOpacity = 1 - (s.transparency ?? 0) / 100;
    style.shadowBlur = s.blur * PX_PER_PT;
    style.shadowDistance = s.distance * PX_PER_PT;
    style.shadowAngle = s.angle;
    style.outerShadowXml = {};
  }
  if (effects.glow && effects.glow.radius > 0) {
    style.glowColor = effects.glow.color;
    style.glowRadius = effects.glow.radius * PX_PER_PT;
    style.glowOpacity = 1 - (effects.glow.transparency ?? 0) / 100;
  }
  return style;
}

// src/pptx/render/effect-profile.ts
var SHADOW_BLUR_TO_CSS = 0.654;
var GLOW_GROW_FRACTION = 0.417;
var GLOW_SIGMA_FRACTION = 1 / 6;
function shadowBlurToCss(blurRadius) {
  return Math.max(0, blurRadius) * SHADOW_BLUR_TO_CSS;
}
function glowCssLengths(radius) {
  const r = Math.max(0, radius);
  return { spread: r * GLOW_GROW_FRACTION, blur: r * GLOW_SIGMA_FRACTION * 2 };
}
var GLOW_FILTER_LAYERS = 3;
var GLOW_FILTER_BLUR_FRACTION = 0.38;
function glowFilterLengths(radius) {
  const blur = Math.max(0, radius) * GLOW_FILTER_BLUR_FRACTION;
  return Array.from({ length: GLOW_FILTER_LAYERS }, () => Math.round(blur * 100) / 100);
}
var TEXT_SHADOW_BLUR_TO_CSS = 0.72;

// src/pptx/render/path-data-tokens.ts
var PATH_DATA_TOKEN = /[A-Za-z]|-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?/gu;
function pathDataTokens(d) {
  return d.match(PATH_DATA_TOKEN);
}

// src/pptx/render/stroke-paint.ts
function hasStrokePaint(style) {
  if (!style || Math.max(0, style.strokeWidth ?? 0) <= 0) {
    return false;
  }
  return style.strokeColor !== void 0 || style.strokeFillMode !== void 0;
}
function paintedStrokeWidth(style) {
  return hasStrokePaint(style) ? Math.max(0, style?.strokeWidth ?? 0) : 0;
}

// src/pptx/render/custom-path-markers.ts
function isArrowedCustomPath(element) {
  if (element.type !== "shape" || !element.pathData || !element.pathWidth || !element.pathHeight) {
    return false;
  }
  const style = element.shapeStyle;
  if (!hasStrokePaint(style) || (style?.strokeWidth ?? 0) <= 0) return false;
  return !/[zZ]/u.test(element.pathData) && (style?.fillMode === "none" || style?.fillColor === "transparent") && Boolean(normalizeArrow(style?.connectorStartArrow) || normalizeArrow(style?.connectorEndArrow));
}
function buildCustomPathMarkers(element, stroke) {
  if (!isArrowedCustomPath(element) || !pptx.hasShapeProperties(element)) return void 0;
  const style = element.shapeStyle ?? {};
  const seed = svgIdToken(element.id);
  const markup = [];
  const add = (end2) => {
    const arrow = normalizeArrow(style[`connector${end2}Arrow`]);
    if (!arrow) return void 0;
    const shape = markerPath(
      arrow,
      style[`connector${end2}ArrowWidth`],
      style[`connector${end2}ArrowLength`]
    );
    const id = `freeform-${seed}-${end2}`;
    const color = escapeSvgAttr(stroke);
    const body = shape.shape === "circle" ? `<circle cx="5" cy="5" r="4" fill="${color}"/>` : `<path d="${escapeSvgAttr(shape.d ?? "")}" fill="${shape.strokeOnly ? "none" : color}"${shape.strokeOnly ? ` stroke="${color}"` : ""}/>`;
    markup.push(
      `<marker id="${id}" viewBox="0 0 10 10" refX="${shape.refX}" refY="5" markerWidth="${shape.markerWidth}" markerHeight="${shape.markerHeight}" markerUnits="strokeWidth" orient="auto-start-reverse" preserveAspectRatio="none">${body}</marker>`
    );
    return `url(#${id})`;
  };
  const start = add("Start");
  const end = add("End");
  return { markup: markup.join(""), start, end };
}

// src/pptx/render/dash-path-start.ts
var ARGS_PER_COMMAND = { M: 2, L: 2, C: 6, Q: 4, A: 7 };
var COUNTER_CLOCKWISE_PRESETS = /* @__PURE__ */ new Set(["ellipse", "oval", "flowchartconnector"]);
function parseFigure(d) {
  const tokens = d.match(/[A-Za-z]|-?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?/giu);
  if (!tokens) return void 0;
  let start;
  const segments = [];
  let closed = false;
  let cmd = "";
  let i = 0;
  while (i < tokens.length) {
    const token = tokens[i];
    if (/^[A-Za-z]$/u.test(token)) {
      cmd = token;
      i += 1;
      if (cmd === "Z") {
        closed = true;
        if (i < tokens.length) return void 0;
        continue;
      }
    }
    const count = ARGS_PER_COMMAND[cmd];
    if (count === void 0 || closed) return void 0;
    const args = tokens.slice(i, i + count).map(Number);
    i += count;
    if (args.length < count || args.some((n) => !Number.isFinite(n))) return void 0;
    const end = [args[count - 2], args[count - 1]];
    if (cmd === "M") {
      if (start) return void 0;
      start = end;
    } else {
      if (!start) return void 0;
      segments.push({ cmd, args, end });
    }
  }
  return start && closed && segments.length > 0 ? { start, segments, closed } : void 0;
}
var num = (n) => String(Number(n.toFixed(5)));
function writeSegment(segment) {
  return `${segment.cmd} ${segment.args.map(num).join(" ")}`;
}
function reverseSegments(figure) {
  const points = [figure.start, ...figure.segments.map((s) => s.end)];
  const out = [];
  for (let i = figure.segments.length - 1; i >= 0; i -= 1) {
    const segment = figure.segments[i];
    const to = points[i];
    const a = segment.args;
    if (segment.cmd === "L") {
      out.push(`L ${num(to[0])} ${num(to[1])}`);
    } else if (segment.cmd === "C") {
      const c = a;
      out.push(`C ${[c[2], c[3], c[0], c[1], to[0], to[1]].map(num).join(" ")}`);
    } else if (segment.cmd === "Q") {
      out.push(`Q ${[a[0], a[1], to[0], to[1]].map((n) => num(n)).join(" ")}`);
    } else {
      const sweep = a[4] === 0 ? 1 : 0;
      out.push(
        `A ${[a[0], a[1], a[2], a[3], sweep, to[0], to[1]].map((n) => num(n)).join(" ")}`
      );
    }
  }
  return out;
}
function dashStartPathData(d, shapeType) {
  const figure = parseFigure(d);
  if (!figure) return d;
  const lastEnd = figure.segments[figure.segments.length - 1].end;
  const selfClosing = Math.abs(lastEnd[0] - figure.start[0]) < 1e-3 && Math.abs(lastEnd[1] - figure.start[1]) < 1e-3;
  if (selfClosing) {
    if (!COUNTER_CLOCKWISE_PRESETS.has((shapeType ?? "").toLowerCase())) return d;
    return `M ${num(figure.start[0])} ${num(figure.start[1])} ${reverseSegments(figure).join(" ")} Z`;
  }
  return [
    `M ${num(lastEnd[0])} ${num(lastEnd[1])}`,
    `L ${num(figure.start[0])} ${num(figure.start[1])}`,
    ...figure.segments.map(writeSegment),
    "Z"
  ].join(" ");
}

// src/render-cache.ts
var RENDER_CACHE_MAX_BYTES = 8 * 1024 * 1024;
function setBoundedRenderCache(cache2, key, value, maxEntries) {
  const bytesOf = (entryKey, entryValue) => (entryKey.length + (typeof entryValue === "string" ? entryValue.length : 0)) * 2;
  cache2.delete(key);
  if (bytesOf(key, value) > RENDER_CACHE_MAX_BYTES) return;
  cache2.set(key, value);
  let bytes = 0;
  for (const [entryKey, entryValue] of cache2) bytes += bytesOf(entryKey, entryValue);
  while (cache2.size > maxEntries || bytes > RENDER_CACHE_MAX_BYTES) {
    const first = cache2.entries().next().value;
    if (!first) break;
    bytes -= bytesOf(first[0], first[1]);
    cache2.delete(first[0]);
  }
}

// src/image-native-size.ts
var CACHE_MAX = 128;
var cacheEpoch = 0;
var sizeCache = /* @__PURE__ */ new Map();
var pendingProbes = /* @__PURE__ */ new Map();
function getCachedNativeImageSize(src) {
  return src ? sizeCache.get(src) : void 0;
}
function probeNativeImageSize(src) {
  const cached = sizeCache.get(src);
  if (cached) {
    return Promise.resolve(cached);
  }
  const inflight = pendingProbes.get(src);
  if (inflight) {
    return inflight;
  }
  const rememberPending = pendingProbes.size < CACHE_MAX;
  const epoch = cacheEpoch;
  const probe = new Promise((resolve) => {
    if (typeof Image === "undefined") {
      resolve(void 0);
      return;
    }
    const img = new Image();
    img.onload = () => {
      const size = { width: img.naturalWidth, height: img.naturalHeight };
      resolve(size.width > 0 && size.height > 0 ? size : void 0);
    };
    img.onerror = () => resolve(void 0);
    img.src = src;
  }).then((size) => {
    if (pendingProbes.get(src) === probe) pendingProbes.delete(src);
    if (size && epoch === cacheEpoch) {
      setBoundedRenderCache(sizeCache, src, size, CACHE_MAX);
    }
    return size;
  });
  if (rememberPending) pendingProbes.set(src, probe);
  return probe;
}
function clearNativeImageSizeCache() {
  cacheEpoch++;
  sizeCache.clear();
  pendingProbes.clear();
}
function _resetNativeImageSizeCacheForTests() {
  clearNativeImageSizeCache();
}
function isImageTiled(element) {
  if (!pptx.isImageLikeElement(element)) {
    return false;
  }
  return typeof element.tileScaleX === "number" || typeof element.tileScaleY === "number" || typeof element.tileOffsetX === "number" || typeof element.tileOffsetY === "number" || element.tileFlip !== void 0 && element.tileFlip !== "none" || element.tileAlignment !== void 0;
}
function tileAlignmentPercentages(alignment) {
  const point = geometry.pictureTileAlignment(alignment);
  return { x: point.x * 100, y: point.y * 100 };
}
function tileAxisPosition(percent2, offsetPx) {
  if (offsetPx === 0) {
    return `${percent2}%`;
  }
  if (percent2 === 0) {
    return `${offsetPx}px`;
  }
  return `calc(${percent2}% + ${offsetPx}px)`;
}
function buildMirrorTiledBackground(src, flip, scaleX, scaleY, nativeSize) {
  if (!src.startsWith("data:")) {
    return void 0;
  }
  const flipX = flip === "x" || flip === "xy";
  const flipY = flip === "y" || flip === "xy";
  const cols = flipX ? 2 : 1;
  const rows = flipY ? 2 : 1;
  const href = escapeSvgAttr(src);
  const images = [];
  for (let cy = 0; cy < rows; cy++) {
    for (let cx = 0; cx < cols; cx++) {
      const mirrorX = flipX && cx % 2 === 1;
      const mirrorY = flipY && cy % 2 === 1;
      const sx = mirrorX ? -1 : 1;
      const sy = mirrorY ? -1 : 1;
      const tx = cx + (mirrorX ? 1 : 0);
      const ty = cy + (mirrorY ? 1 : 0);
      images.push(
        `<image href="${href}" x="0" y="0" width="1" height="1" preserveAspectRatio="none" transform="translate(${tx},${ty}) scale(${sx},${sy})"/>`
      );
    }
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${cols} ${rows}" width="${cols}" height="${rows}">${images.join("")}</svg>`;
  const backgroundSize = nativeSize ? `${nativeSize.width * scaleX * cols / 100}px ${nativeSize.height * scaleY * rows / 100}px` : `${scaleX * cols}% ${scaleY * rows}%`;
  return {
    backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(svg)}")`,
    backgroundSize
  };
}
function getImageTilingStyle(element, nativeSize) {
  if (!pptx.isImageLikeElement(element) || !isImageTiled(element)) {
    return void 0;
  }
  return {
    ...getPictureTileCss(element, element.svgData || element.imageData, nativeSize),
    width: "100%",
    height: "100%"
  };
}
function getPictureTileCss(tile, src, nativeSize, unscaledAuto = false) {
  const scaleX = typeof tile.tileScaleX === "number" ? tile.tileScaleX * 100 : 100;
  const scaleY = typeof tile.tileScaleY === "number" ? tile.tileScaleY * 100 : 100;
  const offsetX = typeof tile.tileOffsetX === "number" ? tile.tileOffsetX : 0;
  const offsetY = typeof tile.tileOffsetY === "number" ? tile.tileOffsetY : 0;
  const anchor = tileAlignmentPercentages(tile.tileAlignment);
  const backgroundPosition = `${tileAxisPosition(anchor.x, offsetX)} ${tileAxisPosition(
    anchor.y,
    offsetY
  )}`;
  const flip = tile.tileFlip;
  const mirror = src && flip && flip !== "none" ? buildMirrorTiledBackground(src, flip, scaleX, scaleY, nativeSize) : void 0;
  const backgroundSize = nativeSize ? `${nativeSize.width * scaleX / 100}px ${nativeSize.height * scaleY / 100}px` : unscaledAuto && tile.tileScaleX === void 0 && tile.tileScaleY === void 0 ? "auto" : `${scaleX}% ${scaleY}%`;
  const style = {
    backgroundRepeat: "repeat",
    backgroundSize: mirror ? mirror.backgroundSize : backgroundSize,
    backgroundPosition
  };
  const backgroundImage = mirror ? mirror.backgroundImage : src ? `url(${src})` : void 0;
  if (backgroundImage) {
    style.backgroundImage = backgroundImage;
  }
  return style;
}

// src/pptx/render/shape-picture-fill-css.ts
var finite = (value) => typeof value === "number" && Number.isFinite(value) ? value : 0;
function shapePictureFillCss(style, url, box = {}) {
  const layout = style.fillImageLayout ?? {};
  const image = `url(${url})`;
  if (style.fillImageMode === "tile") {
    const scaled = layout.tileScaleX !== void 0 || layout.tileScaleY !== void 0;
    const nativeSize = getCachedNativeImageSize(url);
    if (scaled && !nativeSize) {
      void probeNativeImageSize(url);
    }
    const tile = getPictureTileCss(layout, url, nativeSize, true);
    const css2 = {
      backgroundColor: "transparent",
      backgroundImage: String(tile["backgroundImage"] ?? image),
      backgroundRepeat: "repeat",
      backgroundSize: String(tile["backgroundSize"] ?? "auto")
    };
    if (tile["backgroundPosition"] !== void 0) {
      css2.backgroundPosition = String(tile["backgroundPosition"]);
    }
    return css2;
  }
  const l = finite(layout.fillRectLeft);
  const t = finite(layout.fillRectTop);
  const r = finite(layout.fillRectRight);
  const b = finite(layout.fillRectBottom);
  const css = {
    backgroundColor: "transparent",
    backgroundImage: image,
    backgroundRepeat: "no-repeat",
    backgroundSize: "100% 100%"
  };
  if (l === 0 && t === 0 && r === 0 && b === 0) {
    return css;
  }
  const sizeW = 1 - l - r;
  const sizeH = 1 - t - b;
  if (sizeW <= 0 || sizeH <= 0) {
    return { ...css, backgroundImage: "none" };
  }
  css.backgroundSize = `${round(sizeW * 100)}% ${round(sizeH * 100)}%`;
  css.backgroundPosition = `${axisPosition(l, sizeW, box.width)} ${axisPosition(t, sizeH, box.height)}`;
  return css;
}
var round = (value) => Math.round(value * 1e3) / 1e3;
function axisPosition(inset, size, boxPx) {
  if (typeof boxPx === "number" && Number.isFinite(boxPx) && boxPx > 0) {
    return `${round(inset * boxPx)}px`;
  }
  return Math.abs(1 - size) > 1e-6 ? `${round(inset / (1 - size) * 100)}%` : "0%";
}

// src/pptx/render/gradient-svg-image.ts
function num2(value) {
  return String(Math.round(value * 1e4) / 1e4);
}
function stopMarkup(stops) {
  return stops.map(
    (stop) => `<stop offset="${num2(Math.min(Math.max(stop.position, 0), 100) / 100)}" stop-color="${escapeSvgAttr(
      stop.color
    )}"${typeof stop.opacity === "number" ? ` stop-opacity="${num2(stop.opacity)}"` : ""}/>`
  ).join("");
}
function toCssUrl(svg) {
  return `url("data:image/svg+xml,${encodeURIComponent(svg).replace(/[()]/gu, (c) => c === "(" ? "%28" : "%29")}")`;
}
function buildScaledLinearGradientImage(stops, ooxmlAngleDegrees) {
  const radians = ooxmlAngleDegrees * Math.PI / 180;
  const dx = Math.cos(radians);
  const dy = Math.sin(radians);
  const span = (Math.abs(dx) + Math.abs(dy)) / 2;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1 1" preserveAspectRatio="none"><defs><linearGradient id="g" x1="${num2(0.5 - dx * span)}" y1="${num2(0.5 - dy * span)}" x2="${num2(
    0.5 + dx * span
  )}" y2="${num2(0.5 + dy * span)}">${stopMarkup(stops)}</linearGradient></defs><rect width="1" height="1" fill="url(#g)"/></svg>`;
  return toCssUrl(svg);
}
function buildFocalCircleGradientImage(stops, fx, fy, width, height) {
  return toCssUrl(buildFocalCircleGradientSvg(stops, fx, fy, width, height));
}
function buildFocalCircleGradientSvg(stops, fx, fy, width, height) {
  const radius = Math.hypot(width, height) / 2;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${num2(width)} ${num2(height)}" preserveAspectRatio="none"><defs><radialGradient id="g" gradientUnits="userSpaceOnUse" cx="${num2(width / 2)}" cy="${num2(
    height / 2
  )}" r="${num2(radius)}" fx="${num2(fx * width)}" fy="${num2(fy * height)}">${stopMarkup(stops)}</radialGradient></defs><rect width="${num2(width)}" height="${num2(height)}" fill="url(#g)"/></svg>`;
}
function buildTrueAngleLinearGradientSvg(stops, ooxmlAngleDegrees, width, height) {
  const radians = ooxmlAngleDegrees * Math.PI / 180;
  const dx = Math.cos(radians);
  const dy = Math.sin(radians);
  const half = (Math.abs(dx) * width + Math.abs(dy) * height) / 2;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${num2(width)} ${num2(height)}" preserveAspectRatio="none"><defs><linearGradient id="g" gradientUnits="userSpaceOnUse" x1="${num2(width / 2 - dx * half)}" y1="${num2(
    height / 2 - dy * half
  )}" x2="${num2(width / 2 + dx * half)}" y2="${num2(height / 2 + dy * half)}">${stopMarkup(stops)}</linearGradient></defs><rect width="${num2(width)}" height="${num2(height)}" fill="url(#g)"/></svg>`;
}
var CACHE_LIMIT = 64;
var cache = /* @__PURE__ */ new Map();
function toCssUrl2(svg) {
  return `url("data:image/svg+xml,${encodeURIComponent(svg).replace(/[()]/gu, (c) => c === "(" ? "%28" : "%29")}")`;
}
function bodyPath(geometry) {
  const { shapeType, width, height, adjustments } = geometry;
  const evaluated = pptx.evaluatePresetShape(shapeType, width, height, adjustments) ?? pptx.evaluatePresetShape(pptx.getShapeType(shapeType), width, height, adjustments);
  const body = evaluated?.paths.find((path) => !path.fill || path.fill === "norm");
  return body ? diagram.closedSubpaths(body.d) : void 0;
}
function buildOutlineShapePathGradient(stops, geometry, focus) {
  if (!(geometry.width > 0) || !(geometry.height > 0)) return void 0;
  const key = JSON.stringify([stops, geometry, focus]);
  const known = cache.get(key);
  if (known !== void 0) return known ?? void 0;
  const d = bodyPath(geometry);
  const svg = d ? diagram.buildOutlinePathGradientSvg(stops, d, geometry.width, geometry.height, focus.x, focus.y) : void 0;
  const result = svg ? toCssUrl2(svg) : null;
  if (cache.size >= CACHE_LIMIT) cache.delete(cache.keys().next().value);
  cache.set(key, result);
  return result ?? void 0;
}

// src/pptx/render/slide-background-destination.ts
function hasTileMetadata(image) {
  return image.tileScaleX !== void 0 || image.tileScaleY !== void 0 || image.tileOffsetX !== void 0 || image.tileOffsetY !== void 0 || image.tileAlignment !== void 0 || image.tileFlip !== void 0;
}
var needsLengthPosition = (offset, span) => offset !== 0 && Math.abs(1 - span) <= 1e-7;
function destinationSpan(leading, trailing, length) {
  const span = 1 - leading - trailing;
  return Math.abs(leading) <= 1 && Math.abs(trailing) <= 1 && span >= 0.01 && (!needsLengthPosition(leading, span) || length !== void 0 && Number.isFinite(length) && length > 0) ? span : void 0;
}
function stretchedBackgroundDestination(image, slideSize) {
  if (!image || hasTileMetadata(image) || (image.cropLeft ?? 0) !== 0 || (image.cropRight ?? 0) !== 0 || (image.cropTop ?? 0) !== 0 || (image.cropBottom ?? 0) !== 0)
    return void 0;
  const left = image.fillRectLeft ?? 0;
  const right = image.fillRectRight ?? 0;
  const top = image.fillRectTop ?? 0;
  const bottom = image.fillRectBottom ?? 0;
  if (left === 0 && right === 0 && top === 0 && bottom === 0) return void 0;
  const width = destinationSpan(left, right, slideSize?.widthPx);
  const height = destinationSpan(top, bottom, slideSize?.heightPx);
  return width && height ? { left, top, width, height } : void 0;
}
var roundDestinationLength = (value) => Number(value.toFixed(6));
var percent = (fraction) => `${roundDestinationLength(fraction * 100)}%`;
function position(offset, span, length) {
  if (offset === 0) return "0%";
  if (length !== void 0 && needsLengthPosition(offset, span))
    return `${roundDestinationLength(offset * length)}px`;
  return percent(offset / (1 - span));
}
function stretchedDestinationStyle({ left, top, width, height }, slideSize) {
  return {
    "background-size": `${percent(width)} ${percent(height)}`,
    "background-position": `${position(left, width, slideSize?.widthPx)} ${position(top, height, slideSize?.heightPx)}`
  };
}

// src/pptx/render/slide-background-fill.ts
function cropAxis(start, end) {
  const retained = 1 - start - end;
  return Math.abs(start) <= 1 && Math.abs(end) <= 1 && retained >= 0.01 ? { retained, start } : void 0;
}
function stretchedBackgroundCrop(image, slideSize) {
  if (!image || hasTileMetadata(image) || image.fillRectLeft || image.fillRectRight || image.fillRectTop || image.fillRectBottom) {
    return void 0;
  }
  const horizontal = cropAxis(image.cropLeft ?? 0, image.cropRight ?? 0);
  const vertical = cropAxis(image.cropTop ?? 0, image.cropBottom ?? 0);
  if (!horizontal || !vertical || !canAlignCropAxis(horizontal, slideSize?.widthPx) || !canAlignCropAxis(vertical, slideSize?.heightPx) || horizontal.start === 0 && vertical.start === 0 && horizontal.retained === 1 && vertical.retained === 1) {
    return void 0;
  }
  return { horizontal, vertical };
}
var isFullSizeCrop = (retained) => Math.abs(retained - 1) <= 1e-7;
function canAlignCropAxis({ retained, start }, length) {
  return start === 0 || !isFullSizeCrop(retained) || length !== void 0 && Number.isFinite(length) && length > 0;
}
function alignCropAxis({ retained, start }, length) {
  if (start === 0) return "0%";
  if (length !== void 0 && isFullSizeCrop(retained))
    return `${roundDestinationLength(-start * length / retained)}px`;
  return `${100 * start / (1 - retained)}%`;
}
function stretchedBackgroundStyle({ horizontal, vertical }, slideSize) {
  return {
    "background-size": `${100 / horizontal.retained}% ${100 / vertical.retained}%`,
    "background-position": `${alignCropAxis(horizontal, slideSize?.widthPx)} ${alignCropAxis(vertical, slideSize?.heightPx)}`
  };
}
function stretchedBackgroundCombinedOutsets(image) {
  if (!image || hasTileMetadata(image)) return void 0;
  const { cropLeft = 0, cropRight = 0, cropTop = 0, cropBottom = 0 } = image;
  const { fillRectLeft = 0, fillRectRight = 0, fillRectTop = 0, fillRectBottom = 0 } = image;
  if (Math.min(cropLeft, cropRight, cropTop, cropBottom) < 0 || Math.max(cropLeft, cropRight, cropTop, cropBottom) === 0 || Math.max(fillRectLeft, fillRectRight, fillRectTop, fillRectBottom) > 0) {
    return void 0;
  }
  const horizontal = cropAxis(cropLeft, cropRight);
  const vertical = cropAxis(cropTop, cropBottom);
  const frame = stretchedBackgroundDestination({
    fillRectLeft,
    fillRectRight,
    fillRectTop,
    fillRectBottom
  });
  if (!horizontal || !vertical || !frame) return void 0;
  const width = frame.width / horizontal.retained;
  const height = frame.height / vertical.retained;
  if (width > 100 || height > 100) return void 0;
  return {
    left: frame.left - horizontal.start * width,
    top: frame.top - vertical.start * height,
    width,
    height
  };
}
var SLIDE_BACKGROUND_VARIABLES = {
  color: "--pptx-slide-bg-color",
  image: "--pptx-slide-bg-image",
  size: "--pptx-slide-bg-size",
  repeat: "--pptx-slide-bg-repeat",
  x: "--pptx-slide-bg-x",
  y: "--pptx-slide-bg-y"
};
function slideBackgroundVariables(style, slideSize, crop, destination) {
  const image = style["background-image"];
  const pattern = style["background-repeat"] === "repeat";
  const vars = {
    [SLIDE_BACKGROUND_VARIABLES.color]: style["background-color"] ?? "transparent",
    [SLIDE_BACKGROUND_VARIABLES.image]: image ?? "none",
    [SLIDE_BACKGROUND_VARIABLES.repeat]: pattern ? "repeat" : "no-repeat",
    [SLIDE_BACKGROUND_VARIABLES.x]: "0px",
    [SLIDE_BACKGROUND_VARIABLES.y]: "0px"
  };
  if (!pattern && slideSize && slideSize.widthPx > 0 && slideSize.heightPx > 0) {
    if (destination) {
      const width2 = roundDestinationLength(slideSize.widthPx * destination.width);
      const height2 = roundDestinationLength(slideSize.heightPx * destination.height);
      vars[SLIDE_BACKGROUND_VARIABLES.size] = `${width2}px ${height2}px`;
      vars[SLIDE_BACKGROUND_VARIABLES.x] = `${roundDestinationLength(slideSize.widthPx * destination.left)}px`;
      vars[SLIDE_BACKGROUND_VARIABLES.y] = `${roundDestinationLength(slideSize.heightPx * destination.top)}px`;
      return vars;
    }
    const width = slideSize.widthPx / (crop?.horizontal.retained ?? 1);
    const height = slideSize.heightPx / (crop?.vertical.retained ?? 1);
    vars[SLIDE_BACKGROUND_VARIABLES.size] = `${width}px ${height}px`;
    if (crop) {
      vars[SLIDE_BACKGROUND_VARIABLES.x] = `${-crop.horizontal.start * width}px`;
      vars[SLIDE_BACKGROUND_VARIABLES.y] = `${-crop.vertical.start * height}px`;
    }
  } else if (pattern) {
    vars[SLIDE_BACKGROUND_VARIABLES.size] = "auto";
  }
  return vars;
}
function paintsLiveSlideBackground(style) {
  return style?.useBackgroundFill === true && (style.fillMode === "solid" || style.fillMode === "gradient" && Boolean(style.fillGradient) || (style.fillMode ?? "none") === "none");
}
function slideBackgroundShapeFill(element, { color = "transparent", image } = {}) {
  const v = SLIDE_BACKGROUND_VARIABLES;
  const x = element.x ?? 0;
  const y = element.y ?? 0;
  return {
    backgroundColor: `var(${v.color}, ${color})`,
    backgroundImage: `var(${v.image}, ${image ?? "none"})`,
    backgroundSize: `var(${v.size}, 100% 100%)`,
    backgroundRepeat: `var(${v.repeat}, no-repeat)`,
    backgroundPosition: `calc(var(${v.x}, ${image ? x : 0}px) - ${x}px) calc(var(${v.y}, ${image ? y : 0}px) - ${y}px)`
  };
}
function paintedSize(element) {
  return {
    width: Math.max(element.width, 0),
    height: Math.max(element.height, 0)
  };
}
function needsPerSubpathPaint(subpaths) {
  return subpaths.some(
    (sp) => sp.fillMode !== void 0 && sp.fillMode !== "norm" || sp.stroke === false
  );
}
function asSubpathCapable(element) {
  if (element.type === "shape" || element.type === "image" || element.type === "picture") {
    return element;
  }
  return void 0;
}
function getSubpathGeometry(element, force = false) {
  const slots = asSubpathCapable(element);
  if (!slots) {
    return void 0;
  }
  if (slots.pathData && slots.pathWidth && slots.pathHeight) {
    const structured = pptx.evaluateCustomGeometryPaths(
      slots.customGeometryRawData,
      slots.pathWidth,
      slots.pathHeight,
      slots.shapeAdjustments
    ) ?? slots.customGeometryPaths;
    if (!structured || structured.length === 0) {
      return void 0;
    }
    const subpaths2 = pptx.customGeometryPathsToSvgSubpaths(
      structured,
      slots.pathWidth,
      slots.pathHeight
    );
    return force || needsPerSubpathPaint(subpaths2) ? { subpaths: subpaths2, width: slots.pathWidth, height: slots.pathHeight } : void 0;
  }
  if (!slots.shapeType) {
    return void 0;
  }
  const { width, height } = paintedSize(element);
  const result = pptx.evaluatePresetShape(slots.shapeType, width, height, slots.shapeAdjustments);
  if (!result || result.fillNone || result.paths.length === 0) {
    return void 0;
  }
  const subpaths = result.paths.map((p) => ({
    d: p.d,
    fillMode: p.fill,
    stroke: p.stroke
  }));
  return force || needsPerSubpathPaint(subpaths) ? { subpaths, width, height } : void 0;
}

// src/pptx/render/vector-subpath-paint.ts
function toHexByte(value) {
  const clamped = Math.max(0, Math.min(255, Math.round(value)));
  return clamped.toString(16).padStart(2, "0");
}
function shiftHex(hex2, factor, towardsWhite) {
  const channels = color.hexToRgbChannels(hex2);
  if (!channels) {
    return hex2;
  }
  const shift = (c) => towardsWhite ? c + (255 - c) * factor : c * (1 - factor);
  return `#${toHexByte(shift(channels.r))}${toHexByte(shift(channels.g))}${toHexByte(shift(channels.b))}`;
}
function adjustFillForMode(fillHex, mode) {
  switch (mode) {
    case "lighten":
      return shiftHex(fillHex, 0.4, true);
    case "lightenLess":
      return shiftHex(fillHex, 0.2, true);
    case "darken":
      return shiftHex(fillHex, 0.4, false);
    case "darkenLess":
      return shiftHex(fillHex, 0.2, false);
    default:
      return fillHex;
  }
}
function buildSubpathPaints(subpaths, hasFill, fillColor, fillOpacity) {
  return subpaths.map((subpath) => {
    const fillOff = subpath.fillMode === "none" || !hasFill;
    return {
      d: subpath.d,
      fill: fillOff ? "none" : color.colorWithOpacity(adjustFillForMode(fillColor, subpath.fillMode), fillOpacity),
      stroked: subpath.stroke !== false
    };
  });
}

// src/pptx/render/subpath-fill-overlay.ts
function hasReproducibleFillMode(element) {
  if (!pptx.hasShapeProperties(element)) {
    return false;
  }
  const mode = element.shapeStyle?.fillMode;
  return mode === void 0 || mode === "solid" || mode === "none";
}
function suppressesCssFill(element) {
  return hasReproducibleFillMode(element) && getSubpathGeometry(element, silhouetteFillsOverlay(element)) !== void 0;
}
function shadeVeil(mode, opacity) {
  const strength = mode === "lighten" || mode === "darken" ? 0.4 : mode === "lightenLess" || mode === "darkenLess" ? 0.2 : 0;
  if (strength === 0) {
    return void 0;
  }
  const channel = mode?.startsWith("lighten") ? 255 : 0;
  return `rgba(${channel},${channel},${channel},${Math.round(strength * opacity * 1e3) / 1e3})`;
}
function buildShadingOverlay(element) {
  if (!pptx.hasShapeProperties(element)) {
    return void 0;
  }
  const ss = element.shapeStyle;
  if (ss?.fillMode !== "gradient" && ss?.fillMode !== "pattern" && ss?.fillMode !== "image") {
    return void 0;
  }
  const geometry = getSubpathGeometry(element);
  if (!geometry) {
    return void 0;
  }
  const opacity = ss.fillOpacity ?? 1;
  const paints = geometry.subpaths.map((subpath) => ({
    d: subpath.d,
    fill: shadeVeil(subpath.fillMode, opacity) ?? "none",
    stroked: subpath.stroke !== false
  }));
  if (paints.every((paint) => paint.fill === "none")) {
    return void 0;
  }
  return { paints, viewBoxWidth: geometry.width, viewBoxHeight: geometry.height };
}
function buildSubpathFillOverlay(element) {
  if (!hasReproducibleFillMode(element)) {
    return buildShadingOverlay(element);
  }
  const silhouette = silhouetteFillsOverlay(element);
  const geometry = getSubpathGeometry(element, silhouette);
  if (!geometry) {
    return void 0;
  }
  const ss = pptx.hasShapeProperties(element) ? element.shapeStyle : void 0;
  const hasFill = Boolean(ss?.fillColor) && ss?.fillColor !== "transparent" && ss?.fillMode !== "none";
  const fillColor = ss?.fillColor ?? DEFAULT_FILL_COLOR;
  return {
    paints: buildSubpathPaints(geometry.subpaths, hasFill, fillColor, ss?.fillOpacity),
    viewBoxWidth: geometry.width,
    viewBoxHeight: geometry.height,
    ...silhouette ? { silhouette: true } : {}
  };
}
function clampCropValue(value) {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return 0;
  }
  const magnitude = Math.min(0.95, Math.abs(value));
  return value < 0 ? -magnitude : magnitude;
}
function createArrayBufferCopy(bytes) {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}
function sanitizeGradientStops(stops) {
  if (!stops || stops.length === 0) {
    return [];
  }
  return stops.filter(
    (stop) => typeof stop?.color === "string" && String(stop.color).trim().length > 0 && typeof stop?.position === "number" && Number.isFinite(stop.position)
  ).map((stop) => ({
    color: color.normalizeHexColor(String(stop.color), DEFAULT_FILL_COLOR),
    position: Math.max(0, Math.min(100, stop.position)),
    opacity: typeof stop.opacity === "number" && Number.isFinite(stop.opacity) ? color.clampUnitInterval(stop.opacity) : void 0,
    colorRef: stop.colorRef
  })).sort((left, right) => left.position - right.position);
}
function convertOoxmlAngleToCss(ooxmlAngle, alreadyDegrees = true) {
  const deg = alreadyDegrees ? ooxmlAngle : ooxmlAngle / 6e4;
  return pptx.ooxmlGradientAngleToCssDegrees(deg);
}
function toCssGradientStop(stop) {
  const color$1 = typeof stop.opacity === "number" ? color.colorWithOpacity(stop.color, stop.opacity) : stop.color;
  const pos = Math.max(0, Math.min(100, stop.position));
  const posStr = pos === Math.round(pos) ? `${pos}%` : `${pos.toFixed(1)}%`;
  return `${color$1} ${posStr}`;
}
function computeGradientCenter(fillToRect, focalPoint) {
  if (fillToRect) {
    const { l, t, r, b } = fillToRect;
    let cx = (l + (1 - r)) / 2 * 100;
    let cy = (t + (1 - b)) / 2 * 100;
    if (focalPoint) {
      const fpX = focalPoint.x * 100;
      const fpY = focalPoint.y * 100;
      cx = (cx + fpX) / 2;
      cy = (cy + fpY) / 2;
    }
    return { cx, cy };
  }
  if (focalPoint) {
    return { cx: focalPoint.x * 100, cy: focalPoint.y * 100 };
  }
  return { cx: 50, cy: 50 };
}
function buildCirclePathGradient(stops, focalPoint, fillToRect, bounds) {
  const stopStr = stops.map(toCssGradientStop).join(", ");
  const { cx, cy } = computeGradientCenter(fillToRect, focalPoint);
  if (Math.abs(cx - 50) < 0.5 && Math.abs(cy - 50) < 0.5) {
    return `radial-gradient(circle farthest-corner at 50% 50%, ${stopStr})`;
  }
  const { width, height } = bounds ?? {};
  if (typeof width === "number" && typeof height === "number" && width > 0 && height > 0) {
    return buildFocalCircleGradientImage(stops, cx / 100, cy / 100, width, height);
  }
  const posX = `${Math.round(cx)}%`;
  const posY = `${Math.round(cy)}%`;
  const radius = Math.round(Math.max(cx, 100 - cx, cy, 100 - cy));
  return `radial-gradient(ellipse ${radius}% ${radius}% at ${posX} ${posY}, ${stopStr})`;
}
function buildRectPathGradient(stops, focalPoint, fillToRect) {
  return diagram.buildRectPathGradientImage(stops, focalPoint, fillToRect);
}
function buildShapePathGradient(stops, focalPoint, fillToRect) {
  const stopStr = stops.map(toCssGradientStop).join(", ");
  if (fillToRect) {
    const { l, t, r, b } = fillToRect;
    const { cx: cx2, cy: cy2 } = computeGradientCenter(fillToRect, focalPoint);
    const posX2 = `${Math.round(cx2)}%`;
    const posY2 = `${Math.round(cy2)}%`;
    const semiX = Math.max(cx2, 100 - cx2);
    const semiY = Math.max(cy2, 100 - cy2);
    const innerHalfW = (1 - l - r) / 2 * 100;
    const innerHalfH = (1 - t - b) / 2 * 100;
    if (innerHalfW > 0.5 && innerHalfH > 0.5 && Math.abs(innerHalfW - innerHalfH) > 1) {
      const aspect = innerHalfW / innerHalfH;
      const adjustedSemiX = Math.round(Math.max(semiX, semiY * aspect));
      const adjustedSemiY = Math.round(Math.max(semiY, semiX / aspect));
      return `radial-gradient(${adjustedSemiX}% ${adjustedSemiY}% at ${posX2} ${posY2}, ${stopStr})`;
    }
    if (semiX > 0.5 || semiY > 0.5) {
      return `radial-gradient(${Math.round(semiX)}% ${Math.round(semiY)}% at ${posX2} ${posY2}, ${stopStr})`;
    }
    return `radial-gradient(farthest-side at ${posX2} ${posY2}, ${stopStr})`;
  }
  const { cx, cy } = computeGradientCenter(void 0, focalPoint);
  const posX = focalPoint ? `${Math.round(cx)}%` : "center";
  const posY = focalPoint ? `${Math.round(cy)}%` : "center";
  return `radial-gradient(farthest-side at ${posX} ${posY}, ${stopStr})`;
}
function getGradientTileFlipCss(mode) {
  if (!mode || mode === "none") {
    return void 0;
  }
  switch (mode) {
    case "x":
      return { backgroundSize: "50% 100%", backgroundRepeat: "repeat-x" };
    case "y":
      return { backgroundSize: "100% 50%", backgroundRepeat: "repeat-y" };
    case "xy":
      return { backgroundSize: "50% 50%", backgroundRepeat: "repeat" };
    default:
      return void 0;
  }
}
function getGradientTileRectCss(tileRect) {
  if (!tileRect) {
    return void 0;
  }
  const { l, t, r, b } = tileRect;
  const sizeW = 1 - l - r;
  const sizeH = 1 - t - b;
  if (sizeW <= 0 || sizeH <= 0) {
    return void 0;
  }
  if (Math.abs(sizeW - 1) < 1e-3 && Math.abs(sizeH - 1) < 1e-3) {
    return void 0;
  }
  const posX = Math.abs(1 - sizeW) > 1e-3 ? l / (1 - sizeW) * 100 : 0;
  const posY = Math.abs(1 - sizeH) > 1e-3 ? t / (1 - sizeH) * 100 : 0;
  return {
    backgroundSize: `${Math.round(sizeW * 100)}% ${Math.round(sizeH * 100)}%`,
    backgroundPosition: `${Math.round(posX)}% ${Math.round(posY)}%`,
    backgroundRepeat: "no-repeat"
  };
}
function buildReflectedGradientStops(stops) {
  if (stops.length === 0) {
    return [];
  }
  const forward = stops.map((s) => ({
    ...s,
    position: s.position / 2
  }));
  const reversed = [...stops].reverse().map((s) => ({
    ...s,
    position: 50 + (100 - s.position) / 2
  }));
  return [...forward, ...reversed];
}
function normalizeDegrees(deg) {
  return (deg % 360 + 360) % 360;
}
function adjustLinearGradientAngle(angle, gradient, context) {
  if (!context) {
    return angle;
  }
  let result = angle;
  const { width, height, rotation } = context;
  if (gradient.fillGradientScaled !== false && typeof width === "number" && typeof height === "number" && width > 0 && height > 0 && width !== height) {
    const rad = result * Math.PI / 180;
    result = normalizeDegrees(
      Math.atan2(height * Math.sin(rad), width * Math.cos(rad)) * 180 / Math.PI
    );
  }
  if (gradient.fillGradientRotWithShape === false && typeof rotation === "number") {
    result = normalizeDegrees(result - rotation);
  }
  return result;
}
function isStretchedLinear(gradient, angle, context) {
  const { width, height } = context ?? {};
  if (gradient.fillGradientScaled === false || !width || !height) {
    return false;
  }
  if (Math.abs(width - height) < 0.5) {
    return false;
  }
  return Math.abs(angle % 90) > 0.01 && Math.abs(angle % 90 - 90) > 0.01;
}
function buildGradientCss(gradient, context) {
  if (!gradient || gradient.fillMode !== "gradient") {
    return void 0;
  }
  const sanitized = sanitizeGradientStops(gradient.fillGradientStops);
  if (sanitized.length === 0) {
    return gradient.fillGradient;
  }
  const stops = color.officeGradientStops(sanitized);
  const gradientType = gradient.fillGradientType || "linear";
  if (gradientType === "radial") {
    const pathType = gradient.fillGradientPathType || "circle";
    const fp = gradient.fillGradientFocalPoint;
    const ftr = gradient.fillGradientFillToRect;
    if (pathType === "rect" || pathType === "shape" && context?.rectangular) {
      return buildRectPathGradient(stops, fp, ftr);
    }
    if (pathType === "shape") {
      const field = context?.freeform ? "circle" : context?.shapeType ? diagram.shapePathGradientField(context.shapeType) : "legacy";
      if (field === "circle") {
        return buildCirclePathGradient(stops, fp, ftr, context);
      }
      if (field === "outline" && context?.shapeType) {
        const { cx, cy } = computeGradientCenter(ftr, fp);
        const scaled = buildOutlineShapePathGradient(
          stops,
          {
            shapeType: context.shapeType,
            width: context.width ?? 0,
            height: context.height ?? 0,
            adjustments: context.shapeAdjustments
          },
          { x: cx / 100, y: cy / 100 }
        );
        if (scaled) return scaled;
      }
      return buildShapePathGradient(stops, fp, ftr);
    }
    return buildCirclePathGradient(stops, fp, ftr, context);
  }
  const normalizedAngle = typeof gradient.fillGradientAngle === "number" && Number.isFinite(gradient.fillGradientAngle) ? gradient.fillGradientAngle : 90;
  const flipped = gradient.fillGradientFlip && gradient.fillGradientFlip !== "none";
  if (isStretchedLinear(gradient, normalizedAngle, context) && !flipped && gradient.fillGradientRotWithShape !== false) {
    return buildScaledLinearGradientImage(stops, normalizedAngle);
  }
  const effectiveAngle = convertOoxmlAngleToCss(
    adjustLinearGradientAngle(normalizedAngle, gradient, context)
  );
  const flip = gradient.fillGradientFlip;
  const linearStops = flip && flip !== "none" ? buildReflectedGradientStops(stops) : stops;
  return `linear-gradient(${Math.round(effectiveAngle)}deg, ${linearStops.map(toCssGradientStop).join(", ")})`;
}
var buildCssGradientFromShapeStyle = buildGradientCss;
function getPatternSvg(preset, fg, bg) {
  const tile = drawingml.getPatternTile(preset, fg, bg);
  if (!tile) {
    return null;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${tile.w}" height="${tile.h}">${tile.inner}</svg>`;
}
function buildPatternFill(pattern, elementId) {
  if (!pattern || pattern.fillMode !== "pattern" || !pattern.fillPatternPreset) {
    return void 0;
  }
  const fg = color.normalizeHexColor(pattern.fillColor, "#000000");
  const bg = color.normalizeHexColor(pattern.fillPatternBackgroundColor, "#ffffff");
  const preset = pattern.fillPatternPreset;
  const svgPattern = getPatternSvg(preset, fg, bg);
  if (!svgPattern) {
    return void 0;
  }
  const encoded = encodeURIComponent(svgPattern);
  return {
    backgroundImage: `url("data:image/svg+xml,${encoded}")`,
    backgroundColor: bg
  };
}
function buildPatternFillCss(style) {
  if (!style || style.fillMode !== "pattern" || !style.fillPatternPreset) {
    return void 0;
  }
  const fg = color.normalizeHexColor(style.fillColor, "#000000");
  const bg = color.normalizeHexColor(style.fillPatternBackgroundColor, "#ffffff");
  const svgPattern = getPatternSvg(style.fillPatternPreset, fg, bg);
  if (!svgPattern) {
    return void 0;
  }
  const encoded = encodeURIComponent(svgPattern);
  return {
    backgroundImage: `url("data:image/svg+xml,${encoded}")`,
    backgroundColor: bg
  };
}
var OOXML_PATTERN_PRESETS = [
  "pct5",
  "pct10",
  "pct20",
  "pct25",
  "pct30",
  "pct40",
  "pct50",
  "pct60",
  "pct70",
  "pct75",
  "pct80",
  "pct90",
  "horz",
  "vert",
  "ltHorz",
  "ltVert",
  "dkHorz",
  "dkVert",
  "narHorz",
  "narVert",
  "wdHorz",
  "wdVert",
  "dashHorz",
  "dashVert",
  "cross",
  "dnDiag",
  "upDiag",
  "ltDnDiag",
  "ltUpDiag",
  "dkDnDiag",
  "dkUpDiag",
  "wdDnDiag",
  "wdUpDiag",
  "dashDnDiag",
  "dashUpDiag",
  "diagCross",
  "smCheck",
  "lgCheck",
  "smGrid",
  "lgGrid",
  "dotGrid",
  "smConfetti",
  "lgConfetti",
  "horzBrick",
  "diagBrick",
  "solidDmnd",
  "openDmnd",
  "dotDmnd",
  "plaid",
  "sphere",
  "weave",
  "divot",
  "shingle",
  "wave",
  "trellis",
  "zigZag"
];
function getComputedFillStyle(element, parentGroupFill) {
  if (!pptx.hasShapeProperties(element)) {
    return void 0;
  }
  const ss = element.shapeStyle;
  if (!ss) {
    return {};
  }
  if (suppressesCssFill(element) || silhouetteFillsLayer(element)) {
    return { backgroundColor: "transparent" };
  }
  if (ss.fillMode === "group") {
    return parentGroupFill ? resolveComputedFill(parentGroupFill, element) : {};
  }
  return resolveComputedFill(ss, element);
}
function resolveComputedFill(ss, element) {
  if (paintsLiveSlideBackground(ss)) {
    if (ss.fillMode === "gradient" && ss.fillGradient) {
      return slideBackgroundShapeFill(element, { image: ss.fillGradient });
    }
    if (ss.fillMode === "solid" && ss.fillColor) {
      return slideBackgroundShapeFill(element, {
        color: color.colorWithOpacity(ss.fillColor, ss.fillOpacity)
      });
    }
    return slideBackgroundShapeFill(element);
  }
  const imageFillUrl = ss.fillMode === "image" && ss.fillImageUrl ? ss.fillImageUrl : void 0;
  if (imageFillUrl) {
    return shapePictureFillCss(ss, imageFillUrl, element);
  }
  const freeform = element.type === "shape" && (Boolean(element.pathData) || (element.customGeometryPaths?.length ?? 0) > 0);
  const geometry = {
    rotation: element.rotation,
    width: element.width,
    height: element.height,
    // `getShapeType` folds every preset it does not model onto `rect`, so the
    // raw name decides: only a real rectangle follows the box.
    rectangular: element.type === "shape" && !freeform && (!element.shapeType || element.shapeType.toLowerCase() === "rect"),
    ...element.type === "shape" ? {
      freeform,
      ...element.shapeType ? { shapeType: element.shapeType } : {},
      shapeAdjustments: element.shapeAdjustments
    } : {}
  };
  const gradient = buildGradientCss(ss, geometry) ?? (ss.fillMode === "gradient" ? ss.fillGradient : void 0);
  if (gradient) {
    const isStructuredLinear = ss.fillMode === "gradient" && (ss.fillGradientType || "linear") === "linear" && sanitizeGradientStops(ss.fillGradientStops).length > 0;
    const tileFlip = isStructuredLinear ? getGradientTileFlipCss(ss.fillGradientFlip) : void 0;
    if (tileFlip) {
      return {
        backgroundImage: gradient,
        backgroundSize: tileFlip.backgroundSize,
        backgroundRepeat: tileFlip.backgroundRepeat
      };
    }
    const tileRect = ss.fillMode === "gradient" ? getGradientTileRectCss(ss.fillGradientTileRect) : void 0;
    if (tileRect) {
      return {
        backgroundImage: gradient,
        backgroundSize: tileRect.backgroundSize,
        backgroundPosition: tileRect.backgroundPosition,
        backgroundRepeat: tileRect.backgroundRepeat
      };
    }
    const isSvgImage = gradient.startsWith("url(");
    if (isSvgImage) {
      return {
        backgroundImage: gradient,
        backgroundSize: "100% 100%",
        backgroundRepeat: "no-repeat"
      };
    }
    return { backgroundImage: gradient };
  }
  const pattern = buildPatternFill(ss, element.id);
  if (pattern) {
    return {
      backgroundColor: pattern.backgroundColor,
      backgroundImage: pattern.backgroundImage,
      backgroundRepeat: "repeat",
      backgroundSize: "auto",
      svgFilter: pattern.svgFilter
    };
  }
  if (ss.fillColor && ss.fillColor !== "transparent" && ss.fillMode !== "none") {
    return { backgroundColor: color.colorWithOpacity(ss.fillColor, ss.fillOpacity) };
  }
  return {};
}

// src/pptx/render/element-style-transform.ts
var TEXT_ORIENTATION_IDENTITY = [1, 0, 0, 1];
function isTextOrientationMatrix(value) {
  return Array.isArray(value) && value.length === 4 && value.every((entry) => typeof entry === "number" && Number.isFinite(entry));
}
function multiplyTextOrientationMatrices(left, right) {
  return [
    left[0] * right[0] + left[2] * right[1],
    left[1] * right[0] + left[3] * right[1],
    left[0] * right[2] + left[2] * right[3],
    left[1] * right[2] + left[3] * right[3]
  ];
}
function getElementOrientationMatrix(element) {
  const radians = (Number(element.rotation) || 0) * Math.PI / 180;
  const cosine = Math.cos(radians);
  const sine = Math.sin(radians);
  const rotation = [cosine, sine, -sine, cosine];
  const flip = [
    element.flipHorizontal ? -1 : 1,
    0,
    0,
    element.flipVertical ? -1 : 1
  ];
  return multiplyTextOrientationMatrices(rotation, flip);
}
function textOrientationAngleScore(matrix) {
  return Math.abs(Math.atan2(matrix[1], matrix[0]));
}
function normalizeStrokeDashType(value) {
  const normalized = String(value || "").trim().toLowerCase();
  if (!normalized) {
    return void 0;
  }
  const dashMap = {
    solid: "solid",
    dot: "dot",
    dash: "dash",
    lgdash: "lgDash",
    dashdot: "dashDot",
    lgdashdot: "lgDashDot",
    lgdashdotdot: "lgDashDotDot",
    sysdot: "sysDot",
    sysdash: "sysDash",
    sysdashdot: "sysDashDot",
    sysdashdotdot: "sysDashDotDot",
    custom: "custom"
  };
  return Object.hasOwn(dashMap, normalized) ? dashMap[normalized] : void 0;
}
function getCssBorderDashStyle(dashType, compoundLine) {
  if (compoundLine === "dbl" || compoundLine === "thickThin" || compoundLine === "thinThick" || compoundLine === "tri") {
    return "double";
  }
  if (!dashType || dashType === "solid") {
    return "solid";
  }
  if (dashType === "dot" || dashType === "sysDot") {
    return "dotted";
  }
  return "dashed";
}
function getCompoundLineBoxShadow(_compoundLine, _strokeWidth, _strokeColor) {
  return void 0;
}
function getCompoundLineBorderWidth(_compoundLine, strokeWidth) {
  return strokeWidth;
}
function getCompoundLineStyle(compoundLine, strokeColor, strokeWidth) {
  if (!compoundLine || compoundLine === "sng" || strokeWidth <= 0) {
    return {};
  }
  return {
    borderWidth: strokeWidth,
    borderColor: strokeColor,
    borderStyle: "double"
  };
}
function getSvgStrokeDasharray(dashType, strokeWidth, customDashSegments, lineCap) {
  const pattern = drawingml.dashPatternUnits(dashType, customDashSegments);
  return pattern ? drawingml.capCompensatedDashArray(pattern, strokeWidth, lineCap) : void 0;
}
function getElementTransform(element) {
  const transforms = [];
  if (element.rotation) {
    transforms.push(`rotate(${element.rotation}deg)`);
  }
  if (element.flipHorizontal) {
    transforms.push("scaleX(-1)");
  }
  if (element.flipVertical) {
    transforms.push("scaleY(-1)");
  }
  if (element.skewX) {
    transforms.push(`skewX(${element.skewX}deg)`);
  }
  if (element.skewY) {
    transforms.push(`skewY(${element.skewY}deg)`);
  }
  return transforms.length > 0 ? transforms.join(" ") : void 0;
}
function getElementTransformWithoutRotation(element) {
  const transforms = [];
  if (element.flipHorizontal) {
    transforms.push("scaleX(-1)");
  }
  if (element.flipVertical) {
    transforms.push("scaleY(-1)");
  }
  if (element.skewX) {
    transforms.push(`skewX(${element.skewX}deg)`);
  }
  if (element.skewY) {
    transforms.push(`skewY(${element.skewY}deg)`);
  }
  return transforms.length > 0 ? transforms.join(" ") : void 0;
}
function getTextCompensationTransform(element) {
  const transforms = [];
  const mirrored = Boolean(element.flipHorizontal) !== Boolean(element.flipVertical);
  if (mirrored) {
    transforms.push("scaleX(-1)");
  }
  const ancestorGroupTransform = "textStyle" in element ? element.textStyle?.ancestorGroupTransform : void 0;
  if (isTextOrientationMatrix(ancestorGroupTransform)) {
    const localCompensation = [mirrored ? -1 : 1, 0, 0, 1];
    const visibleTransform = multiplyTextOrientationMatrices(
      multiplyTextOrientationMatrices(ancestorGroupTransform, getElementOrientationMatrix(element)),
      localCompensation
    );
    const determinant = visibleTransform[0] * visibleTransform[3] - visibleTransform[1] * visibleTransform[2];
    if (determinant < -1e-6) {
      const horizontalCandidate = multiplyTextOrientationMatrices(visibleTransform, [-1, 0, 0, 1]);
      const verticalCandidate = multiplyTextOrientationMatrices(visibleTransform, [1, 0, 0, -1]);
      transforms.push(
        textOrientationAngleScore(horizontalCandidate) <= textOrientationAngleScore(verticalCandidate) ? "scaleX(-1)" : "scaleY(-1)"
      );
    }
  }
  return transforms.length > 0 ? transforms.join(" ") : void 0;
}
function parseDrawingPercent(value) {
  const parsed = Number.parseFloat(String(value ?? "").trim());
  if (!Number.isFinite(parsed)) {
    return void 0;
  }
  return color.clampUnitInterval(parsed / 1e5);
}

// src/pptx/render/dash-square-cap.ts
function parsePolyline(d) {
  const tokens = d.match(/[A-Za-z]|-?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?/giu);
  if (!tokens || tokens[0] !== "M") return void 0;
  const points = [];
  let cmd = "";
  let i = 0;
  while (i < tokens.length) {
    const token = tokens[i];
    if (/^[A-Za-z]$/u.test(token)) {
      cmd = token;
      i += 1;
      if (cmd !== "M" && cmd !== "L") return void 0;
      if (cmd === "M" && points.length > 0) return void 0;
      continue;
    }
    const x = Number(token);
    const y = Number(tokens[i + 1]);
    if (!Number.isFinite(x) || !Number.isFinite(y)) return void 0;
    points.push([x, y]);
    i += 2;
  }
  return points.length >= 2 ? points : void 0;
}
var fmt = (n) => String(Number(n.toFixed(4)));
function endsInDash(lengths, length) {
  const period = lengths.reduce((a, b) => a + b, 0);
  if (period <= 0) return false;
  let at = length % period;
  for (let i = 0; i < lengths.length; i += 1) {
    const len = lengths[i];
    if (at < len) return i % 2 === 0 && at > 0;
    at -= len;
  }
  return false;
}
function squareCapDashedPathData(d, strokeWidth, dashType, lineCap, customSegments) {
  if (lineCap !== "sq") return d;
  const pattern = drawingml.dashPatternUnits(
    customSegments && customSegments.length > 0 ? "custom" : normalizeStrokeDashType(dashType),
    customSegments
  );
  const points = parsePolyline(d);
  if (!pattern || !points || !(strokeWidth > 0)) return d;
  const pen = drawingml.dashPenWidth(strokeWidth);
  const half = pen / 2;
  const unit2 = pattern.map((n) => n * pen);
  const lengths = unit2.length % 2 === 1 ? [...unit2, ...unit2] : unit2;
  if ((lengths[0] ?? 0) < half) return d;
  let total = 0;
  let first;
  let last;
  for (let i = 1; i < points.length; i += 1) {
    const a = points[i - 1];
    const b = points[i];
    const len = Math.hypot(b[0] - a[0], b[1] - a[1]);
    if (len === 0) continue;
    total += len;
    first ??= [(b[0] - a[0]) / len, (b[1] - a[1]) / len];
    last = [(b[0] - a[0]) / len, (b[1] - a[1]) / len];
  }
  if (!first || !last || total === 0) return d;
  const p0 = points[0];
  const pn = points[points.length - 1];
  let out = `M${fmt(p0[0] - first[0] * half)},${fmt(p0[1] - first[1] * half)} L${fmt(p0[0])},${fmt(p0[1])} ${d}`;
  if (endsInDash(lengths, total)) {
    out += ` M${fmt(pn[0])},${fmt(pn[1])} L${fmt(pn[0] + last[0] * half)},${fmt(pn[1] + last[1] * half)}`;
  }
  return out;
}

// src/pptx/render/stroke-clip-edge.ts
var ROUND_JOIN_STEPS = 8;
var fmt2 = (n) => String(Math.round(n * 1e3) / 1e3);
function signedArea(pts) {
  let area = 0;
  for (let k = 0; k < pts.length; k++) {
    const a = pts[k];
    const b = pts[(k + 1) % pts.length];
    area += a[0] * b[1] - b[0] * a[1];
  }
  return area;
}
function offsetRing(pts, half, join, away) {
  let last = [0, 0];
  const normals = pts.map((a, k) => {
    const b = pts[(k + 1) % pts.length];
    const len = Math.hypot(b[0] - a[0], b[1] - a[1]);
    if (len >= 1e-6) {
      last = [away * -(b[1] - a[1]) / len, away * (b[0] - a[0]) / len];
    }
    return last;
  });
  const ring = [];
  for (let k = 0; k < pts.length; k++) {
    const v = pts[k];
    const n1 = normals[(k - 1 + pts.length) % pts.length];
    const n2 = normals[k];
    const p1 = [v[0] + n1[0] * half, v[1] + n1[1] * half];
    const p2 = [v[0] + n2[0] * half, v[1] + n2[1] * half];
    const cosHalf = Math.sqrt(Math.max(0, (1 + n1[0] * n2[0] + n1[1] * n2[1]) / 2));
    const bx = n1[0] + n2[0];
    const by = n1[1] + n2[1];
    const blen = Math.hypot(bx, by);
    const miter = cosHalf > 1e-6 && blen > 1e-9 ? [v[0] + bx / blen * (half / cosHalf), v[1] + by / blen * (half / cosHalf)] : void 0;
    const turn = n1[0] * n2[1] - n1[1] * n2[0];
    const opensOutward = away * turn < 0;
    if (!opensOutward || Math.abs(turn) < 1e-9) {
      ring.push(miter ?? p2);
    } else if (join.join === "miter" && miter && 1 / cosHalf <= join.miterLimit) {
      ring.push(miter);
    } else if (join.join === "round") {
      const a1 = Math.atan2(n1[1], n1[0]);
      let sweep = Math.atan2(n2[1], n2[0]) - a1;
      while (sweep > Math.PI) sweep -= 2 * Math.PI;
      while (sweep < -Math.PI) sweep += 2 * Math.PI;
      for (let i = 0; i <= ROUND_JOIN_STEPS; i++) {
        const t = a1 + sweep * i / ROUND_JOIN_STEPS;
        ring.push([v[0] + Math.cos(t) * half, v[1] + Math.sin(t) * half]);
      }
    } else {
      ring.push(p1, p2);
    }
  }
  return ring;
}
function outerStrokeEdgePath(d, strokeWidth, join) {
  if (!(strokeWidth > 0)) {
    return void 0;
  }
  const subpaths = flattenPath(d);
  if (!subpaths || subpaths.length === 0) {
    return void 0;
  }
  const reference = Math.sign(signedArea(subpaths[0])) || 1;
  return subpaths.filter((sub) => sub.length > 2).map((sub) => {
    const sign = Math.sign(signedArea(sub)) || reference;
    const away = sign > 0 ? -1 : 1;
    const ring = offsetRing(
      sub,
      strokeWidth / 2,
      join,
      sign === reference ? away : away === 1 ? -1 : 1
    );
    return `M ${ring.map(([x, y]) => `${fmt2(x)} ${fmt2(y)}`).join(" L ")} Z`;
  }).join(" ");
}

// src/pptx/render/stroke-compound-strands.ts
var fmt3 = (n) => String(Math.round(n * 1e3) / 1e3);
function offsetPolyline(points, distance) {
  const normals = points.slice(1).map((b, k) => {
    const a = points[k] ?? b;
    const len = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1;
    return [-(b[1] - a[1]) / len, (b[0] - a[0]) / len];
  });
  return points.map((p, k) => {
    const n1 = normals[Math.max(0, k - 1)] ?? [0, 0];
    const n2 = normals[Math.min(normals.length - 1, k)] ?? n1;
    const bx = n1[0] + n2[0];
    const by = n1[1] + n2[1];
    const blen = Math.hypot(bx, by);
    const cos = blen / 2;
    const reach = cos > 0.25 ? distance / cos : distance;
    return blen > 1e-9 ? [p[0] + bx / blen * reach, p[1] + by / blen * reach] : p;
  });
}
function compoundStrandPath(d, offset, join) {
  const subpaths = flattenPath(d);
  if (!subpaths || subpaths.length === 0) {
    return void 0;
  }
  const closedCount = (d.match(/[zZ]/gu) ?? []).length;
  return subpaths.map((sub, index) => {
    const closed = index < closedCount;
    const points = closed ? offsetRing(sub, Math.abs(offset), join, offset < 0 ? -1 : 1) : offsetPolyline(sub, offset);
    const body = points.map(([x, y]) => `${fmt3(x)} ${fmt3(y)}`).join(" L ");
    return `M ${body}${closed ? " Z" : ""}`;
  }).join(" ");
}
function traceCompoundStrands(strands, d, join) {
  if (strands.length < 2) {
    return [...strands];
  }
  return strands.map((strand) => {
    if (strand.offset === 0 || strand.d !== void 0) {
      return strand;
    }
    const traced = compoundStrandPath(d, strand.offset, join);
    return traced ? { ...strand, d: traced, offset: 0 } : strand;
  });
}
function getStrokeOnlyPresetPaths(element) {
  if (element.type !== "shape" || !pptx.hasShapeProperties(element)) {
    return void 0;
  }
  const shapeType = element.shapeType;
  if (!shapeType || shapeType === "custom") {
    return void 0;
  }
  if (element.pathData) {
    return void 0;
  }
  const result = pptx.evaluatePresetShape(
    shapeType,
    Math.max(element.width, 0),
    Math.max(element.height, 0),
    element.shapeAdjustments
  );
  if (!result || !result.fillNone) {
    return void 0;
  }
  const drawable = result.paths.filter((path) => path.d !== "");
  return drawable.length > 0 ? drawable : void 0;
}
function isStrokeOnlyPresetElement(element) {
  return getStrokeOnlyPresetPaths(element) !== void 0;
}
function strokeOnlyPresetPathData(element) {
  const paths = getStrokeOnlyPresetPaths(element);
  if (!paths) {
    return void 0;
  }
  const stroked = paths.filter((path) => path.stroke !== false).map((path) => path.d);
  return stroked.length > 0 ? stroked.join(" ") : void 0;
}
function getSplitStrokePresetPaths(element) {
  if (element.type !== "shape" || !pptx.hasShapeProperties(element) || element.pathData) {
    return void 0;
  }
  const shapeType = element.shapeType;
  if (!shapeType || shapeType === "custom") {
    return void 0;
  }
  const result = pptx.evaluatePresetShape(
    shapeType,
    Math.max(element.width, 0),
    Math.max(element.height, 0),
    element.shapeAdjustments
  );
  if (!result || result.fillNone || !result.paths.some((path) => path.stroke === false)) {
    return void 0;
  }
  return result.paths;
}
function splitStrokePresetPathData(element) {
  const stroked = getSplitStrokePresetPaths(element)?.filter(
    (path) => path.stroke !== false && path.d !== ""
  );
  return stroked && stroked.length > 0 ? stroked.map((path) => path.d).join(" ") : void 0;
}
var NO_STROKE = {
  borderWidth: 0,
  cssBorderWidth: "0px",
  borderStyle: void 0,
  borderColor: void 0,
  border: void 0,
  strokeLinejoin: void 0,
  strokeLinecap: void 0,
  strokeMiterlimit: void 0
};
function svgLineJoin(join) {
  switch (join) {
    case "round":
      return "round";
    case "bevel":
      return "bevel";
    case "miter":
      return "miter";
    default:
      return void 0;
  }
}
function svgStrokeLineCap(cap) {
  switch (cap) {
    case "rnd":
      return "round";
    case "sq":
      return "square";
    case "flat":
      return "butt";
    default:
      return void 0;
  }
}
function strokeMiterLimit(style) {
  if (style?.lineJoin !== "miter" || typeof style.miterLimit !== "number") {
    return void 0;
  }
  if (!Number.isFinite(style.miterLimit)) {
    return void 0;
  }
  return Math.max(style.miterLimit / 1e5, 1);
}
function getComputedStrokeStyle(element) {
  if (!pptx.hasShapeProperties(element)) {
    return NO_STROKE;
  }
  const style = element.shapeStyle;
  const width = suppressesCssBorder(element) ? 0 : paintedStrokeWidth(style);
  const joins = {
    strokeLinejoin: svgLineJoin(style?.lineJoin),
    strokeLinecap: svgStrokeLineCap(style?.lineCap),
    strokeMiterlimit: strokeMiterLimit(style)
  };
  if (width <= 0 || !style) {
    return { ...NO_STROKE, ...joins };
  }
  const borderWidth = width;
  const borderStyle = getCssBorderDashStyle(
    normalizeStrokeDashType(style.strokeDash),
    style.compoundLine
  );
  const rawColor = style.strokeColor ?? DEFAULT_STROKE_COLOR;
  const borderColor = style.strokeOpacity === void 0 ? rawColor : color.colorWithOpacity(color.normalizeHexColor(rawColor, DEFAULT_STROKE_COLOR), style.strokeOpacity);
  return {
    borderWidth,
    cssBorderWidth: chunkFI2ATACZ_cjs.screenBorderWidth(borderWidth),
    borderStyle,
    borderColor,
    border: chunkFI2ATACZ_cjs.screenBorder(borderWidth, borderStyle ?? "solid", borderColor),
    ...joins
  };
}

// src/pptx/render/svg-gradient-rect-path.ts
function buildRectPathGradientDef(stops, id, focalPoint, fillToRect) {
  const rectStops = stops.map((stop) => ({
    position: Math.round(stop.offset * 100 * 1e4) / 1e4,
    color: stop.color,
    ...typeof stop.opacity === "number" ? { opacity: stop.opacity } : {}
  }));
  const markup = diagram.buildRectPathGradientExactSvg(rectStops, focalPoint, fillToRect);
  return { kind: "rectPath", id, href: `data:image/svg+xml,${encodeURIComponent(markup)}` };
}
function rectPathGradientMarkup(def) {
  const id = escapeSvgAttr(def.id);
  const href = escapeSvgAttr(def.href);
  return `<pattern id="${id}" patternUnits="objectBoundingBox" patternContentUnits="objectBoundingBox" width="1" height="1"><image href="${href}" x="0" y="0" width="1" height="1" preserveAspectRatio="none"/></pattern>`;
}

// src/pptx/render/svg-stroke-pattern-paint.ts
function buildSvgStrokePatternDef(style, elementId) {
  if (!style || style.strokeFillMode !== "pattern" || !style.strokePatternPreset) {
    return void 0;
  }
  const fg = color.normalizeHexColor(style.strokeColor, "#000000");
  const bg = color.normalizeHexColor(style.strokePatternBackgroundColor, "#ffffff");
  const tile = drawingml.getPatternTile(style.strokePatternPreset, fg, bg);
  if (!tile) {
    return void 0;
  }
  const markup = `<svg xmlns="http://www.w3.org/2000/svg" width="${tile.w}" height="${tile.h}">${tile.inner}</svg>`;
  return {
    kind: "pattern",
    id: svgGradientId(elementId, "strokepat"),
    width: tile.w,
    height: tile.h,
    href: `data:image/svg+xml,${encodeURIComponent(markup)}`
  };
}

// src/pptx/render/svg-gradient-paint.ts
function round4(value) {
  return Math.round(value * 1e4) / 1e4;
}
function svgGradientId(elementId, suffix = "grad") {
  return `pptx-${suffix}-${svgIdToken(String(elementId))}`;
}
function toSvgStops(stops) {
  const sanitized = sanitizeGradientStops(stops);
  return (color.officeTwoStopGradientStops(sanitized) ?? sanitized).map((stop) => ({
    offset: round4(stop.position / 100),
    color: stop.color,
    ...typeof stop.opacity === "number" ? { opacity: round4(stop.opacity) } : {}
  }));
}
function linearEndpoints(angleDegrees) {
  const radians = angleDegrees * Math.PI / 180;
  const dx = Math.cos(radians);
  const dy = Math.sin(radians);
  const span = (Math.abs(dx) + Math.abs(dy)) / 2;
  return {
    x1: round4(0.5 - dx * span),
    y1: round4(0.5 - dy * span),
    x2: round4(0.5 + dx * span),
    y2: round4(0.5 + dy * span)
  };
}
function imageDef(id, svg) {
  return { kind: "rectPath", id, href: `data:image/svg+xml,${encodeURIComponent(svg)}` };
}
function buildFromSource(source, id) {
  const { stops } = source;
  if (stops.length === 0) {
    return void 0;
  }
  if ((source.type || "linear") === "radial") {
    if ((source.pathType || "circle") === "rect") {
      return buildRectPathGradientDef(stops, id, source.focalPoint, source.fillToRect);
    }
    const { cx, cy } = computeGradientCenter(source.fillToRect, source.focalPoint);
    const fx = cx / 100;
    const fy = cy / 100;
    if (source.bounds) {
      const { width, height } = source.bounds;
      const imageStops = stops.map((stop) => ({
        color: stop.color,
        position: stop.offset * 100,
        ...typeof stop.opacity === "number" ? { opacity: stop.opacity } : {}
      }));
      return imageDef(id, buildFocalCircleGradientSvg(imageStops, fx, fy, width, height));
    }
    const r = Math.hypot(Math.max(fx, 1 - fx), Math.max(fy, 1 - fy));
    return { kind: "radial", id, cx: round4(fx), cy: round4(fy), r: round4(r), stops };
  }
  const angle = typeof source.angle === "number" && Number.isFinite(source.angle) ? source.angle : 90;
  const { bounds } = source;
  if (bounds && source.scaled === false && Math.abs(bounds.width - bounds.height) >= 0.5 && Math.abs(angle % 90) > 0.01) {
    const imageStops = stops.map((stop) => ({
      color: stop.color,
      position: stop.offset * 100,
      ...typeof stop.opacity === "number" ? { opacity: stop.opacity } : {}
    }));
    return imageDef(
      id,
      buildTrueAngleLinearGradientSvg(imageStops, angle, bounds.width, bounds.height)
    );
  }
  return { kind: "linear", id, ...linearEndpoints(angle), stops };
}
function buildSvgGradientDef(style, elementId, bounds) {
  if (!style || style.fillMode !== "gradient") {
    return void 0;
  }
  return buildFromSource(
    {
      stops: toSvgStops(style.fillGradientStops),
      type: style.fillGradientType,
      pathType: style.fillGradientPathType,
      angle: style.fillGradientAngle,
      fillToRect: style.fillGradientFillToRect,
      focalPoint: style.fillGradientFocalPoint,
      scaled: style.fillGradientScaled,
      bounds: bounds && bounds.width > 0 && bounds.height > 0 ? bounds : void 0
    },
    svgGradientId(elementId)
  );
}
function buildSvgStrokeGradientDef(style, elementId) {
  if (!style || style.strokeFillMode !== "gradient") {
    return void 0;
  }
  return buildFromSource(
    {
      stops: toSvgStops(style.strokeGradientStops),
      type: style.strokeGradientType,
      pathType: style.strokeGradientPathType,
      angle: style.strokeGradientAngle
    },
    svgGradientId(elementId, "stroke")
  );
}
function svgGradientFillRef(def) {
  return `url(#${def.id})`;
}
function numAttr(value) {
  return escapeSvgAttr(String(Number.isFinite(value) ? value : 0));
}
function svgGradientMarkup(def) {
  if (def.kind === "rectPath") {
    return rectPathGradientMarkup(def);
  }
  const id = escapeSvgAttr(def.id);
  const stops = def.stops.map(
    (stop) => `<stop offset="${numAttr(stop.offset)}" stop-color="${escapeSvgAttr(stop.color)}"${typeof stop.opacity === "number" ? ` stop-opacity="${numAttr(stop.opacity)}"` : ""}/>`
  ).join("");
  if (def.kind === "radial") {
    return `<radialGradient id="${id}" cx="${numAttr(def.cx)}" cy="${numAttr(def.cy)}" r="${numAttr(def.r)}">${stops}</radialGradient>`;
  }
  return `<linearGradient id="${id}" x1="${numAttr(def.x1)}" y1="${numAttr(def.y1)}" x2="${numAttr(def.x2)}" y2="${numAttr(def.y2)}">${stops}</linearGradient>`;
}

// src/pptx/render/stroke-outline.ts
var DEFAULT_OPEN_PRESET_STROKE_WIDTH = 2;
function isPatternPaint(paint) {
  return paint?.kind === "pattern";
}
function outlinePathData(clipPath, width, height) {
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    return void 0;
  }
  const rect = `M 0 0 L ${width} 0 L ${width} ${height} L 0 ${height} Z`;
  if (!clipPath) {
    return rect;
  }
  const asPath = /^path\('(.*)'\)$/su.exec(clipPath.trim());
  if (asPath) {
    return asPath[1];
  }
  const asPolygon = /^polygon\((.*)\)$/su.exec(clipPath.trim());
  if (asPolygon) {
    const points = asPolygon[1].split(",").map((pair) => pair.trim().split(/\s+/u)).filter((parts) => parts.length === 2).map(([rawX, rawY]) => {
      const toPx = (token, extent) => token.endsWith("%") ? Number.parseFloat(token) / 100 * extent : Number.parseFloat(token);
      return [toPx(rawX, width), toPx(rawY, height)];
    }).filter(([x, y]) => Number.isFinite(x) && Number.isFinite(y));
    if (points.length < 3) {
      return rect;
    }
    const [first, ...rest] = points;
    return `M ${first[0]} ${first[1]} ${rest.map(([x, y]) => `L ${x} ${y}`).join(" ")} Z`;
  }
  return rect;
}
var WEDGE_CALLOUT_PRESET_NAMES = /* @__PURE__ */ new Set([
  "wedgerectcallout",
  "wedgeroundrectcallout",
  "wedgeellipsecallout"
]);
function isWedgeCalloutPresetShape(shapeType) {
  return typeof shapeType === "string" && WEDGE_CALLOUT_PRESET_NAMES.has(shapeType.toLowerCase());
}
function clipPathPolygonPoints(clipPath, width, height) {
  const asPolygon = /^polygon\((.*)\)$/su.exec(clipPath.trim());
  if (!asPolygon) {
    return [];
  }
  const toPx = (token, extent) => token.endsWith("%") ? Number.parseFloat(token) / 100 * extent : Number.parseFloat(token);
  return asPolygon[1].split(",").map((pair) => pair.trim().split(/\s+/u)).filter((parts) => parts.length === 2).map(([rawX, rawY]) => [toPx(rawX, width), toPx(rawY, height)]).filter(([x, y]) => Number.isFinite(x) && Number.isFinite(y));
}
function getPresetShapeVectorGeometry(shapeType, width, height, adjustments) {
  const normalizedWidth = Math.max(Number.isFinite(width) ? width : 0, 1);
  const normalizedHeight = Math.max(Number.isFinite(height) ? height : 0, 1);
  const clipPath = getResolvedShapeClipPathFor(
    shapeType,
    normalizedWidth,
    normalizedHeight,
    adjustments
  );
  const d = outlinePathData(clipPath, normalizedWidth, normalizedHeight);
  if (!d) {
    return void 0;
  }
  let minX = 0;
  let minY = 0;
  let maxX = normalizedWidth;
  let maxY = normalizedHeight;
  for (const [x, y] of clipPath ? clipPathPolygonPoints(clipPath, normalizedWidth, normalizedHeight) : []) {
    minX = Math.min(minX, x);
    minY = Math.min(minY, y);
    maxX = Math.max(maxX, x);
    maxY = Math.max(maxY, y);
  }
  return {
    d,
    minX,
    minY,
    maxX,
    maxY,
    viewWidth: Math.max(maxX - minX, 1),
    viewHeight: Math.max(maxY - minY, 1)
  };
}
function outlineStrands(compoundLine, strokeWidth) {
  const offsets = drawingml.getCompoundLineOffsets(compoundLine, strokeWidth);
  if (offsets.length <= 1) {
    return [{ strokeWidth, cssStrokeWidth: chunkFI2ATACZ_cjs.screenStrokeWidth(strokeWidth), offset: 0 }];
  }
  const widths = drawingml.getCompoundLineWidths(compoundLine, strokeWidth);
  return offsets.map((offset, idx) => {
    const width = widths[idx] ?? strokeWidth;
    return { strokeWidth: width, cssStrokeWidth: chunkFI2ATACZ_cjs.screenBorderWidth(width), offset };
  });
}
function needsCenteredStrokeOverlay(element, style, declaredWidth) {
  if (!style || declaredWidth <= 0 || element.type === "connector" || !hasStrokePaint(style)) {
    return false;
  }
  const shapeType = pptx.getShapeType(element.shapeType);
  if (shapeType === "line") {
    return false;
  }
  return style.lineAlignment !== "in";
}
function clipEdgeBleed(element, d, style) {
  if ((style?.strokeOpacity ?? 1) < 1 || element.type === "picture" || element.type === "image" || isArrowedCustomPath(element) || // A silhouette shape keeps no clip on its container (its fill is the SVG
  // overlay's), so there is no cut to cover; and the filter shadows the painted
  // alpha, which the hairline would thicken (a hollow triangle's shadow read
  // 25 % darker than PowerPoint's).
  usesSilhouetteEffects(element)) {
    return void 0;
  }
  const width = straddlingStrokeWidth(element);
  const shapeType = pptx.getShapeType(element.shapeType);
  if (width <= 0 || shapeType === "roundRect" || shapeType === "ellipse" || isIdentityRectClip(element) || getResolvedShapeClipPath(element) === void 0) {
    return void 0;
  }
  const edge = outerStrokeEdgePath(d, width, outlineStrokeJoin(element));
  return edge ? {
    d: edge,
    strokeWidth: 1,
    cssStrokeWidth: `max(1px, calc(2 * var(${chunkFI2ATACZ_cjs.DEVICE_PX_VAR}, 0px)))`,
    offset: 0
  } : void 0;
}
function insetLineOnClippedShape(element, style, declaredWidth) {
  if (!style || style.lineAlignment !== "in" || declaredWidth <= 0 || element.type === "connector" || element.type === "picture" || element.type === "image" || !hasStrokePaint(style)) {
    return false;
  }
  const shapeType = pptx.getShapeType(element.shapeType);
  if (shapeType === "line" || shapeType === "roundRect" || shapeType === "ellipse") {
    return false;
  }
  return !isIdentityRectClip(element) && getResolvedShapeClipPath(element) !== void 0;
}
function straddlingStrokeWidth(element) {
  if (!pptx.hasShapeProperties(element)) {
    return 0;
  }
  const style = element.shapeStyle;
  const width = Math.max(0, style?.strokeWidth ?? 0);
  if (!needsCenteredStrokeOverlay(element, style, width)) {
    return 0;
  }
  const dash = normalizeStrokeDashType(style?.strokeDash);
  return !dash || dash === "solid" ? width : 0;
}
function outlineStrokeJoin(element) {
  const style = pptx.hasShapeProperties(element) ? element.shapeStyle : void 0;
  const join = style?.lineJoin === "bevel" ? "bevel" : style?.lineJoin === "miter" ? "miter" : "round";
  return { join, miterLimit: strokeMiterLimit(style) ?? 4 };
}
function snapTransform(element, isOpenPreset, strokeWidth) {
  if (element.rotation) {
    return void 0;
  }
  const place = snapPlacement(element);
  if (!place) {
    return void 0;
  }
  const shapeType = pptx.getShapeType(element.shapeType);
  if (isOpenPreset) {
    if (shapeType !== "line") {
      return void 0;
    }
    const axis = element.height === 0 ? "h" : element.width === 0 ? "v" : void 0;
    return axis ? chunkFI2ATACZ_cjs.snappedStrokeTransform(
      axis,
      place.x,
      place.y,
      strokeWidth,
      void 0,
      place.exact,
      drawingml.isDashedStroke(pptx.hasShapeProperties(element) ? element.shapeStyle?.strokeDash : void 0)
    ) : void 0;
  }
  return shapeType === "rect" ? chunkFI2ATACZ_cjs.snappedStrokeTransform(
    "box",
    place.x,
    place.y,
    strokeWidth,
    { width: element.width, height: element.height },
    place.exact
  ) : void 0;
}
function buildStrokeOutline(element) {
  if (!pptx.hasShapeProperties(element)) {
    return void 0;
  }
  const style = element.shapeStyle;
  const declaredWidth = Math.max(0, style?.strokeWidth ?? 0);
  const openPresetD = strokeOnlyPresetPathData(element);
  if (!openPresetD && (!style || declaredWidth <= 0)) {
    return void 0;
  }
  const paint = style && declaredWidth > 0 ? buildSvgStrokeGradientDef(style, element.id) ?? buildSvgStrokePatternDef(style, element.id) : void 0;
  const splitD = !openPresetD && declaredWidth > 0 ? splitStrokePresetPathData(element) : void 0;
  const ownPathD = openPresetD ?? splitD;
  const insetOnClip = !ownPathD && insetLineOnClippedShape(element, style, declaredWidth);
  const centeredFlatStroke = !paint && !ownPathD && (isArrowedCustomPath(element) || needsCenteredStrokeOverlay(element, style, declaredWidth));
  if (!paint && !ownPathD && !centeredFlatStroke && !insetOnClip) {
    return void 0;
  }
  const d = ownPathD ?? outlinePathData(getResolvedShapeClipPath(element), element.width, element.height);
  if (!d) {
    return void 0;
  }
  const lineWidth = declaredWidth > 0 ? declaredWidth : DEFAULT_OPEN_PRESET_STROKE_WIDTH;
  const strokeWidth = insetOnClip ? lineWidth * 2 : lineWidth;
  const stroke = paint ? svgGradientFillRef(paint) : color.colorWithOpacity(style?.strokeColor ?? DEFAULT_STROKE_COLOR, style?.strokeOpacity);
  const strands = traceCompoundStrands(
    outlineStrands(style?.compoundLine, strokeWidth),
    d,
    outlineStrokeJoin(element)
  );
  const bleed = !ownPathD ? clipEdgeBleed(element, d, style) : void 0;
  const snap = paint || strands.length !== 1 ? void 0 : snapTransform(element, !!openPresetD, strokeWidth);
  const snapped = snap ? strands.map((strand) => ({ ...strand, cssTransform: snap })) : strands;
  const dashStartD = !ownPathD && drawingml.isDashedStroke(style?.strokeDash) ? dashStartPathData(d, element.shapeType) : d;
  const markers = buildCustomPathMarkers(element, stroke);
  const dashedD = ownPathD && !markers && drawingml.isDashedStroke(style?.strokeDash) ? squareCapDashedPathData(
    dashStartD,
    Math.max(lineWidth, 1),
    style?.strokeDash,
    style?.lineCap,
    style?.customDashSegments
  ) : dashStartD;
  return {
    markers,
    d: dashedD,
    paint,
    stroke,
    strokeWidth,
    strands: bleed ? [...snapped, bleed] : snapped,
    dashArray: getSvgStrokeDasharray(
      normalizeStrokeDashType(style?.strokeDash),
      Math.max(lineWidth, 1),
      style?.customDashSegments,
      style?.lineCap
    ),
    lineCap: svgLineCap(style?.lineCap, drawingml.isDashedStroke(style?.strokeDash)),
    lineJoin: outlineStrokeJoin(element).join
  };
}
function strokeOutlineViewBox(element) {
  const width = Math.max(element.width, 0);
  const height = Math.max(element.height, 0);
  if (width < 1 || height < 1) {
    return void 0;
  }
  return `0 0 ${width} ${height}`;
}
function suppressesCssBorder(element) {
  return buildStrokeOutline(element) !== void 0;
}

// src/pptx/render/stroke-clip-outset.ts
var SVG_DEFAULT_JOIN = { join: "miter", miterLimit: 4 };
var ROUND_JOIN_STEPS2 = 16;
var CURVE_STEPS = 16;
function flattenArc(from, rx, ry, rotationDeg, largeArc, sweep, to) {
  if (rx === 0 || ry === 0 || from[0] === to[0] && from[1] === to[1]) {
    return [to];
  }
  const phi = rotationDeg * Math.PI / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);
  const dx = (from[0] - to[0]) / 2;
  const dy = (from[1] - to[1]) / 2;
  const x1 = cosPhi * dx + sinPhi * dy;
  const y1 = -sinPhi * dx + cosPhi * dy;
  let radiusX = Math.abs(rx);
  let radiusY = Math.abs(ry);
  const lambda = x1 * x1 / (radiusX * radiusX) + y1 * y1 / (radiusY * radiusY);
  if (lambda > 1) {
    const scale = Math.sqrt(lambda);
    radiusX *= scale;
    radiusY *= scale;
  }
  const numerator = radiusX * radiusX * radiusY * radiusY - radiusX * radiusX * y1 * y1 - radiusY * radiusY * x1 * x1;
  const denominator = radiusX * radiusX * y1 * y1 + radiusY * radiusY * x1 * x1;
  const coefficient = (largeArc === sweep ? -1 : 1) * Math.sqrt(Math.max(0, numerator / denominator));
  const cxp = coefficient * radiusX * y1 / radiusY;
  const cyp = -coefficient * radiusY * x1 / radiusX;
  const cx = cosPhi * cxp - sinPhi * cyp + (from[0] + to[0]) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (from[1] + to[1]) / 2;
  const angle = (ux, uy, vx, vy) => {
    const sign = ux * vy - uy * vx < 0 ? -1 : 1;
    const dot = (ux * vx + uy * vy) / (Math.hypot(ux, uy) * Math.hypot(vx, vy));
    return sign * Math.acos(Math.max(-1, Math.min(1, dot)));
  };
  const theta1 = angle(1, 0, (x1 - cxp) / radiusX, (y1 - cyp) / radiusY);
  let delta = angle(
    (x1 - cxp) / radiusX,
    (y1 - cyp) / radiusY,
    (-x1 - cxp) / radiusX,
    (-y1 - cyp) / radiusY
  );
  if (!sweep && delta > 0) {
    delta -= 2 * Math.PI;
  } else if (sweep && delta < 0) {
    delta += 2 * Math.PI;
  }
  const out = [];
  for (let step = 1; step <= CURVE_STEPS; step++) {
    const t = theta1 + delta * step / CURVE_STEPS;
    const px2 = radiusX * Math.cos(t);
    const py = radiusY * Math.sin(t);
    out.push([cosPhi * px2 - sinPhi * py + cx, sinPhi * px2 + cosPhi * py + cy]);
  }
  return out;
}
function flattenPath(d) {
  const tokens = pathDataTokens(d);
  if (!tokens) {
    return void 0;
  }
  const subpaths = [];
  let current = [];
  let pos = [0, 0];
  let start = [0, 0];
  let i = 0;
  let command = "";
  const num3 = () => Number.parseFloat(tokens[i++] ?? "NaN");
  while (i < tokens.length) {
    const token = tokens[i];
    if (/^[A-Za-z]$/u.test(token)) {
      command = token;
      i++;
      if (command === "Z" || command === "z") {
        if (current.length > 1) {
          subpaths.push(current);
        }
        current = [];
        pos = start;
        continue;
      }
    } else if (command === "M") {
      command = "L";
    }
    switch (command) {
      case "M":
        if (current.length > 1) {
          subpaths.push(current);
        }
        pos = [num3(), num3()];
        start = pos;
        current = [pos];
        break;
      case "L":
        pos = [num3(), num3()];
        current.push(pos);
        break;
      case "H":
        pos = [num3(), pos[1]];
        current.push(pos);
        break;
      case "V":
        pos = [pos[0], num3()];
        current.push(pos);
        break;
      case "C": {
        const p1 = [num3(), num3()];
        const p2 = [num3(), num3()];
        const p3 = [num3(), num3()];
        for (let step = 1; step <= CURVE_STEPS; step++) {
          const t = step / CURVE_STEPS;
          const u = 1 - t;
          current.push([
            u * u * u * pos[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t * t * t * p3[0],
            u * u * u * pos[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t * t * t * p3[1]
          ]);
        }
        pos = p3;
        break;
      }
      case "Q": {
        const p1 = [num3(), num3()];
        const p2 = [num3(), num3()];
        for (let step = 1; step <= CURVE_STEPS; step++) {
          const t = step / CURVE_STEPS;
          const u = 1 - t;
          current.push([
            u * u * pos[0] + 2 * u * t * p1[0] + t * t * p2[0],
            u * u * pos[1] + 2 * u * t * p1[1] + t * t * p2[1]
          ]);
        }
        pos = p2;
        break;
      }
      case "A": {
        const rx = num3();
        const ry = num3();
        const rotation = num3();
        const largeArc = num3() !== 0;
        const sweep = num3() !== 0;
        const to = [num3(), num3()];
        current.push(...flattenArc(pos, rx, ry, rotation, largeArc, sweep, to));
        pos = to;
        break;
      }
      default:
        return void 0;
    }
  }
  if (current.length > 1) {
    subpaths.push(current);
  }
  return subpaths.every((sub) => sub.every(([x, y]) => Number.isFinite(x) && Number.isFinite(y))) ? subpaths : void 0;
}
var fmt4 = (n) => String(Math.round(n * 1e3) / 1e3);
function outsetClipPathForStroke(clipPath, strokeWidth, width, height, join = SVG_DEFAULT_JOIN) {
  if (!(strokeWidth > 0)) {
    return clipPath;
  }
  const d = outlinePathData(clipPath, width, height);
  const subpaths = d ? flattenPath(d) : void 0;
  if (!d || !subpaths || subpaths.length === 0) {
    return clipPath;
  }
  const half = strokeWidth / 2;
  const signedArea2 = (pts) => {
    let area = 0;
    for (let k = 0; k < pts.length; k++) {
      const a = pts[k];
      const b = pts[(k + 1) % pts.length];
      area += a[0] * b[1] - b[0] * a[1];
    }
    return area;
  };
  const reference = Math.sign(signedArea2(subpaths[0])) || 1;
  const quads = [];
  const push = (poly) => {
    const wound = Math.sign(signedArea2(poly)) === reference ? poly : [...poly].reverse();
    quads.push(`M ${wound.map(([x, y]) => `${fmt4(x)} ${fmt4(y)}`).join(" L ")} Z`);
  };
  for (const sub of subpaths) {
    const pts = sub;
    let last = [0, 0];
    const normals = pts.map((a, k) => {
      const b = pts[(k + 1) % pts.length];
      const len = Math.hypot(b[0] - a[0], b[1] - a[1]);
      if (len >= 1e-6) {
        last = [-(b[1] - a[1]) / len, (b[0] - a[0]) / len];
      }
      return last;
    });
    for (let k = 0; k < pts.length; k++) {
      const a = pts[k];
      const b = pts[(k + 1) % pts.length];
      const [nx, ny] = normals[k];
      push([
        [a[0] + nx * half, a[1] + ny * half],
        [b[0] + nx * half, b[1] + ny * half],
        [b[0] - nx * half, b[1] - ny * half],
        [a[0] - nx * half, a[1] - ny * half]
      ]);
      push(joinPiece(b, normals[k], normals[(k + 1) % pts.length]));
    }
  }
  function joinPiece(v, n1, n2) {
    if (join.join === "round") {
      const r = half / Math.cos(Math.PI / ROUND_JOIN_STEPS2);
      return Array.from({ length: ROUND_JOIN_STEPS2 }, (_, i) => {
        const t = 2 * Math.PI * i / ROUND_JOIN_STEPS2;
        return [v[0] + r * Math.cos(t), v[1] + r * Math.sin(t)];
      });
    }
    const turn = n1[0] * n2[1] - n1[1] * n2[0];
    if (Math.abs(turn) < 1e-9) {
      return [v, v, v, v];
    }
    const side = turn > 0 ? -1 : 1;
    const p1 = [v[0] + side * n1[0] * half, v[1] + side * n1[1] * half];
    const p2 = [v[0] + side * n2[0] * half, v[1] + side * n2[1] * half];
    const cosHalf = Math.sqrt(Math.max(0, (1 + n1[0] * n2[0] + n1[1] * n2[1]) / 2));
    if (join.join === "miter" && cosHalf > 0 && 1 / cosHalf <= join.miterLimit) {
      const bx = n1[0] + n2[0];
      const by = n1[1] + n2[1];
      const blen = Math.hypot(bx, by);
      const reach = half / cosHalf / blen;
      return [v, p1, [v[0] + side * bx * reach, v[1] + side * by * reach], p2];
    }
    return [v, p1, p2, p2];
  }
  return `path('${d} ${quads.join(" ")}')`;
}

// src/pptx/render/shape-geometry-base.ts
var CYLINDER_RADIUS = "48% / 12%";
var MIN_ROUND_RECT_RADIUS_PX = 0.01;
function resolveBaseShapeGeometry(element) {
  const shapeType = pptx.getShapeType(element.shapeType);
  if (element.type === "connector" || shapeType === "connector") {
    return { kind: "bare" };
  }
  if (isStrokeOnlyPresetElement(element) || isArrowedCustomPath(element)) {
    return { kind: "strokeOnly" };
  }
  if (shapeType === "roundRect" && pptx.hasShapeProperties(element)) {
    const radiusPx = pptx.getRoundRectRadiusPx(element);
    return radiusPx > MIN_ROUND_RECT_RADIUS_PX ? { kind: "borderRadius", radius: `${radiusPx}px` } : { kind: "none" };
  }
  if (shapeType === "ellipse") {
    return { kind: "borderRadius", radius: "50%" };
  }
  const clipPath = isIdentityRectClip(element) ? void 0 : getResolvedShapeClipPath(element);
  if (clipPath) {
    const stroke = straddlingStrokeWidth(element);
    return {
      kind: "clipPath",
      clipPath: stroke > 0 ? outsetClipPathForStroke(
        clipPath,
        stroke,
        element.width,
        element.height,
        outlineStrokeJoin(element)
      ) : clipPath
    };
  }
  if (shapeType === "line") {
    const authored = element.shapeStyle?.strokeWidth;
    return { kind: "lineEdge", strokeWidth: Math.max(Math.max(0, authored ?? 0), 2) };
  }
  if (shapeType === "cylinder") {
    return { kind: "borderRadius", radius: CYLINDER_RADIUS };
  }
  return { kind: "none" };
}

// src/pptx/render/silhouette-morph-registry.ts
var entries = /* @__PURE__ */ new Map();
function registerSilhouetteMorph(elementId, own, out, size) {
  entries.set(elementId, { params: own, ...size, own: JSON.stringify(own), out });
}
function silhouetteMorphEntry(elementId) {
  return entries.get(elementId);
}
function silhouetteMorphFor(elementId, own) {
  const entry = entries.get(elementId);
  return entry && entry.own === JSON.stringify(own) ? entry.out : void 0;
}

// src/pptx/render/silhouette-effects.ts
var DEFAULT_SHADOW = "#000000";
var DEFAULT_GLOW = "#ffff00";
var GLOW_RING_STEPS = 24;
var GLOW_INNER_RING_STEPS = 12;
function unit(value) {
  return Math.min(1, Math.max(0, value));
}
function hex(value, fallback) {
  if (!value || value === "transparent") {
    return fallback;
  }
  const candidate = value.startsWith("#") ? value : `#${value}`;
  return /^#[0-9A-Fa-f]{6}$/u.test(candidate) ? candidate : fallback;
}
function finite2(value) {
  return typeof value === "number" && Number.isFinite(value);
}
function getSilhouetteFilterId(elementId) {
  return `shape-fx-${svgIdToken(elementId)}`;
}
function resolveOuterShadowLayers(style, rotation) {
  const layers = [];
  if (style.shadows && style.shadows.length > 0) {
    for (const shadow of style.shadows) {
      if (!shadow.color || shadow.color === "transparent") {
        continue;
      }
      const angle = (shadow.angle ?? 0) * Math.PI / 180;
      const distance = shadow.distance ?? 0;
      layers.push({
        offsetX: Math.cos(angle) * distance,
        offsetY: Math.sin(angle) * distance,
        blur: Math.max(0, shadow.blur ?? 6),
        color: hex(shadow.color, DEFAULT_SHADOW),
        opacity: unit(shadow.opacity ?? 0.35)
      });
    }
    return layers;
  }
  if (!style.shadowColor || style.shadowColor === "transparent") {
    return layers;
  }
  const ooxml = style.outerShadowXml !== void 0;
  let offsetX;
  let offsetY;
  if (finite2(style.shadowAngle) && finite2(style.shadowDistance)) {
    const angle = style.shadowRotateWithShape === false && typeof rotation === "number" ? style.shadowAngle - rotation : style.shadowAngle;
    offsetX = Math.cos(angle * Math.PI / 180) * style.shadowDistance;
    offsetY = Math.sin(angle * Math.PI / 180) * style.shadowDistance;
  } else {
    offsetX = finite2(style.shadowOffsetX) ? style.shadowOffsetX : ooxml ? 0 : 4;
    offsetY = finite2(style.shadowOffsetY) ? style.shadowOffsetY : ooxml ? 0 : 4;
  }
  const rawBlur = finite2(style.shadowBlur) ? Math.max(0, style.shadowBlur) : ooxml ? 0 : 6;
  layers.push({
    offsetX,
    offsetY,
    blur: ooxml ? shadowBlurToCss(rawBlur) : rawBlur,
    color: hex(style.shadowColor, DEFAULT_SHADOW),
    opacity: finite2(style.shadowOpacity) ? unit(style.shadowOpacity) : ooxml ? 1 : 0.35
  });
  return layers;
}
function resolveGlow(style) {
  if (!style.glowColor || style.glowColor === "transparent" || !style.glowRadius) {
    return void 0;
  }
  if (!(style.glowRadius > 0)) {
    return void 0;
  }
  const { spread, blur } = glowCssLengths(style.glowRadius);
  return {
    spread,
    blur,
    color: hex(style.glowColor, DEFAULT_GLOW),
    opacity: finite2(style.glowOpacity) ? unit(style.glowOpacity) : 0.75
  };
}
function resolveInnerShadow(style) {
  if (!style.innerShadowColor || style.innerShadowColor === "transparent") {
    return void 0;
  }
  return {
    offsetX: finite2(style.innerShadowOffsetX) ? style.innerShadowOffsetX : 0,
    offsetY: finite2(style.innerShadowOffsetY) ? style.innerShadowOffsetY : 0,
    blur: shadowBlurToCss(finite2(style.innerShadowBlur) ? Math.max(0, style.innerShadowBlur) : 6),
    color: hex(style.innerShadowColor, DEFAULT_SHADOW),
    opacity: finite2(style.innerShadowOpacity) ? unit(style.innerShadowOpacity) : 0.5
  };
}
function paintsNoFill(style) {
  return !style || !style.fillColor || style.fillColor === "transparent" || style.fillMode === "none";
}
function overlayCanPaintFill(style) {
  const mode = style?.fillMode;
  return mode === void 0 || mode === "solid" || mode === "none";
}
function isLayerFillMode(style) {
  const mode = style?.fillMode;
  return mode === "gradient" || mode === "pattern" || mode === "image";
}
function getSilhouetteEffectParams(element) {
  if (element.type !== "shape" || !pptx.hasShapeProperties(element)) {
    return void 0;
  }
  const style = element.shapeStyle;
  if (!style) {
    return void 0;
  }
  const shadows = resolveOuterShadowLayers(style, element.rotation);
  const glow = resolveGlow(style);
  const innerShadow = resolveInnerShadow(style);
  if (shadows.length === 0 && !glow && !innerShadow) {
    return void 0;
  }
  if (style.lineShadowColor || style.lineGlowColor || style.shape3d || style.scene3d) {
    return void 0;
  }
  const layerFill = isLayerFillMode(style);
  if (!layerFill && !overlayCanPaintFill(style)) {
    return void 0;
  }
  const geometry = resolveBaseShapeGeometry(element);
  if (layerFill && geometry.kind !== "clipPath") {
    return void 0;
  }
  if (geometry.kind === "bare" || geometry.kind === "strokeOnly" || geometry.kind === "lineEdge") {
    return void 0;
  }
  const translucent = typeof style.fillOpacity === "number" && style.fillOpacity < 0.999;
  if (geometry.kind !== "clipPath" && !paintsNoFill(style) && !translucent) {
    return void 0;
  }
  if (geometry.kind === "clipPath" && !layerFill && !paintsNoFill(style) && !getSubpathGeometry(element, true)) {
    return void 0;
  }
  const inner = innerShadow && geometry.kind === "clipPath" && !paintsNoFill(style) ? innerShadow : void 0;
  if (shadows.length === 0 && !glow && !inner) {
    return void 0;
  }
  return { shadows, ...glow ? { glow } : {}, ...inner ? { inner } : {} };
}
function px(value) {
  return String(Math.round(value * 100) / 100);
}
function scaledAlpha(input, result, opacity) {
  return `<feComponentTransfer in="${input}" result="${result}"><feFuncA type="linear" slope="${px(opacity)}"/></feComponentTransfer>`;
}
var MORPH_PROGRESS_VAR = "--pptx-morph-p";
function flood(color, result, opacity, side) {
  if (!side) {
    return `<feFlood flood-color="${color}" result="${result}"/>`;
  }
  const k = side === "out" ? `(1 - var(${MORPH_PROGRESS_VAR}, 1))` : `var(${MORPH_PROGRESS_VAR}, 1)`;
  return `<feFlood flood-color="${color}" flood-opacity="${side === "out" ? 0 : px(opacity)}" style="flood-opacity:calc(${px(opacity)} * ${k})" result="${result}"/>`;
}
function alpha(input, result, opacity, side) {
  return side ? { markup: "", mask: input } : { markup: scaledAlpha(input, result, opacity), mask: result };
}
function glowMarkup(glow, tag, side) {
  const parts = [];
  const names = [];
  const ring = (radius, steps, ringTag) => {
    for (let i = 0; i < steps; i++) {
      const angle = 2 * Math.PI * i / steps;
      const name = `${tag}${ringTag}${i}`;
      names.push(name);
      parts.push(
        `<feOffset in="SourceAlpha" dx="${px(Math.cos(angle) * radius)}" dy="${px(Math.sin(angle) * radius)}" result="${name}"/>`
      );
    }
  };
  if (glow.spread > 0.01) {
    ring(glow.spread, GLOW_RING_STEPS, "gr");
    ring(glow.spread / 2, GLOW_INNER_RING_STEPS, "gi");
  }
  const merge = [
    ...names.map((n) => `<feMergeNode in="${n}"/>`),
    '<feMergeNode in="SourceAlpha"/>'
  ];
  parts.push(`<feMerge result="${tag}glowGrown">${merge.join("")}</feMerge>`);
  parts.push(
    `<feGaussianBlur in="${tag}glowGrown" stdDeviation="${px(glow.blur / 2)}" result="${tag}glowBlur"/>`
  );
  const scaled = alpha(`${tag}glowBlur`, `${tag}glowMask`, glow.opacity, side);
  parts.push(
    scaled.markup,
    flood(glow.color, `${tag}glowColor`, glow.opacity, side),
    `<feComposite in="${tag}glowColor" in2="${scaled.mask}" operator="in" result="${tag}glowLayer"/>`
  );
  return parts.join("");
}
function effectReach(params) {
  let reach = 0;
  for (const s of params.shadows) {
    reach = Math.max(reach, Math.hypot(s.offsetX, s.offsetY) + 1.5 * s.blur);
  }
  if (params.glow) {
    reach = Math.max(reach, params.glow.spread + 1.5 * params.glow.blur);
  }
  if (params.inner) {
    reach = Math.max(
      reach,
      Math.hypot(params.inner.offsetX, params.inner.offsetY) + 1.5 * params.inner.blur
    );
  }
  return reach;
}
function effectLayers(params, tag, side) {
  const out = { parts: [], glow: [], shadows: [], inner: [] };
  if (params.glow) {
    out.parts.push(glowMarkup(params.glow, tag, side));
    out.glow.push(`${tag}glowLayer`);
  }
  params.shadows.forEach((s, i) => {
    const name = `${tag}shadow${i}`;
    const scaled = alpha(`${name}Off`, `${name}Mask`, s.opacity, side);
    out.parts.push(
      `<feGaussianBlur in="SourceAlpha" stdDeviation="${px(s.blur / 2)}" result="${name}Blur"/>`,
      `<feOffset in="${name}Blur" dx="${px(s.offsetX)}" dy="${px(s.offsetY)}" result="${name}Off"/>`,
      scaled.markup,
      flood(s.color, `${name}Color`, s.opacity, side),
      `<feComposite in="${name}Color" in2="${scaled.mask}" operator="in" result="${name}"/>`
    );
    out.shadows.push(name);
  });
  if (params.inner) {
    const i = params.inner;
    const name = `${tag}inner`;
    const scaled = alpha(`${name}Blur`, `${name}Mask`, i.opacity, side);
    out.parts.push(
      `<feComponentTransfer in="SourceAlpha" result="${name}Inv"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>`,
      `<feOffset in="${name}Inv" dx="${px(-i.offsetX)}" dy="${px(-i.offsetY)}" result="${name}Off"/>`,
      `<feGaussianBlur in="${name}Off" stdDeviation="${px(i.blur / 2)}" result="${name}Blur"/>`,
      scaled.markup,
      flood(i.color, `${name}Flood`, i.opacity, side),
      `<feComposite in="${name}Flood" in2="${scaled.mask}" operator="in" result="${name}Color"/>`,
      `<feComposite in="${name}Color" in2="SourceAlpha" operator="in" result="${name}Layer"/>`
    );
    out.inner.push(`${name}Layer`);
  }
  return out;
}
function pairLayers(a, b, tag, parts) {
  const names = [];
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    const x = a[i];
    const y = b[i];
    if (x && y) {
      parts.push(
        `<feComposite in="${x}" in2="${y}" operator="arithmetic" k1="0" k2="1" k3="1" k4="0" result="${tag}${i}"/>`
      );
      names.push(`${tag}${i}`);
    } else {
      names.push(x ?? y);
    }
  }
  return names;
}
function buildSilhouetteFilterMarkup(filterId, width, height, params, outgoing) {
  const pad = Math.ceil(Math.max(effectReach(params), outgoing ? effectReach(outgoing) : 0)) + 4;
  const parts = [
    `<filter id="${escapeSvgAttr(filterId)}" filterUnits="userSpaceOnUse" x="${-pad}" y="${-pad}" width="${px(Math.max(width, 1) + 2 * pad)}" height="${px(Math.max(height, 1) + 2 * pad)}" color-interpolation-filters="sRGB">`
  ];
  const into = effectLayers(params, "", outgoing ? "in" : void 0);
  parts.push(...into.parts);
  let { glow, shadows, inner } = into;
  if (outgoing) {
    const out = effectLayers(outgoing, "o", "out");
    parts.push(...out.parts);
    glow = pairLayers(out.glow, into.glow, "sumglow", parts);
    shadows = pairLayers(out.shadows, into.shadows, "sumshadow", parts);
    inner = pairLayers(out.inner, into.inner, "suminner", parts);
  }
  const stack = [...glow, ...[...shadows].reverse()];
  parts.push(
    `<feMerge>${[...stack, "SourceGraphic", ...inner].map((n) => `<feMergeNode in="${n}"/>`).join("")}</feMerge>`,
    "</filter>"
  );
  return parts.join("");
}
function getSilhouetteEffects(element) {
  const params = getSilhouetteEffectParams(element);
  if (!params) {
    return void 0;
  }
  const filterId = getSilhouetteFilterId(element.id);
  return {
    filterId,
    cssReference: `url(#${filterId})`,
    filterMarkup: buildSilhouetteFilterMarkup(
      filterId,
      element.width,
      element.height,
      params,
      silhouetteMorphFor(element.id, params)
    ),
    paintsInnerShadow: params.inner !== void 0
  };
}
function silhouetteFillsOverlay(element) {
  if (!usesSilhouetteEffects(element) || !pptx.hasShapeProperties(element)) {
    return false;
  }
  return resolveBaseShapeGeometry(element).kind === "clipPath" && !paintsNoFill(element.shapeStyle) && !isLayerFillMode(element.shapeStyle);
}
function silhouetteFillsLayer(element) {
  return pptx.hasShapeProperties(element) && isLayerFillMode(element.shapeStyle) && usesSilhouetteEffects(element);
}
function usesSilhouetteEffects(element) {
  return getSilhouetteEffectParams(element) !== void 0;
}

// src/pptx/render/visual-effects.ts
var DEFAULT_SHADOW_COLOR = "#000000";
var DEFAULT_GLOW_COLOR = "#ffff00";
function clampUnitInterval3(value) {
  return Math.min(1, Math.max(0, value));
}
function normalizeHexColor3(value, fallback) {
  if (!value || value === "transparent") {
    return fallback;
  }
  const candidate = value.startsWith("#") ? value : `#${value}`;
  return /^#[0-9A-Fa-f]{6}$/u.test(candidate) ? candidate : fallback;
}
function hexToRgbChannels2(color) {
  const normalized = color.replace("#", "");
  if (!/^[0-9a-fA-F]{6}$/u.test(normalized)) {
    return null;
  }
  return {
    r: Number.parseInt(normalized.slice(0, 2), 16),
    g: Number.parseInt(normalized.slice(2, 4), 16),
    b: Number.parseInt(normalized.slice(4, 6), 16)
  };
}
function colorWithOpacity3(color, opacity) {
  if (opacity === void 0) {
    return color;
  }
  const rgb = hexToRgbChannels2(color);
  if (!rgb) {
    return color;
  }
  return `rgba(${rgb.r}, ${rgb.g}, ${rgb.b}, ${clampUnitInterval3(opacity)})`;
}
function getOuterShadowCss(style, context) {
  if (!style?.shadowColor || style.shadowColor === "transparent") {
    return void 0;
  }
  const usesOoxmlDefaults = style.outerShadowXml !== void 0;
  let offsetX;
  let offsetY;
  if (typeof style.shadowAngle === "number" && typeof style.shadowDistance === "number") {
    const angle = style.shadowRotateWithShape === false && typeof context?.rotation === "number" ? style.shadowAngle - context.rotation : style.shadowAngle;
    const angleRad = angle * Math.PI / 180;
    offsetX = Math.cos(angleRad) * style.shadowDistance;
    offsetY = Math.sin(angleRad) * style.shadowDistance;
  } else {
    offsetX = typeof style.shadowOffsetX === "number" && Number.isFinite(style.shadowOffsetX) ? style.shadowOffsetX : usesOoxmlDefaults ? 0 : 4;
    offsetY = typeof style.shadowOffsetY === "number" && Number.isFinite(style.shadowOffsetY) ? style.shadowOffsetY : usesOoxmlDefaults ? 0 : 4;
  }
  const rawBlur = typeof style.shadowBlur === "number" && Number.isFinite(style.shadowBlur) ? Math.max(0, style.shadowBlur) : usesOoxmlDefaults ? 0 : 6;
  const blur = usesOoxmlDefaults ? shadowBlurToCss(rawBlur) : rawBlur;
  const opacity = typeof style.shadowOpacity === "number" && Number.isFinite(style.shadowOpacity) ? clampUnitInterval3(style.shadowOpacity) : usesOoxmlDefaults ? 1 : 0.35;
  const spread = getShadowScaleSpread(style.shadowScaleX, style.shadowScaleY, blur);
  const color = colorWithOpacity3(
    normalizeHexColor3(style.shadowColor, DEFAULT_SHADOW_COLOR),
    opacity
  );
  const geometry = `${Math.round(offsetX)}px ${Math.round(offsetY)}px ${Math.round(blur)}px`;
  return spread === 0 ? `${geometry} ${color}` : `${geometry} ${spread}px ${color}`;
}
function getCompositeOuterShadowFilterCss(style, context) {
  if (!style) {
    return void 0;
  }
  const usesOoxmlDefaults = style.outerShadowXml !== void 0;
  const shadows = style.shadows && style.shadows.length > 0 ? style.shadows : style.shadowColor && style.shadowColor !== "transparent" ? [
    {
      angle: style.shadowAngle,
      distance: style.shadowDistance,
      offsetX: style.shadowOffsetX,
      offsetY: style.shadowOffsetY,
      blur: style.shadowBlur,
      color: style.shadowColor,
      opacity: style.shadowOpacity
    }
  ] : [];
  const parts = [];
  for (const shadow of shadows) {
    if (!shadow.color || shadow.color === "transparent") {
      continue;
    }
    let offsetX;
    let offsetY;
    if (typeof shadow.angle === "number" && typeof shadow.distance === "number") {
      const angle = style.shadowRotateWithShape === false && typeof context?.rotation === "number" ? shadow.angle - context.rotation : shadow.angle;
      const angleRad = angle * Math.PI / 180;
      offsetX = Math.cos(angleRad) * shadow.distance;
      offsetY = Math.sin(angleRad) * shadow.distance;
    } else {
      offsetX = typeof shadow.offsetX === "number" && Number.isFinite(shadow.offsetX) ? shadow.offsetX : usesOoxmlDefaults ? 0 : 4;
      offsetY = typeof shadow.offsetY === "number" && Number.isFinite(shadow.offsetY) ? shadow.offsetY : usesOoxmlDefaults ? 0 : 4;
    }
    const rawBlur = typeof shadow.blur === "number" && Number.isFinite(shadow.blur) ? Math.max(0, shadow.blur) : usesOoxmlDefaults ? 0 : 6;
    const blur = usesOoxmlDefaults ? shadowBlurToCss(rawBlur) : rawBlur;
    const opacity = typeof shadow.opacity === "number" && Number.isFinite(shadow.opacity) ? clampUnitInterval3(shadow.opacity) : usesOoxmlDefaults ? 1 : 0.35;
    const color = colorWithOpacity3(normalizeHexColor3(shadow.color, DEFAULT_SHADOW_COLOR), opacity);
    parts.push(
      `drop-shadow(${Math.round(offsetX)}px ${Math.round(offsetY)}px ${Math.round(blur)}px ${color})`
    );
  }
  return parts.length > 0 ? parts.join(" ") : void 0;
}
function getShadowScaleSpread(scaleX, scaleY, blur) {
  const sx = typeof scaleX === "number" && Number.isFinite(scaleX) ? scaleX / 1e5 : 1;
  const sy = typeof scaleY === "number" && Number.isFinite(scaleY) ? scaleY / 1e5 : 1;
  const avgScale = (sx + sy) / 2;
  if (avgScale === 1) {
    return 0;
  }
  const base = Math.max(blur, 4);
  return Math.round(base * (avgScale - 1));
}
function getInnerShadowCss(style) {
  if (!style?.innerShadowColor || style.innerShadowColor === "transparent") {
    return void 0;
  }
  const offsetX = typeof style.innerShadowOffsetX === "number" && Number.isFinite(style.innerShadowOffsetX) ? style.innerShadowOffsetX : 0;
  const offsetY = typeof style.innerShadowOffsetY === "number" && Number.isFinite(style.innerShadowOffsetY) ? style.innerShadowOffsetY : 0;
  const blur = typeof style.innerShadowBlur === "number" && Number.isFinite(style.innerShadowBlur) ? Math.max(0, style.innerShadowBlur) : 6;
  const opacity = typeof style.innerShadowOpacity === "number" && Number.isFinite(style.innerShadowOpacity) ? clampUnitInterval3(style.innerShadowOpacity) : 0.5;
  return `inset ${Math.round(-offsetX) + 0}px ${Math.round(-offsetY) + 0}px ${Math.round(shadowBlurToCss(blur))}px ${colorWithOpacity3(
    normalizeHexColor3(style.innerShadowColor, DEFAULT_SHADOW_COLOR),
    opacity
  )}`;
}
function getMultiLayerShadowCss(style) {
  if (!style?.shadows || style.shadows.length === 0) {
    return void 0;
  }
  const parts = [];
  for (const shadow of style.shadows) {
    if (!shadow.color || shadow.color === "transparent") {
      continue;
    }
    const angleRad = (shadow.angle ?? 0) * Math.PI / 180;
    const dist = shadow.distance ?? 0;
    const offsetX = Math.round(Math.cos(angleRad) * dist);
    const offsetY = Math.round(Math.sin(angleRad) * dist);
    const blur = Math.round(Math.max(0, shadow.blur ?? 6));
    const opacity = clampUnitInterval3(shadow.opacity ?? 0.35);
    const color = colorWithOpacity3(normalizeHexColor3(shadow.color, DEFAULT_SHADOW_COLOR), opacity);
    parts.push(`${offsetX}px ${offsetY}px ${blur}px ${color}`);
  }
  return parts.length > 0 ? parts.join(", ") : void 0;
}
function getGlowBoxShadowCss(color, radius, opacity) {
  if (!color || color === "transparent" || !radius || radius <= 0) {
    return void 0;
  }
  const baseOpacity = typeof opacity === "number" ? clampUnitInterval3(opacity) : 0.75;
  const normalizedColor = normalizeHexColor3(color, DEFAULT_GLOW_COLOR);
  const { spread, blur } = glowCssLengths(radius);
  const glowColor = colorWithOpacity3(normalizedColor, baseOpacity);
  return `0 0 ${Math.round(blur * 10) / 10}px ${Math.round(spread * 10) / 10}px ${glowColor}`;
}
function getBoxShadowCss(style, options = {}, context) {
  if (!style) {
    return void 0;
  }
  const parts = [];
  const multiLayer = options.includeOuter === false ? void 0 : getMultiLayerShadowCss(style);
  if (multiLayer) {
    parts.push(multiLayer);
  } else if (options.includeOuter !== false) {
    const outer = getOuterShadowCss(style, context);
    if (outer) {
      parts.push(outer);
    }
  }
  const inner = options.includeInner === false ? void 0 : getInnerShadowCss(style);
  if (inner) {
    parts.push(inner);
  }
  if (options.includeGlow !== false) {
    const glow = getGlowBoxShadowCss(style.glowColor, style.glowRadius, style.glowOpacity);
    if (glow) {
      parts.push(glow);
    }
  }
  return parts.length > 0 ? parts.join(", ") : void 0;
}
var buildShadowCssFromShapeStyle = getOuterShadowCss;
var buildInnerShadowCssFromShapeStyle = getInnerShadowCss;
var buildMultiLayerShadowCss = getMultiLayerShadowCss;
var buildGlowBoxShadow = getGlowBoxShadowCss;
function getLineShadowParams(style) {
  if (!style?.lineShadowColor || style.lineShadowColor === "transparent") {
    return void 0;
  }
  return {
    offsetX: typeof style.lineShadowOffsetX === "number" ? style.lineShadowOffsetX : 2,
    offsetY: typeof style.lineShadowOffsetY === "number" ? style.lineShadowOffsetY : 2,
    blur: typeof style.lineShadowBlur === "number" ? Math.max(0, style.lineShadowBlur) : 4,
    color: normalizeHexColor3(style.lineShadowColor, DEFAULT_SHADOW_COLOR),
    opacity: typeof style.lineShadowOpacity === "number" ? clampUnitInterval3(style.lineShadowOpacity) : 0.35
  };
}
function getLineShadowCss(style) {
  const p = getLineShadowParams(style);
  if (!p) {
    return void 0;
  }
  return `${Math.round(p.offsetX)}px ${Math.round(p.offsetY)}px ${Math.round(
    p.blur
  )}px ${colorWithOpacity3(p.color, p.opacity)}`;
}
function getLineGlowFilterCss(style) {
  if (!style?.lineGlowColor || style.lineGlowColor === "transparent" || !style.lineGlowRadius) {
    return void 0;
  }
  const glowOpacity = typeof style.lineGlowOpacity === "number" ? style.lineGlowOpacity : 0.75;
  const glowRad = Math.round(Math.max(0, style.lineGlowRadius));
  const glowCol = colorWithOpacity3(
    normalizeHexColor3(style.lineGlowColor, DEFAULT_GLOW_COLOR),
    glowOpacity
  );
  return `drop-shadow(0 0 ${glowRad}px ${glowCol})`;
}
var buildLineShadowCss = getLineShadowCss;
var buildLineGlowFilter = getLineGlowFilterCss;
function getEffectDagCssFilter(style, elementId) {
  if (!style) {
    return void 0;
  }
  const filters = [];
  if (style.dagGrayscale) {
    filters.push("grayscale(1)");
  }
  if (typeof style.dagBiLevel === "number") {
    const thresh = Math.max(0, Math.min(100, style.dagBiLevel));
    filters.push(thresh > 50 ? "contrast(1000)" : "contrast(0.01)");
  }
  if (typeof style.dagLumBrightness === "number" || typeof style.dagLumContrast === "number") {
    const bright = style.dagLumBrightness ?? 0;
    const contrast = style.dagLumContrast ?? 0;
    if (bright !== 0) {
      filters.push(`brightness(${1 + bright / 100})`);
    }
    if (contrast !== 0) {
      filters.push(`contrast(${1 + contrast / 100})`);
    }
  }
  if (typeof style.dagHslHue === "number" && style.dagHslHue !== 0) {
    filters.push(`hue-rotate(${style.dagHslHue}deg)`);
  }
  if (typeof style.dagHslSaturation === "number" && style.dagHslSaturation !== 100) {
    filters.push(`saturate(${style.dagHslSaturation / 100})`);
  }
  if (typeof style.dagHslLuminance === "number" && style.dagHslLuminance !== 0) {
    filters.push(`brightness(${1 + style.dagHslLuminance / 100})`);
  }
  if (typeof style.dagAlphaModFix === "number") {
    const alpha2 = clampUnitInterval3(style.dagAlphaModFix / 100);
    filters.push(`opacity(${alpha2})`);
  }
  if (typeof style.dagTintHue === "number" || typeof style.dagTintAmount === "number") {
    const hue = style.dagTintHue ?? 0;
    const amt = Math.max(0, Math.min(100, style.dagTintAmount ?? 50));
    filters.push(`sepia(${amt / 100}) hue-rotate(${hue}deg)`);
  }
  if (style.dagDuotone && elementId) {
    filters.push(`url(#${getDuotoneFilterId(elementId)})`);
  }
  return filters.length > 0 ? filters.join(" ") : void 0;
}
var getEffectDagFilter = getEffectDagCssFilter;
function hasEffectDagProperties(style) {
  if (!style) {
    return false;
  }
  return Boolean(
    style.dagGrayscale || typeof style.dagBiLevel === "number" || typeof style.dagLumBrightness === "number" || typeof style.dagLumContrast === "number" || typeof style.dagHslHue === "number" || typeof style.dagHslSaturation === "number" || typeof style.dagHslLuminance === "number" || typeof style.dagAlphaModFix === "number" || typeof style.dagTintHue === "number" || typeof style.dagTintAmount === "number" || style.dagDuotone || style.dagFillOverlayBlend || style.dagFillOverlayColor
  );
}
function getEffectFilterCss(style, elementId, options = {}) {
  if (!style) {
    return void 0;
  }
  const parts = [];
  if (options.glow !== false && style.glowColor && style.glowColor !== "transparent" && style.glowRadius) {
    const glowOpacity = typeof style.glowOpacity === "number" ? style.glowOpacity : 0.75;
    const glowCol = colorWithOpacity3(
      normalizeHexColor3(style.glowColor, DEFAULT_GLOW_COLOR),
      glowOpacity
    );
    for (const blur of glowFilterLengths(style.glowRadius)) {
      parts.push(`drop-shadow(0 0 ${blur}px ${glowCol})`);
    }
  }
  if (typeof style.softEdgeRadius === "number" && style.softEdgeRadius > 0) {
    if (elementId) {
      parts.push(`url(#${getSoftEdgeFilterId(elementId)})`);
    } else {
      parts.push(`blur(${Math.min(2, Math.round(style.softEdgeRadius))}px)`);
    }
  }
  if (typeof style.blurRadius === "number" && style.blurRadius > 0) {
    parts.push(`blur(${Math.round(style.blurRadius)}px)`);
  }
  const dagFilter = getEffectDagCssFilter(style, elementId);
  if (dagFilter) {
    parts.push(dagFilter);
  }
  return parts.length > 0 ? parts.join(" ") : void 0;
}
function getEffectDagOpacity(style) {
  if (!style || typeof style.dagAlphaModFix !== "number") {
    return void 0;
  }
  return clampUnitInterval3(style.dagAlphaModFix / 100);
}
function getEffectDagBlendMode(blend) {
  switch (blend) {
    case "mult":
      return "multiply";
    case "screen":
      return "screen";
    case "darken":
      return "darken";
    case "lighten":
      return "lighten";
    default:
      return void 0;
  }
}
function getEffectDagFillOverlay(style) {
  if (!style?.dagFillOverlayColor || style.dagFillOverlayColor === "transparent") {
    return void 0;
  }
  const blendMode = getEffectDagBlendMode(style.dagFillOverlayBlend) ?? "normal";
  const color = colorWithOpacity3(
    normalizeHexColor3(style.dagFillOverlayColor, DEFAULT_SHADOW_COLOR),
    style.dagFillOverlayOpacity
  );
  return { color, blendMode };
}
function getShapeFillOverlay(style) {
  if (!style?.shapeFillOverlayColor || style.shapeFillOverlayColor === "transparent") {
    return void 0;
  }
  const blendMode = getEffectDagBlendMode(style.shapeFillOverlayBlend) ?? "normal";
  const color = colorWithOpacity3(
    normalizeHexColor3(style.shapeFillOverlayColor, DEFAULT_SHADOW_COLOR),
    style.shapeFillOverlayOpacity
  );
  return { color, blendMode };
}
function getDuotoneFilterId(elementId) {
  return `dag-duotone-${svgIdToken(elementId)}`;
}
function getDuotoneSvgFilter(style, elementId) {
  if (!style?.dagDuotone) {
    return void 0;
  }
  const id = getDuotoneFilterId(elementId);
  const c1 = color.hexToRgbUnit(style.dagDuotone.color1);
  const c2 = color.hexToRgbUnit(style.dagDuotone.color2);
  const grayscaleMatrix = [
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0,
    0,
    0,
    1,
    0
  ].join(" ");
  const slopeR = c2.r - c1.r;
  const slopeG = c2.g - c1.g;
  const slopeB = c2.b - c1.b;
  const filterMarkup = [
    `<filter id="${escapeSvgAttr(id)}" color-interpolation-filters="sRGB">`,
    `<feColorMatrix type="matrix" values="${grayscaleMatrix}"/>`,
    `<feComponentTransfer>`,
    `<feFuncR type="linear" slope="${slopeR}" intercept="${c1.r}"/>`,
    `<feFuncG type="linear" slope="${slopeG}" intercept="${c1.g}"/>`,
    `<feFuncB type="linear" slope="${slopeB}" intercept="${c1.b}"/>`,
    `</feComponentTransfer>`,
    `</filter>`
  ].join("");
  return { id, cssReference: `url(#${id})`, filterMarkup };
}
function getSoftEdgeFilterId(elementId) {
  return `soft-edge-${svgIdToken(elementId)}`;
}
var SOFT_EDGE_ERODE_FACTOR = 0.9;
var SOFT_EDGE_BLUR_FACTOR = 0.3;
function getSoftEdgeSvgFilter(style, elementId) {
  if (!style || typeof style.softEdgeRadius !== "number" || style.softEdgeRadius <= 0) {
    return void 0;
  }
  const id = getSoftEdgeFilterId(elementId);
  const radius = style.softEdgeRadius;
  const erode = (radius * SOFT_EDGE_ERODE_FACTOR).toFixed(2);
  const blur = (radius * SOFT_EDGE_BLUR_FACTOR).toFixed(2);
  const filterMarkup = [
    `<filter id="${escapeSvgAttr(id)}" x="-20%" y="-20%" width="140%" height="140%" color-interpolation-filters="sRGB">`,
    `<feMorphology in="SourceAlpha" operator="erode" radius="${erode}" result="softEdgeEroded"/>`,
    `<feGaussianBlur in="softEdgeEroded" stdDeviation="${blur}" result="softEdgeAlpha"/>`,
    `<feComposite in="SourceGraphic" in2="softEdgeAlpha" operator="in"/>`,
    `</filter>`
  ].join("");
  return { id, cssReference: `url(#${id})`, filterMarkup };
}
function getShapeEffectFilterDefs(element) {
  const softEdge = getSoftEdgeSvgFilter(getEffectStyleSource(element), element.id);
  const silhouette = getSilhouetteEffects(element);
  if (!softEdge && !silhouette) {
    return void 0;
  }
  const base = softEdge ?? {
    id: silhouette?.filterId ?? "",
    cssReference: silhouette?.cssReference ?? "",
    filterMarkup: ""
  };
  return {
    ...base,
    filterMarkup: `${softEdge?.filterMarkup ?? ""}${silhouette?.filterMarkup ?? ""}`
  };
}
function getDuotoneSvgFilterMarkup(filterId, color1, color2) {
  const c1 = color.hexToRgbUnit(color1);
  const c2 = color.hexToRgbUnit(color2);
  const grayscaleMatrix = [
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0,
    0,
    0,
    1,
    0
  ].join(" ");
  const slopeR = c2.r - c1.r;
  const slopeG = c2.g - c1.g;
  const slopeB = c2.b - c1.b;
  return [
    `<svg width="0" height="0" style="position:absolute;overflow:hidden" aria-hidden="true">`,
    `<defs>`,
    `<filter id="${escapeSvgAttr(filterId)}" color-interpolation-filters="sRGB">`,
    `<feColorMatrix type="matrix" values="${grayscaleMatrix}"/>`,
    `<feComponentTransfer>`,
    `<feFuncR type="linear" slope="${slopeR}" intercept="${c1.r}"/>`,
    `<feFuncG type="linear" slope="${slopeG}" intercept="${c1.g}"/>`,
    `<feFuncB type="linear" slope="${slopeB}" intercept="${c1.b}"/>`,
    `</feComponentTransfer>`,
    `</filter>`,
    `</defs>`,
    `</svg>`
  ].join("");
}
function getEffectStyleSource(element) {
  if ("shapeStyle" in element) {
    return element.shapeStyle;
  }
  if (element.type === "chart") {
    return chartAreaEffectStyle(element.chartData);
  }
  return element.type === "group" ? element.groupEffectStyle : void 0;
}
function getComputedEffectStyle(element, options = {}) {
  const style = getEffectStyleSource(element);
  const result = {};
  if (!style) {
    return result;
  }
  const paintsLineEffectsItself = element.type === "connector" || pptx.getShapeType("shapeType" in element ? element.shapeType : void 0) === "connector";
  const shadowsCompositePixels = element.type === "group" || element.type === "text" || element.type === "image" || element.type === "picture";
  const compositeShadow = shadowsCompositePixels ? getCompositeOuterShadowFilterCss(style, { rotation: element.rotation }) : void 0;
  const silhouette = shadowsCompositePixels ? void 0 : getSilhouetteEffects(element);
  const boxShadow = shadowsCompositePixels ? void 0 : getBoxShadowCss(
    style,
    {
      includeGlow: silhouette ? false : options.includeGlowBoxShadow,
      includeOuter: !silhouette,
      includeInner: !silhouette?.paintsInnerShadow
    },
    { rotation: element.rotation }
  );
  const lineShadow = paintsLineEffectsItself ? void 0 : getLineShadowCss(style);
  const shadowParts = [boxShadow, lineShadow].filter(
    (part) => part !== void 0 && part !== ""
  );
  if (shadowParts.length > 0) {
    result.boxShadow = shadowParts.join(", ");
  }
  const glowInBoxShadow = !shadowsCompositePixels && (options.includeGlowBoxShadow !== false || silhouette !== void 0);
  const filter = getEffectFilterCss(style, element.id, { glow: !glowInBoxShadow });
  const lineGlow = paintsLineEffectsItself ? void 0 : getLineGlowFilterCss(style);
  const filterParts = [silhouette?.cssReference, compositeShadow, filter, lineGlow].filter(
    (part) => part !== void 0 && part !== ""
  );
  if (filterParts.length > 0) {
    result.filter = filterParts.join(" ");
  }
  const reflection = getReflectionWrapperStyle(style, element.height);
  if (reflection) {
    result.reflection = reflection;
  }
  const opacity = getEffectDagOpacity(style);
  if (opacity !== void 0) {
    result.opacity = opacity;
  }
  const overlay = getEffectDagFillOverlay(style) ?? getShapeFillOverlay(style);
  if (overlay) {
    result.fillOverlay = overlay;
  } else {
    const blend = getEffectDagBlendMode(style.dagFillOverlayBlend);
    if (blend) {
      result.mixBlendMode = blend;
    }
  }
  if (style.blurGrow && typeof style.blurRadius === "number" && style.blurRadius > 0) {
    result.overflowVisible = true;
  }
  return result;
}
function hasImageEffects(element) {
  return pptx.isImageLikeElement(element) && Boolean(element.imageEffects);
}

Object.defineProperty(exports, "capCompensatedDashArray", {
  enumerable: true,
  get: function () { return drawingml.capCompensatedDashArray; }
});
Object.defineProperty(exports, "dashPatternUnits", {
  enumerable: true,
  get: function () { return drawingml.dashPatternUnits; }
});
Object.defineProperty(exports, "dashPenWidth", {
  enumerable: true,
  get: function () { return drawingml.dashPenWidth; }
});
Object.defineProperty(exports, "getCompoundLineOffsets", {
  enumerable: true,
  get: function () { return drawingml.getCompoundLineOffsets; }
});
Object.defineProperty(exports, "getCompoundLineWidths", {
  enumerable: true,
  get: function () { return drawingml.getCompoundLineWidths; }
});
Object.defineProperty(exports, "getPatternTile", {
  enumerable: true,
  get: function () { return drawingml.getPatternTile; }
});
Object.defineProperty(exports, "isDashedStroke", {
  enumerable: true,
  get: function () { return drawingml.isDashedStroke; }
});
Object.defineProperty(exports, "clampUnitInterval", {
  enumerable: true,
  get: function () { return color.clampUnitInterval; }
});
Object.defineProperty(exports, "colorWithOpacity", {
  enumerable: true,
  get: function () { return color.colorWithOpacity; }
});
Object.defineProperty(exports, "hexToRgbChannels", {
  enumerable: true,
  get: function () { return color.hexToRgbChannels; }
});
Object.defineProperty(exports, "hexToRgbUnit", {
  enumerable: true,
  get: function () { return color.hexToRgbUnit; }
});
Object.defineProperty(exports, "normalizeHexColor", {
  enumerable: true,
  get: function () { return color.normalizeHexColor; }
});
Object.defineProperty(exports, "buildRectPathGradientExactSvg", {
  enumerable: true,
  get: function () { return diagram.buildRectPathGradientExactSvg; }
});
Object.defineProperty(exports, "buildRectPathGradientImage", {
  enumerable: true,
  get: function () { return diagram.buildRectPathGradientImage; }
});
Object.defineProperty(exports, "buildRectPathGradientSvg", {
  enumerable: true,
  get: function () { return diagram.buildRectPathGradientSvg; }
});
exports.DEFAULT_BODY_INSET_LR_PX = DEFAULT_BODY_INSET_LR_PX;
exports.DEFAULT_BODY_INSET_TB_PX = DEFAULT_BODY_INSET_TB_PX;
exports.DEFAULT_CANVAS_HEIGHT = DEFAULT_CANVAS_HEIGHT;
exports.DEFAULT_CANVAS_WIDTH = DEFAULT_CANVAS_WIDTH;
exports.DEFAULT_FILL_COLOR = DEFAULT_FILL_COLOR;
exports.DEFAULT_FONT_FAMILY = DEFAULT_FONT_FAMILY;
exports.DEFAULT_STROKE_COLOR = DEFAULT_STROKE_COLOR;
exports.DEFAULT_TEXT_COLOR = DEFAULT_TEXT_COLOR;
exports.DEFAULT_TEXT_FONT_SIZE = DEFAULT_TEXT_FONT_SIZE;
exports.HYPERLINK_COLOR = HYPERLINK_COLOR;
exports.MORPH_PROGRESS_VAR = MORPH_PROGRESS_VAR;
exports.OOXML_PATTERN_PRESETS = OOXML_PATTERN_PRESETS;
exports.RENDER_CACHE_MAX_BYTES = RENDER_CACHE_MAX_BYTES;
exports.SLIDE_BACKGROUND_VARIABLES = SLIDE_BACKGROUND_VARIABLES;
exports.TEXT_ORIENTATION_IDENTITY = TEXT_ORIENTATION_IDENTITY;
exports.TEXT_SHADOW_BLUR_TO_CSS = TEXT_SHADOW_BLUR_TO_CSS;
exports._resetNativeImageSizeCacheForTests = _resetNativeImageSizeCacheForTests;
exports.adjustFillForMode = adjustFillForMode;
exports.buildCirclePathGradient = buildCirclePathGradient;
exports.buildCssGradientFromShapeStyle = buildCssGradientFromShapeStyle;
exports.buildCustomGeometryClipPath = buildCustomGeometryClipPath;
exports.buildCustomPathMarkers = buildCustomPathMarkers;
exports.buildGlowBoxShadow = buildGlowBoxShadow;
exports.buildGradientCss = buildGradientCss;
exports.buildInnerShadowCssFromShapeStyle = buildInnerShadowCssFromShapeStyle;
exports.buildLineGlowFilter = buildLineGlowFilter;
exports.buildLineShadowCss = buildLineShadowCss;
exports.buildMirrorTiledBackground = buildMirrorTiledBackground;
exports.buildMultiLayerShadowCss = buildMultiLayerShadowCss;
exports.buildPatternFill = buildPatternFill;
exports.buildPatternFillCss = buildPatternFillCss;
exports.buildRectPathGradient = buildRectPathGradient;
exports.buildReflectedGradientStops = buildReflectedGradientStops;
exports.buildShadowCssFromShapeStyle = buildShadowCssFromShapeStyle;
exports.buildShapePathGradient = buildShapePathGradient;
exports.buildSilhouetteFilterMarkup = buildSilhouetteFilterMarkup;
exports.buildStrokeOutline = buildStrokeOutline;
exports.buildSubpathFillOverlay = buildSubpathFillOverlay;
exports.buildSubpathPaints = buildSubpathPaints;
exports.buildSvgGradientDef = buildSvgGradientDef;
exports.buildSvgStrokeGradientDef = buildSvgStrokeGradientDef;
exports.buildSvgStrokePatternDef = buildSvgStrokePatternDef;
exports.clampCropValue = clampCropValue;
exports.clearNativeImageSizeCache = clearNativeImageSizeCache;
exports.compoundStrandPath = compoundStrandPath;
exports.computeGradientCenter = computeGradientCenter;
exports.connectorKind = connectorKind;
exports.connectorNeedsPath = connectorNeedsPath;
exports.connectorStrandScreenWidth = connectorStrandScreenWidth;
exports.convertOoxmlAngleToCss = convertOoxmlAngleToCss;
exports.createArrayBufferCopy = createArrayBufferCopy;
exports.dashStartPathData = dashStartPathData;
exports.escapeSvgAttr = escapeSvgAttr;
exports.flattenPath = flattenPath;
exports.getBoxShadowCss = getBoxShadowCss;
exports.getCachedNativeImageSize = getCachedNativeImageSize;
exports.getCompositeOuterShadowFilterCss = getCompositeOuterShadowFilterCss;
exports.getCompoundLineBorderWidth = getCompoundLineBorderWidth;
exports.getCompoundLineBoxShadow = getCompoundLineBoxShadow;
exports.getCompoundLineStyle = getCompoundLineStyle;
exports.getComputedEffectStyle = getComputedEffectStyle;
exports.getComputedFillStyle = getComputedFillStyle;
exports.getComputedStrokeStyle = getComputedStrokeStyle;
exports.getCssBorderDashStyle = getCssBorderDashStyle;
exports.getDuotoneFilterId = getDuotoneFilterId;
exports.getDuotoneSvgFilter = getDuotoneSvgFilter;
exports.getDuotoneSvgFilterMarkup = getDuotoneSvgFilterMarkup;
exports.getEffectDagBlendMode = getEffectDagBlendMode;
exports.getEffectDagCssFilter = getEffectDagCssFilter;
exports.getEffectDagFillOverlay = getEffectDagFillOverlay;
exports.getEffectDagFilter = getEffectDagFilter;
exports.getEffectDagOpacity = getEffectDagOpacity;
exports.getEffectFilterCss = getEffectFilterCss;
exports.getEffectStyleSource = getEffectStyleSource;
exports.getElementOrientationMatrix = getElementOrientationMatrix;
exports.getElementTransform = getElementTransform;
exports.getElementTransformWithoutRotation = getElementTransformWithoutRotation;
exports.getGlowBoxShadowCss = getGlowBoxShadowCss;
exports.getGradientTileFlipCss = getGradientTileFlipCss;
exports.getGradientTileRectCss = getGradientTileRectCss;
exports.getImageTilingStyle = getImageTilingStyle;
exports.getInnerShadowCss = getInnerShadowCss;
exports.getLineGlowFilterCss = getLineGlowFilterCss;
exports.getLineShadowCss = getLineShadowCss;
exports.getLineShadowParams = getLineShadowParams;
exports.getMultiLayerShadowCss = getMultiLayerShadowCss;
exports.getOuterShadowCss = getOuterShadowCss;
exports.getPatternSvg = getPatternSvg;
exports.getPictureTileCss = getPictureTileCss;
exports.getPresetShapeVectorGeometry = getPresetShapeVectorGeometry;
exports.getReflectionWrapperStyle = getReflectionWrapperStyle;
exports.getResolvedShapeClipPath = getResolvedShapeClipPath;
exports.getResolvedShapeClipPathFor = getResolvedShapeClipPathFor;
exports.getShapeEffectFilterDefs = getShapeEffectFilterDefs;
exports.getShapeFillOverlay = getShapeFillOverlay;
exports.getSilhouetteEffectParams = getSilhouetteEffectParams;
exports.getSilhouetteEffects = getSilhouetteEffects;
exports.getSilhouetteFilterId = getSilhouetteFilterId;
exports.getSoftEdgeFilterId = getSoftEdgeFilterId;
exports.getSoftEdgeSvgFilter = getSoftEdgeSvgFilter;
exports.getSplitStrokePresetPaths = getSplitStrokePresetPaths;
exports.getStrokeOnlyPresetPaths = getStrokeOnlyPresetPaths;
exports.getSvgStrokeDasharray = getSvgStrokeDasharray;
exports.getTextCompensationTransform = getTextCompensationTransform;
exports.getTextReflectionWrapperStyle = getTextReflectionWrapperStyle;
exports.glowFilterLengths = glowFilterLengths;
exports.hasEffectDagProperties = hasEffectDagProperties;
exports.hasImageEffects = hasImageEffects;
exports.hasStrokePaint = hasStrokePaint;
exports.hasTileMetadata = hasTileMetadata;
exports.isArrowedCustomPath = isArrowedCustomPath;
exports.isIdentityRectClip = isIdentityRectClip;
exports.isImageTiled = isImageTiled;
exports.isPatternPaint = isPatternPaint;
exports.isStrokeOnlyPresetElement = isStrokeOnlyPresetElement;
exports.isTextOrientationMatrix = isTextOrientationMatrix;
exports.isWedgeCalloutPresetShape = isWedgeCalloutPresetShape;
exports.markerPath = markerPath;
exports.multiplyTextOrientationMatrices = multiplyTextOrientationMatrices;
exports.normalizeArrow = normalizeArrow;
exports.normalizeStrokeDashType = normalizeStrokeDashType;
exports.outlinePathData = outlinePathData;
exports.outlineStrokeJoin = outlineStrokeJoin;
exports.outsetClipPathForStroke = outsetClipPathForStroke;
exports.paintedStrokeWidth = paintedStrokeWidth;
exports.paintsLiveSlideBackground = paintsLiveSlideBackground;
exports.parseDrawingPercent = parseDrawingPercent;
exports.pathDataTokens = pathDataTokens;
exports.probeNativeImageSize = probeNativeImageSize;
exports.registerGroupChildren = registerGroupChildren;
exports.registerSilhouetteMorph = registerSilhouetteMorph;
exports.resolveBaseShapeGeometry = resolveBaseShapeGeometry;
exports.resolveComputedFill = resolveComputedFill;
exports.resolveGlow = resolveGlow;
exports.resolveInnerShadow = resolveInnerShadow;
exports.resolveLiveCustomGeometryPath = resolveLiveCustomGeometryPath;
exports.resolveOuterShadowLayers = resolveOuterShadowLayers;
exports.sanitizeGradientStops = sanitizeGradientStops;
exports.setBoundedRenderCache = setBoundedRenderCache;
exports.silhouetteFillsLayer = silhouetteFillsLayer;
exports.silhouetteFillsOverlay = silhouetteFillsOverlay;
exports.silhouetteMorphEntry = silhouetteMorphEntry;
exports.slideBackgroundShapeFill = slideBackgroundShapeFill;
exports.slideBackgroundVariables = slideBackgroundVariables;
exports.snapPlacement = snapPlacement;
exports.splitStrokePresetPathData = splitStrokePresetPathData;
exports.squareCapDashedPathData = squareCapDashedPathData;
exports.straddlingStrokeWidth = straddlingStrokeWidth;
exports.stretchedBackgroundCombinedOutsets = stretchedBackgroundCombinedOutsets;
exports.stretchedBackgroundCrop = stretchedBackgroundCrop;
exports.stretchedBackgroundDestination = stretchedBackgroundDestination;
exports.stretchedBackgroundStyle = stretchedBackgroundStyle;
exports.stretchedDestinationStyle = stretchedDestinationStyle;
exports.strokeMiterLimit = strokeMiterLimit;
exports.strokeOnlyPresetPathData = strokeOnlyPresetPathData;
exports.strokeOutlineViewBox = strokeOutlineViewBox;
exports.suppressesCssBorder = suppressesCssBorder;
exports.suppressesCssFill = suppressesCssFill;
exports.svgGradientFillRef = svgGradientFillRef;
exports.svgGradientId = svgGradientId;
exports.svgGradientMarkup = svgGradientMarkup;
exports.svgIdToken = svgIdToken;
exports.svgLineCap = svgLineCap;
exports.toCssGradientStop = toCssGradientStop;
exports.usesSilhouetteEffects = usesSilhouetteEffects;
