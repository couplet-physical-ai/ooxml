'use strict';

var chunk23WEOWLT_cjs = require('./chunk-23WEOWLT.cjs');
var color = require('ooxml-core/color');

// src/pptx/render/background-shade-to-title.ts
var TITLE_PLACEHOLDER_TYPES = /* @__PURE__ */ new Set(["title", "ctrtitle"]);
function isTitlePlaceholder(element) {
  const type = element.placeholderType;
  return typeof type === "string" && TITLE_PLACEHOLDER_TYPES.has(type.trim().toLowerCase());
}
function resolveShadeToTitleRect(slide) {
  const title = (slide?.elements ?? []).find(isTitlePlaceholder);
  if (!title || !(title.width > 0) || !(title.height > 0)) {
    return void 0;
  }
  return { x: title.x, y: title.y, width: title.width, height: title.height };
}
function clampUnit(value) {
  return Math.min(1, Math.max(0, value));
}
function computeShadeToTitleFillToRect(title, slideWidthPx, slideHeightPx) {
  if (!(slideWidthPx > 0) || !(slideHeightPx > 0)) {
    return void 0;
  }
  return {
    l: clampUnit(title.x / slideWidthPx),
    t: clampUnit(title.y / slideHeightPx),
    r: clampUnit(1 - (title.x + title.width) / slideWidthPx),
    b: clampUnit(1 - (title.y + title.height) / slideHeightPx)
  };
}
var GRADIENT_STOP_TOKEN = /(rgba?\([^()]*\)|#[0-9a-fA-F]{3,8})\s+(-?[\d.]+)%/gu;
function toHexChannel(value) {
  return Math.min(255, Math.max(0, Math.round(value))).toString(16).padStart(2, "0");
}
function parseStopColor(token) {
  if (token.startsWith("#")) {
    const hex = token.slice(1);
    const expanded = hex.length === 3 ? `${hex[0]}${hex[0]}${hex[1]}${hex[1]}${hex[2]}${hex[2]}` : hex.slice(0, 6);
    return { color: `#${expanded.toLowerCase()}` };
  }
  const channels = (token.match(/[\d.]+/gu) ?? []).map(Number);
  const [r = 0, g = 0, b = 0, alpha] = channels;
  const color = `#${toHexChannel(r)}${toHexChannel(g)}${toHexChannel(b)}`;
  return typeof alpha === "number" && Number.isFinite(alpha) ? { color, opacity: alpha } : { color };
}
function parseGradientCssStops(css) {
  const stops = [];
  for (const match of css.matchAll(GRADIENT_STOP_TOKEN)) {
    const position = Number.parseFloat(match[2]);
    if (!Number.isFinite(position)) {
      continue;
    }
    stops.push({ position, ...parseStopColor(match[1]) });
  }
  return stops;
}
function resolveShadeToTitleBackgroundImage(slide, slideWidthPx, slideHeightPx) {
  if (!slide?.backgroundShadeToTitle || !slide.backgroundGradient) {
    return void 0;
  }
  if (!slideWidthPx || !slideHeightPx) {
    return void 0;
  }
  const titleRect = resolveShadeToTitleRect(slide);
  if (!titleRect) {
    return void 0;
  }
  const fillToRect = computeShadeToTitleFillToRect(titleRect, slideWidthPx, slideHeightPx);
  if (!fillToRect) {
    return void 0;
  }
  const stops = parseGradientCssStops(slide.backgroundGradient);
  if (stops.length === 0) {
    return void 0;
  }
  return chunk23WEOWLT_cjs.buildRectPathGradientImage(stops, void 0, fillToRect);
}

// src/pptx/render/slide-background.ts
var DEFAULT_SLIDE_BACKGROUND = "#ffffff";
function picturePaint(url, properties, baseColor) {
  const picture = `url(${url})`;
  const effects = properties?.imageEffects;
  const amount = effects?.alphaModFix;
  if (!effects || amount === void 0 || !Number.isFinite(amount) || amount < 0 || amount >= 100 || properties && chunk23WEOWLT_cjs.hasTileMetadata(properties) || effects.alphaInv || effects.alphaCeiling || effects.alphaFloor || effects.alphaMod || effects.alphaRepl !== void 0 || effects.alphaBiLevel !== void 0) {
    return picture;
  }
  if (amount === 0) return "none";
  const veil = color.colorWithOpacity(baseColor, (100 - amount) / 100);
  if (veil === baseColor) return picture;
  return `linear-gradient(${veil}, ${veil}), ${picture}`;
}
function getSlideBackgroundStyle(slide, slideSize) {
  const style = {};
  const crop = slide?.backgroundImage ? chunk23WEOWLT_cjs.stretchedBackgroundCrop(slide.backgroundImageProperties, slideSize) : void 0;
  const pattern = slide?.backgroundPattern;
  const solid = slide?.backgroundColor && slide.backgroundColor !== "transparent" ? slide.backgroundColor : void 0;
  const baseColor = pattern?.bgColor ?? solid ?? DEFAULT_SLIDE_BACKGROUND;
  style["background-color"] = baseColor;
  const destination = !crop && slide?.backgroundImage ? chunk23WEOWLT_cjs.stretchedBackgroundCombinedOutsets(slide.backgroundImageProperties) ?? chunk23WEOWLT_cjs.stretchedBackgroundDestination(slide.backgroundImageProperties, slideSize) : void 0;
  if (slide?.backgroundImage) {
    style["background-image"] = picturePaint(
      slide.backgroundImage,
      slide.backgroundImageProperties,
      baseColor
    );
    style["background-size"] = "100% 100%";
    style["background-repeat"] = "no-repeat";
    if (crop) Object.assign(style, chunk23WEOWLT_cjs.stretchedBackgroundStyle(crop, slideSize));
    else if (destination) Object.assign(style, chunk23WEOWLT_cjs.stretchedDestinationStyle(destination, slideSize));
  } else if (slide?.backgroundGradient) {
    const anchored = slide.backgroundShadeToTitle ? resolveShadeToTitleBackgroundImage(slide, slideSize?.widthPx, slideSize?.heightPx) : void 0;
    style["background-image"] = anchored ?? slide.backgroundGradient;
    if (anchored) {
      style["background-size"] = "100% 100%";
      style["background-repeat"] = "no-repeat";
    }
  } else if (pattern) {
    const svg = chunk23WEOWLT_cjs.getPatternSvg(
      pattern.preset,
      pattern.fgColor ?? solid ?? "#000000",
      pattern.bgColor ?? DEFAULT_SLIDE_BACKGROUND
    );
    if (svg) {
      style["background-image"] = `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
      style["background-repeat"] = "repeat";
    }
  }
  return { ...style, ...chunk23WEOWLT_cjs.slideBackgroundVariables(style, slideSize, crop, destination) };
}

// src/pptx/render/layout-preview.ts
var FALLBACK_SLIDE_WIDTH = 960;
var FALLBACK_SLIDE_HEIGHT = 540;
var FRAME_BORDER_PX = 1.5;
var FALLBACK_BACKGROUND = "#ffffff";
function buildLayoutPreviewGeometry(layout, boxWidth, boxHeight) {
  const surfaceWidth = positive(layout?.width, FALLBACK_SLIDE_WIDTH);
  const surfaceHeight = positive(layout?.height, FALLBACK_SLIDE_HEIGHT);
  const scale = Math.min(boxWidth / surfaceWidth, boxHeight / surfaceHeight);
  const backgroundColor = layout?.backgroundColor || FALLBACK_BACKGROUND;
  const slideBackground = {
    backgroundColor,
    backgroundImage: layout?.backgroundImage,
    backgroundImageProperties: layout?.backgroundImageProperties,
    backgroundGradient: layout?.backgroundGradient,
    backgroundPattern: layout?.backgroundPattern
  };
  return {
    boxWidth,
    boxHeight,
    surfaceWidth,
    surfaceHeight,
    scale,
    backgroundColor,
    slideBackground,
    background: getSlideBackgroundStyle(slideBackground),
    frameBorderWidth: scale > 0 ? FRAME_BORDER_PX / scale : FRAME_BORDER_PX,
    frames: buildLayoutPreviewFrames(layout?.placeholders)
  };
}
function buildLayoutPreviewFrames(placeholders) {
  const frames = [];
  placeholders?.forEach((placeholder, index) => {
    const { x, y, width, height } = placeholder;
    if (!isFiniteNumber(x) || !isFiniteNumber(y) || !isFiniteNumber(width) || !isFiniteNumber(height) || width <= 0 || height <= 0) {
      return;
    }
    frames.push({
      key: `${placeholder.type}-${placeholder.idx ?? index}`,
      type: placeholder.type,
      left: x,
      top: y,
      width,
      height
    });
  });
  return frames;
}
function positive(value, fallback) {
  return isFiniteNumber(value) && value > 0 ? value : fallback;
}
function isFiniteNumber(value) {
  return typeof value === "number" && Number.isFinite(value);
}

exports.DEFAULT_SLIDE_BACKGROUND = DEFAULT_SLIDE_BACKGROUND;
exports.buildLayoutPreviewFrames = buildLayoutPreviewFrames;
exports.buildLayoutPreviewGeometry = buildLayoutPreviewGeometry;
exports.computeShadeToTitleFillToRect = computeShadeToTitleFillToRect;
exports.getSlideBackgroundStyle = getSlideBackgroundStyle;
exports.parseGradientCssStops = parseGradientCssStops;
exports.resolveShadeToTitleBackgroundImage = resolveShadeToTitleBackgroundImage;
exports.resolveShadeToTitleRect = resolveShadeToTitleRect;
