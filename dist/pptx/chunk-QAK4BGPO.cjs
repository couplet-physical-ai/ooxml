'use strict';

var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
var chunkWB25PCHQ_cjs = require('./chunk-WB25PCHQ.cjs');
var chunkPBZWDEXQ_cjs = require('./chunk-PBZWDEXQ.cjs');
var pptx = require('ooxml-core/pptx');
var textRunsStylePatch = require('ooxml-core/pptx/editor/render/text-runs-style-patch');
var fontFamilyUpdate = require('ooxml-core/pptx/editor/render/font-family-update');
var textContentStyle = require('ooxml-core/pptx/editor/render/text-content-style');
var textStyleScope = require('ooxml-core/pptx/editor/render/text-style-scope');

// src/pptx/render/inspector/format-change.ts
var describedChanges = /* @__PURE__ */ new WeakMap();
function formatChangeOf(patch) {
  return describedChanges.get(patch);
}
function describeFormatPatch(patch, change) {
  describedChanges.set(patch, change);
  return patch;
}
function keepFormatChange(from, next) {
  const change = describedChanges.get(from);
  return change ? describeFormatPatch(next, change) : next;
}
var DEFAULT_STROKE_WIDTH = 1;
function canGroupSelection(canEdit, selectedCount, selectionGroupable = true) {
  return canEdit && selectedCount >= 2 && selectionGroupable;
}
function canUngroupSelection(canEdit, element) {
  return canEdit && element?.type === "group" && chunkPOUQZENC_cjs.canInteractWithElement(element, "group");
}
function canSetStrokeWidth(canEdit, element) {
  return canEdit && element !== null && pptx.hasShapeProperties(element);
}
function strokeWidthOf(element) {
  if (element === null || !pptx.hasShapeProperties(element)) {
    return DEFAULT_STROKE_WIDTH;
  }
  return element.shapeStyle?.strokeWidth ?? DEFAULT_STROKE_WIDTH;
}

// src/pptx/render/ribbon-home-commands.ts
function resetSlideLayoutPath(slide) {
  const path = slide?.layoutPath;
  return typeof path === "string" && path !== "" ? path : void 0;
}
function shapeFillChange(hex, ref) {
  return { fillColor: hex, fillColorRef: ref, fillMode: "solid" };
}
function shapeOutlineChange(hex, ref, current) {
  const change = { strokeColor: hex, strokeColorRef: ref };
  const lineShows = (current?.strokeWidth ?? 0) > 0;
  if (current && !lineShows) {
    change.strokeWidth = DEFAULT_STROKE_WIDTH;
    change.strokeFillMode = "solid";
  }
  return change;
}
var RIBBON_SHAPE_SWATCHES = [
  "#ffffff",
  "#000000",
  "#c00000",
  "#ff0000",
  "#ffc000",
  "#ffff00",
  "#92d050",
  "#00b050",
  "#00b0f0",
  "#0070c0",
  "#002060",
  "#7030a0"
];
function contentSegmentsInSelection(segments, selection) {
  if (!segments) {
    return [];
  }
  return segments.filter((segment, index) => {
    if (!textContentStyle.isContentSegment(segment)) {
      return false;
    }
    if (!selection) {
      return true;
    }
    if (index < selection.startSegIdx || index > selection.endSegIdx) {
      return false;
    }
    if (selection.startSegIdx === selection.endSegIdx && selection.startOffset === selection.endOffset) {
      return true;
    }
    const start = index === selection.startSegIdx ? selection.startOffset : 0;
    const end = index === selection.endSegIdx ? selection.endOffset : segment.text.length;
    return end > start;
  });
}
function flagState(values) {
  if (values.every((value) => value)) {
    return "on";
  }
  return values.some((value) => value) ? "mixed" : "off";
}
function getSelectionTextStyleFlags(segments, selection, elementTextStyle) {
  const runs = contentSegmentsInSelection(segments, selection);
  const flags = {};
  for (const flag of textContentStyle.TEXT_DECORATION_FLAGS) {
    const body = elementTextStyle?.[flag] ?? false;
    flags[flag] = runs.length === 0 ? flagState([body]) : flagState(runs.map((run) => run.style?.[flag] ?? body));
  }
  return flags;
}
function nextToggleValue(state) {
  return state !== "on";
}
function textStyleFlagsOf(element, selection = null, segments) {
  if (!element || !pptx.hasTextProperties(element)) {
    return { bold: "off", italic: "off", underline: "off", strikethrough: "off" };
  }
  return getSelectionTextStyleFlags(segments ?? element.textSegments, selection, element.textStyle);
}

// src/pptx/render/inspector-helpers.ts
var DEFAULT_FILL = "#ffffff";
var DEFAULT_STROKE = "#000000";
var DEFAULT_TEXT_COLOR = "#000000";
var DEFAULT_FONT_SIZE = 18;
function fillColorOf(el) {
  if (pptx.hasShapeProperties(el)) {
    return el.shapeStyle?.fillColor ?? DEFAULT_FILL;
  }
  return DEFAULT_FILL;
}
function strokeColorOf(el) {
  if (pptx.hasShapeProperties(el)) {
    return el.shapeStyle?.strokeColor ?? DEFAULT_STROKE;
  }
  return DEFAULT_STROKE;
}
function textColorOf(el) {
  if (pptx.hasTextProperties(el)) {
    return el.textStyle?.color ?? DEFAULT_TEXT_COLOR;
  }
  return DEFAULT_TEXT_COLOR;
}
function fontSizeOf(el, presentationDefault) {
  if (pptx.hasTextProperties(el) && el.textStyle?.fontSize !== void 0) {
    return chunkWB25PCHQ_cjs.textFontSizePxToPt(el.textStyle.fontSize);
  }
  const deckDefault = presentationDefault?.levelStyles?.[0]?.fontSize;
  return deckDefault === void 0 ? DEFAULT_FONT_SIZE : chunkWB25PCHQ_cjs.textFontSizePxToPt(deckDefault);
}
function isBold(el) {
  return textStyleFlagsOf(el).bold === "on";
}
function isItalic(el) {
  return textStyleFlagsOf(el).italic === "on";
}
function isUnderline(el) {
  return textStyleFlagsOf(el).underline === "on";
}
function shapeStylePatch(el, changes) {
  const base = pptx.hasShapeProperties(el) ? el.shapeStyle ?? {} : {};
  return {
    shapeStyle: {
      ...base,
      ...changes
    }
  };
}
function strokeColorChange(el, hex, ref) {
  return shapeOutlineChange(hex, ref, pptx.hasShapeProperties(el) ? el.shapeStyle ?? {} : {});
}
function strokeColorPatch(el, hex, ref) {
  return shapeStylePatch(el, strokeColorChange(el, hex, ref));
}
function textStylePatch(el, changes) {
  const base = pptx.hasTextProperties(el) ? el.textStyle ?? {} : {};
  const exclusive = textStyleScope.withExclusiveLineSpacing(changes);
  const paragraphs = textStyleScope.paragraphOverridePatch(el, exclusive);
  const segments = paragraphs.textSegments ?? (pptx.hasTextProperties(el) ? el.textSegments : void 0);
  const patch = {
    ...paragraphs,
    ...segments?.some((segment) => segment.paragraphInsertionStyle) ? {
      textSegments: segments.map(
        (segment) => chunkPBZWDEXQ_cjs.updateTextSegmentStyle(segment, exclusive, {
          updateBodyStyle: false,
          inherited: base
        })
      )
    } : {},
    textStyle: fontFamilyUpdate.mergeTextStyleUpdate(base, exclusive)
  };
  return describeFormatPatch(patch, { textStyle: changes });
}
function wholeTextStylePatch(el, updates) {
  const patch = textStylePatch(el, updates);
  const { run } = textStyleScope.splitTextStyleUpdate(updates);
  if (!pptx.hasTextProperties(el) || !el.textSegments || Object.keys(run).length === 0) {
    return patch;
  }
  const whole = {
    ...patch,
    textSegments: (patch.textSegments ?? el.textSegments).map((segment) => ({
      ...segment,
      style: fontFamilyUpdate.mergeTextStyleUpdate(segment.style, run, el.textStyle)
    }))
  };
  return describeFormatPatch(whole, { textStyle: updates });
}
function textRunsPatch(el, updates) {
  const patch = textStylePatch(el, updates);
  if (!pptx.hasTextProperties(el) || !el.textSegments) {
    return patch;
  }
  const runs = textRunsStylePatch.textRunsStylePatch(el, updates);
  const whole = { ...patch, textSegments: runs.textSegments };
  return describeFormatPatch(whole, { textStyle: updates });
}
function textFontSizePatch(el, fontSize) {
  return textRunsPatch(el, { fontSize });
}
function textFontFamilyPatch(el, fontFamily) {
  return textRunsPatch(el, { fontFamily });
}

Object.defineProperty(exports, "fontFamilyStyleUpdates", {
  enumerable: true,
  get: function () { return fontFamilyUpdate.fontFamilyStyleUpdates; }
});
Object.defineProperty(exports, "mergeTextStyleUpdate", {
  enumerable: true,
  get: function () { return fontFamilyUpdate.mergeTextStyleUpdate; }
});
Object.defineProperty(exports, "TEXT_DECORATION_FLAGS", {
  enumerable: true,
  get: function () { return textContentStyle.TEXT_DECORATION_FLAGS; }
});
Object.defineProperty(exports, "isContentSegment", {
  enumerable: true,
  get: function () { return textContentStyle.isContentSegment; }
});
Object.defineProperty(exports, "BODY_TEXT_STYLE_KEYS", {
  enumerable: true,
  get: function () { return textStyleScope.BODY_TEXT_STYLE_KEYS; }
});
Object.defineProperty(exports, "applyToSelectedParagraphs", {
  enumerable: true,
  get: function () { return textStyleScope.applyToSelectedParagraphs; }
});
Object.defineProperty(exports, "isBodyTextStyleKey", {
  enumerable: true,
  get: function () { return textStyleScope.isBodyTextStyleKey; }
});
Object.defineProperty(exports, "overrideParagraphIndents", {
  enumerable: true,
  get: function () { return textStyleScope.overrideParagraphIndents; }
});
Object.defineProperty(exports, "overrideParagraphProperties", {
  enumerable: true,
  get: function () { return textStyleScope.overrideParagraphProperties; }
});
Object.defineProperty(exports, "paragraphOverridePatch", {
  enumerable: true,
  get: function () { return textStyleScope.paragraphOverridePatch; }
});
Object.defineProperty(exports, "reconcileDecorationFlags", {
  enumerable: true,
  get: function () { return textStyleScope.reconcileDecorationFlags; }
});
Object.defineProperty(exports, "splitTextStyleUpdate", {
  enumerable: true,
  get: function () { return textStyleScope.splitTextStyleUpdate; }
});
Object.defineProperty(exports, "withExclusiveLineSpacing", {
  enumerable: true,
  get: function () { return textStyleScope.withExclusiveLineSpacing; }
});
exports.DEFAULT_FONT_SIZE = DEFAULT_FONT_SIZE;
exports.DEFAULT_STROKE_WIDTH = DEFAULT_STROKE_WIDTH;
exports.RIBBON_SHAPE_SWATCHES = RIBBON_SHAPE_SWATCHES;
exports.canGroupSelection = canGroupSelection;
exports.canSetStrokeWidth = canSetStrokeWidth;
exports.canUngroupSelection = canUngroupSelection;
exports.contentSegmentsInSelection = contentSegmentsInSelection;
exports.describeFormatPatch = describeFormatPatch;
exports.fillColorOf = fillColorOf;
exports.fontSizeOf = fontSizeOf;
exports.formatChangeOf = formatChangeOf;
exports.getSelectionTextStyleFlags = getSelectionTextStyleFlags;
exports.isBold = isBold;
exports.isItalic = isItalic;
exports.isUnderline = isUnderline;
exports.keepFormatChange = keepFormatChange;
exports.nextToggleValue = nextToggleValue;
exports.resetSlideLayoutPath = resetSlideLayoutPath;
exports.shapeFillChange = shapeFillChange;
exports.shapeOutlineChange = shapeOutlineChange;
exports.shapeStylePatch = shapeStylePatch;
exports.strokeColorChange = strokeColorChange;
exports.strokeColorOf = strokeColorOf;
exports.strokeColorPatch = strokeColorPatch;
exports.strokeWidthOf = strokeWidthOf;
exports.textColorOf = textColorOf;
exports.textFontFamilyPatch = textFontFamilyPatch;
exports.textFontSizePatch = textFontSizePatch;
exports.textStyleFlagsOf = textStyleFlagsOf;
exports.textStylePatch = textStylePatch;
exports.wholeTextStylePatch = wholeTextStylePatch;
