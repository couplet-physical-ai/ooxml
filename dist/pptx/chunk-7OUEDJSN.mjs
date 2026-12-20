import { canInteractWithElement } from './chunk-X6TKO7DN.mjs';
import { textFontSizePxToPt } from './chunk-SMSCEGAE.mjs';
import { updateTextSegmentStyle } from './chunk-PEDGPFLR.mjs';
import { hasShapeProperties, hasTextProperties } from 'ooxml-core/pptx';
import { textRunsStylePatch } from 'ooxml-core/pptx/editor/render/text-runs-style-patch';
import { mergeTextStyleUpdate } from 'ooxml-core/pptx/editor/render/font-family-update';
export { fontFamilyStyleUpdates, mergeTextStyleUpdate } from 'ooxml-core/pptx/editor/render/font-family-update';
import { isContentSegment, TEXT_DECORATION_FLAGS } from 'ooxml-core/pptx/editor/render/text-content-style';
export { TEXT_DECORATION_FLAGS, isContentSegment } from 'ooxml-core/pptx/editor/render/text-content-style';
import { withExclusiveLineSpacing, paragraphOverridePatch, splitTextStyleUpdate } from 'ooxml-core/pptx/editor/render/text-style-scope';
export { BODY_TEXT_STYLE_KEYS, applyToSelectedParagraphs, isBodyTextStyleKey, overrideParagraphIndents, overrideParagraphProperties, paragraphOverridePatch, reconcileDecorationFlags, splitTextStyleUpdate, withExclusiveLineSpacing } from 'ooxml-core/pptx/editor/render/text-style-scope';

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
  return canEdit && element?.type === "group" && canInteractWithElement(element, "group");
}
function canSetStrokeWidth(canEdit, element) {
  return canEdit && element !== null && hasShapeProperties(element);
}
function strokeWidthOf(element) {
  if (element === null || !hasShapeProperties(element)) {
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
    if (!isContentSegment(segment)) {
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
  for (const flag of TEXT_DECORATION_FLAGS) {
    const body = elementTextStyle?.[flag] ?? false;
    flags[flag] = runs.length === 0 ? flagState([body]) : flagState(runs.map((run) => run.style?.[flag] ?? body));
  }
  return flags;
}
function nextToggleValue(state) {
  return state !== "on";
}
function textStyleFlagsOf(element, selection = null, segments) {
  if (!element || !hasTextProperties(element)) {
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
  if (hasShapeProperties(el)) {
    return el.shapeStyle?.fillColor ?? DEFAULT_FILL;
  }
  return DEFAULT_FILL;
}
function strokeColorOf(el) {
  if (hasShapeProperties(el)) {
    return el.shapeStyle?.strokeColor ?? DEFAULT_STROKE;
  }
  return DEFAULT_STROKE;
}
function textColorOf(el) {
  if (hasTextProperties(el)) {
    return el.textStyle?.color ?? DEFAULT_TEXT_COLOR;
  }
  return DEFAULT_TEXT_COLOR;
}
function fontSizeOf(el, presentationDefault) {
  if (hasTextProperties(el) && el.textStyle?.fontSize !== void 0) {
    return textFontSizePxToPt(el.textStyle.fontSize);
  }
  const deckDefault = presentationDefault?.levelStyles?.[0]?.fontSize;
  return deckDefault === void 0 ? DEFAULT_FONT_SIZE : textFontSizePxToPt(deckDefault);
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
  const base = hasShapeProperties(el) ? el.shapeStyle ?? {} : {};
  return {
    shapeStyle: {
      ...base,
      ...changes
    }
  };
}
function strokeColorChange(el, hex, ref) {
  return shapeOutlineChange(hex, ref, hasShapeProperties(el) ? el.shapeStyle ?? {} : {});
}
function strokeColorPatch(el, hex, ref) {
  return shapeStylePatch(el, strokeColorChange(el, hex, ref));
}
function textStylePatch(el, changes) {
  const base = hasTextProperties(el) ? el.textStyle ?? {} : {};
  const exclusive = withExclusiveLineSpacing(changes);
  const paragraphs = paragraphOverridePatch(el, exclusive);
  const segments = paragraphs.textSegments ?? (hasTextProperties(el) ? el.textSegments : void 0);
  const patch = {
    ...paragraphs,
    ...segments?.some((segment) => segment.paragraphInsertionStyle) ? {
      textSegments: segments.map(
        (segment) => updateTextSegmentStyle(segment, exclusive, {
          updateBodyStyle: false,
          inherited: base
        })
      )
    } : {},
    textStyle: mergeTextStyleUpdate(base, exclusive)
  };
  return describeFormatPatch(patch, { textStyle: changes });
}
function wholeTextStylePatch(el, updates) {
  const patch = textStylePatch(el, updates);
  const { run } = splitTextStyleUpdate(updates);
  if (!hasTextProperties(el) || !el.textSegments || Object.keys(run).length === 0) {
    return patch;
  }
  const whole = {
    ...patch,
    textSegments: (patch.textSegments ?? el.textSegments).map((segment) => ({
      ...segment,
      style: mergeTextStyleUpdate(segment.style, run, el.textStyle)
    }))
  };
  return describeFormatPatch(whole, { textStyle: updates });
}
function textRunsPatch(el, updates) {
  const patch = textStylePatch(el, updates);
  if (!hasTextProperties(el) || !el.textSegments) {
    return patch;
  }
  const runs = textRunsStylePatch(el, updates);
  const whole = { ...patch, textSegments: runs.textSegments };
  return describeFormatPatch(whole, { textStyle: updates });
}
function textFontSizePatch(el, fontSize) {
  return textRunsPatch(el, { fontSize });
}
function textFontFamilyPatch(el, fontFamily) {
  return textRunsPatch(el, { fontFamily });
}

export { DEFAULT_FONT_SIZE, DEFAULT_STROKE_WIDTH, RIBBON_SHAPE_SWATCHES, canGroupSelection, canSetStrokeWidth, canUngroupSelection, contentSegmentsInSelection, describeFormatPatch, fillColorOf, fontSizeOf, formatChangeOf, getSelectionTextStyleFlags, isBold, isItalic, isUnderline, keepFormatChange, nextToggleValue, resetSlideLayoutPath, shapeFillChange, shapeOutlineChange, shapeStylePatch, strokeColorChange, strokeColorOf, strokeColorPatch, strokeWidthOf, textColorOf, textFontFamilyPatch, textFontSizePatch, textStyleFlagsOf, textStylePatch, wholeTextStylePatch };
