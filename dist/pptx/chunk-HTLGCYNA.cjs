'use strict';

var chunkQAK4BGPO_cjs = require('./chunk-QAK4BGPO.cjs');
var pptx = require('ooxml-core/pptx');

function copyFormatFromElement(element) {
  const result = {};
  if (pptx.hasShapeProperties(element) && element.shapeStyle) {
    const s = element.shapeStyle;
    result.shapeStyle = {
      fillColor: s.fillColor,
      fillMode: s.fillMode,
      fillGradient: s.fillGradient,
      fillGradientStops: s.fillGradientStops ? [...s.fillGradientStops] : void 0,
      fillGradientAngle: s.fillGradientAngle,
      fillGradientType: s.fillGradientType,
      fillOpacity: s.fillOpacity,
      fillPatternPreset: s.fillPatternPreset,
      fillPatternBackgroundColor: s.fillPatternBackgroundColor,
      strokeColor: s.strokeColor,
      strokeWidth: s.strokeWidth,
      strokeOpacity: s.strokeOpacity,
      strokeDash: s.strokeDash,
      lineJoin: s.lineJoin,
      lineCap: s.lineCap,
      shadowColor: s.shadowColor,
      shadowBlur: s.shadowBlur,
      shadowOffsetX: s.shadowOffsetX,
      shadowOffsetY: s.shadowOffsetY,
      shadowOpacity: s.shadowOpacity,
      glowColor: s.glowColor,
      glowRadius: s.glowRadius,
      glowOpacity: s.glowOpacity,
      softEdgeRadius: s.softEdgeRadius
    };
  }
  if (pptx.hasTextProperties(element) && element.textStyle) {
    const t = element.textStyle;
    result.textStyle = {
      fontFamily: t.fontFamily,
      fontSize: t.fontSize,
      bold: t.bold,
      italic: t.italic,
      underline: t.underline,
      underlineStyle: t.underlineStyle,
      strikethrough: t.strikethrough,
      color: t.color,
      align: t.align,
      lineSpacing: t.lineSpacing,
      paragraphSpacingBefore: t.paragraphSpacingBefore,
      paragraphSpacingAfter: t.paragraphSpacingAfter,
      textCaps: t.textCaps
    };
  }
  return result;
}
function definedEntries(obj) {
  const out = {};
  for (const key in obj) {
    if (obj[key] !== void 0) {
      out[key] = obj[key];
    }
  }
  return out;
}
function applyFormatToElement(element, format) {
  let updated = { ...element };
  if (format.shapeStyle && pptx.hasShapeProperties(updated)) {
    updated = {
      ...updated,
      shapeStyle: {
        ...updated.shapeStyle,
        ...definedEntries(format.shapeStyle)
      }
    };
  }
  if (format.textStyle && pptx.hasTextProperties(updated)) {
    updated = {
      ...updated,
      ...chunkQAK4BGPO_cjs.textStylePatch(updated, definedEntries(format.textStyle))
    };
  }
  return updated;
}
function hasCopyableFormat(element) {
  if (!element) {
    return false;
  }
  return pptx.hasShapeProperties(element) || pptx.hasTextProperties(element);
}

exports.applyFormatToElement = applyFormatToElement;
exports.copyFormatFromElement = copyFormatFromElement;
exports.hasCopyableFormat = hasCopyableFormat;
