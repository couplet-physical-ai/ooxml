'use strict';

// src/pptx/render/text-format-presets.ts
function textFontSizePxToPt(fontSizePx) {
  return Math.round(fontSizePx * (72 / 96) * 100) / 100;
}
function textFontSizePtToPx(fontSizePt) {
  return fontSizePt * (96 / 72);
}
var COMMON_FONT_FAMILIES = [
  "Abadi",
  "Aptos",
  "Aptos Display",
  "Arial",
  "Arial Black",
  "Arial Narrow",
  "Bahnschrift",
  "Book Antiqua",
  "Bookman Old Style",
  "Calibri",
  "Calibri Light",
  "Cambria",
  "Candara",
  "Century Gothic",
  "Comic Sans MS",
  "Consolas",
  "Corbel",
  "Courier New",
  "Franklin Gothic Book",
  "Franklin Gothic Medium",
  "Garamond",
  "Georgia",
  "Gill Sans MT",
  "Helvetica",
  "Impact",
  "Inter",
  "Lucida Console",
  "Lucida Sans Unicode",
  "Microsoft Sans Serif",
  "Montserrat",
  "Noto Sans",
  "Open Sans",
  "Palatino Linotype",
  "Poppins",
  "Roboto",
  "Rockwell",
  "Segoe UI",
  "Source Sans Pro",
  "Tahoma",
  "Times New Roman",
  "Trebuchet MS",
  "Tw Cen MT",
  "Verdana"
];
var COMMON_FONT_SIZES = [
  8,
  9,
  10,
  11,
  12,
  14,
  16,
  18,
  20,
  24,
  28,
  32,
  36,
  40,
  44,
  48,
  54,
  60,
  72,
  96
];
function stepFontSizePt(currentPt, direction) {
  if (direction === "increase") {
    const next = COMMON_FONT_SIZES.find((size) => size > currentPt);
    return next ?? COMMON_FONT_SIZES[COMMON_FONT_SIZES.length - 1];
  }
  const rungs = [...COMMON_FONT_SIZES].reverse();
  const prev = rungs.find((size) => size < currentPt);
  return prev ?? COMMON_FONT_SIZES[0];
}
var CHARACTER_SPACING_OPTIONS = [
  { label: "Very Tight", i18nKey: "pptx.text.characterSpacingVeryTight", value: -150 },
  { label: "Tight", i18nKey: "pptx.text.characterSpacingTight", value: -75 },
  { label: "Normal", i18nKey: "pptx.text.characterSpacingNormal", value: 0 },
  { label: "Loose", i18nKey: "pptx.text.characterSpacingLoose", value: 75 },
  { label: "Very Loose", i18nKey: "pptx.text.characterSpacingVeryLoose", value: 150 }
];
var LINE_SPACING_OPTIONS = [
  { label: "1.0", value: 1 },
  { label: "1.15", value: 1.15 },
  { label: "1.5", value: 1.5 },
  { label: "2.0", value: 2 },
  { label: "2.5", value: 2.5 },
  { label: "3.0", value: 3 }
];
var CHANGE_CASE_OPTIONS = [
  { value: "sentence", i18nKey: "pptx.text.changeCaseSentence" },
  { value: "lower", i18nKey: "pptx.text.changeCaseLower" },
  { value: "upper", i18nKey: "pptx.text.changeCaseUpper" },
  { value: "capitalize", i18nKey: "pptx.text.changeCaseCapitalize" },
  { value: "toggle", i18nKey: "pptx.text.changeCaseToggle" }
];

exports.CHANGE_CASE_OPTIONS = CHANGE_CASE_OPTIONS;
exports.CHARACTER_SPACING_OPTIONS = CHARACTER_SPACING_OPTIONS;
exports.COMMON_FONT_FAMILIES = COMMON_FONT_FAMILIES;
exports.COMMON_FONT_SIZES = COMMON_FONT_SIZES;
exports.LINE_SPACING_OPTIONS = LINE_SPACING_OPTIONS;
exports.stepFontSizePt = stepFontSizePt;
exports.textFontSizePtToPx = textFontSizePtToPx;
exports.textFontSizePxToPt = textFontSizePxToPt;
