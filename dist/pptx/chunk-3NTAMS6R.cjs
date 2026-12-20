'use strict';

var pptx = require('ooxml-core/pptx');

// src/pptx/theme/theme-gallery-presets.ts
function corePreset(id) {
  const preset = pptx.THEME_PRESETS.find((p) => p.id === id);
  if (!preset) {
    throw new Error(`theme-gallery-presets: core THEME_PRESETS is missing "${id}"`);
  }
  return preset;
}
var WISP_PRESET = {
  id: "wisp",
  name: "Wisp",
  colorScheme: {
    dk1: "#000000",
    lt1: "#FFFFFF",
    dk2: "#46393B",
    lt2: "#E8DCD8",
    accent1: "#A53010",
    accent2: "#DE7E18",
    accent3: "#9F8351",
    accent4: "#728653",
    accent5: "#92AA4C",
    accent6: "#6AAC91",
    hlink: "#FB4F14",
    folHlink: "#E25839"
  },
  fontScheme: {
    majorFont: { latin: "Century Gothic" },
    minorFont: { latin: "Century Gothic" }
  }
};
var BERLIN_PRESET = {
  id: "berlin",
  name: "Berlin",
  colorScheme: {
    dk1: "#000000",
    lt1: "#FFFFFF",
    dk2: "#3E5C61",
    lt2: "#D5E0D0",
    accent1: "#F09415",
    accent2: "#C1B56B",
    accent3: "#89C2A3",
    accent4: "#729BBE",
    accent5: "#9A90C2",
    accent6: "#BE8DBE",
    hlink: "#25A0DA",
    folHlink: "#FF7F00"
  },
  fontScheme: {
    majorFont: { latin: "Trebuchet MS" },
    minorFont: { latin: "Trebuchet MS" }
  }
};
var SLICE_PRESET = {
  id: "slice",
  name: "Slice",
  colorScheme: {
    dk1: "#000000",
    lt1: "#FFFFFF",
    dk2: "#2E3B4C",
    lt2: "#C7CDD3",
    accent1: "#E2751D",
    accent2: "#C53B23",
    accent3: "#A13D69",
    accent4: "#58599E",
    accent5: "#36749D",
    accent6: "#4EA39A",
    hlink: "#FD6B32",
    folHlink: "#D14D0F"
  },
  fontScheme: {
    majorFont: { latin: "Century Gothic" },
    minorFont: { latin: "Century Gothic" }
  }
};
var DIVIDEND_PRESET = {
  id: "dividend",
  name: "Dividend",
  colorScheme: {
    dk1: "#000000",
    lt1: "#FFFFFF",
    dk2: "#3D3D3D",
    lt2: "#E1E1E1",
    accent1: "#4D1434",
    accent2: "#903163",
    accent3: "#B2324B",
    accent4: "#D34817",
    accent5: "#E8971C",
    accent6: "#FDCB00",
    hlink: "#A03068",
    folHlink: "#C34882"
  },
  fontScheme: {
    majorFont: { latin: "Gill Sans MT" },
    minorFont: { latin: "Gill Sans MT" }
  }
};
var GALLERY_THEME_PRESETS = [
  corePreset("office"),
  corePreset("facet"),
  corePreset("integral"),
  corePreset("ion"),
  corePreset("retrospect"),
  corePreset("organic"),
  WISP_PRESET,
  BERLIN_PRESET,
  SLICE_PRESET,
  DIVIDEND_PRESET
];
function activeGalleryThemePreset(theme) {
  if (!theme) {
    return void 0;
  }
  const colorScheme = theme.colorScheme;
  return colorScheme && GALLERY_THEME_PRESETS.find(
    (preset) => pptx.themeColorSchemesEqual(colorScheme, preset.colorScheme)
  ) || GALLERY_THEME_PRESETS.find((preset) => preset.name === theme.name);
}

exports.GALLERY_THEME_PRESETS = GALLERY_THEME_PRESETS;
exports.activeGalleryThemePreset = activeGalleryThemePreset;
