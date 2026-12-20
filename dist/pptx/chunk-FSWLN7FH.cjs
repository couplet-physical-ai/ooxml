'use strict';

// src/pptx/theme/defaults.ts
var defaultThemeColors = {
  background: "#030712",
  // gray-950
  foreground: "#f3f4f6",
  // gray-100
  card: "#111827",
  // gray-900
  cardForeground: "#f3f4f6",
  // gray-100
  popover: "#111827",
  // gray-900
  popoverForeground: "#f3f4f6",
  // gray-100
  primary: "#6366f1",
  // indigo-500
  primaryForeground: "#ffffff",
  // white
  secondary: "#1f2937",
  // gray-800
  secondaryForeground: "#f3f4f6",
  // gray-100
  muted: "#1f2937",
  // gray-800
  mutedForeground: "#9ca3af",
  // gray-400
  accent: "#1f2937",
  // gray-800
  accentForeground: "#f3f4f6",
  // gray-100
  destructive: "#ef4444",
  // red-500
  destructiveForeground: "#ffffff",
  // white
  border: "#374151",
  // gray-700
  input: "#6b7280",
  // gray-500: form boundaries at 3:1
  ring: "#6366f1"
  // indigo-500
};
var defaultRadius = "0.5rem";
var lightThemeColors = {
  background: "#f8fafc",
  // slate-50
  foreground: "#0f172a",
  // slate-900
  card: "#ffffff",
  cardForeground: "#0f172a",
  // slate-900
  popover: "#ffffff",
  popoverForeground: "#0f172a",
  // slate-900
  primary: "#4f46e5",
  // indigo-600
  primaryForeground: "#ffffff",
  secondary: "#f1f5f9",
  // slate-100
  secondaryForeground: "#0f172a",
  // slate-900
  muted: "#f1f5f9",
  // slate-100
  mutedForeground: "#64748b",
  // slate-500
  accent: "#f1f5f9",
  // slate-100
  accentForeground: "#0f172a",
  // slate-900
  destructive: "#dc2626",
  // red-600
  destructiveForeground: "#ffffff",
  border: "#e2e8f0",
  // slate-200
  input: "#64748b",
  // slate-500: form boundaries at 3:1
  ring: "#4f46e5"
  // indigo-600
};
var lightTheme = {
  colors: lightThemeColors
};

// src/pptx/theme/css-vars.ts
var COLOR_KEY_TO_CSS = {
  background: "background",
  foreground: "foreground",
  card: "card",
  cardForeground: "card-foreground",
  popover: "popover",
  popoverForeground: "popover-foreground",
  primary: "primary",
  primaryForeground: "primary-foreground",
  secondary: "secondary",
  secondaryForeground: "secondary-foreground",
  muted: "muted",
  mutedForeground: "muted-foreground",
  accent: "accent",
  accentForeground: "accent-foreground",
  destructive: "destructive",
  destructiveForeground: "destructive-foreground",
  border: "border",
  input: "input",
  ring: "ring"
};
var DERIVED_COLOR_TOKENS = [
  { source: "primary", cssSuffix: "inspector-active" },
  { source: "border", cssSuffix: "inspector-border" }
];
function themeToCssVars(theme, omitDefaults = false) {
  const vars = {};
  if (!theme) {
    return vars;
  }
  const colors = theme.colors;
  if (colors) {
    for (const [key, cssSuffix] of Object.entries(COLOR_KEY_TO_CSS)) {
      const value = colors[key];
      if (value === void 0) {
        continue;
      }
      if (omitDefaults && value === defaultThemeColors[key]) {
        continue;
      }
      vars[`--pptx-${cssSuffix}`] = value;
      vars[`--color-${cssSuffix}`] = value;
    }
    for (const { source, cssSuffix } of DERIVED_COLOR_TOKENS) {
      const value = colors[source];
      if (value === void 0) {
        continue;
      }
      if (omitDefaults && value === defaultThemeColors[source]) {
        continue;
      }
      vars[`--pptx-${cssSuffix}`] = value;
    }
  }
  if (theme.radius !== void 0) {
    if (!omitDefaults || theme.radius !== defaultRadius) {
      vars["--pptx-radius"] = theme.radius;
      const r = theme.radius;
      vars["--radius-sm"] = `calc(${r} - 4px)`;
      vars["--radius-md"] = `calc(${r} - 2px)`;
      vars["--radius-lg"] = r;
      vars["--radius-xl"] = `calc(${r} + 4px)`;
    }
  }
  if (theme.cssVars) {
    for (const [key, value] of Object.entries(theme.cssVars)) {
      vars[key] = value;
    }
  }
  return vars;
}
function defaultCssVars() {
  const vars = {};
  for (const [key, cssSuffix] of Object.entries(COLOR_KEY_TO_CSS)) {
    vars[`--pptx-${cssSuffix}`] = defaultThemeColors[key];
  }
  for (const { source, cssSuffix } of DERIVED_COLOR_TOKENS) {
    vars[`--pptx-${cssSuffix}`] = defaultThemeColors[source];
  }
  vars["--pptx-radius"] = defaultRadius;
  return vars;
}

// src/pptx/theme/presets.ts
var vermilionLightColors = {
  background: "#fbfaf7",
  foreground: "#1a1d21",
  card: "#ffffff",
  cardForeground: "#1a1d21",
  popover: "#ffffff",
  popoverForeground: "#1a1d21",
  primary: "#c2431f",
  primaryForeground: "#ffffff",
  secondary: "#f2efe8",
  secondaryForeground: "#1a1d21",
  muted: "#f2efe8",
  mutedForeground: "#5a626e",
  accent: "rgba(194, 67, 31, 0.08)",
  accentForeground: "#1a1d21",
  destructive: "#dc2626",
  destructiveForeground: "#ffffff",
  border: "#e6e2d9",
  input: "#8a8580",
  ring: "#c2431f"
};
var vermilionDarkColors = {
  background: "#0f1113",
  foreground: "#f0efec",
  card: "#171a1e",
  cardForeground: "#f0efec",
  popover: "#171a1e",
  popoverForeground: "#f0efec",
  primary: "#e86a40",
  primaryForeground: "#ffffff",
  secondary: "#1f242b",
  secondaryForeground: "#f0efec",
  muted: "#1f242b",
  mutedForeground: "#9aa1ab",
  accent: "rgba(232, 106, 64, 0.1)",
  accentForeground: "#f0efec",
  destructive: "#ef4444",
  destructiveForeground: "#ffffff",
  border: "#272c33",
  input: "#6b7079",
  ring: "#e86a40"
};
var vermilionRadius = "0.375rem";
var vermilionLightTheme = {
  colors: vermilionLightColors,
  radius: vermilionRadius
};
var vermilionDarkTheme = {
  colors: vermilionDarkColors,
  radius: vermilionRadius
};

// src/pptx/theme/theme-catalog.ts
var THEME_CATALOG = [
  { key: "default", labelKey: "pptx.settings.theme.default", theme: void 0 },
  { key: "light", labelKey: "pptx.settings.theme.light", theme: lightTheme },
  {
    key: "vermilionLight",
    labelKey: "pptx.settings.theme.vermilionLight",
    theme: vermilionLightTheme
  },
  {
    key: "vermilionDark",
    labelKey: "pptx.settings.theme.vermilionDark",
    theme: vermilionDarkTheme
  }
];
function resolveThemeCatalogEntry(key, catalog = THEME_CATALOG) {
  return catalog.find((entry) => entry.key === key)?.theme;
}

exports.THEME_CATALOG = THEME_CATALOG;
exports.defaultCssVars = defaultCssVars;
exports.defaultRadius = defaultRadius;
exports.defaultThemeColors = defaultThemeColors;
exports.lightTheme = lightTheme;
exports.lightThemeColors = lightThemeColors;
exports.resolveThemeCatalogEntry = resolveThemeCatalogEntry;
exports.themeToCssVars = themeToCssVars;
exports.vermilionDarkColors = vermilionDarkColors;
exports.vermilionDarkTheme = vermilionDarkTheme;
exports.vermilionLightColors = vermilionLightColors;
exports.vermilionLightTheme = vermilionLightTheme;
exports.vermilionRadius = vermilionRadius;
