'use strict';

var chunk3CBZLIWH_cjs = require('./chunk-3CBZLIWH.cjs');

// src/look.ts
var CARDS_SCOPE = ':where([data-office-look="cards"], [data-office-look="cards"] [data-office-theme])';
var CARDS_LOOK_PROPERTIES = {
  "--_office-look-menu-radius": "var(--office-radius-toolbar, 12px)",
  "--_office-look-menu-shadow": "var(--office-shadow-card-strong, 0 1px 3px rgb(60 64 67 / 30%), 0 4px 8px 3px rgb(60 64 67 / 15%))",
  "--_office-look-pill": "var(--office-radius-full, 999px)",
  // `currentColor` resolves where the property is used: a neutral tint of the text there.
  "--_office-look-pill-track": "color-mix(in srgb, currentColor 9%, transparent)",
  "--_office-look-control-radius": "var(--office-radius-control, 7px)",
  "--_office-look-heading-size": "var(--office-font-size, 13px)",
  "--_office-look-heading-height": "var(--office-pane-heading-height, 36px)"
};
var CARDS_LOOK_CSS = `${CARDS_SCOPE} {
${Object.entries(CARDS_LOOK_PROPERTIES).map(([name, value2]) => `	${name}: ${value2};`).join("\n")}
}
`;

// src/theme-bridge.ts
var LEGACY_OFFICE_THEME_TOKENS = {
  background: "--office-background",
  foreground: "--office-foreground",
  card: "--office-surface",
  "card-foreground": "--office-foreground",
  popover: "--office-popover",
  "popover-foreground": "--office-popover-foreground",
  primary: "--office-accent",
  "primary-foreground": "--office-accent-foreground",
  "primary-ink": "--office-accent-ink",
  secondary: "--office-surface",
  "secondary-foreground": "--office-foreground",
  muted: "--office-surface",
  "muted-foreground": "--office-muted-foreground",
  accent: "--office-selected",
  "accent-foreground": "--office-foreground",
  destructive: "--office-danger",
  "destructive-foreground": "--office-danger-foreground",
  border: "--office-border",
  input: "--office-control-border",
  ring: "--office-ring",
  radius: "--office-radius",
  font: "--office-font"
};
function legacyThemeAliases(selector, prefix, privatePrefix) {
  return `${selector} {
${Object.entries(LEGACY_OFFICE_THEME_TOKENS).map(([name, canonical]) => {
    const inherited = `var(${canonical}, ${chunk3CBZLIWH_cjs.OFFICE_TOKENS[canonical]})`;
    const value2 = name === "primary-ink" ? `var(${prefix}primary, ${inherited})` : inherited;
    return `${privatePrefix}${name}: var(${prefix}${name}, ${value2});`;
  }).join("\n")}
}`;
}
function legacyThemeBridge(selector, privatePrefix) {
  return shadcnBridge(selector, privatePrefix, {
    extra: {
      "--office-control-border": `var(${privatePrefix}input)`,
      "--office-font": `var(${privatePrefix}font)`,
      "--office-radius": `var(${privatePrefix}radius)`
    }
  });
}
var SHADCN_FALLBACKS = {
  "popover-foreground": "foreground",
  "primary-ink": "primary"
};
var SHADCN_NAMES = [
  "foreground",
  "muted-foreground",
  "background",
  "card",
  "accent",
  "border",
  "primary",
  "primary-foreground",
  "primary-ink",
  "ring",
  "popover",
  "popover-foreground",
  "destructive",
  "destructive-foreground"
].map((name) => {
  const token = LEGACY_OFFICE_THEME_TOKENS[name];
  const fallbackName = SHADCN_FALLBACKS[name];
  return fallbackName ? [token, name, fallbackName] : [token, name];
});
function themeBridge(selector, map) {
  const lines = Object.entries(map).filter((entry) => !!entry[1]).map(([name, value2]) => `	${name}: ${value2};`);
  return `${selector} {
${lines.join("\n")}
}
`;
}
function shadcnBridge(selector, prefix, options = {}) {
  const map = {};
  for (const [token, name, fallbackName] of SHADCN_NAMES) {
    const fallback = options.fallbacks?.[name];
    const inner = fallbackName ? `var(${prefix}${fallbackName})` : fallback;
    map[token] = `var(${prefix}${name}${inner ? `, ${inner}` : ""})`;
  }
  return themeBridge(selector, { ...map, ...options.extra });
}

// src/building-block-styles.ts
var value = (name) => `var(${name}, ${chunk3CBZLIWH_cjs.OFFICE_TOKENS[name]})`;
var palette = {
  foreground: "--office-foreground",
  background: "--office-background",
  surface: "--office-surface",
  border: "--office-border",
  accent: "--office-accent",
  selected: "--office-selected",
  ring: "--office-ring",
  font: "--office-font",
  radius: "--office-radius"
};
function productAliases(product) {
  const names = product === "visio" ? {
    foreground: "ink",
    background: "surface",
    surface: "surface",
    border: "border",
    accent: "accent",
    selected: "accent-soft",
    ring: "focus",
    font: "font",
    radius: "radius"
  } : {
    foreground: "foreground",
    background: "background",
    surface: "card",
    border: "border",
    accent: "primary",
    selected: "accent",
    ring: "ring",
    font: "font",
    radius: "radius"
  };
  const prefix = { docx: "--dve-", xlsx: "--xve-", visio: "--vv-", pptx: "--pptx-" }[product];
  return `:where([data-office-block][data-office-product="${product}"]) {
${Object.entries(palette).map(
    ([key, token]) => `--_office-block-${key}: var(${prefix}${names[key]}, ${value(token)});`
  ).join("\n")}
}`;
}
var BUILDING_BLOCKS_CSS = `
:where([data-office-block]) {
${Object.entries(palette).map(([key, token]) => `--_office-block-${key}: ${value(token)};`).join("\n")}
  box-sizing: border-box;
  color: var(--_office-block-foreground);
  background: var(--_office-block-surface);
  font-family: var(--_office-block-font);
  font-size: ${value("--office-font-size")};
  line-height: ${value("--office-line-height")};
}
${["docx", "xlsx", "visio", "pptx"].map(productAliases).join("\n")}
:where([data-office-block="toolbar"], [data-office-block="formula-bar"], [data-office-block="tabs"]:not(select)) {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: ${value("--office-space-1")};
  padding: ${value("--office-space-1")};
  border: ${value("--office-border-width")} solid var(--_office-block-border);
  border-radius: var(--_office-block-radius);
}
:where([data-office-block] button, [data-office-block] input, [data-office-block] select,
  button[data-office-block], input[data-office-block], select[data-office-block]) {
  box-sizing: border-box;
  font-family: var(--_office-block-font);
  font-size: ${value("--office-font-size")};
  line-height: ${value("--office-line-height")};
  color: var(--_office-block-foreground);
  background: var(--_office-block-background);
  border: ${value("--office-border-width")} solid var(--_office-block-border);
  border-radius: var(--_office-block-radius);
  min-height: ${value("--office-target-size")};
  padding: ${value("--office-space-1")} ${value("--office-space-2")};
}
:where([data-office-block] button, button[data-office-block]) { cursor: pointer; }
:where([data-office-block] button:hover:not(:disabled)) { background: var(--_office-block-selected); }
:where([data-office-block] [aria-pressed="true"], [data-office-block] [aria-pressed="mixed"],
  [data-office-block] [aria-selected="true"]) {
  background: var(--_office-block-selected);
  border-color: var(--_office-block-accent);
}
:where([data-office-block] :focus-visible, [data-office-block]:focus-visible) {
  outline: ${value("--office-focus-width")} solid var(--_office-block-ring);
  outline-offset: ${value("--office-focus-offset")};
}
:where([data-office-block] :disabled, [data-office-block]:disabled) { opacity: .55; cursor: default; }
:where([data-office-block] [aria-invalid="true"]) { border-color: ${value("--office-danger")}; }
:where([data-office-block="formula-bar"] input:last-child) { flex: 1; min-width: 8em; }
:where([data-office-block="inspector"]) { padding: ${value("--office-space-2")}; }
:where([data-office-block="inspector"] dl) { display: grid; grid-template-columns: auto 1fr; gap: ${value("--office-space-1")}; }
:where([data-office-block="inspector"] dt) { font-weight: ${value("--office-font-weight-bold")}; }
:where([data-office-block="inspector"] dd) { margin: 0; overflow-wrap: anywhere; }
:where([data-office-block="inspector"] a) { color: var(--_office-block-accent); }
@media (forced-colors: active) {
  :where([data-office-block] [aria-pressed="true"], [data-office-block] [aria-pressed="mixed"],
    [data-office-block] [aria-selected="true"]) {
    forced-color-adjust: none;
    border-color: Highlight;
    background: Highlight;
    color: HighlightText;
  }
}
`;

// src/theme.ts
var THEME_STYLE_ID = "office-ui-theme";
var DARK = `
	--office-foreground: #f9fafb;
	--office-muted-foreground: #9ca3af;
	--office-background: #111827;
	--office-surface: #1f2937;
	--office-border: #374151;
	--office-accent: #6366f1;
	--office-color-scheme: dark;
	--office-ring: #818cf8;
	--office-danger: #f87171;
	--office-selected: #374151;
	--office-notice-background: rgb(120 53 15 / 20%);
	--office-notice-foreground: #fde68a;
	--office-notice-accent: #fbbf24;
	--office-info: #60a5fa;
	--office-warning: #f59e0b;
	--office-teams-brand: #7f85f5;
	--office-teams-brand-subtle: #2f2f4a;
	--office-teams-rail: #141414;
	--office-teams-panel: #1f1f1f;
	--office-teams-bubble: #2d2d2d;
	--office-teams-bubble-own: #2f2f4a;
	--office-teams-divider: #3d3d3d;
	--office-teams-text-subtle: #adadad;
	--office-shadow: 0 6px 20px rgb(0 0 0 / 45%);
	--office-shadow-lg: 0 10px 25px rgb(0 0 0 / 45%);
${Object.entries(chunk3CBZLIWH_cjs.LOOK_DARK_TOKENS).map(([name, value2]) => `	${name}: ${value2};`).join("\n")}`;
var LIGHT = Object.entries(chunk3CBZLIWH_cjs.OFFICE_TOKENS).filter(([name]) => !chunk3CBZLIWH_cjs.isDerivedToken(name)).map(([name, value2]) => `	${name}: ${value2};`).join("\n");
var darkEntries = [...DARK.matchAll(/(--office-[\w-]+): ([^;]+);/g)].map(
  (match) => [match[1], match[2]]
);
var lightPalette = Object.fromEntries(
  darkEntries.map(([name]) => [name, chunk3CBZLIWH_cjs.OFFICE_TOKENS[name]])
);
var darkPalette = Object.fromEntries(darkEntries);
var modeCss = (selector, dark) => themeBridge(selector, {
  ...lightPalette,
  ...dark ? darkPalette : {},
  "--office-accent-foreground": chunk3CBZLIWH_cjs.OFFICE_TOKENS["--office-accent-foreground"]
}) + `${selector} { color-scheme: ${dark ? "dark" : "light"}; }`;
var CJK_UI_FONTS = {
  ja: '"Yu Gothic UI", "Meiryo UI", Meiryo, "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Noto Sans CJK JP", "Noto Sans JP"',
  ko: '"Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans CJK KR", "Noto Sans KR"',
  "zh-CN": '"Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "Noto Sans SC"'
};
var CJK_LANG_SELECTORS = {
  ja: ':root:lang(ja), [lang|="ja"]',
  ko: ':root:lang(ko), [lang|="ko"]',
  "zh-CN": ':root:lang(zh-CN), :root:lang(zh-Hans), [lang|="zh-CN"], [lang|="zh-Hans"]'
};
var LATIN_UI_FONTS = chunk3CBZLIWH_cjs.OFFICE_TOKENS["--office-font"].replace(/,\s*sans-serif$/, "");
var CJK_FONT_CSS = Object.entries(CJK_UI_FONTS).map(
  ([lang, faces]) => `:where(${CJK_LANG_SELECTORS[lang]}) { --office-font: ${LATIN_UI_FONTS}, ${faces}, sans-serif; }`
).join("\n");
var THEME_CSS = `
:where(:root) {
${LIGHT}
color-scheme: light;
}
${CJK_FONT_CSS}
${modeCss(':where([data-office-theme="light"], [data-office-theme="auto"])', false)}
${modeCss(':where([data-office-theme="dark"])', true)}
@media (prefers-color-scheme: dark) {
	${modeCss(':where(:root:not([data-office-theme="light"]), [data-office-theme="auto"])', true)}
}
@media ${chunk3CBZLIWH_cjs.TOUCH} {
	:where(:root) { --office-target-size: var(--office-target-size-touch); }
}
@media (forced-colors: active) {
	:where(:root, [data-office-theme]) {
		--office-foreground: CanvasText;
		--office-muted-foreground: GrayText;
		--office-background: Canvas;
		--office-surface: Canvas;
		--office-border: CanvasText;
		--office-control-border: CanvasText;
		--office-accent: Highlight;
		--office-accent-foreground: HighlightText;
		--office-ring: Highlight;
		--office-danger: CanvasText;
		--office-card-border: CanvasText;
	}
}
${BUILDING_BLOCKS_CSS}
${CARDS_LOOK_CSS}`;
function installOfficeUiTheme(root = globalThis.document) {
  if (!root) return false;
  const documentRoot = root.nodeType === 9;
  if (!documentRoot && !("host" in root)) return false;
  const doc = documentRoot ? root : root.ownerDocument;
  const container = documentRoot ? root.head : root;
  if (!doc || !container) return false;
  if (!root.getElementById(THEME_STYLE_ID)) {
    const style = doc.createElement("style");
    style.id = THEME_STYLE_ID;
    style.textContent = THEME_CSS;
    container.append(style);
  }
  return true;
}
function installOfficeUiThemeRoots(host) {
  let installed = installOfficeUiTheme(host.ownerDocument);
  let root = host.getRootNode();
  while (root.nodeType === 11 && "host" in root) {
    const shadow = root;
    installed = installOfficeUiTheme(shadow) && installed;
    root = shadow.host.getRootNode();
  }
  return installed;
}
function installOfficeUiThemeFor(host) {
  const installed = installOfficeUiThemeRoots(host);
  queueMicrotask(() => {
    installOfficeUiThemeRoots(host);
  });
  return installed;
}

// src/pptx/theme/office-css.ts
var MARKER = "/* ooxml-pptx-office-theme */";
function withOfficeThemeCss(css, selector) {
  if (css.includes(MARKER)) return css;
  function reference(value2, start) {
    let depth = 1, end = start + 4;
    for (; end < value2.length && depth; end++) {
      if (value2[end] === "(") depth++;
      else if (value2[end] === ")") depth--;
    }
    if (depth) return void 0;
    const body = value2.slice(start + 4, end - 1);
    const comma = body.indexOf(",");
    return {
      name: (comma < 0 ? body : body.slice(0, comma)).trim(),
      fallback: comma < 0 ? "" : body.slice(comma + 1).trim(),
      end
    };
  }
  function rewrite(value2) {
    let result = "", cursor = 0;
    while (cursor < value2.length) {
      const start = value2.indexOf("var(", cursor);
      if (start < 0) return result + value2.slice(cursor);
      const current = reference(value2, start);
      if (!current) return result + value2.slice(cursor);
      result += value2.slice(cursor, start);
      const key = current.name.slice("--pptx-".length);
      if (current.name.startsWith("--pptx-") && key in LEGACY_OFFICE_THEME_TOKENS) {
        const names = [current.name];
        let fallback = current.fallback;
        while (fallback.startsWith("var(")) {
          const next = reference(fallback, 0);
          if (!next || next.end !== fallback.length || !next.name.startsWith("--pptx-") || !(next.name.slice(7) in LEGACY_OFFICE_THEME_TOKENS))
            break;
          names.push(next.name);
          fallback = next.fallback;
        }
        const canonical = `var(--_pptx-${key}${fallback ? ", " + rewrite(fallback) : ""})`;
        result += names.length > 1 ? names.reduceRight((inner, name) => `var(${name}, ${inner})`, canonical) : canonical;
      } else
        result += `var(${current.name}${current.fallback ? ", " + rewrite(current.fallback) : ""})`;
      cursor = current.end;
    }
    return result;
  }
  return `${MARKER}
${legacyThemeAliases(selector, "--pptx-", "--_pptx-")}
${rewrite(css)}`;
}
function pptxThemeValue(name) {
  const token = LEGACY_OFFICE_THEME_TOKENS[name];
  return `var(--pptx-${name}, var(${token}, ${chunk3CBZLIWH_cjs.OFFICE_TOKENS[token]}))`;
}

exports.LEGACY_OFFICE_THEME_TOKENS = LEGACY_OFFICE_THEME_TOKENS;
exports.installOfficeUiTheme = installOfficeUiTheme;
exports.installOfficeUiThemeFor = installOfficeUiThemeFor;
exports.legacyThemeBridge = legacyThemeBridge;
exports.pptxThemeValue = pptxThemeValue;
exports.withOfficeThemeCss = withOfficeThemeCss;
