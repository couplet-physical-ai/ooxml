import { LOOK_DARK_TOKENS, OFFICE_TOKENS, isDerivedToken, TOUCH } from './chunk-O2P4IQXC.js';

// src/look.ts
var OFFICE_LOOK_ATTRIBUTE = "data-office-look", OFFICE_LOOKS = ["default", "cards"], CARDS_SCOPE = ':where([data-office-look="cards"], [data-office-look="cards"] [data-office-theme])', CARDS_LOOK_PROPERTIES = {
  "--_office-look-menu-radius": "var(--office-radius-toolbar, 12px)",
  "--_office-look-menu-shadow": "var(--office-shadow-card-strong, 0 1px 3px rgb(60 64 67 / 30%), 0 4px 8px 3px rgb(60 64 67 / 15%))",
  "--_office-look-pill": "var(--office-radius-full, 999px)",
  // `currentColor` resolves where the property is used: a neutral tint of the text there.
  "--_office-look-pill-track": "color-mix(in srgb, currentColor 9%, transparent)",
  "--_office-look-control-radius": "var(--office-radius-control, 7px)",
  "--_office-look-heading-size": "var(--office-font-size, 13px)",
  "--_office-look-heading-height": "var(--office-pane-heading-height, 36px)"
}, CARDS_LOOK_CSS = `${CARDS_SCOPE} {
${Object.entries(CARDS_LOOK_PROPERTIES).map(([name, value2]) => `	${name}: ${value2};`).join(`
`)}
}
`;
function normalizeOfficeLook(value2) {
  return value2 === "cards" ? "cards" : "default";
}
function applyOfficeLook(element, look) {
  normalizeOfficeLook(look) === "default" ? element.removeAttribute(OFFICE_LOOK_ATTRIBUTE) : element.setAttribute(OFFICE_LOOK_ATTRIBUTE, "cards");
}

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
    let inherited = `var(${canonical}, ${OFFICE_TOKENS[canonical]})`, value2 = name === "primary-ink" ? `var(${prefix}primary, ${inherited})` : inherited;
    return `${privatePrefix}${name}: var(${prefix}${name}, ${value2});`;
  }).join(`
`)}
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
}, SHADCN_NAMES = [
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
  let token = LEGACY_OFFICE_THEME_TOKENS[name], fallbackName = SHADCN_FALLBACKS[name];
  return fallbackName ? [token, name, fallbackName] : [token, name];
});
function themeBridge(selector, map) {
  let lines = Object.entries(map).filter((entry) => !!entry[1]).map(([name, value2]) => `	${name}: ${value2};`);
  return `${selector} {
${lines.join(`
`)}
}
`;
}
function shadcnBridge(selector, prefix, options = {}) {
  let map = {};
  for (let [token, name, fallbackName] of SHADCN_NAMES) {
    let fallback = options.fallbacks?.[name], inner = fallbackName ? `var(${prefix}${fallbackName})` : fallback;
    map[token] = `var(${prefix}${name}${inner ? `, ${inner}` : ""})`;
  }
  return themeBridge(selector, { ...map, ...options.extra });
}

// src/building-block-styles.ts
var value = (name) => `var(${name}, ${OFFICE_TOKENS[name]})`, palette = {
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
  let names = product === "visio" ? {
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
  }, prefix = { docx: "--dve-", xlsx: "--xve-", visio: "--vv-", pptx: "--pptx-" }[product];
  return `:where([data-office-block][data-office-product="${product}"]) {
${Object.entries(palette).map(
    ([key, token]) => `--_office-block-${key}: var(${prefix}${names[key]}, ${value(token)});`
  ).join(`
`)}
}`;
}
var BUILDING_BLOCKS_CSS = `
:where([data-office-block]) {
${Object.entries(palette).map(([key, token]) => `--_office-block-${key}: ${value(token)};`).join(`
`)}
  box-sizing: border-box;
  color: var(--_office-block-foreground);
  background: var(--_office-block-surface);
  font-family: var(--_office-block-font);
  font-size: ${value("--office-font-size")};
  line-height: ${value("--office-line-height")};
}
${["docx", "xlsx", "visio", "pptx"].map(productAliases).join(`
`)}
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
var THEME_STYLE_ID = "office-ui-theme", DARK = `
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
${Object.entries(LOOK_DARK_TOKENS).map(([name, value2]) => `	${name}: ${value2};`).join(`
`)}`, LIGHT = Object.entries(OFFICE_TOKENS).filter(([name]) => !isDerivedToken(name)).map(([name, value2]) => `	${name}: ${value2};`).join(`
`), darkEntries = [...DARK.matchAll(/(--office-[\w-]+): ([^;]+);/g)].map(
  (match) => [match[1], match[2]]
), lightPalette = Object.fromEntries(
  darkEntries.map(([name]) => [name, OFFICE_TOKENS[name]])
), darkPalette = Object.fromEntries(darkEntries), modeCss = (selector, dark) => themeBridge(selector, {
  ...lightPalette,
  ...dark ? darkPalette : {},
  "--office-accent-foreground": OFFICE_TOKENS["--office-accent-foreground"]
}) + `${selector} { color-scheme: ${dark ? "dark" : "light"}; }`, CJK_UI_FONTS = {
  ja: '"Yu Gothic UI", "Meiryo UI", Meiryo, "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Noto Sans CJK JP", "Noto Sans JP"',
  ko: '"Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans CJK KR", "Noto Sans KR"',
  "zh-CN": '"Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "Noto Sans SC"'
}, CJK_LANG_SELECTORS = {
  ja: ':root:lang(ja), [lang|="ja"]',
  ko: ':root:lang(ko), [lang|="ko"]',
  "zh-CN": ':root:lang(zh-CN), :root:lang(zh-Hans), [lang|="zh-CN"], [lang|="zh-Hans"]'
}, LATIN_UI_FONTS = OFFICE_TOKENS["--office-font"].replace(/,\s*sans-serif$/, ""), CJK_FONT_CSS = Object.entries(CJK_UI_FONTS).map(
  ([lang, faces]) => `:where(${CJK_LANG_SELECTORS[lang]}) { --office-font: ${LATIN_UI_FONTS}, ${faces}, sans-serif; }`
).join(`
`), THEME_CSS = `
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
@media ${TOUCH} {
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
  let documentRoot = root.nodeType === 9;
  if (!documentRoot && !("host" in root)) return false;
  let doc = documentRoot ? root : root.ownerDocument, container = documentRoot ? root.head : root;
  if (!doc || !container) return false;
  if (!root.getElementById(THEME_STYLE_ID)) {
    let style = doc.createElement("style");
    style.id = THEME_STYLE_ID, style.textContent = THEME_CSS, container.append(style);
  }
  return true;
}
function installOfficeUiThemeRoots(host) {
  let installed = installOfficeUiTheme(host.ownerDocument), root = host.getRootNode();
  for (; root.nodeType === 11 && "host" in root; ) {
    let shadow = root;
    installed = installOfficeUiTheme(shadow) && installed, root = shadow.host.getRootNode();
  }
  return installed;
}
function installOfficeUiThemeFor(host) {
  let installed = installOfficeUiThemeRoots(host);
  return queueMicrotask(() => {
    installOfficeUiThemeRoots(host);
  }), installed;
}
function prepareOfficeUiBlock(host, kind, product) {
  host.setAttribute("data-office-block", kind), product && host.setAttribute("data-office-product", product), installOfficeUiThemeFor(host);
}

export { BUILDING_BLOCKS_CSS, CARDS_LOOK_CSS, CARDS_LOOK_PROPERTIES, CJK_UI_FONTS, LEGACY_OFFICE_THEME_TOKENS, OFFICE_LOOKS, OFFICE_LOOK_ATTRIBUTE, THEME_CSS, THEME_STYLE_ID, applyOfficeLook, installOfficeUiTheme, installOfficeUiThemeFor, legacyThemeAliases, legacyThemeBridge, normalizeOfficeLook, prepareOfficeUiBlock, shadcnBridge, themeBridge };
