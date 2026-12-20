import { WORD_DESIGN_DEFAULT } from './chunk-LWXPNR6X.js';
import { downloadBytes } from './chunk-73XQRWYU.js';
import './chunk-LLGB4QNL.js';
import { createDialogShell, onDialogDismiss, dialogActions, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { canEditDesign } from './chunk-QXQX7BJN.js';
import { dialogButton, numberInput, selectOf, labelled } from './chunk-YWXTCBDD.js';
import './chunk-PRM37JPW.js';
import './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import { mountPopover, closeRibbonPopover } from './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { translate, localeOf } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import { alertDialog } from './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { designSpacing, parseWordDesignSchemes, designTheme, DESIGN_COLOR_SLOTS, DESIGN_SPACING, designColors, wordDesignDefaults, editDocumentDesign, styleCatalogsOf, sameWordDesignScheme, MAX_WORD_DESIGN_SCHEMES, wordThemeXml } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import { resolveDrawingColor, loadThemePackage } from 'ooxml-core/drawingml';
import { cssFontStack } from 'ooxml-core/docx/layout';

function applyDesignEdit(core, edit) {
  let view = core.view;
  if (!view || !canEditDesign(core)) return false;
  let model = core.model, next = editDocumentDesign(model, edit), key = edit.kind === "spacing" ? "styleCatalogs" : "documentTheme", value = edit.kind === "spacing" ? styleCatalogsOf(next) : next.theme;
  return JSON.stringify(value) === JSON.stringify(view.state.doc.attrs[key]) ? false : (view.dispatch(closeHistory(view.state.tr).setDocAttribute(key, value)), true);
}
var colorLabels = {
  lt1: "design.light1",
  dk1: "design.dark1",
  lt2: "design.light2",
  dk2: "design.dark2",
  accent1: "design.accent1",
  accent2: "design.accent2",
  accent3: "design.accent3",
  accent4: "design.accent4",
  accent5: "design.accent5",
  accent6: "design.accent6",
  hlink: "design.hyperlink",
  folHlink: "design.followedHyperlink"
}, customTitles = {
  colors: "design.customColors",
  fonts: "design.customFonts",
  spacing: "design.customSpacing"
};
function textInput(value) {
  let input = document.createElement("input");
  return input.type = "text", input.maxLength = 100, input.value = value.slice(0, 100), input;
}
function namedFields(core, kind, scheme) {
  let theme = designTheme(core.model.theme), name = textInput(scheme?.name ?? translate(core.locale, "Custom")), fields = [labelled("design.schemeName", name)];
  if (kind === "fonts") {
    let loaded = scheme?.kind === "fonts" ? scheme : void 0, major = textInput(loaded?.majorFont ?? theme.fonts.major.latin ?? "Calibri Light"), minor = textInput(loaded?.minorFont ?? theme.fonts.minor.latin ?? "Calibri");
    return fields.push(labelled("design.headingFont", major), labelled("design.bodyFont", minor)), {
      fields,
      read: () => {
        let values = [name, major, minor].map((input) => input.value.trim()), [nameValue, majorFont, minorFont] = values;
        if (nameValue && majorFont && minorFont && values.every((value) => value.length <= 100))
          return { kind, name: nameValue, majorFont, minorFont };
      }
    };
  }
  let colors = {
    ...designColors(),
    ...scheme?.kind === "colors" ? scheme.colors : theme.colors
  }, controls = DESIGN_COLOR_SLOTS.map((slot) => {
    let input = document.createElement("input");
    return input.type = "color", input.value = `#${colors[slot]?.replace(/^#/, "") ?? "000000"}`, fields.push(labelled(colorLabels[slot], input)), { slot, input };
  });
  return {
    fields,
    read: () => {
      let value = name.value.trim();
      if (value && value.length <= 100)
        return {
          kind,
          name: value,
          colors: Object.fromEntries(
            controls.map(({ slot, input }) => [slot, input.value.slice(1).toUpperCase()])
          )
        };
    }
  };
}
function spacingFields(spacing) {
  let before = numberInput(0, 1584, 0.05), after = numberInput(0, 1584, 0.05), rule = selectOf([
    ["auto", "Multiple"],
    ["exact", "Exactly"],
    ["atLeast", "At least"]
  ]), line = numberInput(0.01, 132, 0.01), label = labelled("design.lines", line), currentRule = spacing.rule, updateUnits = () => {
    let auto = rule.value === "auto", key = auto ? "design.lines" : "design.linePoints";
    label.firstElementChild?.replaceChildren(key), line.dataset.localearialabel = key, line.max = auto ? "132" : "1584", line.min = auto ? "0.01" : "0.05", line.step = auto ? "any" : "0.05";
  };
  return before.value = String(spacing.before / 20), after.value = String(spacing.after / 20), rule.value = spacing.rule, line.value = String(spacing.line / (spacing.rule === "auto" ? 240 : 20)), updateUnits(), rule.addEventListener("change", () => {
    currentRule === "auto" && rule.value !== "auto" && (line.value = "12"), currentRule !== "auto" && rule.value === "auto" && (line.value = "1"), currentRule = rule.value === "exact" || rule.value === "atLeast" ? rule.value : "auto", updateUnits();
    let dialog = rule.closest("office-ui-dialog");
    dialog && dialog.dataset.editorLocale && localizeDialog(dialog, localeOf(dialog));
  }), {
    fields: [
      labelled("design.beforePoints", before),
      labelled("design.afterPoints", after),
      labelled("Line spacing", rule),
      label
    ],
    read: () => {
      if ([before, after, line].every((input) => input.value !== "" && input.validity.valid))
        return {
          kind: "spacing",
          spacing: {
            before: Math.round(before.valueAsNumber * 20),
            after: Math.round(after.valueAsNumber * 20),
            line: Math.round(line.valueAsNumber * (currentRule === "auto" ? 240 : 20)),
            rule: currentRule
          }
        };
    }
  };
}
function openDesignDialog(core, anchor, kind, apply, existing) {
  let root = anchor.getRootNode();
  if (!(root instanceof ShadowRoot)) return;
  let element = createDialogShell(
    kind === "default" ? "Set as Default" : customTitles[kind],
    "dve-format-dialog dve-design-dialog"
  );
  element.dataset.editorLocale = core.locale;
  let cancel = dialogButton("Cancel"), ok = dialogButton(kind === "default" ? "OK" : "Save", true), close = () => {
    setDialogOpen(element, false), element.remove(), anchor.focus();
  }, form = kind === "default" ? void 0 : kind === "spacing" ? spacingFields(designSpacing(core.model)) : namedFields(core, kind, existing?.scheme);
  if (form) element.append(...form.fields);
  else {
    let message = document.createElement("p");
    message.textContent = "design.confirmDefault", element.append(message);
  }
  let refresh = () => {
    ok.disabled = !canEditDesign(core) || !!(form && !form.read());
  };
  element.addEventListener("input", refresh), element.addEventListener("change", refresh), cancel.addEventListener("click", close), ok.addEventListener("click", () => {
    let value = form?.read();
    !canEditDesign(core) || form && !value || apply(value) !== false && close();
  }), onDialogDismiss(element, close);
  let actions = dialogActions(cancel, ok);
  if (existing) {
    let remove = dialogButton("Delete");
    remove.addEventListener("click", () => {
      if (!canEditDesign(core)) return;
      let generation = core.loadGeneration, confirmation = createDialogShell("design.deleteSchemeTitle", "dve-format-dialog"), message = document.createElement("p");
      message.textContent = translate(core.locale, "design.deleteSchemeMessage").replace(
        "{name}",
        () => existing.scheme.name
      );
      let keep = dialogButton("Cancel"), confirm = dialogButton("Delete", true), dismiss = () => {
        setDialogOpen(confirmation, false), confirmation.remove(), remove.focus();
      };
      keep.addEventListener("click", dismiss), confirm.addEventListener("click", () => {
        dismiss(), element.isConnected && generation === core.loadGeneration && canEditDesign(core) && existing.remove() && close();
      }), onDialogDismiss(confirmation, dismiss), confirmation.append(message, dialogActions(keep, confirm)), localizeDialog(confirmation, core.locale), root.append(confirmation), setDialogOpen(confirmation, true);
    }), actions.prepend(remove);
  }
  element.append(actions), localizeDialog(element, core.locale), root.append(element), refresh(), setDialogOpen(element, true);
}
function readDesignSchemes(core) {
  try {
    return parseWordDesignSchemes(core.wordDesignPreferences?.schemes?.read());
  } catch {
    return [];
  }
}
function changeDesignScheme(core, previous, next) {
  let store = core.wordDesignPreferences?.schemes;
  if (!store) return false;
  try {
    let schemes = parseWordDesignSchemes(store.read()), index = previous ? schemes.findIndex((item) => sameWordDesignScheme(item, previous)) : -1;
    if (previous && index < 0) throw new Error();
    if (next) {
      let [parsed] = parseWordDesignSchemes([next]);
      if (!parsed || schemes.some((item, at) => at !== index && sameWordDesignScheme(item, parsed)) || index < 0 && schemes.length >= MAX_WORD_DESIGN_SCHEMES)
        throw new Error();
      index < 0 ? schemes.push(parsed) : schemes[index] = parsed;
    } else index >= 0 && schemes.splice(index, 1);
    return store.write(schemes), !0;
  } catch {
    return core.host.reportError(translate(core.locale, "design.schemeError")), false;
  }
}
function warnAboutPictureFills(core, root) {
  alertDialog({
    title: translate(core.locale, "design.themePictureWarningTitle"),
    message: translate(core.locale, "design.themePictureWarning"),
    confirmLabel: translate(core.locale, "OK"),
    host: root
  });
}
function browseTheme(core, anchor) {
  let root = anchor.getRootNode();
  if (!(root instanceof ShadowRoot)) return;
  let generation = core.loadGeneration, input = document.createElement("input");
  input.type = "file", input.accept = ".thmx", input.hidden = true, input.setAttribute("aria-label", translate(core.locale, "design.browseThemes")), root.querySelector("input[data-theme-picker]")?.remove(), input.dataset.themePicker = "", input.addEventListener("cancel", () => input.remove(), { once: true }), input.addEventListener(
    "change",
    async () => {
      let file = input.files?.[0];
      if (input.remove(), !!file)
        try {
          let { MAX_THEME_PACKAGE_BYTES, readThemePackage } = await loadThemePackage();
          if (file.size > MAX_THEME_PACKAGE_BYTES) throw new Error();
          let fallback = !1, theme = await readThemePackage(await file.arrayBuffer(), {
            onWarning: () => {
              fallback = !0;
            }
          });
          generation === core.loadGeneration && anchor.isConnected && (applyDesignEdit(core, { kind: "importTheme", theme }), fallback && warnAboutPictureFills(core, root));
        } catch {
          generation === core.loadGeneration && core.host.reportError(translate(core.locale, "design.importError"));
        }
    },
    { once: true }
  ), root.append(input), input.click();
}
function saveTheme(core, anchor) {
  let root = anchor.getRootNode();
  if (!(root instanceof ShadowRoot)) return;
  let theme = designTheme(core.model.theme), generation = core.loadGeneration, dialog = createDialogShell("design.saveTheme", "dve-format-dialog dve-design-dialog"), input = document.createElement("input");
  input.type = "text", input.maxLength = 100, input.value = (theme.name || translate(core.locale, "Custom")).slice(0, 100);
  let cancel = dialogButton("Cancel"), save = dialogButton("Save", true), close = () => {
    setDialogOpen(dialog, false), dialog.remove(), anchor.focus();
  }, name = () => input.value.trim().replace(/\p{Cc}|[<>:"/\\|?*]/gu, "").replace(/\.thmx$/iu, "").replace(/[. ]+$/u, "");
  input.addEventListener("input", () => {
    save.disabled = !name();
  }), save.disabled = !name(), cancel.addEventListener("click", close), save.addEventListener("click", async () => {
    let themeName = name();
    if (!(!themeName || !canEditDesign(core) || generation !== core.loadGeneration)) {
      close();
      try {
        let { themeSchemeMedia, writeThemePackage } = await loadThemePackage(), fallback = !1;
        downloadBytes(
          await writeThemePackage(wordThemeXml({ ...theme, name: themeName }), {
            media: themeSchemeMedia(theme.formatScheme),
            onWarning: () => {
              fallback = !0;
            }
          }),
          `${themeName}.thmx`
        ), fallback && anchor.isConnected && warnAboutPictureFills(core, root);
      } catch {
        core.host.reportError(translate(core.locale, "design.exportError"));
      }
    }
  }), onDialogDismiss(dialog, close), dialog.append(labelled("design.schemeName", input), dialogActions(cancel, save)), localizeDialog(dialog, core.locale), root.append(dialog), setDialogOpen(dialog, true);
}
function effectsSample(styles, accent) {
  let preview = document.createElement("span");
  preview.className = "dve-design-effects";
  let px = (emu = 0) => Math.min(8, Math.max(0, emu / 9525));
  for (let style of styles.slice(0, 3)) {
    let shape = document.createElement("span");
    shape.style.backgroundColor = accent;
    let shadows = [];
    for (let effect of style.effects?.effects ?? []) {
      let paint = "color" in effect && effect.color ? resolveDrawingColor(effect.color, { scheme: () => accent }) : void 0, color = paint ? `color-mix(in srgb, ${paint.hex} ${paint.alpha * 100}%, transparent)` : "#0006";
      switch (effect.kind) {
        case "outerShadow":
        case "innerShadow": {
          let angle = (effect.directionAngle ?? 54e5) / 108e5 * Math.PI, distance = px(effect.distanceEmu), x = Math.cos(angle) * distance, y = Math.sin(angle) * distance;
          shadows.push(
            `${effect.kind === "innerShadow" ? "inset " : ""}${x.toFixed(2)}px ${y.toFixed(2)}px ${px(effect.blurRadiusEmu)}px ${color}`
          );
          break;
        }
        case "glow":
          shadows.push(`0 0 ${px(effect.radiusEmu)}px 1px ${color}`);
          break;
        case "softEdge":
        case "blur":
          shape.style.filter = `blur(${px(effect.radiusEmu) / 2}px)`;
          break;
        case "reflection":
          shape.classList.add("dve-design-reflection");
          break;
      }
    }
    shape.style.boxShadow = shadows.join(", "), preview.append(shape);
  }
  return preview;
}

// src/docx/design-gallery-entries.ts
var spacingLabels = {
  none: "design.none",
  compact: "design.compact",
  tight: "design.tight",
  open: "design.open",
  relaxed: "design.relaxed",
  double: "design.double"
};
function swatches(colors) {
  let strip = document.createElement("span");
  strip.className = "dve-design-swatches";
  for (let color of colors) {
    let sample = document.createElement("span");
    sample.style.backgroundColor = `#${color}`, strip.append(sample);
  }
  return strip;
}
function fontSample(major, minor) {
  let block = document.createElement("span");
  block.className = "dve-design-fonts";
  for (let family of [major, minor]) {
    let face = document.createElement("span");
    face.style.fontFamily = cssFontStack(family), face.textContent = "Aa", block.append(face);
  }
  return block;
}
function spacingSample(spacing) {
  let block = document.createElement("span");
  block.className = "dve-design-spacing";
  for (let width of [18, 14, 18, 11]) {
    let line = document.createElement("span");
    line.style.width = `${width}px`, block.append(line);
  }
  return block.style.rowGap = `${Math.max(2, spacing.line / 100)}px`, block.children[2]?.classList.add("dve-design-paragraph"), block.style.setProperty("--dve-design-after", `${spacing.after / 80}px`), block;
}
function designEntries(core, kind, {
  DOCUMENT_THEME_CATALOGUE,
  THEME_COLOR_PRESETS,
  THEME_FONT_PRESETS,
  THEME_EFFECT_PRESETS,
  sameThemeFormatScheme
}) {
  let theme = designTheme(core.model.theme), say = (key) => translate(core.locale, key), sameColors = (colors) => DESIGN_COLOR_SLOTS.every(
    (slot) => theme.colors[slot]?.replace(/^#/, "").toUpperCase() === colors[slot]
  ), sameFonts = (preset) => theme.fonts.major.latin === preset.majorFont && theme.fonts.minor.latin === preset.minorFont;
  switch (kind) {
    case "theme":
      return DOCUMENT_THEME_CATALOGUE.map(({ id, label, ...preset }) => {
        let preview = fontSample(preset.majorFont, preset.minorFont);
        return preview.append(swatches(preset.colors.slice(4, 10))), {
          label,
          edit: { kind, name: label, ...preset },
          preview,
          active: (theme.name === label || (id === "office" || id === "office-2013-2022") && theme.name === "Office Theme") && sameFonts(preset) && sameColors(designColors(preset.colors))
        };
      });
    case "colors":
      return THEME_COLOR_PRESETS.map(({ id, label, colors }) => ({
        label: id === "grayscale" ? say("design.grayscale") : id === "green" ? say("design.green") : id === "blue-warm" ? say("design.blueWarm") : label,
        edit: { kind, name: label, colors: designColors(colors) },
        preview: swatches(colors.slice(4, 10)),
        active: sameColors(designColors(colors))
      }));
    case "fonts":
      return THEME_FONT_PRESETS.map(({ id: _id, label, ...preset }) => ({
        label,
        edit: { kind, name: label, ...preset },
        active: sameFonts(preset) && (!theme.fontSchemeName || theme.fontSchemeName === label),
        preview: fontSample(preset.majorFont, preset.minorFont)
      }));
    case "effects": {
      let raw = theme.colors.accent1 ?? "", accent = /^#?[0-9a-f]{6}$/i.test(raw) ? `#${raw.replace(/^#/, "")}` : "#4472C4", current = theme.formatScheme, choices = THEME_EFFECT_PRESETS.map(({ name, formatScheme }) => ({
        label: say(`design.effect.${name}`),
        edit: { kind: "formatScheme", formatScheme },
        preview: effectsSample(formatScheme.effectStyles, accent),
        active: !!(current && sameThemeFormatScheme(current, formatScheme))
      }));
      return choices.push({
        label: say("design.effect.Grunge Texture"),
        preview: document.createElement("span"),
        active: false,
        unavailable: say("design.grungeUnavailable")
      }), current && !choices.some((entry) => entry.active) && choices.unshift({
        label: say("design.currentEffects"),
        edit: { kind: "formatScheme", formatScheme: current },
        preview: effectsSample(current.effectStyles, accent),
        active: true
      }), choices;
    }
    case "spacing": {
      let current = designSpacing(core.model);
      return Object.entries(spacingLabels).flatMap(([id, label]) => {
        if (!Object.hasOwn(DESIGN_SPACING, id)) return [];
        let spacing = DESIGN_SPACING[id];
        return [
          {
            label: say(label),
            edit: { kind, spacing },
            preview: spacingSample(spacing),
            active: current.before === spacing.before && current.after === spacing.after && current.line === spacing.line && current.rule === spacing.rule
          }
        ];
      });
    }
  }
}
function customEntry(core, scheme) {
  let theme = designTheme(core.model.theme), active = scheme.kind === "colors" ? theme.colorSchemeName === scheme.name && DESIGN_COLOR_SLOTS.every((slot) => theme.colors[slot] === scheme.colors[slot]) : theme.fontSchemeName === scheme.name && theme.fonts.major.latin === scheme.majorFont && theme.fonts.minor.latin === scheme.minorFont, preview = scheme.kind === "colors" ? swatches(DESIGN_COLOR_SLOTS.slice(4, 10).map((slot) => scheme.colors[slot] ?? "000000")) : fontSample(scheme.majorFont, scheme.minorFont);
  return { label: scheme.name, edit: scheme, preview, active };
}

// raw-css:src/docx/design-gallery.css?raw
var design_gallery_default = `.dve-design-menu {
	max-height: min(55vh, 360px);
	overflow: auto;
}
.dve-design-menu button > span[aria-hidden='true'] {
	flex: 0 0 auto;
}
.dve-design-swatches,
.dve-design-effects,
.dve-design-fonts {
	display: inline-flex;
	gap: 2px;
	align-items: center;
	min-width: 46px;
}
.dve-design-swatches span,
.dve-design-effects span {
	display: inline-block;
	width: 9px;
	height: 12px;
	border: 1px solid var(--line);
	border-radius: 2px;
}
.dve-design-effects span {
	width: 12px;
}
.dve-design-effects .dve-design-reflection {
	-webkit-box-reflect: below 1px linear-gradient(transparent 55%, #0005);
}
.dve-design-group-label {
	color: var(--muted);
	font-weight: 600;
	padding: 6px 10px;
}
.dve-design-theme-grid {
	display: grid;
	grid-template-columns: repeat(var(--dve-design-theme-columns), minmax(0, 1fr));
	width: min(320px, calc(100vw - 20px));
}
.dve-design-theme-grid .dve-design-group-label {
	grid-column: 1 / -1;
}
.dve-design-theme-grid button {
	flex-direction: column;
	gap: 3px;
	text-align: center;
}
.dve-design-theme-grid .dve-design-fonts {
	flex-wrap: wrap;
	justify-content: center;
}
.dve-design-fonts {
	gap: 5px;
	font-size: 14px;
}
.dve-design-spacing {
	display: inline-grid;
	width: 30px;
	justify-items: start;
}
.dve-design-spacing span {
	height: 1px;
	background: currentColor;
}
.dve-design-spacing .dve-design-paragraph {
	margin-top: var(--dve-design-after);
}
`;

// src/docx/design-gallery.ts
var themeColumns = 3;
function applySavedDesignEffect(core, theme) {
  let view = core.view;
  if (view) {
    view.dispatch(
      view.state.tr.setDocAttribute("documentTheme", theme).setMeta("addToHistory", false).setMeta(WORD_DESIGN_DEFAULT, true)
    );
    return;
  }
  core.model = { ...core.model, theme };
  let state = core.detachedState;
  state && (core.detachedState = state.apply(state.tr.setDocAttribute("documentTheme", theme)));
}
function saveDefault(core, presets) {
  if (!(!core.wordDesignPreferences || !canEditDesign(core)))
    try {
      let current = core.model.theme?.formatScheme, preset = current && presets.THEME_EFFECT_PRESETS.find(
        ({ formatScheme }) => presets.sameThemeFormatScheme(formatScheme, current)
      ), defaults = wordDesignDefaults(core.model, preset?.name);
      if (!defaults) throw new Error(translate(core.locale, "design.defaultError"));
      core.wordDesignPreferences.write(defaults);
    } catch {
      core.host.reportError(translate(core.locale, "design.defaultError"));
    }
}
function appendItem(menu, label, choose, entry) {
  let item = document.createElement("button");
  item.type = "button", item.setAttribute("aria-label", label), item.setAttribute("role", entry ? "menuitemradio" : "menuitem"), entry ? (item.setAttribute("aria-checked", String(entry.active)), entry.unavailable && (item.setAttribute("aria-disabled", "true"), item.setAttribute("aria-description", entry.unavailable), item.title = entry.unavailable), entry.preview.setAttribute("aria-hidden", "true"), item.append(entry.preview)) : item.className = "gallery-command";
  let text = document.createElement("span");
  return text.className = "gallery-name", text.textContent = label, item.append(text), entry?.unavailable || item.addEventListener("click", choose), menu.append(item), item;
}
function galleryGroup(menu, name) {
  let group = document.createElement("div");
  group.setAttribute("role", "group"), group.setAttribute("aria-label", name);
  let title = document.createElement("div");
  return title.className = "dve-design-group-label", title.textContent = name, title.setAttribute("aria-hidden", "true"), group.append(title), menu.append(group), group;
}
function openDocumentDesign(core, anchor, kind, presets) {
  if (!canEditDesign(core)) return;
  if (kind === "default") {
    openDesignDialog(core, anchor, kind, () => saveDefault(core, presets));
    return;
  }
  let menu = document.createElement("div");
  menu.className = "ribbon-popover ribbon-gallery-menu dve-design-menu", menu.setAttribute("role", "menu"), menu.setAttribute("aria-label", anchor.getAttribute("aria-label") ?? "");
  let style = document.createElement("style");
  style.textContent = design_gallery_default, menu.append(style);
  let pick = (apply) => {
    closeRibbonPopover(), anchor.focus(), apply();
  }, say = (key) => translate(core.locale, key), items = [], pickEntry = (group, entry) => items.push(
    appendItem(
      group,
      entry.label,
      () => {
        let { edit } = entry;
        edit && pick(() => applyDesignEdit(core, edit));
      },
      entry
    )
  );
  if (kind === "colors" || kind === "fonts") {
    let saved = readDesignSchemes(core).filter((scheme) => scheme.kind === kind);
    if (saved.length) {
      let group = galleryGroup(menu, say("Custom"));
      for (let scheme of saved) pickEntry(group, customEntry(core, scheme));
      let manage = galleryGroup(menu, say("design.manageSchemes"));
      for (let scheme of saved)
        items.push(
          appendItem(
            manage,
            say("design.editScheme").replace("{name}", () => scheme.name),
            () => pick(
              () => openDesignDialog(core, anchor, kind, (edit) => saveScheme(edit, scheme), {
                scheme,
                remove: () => changeDesignScheme(core, scheme, void 0)
              })
            )
          )
        );
    }
  }
  function saveScheme(edit, previous) {
    return !edit || (edit.kind === "colors" || edit.kind === "fonts") && core.wordDesignPreferences?.schemes && !changeDesignScheme(core, previous, edit) ? false : (applyDesignEdit(core, edit), true);
  }
  let builtIn = kind === "theme" || kind === "colors" || kind === "fonts" ? galleryGroup(menu, kind === "theme" ? "Office" : say("design.builtIn")) : menu;
  kind === "theme" && (builtIn.classList.add("dve-design-theme-grid"), builtIn.style.setProperty("--dve-design-theme-columns", String(themeColumns)));
  for (let entry of designEntries(core, kind, presets)) pickEntry(builtIn, entry);
  let gridSize = kind === "theme" ? items.length : 0;
  kind === "theme" && items.push(
    appendItem(menu, say("design.browseThemes"), () => pick(() => browseTheme(core, anchor))),
    appendItem(menu, say("design.saveTheme"), () => pick(() => saveTheme(core, anchor)))
  ), (kind === "colors" || kind === "fonts" || kind === "spacing") && items.push(
    appendItem(
      menu,
      translate(core.locale, customTitles[kind]),
      () => pick(() => openDesignDialog(core, anchor, kind, saveScheme))
    )
  ), menu.addEventListener("keydown", (event) => {
    let at = items.findIndex((item) => item === event.target), vertical = event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0;
    if (vertical && at >= 0 && at < gridSize) {
      event.preventDefault();
      let row = Math.floor(at / themeColumns) + vertical, destination = row < 0 ? items.length - 1 : row * themeColumns >= gridSize ? gridSize : Math.min(at + vertical * themeColumns, gridSize - 1);
      items[destination]?.focus();
      return;
    }
    let next = {
      ArrowDown: at + 1,
      ArrowUp: at - 1,
      ArrowRight: at + 1,
      ArrowLeft: at - 1,
      Home: 0,
      End: items.length - 1
    }[event.key];
    next !== void 0 && (event.preventDefault(), items[(next + items.length) % items.length]?.focus());
  }), mountPopover(anchor, menu, anchor) && (items.find((item) => item.getAttribute("aria-checked") === "true") ?? items[0])?.focus();
}

export { applySavedDesignEffect, openDocumentDesign };
