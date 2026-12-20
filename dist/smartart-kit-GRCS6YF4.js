import { smartArtPlaceholder, diagramLabel, createSmartArtDialogShell } from './chunk-22NL5G6F.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { selectedDiagram } from './chunk-RGEZWTHL.js';
import { schema } from './chunk-QGWYIPRI.js';
import { dialogActions, onDialogDismiss, localizeDialog, setDialogOpen, isDialogOpen } from './chunk-3KBFP3ZH.js';
import { dialogButton } from './chunk-YWXTCBDD.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate, normalizeEditorLocale, translateTemplate } from './chunk-Z7YCQDRB.js';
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
import { SmartArtTextPaneController, smartArtColorsGalleryState, smartArtStylesGalleryState, defineSmartArtPicker } from './chunk-NZWQF7EA.js';
import './chunk-TTNA77S6.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { formatDocxDiagram, createDocxDiagram, insertedDiagramPartNames, changeDocxDiagramLayout, editDocxDiagram } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import { DEFAULT_GENERATED_DIAGRAM_SCHEME, findDiagramNativeColor, findDiagramNativeStyle, DIAGRAM_INSERT_PRESETS, DIAGRAM_INSERT_CATEGORIES } from 'ooxml-core/diagram/ui';
import { previewDocxDiagram, themeDrawing } from 'ooxml-core/docx/ui';

function replaceDiagram(view, pos, diagram) {
  let node = view.state.doc.nodeAt(pos);
  if (!view.editable || !node || node.type !== schema.nodes.image) return false;
  let tr = view.state.tr.setNodeMarkup(pos, void 0, {
    ...node.attrs,
    diagram: JSON.stringify(diagram)
  });
  return view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos)))), true;
}
function runDiagramEdit(view, edit) {
  let selected = selectedDiagram(view.state);
  if (!selected || !view.editable) return;
  let result = editDocxDiagram(selected.diagram, edit);
  if (result.changed)
    return replaceDiagram(view, selected.pos, result.diagram), result.nodeId ?? "";
}
function setDiagramNodeText(view, nodeId, text) {
  let selected = selectedDiagram(view.state);
  if (!selected || !view.editable) return false;
  let result = editDocxDiagram(selected.diagram, { kind: "text", nodeId, text });
  if (!result.changed) return false;
  let node = view.state.doc.nodeAt(selected.pos);
  if (!node) return false;
  let tr = view.state.tr.setNodeMarkup(selected.pos, void 0, {
    ...node.attrs,
    diagram: JSON.stringify(result.diagram)
  });
  return view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, selected.pos))), true;
}
function insertDiagram(view, image) {
  if (!view.editable || !image.diagram) return false;
  let node = schema.nodes.image.create({
    relId: "",
    partName: "",
    contentType: image.contentType,
    widthPx: image.widthPx,
    heightPx: image.heightPx,
    anchored: false,
    unsupported: "SmartArt",
    diagram: JSON.stringify(image.diagram)
  }), tr = view.state.tr.replaceSelectionWith(node, false), pos = tr.mapping.map(view.state.selection.from, -1), at = tr.doc.nodeAt(pos)?.type === schema.nodes.image ? pos : pos - 1;
  return tr.doc.nodeAt(at)?.type === schema.nodes.image && tr.setSelection(NodeSelection.create(tr.doc, at)), view.dispatch(closeHistory(tr.scrollIntoView())), true;
}
function createSmartArtDialog(restoreFocus, element = createSmartArtDialogShell()) {
  defineSmartArtPicker();
  let picker = document.createElement("office-ui-smartart-picker");
  picker.className = "dve-smartart-picker";
  let cancel = dialogButton("Cancel"), confirm = dialogButton("OK", true);
  element.append(picker, dialogActions(cancel, confirm));
  let locale = "en", onChoose, t = (key) => translate(locale, key), fill = () => {
    picker.labels = { categories: t("SmartArt categories"), layouts: t("SmartArt layouts") }, picker.categories = DIAGRAM_INSERT_CATEGORIES.map((category) => ({
      id: category.id,
      label: t(`smartart.category.${category.id}`),
      description: t(`smartart.description.${category.id}`)
    })), picker.layouts = DIAGRAM_INSERT_PRESETS.map((preset) => ({
      id: preset.layout,
      category: preset.category,
      label: t(`smartart.layout.${preset.layout}`),
      family: preset.family
    }));
  }, hide = () => {
    setDialogOpen(element, false), restoreFocus();
  }, submit = () => {
    let preset = DIAGRAM_INSERT_PRESETS.find((entry) => entry.layout === picker.value.layout), choose = onChoose;
    hide(), preset && choose && choose(preset);
  };
  return cancel.addEventListener("click", hide), confirm.addEventListener("click", submit), picker.addEventListener("office-smartart-activate", submit), onDialogDismiss(element, hide), {
    element,
    get isOpen() {
      return isDialogOpen(element);
    },
    open(choose, current) {
      onChoose = choose, fill(), localizeDialog(element, locale);
      let first = DIAGRAM_INSERT_PRESETS[0]?.layout ?? "";
      picker.value = { layout: current ?? first, items: [] }, setDialogOpen(element, true), picker.shadowRoot?.querySelector('[role="option"][tabindex="0"]')?.focus();
    },
    close: hide,
    setLocale(next) {
      locale = next;
    }
  };
}

// src/docx/smartart-controller.ts
var DEFAULT_SIZE = { width: 576, height: 336 }, serial = 0, xmlPart = (xml) => ({
  bytes: new TextEncoder().encode(xml),
  contentType: "application/xml"
}), SmartArtController = class {
  /**
   * `placed` holds the text pane and dialog elements the editor mounted before this module loaded
   * (`smartart-slot.ts`); the controller adopts them instead of creating its own.
   */
  constructor(host, placed = {}) {
    this.host = host;
    this.dialog = createSmartArtDialog(() => focusView(host.view()), placed.dialog), this.text = new SmartArtTextPaneController(
      document,
      {
        nodes: () => {
          let view = host.view();
          return view ? selectedDiagram(view.state)?.diagram.nodes : void 0;
        },
        edit: (edit) => {
          let view = host.view(), nodeId = view ? runDiagramEdit(view, edit) : void 0;
          return this.refocus && focusView(view), nodeId;
        },
        setText: (id, text) => {
          let view = host.view();
          view && setDiagramNodeText(view, id, text);
        },
        toggled: (open) => {
          host.refresh(), open || focusView(host.view());
        }
      },
      "dve-smartart-text-pane",
      placed.pane
    );
  }
  host;
  dialog;
  text;
  locale = "en";
  /** Whether the last pane edit came from a ribbon command (focus returns to the document). */
  refocus = false;
  get pane() {
    return this.text.pane;
  }
  get textPaneOpen() {
    return this.text.open;
  }
  /** Handles the SmartArt actions; returns false for everything else. */
  handle(action) {
    if (action.type === "smartArtFormat") {
      let view = this.host.view(), selected = view && selectedDiagram(view.state);
      if (view?.editable && selected) {
        let next = formatDocxDiagram(selected.diagram, action.change);
        next !== selected.diagram && replaceDiagram(view, selected.pos, next);
      }
      return true;
    }
    return action.type === "insertSmartArt" ? (this.host.view()?.editable && this.dialog.open((preset) => {
      this.insert(preset);
    }), true) : action.type !== "smartArt" ? false : (this.run(action.key), true);
  }
  run(key) {
    let view = this.host.view();
    if (!(!view || !selectedDiagram(view.state))) {
      if (key === "textPane") {
        this.text.setOpen(!this.text.open);
        return;
      }
      if (key === "changeLayout") {
        this.dialog.open((preset) => {
          this.relayout(preset);
        }, void 0);
        return;
      }
      this.refocus = true;
      try {
        this.text.runCommand(key);
      } finally {
        this.refocus = false;
      }
    }
  }
  async definitions() {
    return import('ooxml-core/diagram/builtin');
  }
  async insert(preset) {
    let view = this.host.view();
    if (view?.editable)
      try {
        let builtin2 = await this.definitions(), layoutId = builtin2.builtinLayoutIdForPreset(preset.layout);
        if (!layoutId)
          throw new Error(translate(this.locale, "The SmartArt layouts could not be loaded."));
        let width = Math.min(DEFAULT_SIZE.width, Math.max(96, this.host.contentWidth())), height = Math.round(DEFAULT_SIZE.height * width / DEFAULT_SIZE.width), partSuffix = `-dve-${Date.now().toString(36)}-${++serial}`, diagram = createDocxDiagram({
          layoutId,
          layoutSource: {
            layoutXml: builtin2.loadBuiltinSmartArtLayoutXml(layoutId),
            colorsXml: builtin2.BUILTIN_SMARTART_COLORS_XML,
            quickStyleXml: builtin2.BUILTIN_SMARTART_QUICK_STYLE_XML
          },
          family: preset.family,
          colorsId: builtin2.BUILTIN_SMARTART_COLORS_ID,
          quickStyleId: builtin2.BUILTIN_SMARTART_QUICK_STYLE_ID,
          // Word starts every shape empty, showing its "[Text]" placeholder.
          items: preset.defaultItems.map(() => ""),
          widthPx: width,
          heightPx: height,
          partSuffix
        }), names = insertedDiagramPartNames(partSuffix);
        this.host.stage(names.layout, xmlPart(builtin2.loadBuiltinSmartArtLayoutXml(layoutId))), this.host.stage(names.colors, xmlPart(builtin2.BUILTIN_SMARTART_COLORS_XML)), this.host.stage(names.quickStyle, xmlPart(builtin2.BUILTIN_SMARTART_QUICK_STYLE_XML)), insertDiagram(view, {
          relId: "",
          partName: "",
          contentType: "application/octet-stream",
          widthPx: width,
          heightPx: height,
          unsupported: "SmartArt",
          diagram
        }), this.text.select(diagram.nodes[0]?.id ?? null), focusView(view);
      } catch (error) {
        this.host.reportError(error instanceof Error ? error : new Error(String(error)));
      }
  }
  async relayout(preset) {
    let view = this.host.view(), selected = view && selectedDiagram(view.state), layoutPart = selected?.diagram.parts.layout?.partName;
    if (!(!view?.editable || !selected || !layoutPart))
      try {
        let builtin2 = await this.definitions(), layoutId = builtin2.builtinLayoutIdForPreset(preset.layout);
        if (!layoutId)
          throw new Error(translate(this.locale, "The SmartArt layouts could not be loaded."));
        let next = changeDocxDiagramLayout(
          selected.diagram,
          layoutId,
          preset.family,
          builtin2.loadBuiltinSmartArtLayoutXml(layoutId)
        );
        if (next === selected.diagram) return;
        this.host.stage(layoutPart, xmlPart(builtin2.loadBuiltinSmartArtLayoutXml(layoutId))), replaceDiagram(view, selected.pos, next), this.sync(), focusView(view);
      } catch (error) {
        this.host.reportError(error instanceof Error ? error : new Error(String(error)));
      }
  }
  /** Shows the text pane for the selected diagram while it is open. */
  sync() {
    this.text.sync();
  }
  setLocale(locale) {
    this.locale = locale, this.dialog.setLocale(locale), this.text.setLabels((key) => translate(locale, key));
  }
  /** A new document: no current node, and the text pane closed. */
  reset() {
    this.dialog.isOpen && this.dialog.close(), this.text.reset();
  }
};
var EMU_PER_PX = 9525, smartArtElement;
function registerSmartArt() {
  return typeof customElements > "u" ? Promise.resolve() : (smartArtElement ??= import('./smartart-DW4CDAI6.js').then(
    ({ defineSmartArt }) => defineSmartArt(),
    (error) => {
      throw smartArtElement = void 0, error;
    }
  ), smartArtElement);
}
function diagramNotes(diagram, report, themed, approximate, locale = "en") {
  let notes = [diagram.notice];
  for (let issue of diagram.issues) notes.push(`${issue.code}: ${issue.message}`);
  report?.approximatedGeometries?.length && notes.push(`Shapes drawn as rectangles: ${report.approximatedGeometries.join(", ")}.`), report?.approximatedFills?.length && notes.push(`Fills approximated: ${report.approximatedFills.join(", ")}.`);
  let counted = (n, key) => translateTemplate(locale, `smartart.note.${key}.${n === 1 ? "one" : "other"}`, { n });
  return report?.flattened3d && notes.push(counted(report.flattened3d, "flat3d")), report?.approximated3d && notes.push(counted(report.approximated3d, "approximate3d")), themed?.alphaDropped && notes.push("Transparent colours are drawn opaque."), themed?.unappliedTransforms.length && notes.push(`Colour transforms not applied: ${themed.unappliedTransforms.join(", ")}.`), notes.push(
    approximate ?? "Shown read-only from the saved drawing; not recomputed and not Word-identical."
  ), notes.filter(Boolean);
}
function renderSmartArtView(parts) {
  let { dom, info, panel, node, diagram, theme, locale, pictureResolver } = parts;
  registerSmartArt().catch(() => {
  });
  let themed, writeNotes = (report) => {
    let list = document.createElement("ul");
    for (let note of [
      ...diagramNotes(diagram, report, themed, approximate, locale),
      ...preview?.issues.map((issue) => `${issue.code}: ${issue.message}`) ?? []
    ]) {
      let item = document.createElement("li");
      item.textContent = translate(locale, note), list.append(item);
    }
    panel.replaceChildren(list), dom.title = diagram.notice;
  }, cached = (diagram.rendering === "cached-drawing" || diagram.rendering === "generated-drawing") && (diagram.drawing?.shapes.length ?? 0) > 0 ? diagram.drawing : void 0, preview = cached ? void 0 : previewDocxDiagram(diagram, theme), drawing = cached ?? preview?.drawing, approximate = cached ? void 0 : translate(locale, "Drawn with an approximate layout computed here; not Word-identical.");
  if (!drawing) {
    dom.classList.add("dve-smartart-box"), dom.insertBefore(smartArtPlaceholder(diagram), info), writeNotes();
    return;
  }
  dom.dataset.rendering = cached ? diagram.rendering : preview?.mode ?? "placeholder", themed = themeDrawing(drawing, theme);
  let element = document.createElement("office-ui-smartart");
  element.className = "dve-smartart-drawing", element.setAttribute("label", diagramLabel(node, diagram));
  let frameWidth = diagram.extentEmu.width / EMU_PER_PX, frameHeight = diagram.extentEmu.height / EMU_PER_PX;
  element.addEventListener("office-smartart-render", (event) => {
    let svg = element.shadowRoot?.querySelector("svg");
    svg && frameWidth > 0 && frameHeight > 0 && (svg.setAttribute("viewBox", `0 0 ${frameWidth} ${frameHeight}`), svg.setAttribute("preserveAspectRatio", "xMidYMid meet"), svg.style.height = "100%"), writeNotes(event.detail);
  }), writeNotes(), element.schemeColors = diagram.rendering === "generated-drawing" ? { ...DEFAULT_GENERATED_DIAGRAM_SCHEME, ...themed.schemeColors } : themed.schemeColors, element.schemeFonts = {
    ...theme?.fonts.major.latin ? { major: theme.fonts.major.latin } : {},
    ...theme?.fonts.minor.latin ? { minor: theme.fonts.minor.latin } : {}
  }, pictureResolver && (element.pictureResolver = pictureResolver), element.drawing = themed.drawing, dom.insertBefore(element, info);
}
var loaded, loading, builtin = () => loading ??= import('ooxml-core/diagram/builtin').then((module) => loaded = module);
function pickSmartArtFormat(gallery, kind, itemId) {
  let entry = kind === "colors" ? findDiagramNativeColor(itemId) : findDiagramNativeStyle(itemId);
  if (!entry) return;
  let apply = ({ builtinSmartArtFormatChange }) => emit(gallery, "ribbon-action", {
    type: "smartArtFormat",
    change: builtinSmartArtFormatChange(kind, entry.uniqueId)
  });
  loaded ? apply(loaded) : builtin().then(apply);
}
function syncSmartArtFormatGalleries(root, disabled, colorsId, styleId) {
  disabled === false && !loaded && builtin().catch(() => {
  });
  let locale = normalizeEditorLocale(root.dataset.editorLocale), t = (key) => translate(locale, key);
  for (let gallery of root.querySelectorAll("[data-smartart-format]")) {
    let state = gallery.dataset.smartartFormat === "colors" ? smartArtColorsGalleryState({}, colorsId, t) : smartArtStylesGalleryState(void 0, styleId, t);
    gallery.state = {
      ...state,
      moreLabel: state.label,
      disabled: disabled ?? gallery.state?.disabled ?? false
    };
  }
}

export { SmartArtController, pickSmartArtFormat, registerSmartArt, renderSmartArtView, syncSmartArtFormatGalleries };
