import { selectionBlocks, insertGlossaryEntry } from './chunk-G5LC62Z7.js';
import './chunk-GWHIL5QU.js';
import './chunk-K4FGM2B5.js';
import './chunk-FYS4BTHB.js';
import { newPicturePartName } from './chunk-MXVJ7MH6.js';
import './chunk-PHLBU5RE.js';
import './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import { focusView } from './chunk-PZBPXGA7.js';
import './chunk-SSC5GBMW.js';
import { schema } from './chunk-QGWYIPRI.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import { isHeaderFooterDesign, fieldProperties, glossaryEntryKey, webVideoPosterPng, webVideoImage, signatureLineImage, SIGNATURE_LINE_SIZE_PT, signatureLinePlaceholderPng } from 'ooxml-core/docx';
import { editorFields } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';

var PNG = "image/png";
function insertImage(view, image) {
  let node = schema.nodes.image.create({
    relId: "",
    partName: image.partName,
    contentType: image.contentType,
    widthPx: image.widthPx,
    heightPx: image.heightPx,
    altText: image.altText ?? null,
    signatureLine: image.signatureLine ? JSON.stringify(image.signatureLine) : null,
    webVideo: image.webVideo ? JSON.stringify(image.webVideo) : null
  });
  return view.dispatch(view.state.tr.replaceSelectionWith(node, false).scrollIntoView()), true;
}
function signaturePicture(spec) {
  let width = SIGNATURE_LINE_SIZE_PT.width * 2, height = SIGNATURE_LINE_SIZE_PT.height * 2, canvas = typeof document > "u" ? void 0 : document.createElement("canvas"), context = canvas?.getContext?.("2d");
  if (!canvas || !context || typeof canvas.toDataURL != "function")
    return signatureLinePlaceholderPng();
  canvas.width = width, canvas.height = height;
  let named = !!(spec.suggestedSigner || spec.suggestedSignerTitle), base = Math.round(height * (named ? 0.58 : 0.72));
  context.strokeStyle = "#5a5a5a", context.fillStyle = "#5a5a5a", context.lineWidth = 3, context.beginPath(), context.moveTo(14, base - 40), context.lineTo(42, base - 12), context.moveTo(42, base - 40), context.lineTo(14, base - 12), context.stroke(), context.lineWidth = 2, context.beginPath(), context.moveTo(8, base), context.lineTo(width - 8, base), context.stroke(), context.textBaseline = "top";
  let y = base + 8;
  for (let [text, font] of [
    [spec.suggestedSigner, "bold 22px sans-serif"],
    [spec.suggestedSignerTitle, "20px sans-serif"]
  ])
    text && (context.font = font, context.fillText(text, 10, y, width - 20), y += 28);
  let prefix = "data:image/png;base64,", encoded = canvas.toDataURL(PNG);
  return encoded.startsWith(prefix) ? Uint8Array.from(atob(encoded.slice(prefix.length)), (char) => char.charCodeAt(0)) : signatureLinePlaceholderPng();
}
function insertSignatureLine(view, spec, stage, altText) {
  if (!view.editable) return false;
  let partName = stage(signaturePicture(spec), PNG), done = insertImage(view, signatureLineImage(spec, { partName, contentType: PNG }, altText));
  return focusView(view), done;
}
function insertWebVideo(view, spec, stage, altText) {
  if (!view.editable) return false;
  let partName = stage(webVideoPosterPng(), PNG), done = insertImage(view, webVideoImage(spec, { partName, contentType: PNG }, altText));
  return focusView(view), done;
}

// src/docx/insert-parts-host.ts
function createInsertPartsHost(core) {
  let stage = (bytes, contentType) => {
    let media = core.collab.yjs?.media, partName = media?.partName(contentType) ?? newPicturePartName(contentType), part = { bytes, contentType };
    return media?.publish(partName, part), core.inserts.pendingMedia.set(partName, part), partName;
  }, view = () => core.targetView(), editable = () => !!view()?.editable && core.canEditBody() && !core.loading && !core.readOnly, setGlossary = (entries) => {
    let { glossary: _previous, ...rest } = core.model;
    core.model = entries.length ? { ...rest, glossary: entries } : rest, core.notifyChange(), core.refreshControls();
  }, reportStoreError = () => emit(
    core.element,
    "document-warning",
    translate(core.locale, "The shared building blocks could not be saved.")
  );
  return {
    editable,
    focus: () => focusView(view()),
    glossary: () => core.model.glossary ?? [],
    saveGlossaryEntry(entry) {
      if (core.collab.active) return;
      let key = glossaryEntryKey(entry);
      setGlossary([
        ...(core.model.glossary ?? []).filter((item) => glossaryEntryKey(item) !== key),
        entry
      ]);
    },
    removeGlossaryEntry(key) {
      core.collab.active || setGlossary((core.model.glossary ?? []).filter((item) => glossaryEntryKey(item) !== key));
    },
    insertEntry(entry) {
      let target = view();
      target && insertGlossaryEntry(target, core.model, entry), focusView(target);
    },
    selectionBlocks() {
      let target = view();
      return core.collab.active || !target ? void 0 : selectionBlocks(target, core.model);
    },
    insertSignatureLine(spec) {
      let target = view();
      target && insertSignatureLine(
        target,
        spec,
        stage,
        translate(core.locale, "Signature line")
      );
    },
    glossaryLocked: () => core.collab.active,
    sharedGlossaryAvailable: () => !!core.buildingBlocks.store,
    sharedGlossary: () => core.buildingBlocks.entries(),
    loadSharedGlossary: () => core.buildingBlocks.load(true),
    saveSharedEntry(entry) {
      core.buildingBlocks.save(entry).catch(() => reportStoreError());
    },
    removeSharedEntry(key) {
      core.buildingBlocks.remove(key).catch(() => reportStoreError());
    },
    report: (message) => emit(core.element, "document-warning", message),
    insertWebVideo(spec) {
      let target = view();
      target && insertWebVideo(target, spec, stage, translate(core.locale, "Online Video"));
    },
    onlineVideoHosts: () => core.onlineVideoHosts,
    onlineVideoSearch: () => core.onlineVideoSearch,
    properties: () => fieldProperties(core.model),
    insertField(instr, result) {
      let target = view();
      if (!target?.editable) return;
      let mark = schema.marks.field.create({ instr, simple: true }), from = target.state.selection.from;
      target.dispatch(
        closeHistory(target.state.tr.replaceSelectionWith(schema.text(result, [mark]), false))
      ), focusView(target);
      let inserted = editorFields(target.state.doc).filter(
        (field) => field.simple && field.from === from && field.instr === instr
      );
      inserted.length && core.inserts.updateFields(target, inserted);
    }
  };
}

// src/docx/insert-parts-open.ts
var create = async (kind, host) => {
  if (kind === "fieldDialog" || kind === "onlineVideo") {
    let more = await import('./insert-parts-more-dialogs-HKHX34GH.js');
    return kind === "fieldDialog" ? more.createFieldDialog(host) : more.createOnlineVideoDialog(host);
  }
  if (kind === "buildingBlocks")
    return (await import('./building-blocks-organizer-3Y6GGXUF.js')).createBuildingBlocksDialog(host);
  let main = await import('./insert-parts-dialogs-KMS6KWDU.js');
  return kind === "signatureSetup" ? main.createSignatureSetupDialog(host) : main.createSaveQuickPartDialog(host);
}, dialogs = /* @__PURE__ */ new WeakMap();
async function insertPartsAction(core, action, opener) {
  if (action.type === "insertParts") return openInsertParts(core, action.kind, opener);
  if (action.type === "quickPart") {
    let view = core.targetView();
    if (!view?.editable) return;
    if (action.command.kind === "property" && view !== core.view) {
      await import('./insert-parts-translations-MJVOSGOM.js'), emit(
        core.element,
        "document-warning",
        translate(
          core.locale,
          "Document properties can only be inserted in the body of the document."
        )
      );
      return;
    }
    let { runQuickPart } = await import('./quick-parts-commands-DZOVNIIC.js');
    return runQuickPart(
      view,
      core.model,
      action.command,
      core.locale,
      core.buildingBlocks.entries()
    );
  }
  return action.type === "headerFooterEdit" ? editHeaderFooter(core, action.kind) : changeHeaderFooterDesign(core, action);
}
function editHeaderFooter(core, kind) {
  let view = core.view;
  if (!view) return;
  let sectionIndex = core.pages.tools.currentSectionIndex(view, core.model);
  core.parts.showStory(
    { kind, slot: "default", sectionIndex },
    0,
    0,
    core.shell.canvas,
    core.shell.paper
  );
}
async function openInsertParts(core, kind, opener) {
  if (await import('./insert-parts-translations-MJVOSGOM.js'), kind === "sign") return (await import('./signature-signing-AP4CTGX7.js')).openSignDialog(core);
  let known = dialogs.get(core) ?? /* @__PURE__ */ new Map();
  dialogs.set(core, known);
  let dialog = known.get(kind);
  dialog || (dialog = await create(kind, createInsertPartsHost(core)), known.set(kind, dialog), core.shell.toolbar?.parentElement?.append(dialog.element)), core.formatDialogs.closeAll(), dialog.setLocale(core.locale), dialog.open(opener);
}
async function changeHeaderFooterDesign(core, action) {
  let commands = await import('./header-footer-design-commands-YNCURR7Q.js'), stories = action.kind === "header" ? "headers" : "footers", design = action.type === "headerFooter" ? action.design : void 0;
  if (action.type === "headerFooter" && !(design && isHeaderFooterDesign(design))) return;
  let tools = core.pages.tools, view = core.view, section = (model) => view ? tools.currentSectionIndex(view, model) : 0;
  core.pages.changeHeaderFooter(
    (model) => design && action.type === "headerFooter" ? commands.withHeaderFooterDesign(
      tools,
      model,
      stories,
      design,
      tools.newHeaderFooterId,
      section(model),
      action.slot ?? "default",
      {
        title: translate(core.locale, "Document title"),
        author: translate(core.locale, "Author name"),
        date: translate(core.locale, "Date")
      }
    ) : commands.withoutHeaderFooter(tools, model, stories, section(model))
  ) && core.parts.render(core.shell.canvas, core.shell.paper, true);
}

export { changeHeaderFooterDesign, insertPartsAction, openInsertParts };
