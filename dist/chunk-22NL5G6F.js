import { loadedSmartArtKit, loadSmartArtKit } from './chunk-RGEZWTHL.js';
import { createDialogShell } from './chunk-3KBFP3ZH.js';
import { placementClass } from 'ooxml-core/docx/ui';

function diagramLabel(node, diagram) {
  return String(node.attrs.altText || "") || String(node.attrs.title || "") || diagram.name || "SmartArt diagram";
}
function box(node, diagram) {
  let dom = document.createElement("span");
  return dom.className = ["dve-smartart", placementClass(node.attrs.placement)].filter(Boolean).join(" "), dom.dataset.docxSmartart = "1", dom.dataset.placement = diagram.placement, dom.dataset.rendering = diagram.rendering, dom.tabIndex = 0, dom.setAttribute("role", "group"), dom.setAttribute("aria-roledescription", "SmartArt diagram"), dom.setAttribute("aria-label", diagramLabel(node, diagram)), dom.style.width = `${node.attrs.widthPx}px`, dom.style.height = `${node.attrs.heightPx}px`, dom;
}
function smartArtPlaceholder(diagram) {
  let body = document.createElement("span");
  body.className = "dve-smartart-placeholder";
  let heading = document.createElement("span");
  heading.className = "dve-smartart-heading", heading.textContent = "SmartArt diagram (no drawing to show)", body.append(heading);
  let list = document.createElement("ul");
  for (let entry of diagram.nodes) {
    if (!entry.text) continue;
    let item = document.createElement("li");
    item.textContent = entry.text, list.append(item);
  }
  return body.append(list), body;
}
var infoCounter = 0;
function smartArtNodeView(node, diagram, theme, locale = "en", pictureResolver) {
  let dom = box(node, diagram), info = document.createElement("button");
  info.type = "button", info.className = "dve-smartart-info", info.textContent = "i", info.setAttribute("aria-label", "About this SmartArt rendering"), info.setAttribute("aria-expanded", "false");
  let panel = document.createElement("span");
  panel.className = "dve-smartart-notes", panel.id = `dve-smartart-notes-${++infoCounter}`, panel.setAttribute("role", "status"), panel.hidden = true, info.setAttribute("aria-controls", panel.id), info.addEventListener("click", (event) => {
    event.preventDefault(), panel.hidden = !panel.hidden, info.setAttribute("aria-expanded", String(!panel.hidden));
  }), dom.append(info, panel);
  let parts = { dom, info, panel, node, diagram, theme, locale, pictureResolver }, draw = (kit2) => kit2.renderSmartArtView(parts), kit = loadedSmartArtKit();
  return kit ? draw(kit) : loadSmartArtKit().then(draw, () => {
    dom.classList.add("dve-smartart-box"), dom.insertBefore(smartArtPlaceholder(diagram), info);
  }), {
    dom,
    selectNode: () => dom.classList.add("dve-smartart-selected"),
    deselectNode: () => dom.classList.remove("dve-smartart-selected"),
    stopEvent: (event) => event.target === info,
    ignoreMutation: () => true,
    // Nothing about a diagram is edited in place; a changed node is rebuilt.
    update: () => false
  };
}

// src/docx/smartart-slot.ts
var createSmartArtDialogShell = () => createDialogShell("Choose a SmartArt Graphic", "dve-smartart-dialog"), isSmartArtAction = (action) => action.type === "insertSmartArt" || action.type === "smartArt" || action.type === "smartArtFormat", SmartArtSlot = class {
  constructor(host) {
    this.host = host;
    this.pane = document.createElement("office-ui-smartart-text-pane"), this.pane.className = "dve-smartart-text-pane", this.pane.hidden = true, this.dialog = { element: createSmartArtDialogShell() };
  }
  host;
  /** The text pane: an `<office-ui-smartart-text-pane>` the controller defines and adopts. */
  pane;
  dialog;
  controller;
  loading;
  locale = "en";
  get textPaneOpen() {
    return this.controller?.textPaneOpen ?? false;
  }
  /** Loads the SmartArt UI and its controller once. */
  load() {
    return this.loading ??= loadSmartArtKit().then(
      ({ SmartArtController }) => {
        let controller = new SmartArtController(this.host, {
          pane: this.pane,
          dialog: this.dialog.element
        });
        return controller.setLocale(this.locale), this.controller = controller, controller;
      },
      (error) => {
        throw this.loading = void 0, error;
      }
    ), this.loading;
  }
  /** Handles the SmartArt actions (loading the UI on the first one); false for everything else. */
  handle(action) {
    return isSmartArtAction(action) ? this.controller ? this.controller.handle(action) : (this.load().then(
      (controller) => controller.handle(action),
      (error) => this.host.reportError(error instanceof Error ? error : new Error(String(error)))
    ), true) : false;
  }
  /** Shows the text pane for the selected diagram while it is open. */
  sync() {
    this.controller?.sync();
  }
  setLocale(locale) {
    this.locale = locale, this.controller?.setLocale(locale);
  }
  /** A new document: no current node, and the text pane closed. */
  reset() {
    this.controller?.reset();
  }
};

export { SmartArtSlot, createSmartArtDialogShell, diagramLabel, smartArtNodeView, smartArtPlaceholder };
