'use strict';

var chunkWB5OUFFX_cjs = require('./chunk-WB5OUFFX.cjs');
var chunkO774OA4W_cjs = require('./chunk-O774OA4W.cjs');
var chunkGSZCPUCF_cjs = require('./chunk-GSZCPUCF.cjs');
var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');
var chunk6LAV7QXT_cjs = require('./chunk-6LAV7QXT.cjs');
var chunkOUZ46KJO_cjs = require('./chunk-OUZ46KJO.cjs');
var chunkJKIRL6YJ_cjs = require('./chunk-JKIRL6YJ.cjs');
var chunk2UF7LPUU_cjs = require('./chunk-2UF7LPUU.cjs');
var chunkAG5KC57I_cjs = require('./chunk-AG5KC57I.cjs');
var chunkH2E3V352_cjs = require('./chunk-H2E3V352.cjs');
var chunkZNJIQQX4_cjs = require('./chunk-ZNJIQQX4.cjs');
var chunkVPL3FOZA_cjs = require('./chunk-VPL3FOZA.cjs');
var chunkOCRITRAE_cjs = require('./chunk-OCRITRAE.cjs');
var chunkUGSHCUGS_cjs = require('./chunk-UGSHCUGS.cjs');
var chunkPUUOGGFU_cjs = require('./chunk-PUUOGGFU.cjs');
var chunkJRDBDVHA_cjs = require('./chunk-JRDBDVHA.cjs');
var chunkFMUIMOOR_cjs = require('./chunk-FMUIMOOR.cjs');
var chunkAATKGZ5D_cjs = require('./chunk-AATKGZ5D.cjs');
var chunkRJOR6XNG_cjs = require('./chunk-RJOR6XNG.cjs');
var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
var chunkW3X2UVYQ_cjs = require('./chunk-W3X2UVYQ.cjs');
var chunkIRNHCNLL_cjs = require('./chunk-IRNHCNLL.cjs');
var chunkJX53WK77_cjs = require('./chunk-JX53WK77.cjs');
var chunkP27CIE4O_cjs = require('./chunk-P27CIE4O.cjs');
var chunkQAK4BGPO_cjs = require('./chunk-QAK4BGPO.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
var chunkZJFN5POF_cjs = require('./chunk-ZJFN5POF.cjs');
var chunkFQUX6AUU_cjs = require('./chunk-FQUX6AUU.cjs');
var chunkILK3L4ZV_cjs = require('./chunk-ILK3L4ZV.cjs');
var chunkUSBRSEJK_cjs = require('./chunk-USBRSEJK.cjs');
var chunkJUW2EXXO_cjs = require('./chunk-JUW2EXXO.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
var chunk3CYWRMYZ_cjs = require('./chunk-3CYWRMYZ.cjs');
var chunkEW5DW5KR_cjs = require('./chunk-EW5DW5KR.cjs');
var chunkUPN5FFKP_cjs = require('./chunk-UPN5FFKP.cjs');
var chunkYEHR47HA_cjs = require('./chunk-YEHR47HA.cjs');
var chunkT4QQARNZ_cjs = require('./chunk-T4QQARNZ.cjs');
var chunk3RIGT7H6_cjs = require('./chunk-3RIGT7H6.cjs');
var pptx = require('ooxml-core/pptx');
var opc = require('ooxml-core/opc');
var summaryZoomOperations = require('ooxml-core/pptx/editor/render/summary-zoom-operations');
var drawingml = require('ooxml-core/drawingml');
var lit = require('lit');
var diagram = require('ooxml-core/diagram');
var repeat_js = require('lit/directives/repeat.js');
var embedding = require('ooxml-core/embedding');
var write = require('ooxml-core/pdf/write');
var digest = require('ooxml-core/digest');
var slideOperations = require('ooxml-core/pptx/editor/render/slide-operations');

// src/pptx/web-components/format-section.ts
function definePptxFormatSection(registry) {
  if (registry.get("pptx-ui-format-section")) {
    return;
  }
  chunkTZF262D7_cjs.defineElement(
    registry,
    "pptx-ui-format-section",
    class extends chunkYKJD2CKV_cjs.bridged(
      chunkYKJD2CKV_cjs.base(registry, chunkJRDBDVHA_cjs.defineFormatSection, "office-ui-format-section"),
      "pptx-ui-format-section"
    ) {
    }
  );
}

// src/pptx/web-components/slide-clipboard.ts
function slideClipboardLabels(t) {
  return {
    copy: t("pptx.slideSorter.systemCopy"),
    paste: t("pptx.slideSorter.systemPaste"),
    copied: t("pptx.slideSorter.systemCopied"),
    pasted: t("pptx.slideSorter.systemPasted")
  };
}
function definePptxSlideClipboard(registry) {
  if (registry.get("pptx-ui-slide-clipboard")) return;
  class SlideClipboard extends HTMLElement {
    copy;
    paste;
    text = {
      copy: "Copy slides to system clipboard",
      paste: "Paste slides from system clipboard",
      copied: "Slides copied",
      pasted: "Slides pasted"
    };
    busy = false;
    copyButton;
    pasteButton;
    status;
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(
        root,
        ":host{display:inline-flex;align-items:center;flex-wrap:wrap;gap:6px;color:var(--pptx-foreground,var(--foreground,#222))}button{padding:5px 8px;border:1px solid var(--pptx-border,var(--border,#ccc));border-radius:4px;background:var(--pptx-muted,var(--muted,#eee));color:inherit;font:inherit;font-size:12px;cursor:pointer}button:disabled{opacity:.5;cursor:default}[role=status]{max-width:400px;font-size:12px}"
      );
      this.copyButton = document.createElement("button");
      this.copyButton.type = "button";
      this.pasteButton = document.createElement("button");
      this.pasteButton.type = "button";
      this.status = document.createElement("span");
      this.status.setAttribute("role", "status");
      this.status.setAttribute("aria-live", "polite");
      this.copyButton.addEventListener("click", () => void this.run(this.copy, this.text.copied));
      this.pasteButton.addEventListener("click", () => void this.run(this.paste, this.text.pasted));
      root.append(this.copyButton, this.pasteButton, this.status);
      this.sync();
    }
    get copyAction() {
      return this.copy;
    }
    set copyAction(value) {
      this.copy = value;
      this.sync();
    }
    get pasteAction() {
      return this.paste;
    }
    set pasteAction(value) {
      this.paste = value;
      this.sync();
    }
    get labels() {
      return this.text;
    }
    set labels(value) {
      this.text = value;
      this.sync();
    }
    sync() {
      this.copyButton.textContent = this.text.copy;
      this.pasteButton.textContent = this.text.paste;
      this.copyButton.disabled = this.busy || !this.copy;
      this.pasteButton.disabled = this.busy || !this.paste;
    }
    async run(action, success) {
      if (!action || this.busy) return;
      this.busy = true;
      this.status.textContent = "";
      this.sync();
      try {
        await action();
        this.status.textContent = success;
      } catch (error) {
        this.status.textContent = error instanceof Error ? error.message : String(error);
      } finally {
        this.busy = false;
        this.sync();
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-slide-clipboard", SlideClipboard);
}

// src/pptx/web-components/ribbon-tabs-styles.ts
var RIBBON_TABS_CSS = `
.file { display: none; }
:host { container: pptx-ribbon-tabs / inline-size; }
.head {
	flex-wrap: nowrap;
	min-height: var(--office-ribbon-tab-height);
	border-bottom: 0;
	box-shadow: inset 0 calc(-1 * var(--office-border-width)) var(--office-border);
}
[role='tab'] { padding: 8px 14px; font-weight: 500; line-height: 18px; white-space: nowrap; }
[role='tab'][aria-selected='true']:not([data-contextual]) { color: var(--office-foreground); }
[role='tab'][data-tab='file'] { color: var(--office-accent); }
[role='tab'][data-tab='file'][aria-selected='true'] {
	background: var(--office-accent); color: var(--office-accent-foreground);
}
[role='tab'][data-tab='file'][aria-selected='true']::after { content: none; }
@container pptx-ribbon-tabs (max-width: 1000px) {
	[role='tab'] { padding-inline: 5px; }
}
@media (forced-colors: active) {
	[role='tab'][data-tab='file'][aria-selected='true'] {
		forced-color-adjust: none; background: Highlight; color: HighlightText;
	}
}
`;

// src/pptx/web-components/smartart-canvas-selection.ts
var EDITOR = "[data-pptx-editor-chrome]";
var VIEWPORT = "[data-pptx-viewport]";
var NODE = "[data-smartart-node-id]";
var SELECTED = "data-pptx-smartart-selected";
var SELECTION_CHANGE = "pptx-smartart-selection-change";
var selections = /* @__PURE__ */ new WeakMap();
function paintSelection(editor, selection) {
  const viewport = editor.querySelector(VIEWPORT);
  for (const node of viewport?.querySelectorAll(`${NODE},[${SELECTED}]`) ?? []) {
    const id = node.getAttribute("data-smartart-node-id");
    const element = node.closest("[data-element-id]");
    node.toggleAttribute(
      SELECTED,
      Boolean(
        id && selection?.nodeIds.has(id) && element?.getAttribute("data-element-id") === selection.elementId
      )
    );
  }
}
function trackSmartArtCanvasSelection(host2, signal) {
  const editor = host2.closest(EDITOR);
  if (!editor) return;
  editor.addEventListener(
    "pointerdown",
    (input) => {
      const event = input;
      const target = event.target;
      if (event.button !== 0 || !(target instanceof Element) || target.closest(EDITOR) !== editor)
        return;
      if (!target.closest(VIEWPORT) && !target.closest('[data-pptx-chrome="slides"]')) return;
      const element = target.closest('[data-pptx-element="true"][data-element-id]');
      const node = target.closest(NODE) ?? (element && chunkYKJD2CKV_cjs.smartArtNodeAtPoint(element, event.clientX, event.clientY));
      const nodeId = node?.getAttribute("data-smartart-node-id");
      const elementId = element?.getAttribute("data-element-id");
      const previous = selections.get(editor);
      let selection;
      if (elementId && nodeId) {
        const multi = previous?.elementId === elementId && (event.ctrlKey || event.metaKey || event.shiftKey);
        const ids = new Set(multi ? previous.nodeIds : []);
        if (ids.has(nodeId)) ids.delete(nodeId);
        else ids.add(nodeId);
        selection = { elementId, nodeIds: ids };
        if (multi) {
          event.preventDefault();
          event.stopPropagation();
        }
      }
      if (selection) selections.set(editor, selection);
      else selections.delete(editor);
      paintSelection(editor, selection);
      editor.dispatchEvent(new Event(SELECTION_CHANGE));
    },
    { capture: true, signal }
  );
}
function watchSmartArtCanvasSelection(host2, onChange, signal) {
  host2.closest(EDITOR)?.addEventListener(SELECTION_CHANGE, onChange, { signal });
}
function selectedSmartArtCanvasNodes(host2, elementId) {
  const editor = host2.closest(EDITOR);
  const selection = editor && selections.get(editor);
  if (!editor || selection?.elementId !== elementId) return [];
  paintSelection(editor, selection);
  return [...selection.nodeIds];
}

// src/pptx/web-components/ribbon-tabs.ts
function ribbonTabButtons(root) {
  const hosts = [...root.querySelectorAll("pptx-ui-ribbon-tabs")];
  if (root instanceof HTMLElement && root.localName === "pptx-ui-ribbon-tabs") hosts.unshift(root);
  return hosts.flatMap((host2) => [
    ...host2.shadowRoot?.querySelectorAll('[role="tab"]') ?? []
  ]);
}
function ribbonTab(root, selector = '[role="tab"]') {
  return ribbonTabButtons(root).find((tab) => tab.matches(selector)) ?? null;
}
function definePptxRibbonTabs(registry) {
  if (registry.get("pptx-ui-ribbon-tabs")) {
    return;
  }
  chunkJRDBDVHA_cjs.defineRibbon(registry);
  const Base = registry.get("office-ui-ribbon");
  class PptxRibbonTabs extends Base {
    #model;
    #stopAddIns;
    #canvasSelection;
    #manifestTabs = [];
    #manifestTab;
    #syncManifestPanels;
    constructor() {
      super();
      this.addEventListener("office-ribbon-select", this.#onSelect);
      if (this.shadowRoot) {
        this.shadowRoot.addEventListener("pointerdown", (event) => {
          if (event.target instanceof HTMLElement && event.target.closest('[data-tab="insert"]')) {
            chunkYKJD2CKV_cjs.preserveInlineSymbolCaret(event, this.ownerDocument);
          }
        });
        this.shadowRoot.addEventListener("dblclick", this.#onDoubleClick);
        chunkYKJD2CKV_cjs.attachControlStyles(this.shadowRoot, chunkYKJD2CKV_cjs.bridgeCss("pptx-ui-ribbon-tabs") + RIBBON_TABS_CSS);
      }
    }
    connectedCallback() {
      if (!this.hasAttribute("overflow-label")) this.setAttribute("overflow-label", "");
      super.connectedCallback();
      this.#canvasSelection = new AbortController();
      trackSmartArtCanvasSelection(this, this.#canvasSelection.signal);
      queueMicrotask(() => {
        if (!this.isConnected || this.#stopAddIns) return;
        const host2 = chunkZNJIQQX4_cjs.officeAddInsMount(this);
        if (host2)
          this.#stopAddIns = chunkZNJIQQX4_cjs.watchOfficeAddIns(
            host2,
            (label) => this.#model?.addInText?.(label) ?? label,
            "powerpoint",
            () => this.#model?.manifestLocale ?? "en"
          );
      });
    }
    disconnectedCallback() {
      this.#canvasSelection?.abort();
      this.#stopAddIns?.();
      this.#stopAddIns = void 0;
      super.disconnectedCallback();
    }
    get state() {
      return this.#model;
    }
    set state(value) {
      const moved = value?.selected !== this.#model?.selected;
      if (moved) this.#manifestTab = void 0;
      this.#model = value;
      this.label = value?.label ?? null;
      this.#applyState();
      if (moved) this.#revealSelected();
    }
    /** Scroll the tab strip so the selected tab (a contextual one at the far end) is in view. */
    #revealSelected() {
      const view = this.ownerDocument.defaultView;
      view?.requestAnimationFrame(() => {
        const tab = this.renderRoot.querySelector(
          '[role="tab"][aria-selected="true"]'
        );
        const strip = tab?.parentElement;
        if (!tab || !strip || strip.scrollWidth <= strip.clientWidth) return;
        const left = tab.offsetLeft - strip.offsetLeft;
        if (left < strip.scrollLeft) strip.scrollLeft = left;
        else if (left + tab.offsetWidth > strip.scrollLeft + strip.clientWidth)
          strip.scrollLeft = left + tab.offsetWidth - strip.clientWidth;
      });
    }
    setInstalledAddInTabs(tabs) {
      this.#manifestTabs = tabs;
      if (this.#syncManifestPanels || !tabs.length) this.#applyState();
      else
        return import('./add-in-tabs-4O2HGCYQ.cjs').then(({ syncRibbonAddIns }) => {
          if (!this.isConnected) return;
          this.#syncManifestPanels = syncRibbonAddIns;
          this.#applyState();
        });
    }
    #applyState() {
      const items = this.#model?.items ?? [];
      if (!this.#syncManifestPanels) {
        this.items = items;
        this.selected = this.#model?.selected ?? "";
        return;
      }
      const ids = new Set(items.map(({ id }) => id));
      const local = this.#manifestTabs.filter(({ id }) => !ids.has(id));
      this.#syncManifestPanels(this, local);
      if (!local.some(({ id }) => id === this.#manifestTab)) this.#manifestTab = void 0;
      this.items = [...items, ...local];
      this.selected = this.#manifestTab ?? this.#model?.selected ?? "";
      this.toggleAttribute("data-manifest-tab-active", Boolean(this.#manifestTab));
      for (const panel of this.children) {
        if (!(panel instanceof HTMLElement) || !panel.hasAttribute("data-add-in")) continue;
        panel.hidden = panel.dataset.ribbonTab !== this.#manifestTab;
      }
    }
    /** The tabs as drawn, for tests and focus handling. */
    tabButtons() {
      return [...this.renderRoot.querySelectorAll('[role="tab"]')];
    }
    #onSelect = (event) => {
      event.preventDefault();
      const tab = event.detail.tab;
      const kind = this.#model?.items.find((item) => item.id === tab)?.kind;
      if (!kind && this.#manifestTabs.some(({ id }) => id === tab)) {
        this.#manifestTab = tab;
        this.#applyState();
        return;
      }
      if (kind) {
        if (this.#manifestTab) {
          this.#manifestTab = void 0;
          this.#applyState();
        }
        this.dispatchEvent(
          new CustomEvent("tab-select", {
            detail: { tab, kind },
            bubbles: true,
            composed: true
          })
        );
      }
    };
    #onDoubleClick = (event) => {
      const tab = event.composedPath().find(
        (node) => node instanceof HTMLElement && node.getAttribute("role") === "tab"
      );
      if (tab && tab.dataset.tab !== "file") {
        this.dispatchEvent(new CustomEvent("collapse-toggle", { bubbles: true, composed: true }));
      }
    };
    updated() {
      super.updated();
      const kinds = new Map(this.#model?.items.map((item) => [item.id, item.kind]));
      for (const button of this.tabButtons()) {
        const id = button.dataset.tab ?? "";
        const kind = kinds.get(id);
        button.toggleAttribute(chunkYKJD2CKV_cjs.RIBBON_ADD_IN_TAB_ATTR, kind === "addIn");
        button.toggleAttribute(chunkYKJD2CKV_cjs.RIBBON_CONTEXTUAL_TAB_ATTR, kind === "contextual");
        if (kind === "addIn") button.setAttribute(chunkYKJD2CKV_cjs.RIBBON_ADD_IN_TAB_ATTR, id);
        if (kind === "contextual") button.setAttribute(chunkYKJD2CKV_cjs.RIBBON_CONTEXTUAL_TAB_ATTR, id);
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(
    registry,
    "pptx-ui-ribbon-tabs",
    PptxRibbonTabs
  );
}

// src/pptx/web-components/host-styles.ts
var HOST_STYLES = `
pptx-ui-insert-chart-dialog, pptx-ui-insert-smartart-dialog, pptx-ui-pdf-export-dialog { display: contents; }
pptx-ui-search {
	border: 1px solid ${chunkYKJD2CKV_cjs.tok("--pptx-field-border")};
	border-radius: ${chunkYKJD2CKV_cjs.tok("--pptx-field-radius")};
	padding-inline: ${chunkYKJD2CKV_cjs.tok("--pptx-space-3")};
}
pptx-ui-search[variant="titlebar"] {
	border-color: ${chunkYKJD2CKV_cjs.tok("--pptx-field-border")};
	border-radius: 6px;
	padding-inline: 14px;
}
pptx-ui-search:focus-within { border-color: ${chunkYKJD2CKV_cjs.tok("--pptx-field-border-focus")}; }
pptx-ui-checkbox {
	border: 1px solid ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-border")};
	border-radius: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-radius")};
}
pptx-ui-checkbox[checked] { border-color: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-accent")}; }
:where([data-pptx-editor-chrome], [data-pptx-dialog], [role="dialog"]) :is(input[type="checkbox"], input[type="radio"]) {
	accent-color: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-accent")};
}
:where([data-pptx-editor-chrome], [data-pptx-dialog], [role="dialog"]) input[type="checkbox"] {
	width: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-size")};
	height: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-size")};
}
@media (pointer: coarse), (max-width: 767px) {
	:where([data-pptx-editor-chrome], [data-pptx-dialog], [role="dialog"]) input[type="checkbox"] {
		width: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-size-touch")};
		height: ${chunkYKJD2CKV_cjs.tok("--pptx-checkbox-size-touch")};
	}
}
:where([data-pptx-editor-chrome], [data-pptx-dialog], [role="dialog"]) :is(input[type="checkbox"], input[type="radio"], select):focus-visible {
	${chunkYKJD2CKV_cjs.FOCUS_RING}
}
:where([data-pptx-editor-chrome], [data-pptx-dialog], [role="dialog"]) select {
	border-radius: ${chunkYKJD2CKV_cjs.tok("--pptx-field-radius")};
	border-color: ${chunkYKJD2CKV_cjs.tok("--pptx-field-border")};
}
pptx-ui-context-menu { position: fixed; display: block; z-index: 9000; }
pptx-ui-context-menu[hidden] { display: none; }
@media (forced-colors: active) {
	pptx-ui-search, pptx-ui-checkbox { border-color: CanvasText; }
	pptx-ui-search:focus-within,
	pptx-ui-checkbox:focus-visible {
		outline: 2px solid Highlight;
		outline-offset: 2px;
	}
}
`;

// src/pptx/web-components/mobile-bar-styles.ts
var MOBILE_BAR_STYLES = `
:host { display: block; flex: none; }
:host([hidden]) { display: none !important; }
[hidden] { display: none !important; }
nav {
	box-sizing: border-box; display: flex; align-items: stretch; justify-content: space-around; width: 100%;
	padding-bottom: max(env(safe-area-inset-bottom), 0px); border-top: 1px solid var(--pptx-border, #33334d);
	background: color-mix(in srgb, var(--pptx-secondary, #1e1e2e) 70%, transparent);
	color: var(--pptx-muted-foreground, #a5a5b5); font: 500 10px/1.2 var(--pptx-font,var(--office-font,system-ui,sans-serif));
}
button {
	position: relative; box-sizing: border-box; display: flex; flex: 1; flex-direction: column;
	align-items: center; justify-content: center; gap: 2px; min-width: 44px; min-height: 56px; padding: 6px 2px;
	border: 0; background: transparent; color: inherit; font: inherit; cursor: pointer; touch-action: manipulation;
	transition: transform .1s ease, color .1s ease;
}
@media (hover: hover) { button:hover:not(:disabled):not([aria-pressed="true"]) { color: var(--pptx-foreground, #e2e8f0); } }
button:active:not(:disabled) { transform: scale(.95); }
button:disabled { opacity: .4; pointer-events: none; }
button[aria-pressed="true"] { color: var(--pptx-primary, #6366f1); }
button:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: -2px; }
svg { flex: none; width: 20px; height: 20px; }
.badge {
	position: absolute; top: 4px; right: 25%; display: flex; align-items: center; justify-content: center;
	min-width: 16px; height: 16px; padding: 0 4px; box-sizing: border-box; border-radius: 9999px;
	background: var(--pptx-primary, #6366f1); color: #fff; font-size: 9px; font-weight: 600;
}
.pill { position: absolute; top: 0; left: 50%; width: 32px; height: 2px; border-radius: 9999px;
	background: var(--pptx-primary, #6366f1); transform: translateX(-50%); }
@media (forced-colors: active) {
	nav { border-top-color: CanvasText; background: Canvas; color: CanvasText; }
	button { color: ButtonText; } button[aria-pressed="true"] { color: Highlight; border-top: 2px solid Highlight; }
	.badge, .pill { forced-color-adjust: none; background: Highlight; color: HighlightText; }
	button:focus-visible { outline-color: Highlight; }
}
`;
var MOBILE_TOOLBAR_STYLES = `
:host { display: block; flex: none; }
:host([hidden]) { display: none !important; }
[hidden], ::slotted([hidden]) { display: none !important; }
.bar {
	position: relative; z-index: 20; box-sizing: border-box; display: flex; align-items: center; gap: 4px;
	min-height: 52px; padding: max(env(safe-area-inset-top), 0px) 8px 4px; border-bottom: 1px solid var(--pptx-border, #33334d);
	background: color-mix(in srgb, var(--pptx-secondary, #1e1e2e) 50%, transparent);
	color: var(--pptx-card-foreground, #e2e8f0); font: 12px/1.2 var(--pptx-font,var(--office-font,system-ui,sans-serif));
}
.spacer { flex: 1; }
button {
	box-sizing: border-box; display: inline-flex; align-items: center; justify-content: center; flex: none;
	min-width: 44px; min-height: 44px; padding: 0; border: 0; border-radius: 6px; background: transparent;
	color: inherit; cursor: pointer; touch-action: manipulation; transition: transform .1s ease;
}
@media (hover: hover) { button:hover:not(:disabled) { background: var(--pptx-accent, #33334d); } }
button:active:not(:disabled) { transform: scale(.95); }
button:disabled { opacity: .4; cursor: default; }
button:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: -2px; }
button[aria-pressed="true"], button.present { color: var(--pptx-primary, #818cf8); }
button.share { padding: 0 12px; background: var(--pptx-primary, #6366f1); color: #fff; }
button.share:hover:not(:disabled) { background: color-mix(in srgb, var(--pptx-primary, #6366f1) 90%, transparent); }
svg { flex: none; width: 20px; height: 20px; }
@media (forced-colors: active) {
	.bar { border-bottom-color: CanvasText; background: Canvas; color: CanvasText; }
	button, button.share, button.present { color: ButtonText; background: ButtonFace; }
	button:hover:not(:disabled) { forced-color-adjust: none; background: Highlight; color: HighlightText; }
	button:focus-visible { outline-color: Highlight; }
}
`;

// src/pptx/web-components/lucide-icons.ts
var LUCIDE_ICON_NODES = {
  ellipsis: [
    ["circle", { cx: "12", cy: "12", r: "1" }],
    ["circle", { cx: "19", cy: "12", r: "1" }],
    ["circle", { cx: "5", cy: "12", r: "1" }]
  ],
  menu: [
    ["path", { d: "M4 5h16" }],
    ["path", { d: "M4 12h16" }],
    ["path", { d: "M4 19h16" }]
  ],
  undo: [
    ["path", { d: "M3 7v6h6" }],
    ["path", { d: "M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13" }]
  ],
  redo: [
    ["path", { d: "M21 7v6h-6" }],
    ["path", { d: "M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7" }]
  ],
  sparkles: [
    [
      "path",
      {
        d: "M11.017 2.814a1 1 0 0 1 1.966 0l1.051 5.558a2 2 0 0 0 1.594 1.594l5.558 1.051a1 1 0 0 1 0 1.966l-5.558 1.051a2 2 0 0 0-1.594 1.594l-1.051 5.558a1 1 0 0 1-1.966 0l-1.051-5.558a2 2 0 0 0-1.594-1.594l-5.558-1.051a1 1 0 0 1 0-1.966l5.558-1.051a2 2 0 0 0 1.594-1.594z"
      }
    ],
    ["path", { d: "M20 2v4" }],
    ["path", { d: "M22 4h-4" }],
    ["circle", { cx: "4", cy: "20", r: "2" }]
  ],
  download: [
    ["path", { d: "M12 15V3" }],
    ["path", { d: "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" }],
    ["path", { d: "m7 10 5 5 5-5" }]
  ],
  presentation: [
    ["path", { d: "M2 3h20" }],
    ["path", { d: "M21 3v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V3" }],
    ["path", { d: "m7 21 5-5 5 5" }]
  ],
  "share-2": [
    ["circle", { cx: "18", cy: "5", r: "3" }],
    ["circle", { cx: "6", cy: "12", r: "3" }],
    ["circle", { cx: "18", cy: "19", r: "3" }],
    ["line", { x1: "8.59", x2: "15.42", y1: "13.51", y2: "17.49" }],
    ["line", { x1: "15.41", x2: "8.59", y1: "6.51", y2: "10.49" }]
  ],
  layers: [
    [
      "path",
      {
        d: "M12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83z"
      }
    ],
    ["path", { d: "M2 12a1 1 0 0 0 .58.91l8.6 3.91a2 2 0 0 0 1.65 0l8.58-3.9A1 1 0 0 0 22 12" }],
    ["path", { d: "M2 17a1 1 0 0 0 .58.91l8.6 3.91a2 2 0 0 0 1.65 0l8.58-3.9A1 1 0 0 0 22 17" }]
  ],
  plus: [
    ["path", { d: "M5 12h14" }],
    ["path", { d: "M12 5v14" }]
  ],
  "settings-2": [
    ["path", { d: "M14 17H5" }],
    ["path", { d: "M19 7h-9" }],
    ["circle", { cx: "17", cy: "17", r: "3" }],
    ["circle", { cx: "7", cy: "7", r: "3" }]
  ],
  "message-square": [
    [
      "path",
      {
        d: "M22 17a2 2 0 0 1-2 2H6.828a2 2 0 0 0-1.414.586l-2.202 2.202A.71.71 0 0 1 2 21.286V5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2z"
      }
    ]
  ],
  "sticky-note": [
    [
      "path",
      {
        d: "M21 9a2.4 2.4 0 0 0-.706-1.706l-3.588-3.588A2.4 2.4 0 0 0 15 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2z"
      }
    ],
    ["path", { d: "M15 3v5a1 1 0 0 0 1 1h5" }]
  ],
  "chevron-left": [["path", { d: "m15 18-6-6 6-6" }]],
  "chevron-right": [["path", { d: "m9 18 6-6-6-6" }]],
  "chevron-down": [["path", { d: "m6 9 6 6 6-6" }]],
  timer: [
    ["line", { x1: "10", x2: "14", y1: "2", y2: "2" }],
    ["line", { x1: "12", x2: "15", y1: "14", y2: "11" }],
    ["circle", { cx: "12", cy: "14", r: "8" }]
  ],
  "mouse-pointer-2": [
    [
      "path",
      {
        d: "M4.037 4.688a.495.495 0 0 1 .651-.651l16 6.5a.5.5 0 0 1-.063.947l-6.124 1.58a2 2 0 0 0-1.438 1.435l-1.579 6.126a.5.5 0 0 1-.947.063z"
      }
    ]
  ],
  "pen-tool": [
    [
      "path",
      {
        d: "M15.707 21.293a1 1 0 0 1-1.414 0l-1.586-1.586a1 1 0 0 1 0-1.414l5.586-5.586a1 1 0 0 1 1.414 0l1.586 1.586a1 1 0 0 1 0 1.414z"
      }
    ],
    [
      "path",
      {
        d: "m18 13-1.375-6.874a1 1 0 0 0-.746-.776L3.235 2.028a1 1 0 0 0-1.207 1.207L5.35 15.879a1 1 0 0 0 .776.746L13 18"
      }
    ],
    ["path", { d: "m2.3 2.3 7.286 7.286" }],
    ["circle", { cx: "11", cy: "11", r: "2" }]
  ],
  highlighter: [
    ["path", { d: "m9 11-6 6v3h9l3-3" }],
    ["path", { d: "m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4" }]
  ],
  eraser: [
    [
      "path",
      {
        d: "M21 21H8a2 2 0 0 1-1.42-.587l-3.994-3.999a2 2 0 0 1 0-2.828l10-10a2 2 0 0 1 2.829 0l5.999 6a2 2 0 0 1 0 2.828L12.834 21"
      }
    ],
    ["path", { d: "m5.082 11.09 8.828 8.828" }]
  ],
  "trash-2": [
    ["path", { d: "M10 11v6" }],
    ["path", { d: "M14 11v6" }],
    ["path", { d: "M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6" }],
    ["path", { d: "M3 6h18" }],
    ["path", { d: "M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" }]
  ],
  "panel-right": [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M15 3v18" }]
  ],
  x: [
    ["path", { d: "M18 6 6 18" }],
    ["path", { d: "m6 6 12 12" }]
  ],
  pause: [
    ["rect", { x: "14", y: "3", width: "5", height: "18", rx: "1" }],
    ["rect", { x: "5", y: "3", width: "5", height: "18", rx: "1" }]
  ],
  play: [
    [
      "path",
      {
        d: "M5 5a2 2 0 0 1 3.008-1.728l11.997 6.998a2 2 0 0 1 .003 3.458l-12 7A2 2 0 0 1 5 19z"
      }
    ]
  ],
  "circle-pause": [
    ["circle", { cx: "12", cy: "12", r: "10" }],
    ["line", { x1: "10", x2: "10", y1: "15", y2: "9" }],
    ["line", { x1: "14", x2: "14", y1: "15", y2: "9" }]
  ],
  "circle-play": [
    [
      "path",
      {
        d: "M9 9.003a1 1 0 0 1 1.517-.859l4.997 2.997a1 1 0 0 1 0 1.718l-4.997 2.997A1 1 0 0 1 9 14.996z"
      }
    ],
    ["circle", { cx: "12", cy: "12", r: "10" }]
  ],
  "rotate-ccw": [
    ["path", { d: "M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8" }],
    ["path", { d: "M3 3v5h5" }]
  ],
  "grid-2x2": [
    ["path", { d: "M12 3v18" }],
    ["path", { d: "M3 12h18" }],
    ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "2" }]
  ],
  "zoom-in": [
    ["circle", { cx: "11", cy: "11", r: "8" }],
    ["line", { x1: "21", x2: "16.65", y1: "21", y2: "16.65" }],
    ["line", { x1: "11", x2: "11", y1: "8", y2: "14" }],
    ["line", { x1: "8", x2: "14", y1: "11", y2: "11" }]
  ],
  "zoom-out": [
    ["circle", { cx: "11", cy: "11", r: "8" }],
    ["line", { x1: "21", x2: "16.65", y1: "21", y2: "16.65" }],
    ["line", { x1: "8", x2: "14", y1: "11", y2: "11" }]
  ],
  scan: [
    ["path", { d: "M3 7V5a2 2 0 0 1 2-2h2" }],
    ["path", { d: "M17 3h2a2 2 0 0 1 2 2v2" }],
    ["path", { d: "M21 17v2a2 2 0 0 1-2 2h-2" }],
    ["path", { d: "M7 21H5a2 2 0 0 1-2-2v-2" }]
  ],
  captions: [
    ["rect", { width: "18", height: "14", x: "3", y: "5", rx: "2", ry: "2" }],
    ["path", { d: "M7 15h4M15 15h2M7 11h2M13 11h4" }]
  ],
  monitor: [
    ["rect", { width: "20", height: "14", x: "2", y: "3", rx: "2" }],
    ["line", { x1: "8", x2: "16", y1: "21", y2: "21" }],
    ["line", { x1: "12", x2: "12", y1: "17", y2: "21" }]
  ],
  "monitor-off": [
    ["path", { d: "M12 17v4" }],
    ["path", { d: "M17 17H4a2 2 0 0 1-2-2V5a2 2 0 0 1 1.184-1.826" }],
    ["path", { d: "m2 2 20 20" }],
    ["path", { d: "M8 21h8" }],
    ["path", { d: "M8.656 3H20a2 2 0 0 1 2 2v10a2 2 0 0 1-.293 1.042" }]
  ],
  "arrow-left-right": [
    ["path", { d: "M8 3 4 7l4 4" }],
    ["path", { d: "M4 7h16" }],
    ["path", { d: "m16 21 4-4-4-4" }],
    ["path", { d: "M20 17H4" }]
  ],
  "align-vertical-justify-center": [
    ["rect", { width: "14", height: "6", x: "5", y: "16", rx: "2" }],
    ["rect", { width: "10", height: "6", x: "7", y: "2", rx: "2" }],
    ["path", { d: "M2 12h20" }]
  ]
};

// src/pptx/web-components/lucide-icon.ts
var SVG_NS = "http://www.w3.org/2000/svg";
function createLucideIcon(doc, name) {
  const svg = doc.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("fill", "none");
  svg.setAttribute("stroke", "currentColor");
  svg.setAttribute("stroke-width", "2");
  svg.setAttribute("stroke-linecap", "round");
  svg.setAttribute("stroke-linejoin", "round");
  for (const [tag, attrs] of LUCIDE_ICON_NODES[name]) {
    const node = doc.createElementNS(SVG_NS, tag);
    for (const [key, value] of Object.entries(attrs)) {
      node.setAttribute(key, value);
    }
    svg.append(node);
  }
  return svg;
}

// src/pptx/web-components/mobile-chrome-icons.ts
var MOBILE_ICON_NAMES = {
  menu: "menu",
  undo: "undo",
  redo: "redo",
  ai: "sparkles",
  save: "download",
  present: "presentation",
  share: "share-2",
  slides: "layers",
  insert: "plus",
  inspector: "settings-2",
  comments: "message-square",
  notes: "sticky-note"
};
function createMobileIcon(doc, icon2) {
  return createLucideIcon(doc, MOBILE_ICON_NAMES[icon2]);
}

// src/pptx/web-components/mobile-bar.ts
var identity = (key) => key;
var LABEL_KEYS = {
  slides: "pptx.sections.slides",
  insert: "pptx.mobileBar.insert",
  inspector: "pptx.field.format",
  comments: "pptx.toolbar.comments",
  notes: "pptx.notes.title"
};
function definePptxMobileBar(registry) {
  if (registry.get("pptx-ui-mobile-bar")) {
    return;
  }
  class MobileBar extends HTMLElement {
    model = { slideCount: 0 };
    nav = this.ownerDocument.createElement("nav");
    parts = chunkYKJD2CKV_cjs.buildBarActions({ slideCount: 0 }).map((descriptor) => {
      const id = descriptor.key;
      const doc = this.ownerDocument;
      const button = doc.createElement("button");
      button.type = "button";
      button.dataset.mobileAction = id;
      const label = doc.createElement("span");
      const badge = doc.createElement("span");
      badge.className = "badge";
      badge.setAttribute("aria-hidden", "true");
      const pill = doc.createElement("span");
      pill.className = "pill";
      pill.setAttribute("aria-hidden", "true");
      button.append(createMobileIcon(doc, id), label, badge, pill);
      button.addEventListener(
        "click",
        () => this.dispatchEvent(
          new CustomEvent("mobile-bar-request", {
            detail: { id },
            bubbles: true,
            composed: true
          })
        )
      );
      return { id, button, label, badge, pill };
    });
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, MOBILE_BAR_STYLES);
      this.nav.setAttribute("part", "bar");
      this.nav.append(...this.parts.map((part) => part.button));
      root.append(this.nav);
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      this.render();
    }
    render() {
      const s = this.model;
      const t = s.translate ?? identity;
      this.nav.setAttribute("aria-label", t("pptx.mobileBar.ariaLabel"));
      const noSlides = s.slideCount === 0;
      for (const { id, button, label, badge, pill } of this.parts) {
        const active = s.activeSheet === id;
        button.hidden = s.hidden?.includes(id) === true;
        button.disabled = noSlides || s.disabled?.includes(id) === true;
        button.setAttribute("aria-pressed", String(active));
        if (id === "notes") {
          button.setAttribute("aria-label", t("pptx.statusBar.toggleNotes"));
        }
        label.textContent = t(LABEL_KEYS[id]);
        const count = id === "comments" ? s.commentCount ?? 0 : 0;
        badge.hidden = count <= 0;
        badge.textContent = count > 99 ? "99+" : String(count);
        pill.hidden = !active;
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-mobile-bar", MobileBar);
}

// src/pptx/web-components/ribbon-insert-table-picker.ts
var TABLE_PICKER_COLUMNS = 10;
var TABLE_PICKER_ROWS = 8;
var TABLE_PICKER_CSS = `
/* Table grid picker: 10 columns by 8 rows, the hovered block highlighted. */
.table-picker { padding:6px 10px 8px; }
.table-picker-label { min-height:18px; margin-bottom:4px; font-size:12px; }
.table-picker-grid { display:flex; flex-direction:column; gap:2px; width:max-content; outline-offset:2px; }
.table-picker-grid:focus-visible { outline:2px solid var(--pptx-ring,#6366f1); }
.table-picker-row { display:flex; gap:2px; }
.table-picker-cell { box-sizing:border-box; width:18px; height:18px; border:1px solid var(--pptx-border,#374151); border-radius:2px; }
.table-picker-cell[data-on] { background:var(--pptx-accent,#33334d); border-color:var(--pptx-primary,#6366f1); }
.table-picker-grid[aria-disabled] { opacity:.35; pointer-events:none; }
@media (pointer:coarse),(max-width:900px) {
	.table-picker-cell { width:26px; height:26px; }
}
`;
function createTablePicker(doc, pick) {
  const el = doc.createElement("div");
  el.className = "table-picker";
  const heading = doc.createElement("div");
  heading.className = "table-picker-label";
  heading.setAttribute("aria-live", "polite");
  const grid = doc.createElement("div");
  grid.className = "table-picker-grid";
  grid.setAttribute("role", "grid");
  grid.tabIndex = 0;
  grid.dataset.menuStop = "";
  const cells = [];
  for (let row = 1; row <= TABLE_PICKER_ROWS; row += 1) {
    const line = doc.createElement("div");
    line.setAttribute("role", "row");
    line.className = "table-picker-row";
    for (let column = 1; column <= TABLE_PICKER_COLUMNS; column += 1) {
      const cell = doc.createElement("div");
      cell.setAttribute("role", "gridcell");
      cell.className = "table-picker-cell";
      cell.dataset.row = String(row);
      cell.dataset.column = String(column);
      cells.push(cell);
      line.append(cell);
    }
    grid.append(line);
  }
  el.append(heading, grid);
  let rows = 0;
  let columns = 0;
  let size = (c, r) => `${c}x${r}`;
  let title = "";
  const show = (nextRows, nextColumns) => {
    rows = nextRows;
    columns = nextColumns;
    for (const cell of cells) {
      cell.toggleAttribute(
        "data-on",
        Number(cell.dataset.row) <= rows && Number(cell.dataset.column) <= columns
      );
    }
    heading.textContent = rows > 0 ? size(columns, rows) : title;
  };
  grid.addEventListener("pointerover", (event) => {
    const cell = event.target.closest("[data-row]");
    if (cell) {
      show(Number(cell.dataset.row), Number(cell.dataset.column));
    }
  });
  grid.addEventListener("pointerleave", () => show(0, 0));
  grid.addEventListener("click", (event) => {
    const cell = event.target.closest("[data-row]");
    if (cell && !picker.disabled) {
      pick(Number(cell.dataset.row), Number(cell.dataset.column));
    }
  });
  grid.addEventListener("focus", () => show(rows || 1, columns || 1));
  grid.addEventListener("blur", () => show(0, 0));
  grid.addEventListener("keydown", (event) => {
    const step = {
      ArrowRight: [0, 1],
      ArrowLeft: [0, -1],
      ArrowDown: [1, 0],
      ArrowUp: [-1, 0]
    };
    const move = step[event.key];
    if (move) {
      event.preventDefault();
      event.stopPropagation();
      show(
        Math.min(TABLE_PICKER_ROWS, Math.max(1, (rows || 1) + move[0])),
        Math.min(TABLE_PICKER_COLUMNS, Math.max(1, (columns || 1) + move[1]))
      );
    } else if ((event.key === "Enter" || event.key === " ") && rows > 0 && !picker.disabled) {
      event.preventDefault();
      event.stopPropagation();
      pick(rows, columns);
    }
  });
  const picker = {
    el,
    disabled: false,
    sync(labels) {
      title = labels.heading;
      size = labels.size;
      grid.setAttribute("aria-label", labels.heading);
      grid.toggleAttribute("aria-disabled", picker.disabled);
      show(rows, columns);
    },
    reset: () => show(0, 0)
  };
  show(0, 0);
  return picker;
}

// src/pptx/web-components/mobile-insert-styles.ts
var MOBILE_INSERT_STYLES = `
:host { display: block; min-width: 0; color: var(--pptx-foreground, #e2e8f0); font: 13px/1.3 var(--pptx-font,var(--office-font,system-ui,sans-serif)); }
:host([hidden]), [hidden] { display: none !important; }
* { box-sizing: border-box; }
svg { flex: none; width: 26px; height: 26px; fill: none; stroke: currentColor; stroke-width: 1.5; stroke-linecap: round; stroke-linejoin: round; }
button { font: inherit; color: inherit; touch-action: manipulation; cursor: pointer; }
button:disabled { opacity: .4; cursor: default; }
button:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: 2px; }
.grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 8px; }
.tile { display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 6px; min-height: 80px; padding: 10px 6px; border: 1px solid var(--pptx-border, #33334d); border-radius: 12px; background: var(--pptx-muted, #26263a); text-align: center; overflow-wrap: anywhere; }
.tile svg { color: var(--pptx-primary, #6366f1); }
.tile:active:not(:disabled) { background: var(--pptx-accent, #33334d); }
.tile .more { width: 10px; height: 10px; margin-top: -4px; opacity: .6; }
.head { display: flex; align-items: center; gap: 4px; margin-bottom: 8px; }
.back { display: inline-flex; align-items: center; gap: 2px; min-height: 44px; padding: 0 10px 0 4px; border: 0; border-radius: 8px; background: transparent; color: var(--pptx-primary, #6366f1); }
.back svg { width: 18px; height: 18px; }
.head strong { font-size: 14px; }
.shapes { display: grid; grid-template-columns: repeat(auto-fill, minmax(48px, 1fr)); gap: 6px; }
.shape { display: flex; align-items: center; justify-content: center; min-height: 48px; padding: 0; border: 1px solid var(--pptx-border, #33334d); border-radius: 8px; background: var(--pptx-muted, #26263a); }
.shape svg { width: 22px; height: 22px; }
.rows { display: flex; flex-direction: column; gap: 6px; }
.row { display: flex; align-items: center; gap: 10px; min-height: 48px; padding: 6px 12px; border: 1px solid var(--pptx-border, #33334d); border-radius: 10px; background: var(--pptx-muted, #26263a); text-align: left; }
.row[aria-current="true"] { border-color: var(--pptx-primary, #6366f1); color: var(--pptx-primary, #6366f1); }
.row svg { width: 22px; height: 22px; color: var(--pptx-primary, #6366f1); }
${TABLE_PICKER_CSS}
.table-picker { display: grid; justify-items: center; padding: 4px 0 8px; }
.table-picker-label { font-size: 13px; }
.table-picker-cell { width: min(30px, calc((100vw - 72px) / 10)); height: min(30px, calc((100vw - 72px) / 10)); }
@media (forced-colors: active) {
	.tile, .shape, .row { border-color: ButtonText; background: Canvas; }
	.tile svg, .row svg, .back { color: ButtonText; }
	.row[aria-current="true"] { forced-color-adjust: none; border-color: Highlight; background: Highlight; color: HighlightText; }
	.row[aria-current="true"] svg { forced-color-adjust: none; color: HighlightText; }
}
`;

// raw-css:src/form/icon-picker.css?raw
var icon_picker_default = ".office-icon-picker .icon-filters {\n	display: flex;\n	align-items: center;\n	gap: 8px;\n	margin-bottom: 12px;\n}\n.office-icon-picker input[type='search'] {\n	flex: 1;\n	min-width: 0;\n	padding: 6px 8px;\n	color: var(--office-fg, #252525);\n	background: var(--office-surface, #fff);\n	border: 1px solid var(--office-border, #888);\n	border-radius: 4px;\n}\n.office-icon-picker .icon-grid {\n	display: grid;\n	grid-template-columns: repeat(auto-fill, minmax(46px, 1fr));\n	gap: 4px;\n}\n.office-icon-picker .icon-grid button {\n	display: grid;\n	place-items: center;\n	min-height: 44px;\n	background: #fff;\n	border: 1px solid var(--office-border, #aaa);\n	border-radius: 4px;\n	cursor: pointer;\n}\n.office-icon-picker .icon-grid button[aria-pressed='true'] {\n	outline: 2px solid var(--office-accent, #2266bb);\n	outline-offset: -3px;\n}\n";

// src/form/icon-picker.ts
var SVG_NAMESPACE = "http://www.w3.org/2000/svg";
var ICONS = [
  ["Arrow right", "M4 12h16m-6-6 6 6-6 6"],
  ["Bar chart", "M4 4v16h16M8 16v-4m5 4V7m5 9v-6"],
  ["Bell", "M5 17h14l-2-3V9a5 5 0 0 0-10 0v5zM10 20h4"],
  ["Calendar", "M4 6h16v14H4zM4 10h16M8 4v4m8-4v4"],
  ["Camera", "M3 7h5l2-3h4l2 3h5v13H3zM9 13a3 3 0 1 0 6 0 3 3 0 0 0-6 0z"],
  ["Check mark", "m4 12 5 5L20 6"],
  ["Clock", "M3 12a9 9 0 1 0 18 0 9 9 0 0 0-18 0zm9-5v5l3 2"],
  ["Cloud", "M7 18a4 4 0 1 1 0-8 5 5 0 0 1 9.7 1 3.5 3.5 0 1 1 .8 7z"],
  ["Document", "M6 3h8l4 4v14H6zm8 0v5h4M9 12h6m-6 4h6"],
  ["Envelope", "M3 6h18v12H3zm0 0 9 7 9-7"],
  ["Flag", "M5 21V4c4-3 7 3 14 0v10c-7 3-10-3-14 0"],
  ["Heart", "M12 20 5 13c-6-6 2-12 7-6 5-6 13 0 7 6z"],
  ["Home", "m3 11 9-8 9 8M6 9v12h12V9m-8 12v-6h4v6"],
  ["Light bulb", "M9 17v-3a6 6 0 1 1 6 0v3zm0 3h6"],
  [
    "Location pin",
    "M12 21s-7-6-7-12a7 7 0 0 1 14 0c0 6-7 12-7 12zm0-9a3 3 0 1 0 0-6 3 3 0 0 0 0 6z"
  ],
  ["Lock", "M5 10h14v11H5zm3 0V7a4 4 0 1 1 8 0v3m-4 5v2"],
  ["Person", "M8 7a4 4 0 1 0 8 0 4 4 0 0 0-8 0zM4 21v-2a8 6 0 0 1 16 0v2z"],
  ["Shield", "m12 3 8 3v6c0 4-4 7-8 9-4-2-8-5-8-9V6z"],
  ["Star", "m12 3 3 6 7 1-5 5 1 7-6-3-6 3 1-7-5-5 7-1z"]
];
function pickOfficeIcon(host2, labels = {}) {
  const doc = host2.ownerDocument;
  const registry = doc.defaultView?.customElements;
  chunkRJOR6XNG_cjs.defineDialog(registry);
  chunkAATKGZ5D_cjs.defineDialogFooter(registry);
  const dialog = doc.createElement("office-ui-dialog");
  dialog.heading = labels.heading ?? "Icons";
  dialog.closeLabel = labels.close ?? null;
  dialog.style.setProperty("--office-dialog-width", "min(420px, calc(100vw - 32px))");
  const style = doc.createElement("style");
  style.textContent = icon_picker_default;
  const body = doc.createElement("div");
  body.className = "office-icon-picker";
  const filters = doc.createElement("div");
  filters.className = "icon-filters";
  const search = doc.createElement("input");
  search.type = "search";
  search.placeholder = labels.search ?? "Search icons";
  search.setAttribute("aria-label", search.placeholder);
  const color = doc.createElement("input");
  color.type = "color";
  color.value = "#262626";
  color.setAttribute("aria-label", labels.color ?? "Icon color");
  const grid = doc.createElement("div");
  grid.className = "icon-grid";
  const empty = doc.createElement("p");
  empty.textContent = labels.empty ?? "No matching icons.";
  empty.setAttribute("role", "status");
  const footer = doc.createElement("office-ui-dialog-footer");
  footer.slot = "footer";
  filters.append(search, color);
  body.append(filters, grid, empty);
  dialog.append(style, body, footer);
  const selected = /* @__PURE__ */ new Set();
  const nameOf = (name) => labels.iconName?.(name) ?? name;
  const svgOf = (path, stroke, size) => {
    const svg = doc.createElementNS(SVG_NAMESPACE, "svg");
    svg.setAttribute("xmlns", SVG_NAMESPACE);
    svg.setAttribute("width", String(size));
    svg.setAttribute("height", String(size));
    svg.setAttribute("viewBox", "0 0 24 24");
    const shape = doc.createElementNS(SVG_NAMESPACE, "path");
    shape.setAttribute("d", path);
    shape.setAttribute("stroke", stroke);
    shape.setAttribute("fill", "none");
    shape.setAttribute("stroke-width", "1.75");
    shape.setAttribute("stroke-linecap", "round");
    shape.setAttribute("stroke-linejoin", "round");
    svg.append(shape);
    return svg;
  };
  const syncSelection = () => {
    footer.state = {
      actions: [
        { id: "cancel", label: labels.cancel ?? "Cancel" },
        {
          id: "insert",
          label: labels.insert ?? "Insert",
          variant: "primary",
          disabled: selected.size === 0
        }
      ]
    };
  };
  const render2 = () => {
    const query = search.value.trim().toLocaleLowerCase();
    const matches = ICONS.filter(
      ([name]) => [name, nameOf(name)].some((label) => label.toLocaleLowerCase().includes(query))
    );
    grid.replaceChildren(
      ...matches.map((icon2) => {
        const [name, path] = icon2;
        const button = doc.createElement("button");
        button.type = "button";
        button.title = nameOf(name);
        button.setAttribute("aria-label", button.title);
        button.setAttribute("aria-pressed", String(selected.has(icon2)));
        button.append(svgOf(path, color.value, 26));
        button.addEventListener("click", () => {
          if (!selected.delete(icon2)) selected.add(icon2);
          button.setAttribute("aria-pressed", String(selected.has(icon2)));
          syncSelection();
        });
        return button;
      })
    );
    empty.hidden = matches.length > 0;
    syncSelection();
  };
  search.addEventListener("input", render2);
  color.addEventListener("input", render2);
  render2();
  return new Promise((resolve) => {
    dialog.addEventListener("office-dialog-close", () => {
      queueMicrotask(() => dialog.remove());
      resolve([]);
    });
    footer.addEventListener("office-dialog-footer-request", (event) => {
      const { id } = event.detail;
      if (id === "insert") {
        resolve(
          [...selected].map(([name, path]) => ({
            name: nameOf(name),
            path,
            color: color.value,
            svg: svgOf(path, color.value, 96).outerHTML
          }))
        );
      }
      dialog.close();
    });
    host2.append(dialog);
    dialog.show();
  });
}

// src/form/display-clipping.ts
async function captureScreenshot(host2, clipping) {
  const image = await chunkYKJD2CKV_cjs.captureDisplayFrame(host2.ownerDocument);
  if (!image || !host2.isConnected) return void 0;
  return clipping ? pickClipping(host2, image, clipping) : image;
}
function pickClipping(host2, image, labels) {
  return new Promise((resolve) => {
    let selected;
    const picker = createDisplayRegionPicker(image, labels, (region) => {
      selected = region;
      sync();
    });
    const doc = host2.ownerDocument;
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      picker.element,
      () => {
        if (!selected) return;
        const { x, y, width, height } = selected;
        const crop = doc.createElement("canvas");
        crop.width = width;
        crop.height = height;
        const output = crop.getContext("2d");
        output?.drawImage(image, x, y, width, height, 0, 0, width, height);
        resolve(output ? crop : void 0);
        frame.dialog.close();
      },
      () => {
        resolve(void 0);
        frame.dialog.remove();
      }
    );
    function sync() {
      frame.sync(labels.heading, labels.close, labels.cancel, labels.insert, !!selected);
    }
    picker.update();
    frame.dialog.show();
  });
}
function createDisplayRegionPicker(image, labels, onChange, minimum = 1) {
  const doc = image.ownerDocument;
  const body = doc.createElement("div");
  const preview = doc.createElement("canvas");
  preview.width = image.width;
  preview.height = image.height;
  preview.style.cssText = "display:block;width:100%;height:auto;touch-action:none;cursor:crosshair";
  preview.setAttribute("aria-label", labels.heading);
  const context = preview.getContext("2d");
  if (!context) throw new Error("Could not render screen preview");
  const fields = doc.createElement("div");
  fields.style.cssText = "display:flex;flex-wrap:wrap;gap:8px;margin-block:8px";
  function field(label, initial, min, max) {
    const caption2 = doc.createElement("label");
    const control = doc.createElement("input");
    control.type = "number";
    control.required = true;
    control.value = String(initial);
    control.min = String(min);
    control.max = String(max);
    control.style.width = "8ch";
    caption2.append(label, " ", control);
    fields.append(caption2);
    return control;
  }
  const x = field(labels.x, 0, 0, image.width - 1);
  const y = field(labels.y, 0, 0, image.height - 1);
  const width = field(labels.width, image.width, Math.min(minimum, image.width), image.width);
  const height = field(labels.height, image.height, Math.min(minimum, image.height), image.height);
  const inputs = [x, y, width, height];
  body.append(preview, fields);
  const sync = () => {
    const box = {
      x: x.valueAsNumber,
      y: y.valueAsNumber,
      width: width.valueAsNumber,
      height: height.valueAsNumber
    };
    context.drawImage(image, 0, 0);
    const valid = inputs.every((input) => input.validity.valid) && box.x + box.width <= image.width && box.y + box.height <= image.height;
    if (valid && (box.width !== image.width || box.height !== image.height)) {
      context.fillStyle = "rgba(0,0,0,.55)";
      context.fillRect(0, 0, image.width, image.height);
      context.drawImage(
        image,
        box.x,
        box.y,
        box.width,
        box.height,
        box.x,
        box.y,
        box.width,
        box.height
      );
    }
    onChange(valid ? box : void 0);
  };
  const point = (event) => {
    const rect = preview.getBoundingClientRect();
    return {
      x: Math.round(
        Math.max(0, Math.min(1, (event.clientX - rect.left) / rect.width)) * image.width
      ),
      y: Math.round(
        Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height)) * image.height
      )
    };
  };
  let origin;
  preview.addEventListener("pointerdown", (event) => {
    if (!event.isPrimary || event.button !== 0) return;
    origin = point(event);
    preview.setPointerCapture(event.pointerId);
  });
  preview.addEventListener("pointermove", (event) => {
    if (!event.isPrimary || !origin) return;
    const cursor = point(event);
    x.value = String(Math.min(image.width - 1, origin.x, cursor.x));
    y.value = String(Math.min(image.height - 1, origin.y, cursor.y));
    width.value = String(Math.max(1, Math.abs(origin.x - cursor.x)));
    height.value = String(Math.max(1, Math.abs(origin.y - cursor.y)));
    sync();
  });
  preview.addEventListener("lostpointercapture", () => {
    origin = void 0;
  });
  for (const input of inputs) input.addEventListener("input", sync);
  return { element: body, update: sync };
}

// src/form/display-recording-region.ts
function cropDisplayStream(preview, source, region) {
  const { image, video } = preview;
  const canvas = image.ownerDocument.createElement("canvas");
  canvas.width = region.width;
  canvas.height = region.height;
  const context = canvas.getContext("2d");
  if (!context) throw new Error("Could not render the selected screen area");
  const draw = () => {
    if (video.readyState < HTMLMediaElement.HAVE_CURRENT_DATA) return;
    const scaleX = video.videoWidth / image.width;
    const scaleY = video.videoHeight / image.height;
    context.drawImage(
      video,
      region.x * scaleX,
      region.y * scaleY,
      region.width * scaleX,
      region.height * scaleY,
      0,
      0,
      canvas.width,
      canvas.height
    );
  };
  draw();
  const stream = canvas.captureStream(30);
  for (const track of source.getAudioTracks()) stream.addTrack(track);
  const timer = setInterval(draw, 1e3 / 30);
  return { stream, release: () => clearInterval(timer) };
}

// raw-css:src/pptx/web-components/ribbon-recording-dock.css?raw
var ribbon_recording_dock_default = ".pptx-recording-dock {\n	position: fixed;\n	z-index: calc(var(--office-z-popover) + 2);\n	inset: max(8px, env(safe-area-inset-top)) 0 auto;\n	margin: 0 auto;\n	width: max-content;\n	max-width: calc(100% - 16px);\n	box-sizing: border-box;\n	padding: 4px;\n	border: 1px solid var(--office-border);\n	border-radius: var(--office-radius-lg);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: 500 var(--office-font-size)/1.25 var(--office-font);\n	box-shadow: var(--office-shadow-lg);\n}\n.pptx-recording-dock::backdrop {\n	pointer-events: none;\n}\n.pptx-recording-strip,\n.pptx-recording-actions {\n	display: flex;\n	align-items: center;\n	gap: 4px;\n}\n.pptx-recording-strip {\n	justify-content: space-between;\n}\n.pptx-recording-actions {\n	flex-wrap: wrap;\n	padding-top: 3px;\n	border-top: 1px solid var(--office-border);\n}\n.pptx-recording-actions[hidden] {\n	display: none;\n}\n.pptx-recording-dock button {\n	min-block-size: 36px;\n	padding: 4px 8px;\n	border: 1px solid transparent;\n	border-radius: var(--office-radius);\n	color: inherit;\n	font: inherit;\n	background: transparent;\n	cursor: pointer;\n}\n.pptx-recording-dock button:hover,\n.pptx-recording-dock button[aria-pressed='true'] {\n	background: var(--office-selected);\n}\n.pptx-recording-dock button:focus-visible {\n	outline: 2px solid var(--office-accent);\n	outline-offset: -2px;\n}\n.pptx-recording-dock .pptx-recording-handle {\n	display: inline-flex;\n	align-items: center;\n	gap: 8px;\n}\n.pptx-recording-indicator {\n	width: 8px;\n	height: 8px;\n	border-radius: 50%;\n	background: var(--office-danger);\n}\n.pptx-recording-dock[data-paused] .pptx-recording-indicator {\n	box-sizing: border-box;\n	border: 1px solid var(--office-danger);\n	background: transparent;\n}\n.pptx-recording-elapsed {\n	padding-inline: 4px 8px;\n	font-variant-numeric: tabular-nums;\n}\n@media (pointer: coarse) {\n	.pptx-recording-dock button {\n		min-block-size: 44px;\n	}\n}\n@media (forced-colors: active) {\n	.pptx-recording-dock button:focus-visible {\n		outline-color: Highlight;\n	}\n	.pptx-recording-dock button[aria-pressed='true'] {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n	.pptx-recording-dock button[aria-pressed='true']:focus-visible {\n		outline-color: HighlightText;\n	}\n	.pptx-recording-indicator {\n		forced-color-adjust: none;\n		background: CanvasText;\n	}\n	.pptx-recording-dock[data-paused] .pptx-recording-indicator {\n		border-color: CanvasText;\n		background: Canvas;\n	}\n}\n";

// src/pptx/web-components/ribbon-recording-dock.ts
function showRecordingDock(host2, recorder, text, discard) {
  const doc = host2.ownerDocument;
  const view = doc.defaultView;
  const listeners = new AbortController();
  const { signal } = listeners;
  const canHover = view?.matchMedia("(hover: hover)").matches === true;
  const dock = doc.createElement("div");
  dock.className = "pptx-recording-dock";
  dock.setAttribute("role", "group");
  dock.setAttribute("aria-label", text("pptx.insert.screenRecording", "Screen Recording"));
  dock.setAttribute("popover", "manual");
  const style = doc.createElement("style");
  style.textContent = chunkYKQC6SDC_cjs.withTokens(ribbon_recording_dock_default);
  function button(caption2, action) {
    const control = doc.createElement("button");
    control.type = "button";
    control.textContent = caption2;
    control.addEventListener("click", action, { signal });
    return control;
  }
  const handle = button(
    text("pptx.insert.recordingControls", "Recording controls"),
    () => setExpanded(panel.hidden === true)
  );
  handle.className = "pptx-recording-handle";
  const indicator = doc.createElement("span");
  indicator.className = "pptx-recording-indicator";
  indicator.setAttribute("aria-hidden", "true");
  handle.prepend(indicator);
  const elapsed = doc.createElement("span");
  elapsed.className = "pptx-recording-elapsed";
  elapsed.setAttribute("role", "timer");
  elapsed.setAttribute("aria-label", text("pptx.presenter.elapsed", "Elapsed"));
  const strip = doc.createElement("div");
  strip.className = "pptx-recording-strip";
  strip.append(handle, elapsed);
  const pauseLabel = text("pptx.rehearse.pause", "Pause");
  const resumeLabel = text("pptx.rehearse.resume", "Resume");
  const pause = button(pauseLabel, () => {
    if (recorder.state === "recording") recorder.pause();
    else if (recorder.state === "paused") recorder.resume();
  });
  const stop = button(text("pptx.followMode.stop", "Stop"), () => {
    if (recorder.state !== "inactive") recorder.stop();
  });
  const cancel = button(text("pptx.common.cancel", "Cancel"), discard);
  let pinned = false;
  const pin = button(text("pptx.insert.pinRecordingDock", "Pin dock"), () => {
    pinned = !pinned;
    pin.setAttribute("aria-pressed", String(pinned));
    scheduleCollapse();
  });
  pin.setAttribute("aria-pressed", "false");
  const panel = doc.createElement("div");
  panel.className = "pptx-recording-actions";
  panel.append(pause, stop, pin, cancel);
  dock.append(style, strip, panel);
  let collapseTimer;
  function setExpanded(expanded) {
    if (!expanded && panel.matches(":focus-within")) handle.focus();
    panel.hidden = !expanded;
    handle.setAttribute("aria-expanded", String(expanded));
  }
  function scheduleCollapse() {
    view?.clearTimeout(collapseTimer);
    if (!signal.aborted && canHover && !pinned && !dock.matches(":hover") && !panel.matches(":focus-within")) {
      collapseTimer = view?.setTimeout(() => setExpanded(false), 2200);
    }
  }
  dock.addEventListener(
    "pointerenter",
    () => {
      if (!canHover) return;
      view?.clearTimeout(collapseTimer);
      setExpanded(true);
    },
    { signal }
  );
  dock.addEventListener("pointerleave", scheduleCollapse, { signal });
  dock.addEventListener("focusin", scheduleCollapse, { signal });
  dock.addEventListener("focusout", () => queueMicrotask(scheduleCollapse), { signal });
  let runningSince = performance.now();
  let recordedMs = 0;
  function syncTime() {
    const ongoingMs = runningSince === void 0 ? 0 : performance.now() - runningSince;
    elapsed.textContent = chunkJKIRL6YJ_cjs.formatMediaTime(Math.floor((recordedMs + ongoingMs) / 1e3)).slice(0, -2);
  }
  recorder.addEventListener(
    "pause",
    () => {
      if (runningSince !== void 0) recordedMs += performance.now() - runningSince;
      runningSince = void 0;
      dock.dataset.paused = "";
      pause.textContent = resumeLabel;
      syncTime();
    },
    { signal }
  );
  recorder.addEventListener(
    "resume",
    () => {
      runningSince = performance.now();
      delete dock.dataset.paused;
      pause.textContent = pauseLabel;
    },
    { signal }
  );
  const clock = view?.setInterval(() => {
    if (!host2.isConnected) discard();
    else syncTime();
  }, 250);
  view?.addEventListener("pagehide", discard, { signal, once: true });
  const previousFocus = chunkRC3VAESC_cjs.modalActiveElement(doc);
  host2.append(dock);
  if (typeof dock.showPopover === "function") dock.showPopover();
  setExpanded(true);
  syncTime();
  handle.focus({ preventScroll: true });
  scheduleCollapse();
  return () => {
    const focused = dock.matches(":focus-within");
    listeners.abort();
    view?.clearInterval(clock);
    view?.clearTimeout(collapseTimer);
    dock.remove();
    if (focused && previousFocus instanceof HTMLElement && previousFocus.isConnected) {
      previousFocus.focus({ preventScroll: true });
    }
  };
}

// src/pptx/web-components/ribbon-capture.ts
async function pickScreenshot(host2, canvasSize, clip, text) {
  const selected = await captureScreenshot(
    host2,
    clip ? {
      heading: text("pptx.insert.screenClipping", "Screen Clipping"),
      close: text("pptx.common.close", "Close"),
      cancel: text("pptx.common.cancel", "Cancel"),
      insert: text("pptx.common.insert", "Insert"),
      x: text("pptx.inspector.x", "X"),
      y: text("pptx.inspector.y", "Y"),
      width: text("pptx.inspector.w", "Width"),
      height: text("pptx.inspector.h", "Height")
    } : void 0
  );
  if (!selected) return void 0;
  const scale = Math.min(1, canvasSize.width / selected.width, canvasSize.height / selected.height);
  const width = selected.width * scale;
  const height = selected.height * scale;
  const name = text("pptx.insert.screenshot", "Screenshot");
  return {
    ...pptx.createImageElement(selected.toDataURL("image/png"), {
      x: (canvasSize.width - width) / 2,
      y: (canvasSize.height - height) / 2,
      width,
      height,
      altText: name
    }),
    name
  };
}
function pickScreenRecording(host2, canvasSize, text) {
  const doc = host2.ownerDocument;
  const heading = text("pptx.insert.screenRecording", "Screen Recording");
  const body = doc.createElement("div");
  const registry = doc.defaultView?.customElements;
  if (registry) chunkYKJD2CKV_cjs.definePptxCheckbox(registry);
  const options = doc.createElement("div");
  function checkbox(caption2) {
    const field = doc.createElement("pptx-ui-checkbox");
    field.checked = true;
    const label = doc.createElement("label");
    label.style.display = "block";
    field.setAttribute("aria-label", caption2);
    label.append(field, " ", caption2);
    options.append(label);
    return field;
  }
  const audio = checkbox(text("pptx.insert.captureAudio", "Include shared audio"));
  const pointer = checkbox(text("pptx.insert.recordPointer", "Record pointer"));
  const select = doc.createElement("button");
  select.type = "button";
  select.textContent = text("pptx.insert.selectArea", "Select Area");
  const previewPanel = doc.createElement("div");
  const controls2 = doc.createElement("div");
  controls2.style.cssText = "display:flex;gap:8px;margin-block:12px";
  const status = doc.createElement("div");
  status.setAttribute("role", "alert");
  controls2.append(select);
  body.append(options, controls2, previewPanel, status);
  return new Promise((resolve, reject) => {
    const abort = new AbortController();
    let busy = false;
    let source;
    let preview;
    let region;
    function clearSelection() {
      source?.getVideoTracks()[0]?.removeEventListener("ended", clearSelection);
      if (source) chunkYKJD2CKV_cjs.stopDisplayCapture(source);
      source = void 0;
      preview?.release();
      preview = void 0;
      region = void 0;
      previewPanel.replaceChildren();
      sync();
    }
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      body,
      () => {
        if (busy) return;
        void start();
      },
      () => {
        abort.abort();
        clearSelection();
        resolve(void 0);
        frame.dialog.remove();
      }
    );
    const sync = () => {
      audio.disabled = busy || !!source;
      pointer.disabled = audio.disabled;
      select.hidden = busy || !!source;
      previewPanel.hidden = busy;
      frame.sync(
        heading,
        text("pptx.common.close", "Close"),
        text("pptx.common.cancel", "Cancel"),
        text("pptx.titleBar.record", "Record"),
        !busy && (!preview || !!region)
      );
    };
    select.addEventListener("click", () => void selectArea());
    async function selectArea() {
      busy = true;
      status.textContent = "";
      sync();
      try {
        source = await chunkYKJD2CKV_cjs.openDisplayCapture(audio.checked, abort.signal, pointer.checked);
        if (!source) return;
        const capture = source;
        const next = await chunkYKJD2CKV_cjs.previewDisplay(doc, capture);
        if (abort.signal.aborted || capture.getVideoTracks()[0]?.readyState !== "live") {
          next.release();
          clearSelection();
          return;
        }
        preview = next;
        capture.getVideoTracks()[0]?.addEventListener("ended", clearSelection, { once: true });
        const picker = createDisplayRegionPicker(
          preview.image,
          {
            heading: select.textContent ?? "",
            x: text("pptx.inspector.x", "X"),
            y: text("pptx.inspector.y", "Y"),
            width: text("pptx.inspector.w", "Width"),
            height: text("pptx.inspector.h", "Height")
          },
          (value) => {
            region = value;
            sync();
          },
          64
        );
        previewPanel.append(picker.element);
        picker.update();
      } catch {
        clearSelection();
        showFailure();
      } finally {
        busy = false;
        sync();
        previewPanel.querySelector("input")?.focus();
      }
    }
    function showFailure() {
      status.textContent = text("pptx.graphic.insertFailed", "Could not insert the selected item.");
    }
    async function start() {
      busy = true;
      status.textContent = "";
      sync();
      let recording;
      let closeDock;
      let discarded = false;
      try {
        source ??= await chunkYKJD2CKV_cjs.openDisplayCapture(audio.checked, abort.signal, pointer.checked);
        if (!source || abort.signal.aborted || !host2.isConnected) return;
        const track = source.getVideoTracks()[0];
        track?.removeEventListener("ended", clearSelection);
        if (track?.readyState !== "live") throw new Error("Screen sharing ended");
        if (preview && region) {
          const crop = cropDisplayStream(preview, source, region);
          recording = chunkYKJD2CKV_cjs.startDisplayRecording(crop.stream, source, crop.release);
        } else {
          recording = chunkYKJD2CKV_cjs.startDisplayRecording(source);
        }
        frame.dialog.open = false;
        const capture = recording;
        closeDock = showRecordingDock(host2, capture.recorder, text, () => {
          discarded = true;
          capture.cancel();
        });
        const blob = await capture.result;
        closeDock();
        closeDock = void 0;
        if (discarded || abort.signal.aborted || !host2.isConnected) {
          resolve(void 0);
          return;
        }
        if (!blob) throw new Error("No screen recording data");
        const mimeType = blob.type.split(";")[0] ?? "video/webm";
        const file = new File(
          [blob],
          mimeType === "video/mp4" ? "screen-recording.mp4" : "screen-recording.webm",
          { type: mimeType }
        );
        const media = await chunkYKJD2CKV_cjs.mediaElementFromFile(file, canvasSize, doc);
        if (!media) throw new Error("Could not insert screen recording");
        resolve(host2.isConnected ? { ...media, name: heading } : void 0);
      } catch (error) {
        if (recording) {
          recording.cancel();
          if (host2.isConnected && !discarded) reject(error);
          else resolve(void 0);
        } else if (!abort.signal.aborted) {
          showFailure();
        }
      } finally {
        closeDock?.();
        busy = false;
        clearSelection();
        if (recording) frame.dialog.remove();
      }
    }
    sync();
    frame.dialog.show();
  });
}
var FALLBACK_DOWNLOAD_NAME = "presentation.pptx";
var EXPORT_BASE_NAME_FALLBACK = "presentation";
var DEFAULT_EXPORT_STRIP_EXTENSIONS = ["pptx", "pdf", "png", "gif", "webm", "mp4"];
var REVOKE_DELAY_MS = 6e4;
var ANCHOR_REMOVE_DELAY_MS = 200;
var OPEN_REVOKE_DELAY_MS = 6e4;
function sanitizeDownloadFilename(input) {
  if (typeof input !== "string" || input.trim().length === 0) {
    return FALLBACK_DOWNLOAD_NAME;
  }
  let cleaned = input.replace(/[\x00-\x1f\x7f"\\/:*?<>|]/gu, "_").replace(/\.\./gu, "__").replace(/^\.+/u, "").trim();
  if (cleaned.length === 0) {
    return FALLBACK_DOWNLOAD_NAME;
  }
  if (cleaned.length > 200) {
    const dot = cleaned.lastIndexOf(".");
    if (dot > 0 && cleaned.length - dot <= 16) {
      const ext = cleaned.slice(dot);
      cleaned = cleaned.slice(0, 200 - ext.length) + ext;
    } else {
      cleaned = cleaned.slice(0, 200);
    }
  }
  return cleaned;
}
function resolveExportBaseName(sourceName, extensions = DEFAULT_EXPORT_STRIP_EXTENSIONS) {
  if (sourceName === void 0) {
    return EXPORT_BASE_NAME_FALLBACK;
  }
  const pattern = new RegExp(`\\.(?:${extensions.join("|")})$`, "iu"), trimmed = sourceName.trim().replace(pattern, "");
  return trimmed === "" ? EXPORT_BASE_NAME_FALLBACK : trimmed;
}
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob), anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = sanitizeDownloadFilename(filename);
  document.body.appendChild(anchor);
  anchor.click();
  setTimeout(() => anchor.remove(), ANCHOR_REMOVE_DELAY_MS);
  setTimeout(() => URL.revokeObjectURL(url), REVOKE_DELAY_MS);
}
function downloadDataUrl(dataUrl, filename) {
  if (!/^(?:data|blob):/iu.test(dataUrl)) {
    return;
  }
  const anchor = document.createElement("a");
  anchor.href = dataUrl;
  anchor.download = sanitizeDownloadFilename(filename);
  document.body.appendChild(anchor);
  anchor.click();
  setTimeout(() => {
    anchor.remove();
  }, ANCHOR_REMOVE_DELAY_MS);
}
function dataUrlToBlob(dataUrl) {
  const match = /^data:(?<mime>[^;,]*)(?<base64>;base64)?,(?<payload>[\s\S]*)$/u.exec(dataUrl);
  if (!match?.groups) {
    return void 0;
  }
  const mime = match.groups.mime || "application/octet-stream", isBase64 = Boolean(match.groups.base64), payload = match.groups.payload ?? "";
  try {
    if (isBase64) {
      const binary = atob(payload), bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) {
        bytes[i] = binary.charCodeAt(i);
      }
      return new Blob([bytes], { type: mime });
    }
    return new Blob([decodeURIComponent(payload)], { type: mime });
  } catch {
    return void 0;
  }
}
function openUrlInNewTab(url) {
  const blob = opc.isBrowserOpenableDataUrl(url) ? dataUrlToBlob(url) : void 0;
  if (!blob) {
    return false;
  }
  const target = URL.createObjectURL(blob), opened = window.open(target, "_blank");
  if (opened) {
    try {
      opened.opener = null;
    } catch {
    }
  }
  setTimeout(() => {
    URL.revokeObjectURL(target);
  }, OPEN_REVOKE_DELAY_MS);
  return opened !== null;
}
function openOrDownloadPayload(url, fileName, download = false) {
  if (!download && openUrlInNewTab(url)) {
    return;
  }
  downloadDataUrl(url, fileName);
}

// src/pptx/web-components/ribbon-deck-insert.ts
var MAX_SOURCE_BYTES = 64 * 1024 * 1024;
function selectOption(doc, value, label) {
  const option = doc.createElement("option");
  option.value = value;
  option.textContent = label;
  return option;
}
function pickReuseSlides(host2, text) {
  const doc = host2.ownerDocument;
  const registry = doc.defaultView?.customElements;
  if (registry) chunkYKJD2CKV_cjs.definePptxCheckbox(registry);
  const body = doc.createElement("div");
  const file = doc.createElement("input");
  file.type = "file";
  file.accept = ".pptx,.pptm,.ppsx";
  file.setAttribute("aria-label", text("pptx.insert.reuseSlides", "Reuse Slides"));
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  const list = doc.createElement("fieldset");
  list.style.cssText = "max-height:45vh;overflow:auto";
  body.append(file, status, list);
  return new Promise((resolve) => {
    let source;
    let request = 0;
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      body,
      () => {
        const indexes = chosen();
        if (!source || !indexes.length) return;
        resolve({ source, indexes });
        frame.dialog.close();
      },
      () => {
        request += 1;
        resolve(void 0);
        frame.dialog.remove();
      }
    );
    const chosen = () => [...list.querySelectorAll("pptx-ui-checkbox")].filter((checkbox) => checkbox.checked).map((checkbox) => Number(checkbox.value));
    const sync = () => frame.sync(
      text("pptx.insert.reuseSlides", "Reuse Slides"),
      text("pptx.common.close", "Close"),
      text("pptx.common.cancel", "Cancel"),
      text("pptx.common.insert", "Insert"),
      !!source && chosen().length > 0
    );
    list.addEventListener("change", sync);
    file.addEventListener("change", () => {
      const selected = file.files?.[0];
      const token = ++request;
      source = void 0;
      list.replaceChildren();
      status.textContent = "";
      sync();
      if (selected) void read(selected, token);
    });
    async function read(selected, token) {
      const handler = new pptx.PptxHandler();
      try {
        if (selected.size > MAX_SOURCE_BYTES) throw new Error("The source file is too large");
        const bytes = await selected.arrayBuffer();
        const data = await handler.load(bytes, {
          eagerDecodeImages: false,
          allowExternalImages: false
        });
        if (token !== request) return;
        source = bytes;
        for (const [index, slide] of data.slides.entries()) {
          const checkbox = doc.createElement("pptx-ui-checkbox");
          checkbox.value = String(index);
          const title = slide.name || slide.elements.map(chunkYKJD2CKV_cjs.collectElementText).find(Boolean)?.trim().slice(0, 96);
          const name = text("pptx.zoom.slideNumber", "Slide {{number}}", { number: index + 1 });
          const label = doc.createElement("label");
          label.style.display = "block";
          const slideLabel = title ? name + " \xB7 " + title : name;
          checkbox.setAttribute("aria-label", slideLabel);
          label.append(checkbox, " ", slideLabel);
          list.append(label);
        }
        sync();
      } catch {
        if (token === request)
          status.textContent = text(
            "pptx.graphic.insertFailed",
            "Could not insert the selected item."
          );
      } finally {
        handler.dispose();
      }
    }
    sync();
    frame.dialog.show();
  });
}
function pickPhotoAlbum(host2, text) {
  const doc = host2.ownerDocument;
  const registry = doc.defaultView?.customElements;
  if (registry) {
    chunkYKJD2CKV_cjs.definePptxCheckbox(registry);
    chunkYKJD2CKV_cjs.definePptxSelect(registry);
  }
  const heading = text("pptx.insert.photoAlbum", "Photo Album");
  const body = doc.createElement("div");
  const title = doc.createElement("input");
  title.value = heading;
  title.setAttribute("aria-label", text("pptx.insert.albumTitle", "Album title"));
  const file = doc.createElement("input");
  file.type = "file";
  file.accept = "image/png,image/jpeg,image/gif,image/webp,image/bmp";
  file.multiple = true;
  file.setAttribute("aria-label", text("pptx.insert.pictures", "Pictures"));
  const list = doc.createElement("pptx-ui-select");
  list.setAttribute("aria-label", text("pptx.insert.pictures", "Pictures"));
  const row = doc.createElement("div");
  row.style.cssText = "display:flex;flex-wrap:wrap;gap:8px";
  const layout = doc.createElement("pptx-ui-select");
  const layoutLabel = doc.createElement("label");
  const layoutName = text("pptx.insert.picturesPerSlide", "Pictures per slide");
  layout.setAttribute("aria-label", layoutName);
  layoutLabel.append(layoutName, " ", layout);
  layout.append(...["1", "2", "4"].map((value) => selectOption(doc, value, value)));
  layout.value = "1";
  const captions = doc.createElement("pptx-ui-checkbox");
  const captionsLabel = doc.createElement("label");
  const captionsName = text("pptx.insert.albumCaptions", "Captions below pictures");
  captions.setAttribute("aria-label", captionsName);
  captionsLabel.append(captions, " ", captionsName);
  const up = doc.createElement("button");
  up.type = "button";
  up.textContent = text("pptx.customShows.moveUp", "Move Up");
  const down = doc.createElement("button");
  down.type = "button";
  down.textContent = text("pptx.customShows.moveDown", "Move Down");
  const remove = doc.createElement("button");
  remove.type = "button";
  remove.textContent = text("pptx.common.remove", "Remove");
  row.append(up, down, remove);
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  body.style.cssText = "display:grid;gap:8px";
  body.append(title, file, list, row, layoutLabel, captionsLabel, status);
  return new Promise((resolve) => {
    const files = [];
    const abort = new AbortController();
    let working = false;
    const onClose = () => {
      abort.abort();
      resolve(void 0);
      frame.dialog.remove();
    };
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      body,
      () => {
        if (!working) void prepare();
      },
      onClose
    );
    const sync = () => {
      const index = list.selectedIndex;
      up.disabled = working || index <= 0;
      down.disabled = working || index < 0 || index >= files.length - 1;
      remove.disabled = working || index < 0;
      for (const control of [file, list, title, layout, captions]) control.disabled = working;
      frame.sync(
        heading,
        text("pptx.common.close", "Close"),
        text("pptx.common.cancel", "Cancel"),
        text("pptx.insert.createAlbum", "Create Album"),
        !working && !!title.value.trim() && files.length > 0
      );
    };
    const repaint = (index) => {
      list.replaceChildren(
        ...files.map((selected, position) => selectOption(doc, String(position), selected.name))
      );
      list.selectedIndex = Math.min(index, files.length - 1);
      sync();
    };
    const move = (offset) => {
      const index = list.selectedIndex;
      const neighbor = index + offset;
      const selected = files[index];
      if (!selected || !files[neighbor]) return;
      files[index] = files[neighbor];
      files[neighbor] = selected;
      repaint(neighbor);
    };
    up.addEventListener("click", () => move(-1));
    down.addEventListener("click", () => move(1));
    remove.addEventListener("click", () => {
      if (list.selectedIndex < 0) return;
      files.splice(list.selectedIndex, 1);
      repaint(list.selectedIndex);
    });
    list.addEventListener("change", sync);
    title.addEventListener("input", sync);
    file.addEventListener("change", () => {
      const selected = Array.from(file.files ?? []);
      file.value = "";
      if (files.length + selected.length > 100 || [...files, ...selected].reduce((sum, item) => sum + item.size, 0) > MAX_SOURCE_BYTES) {
        status.textContent = text(
          "pptx.graphic.insertFailed",
          "Could not insert the selected item."
        );
        return;
      }
      status.textContent = "";
      files.push(...selected);
      repaint(files.length - selected.length);
    });
    async function prepare() {
      working = true;
      sync();
      try {
        const pictures = [];
        for (const selected of files) {
          const image = await chunkZJFN5POF_cjs.createImageElementFromFile(
            selected,
            { width: 4096, height: 4096 },
            abort.signal
          );
          if (abort.signal.aborted) return;
          if (!image?.imageData) throw new Error("Could not read picture");
          pictures.push({
            data: image.imageData,
            width: image.width,
            height: image.height,
            caption: selected.name.replace(/\.[^.]+$/u, "")
          });
        }
        const perSlide = layout.value === "4" ? 4 : layout.value === "2" ? 2 : 1;
        resolve({
          title: title.value.trim(),
          pictures,
          picturesPerSlide: perSlide,
          captions: captions.checked
        });
        frame.dialog.close();
      } catch {
        status.textContent = text(
          "pptx.graphic.insertFailed",
          "Could not insert the selected item."
        );
      } finally {
        working = false;
        sync();
      }
    }
    sync();
    frame.dialog.show();
  });
}
async function downloadPhotoAlbum(options) {
  const bytes = await pptx.createPhotoAlbum(options);
  const name = options.title.replace(/[<>:"/\\|?*]/gu, "_").slice(0, 100);
  downloadBlob(
    new Blob([bytes.slice()], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    }),
    name + ".pptx"
  );
}

// src/pptx/web-components/cameo-insert.ts
var POSTER = '<svg xmlns="http://www.w3.org/2000/svg" width="192" height="192" viewBox="0 0 192 192"><rect width="192" height="192" fill="#28394c"/><circle cx="96" cy="72" r="28" fill="#9eafc3"/><path d="M40 166v-10a56 56 0 0 1 112 0v10Z" fill="#9eafc3"/></svg>';
async function createCameoElement(doc, { width, height }, name) {
  const size = Math.min(width, height) * 0.3;
  const poster = await chunkYKJD2CKV_cjs.renderLocalSvg(doc, POSTER, 192, 192);
  return {
    type: "image",
    id: chunkAG5KC57I_cjs.generateElementId(),
    name,
    altText: name,
    x: width - size - width * 0.05,
    y: height - size - height * 0.05,
    width: size,
    height: size,
    shapeType: "ellipse",
    cropShape: "ellipse",
    imageData: poster.toDataURL("image/png"),
    liveFeed: true
  };
}

// src/pptx/web-components/zoom-cover-image.ts
var ZOOM_COVER_TYPES = "image/png,image/jpeg,image/webp,image/gif";
async function zoomCover(doc, file) {
  if (file.size > 16 * 1024 * 1024) throw new Error("The Zoom cover image is too large.");
  const bitmap = await createImageBitmap(file);
  try {
    const scale = Math.min(1, 360 / Math.max(bitmap.width, bitmap.height));
    const canvas = doc.createElement("canvas");
    canvas.width = Math.max(1, Math.round(bitmap.width * scale));
    canvas.height = Math.max(1, Math.round(bitmap.height * scale));
    const context = canvas.getContext("2d");
    if (!context) throw new Error("Could not render the Zoom cover image.");
    context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    return canvas.toDataURL("image/png");
  } finally {
    bitmap.close();
  }
}

// src/pptx/web-components/ribbon-zoom-picker.ts
function pickRibbonZoom(host2, target, kind, text, current, onInserted) {
  const doc = host2.ownerDocument;
  const registry = doc.defaultView?.customElements;
  if (registry) {
    chunkYKJD2CKV_cjs.definePptxCheckbox(registry);
    chunkYKJD2CKV_cjs.definePptxRadio(registry);
  }
  const heading = {
    slide: text("pptx.zoom.slideZoom", "Slide Zoom"),
    section: text("pptx.zoom.sectionZoom", "Section Zoom"),
    summary: text("pptx.zoom.summaryZoom", "Summary Zoom")
  }[kind];
  const options = chunkYKJD2CKV_cjs.zoomChoices(target.slides, target.slideIndex, kind);
  const body = doc.createElement("div");
  const list = doc.createElement("fieldset");
  const title = doc.createElement("legend");
  const multiple = kind === "summary";
  title.textContent = multiple ? text("pptx.graphic.zoomSummaryTargets", "Choose the first slide of each section") : kind === "slide" ? text("pptx.graphic.zoomSlideTargets", "Choose a slide") : text("pptx.graphic.zoomSectionTargets", "Choose sections");
  list.append(title);
  body.append(list);
  const keepUnused = doc.createElement("pptx-ui-checkbox");
  keepUnused.checked = true;
  if (multiple && target.sections.length) {
    const keepLabel = doc.createElement("label");
    const name = text("pptx.graphic.zoomKeepUnusedSections", "Keep unused sections");
    keepUnused.setAttribute("aria-label", name);
    keepLabel.append(keepUnused, ` ${name}`);
    body.append(keepLabel);
  }
  const settings = zoomInsertSettings(body, kind, text);
  const sectionStarts = /* @__PURE__ */ new Set();
  const radioGroup = chunkAG5KC57I_cjs.generateElementId();
  const entries = options.map((choice) => {
    const label = doc.createElement("label");
    label.style.display = "block";
    const input = multiple ? doc.createElement("pptx-ui-checkbox") : doc.createElement("pptx-ui-radio");
    if ("name" in input) input.name = radioGroup;
    const startsSection = Boolean(
      choice.slide.sectionId && !sectionStarts.has(choice.slide.sectionId)
    );
    if (choice.slide.sectionId) sectionStarts.add(choice.slide.sectionId);
    input.checked = multiple && startsSection;
    const slideLabel = text("pptx.zoom.slideNumber", "Slide {{number}}", {
      number: choice.index + 1
    });
    const name = kind !== "section" ? [slideLabel, choice.slide.name || startsSection && choice.slide.sectionName].filter(Boolean).join(" \xB7 ") : choice.slide.sectionName || slideLabel;
    input.setAttribute("aria-label", name);
    label.append(input, ` ${name}`);
    list.append(label);
    return { input, choice, name };
  });
  return new Promise((resolve, reject) => {
    let committing = false;
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      body,
      () => {
        const selected = entries.filter(({ input }) => input.checked);
        if (committing || !selected.length || !settings.duration.checkValidity()) return;
        committing = true;
        for (const { input } of entries) input.disabled = true;
        keepUnused.disabled = true;
        const { cover, ...format } = settings.read();
        settings.disable();
        sync();
        void Promise.all(
          selected.map(async ({ choice, name }) => {
            const { width, height } = target.canvasSize;
            if (cover) {
              return { ...choice, title: name, preview: await zoomCover(doc, cover) };
            }
            const preview = await chunkYKJD2CKV_cjs.renderZoomSlidePreview(
              doc,
              choice.slide,
              width,
              height,
              format.zoomShowBackground === false
            );
            return { ...choice, title: name, preview };
          })
        ).then((previews) => {
          if (!frame.dialog.open) return;
          const live = current();
          if (!live) return frame.dialog.close();
          if (multiple) {
            const prepared = summaryZoomOperations.prepareSummaryZoom(
              live.slides,
              live.sections,
              previews.map(({ slide, title: title2, preview }) => ({
                slideId: slide.id,
                title: title2,
                preview
              })),
              {
                name: heading,
                defaultSectionName: text("pptx.sections.defaultName", "Untitled Section"),
                keepUnused: keepUnused.checked
              }
            );
            if (prepared) {
              const zoom = chunkYKJD2CKV_cjs.createRibbonZoom(
                "summary",
                prepared.entries,
                live.canvasSize,
                heading
              );
              if (zoom && live.insertSummary) {
                Object.assign(zoom, format);
                for (const tile of zoom.summaryTargets ?? []) Object.assign(tile, format);
                const { width, height } = live.canvasSize;
                prepared.result.slides[prepared.result.slideIndex]?.elements.push(
                  {
                    type: "text",
                    id: chunkAG5KC57I_cjs.generateElementId(),
                    text: heading,
                    x: width * 0.09,
                    y: height * 0.035,
                    width: width * 0.82,
                    height: height * 0.1,
                    textStyle: {
                      fontSize: 32,
                      bold: true,
                      color: live.themeColors?.dk1 ?? "#000000"
                    }
                  },
                  zoom
                );
                live.insertSummary(prepared.result);
                frame.dialog.close();
                onInserted?.();
                return;
              }
            }
            frame.dialog.close();
            return;
          }
          const choices = chunkYKJD2CKV_cjs.zoomChoices(live.slides, live.slideIndex, kind);
          const resolved = previews.flatMap((preview) => {
            const choice = choices.find(
              ({ slide, sectionId }) => slide.id === preview.slide.id && sectionId === preview.sectionId
            );
            return choice ? [{ ...preview, ...choice }] : [];
          });
          if (resolved.length === previews.length) {
            const zoom = chunkYKJD2CKV_cjs.createRibbonZoom(kind, resolved, live.canvasSize, heading);
            resolve(zoom && { ...zoom, ...format });
          }
          frame.dialog.close();
        }).catch((error) => {
          if (!frame.dialog.open) return;
          reject(error);
          frame.dialog.close();
        });
      },
      () => {
        resolve(void 0);
        frame.dialog.remove();
      }
    );
    const sync = () => frame.sync(
      heading,
      text("pptx.common.close", "Close"),
      text("pptx.common.cancel", "Cancel"),
      text("pptx.common.insert", "Insert"),
      !committing && settings.duration.checkValidity() && entries.some(({ input }) => input.checked)
    );
    list.addEventListener("change", sync);
    settings.duration.addEventListener("input", sync);
    sync();
    frame.dialog.show();
  });
}
function zoomInsertSettings(body, kind, text) {
  const doc = body.ownerDocument;
  const options = doc.createElement("fieldset");
  const heading = doc.createElement("legend");
  heading.textContent = text("pptx.graphic.zoomOptions", "Zoom Options");
  options.append(heading);
  const input = (type, label) => {
    const control = doc.createElement("input");
    control.type = type;
    const name = doc.createElement("label");
    name.style.display = "block";
    name.append(control, ` ${label}`);
    options.append(name);
    return control;
  };
  const back = input("checkbox", text("pptx.graphic.zoomReturn", "Return to Zoom"));
  back.checked = kind !== "slide";
  const transparent = input(
    "checkbox",
    text("pptx.graphic.zoomTransparent", "Transparent background")
  );
  const duration = input("number", text("pptx.transition.duration", "Duration (ms)"));
  duration.min = "0";
  duration.max = "60000";
  duration.step = "1";
  duration.style.width = "9ch";
  const thumbnail = kind === "summary" ? void 0 : input("file", text("pptx.graphic.zoomCoverImage", "Cover image"));
  if (thumbnail) {
    thumbnail.accept = ZOOM_COVER_TYPES;
    thumbnail.style.maxWidth = "100%";
  }
  body.append(options);
  return {
    duration,
    disable: () => {
      options.disabled = true;
    },
    read: () => {
      const cover = thumbnail?.files?.[0];
      return {
        returnToParent: back.checked,
        transitionDurationMs: duration.value ? duration.valueAsNumber : void 0,
        zoomImageType: cover ? "cover" : "preview",
        zoomShowBackground: !transparent.checked,
        ...cover ? { cover } : {}
      };
    }
  };
}

// raw-css:src/form/local-model-object.css?raw
var local_model_object_default = ".office-local-object-picker {\n	display: grid;\n	min-inline-size: 0;\n	justify-items: start;\n	gap: var(--office-space-2);\n	font: var(--office-font-size) / var(--office-line-height) var(--office-font);\n	color: var(--office-foreground);\n}\n\n.office-local-object-picker > button {\n	box-sizing: border-box;\n	max-inline-size: 100%;\n	min-block-size: var(--office-control-height-lg);\n	padding: var(--office-space-1-5) var(--office-space-3-5);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: inherit;\n	font-weight: var(--office-font-weight-medium);\n	overflow-wrap: anywhere;\n	cursor: pointer;\n	touch-action: manipulation;\n}\n\n.office-local-object-picker > button:hover:not(:disabled) {\n	background: var(--office-selected);\n}\n\n.office-local-object-picker > button:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n\n.office-local-object-picker > button:disabled {\n	opacity: 0.55;\n	cursor: not-allowed;\n}\n\n.office-local-object-picker > p {\n	margin: 0;\n	color: var(--office-muted-foreground);\n}\n\n.office-local-object-picker > [role='status'] {\n	min-inline-size: 0;\n	max-inline-size: 100%;\n	overflow-wrap: anywhere;\n}\n\n.office-local-object-picker > [role='alert'] {\n	color: var(--office-danger);\n	overflow-wrap: anywhere;\n}\n\n.office-local-object-picker > :is([role='status'], [role='alert']):empty {\n	position: absolute;\n}\n\n@media (pointer: coarse), (max-width: 767px) {\n	.office-local-object-picker > button {\n		min-block-size: var(--office-target-size-touch);\n	}\n}\n\n@media (forced-colors: active) {\n	.office-local-object-picker > button {\n		border-color: ButtonText;\n		background: ButtonFace;\n		color: ButtonText;\n	}\n\n	.office-local-object-picker > button:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/form/local-model-object.ts
var filePickerStyles = chunkYKQC6SDC_cjs.withTokens(local_model_object_default);
function pickLocalModelObject(host2, kind, labels, maxBytes = opc.MAX_LOCAL_OBJECT_BYTES) {
  const doc = host2.ownerDocument;
  const body = doc.createElement("div");
  body.className = "office-local-object-picker";
  const style = doc.createElement("style");
  style.textContent = filePickerStyles;
  const browse = doc.createElement("button");
  browse.type = "button";
  browse.textContent = labels.browse;
  const input = doc.createElement("input");
  input.type = "file";
  input.hidden = true;
  input.setAttribute("aria-label", labels.browse);
  input.accept = kind === "model3d" ? ".glb" : ".docx,.xlsx,.pptx";
  browse.addEventListener("click", () => input.click());
  const types = doc.createElement("p");
  types.textContent = kind === "model3d" ? "GLB" : "DOCX, XLSX, PPTX";
  const filename = doc.createElement("div");
  filename.setAttribute("role", "status");
  const status = doc.createElement("div");
  status.setAttribute("role", "alert");
  body.append(style, browse, input, types, filename, status);
  return new Promise((resolve) => {
    let busy = false;
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      body,
      () => void insert(),
      () => {
        resolve(void 0);
        frame.dialog.remove();
      }
    );
    function sync() {
      browse.disabled = busy;
      frame.sync(
        labels.heading,
        labels.close,
        labels.cancel,
        labels.insert,
        !busy && !!input.files?.length
      );
    }
    async function insert() {
      const file = input.files?.[0];
      if (!file || busy) return;
      busy = true;
      status.textContent = "";
      sync();
      try {
        if (file.size > maxBytes) throw new Error(labels.error);
        const item = await localObject(doc, file, kind);
        if (frame.dialog.open && frame.dialog.isConnected) {
          resolve(item);
          frame.dialog.close();
        }
      } catch {
        status.textContent = labels.error;
      } finally {
        busy = false;
        sync();
        if (!frame.dialog.isConnected) resolve(void 0);
      }
    }
    input.addEventListener("change", () => {
      filename.textContent = input.files?.[0]?.name ?? "";
      status.textContent = "";
      sync();
    });
    sync();
    frame.dialog.show();
  });
}
async function localObject(doc, file, kind) {
  if (file.size < 1 || file.size > opc.MAX_LOCAL_OBJECT_BYTES) throw new Error("Invalid file size");
  const extension = file.name.split(".").pop()?.toLowerCase() ?? "";
  const bytes = await file.arrayBuffer();
  if (kind === "model3d") {
    if (extension !== "glb" || !drawingml.isSelfContainedGlb(new Uint8Array(bytes))) {
      throw new Error("Expected a self-contained GLB 2.0 model");
    }
    return { kind, name: file.name, bytes, mime: drawingml.GLB_MIME, preview: iconPreview(doc, "GLB") };
  }
  const format = await opc.readEmbeddableOfficePackage(bytes, extension);
  return {
    kind,
    name: file.name,
    bytes,
    format,
    preview: iconPreview(doc, format.extension.toUpperCase())
  };
}
function iconPreview(doc, extension) {
  const canvas = doc.createElement("canvas");
  canvas.width = 160;
  canvas.height = 160;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("Could not render object preview");
  ctx.fillStyle = "#f1f5f9";
  ctx.fillRect(18, 12, 124, 136);
  ctx.strokeStyle = "#334155";
  ctx.lineWidth = 3;
  ctx.strokeRect(18, 12, 124, 136);
  ctx.fillStyle = "#334155";
  ctx.font = "bold 24px sans-serif";
  ctx.textAlign = "center";
  ctx.fillText(extension, 80, 88, 110);
  return canvas.toDataURL("image/png");
}

// src/pptx/web-components/ribbon-local-object.ts
async function pickLocalObject(host2, canvas, kind, text) {
  const picked = await pickLocalModelObject(host2, kind, {
    heading: kind === "model3d" ? text("pptx.insert.models3d", "3D Models") : text("pptx.insert.object", "Object"),
    browse: text("pptx.backstage.browseDevice", "Browse this device"),
    close: text("pptx.common.close", "Close"),
    cancel: text("pptx.common.cancel", "Cancel"),
    insert: text("pptx.common.insert", "Insert"),
    error: text("pptx.graphic.insertFailed", "Could not insert the selected item.")
  });
  if (!picked) return void 0;
  const size = Math.min(canvas.width, canvas.height) * (picked.kind === "model3d" ? 0.45 : 0.22);
  const box = {
    id: pptx.createEditorId(picked.kind),
    name: picked.name,
    x: (canvas.width - size) / 2,
    y: (canvas.height - size) / 2,
    width: size,
    height: size
  };
  if (picked.kind === "model3d") {
    return {
      ...box,
      type: "model3d",
      modelMimeType: picked.mime,
      modelData: await asDataUrl(picked.bytes, picked.mime),
      posterImage: picked.preview
    };
  }
  const { format } = picked;
  return {
    ...box,
    type: "ole",
    oleProgId: format.progId,
    oleObjectType: format.type,
    oleName: picked.name,
    oleFileExtension: format.extension,
    oleEmbeddedFileName: picked.name,
    oleEmbeddedMimeType: format.mime,
    oleShowAsIcon: true,
    oleEmbeddedData: await asDataUrl(picked.bytes, format.mime),
    previewImageData: picked.preview
  };
}
function asDataUrl(bytes, type) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(new Blob([bytes], { type }));
  });
}

// raw-css:src/pptx/web-components/ribbon-graphic-insert.css?raw
var ribbon_graphic_insert_default = ".pptx-wordart-insert input[type='text'] {\n	width: 100%;\n	box-sizing: border-box;\n	padding: 6px 8px;\n}\n.pptx-wordart-grid {\n	display: grid;\n	grid-template-columns: repeat(auto-fill, minmax(54px, 1fr));\n	gap: 4px;\n	margin-top: 12px;\n}\n.pptx-wordart-grid button {\n	display: grid;\n	place-items: center;\n	min-height: 52px;\n	cursor: pointer;\n	border: 1px solid var(--office-border, #aaa);\n	border-radius: 4px;\n	background: #fff;\n}\n.pptx-wordart-grid button[aria-pressed='true'] {\n	outline: 2px solid var(--office-accent, #2266bb);\n	outline-offset: -3px;\n}\n.pptx-graphic-error {\n	position: fixed;\n	bottom: 16px;\n	left: 50%;\n	transform: translateX(-50%);\n	z-index: 1202;\n	padding: 10px 16px;\n	border-radius: 4px;\n	background: var(--office-surface, #fff);\n	color: var(--office-fg, #252525);\n	border: 1px solid var(--office-border, #888);\n}\n";

// src/pptx/web-components/ribbon-graphic-insert.ts
function createGraphicInsert(host2, readState, onInserted) {
  let busy = false;
  return (intent) => {
    if (busy) return;
    const state = readState();
    const target = state.getGraphicTarget?.();
    const slide = target?.slides[target.slideIndex];
    if (!state.editable || !target || !slide) return;
    busy = true;
    const inlineSymbol = intent.kind === "graphic" && intent.value === "symbol" ? chunkYKJD2CKV_cjs.captureInlineSymbolCaret(host2.ownerDocument) : void 0;
    const text = (key, fallback, params) => chunkYKJD2CKV_cjs.insertLabel(state, [key, fallback], params);
    const current = () => {
      const liveState = readState();
      const live = liveState.getGraphicTarget?.();
      return host2.isConnected && liveState.editable && live?.slides[live.slideIndex] === slide ? live : void 0;
    };
    const picked = intent.kind === "workflow" ? runInsertWorkflow(host2, target, intent.value, text, current, onInserted) : intent.kind === "zoom" ? pickRibbonZoom(host2, target, intent.value, text, current, onInserted) : inlineSymbol ? pickSymbol(host2, text("pptx.insert.symbol", "Symbol"), text).then((symbol) => {
      const content = current() ? symbol : void 0;
      if (inlineSymbol(content)) onInserted?.();
      return void 0;
    }) : intent.value === "icons" ? pickIcons(host2, target, text) : pickGraphic(host2, target, intent.value, text);
    void picked.then((picked2) => {
      if (!picked2) return;
      const live = current();
      const elements = Array.isArray(picked2) ? picked2 : [picked2];
      if (!live || !elements.length || !chunkYKJD2CKV_cjs.canRequestInsert(readState(), intent)) return;
      for (const element of elements) live.insert(element);
      onInserted?.();
    }).catch(() => {
      inlineSymbol?.();
      if (!host2.isConnected) return;
      const alert = host2.ownerDocument.createElement("div");
      alert.setAttribute("role", "alert");
      alert.className = "pptx-graphic-error";
      alert.textContent = text(
        "pptx.graphic.insertFailed",
        "Could not insert the selected item."
      );
      host2.append(alert);
      setTimeout(() => alert.remove(), 5e3);
    }).finally(() => {
      busy = false;
    });
  };
}
async function runInsertWorkflow(host2, target, workflow, text, current, onInserted) {
  switch (workflow) {
    case "model3d":
    case "object":
      return pickLocalObject(host2, target.canvasSize, workflow, text);
    case "screenshot":
    case "screenClipping":
      return pickScreenshot(host2, target.canvasSize, workflow === "screenClipping", text);
    case "screenRecording":
      return pickScreenRecording(host2, target.canvasSize, text);
    case "photoAlbum": {
      const options = await pickPhotoAlbum(host2, text);
      if (!options || !current()) return void 0;
      await downloadPhotoAlbum(options);
      onInserted?.();
      return void 0;
    }
    case "reuseSlides": {
      const picked = await pickReuseSlides(host2, text);
      const live = current();
      if (!picked || !live?.importSlides) return void 0;
      await live.importSlides(picked.source, picked.indexes);
      onInserted?.();
      return void 0;
    }
  }
}
function newGraphicText(target, name, content, fontSize) {
  const { width, height } = target.canvasSize;
  return {
    type: "text",
    id: chunkAG5KC57I_cjs.generateElementId(),
    name,
    text: content,
    x: width / 4,
    y: height / 3,
    width: width / 2,
    height: height / 3,
    textStyle: { fontSize, color: "#000000", align: "center" }
  };
}
async function pickGraphic(host2, target, kind, text) {
  if (kind === "symbol") {
    const heading = text("pptx.insert.symbol", "Symbol");
    const symbol = await pickSymbol(host2, heading, text);
    return symbol ? newGraphicText(target, heading, symbol, 24) : void 0;
  }
  if (kind === "wordArt") return pickWordArt(host2, target, text);
  if (kind === "cameo") {
    return createCameoElement(
      host2.ownerDocument,
      target.canvasSize,
      text("pptx.insert.cameo", "Cameo")
    );
  }
  if (kind === "forms") {
    const form = await chunkYKJD2CKV_cjs.pickMicrosoftForm(host2, (label) => text(`pptx.forms.${label}`, label));
    if (!form) return void 0;
    const element = newGraphicText(target, form.title, form.title, 26);
    element.height = 48;
    element.textStyle = { ...element.textStyle, color: "#0563c1", underline: true };
    element.actionClick = { url: form.url, tooltip: form.title };
    return element;
  }
}
async function pickIcons(host2, target, text) {
  const picked = await pickOfficeIcon(host2, {
    heading: text("pptx.insert.icons", "Icons"),
    search: text("pptx.graphic.searchIcons", "Search icons"),
    color: text("pptx.graphic.iconColor", "Icon color"),
    empty: text("pptx.graphic.noIcons", "No matching icons."),
    cancel: text("pptx.common.cancel", "Cancel"),
    insert: text("pptx.common.insert", "Insert"),
    close: text("pptx.common.close", "Close")
  });
  const { width, height } = target.canvasSize;
  const columns = Math.max(1, Math.ceil(Math.sqrt(picked.length)));
  const rows = Math.max(1, Math.ceil(picked.length / columns));
  const pitch = Math.min(width / (columns + 1), height / (rows + 1), height / 4);
  const size = pitch * 0.8;
  return Promise.all(
    picked.map(async (icon2, index) => {
      const fallback = await chunkYKJD2CKV_cjs.renderLocalSvg(host2.ownerDocument, icon2.svg, 192, 192);
      return {
        type: "image",
        id: chunkAG5KC57I_cjs.generateElementId(),
        name: icon2.name,
        altText: icon2.name,
        x: (width - columns * pitch) / 2 + (index % columns + 0.1) * pitch,
        y: (height - rows * pitch) / 2 + (Math.floor(index / columns) + 0.1) * pitch,
        width: size,
        height: size,
        imageData: fallback.toDataURL("image/png"),
        svgData: `data:image/svg+xml;base64,${btoa(icon2.svg)}`
      };
    })
  );
}
function pickSymbol(host2, heading, text) {
  return chunkJRDBDVHA_cjs.pickOfficeSymbol(host2, {
    heading,
    close: text("pptx.common.close", "Close"),
    font: text("pptx.ribbon.font", "Font")
  });
}
function pickWordArt(host2, target, text) {
  const doc = host2.ownerDocument;
  const heading = text("pptx.insert.wordArt", "WordArt");
  const body = doc.createElement("div");
  body.className = "pptx-wordart-insert";
  const style = doc.createElement("style");
  style.textContent = ribbon_graphic_insert_default;
  const input = doc.createElement("input");
  input.type = "text";
  input.setAttribute("aria-label", text("pptx.graphic.wordArtText", "WordArt text"));
  input.value = text("pptx.graphic.wordArtPlaceholder", "Your text here");
  input.addEventListener("focus", () => input.select(), { once: true });
  const grid = doc.createElement("div");
  grid.className = "pptx-wordart-grid";
  body.append(style, input, grid);
  return new Promise((resolve) => {
    let selected;
    const frame = chunkH2E3V352_cjs.createInsertDialogFrame(
      host2,
      body,
      () => {
        if (!selected || !input.value.trim()) return;
        const element = newGraphicText(target, heading, input.value, 40);
        element.textStyle = {
          ...element.textStyle,
          ...chunk2UF7LPUU_cjs.wordArtRunStyle(selected, target.themeColors),
          ...chunk2UF7LPUU_cjs.wordArtBodyStyle(selected)
        };
        resolve(element);
        frame.dialog.close();
      },
      () => {
        resolve(void 0);
        frame.dialog.remove();
      }
    );
    const sync = () => frame.sync(
      heading,
      text("pptx.common.close", "Close"),
      text("pptx.common.cancel", "Cancel"),
      text("pptx.common.insert", "Insert"),
      !!selected && !!input.value.trim()
    );
    for (const [index, preset] of chunk2UF7LPUU_cjs.WORDART_STYLES.entries()) {
      const button = doc.createElement("button");
      button.type = "button";
      button.title = text(`pptx.gallery.wordArtStyles.style${index}`, preset.label);
      button.setAttribute("aria-label", button.title);
      button.setAttribute("aria-pressed", "false");
      button.innerHTML = chunk2UF7LPUU_cjs.wordArtTileSvg(
        `insert-wordart-${index}`,
        chunk2UF7LPUU_cjs.wordArtRunStyle(preset, target.themeColors),
        { width: 44, height: 44 }
      );
      button.addEventListener("click", () => {
        grid.querySelector('[aria-pressed="true"]')?.setAttribute("aria-pressed", "false");
        button.setAttribute("aria-pressed", "true");
        selected = preset;
        sync();
      });
      grid.append(button);
    }
    input.addEventListener("input", sync);
    sync();
    frame.dialog.show();
  });
}

// src/pptx/web-components/ribbon-insert-dom.ts
var SVG_NS2 = "http://www.w3.org/2000/svg";
function insertSvg(doc, path, viewBox = "0 0 20 20") {
  const svg = doc.createElementNS(SVG_NS2, "svg");
  svg.setAttribute("viewBox", viewBox);
  svg.setAttribute("aria-hidden", "true");
  const shape = doc.createElementNS(SVG_NS2, "path");
  shape.setAttribute("d", path);
  svg.append(shape);
  return svg;
}
function insertIcon(doc, name) {
  return insertSvg(doc, chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS[name] ?? "");
}
function createInsertMenu(doc, control, icon2, pick, options = {}) {
  const el = doc.createElement("div");
  el.className = options.split ? "menu split" : "menu";
  el.dataset.ribbonControl = control;
  const trigger = doc.createElement("button");
  trigger.type = "button";
  trigger.className = options.large && !options.split ? "trigger large" : "trigger";
  trigger.dataset.pptxCompact = "";
  trigger.setAttribute("aria-haspopup", "menu");
  trigger.setAttribute("aria-expanded", "false");
  const text = doc.createElement("span");
  text.className = "label";
  const primary = doc.createElement("button");
  if (options.split) {
    primary.type = "button";
    primary.className = "primary";
    primary.dataset.pptxCompact = "";
    primary.append(insertIcon(doc, icon2), text);
    primary.addEventListener("click", options.split.primary);
    trigger.classList.add("caret");
    trigger.append(insertIcon(doc, "chevronDown"));
  } else {
    trigger.append(insertIcon(doc, icon2), text, insertIcon(doc, "chevronDown"));
  }
  const list = doc.createElement("div");
  list.className = options.grid ? "list grid" : "list";
  list.setAttribute("role", "menu");
  list.hidden = true;
  el.append(...options.split ? [primary, trigger, list] : [trigger, list]);
  const items = () => [
    ...list.querySelectorAll(
      "button:not(:disabled), [data-menu-stop]:not([aria-disabled])"
    )
  ];
  const close = () => {
    list.hidden = true;
    trigger.setAttribute("aria-expanded", "false");
  };
  const place = () => {
    if (list.hidden) {
      return;
    }
    chunkJRDBDVHA_cjs.placePopupAt(list, el.getBoundingClientRect());
  };
  const open = (focusFirst) => {
    if (trigger.disabled) {
      return;
    }
    list.hidden = false;
    trigger.setAttribute("aria-expanded", "true");
    place();
    if (focusFirst) {
      items()[0]?.focus();
    }
  };
  trigger.addEventListener("click", () => list.hidden ? open(false) : close());
  el.addEventListener("keydown", (event) => {
    const entries = items();
    const index = entries.indexOf(doc.activeElement);
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      event.stopPropagation();
      if (list.hidden) {
        open(true);
      } else if (entries.length) {
        const step = event.key === "ArrowDown" ? 1 : -1;
        entries[(index + step + entries.length) % entries.length].focus();
      }
    } else if (event.key === "Tab") {
      close();
    } else if (event.key === " " || event.key === "Enter") {
      event.stopPropagation();
    }
  });
  const entryNode = (item) => {
    const button = doc.createElement("button");
    button.type = "button";
    button.setAttribute("role", "menuitem");
    button.dataset.pptxCompact = "";
    button.dataset.insertItem = item.id;
    if (item.disabled) {
      button.disabled = true;
    }
    if (item.current) {
      button.setAttribute("aria-current", "true");
    }
    if (item.glyph) {
      const glyph2 = insertSvg(doc, item.glyph, item.viewBox ?? "0 0 24 24");
      if (item.transform && item.transform !== "none") {
        glyph2.style.transform = item.transform;
      }
      button.append(glyph2);
    }
    if (options.grid) {
      button.title = item.title ?? item.label;
      button.setAttribute("aria-label", item.label);
    } else {
      button.title = item.title ?? "";
      button.append(doc.createTextNode(item.label));
    }
    button.addEventListener("click", () => {
      close();
      trigger.focus();
      pick(item.id);
    });
    return button;
  };
  return {
    el,
    trigger,
    close,
    place,
    isOpen: () => !list.hidden,
    sync(view) {
      text.textContent = view.label;
      if (options.split) {
        primary.title = view.title;
        primary.disabled = view.primaryDisabled ?? view.disabled;
        primary.setAttribute("aria-label", view.label);
        trigger.title = view.menuTitle ?? view.menuLabel;
        trigger.setAttribute("aria-label", view.menuLabel);
      } else {
        trigger.title = view.title;
        trigger.setAttribute("aria-label", view.label);
      }
      trigger.disabled = view.disabled;
      list.setAttribute("aria-label", view.menuLabel);
      if (view.disabled) {
        close();
      }
      const key = view.items.map((item) => [item.id, item.label, item.disabled, item.title, item.section, item.current]).join("|");
      if (list.dataset.key !== key) {
        list.dataset.key = key;
        const nodes = [];
        let section;
        for (const item of view.items) {
          if (item.section && item.section !== section) {
            const heading = doc.createElement("div");
            heading.className = "heading";
            heading.setAttribute("role", "presentation");
            heading.textContent = item.section;
            nodes.push(heading);
          }
          section = item.section;
          nodes.push(entryNode(item));
        }
        list.replaceChildren(...options.header ? [options.header] : [], ...nodes);
      }
    }
  };
}

// src/pptx/web-components/mobile-insert.ts
var TILES = [
  "insert.text.textBox",
  "insert.illustrations.shapes",
  "insert.images.pictures",
  "insert.images.screenshot",
  "insert.images.photoAlbum",
  "insert.tables.table",
  "insert.illustrations.chart",
  "insert.illustrations.smartArt",
  "insert.symbols.equation",
  "insert.symbols.symbol",
  "insert.text.wordArt",
  "insert.illustrations.icons",
  "insert.illustrations.threeDModels",
  "insert.text.object",
  "insert.media.media",
  "insert.media.screenRecording",
  "insert.slides.newSlide",
  "insert.slides.reuseSlides",
  "insert.links.zoom",
  "insert.links.link",
  "insert.text.dateTime",
  "insert.comments.comment",
  "insert.camera.cameo",
  "insert.forms.forms",
  "insert.addIns.getAddIns",
  "insert.addIns.myAddIns"
];
var ZOOM_CONTROL = "insert.links.zoom";
var SCREENSHOT_CONTROL = "insert.images.screenshot";
var SPECS = new Map(
  chunkYKJD2CKV_cjs.INSERT_GROUPS.flatMap((group) => group.items.flat()).map((spec3) => [
    spec3.control,
    spec3
  ])
);
var CHEVRON = "M12 4 6 10l6 6";
var MORE = "m5 8 5 5 5-5";
function definePptxMobileInsert(registry) {
  if (registry.get("pptx-ui-mobile-insert")) {
    return;
  }
  class MobileInsert extends HTMLElement {
    model = {
      editable: false,
      hasSelection: false,
      shapeType: "rect",
      chartKind: "column"
    };
    insertGraphic = createGraphicInsert(
      this,
      () => this.model,
      () => {
        this.dispatchEvent(new Event("mobile-insert-complete", { bubbles: true, composed: true }));
      }
    );
    view = "home";
    body = this.ownerDocument.createElement("div");
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, MOBILE_INSERT_STYLES);
      root.append(this.body, this.ownerDocument.createElement("slot"));
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      this.render();
    }
    disconnectedCallback() {
      queueMicrotask(() => {
        if (!this.isConnected) this.closePicker();
      });
    }
    reset() {
      this.closePicker();
      this.view = "home";
      this.render();
    }
    closePicker() {
      this.querySelector("office-ui-dialog[open]")?.close();
    }
    text(label) {
      return chunkYKJD2CKV_cjs.insertLabel(this.model, label);
    }
    request(intent) {
      if (chunkYKJD2CKV_cjs.canRequestInsert(this.model, intent)) {
        if (intent.kind === "addIns") {
          const root = chunkZNJIQQX4_cjs.officeAddInsMount(this);
          if (!root) return;
          void chunkZNJIQQX4_cjs.openOfficeAddIns(
            root,
            intent.value,
            (label) => this.text([`pptx.addIns.${label}`, label]),
            "powerpoint",
            this.text(["pptx.addIns.manifestLocale", "en"])
          );
          return;
        }
        if (intent.kind === "graphic" || intent.kind === "zoom" || intent.kind === "workflow") {
          this.insertGraphic(intent);
          return;
        }
        this.dispatchEvent(
          new CustomEvent("insert-request", { detail: intent, bubbles: true, composed: true })
        );
      }
    }
    open(view) {
      this.view = view;
      this.render();
    }
    button(className, label, ...children) {
      const button = this.ownerDocument.createElement("button");
      button.type = "button";
      button.className = className;
      button.setAttribute("aria-label", label);
      button.append(...children);
      return button;
    }
    tile(spec3) {
      const status = chunkYKJD2CKV_cjs.insertControlStatus(this.model, spec3);
      if (status.hidden) {
        return null;
      }
      const doc = this.ownerDocument;
      const label = this.text(spec3.label);
      const submenu = spec3.control === SCREENSHOT_CONTROL ? "screenshot" : spec3.special === "shapes" ? "shapes" : spec3.special === "chart" ? "chart" : spec3.control === ZOOM_CONTROL ? "zoom" : spec3.picker === "table" ? "table" : spec3.special === "layouts" && ((this.model.layouts ?? []).length > 0 || this.model.slideTemplatesAvailable === true) ? "layouts" : null;
      const caption2 = doc.createElement("span");
      caption2.textContent = label;
      const tile = this.button("tile", label, insertIcon(doc, spec3.icon), caption2);
      if (submenu) {
        const more = insertSvg(doc, MORE, "0 0 20 20");
        more.classList.add("more");
        tile.append(more);
      }
      tile.dataset.insertControl = spec3.control;
      const intent = spec3.intent ?? spec3.menu?.find((item) => item.intent)?.intent;
      tile.disabled = submenu ? status.disabled : status.disabled || !intent;
      tile.title = this.text(spec3.tip);
      tile.addEventListener("click", () => {
        if (submenu) {
          this.open(submenu);
        } else if (intent) {
          this.request(intent);
        }
      });
      return tile;
    }
    head(spec3) {
      const doc = this.ownerDocument;
      const head = doc.createElement("div");
      head.className = "head";
      const back = this.button(
        "back",
        this.text(["pptx.ribbon.tab.insert", "Insert"]),
        insertSvg(doc, CHEVRON, "0 0 20 20"),
        doc.createTextNode(this.text(["pptx.ribbon.tab.insert", "Insert"]))
      );
      back.addEventListener("click", () => this.open("home"));
      const title = doc.createElement("strong");
      title.textContent = this.text(spec3.label);
      head.append(back, title);
      return head;
    }
    render() {
      const doc = this.ownerDocument;
      const children = [];
      if (this.view === "home") {
        const grid = doc.createElement("div");
        grid.className = "grid";
        for (const id of TILES) {
          const tile = this.tile(SPECS.get(id));
          if (tile) {
            grid.append(tile);
          }
        }
        children.push(grid);
      } else if (this.view === "shapes") {
        children.push(this.head(SPECS.get("insert.illustrations.shapes")));
        const shapes = doc.createElement("div");
        shapes.className = "shapes";
        for (const item of chunkYKJD2CKV_cjs.SHAPE_PRESET_DEFS) {
          const label = this.text([item.i18nKey, item.label]);
          const glyph2 = insertSvg(doc, chunkYKJD2CKV_cjs.INSERT_SHAPE_GLYPH_PATHS[item.glyph] ?? "", "0 0 16 16");
          const transform = chunkYKJD2CKV_cjs.insertGlyphTransform(item.glyphClass);
          if (transform !== "none") {
            glyph2.style.transform = transform;
          }
          const button = this.button("shape", label, glyph2);
          button.title = label;
          button.disabled = !this.model.editable;
          button.addEventListener("click", () => this.request({ kind: "shape", value: item.type }));
          shapes.append(button);
        }
        children.push(shapes);
      } else if (this.view === "chart") {
        children.push(this.head(SPECS.get("insert.illustrations.chart")));
        const rows = doc.createElement("div");
        rows.className = "rows";
        for (const item of chunkUGSHCUGS_cjs.INSERT_CHART_TYPES) {
          const label = this.text([item.labelKey, item.label]);
          const row = this.button(
            "row",
            label,
            insertIcon(doc, "chart"),
            doc.createTextNode(label)
          );
          row.addEventListener("click", () => this.request({ kind: "chart", value: item.id }));
          rows.append(row);
        }
        if (this.model.chartDialogAvailable) {
          const label = this.text(["pptx.ribbon.insertChartDialog", "Insert Chart..."]);
          const row = this.button("row", label, doc.createTextNode(label));
          row.dataset.insertControl = "insert.illustrations.chartDialog";
          row.addEventListener("click", () => this.request({ kind: "chartDialog" }));
          rows.append(row);
        }
        children.push(rows);
      } else if (this.view === "zoom" || this.view === "screenshot") {
        const spec3 = SPECS.get(this.view === "zoom" ? ZOOM_CONTROL : SCREENSHOT_CONTROL);
        if (spec3) {
          children.push(this.head(spec3));
          const rows = doc.createElement("div");
          rows.className = "rows";
          for (const item of spec3.menu ?? []) {
            const { intent } = item;
            if (!intent) continue;
            const label = this.text(item.label);
            const row = this.button("row", label, doc.createTextNode(label));
            row.disabled = !chunkYKJD2CKV_cjs.canRequestInsert(this.model, intent);
            row.addEventListener("click", () => this.request(intent));
            rows.append(row);
          }
          children.push(rows);
        }
      } else if (this.view === "layouts") {
        children.push(this.head(SPECS.get("insert.slides.newSlide")));
        const rows = doc.createElement("div");
        rows.className = "rows";
        for (const item of this.model.layouts ?? []) {
          const row = this.button("row", item.name, doc.createTextNode(item.name));
          row.toggleAttribute("aria-current", item.path === this.model.currentLayoutPath);
          row.addEventListener("click", () => this.request({ kind: "newSlide", value: item.path }));
          rows.append(row);
        }
        if (this.model.slideTemplatesAvailable) {
          const label = this.text(["pptx.home.slideTemplatesMenu", "Slide Templates..."]);
          const row = this.button("row", label, doc.createTextNode(label));
          row.dataset.insertControl = "insert.slides.slideTemplates";
          row.addEventListener("click", () => this.request({ kind: "slideTemplates" }));
          rows.append(row);
        }
        children.push(rows);
      } else {
        children.push(this.head(SPECS.get("insert.tables.table")));
        const picker = createTablePicker(
          doc,
          (rows, columns) => this.request({ kind: "table", rows, columns })
        );
        picker.disabled = !this.model.editable;
        picker.sync({
          heading: this.text(["pptx.insert.tablePicker", "Insert Table"]),
          size: (columns, rows) => this.text(["pptx.insert.tableSize", "{{columns}}x{{rows}} Table"]).replace("{{columns}}", String(columns)).replace("{{rows}}", String(rows))
        });
        children.push(picker.el);
      }
      this.body.replaceChildren(...children);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-mobile-insert", MobileInsert);
}

// src/pptx/web-components/mobile-toolbar.ts
var identity2 = (key) => key;
var ORDER = [
  { id: "menu", icon: "menu", labelKey: "pptx.mobileToolbar.menu", className: "" },
  { id: "undo", icon: "undo", labelKey: "pptx.toolbar.undo", className: "" },
  { id: "redo", icon: "redo", labelKey: "pptx.toolbar.redo", className: "" },
  { id: "ai", icon: "ai", labelKey: "pptx.toolbar.toggleAiAssistant", className: "" },
  { id: "save", icon: "save", labelKey: "pptx.toolbar.save", className: "" },
  { id: "present", icon: "present", labelKey: "pptx.toolbar.present", className: "present" },
  { id: "share", icon: "share", labelKey: "pptx.toolbar.share", className: "share" }
];
var EDIT_ONLY = ["menu", "undo", "redo", "ai", "share"];
function definePptxMobileToolbar(registry) {
  if (registry.get("pptx-ui-mobile-toolbar")) {
    return;
  }
  class MobileToolbar extends HTMLElement {
    model = { editable: false, canUndo: false, canRedo: false };
    bar = this.ownerDocument.createElement("div");
    aiSlot = this.ownerDocument.createElement("slot");
    collaborationSlot = this.ownerDocument.createElement("slot");
    buttons = new Map(
      ORDER.map(({ id, icon: icon2, className }) => {
        const button = this.ownerDocument.createElement("button");
        button.type = "button";
        button.className = className;
        button.dataset.mobileToolbar = id;
        button.append(createMobileIcon(this.ownerDocument, icon2));
        button.addEventListener(
          "click",
          () => this.dispatchEvent(
            new CustomEvent("mobile-toolbar-request", {
              detail: { id },
              bubbles: true,
              composed: true
            })
          )
        );
        return [id, button];
      })
    );
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, MOBILE_TOOLBAR_STYLES);
      const spacer = this.ownerDocument.createElement("span");
      spacer.className = "spacer";
      this.aiSlot.name = "ai";
      this.collaborationSlot.name = "collaboration";
      const b = (id) => this.buttons.get(id);
      this.bar.className = "bar";
      this.bar.setAttribute("role", "toolbar");
      this.bar.setAttribute("part", "bar");
      this.bar.append(
        b("menu"),
        b("undo"),
        b("redo"),
        spacer,
        b("ai"),
        this.aiSlot,
        b("save"),
        b("present"),
        b("share"),
        this.collaborationSlot
      );
      root.append(this.bar);
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      this.render();
    }
    render() {
      const s = this.model;
      const t = s.translate ?? identity2;
      this.bar.setAttribute("aria-label", t("pptx.mobileToolbar.toolbar"));
      for (const { id, labelKey } of ORDER) {
        const button = this.buttons.get(id);
        const text = t(labelKey);
        button.title = text;
        button.setAttribute("aria-label", text);
        button.hidden = s.hidden?.includes(id) === true || EDIT_ONLY.includes(id) && !s.editable || id === "ai" && s.aiVisible !== true;
        button.disabled = s.disabled?.includes(id) === true || id === "undo" && !s.canUndo || id === "redo" && !s.canRedo;
      }
      this.buttons.get("ai").setAttribute("aria-pressed", String(s.aiActive === true));
      const menu = this.buttons.get("menu");
      if (s.menuOpen === void 0) {
        menu.removeAttribute("aria-expanded");
      } else {
        menu.setAttribute("aria-expanded", String(s.menuOpen));
      }
      this.aiSlot.hidden = this.collaborationSlot.hidden = !s.editable;
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-mobile-toolbar", MobileToolbar);
}

// src/pptx/web-components/notes-toolbar-styles.ts
var NOTES_TOOLBAR_STYLES = `
:host { display: block; position: relative; margin-bottom: 4px; }
:host([hidden]) { display: none !important; }
[hidden] { display: none !important; }
.bar {
	display: flex; align-items: center; justify-content: space-between; gap: 8px;
	font: 12px/1.2 var(--pptx-font,var(--office-font,system-ui,sans-serif)); color: var(--pptx-foreground, inherit);
}
.group {
	display: inline-flex; align-items: center; flex-wrap: wrap;
	border: 1px solid var(--pptx-border, rgba(127, 127, 127, .35)); border-radius: 4px;
	background: var(--pptx-muted, rgba(127, 127, 127, .12));
}
.sep { flex: none; width: 1px; height: 16px; margin: 0 2px; background: var(--pptx-border, rgba(127, 127, 127, .45)); }
button {
	box-sizing: border-box; display: inline-flex; align-items: center; justify-content: center;
	min-width: 28px; min-height: 28px; padding: 4px 6px; border: 0; border-radius: 3px;
	background: transparent; color: inherit; font: inherit; cursor: pointer; touch-action: manipulation;
}
button:hover:not(:disabled) { background: var(--pptx-accent, rgba(127, 127, 127, .25)); }
button:disabled { cursor: not-allowed; opacity: .45; }
button:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: -2px; }
button.mode { min-width: 0; padding: 4px 8px; font-size: 10px; border: 1px solid var(--pptx-border, rgba(127, 127, 127, .35)); background: var(--pptx-muted, rgba(127, 127, 127, .12)); }
svg { flex: none; width: 14px; height: 14px; fill: none; stroke: currentColor; stroke-width: 2;
	stroke-linecap: round; stroke-linejoin: round; }
.popover {
	position: fixed; z-index: 60; box-sizing: border-box; width: 288px; max-width: calc(100vw - 16px);
	padding: 12px; border: 1px solid var(--pptx-border, #33334d); border-radius: 8px;
	background: var(--pptx-popover, var(--pptx-card, #1e1e2e)); color: var(--pptx-popover-foreground, var(--pptx-card-foreground, #e2e8f0));
	box-shadow: 0 8px 24px rgba(0, 0, 0, .35);
}
.popover form { display: grid; gap: 8px; }
.popover label { display: grid; gap: 2px; font-size: 10px; color: var(--pptx-muted-foreground, #a5a5b5); }
.popover input {
	box-sizing: border-box; width: 100%; min-height: 28px; padding: 4px 8px; border: 1px solid var(--pptx-border, #33334d);
	border-radius: 4px; background: var(--pptx-background, #11111b); color: var(--pptx-foreground, #e2e8f0); font: 12px var(--pptx-font,var(--office-font,system-ui,sans-serif));
}
.popover input:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: -1px; }
.actions { display: flex; justify-content: flex-end; gap: 8px; }
.actions button { min-width: 0; padding: 4px 10px; font-size: 11px; }
.actions .insert { background: var(--pptx-primary, #6366f1); color: var(--pptx-primary-foreground, #fff); }
@media (pointer: coarse) {
	button { min-width: 44px; min-height: 44px; }
	.popover input { min-height: 44px; font-size: 16px; }
	.actions button { min-width: 44px; }
}
@media (forced-colors: active) {
	.group, button.mode, .popover { border-color: CanvasText; background: Canvas; color: CanvasText; }
	button { color: ButtonText; }
	button:hover:not(:disabled) { forced-color-adjust: none; background: Highlight; color: HighlightText; }
	button:disabled { color: GrayText; opacity: 1; }
	button:focus-visible, .popover input:focus-visible { outline-color: Highlight; }
	.actions .insert { background: ButtonFace; color: ButtonText; border: 1px solid ButtonText; }
}
`;

// src/pptx/web-components/notes-toolbar-icons.ts
var NOTES_TOOLBAR_ICON_PATHS = {
  bold: "M6 4h8a4 4 0 0 1 0 8H6z M6 12h9a4 4 0 0 1 0 8H6z",
  italic: "M19 4h-9 M14 20H5 M15 4 9 20",
  underline: "M6 4v6a6 6 0 0 0 12 0V4 M4 20h16",
  strike: "M16 4H9a3 3 0 0 0-2.83 4 M14 12a4 4 0 0 1 0 8H6 M4 12h16",
  bullet: "M8 6h13 M8 12h13 M8 18h13 M3 6h.01 M3 12h.01 M3 18h.01",
  numbered: "M10 6h11 M10 12h11 M10 18h11 M4 6h1v4 M4 10h2 M6 18H4c0-1 2-1.5 2-2.5S5 14 4 14",
  indent: "m3 8 4 4-4 4 M11 12h10 M11 6h10 M11 18h10",
  outdent: "m7 8-4 4 4 4 M11 12h10 M11 6h10 M11 18h10",
  link: "M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71 M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71",
  print: "M6 9V2h12v7 M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2 M6 14h12v8H6z"
};

// src/pptx/web-components/notes-toolbar-link.ts
var EDITABLE = '[contenteditable]:not([contenteditable="false"])';
function savedEditorRange(doc) {
  const selection = doc.getSelection();
  if (!selection || selection.rangeCount === 0) {
    return void 0;
  }
  const range = selection.getRangeAt(0);
  const node = range.commonAncestorContainer;
  const element = node.nodeType === 1 ? node : node.parentElement;
  return element?.closest(EDITABLE) ? { range: range.cloneRange(), text: selection.toString() } : void 0;
}
function createLinkPopover(doc, submit, closed) {
  const el = doc.createElement("div");
  el.className = "popover";
  el.setAttribute("role", "dialog");
  el.hidden = true;
  const form = doc.createElement("form");
  form.noValidate = true;
  const field = (name) => {
    const label = doc.createElement("label");
    const caption2 = doc.createElement("span");
    const input = doc.createElement("input");
    input.type = "text";
    input.name = name;
    input.autocomplete = "off";
    label.append(caption2, input);
    return { label, caption: caption2, input };
  };
  const url = field("url");
  url.input.placeholder = "https://...";
  url.input.inputMode = "url";
  const text = field("text");
  const actions = doc.createElement("div");
  actions.className = "actions";
  const cancel = doc.createElement("button");
  cancel.type = "button";
  cancel.className = "cancel";
  const insert = doc.createElement("button");
  insert.type = "submit";
  insert.className = "insert";
  actions.append(cancel, insert);
  form.append(url.label, text.label, actions);
  el.append(form);
  let saved;
  let anchorEl;
  let isOpen = false;
  const onOutside = (event) => {
    const path = event.composedPath();
    if (!path.includes(el) && !(anchorEl && path.includes(anchorEl))) {
      popover.close(false);
    }
  };
  const place = () => {
    if (!anchorEl) {
      return;
    }
    const view = doc.defaultView;
    const box = anchorEl.getBoundingClientRect();
    const own = el.getBoundingClientRect();
    const width = view?.innerWidth ?? 1024;
    const height = view?.innerHeight ?? 768;
    const left = Math.max(8, Math.min(box.left, width - own.width - 8));
    const above = box.top - own.height - 4;
    el.style.left = `${left}px`;
    el.style.top = `${above >= 8 ? above : Math.min(box.bottom + 4, Math.max(8, height - own.height - 8))}px`;
  };
  form.addEventListener("submit", (event) => {
    event.preventDefault();
    if (url.input.value.trim().length === 0) {
      url.input.setAttribute("aria-invalid", "true");
      url.input.focus();
      return;
    }
    const href = chunkYKJD2CKV_cjs.normalizeNotesLinkUrl(url.input.value);
    const label = text.input.value.trim() || href;
    const range = saved?.range;
    const selection = doc.getSelection();
    popover.close(false);
    if (range?.startContainer.isConnected && selection) {
      selection.removeAllRanges();
      selection.addRange(range);
    }
    submit(href, label);
  });
  cancel.addEventListener("click", () => popover.close(true));
  el.addEventListener("keydown", (event) => {
    event.stopPropagation();
    if (event.key === "Escape") {
      event.preventDefault();
      popover.close(true);
    }
  });
  url.input.addEventListener("input", () => url.input.removeAttribute("aria-invalid"));
  const popover = {
    el,
    get isOpen() {
      return isOpen;
    },
    setLabels(t) {
      el.setAttribute("aria-label", t("pptx.notes.insertLink"));
      url.caption.textContent = t("pptx.notes.linkUrl");
      text.caption.textContent = t("pptx.notes.linkDisplayText");
      cancel.textContent = t("pptx.common.cancel");
      insert.textContent = t("pptx.notes.insertLink");
    },
    open(anchor) {
      saved = savedEditorRange(doc);
      anchorEl = anchor;
      url.input.value = "";
      url.input.removeAttribute("aria-invalid");
      text.input.value = saved?.text ?? "";
      el.hidden = false;
      isOpen = true;
      place();
      url.input.focus();
      doc.addEventListener("pointerdown", onOutside, true);
    },
    close(restoreFocus) {
      if (!isOpen) {
        return;
      }
      isOpen = false;
      el.hidden = true;
      doc.removeEventListener("pointerdown", onOutside, true);
      closed(restoreFocus);
    },
    dispose() {
      doc.removeEventListener("pointerdown", onOutside, true);
    }
  };
  return popover;
}

// src/pptx/web-components/notes-toolbar-view.ts
var SVG_NS3 = "http://www.w3.org/2000/svg";
var inline = (command) => ({
  kind: "inline",
  command
});
var paragraph = (command) => ({
  kind: "paragraph",
  command
});
var SPECS2 = [
  { id: "bold", icon: "bold", labelKey: "pptx.notes.bold", intent: inline("bold") },
  { id: "italic", icon: "italic", labelKey: "pptx.notes.italic", intent: inline("italic") },
  {
    id: "underline",
    icon: "underline",
    labelKey: "pptx.notes.underline",
    intent: inline("underline")
  },
  {
    id: "strike",
    icon: "strike",
    labelKey: "pptx.notes.strikethrough",
    intent: inline("strikeThrough")
  },
  {
    id: "bullet",
    icon: "bullet",
    labelKey: "pptx.notes.bulletList",
    sep: true,
    intent: paragraph("bullet")
  },
  {
    id: "numbered",
    icon: "numbered",
    labelKey: "pptx.notes.numberedList",
    intent: paragraph("numbered")
  },
  {
    id: "indent",
    icon: "indent",
    labelKey: "pptx.notes.indent",
    sep: true,
    intent: paragraph("indent")
  },
  { id: "outdent", icon: "outdent", labelKey: "pptx.notes.outdent", intent: paragraph("outdent") },
  { id: "link", icon: "link", labelKey: "pptx.notes.insertLink", sep: true },
  { id: "print", icon: "print", labelKey: "pptx.notes.printNotes", intent: { kind: "print" } }
];
var identity3 = (key) => key;
var NAV_KEYS = /* @__PURE__ */ new Set(["ArrowLeft", "ArrowRight", "Home", "End"]);
function createNotesToolbarView(doc, emit) {
  const bar = doc.createElement("div");
  bar.className = "bar";
  bar.setAttribute("role", "toolbar");
  bar.setAttribute("aria-orientation", "horizontal");
  bar.setAttribute("part", "bar");
  const group = doc.createElement("div");
  group.className = "group";
  const buttons = {};
  let current;
  const popover = createLinkPopover(
    doc,
    (url, text) => emit({ kind: "link", url, text }),
    (restoreFocus) => {
      if (restoreFocus) {
        buttons.link.focus();
      }
    }
  );
  const make = (id, className = "") => {
    const button = doc.createElement("button");
    button.type = "button";
    button.className = className;
    button.dataset.notesControl = id;
    button.addEventListener("mousedown", (event) => event.preventDefault());
    buttons[id] = button;
    return button;
  };
  for (const spec3 of SPECS2) {
    if (spec3.sep) {
      const sep = doc.createElement("i");
      sep.className = "sep";
      sep.setAttribute("aria-hidden", "true");
      group.append(sep);
    }
    const button = make(spec3.id);
    const svg = doc.createElementNS(SVG_NS3, "svg");
    svg.setAttribute("viewBox", "0 0 24 24");
    svg.setAttribute("aria-hidden", "true");
    const path = doc.createElementNS(SVG_NS3, "path");
    path.setAttribute("d", NOTES_TOOLBAR_ICON_PATHS[spec3.icon]);
    svg.append(path);
    button.append(svg);
    button.addEventListener("click", () => {
      if (spec3.id === "link") {
        if (popover.isOpen) {
          popover.close(false);
        } else {
          popover.open(button);
        }
      } else if (spec3.intent) {
        emit(spec3.intent);
      }
    });
    group.append(button);
  }
  const mode = make("toggleRich", "mode");
  mode.addEventListener("click", () => emit({ kind: "toggle-rich" }));
  bar.append(group, mode);
  const all = Object.values(buttons);
  const enabled = () => all.filter((b) => !b.hidden && !b.disabled);
  const syncTabStops = () => {
    const list = enabled();
    if (!current || !list.includes(current)) {
      current = list[0];
    }
    for (const button of all) {
      button.tabIndex = button === current ? 0 : -1;
    }
  };
  bar.addEventListener("focusin", (event) => {
    const target = event.composedPath()[0];
    if (target instanceof HTMLButtonElement && all.includes(target)) {
      current = target;
      syncTabStops();
    }
  });
  bar.addEventListener("keydown", (event) => {
    if (event.key === " " || event.key === "Enter") {
      if (!event.ctrlKey && !event.metaKey && !event.altKey) {
        event.stopPropagation();
      }
      return;
    }
    if (!NAV_KEYS.has(event.key)) {
      return;
    }
    const list = enabled();
    const at = current ? list.indexOf(current) : -1;
    if (at < 0) {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    const next = event.key === "Home" ? 0 : event.key === "End" ? list.length - 1 : (at + (event.key === "ArrowRight" ? 1 : -1) + list.length) % list.length;
    current = list[next];
    syncTabStops();
    current.focus();
  });
  return {
    bar,
    popover: popover.el,
    render(state) {
      const t = state.translate ?? identity3;
      const off = state.disabled === true;
      bar.setAttribute("aria-label", t("pptx.notesToolbar.ariaLabel"));
      for (const spec3 of SPECS2) {
        const button = buttons[spec3.id];
        const text = t(spec3.labelKey);
        button.title = text;
        button.setAttribute("aria-label", text);
        button.disabled = off || spec3.id !== "print" && !state.canFormat;
      }
      buttons.print.hidden = !state.showPrint;
      mode.disabled = off;
      mode.textContent = t(state.rich ? "pptx.notes.plainEditor" : "pptx.notes.richEditor");
      mode.title = t(
        state.rich ? "pptx.notes.switchToPlainEditor" : "pptx.notes.switchToRichEditor"
      );
      popover.setLabels(t);
      if (popover.isOpen && (off || !state.canFormat)) {
        popover.close(false);
      }
      syncTabStops();
    },
    dispose: () => popover.close(false)
  };
}

// src/pptx/web-components/notes-toolbar.ts
function definePptxNotesToolbar(registry) {
  if (registry.get("pptx-ui-notes-toolbar")) {
    return;
  }
  class NotesToolbar extends HTMLElement {
    model = chunkYKJD2CKV_cjs.NOTES_TOOLBAR_DEFAULT_STATE;
    view = createNotesToolbarView(this.ownerDocument, (intent) => {
      this.dispatchEvent(
        new CustomEvent("notes-request", { detail: intent, bubbles: true, composed: true })
      );
    });
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, NOTES_TOOLBAR_STYLES);
      root.append(this.view.bar, this.view.popover);
      this.view.render(this.model);
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.view.render(value);
    }
    connectedCallback() {
      this.view.render(this.model);
    }
    disconnectedCallback() {
      this.view.dispose();
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-notes-toolbar", NotesToolbar);
}

// raw-css:src/smartart/smartart-text-pane.css?raw
var smartart_text_pane_default = ":host {\n	display: flex;\n	flex-direction: column;\n	min-width: calc(var(--office-space-6) * 8);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font-family: var(--office-font);\n	font-size: var(--office-font-size);\n	box-shadow: var(--office-shadow);\n}\n[hidden] {\n	display: none !important;\n}\n.header {\n	display: flex;\n	align-items: center;\n	justify-content: space-between;\n	gap: var(--office-space-2);\n	padding: var(--office-space-1) var(--office-space-2);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	background: var(--office-surface);\n}\n.title {\n	font-weight: var(--office-font-weight-bold);\n}\n.close {\n	min-width: var(--office-control-height-xs);\n	min-height: var(--office-control-height-xs);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n}\n.close:hover {\n	background: var(--office-surface);\n}\n.close:focus-visible,\n.append:focus-visible,\n.tool:focus-visible,\ninput:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-width) * -1);\n}\n.outline {\n	margin: 0;\n	padding: var(--office-space-2);\n	list-style: none;\n	overflow-y: auto;\n	max-height: calc(var(--office-space-6) * 10);\n}\n.line {\n	display: flex;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: var(--office-space-2);\n	padding-inline-start: calc(var(--level, 0) * var(--office-space-5));\n}\n.bullet {\n	flex: none;\n	width: calc(var(--office-space-1) * 1.5);\n	height: calc(var(--office-space-1) * 1.5);\n	border-radius: var(--office-radius-full);\n	background: var(--office-foreground);\n}\ninput {\n	flex: 1;\n	min-width: 0;\n	min-height: var(--office-control-height-xs);\n	padding: 0 var(--office-space-1);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n}\ninput:hover {\n	border-color: var(--office-border);\n}\n.line[aria-selected='true'] input {\n	background: var(--office-selected);\n}\ninput::placeholder {\n	color: var(--office-muted-foreground);\n}\n.empty {\n	margin: 0;\n	padding: var(--office-space-3);\n	color: var(--office-muted-foreground);\n}\n.marker {\n	flex: none;\n	min-width: var(--office-space-3);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n	text-align: center;\n}\n.append,\n.tool {\n	min-height: var(--office-control-height-xs);\n	padding: 0 var(--office-space-1);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n}\n.append {\n	margin-inline-start: auto;\n	border-color: var(--office-border);\n}\n.append:hover:not(:disabled),\n.tool:hover:not(:disabled) {\n	background: var(--office-background);\n	border-color: var(--office-border);\n}\n.append:disabled,\n.tool:disabled,\ninput:disabled {\n	opacity: 0.45;\n	cursor: not-allowed;\n}\n.tools,\n.styles {\n	display: flex;\n	flex: none;\n	align-items: center;\n	gap: var(--office-space-1);\n}\n.styles {\n	flex-basis: 100%;\n	padding-inline-start: var(--office-space-5);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\n.swatch {\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-1);\n}\n.swatch input {\n	flex: none;\n	width: var(--office-space-5);\n	min-height: 0;\n	height: var(--office-space-4);\n	padding: 0;\n	border-color: var(--office-border);\n	cursor: pointer;\n}\n.toggle.bold {\n	font-weight: var(--office-font-weight-bold);\n}\n.toggle.italic {\n	font-style: italic;\n}\n.toggle[aria-pressed='true'] {\n	border-color: var(--office-accent);\n	background: var(--office-selected);\n}\n.note {\n	margin: 0;\n	padding: 0 var(--office-space-2) var(--office-space-2);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-xs);\n}\n\n/* Forced colours: selected, current and pressed states keep a system highlight. */\n@media (forced-colors: active) {\n	.line[aria-selected='true'] input,\n	.toggle[aria-pressed='true'] {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n}\n";
var DEFAULT_FILL = "#4472c4";
var DEFAULT_FONT = "#ffffff";
function renderLineActions(node, name, text, disabled, fire) {
  const canRemove = node.canRemove !== false;
  const button = (className, label, glyph2, blocked, onClick, title = label) => lit.html`<button
			type="button"
			class=${`tool ${className}`}
			aria-label=${`${label}: ${name}`}
			title=${title}
			?disabled=${disabled || blocked}
			@click=${onClick}
			>${glyph2}</button
		>`;
  return lit.html`<span class="tools"
		>${button(
    "move-up",
    text.moveUp,
    "\u2191",
    node.canMoveUp === false,
    () => fire("office-smartart-node-move", { id: node.id, direction: -1 })
  )}${button(
    "move-down",
    text.moveDown,
    "\u2193",
    node.canMoveDown === false,
    () => fire("office-smartart-node-move", { id: node.id, direction: 1 })
  )}${node.canAddChild === false ? lit.nothing : button(
    "add-child",
    text.addChild,
    "+",
    false,
    () => fire("office-smartart-node-add-child", { id: node.id })
  )}${button(
    "remove",
    text.remove,
    "\xD7",
    !canRemove,
    () => fire("office-smartart-node-remove", { id: node.id }),
    canRemove ? text.remove : text.removeUnavailable
  )}</span
	>`;
}
function renderLineStyle(node, name, text, disabled, fire) {
  const style = node.style ?? {};
  const change = (patch) => fire("office-smartart-node-style", { id: node.id, style: patch });
  const swatch = (className, label, value, key) => lit.html`<label class=${`swatch ${className}`}
			><span>${label}</span
			><input
				type="color"
				aria-label=${`${label}: ${name}`}
				.value=${value}
				?disabled=${disabled}
				@change=${(event) => change({ [key]: event.target.value })}
		/></label>`;
  const toggle = (className, label, glyph2, key) => lit.html`<button
			type="button"
			class=${`tool toggle ${className}`}
			aria-label=${`${label}: ${name}`}
			aria-pressed=${style[key] ? "true" : "false"}
			title=${label}
			?disabled=${disabled}
			@click=${() => change({ [key]: !style[key] })}
			>${glyph2}</button
		>`;
  return lit.html`<span class="styles" role="group" aria-label=${name}
		>${swatch("fill", text.fill, style.fillColor ?? node.inheritedFillColor ?? DEFAULT_FILL, "fillColor")}${swatch(
    "font",
    text.fontColor,
    style.fontColor ?? DEFAULT_FONT,
    "fontColor"
  )}${toggle("bold", text.bold, "B", "bold")}${toggle("italic", text.italic, "I", "italic")}</span
	>`;
}

// src/smartart/smartart-text-pane.ts
var ENGLISH = {
  title: "Type your text here",
  placeholder: "[Text]",
  close: "Close",
  outline: "SmartArt text",
  empty: "This diagram has no shapes with text.",
  add: "Add shape",
  moveUp: "Move up",
  moveDown: "Move down",
  addChild: "Add sub-item",
  remove: "Remove",
  removeUnavailable: "The layout needs this shape",
  fill: "Fill",
  fontColor: "Text",
  bold: "Bold",
  italic: "Italic"
};
var OfficeUiSmartArtTextPane = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(smartart_text_pane_default);
  static properties = {
    closable: { type: Boolean },
    selected: { type: String },
    disabled: { type: Boolean },
    tools: { type: Boolean },
    appendDisabled: { type: Boolean, attribute: "append-disabled" }
  };
  list = [];
  text = ENGLISH;
  hints = [];
  focusPending = false;
  /** Tracked from focus events: reading a shadow root's `activeElement` is not safe everywhere. */
  focusWithin = false;
  constructor() {
    super();
    this.closable = false;
    this.selected = null;
    this.disabled = false;
    this.tools = false;
    this.appendDisabled = false;
    this.addEventListener("focusin", () => this.focusWithin = true);
    this.addEventListener("focusout", () => this.focusWithin = false);
  }
  /** Hint lines shown under the outline. */
  get notes() {
    return this.hints;
  }
  set notes(value) {
    this.hints = value;
    this.requestUpdate("notes");
  }
  get nodes() {
    return this.list;
  }
  set nodes(value) {
    this.list = value;
    this.requestUpdate("nodes");
  }
  get labels() {
    return this.text;
  }
  set labels(value) {
    this.text = { ...ENGLISH, ...value };
    this.requestUpdate("labels");
  }
  /** Moves the focus to the selected node's line (or the first line). */
  focusSelected() {
    const inputs = this.inputs();
    (inputs.find((input) => input.dataset.node === this.selected) ?? inputs[0])?.focus();
  }
  inputs() {
    return [...this.renderRoot.querySelectorAll("input[data-node]")];
  }
  onKey(event, node, index) {
    const input = event.target;
    if (this.disabled) return;
    const request = (name) => {
      event.preventDefault();
      this.focusPending = true;
      this.fire(name, { id: node.id });
    };
    if (event.key === "Enter") request("office-smartart-node-add");
    else if (event.key === "Tab")
      request(event.shiftKey ? "office-smartart-node-promote" : "office-smartart-node-demote");
    else if ((event.key === "Backspace" || event.key === "Delete") && input.value === "" && node.canRemove !== false)
      request("office-smartart-node-remove");
    else if (event.key === "ArrowUp" || event.key === "ArrowDown") {
      const next = this.inputs()[index + (event.key === "ArrowUp" ? -1 : 1)];
      if (!next) return;
      event.preventDefault();
      next.focus();
    }
  }
  updated(changed) {
    const byId = new Map(this.list.map((node) => [node.id, node]));
    for (const input of this.inputs()) {
      const text = byId.get(input.dataset.node ?? "")?.text ?? "";
      if (input.value !== text) input.value = text;
    }
    if ((this.focusPending || this.focusWithin) && (changed.has("selected") || changed.has("nodes"))) {
      this.focusPending = false;
      this.inputs().find((input) => input.dataset.node === this.selected)?.focus();
    }
  }
  render() {
    const text = this.text;
    const fire = (name, detail) => this.fire(name, detail);
    return lit.html`<div class="header"
				><span class="title">${text.title}</span>${this.tools ? lit.html`<button
								type="button"
								class="append"
								?disabled=${this.disabled || this.appendDisabled}
								@click=${() => this.fire("office-smartart-node-append", {})}
								>${text.add}</button
							>` : lit.nothing}${this.closable ? lit.html`<button
								type="button"
								class="close"
								aria-label=${text.close}
								title=${text.close}
								@click=${() => this.fire("office-smartart-text-pane-close", {})}
								>×</button
							>` : lit.nothing}</div
			>${this.list.length === 0 ? lit.html`<p class="empty">${text.empty}</p>` : lit.html`<ul class="outline" role="tree" aria-label=${text.outline}
							>${this.list.map((node, index) => {
      const name = node.label ?? (node.text || text.placeholder);
      return lit.html`<li
									class="line"
									role="treeitem"
									aria-level=${String(node.level + 1)}
									aria-selected=${node.id === this.selected ? "true" : "false"}
									style="--level: ${node.level}"
									>${node.marker === void 0 ? lit.html`<span class="bullet" aria-hidden="true"></span>` : lit.html`<span class="marker" aria-hidden="true">${node.marker}</span>`}<input
										type="text"
										data-node=${node.id}
										data-testid="smartart-node-text"
										placeholder=${text.placeholder}
										aria-label=${name}
										?disabled=${this.disabled}
										@focus=${() => {
        if (this.selected === node.id) return;
        this.selected = node.id;
        this.fire("office-smartart-node-select", { id: node.id });
      }}
										@input=${(event) => this.fire("office-smartart-text-change", {
        id: node.id,
        text: event.target.value
      })}
										@keydown=${(event) => this.onKey(event, node, index)}
									/>${this.tools ? [
        renderLineActions(node, name, text, this.disabled, fire),
        renderLineStyle(node, name, text, this.disabled, fire)
      ] : lit.nothing}</li
								>`;
    })}</ul
						>`}${this.hints.map((note) => lit.html`<p class="note" role="note">${note}</p>`)}`;
  }
};
var defineSmartArtTextPane = chunkTZF262D7_cjs.definer(
  "office-ui-smartart-text-pane",
  () => OfficeUiSmartArtTextPane
);

// src/pptx/web-components/smartart-text-pane.ts
function smartArtTextPaneLabels(t, count) {
  return {
    title: `${t("pptx.smartart.textPane")} (${count})`,
    placeholder: t("pptx.smartArt.nodePlaceholder"),
    close: t("pptx.smartart.close"),
    outline: t("pptx.smartart.textPane"),
    empty: t("pptx.smartart.textPaneEmpty"),
    add: t("pptx.smartart.addItem"),
    moveUp: t("pptx.smartArt.moveUp"),
    moveDown: t("pptx.smartArt.moveDown"),
    addChild: t("pptx.smartArt.addSubItem"),
    remove: t("pptx.smartArt.remove"),
    removeUnavailable: t("pptx.smartArt.layoutMinimum"),
    fill: t("pptx.smartArt.fill"),
    fontColor: t("pptx.smartArt.text"),
    bold: t("pptx.textPanel.bold"),
    italic: t("pptx.textPanel.italic")
  };
}
var identity4 = (key) => key;
var REQUESTS = {
  "office-smartart-text-change": (d) => ({ kind: "text", ...d }),
  "office-smartart-node-add": (d) => ({ kind: "add", id: d.id }),
  "office-smartart-node-remove": (d) => ({ kind: "remove", id: d.id }),
  "office-smartart-node-promote": (d) => ({ kind: "promote", id: d.id }),
  "office-smartart-node-demote": (d) => ({ kind: "demote", id: d.id }),
  "office-smartart-node-add-child": (d) => ({
    kind: "addChild",
    id: d.id
  }),
  "office-smartart-node-move": (d) => ({ kind: "move", ...d }),
  "office-smartart-node-append": () => ({ kind: "append" }),
  "office-smartart-node-style": (d) => ({
    kind: "style",
    id: d.id,
    style: d.style
  })
};
function definePptxSmartArtTextPane(registry) {
  if (registry.get("pptx-ui-smartart-text-pane")) {
    return;
  }
  const Base = chunkYKJD2CKV_cjs.bridged(
    chunkYKJD2CKV_cjs.base(registry, defineSmartArtTextPane, "office-ui-smartart-text-pane"),
    "pptx-ui-smartart-text-pane"
  );
  class PptxSmartArtTextPane extends Base {
    #model = { smartArtData: void 0, canEdit: false };
    constructor() {
      super();
      this.tools = true;
      for (const [name, toRequest] of Object.entries(REQUESTS)) {
        this.addEventListener(
          name,
          (event) => this.#apply(toRequest(event.detail))
        );
      }
    }
    get state() {
      return this.#model;
    }
    set state(value) {
      this.#model = value;
      this.disabled = !value.canEdit;
      this.#render();
    }
    #render() {
      const data = this.#model.smartArtData;
      const t = this.#model.translate ?? identity4;
      this.hidden = !data;
      const view = data ? chunkYKJD2CKV_cjs.smartArtTextPaneView(data, t) : { lines: [], appendDisabled: true, notes: [] };
      this.labels = smartArtTextPaneLabels(t, view.lines.length);
      this.appendDisabled = view.appendDisabled;
      this.notes = view.notes;
      this.nodes = view.lines;
    }
    #apply(request) {
      const current = this.#model.smartArtData;
      if (!current || !this.#model.canEdit) {
        return;
      }
      const t = this.#model.translate ?? identity4;
      const edit = chunkYKJD2CKV_cjs.applySmartArtTextPaneRequest(current, request, t("pptx.smartart.subItemShort"));
      if (!edit) {
        return;
      }
      this.#model = { ...this.#model, smartArtData: edit.data };
      if (edit.focusNodeId) {
        this.selected = edit.focusNodeId;
      }
      this.#render();
      const color = request.kind === "style" ? request.style.fillColor ?? request.style.fontColor : void 0;
      const detail = {
        smartArtData: edit.data,
        ...color ? { recentColor: color } : {}
      };
      this.fire("pptx-smartart-data-change", detail);
    }
  }
  chunkTZF262D7_cjs.defineElement(
    registry,
    "pptx-ui-smartart-text-pane",
    PptxSmartArtTextPane
  );
}

// src/pptx/web-components/options-dialog.ts
function definePptxOptionsDialog(registry) {
  if (registry.get("pptx-ui-options-dialog")) {
    return;
  }
  chunkTZF262D7_cjs.defineElement(
    registry,
    "pptx-ui-options-dialog",
    class extends chunkYKJD2CKV_cjs.bridged(
      chunkYKJD2CKV_cjs.base(registry, chunkJRDBDVHA_cjs.defineOptionsDialog, "office-ui-options-dialog"),
      "pptx-ui-options-dialog"
    ) {
    }
  );
}

// raw-css:src/pptx/web-components/picture-ribbon.css?raw
var picture_ribbon_default = ":host {\n	display: inline-grid;\n	grid-auto-flow: column;\n	grid-template-rows: repeat(3, auto);\n}\n\nslot {\n	display: contents;\n}\n";

// src/pptx/web-components/picture-ribbon.ts
var COMMANDS = {
  "picture-adjust": [
    ["adjust.removeBackground", "removeBackground", "Remove Background", "crop"],
    ["adjust.compress", "compress", "Compress Pictures", "image"],
    ["adjust.changePicture", "changePicture", "Change Picture", "image"],
    ["adjust.resetPicture", "resetPicture", "Reset Picture", "reset"],
    ["adjust.resetSize", "resetSize", "Reset Picture & Size", "reset"]
  ],
  "picture-styles": [
    ["pictureStyles.border", "border", "Picture Border", "pencil"],
    ["pictureStyles.layout", "layout", "Picture Layout", "layout"]
  ],
  "picture-accessibility": [["accessibility.altText", "altText", "Alt Text", "accessibility"]],
  "picture-arrange": [
    ["arrange.rotateRight", "rotateRight", "Rotate Right 90\xB0", "rotate-right"],
    ["arrange.rotateLeft", "rotateLeft", "Rotate Left 90\xB0", "rotate-left"],
    ["arrange.selectionPane", "selectionPane", "Selection Pane", "list"]
  ]
};
function definePptxPictureRibbon(registry) {
  if (registry.get("pptx-ui-picture-ribbon")) return;
  chunkYKJD2CKV_cjs.definePptxRibbonCommand(registry);
  class PictureRibbon extends chunkYKQC6SDC_cjs.OfficeElement {
    static styles = chunkYKQC6SDC_cjs.controlStyles(picture_ribbon_default);
    static properties = {
      family: { type: String, noAccessor: true },
      state: { attribute: false, noAccessor: true }
    };
    controls = /* @__PURE__ */ new Map();
    group = "picture-adjust";
    model;
    active;
    focused = null;
    set family(value) {
      this.group = Object.hasOwn(COMMANDS, value) ? value : "picture-adjust";
      this.updateControls();
    }
    get family() {
      return this.group;
    }
    set state(value) {
      if (this.active && !value?.editable) this.active.abort();
      this.model = value;
      this.updateControls();
    }
    get state() {
      return this.model;
    }
    disconnectedCallback() {
      super.disconnectedCallback();
      this.active?.abort();
    }
    willUpdate() {
      if (!this.detachedFirstRender) this.syncControls();
    }
    updateControls() {
      if (this.hasUpdated) this.requestUpdate();
      else this.syncControls();
    }
    syncControls() {
      const mode = this.group === "picture-adjust" || this.group === "picture-styles";
      if (mode && this.getAttribute("mode") !== "inline") this.setAttribute("mode", "inline");
      else if (!mode && this.hasAttribute("mode")) this.removeAttribute("mode");
      const commands = COMMANDS[this.group];
      for (const [action, control] of this.controls) {
        if (commands.some(([, command]) => command === action)) continue;
        control.remove();
        this.controls.delete(action);
      }
      for (const [id, action, label, icon2] of commands) {
        let button = this.controls.get(action);
        if (!button) {
          button = this.ownerDocument.createElement("pptx-ui-ribbon-command");
          button.setAttribute("data-ribbon-control", "pictureFormat." + id);
          button.setAttribute("icon", icon2);
          button.setAttribute("compact", "");
          button.addEventListener("command-request", () => this.run(action));
          this.controls.set(action, button);
          this.append(button);
        }
        const text = this.label("pptx.pictureFormat." + action, label);
        const reason = this.reason(action);
        button.setAttribute("label", text);
        button.setAttribute("title", reason ?? text);
        button.toggleAttribute("disabled", Boolean(reason));
        button.toggleAttribute("icon-only", this.group === "picture-arrange");
      }
    }
    render() {
      return lit.html`<slot></slot>`;
    }
    label(key, fallback) {
      return chunkH2E3V352_cjs.insertDialogText(this.model?.translate, key, fallback);
    }
    reason(action) {
      const state = this.model;
      if (action === "layout" && (!state?.slides || !state.updateSlides))
        return this.label(
          "pptx.pictureFormat.layoutUnavailable",
          "Picture layouts cannot be created from a selection yet."
        );
      const picture = state?.element;
      if (action === "altText" && pptx.isDirectPicture(picture) && state?.altText) return;
      if (action === "selectionPane" && state?.selectionPane) return;
      if (!state?.editable || !pptx.isDirectPicture(picture) || !chunkGSZCPUCF_cjs.canEditPicture(picture) || action === "altText" || action === "selectionPane") {
        return this.label("pptx.pictureFormat.unavailable", "Select an editable picture.");
      }
      if (this.active) return this.label("pptx.pictureFormat.processing", "Processing picture\u2026");
      if ((action === "rotateRight" || action === "rotateLeft") && !chunkPOUQZENC_cjs.canInteractWithElement(picture, "rotate") || action === "resetSize" && !chunkPOUQZENC_cjs.canInteractWithElement(picture, "resize") || (action === "resetSize" || action === "resetPicture") && (!chunkPOUQZENC_cjs.canInteractWithElement(picture, "crop") || picture.cropShape && !chunkPOUQZENC_cjs.canInteractWithElement(picture, "changeShapeType"))) {
        return this.label("pptx.pictureFormat.unavailable", "Select an editable picture.");
      }
      if ((action === "removeBackground" || action === "compress" || action === "resetSize") && (!chunkGSZCPUCF_cjs.canProcessPictureRaster(picture) || typeof Worker !== "function" || typeof OffscreenCanvas !== "function")) {
        return this.label(
          "pptx.pictureFormat.rasterOnly",
          "Requires a local PNG or JPEG and browser support for picture processing."
        );
      }
      if ((action === "removeBackground" || action === "resetPicture" || action === "resetSize") && picture.imageEffects?.backgroundRemoval && !picture.originalPictureData && !picture.originalPicturePath) {
        return this.label(
          "pptx.pictureFormat.originalUnavailable",
          "The original picture is unavailable."
        );
      }
    }
    run(action) {
      if (this.reason(action)) return;
      const state = this.model;
      const picture = state?.element;
      if (!state || !pptx.isDirectPicture(picture)) return;
      if (action === "altText") {
        state.altText?.("picture");
        return;
      }
      if (action === "selectionPane") {
        state.selectionPane?.();
        return;
      }
      if (action === "rotateRight" || action === "rotateLeft") {
        state.patch(picture.id, chunk2UF7LPUU_cjs.quarterTurnPatch(picture, action === "rotateRight"));
        return;
      }
      if (action === "resetPicture" && !picture.imageEffects?.backgroundRemoval) {
        state.patch(picture.id, pptx.resetPicturePatch(picture));
        return;
      }
      const controller = new AbortController();
      this.active = controller;
      this.focused = this.controls.get(action)?.shadowRoot?.querySelector("button") ?? null;
      controller.signal.addEventListener(
        "abort",
        () => {
          this.active = void 0;
          this.requestUpdate();
          const focused = this.focused;
          queueMicrotask(() => focused?.focus());
          this.focused = null;
        },
        { once: true }
      );
      this.requestUpdate();
      const context = {
        host: this,
        picture,
        state: () => this.model,
        text: (key, fallback) => this.label(key, fallback),
        signal: controller.signal,
        cancel: () => controller.abort()
      };
      void import('./picture-dialogs-WIQA7UVA.cjs').then(
        ({ runPictureDialog }) => {
          if (!context.signal.aborted) runPictureDialog(action, context);
        },
        () => controller.abort()
      );
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-picture-ribbon", PictureRibbon);
}

// src/pptx/web-components/ribbon-gallery-styles.ts
var host = "pptx-ui-ribbon-gallery";
var FORMAT_GROUPS = 'pptx-ui-ribbon-group:is([data-ribbon-group^="shapeFormat."],[data-ribbon-group^="pictureFormat."],[data-ribbon-group^="tableDesign."],[data-ribbon-group^="tableLayout."],[data-ribbon-group^="chartDesign."],[data-ribbon-group^="smartArtDesign."])';
var CSS2 = `
${FORMAT_GROUPS} ${host}[mode=dropdown] .trigger { border-color:transparent; background:transparent; }
${FORMAT_GROUPS} ${host}[mode=dropdown] .trigger:hover:not(:disabled) { border-color:var(--pptx-border,#374151); background:var(--pptx-accent,#33334d); }
`;
function attachRibbonGalleryStyles(doc) {
  if (!doc.getElementById("pptx-ui-gallery-styles")) {
    const style = doc.createElement("style");
    style.id = "pptx-ui-gallery-styles";
    style.textContent = CSS2;
    doc.head.append(style);
  }
}

// src/pptx/web-components/ribbon-gallery.ts
function caption(t, key, fallback) {
  const translated = t(key);
  return translated && translated !== key ? translated : fallback;
}
function officeGalleryState(descriptor, t) {
  const label = caption(t, descriptor.labelKey, descriptor.label);
  const more = t("pptx.gallery.more", { name: label });
  const item = (entry) => ({
    id: entry.id,
    label: chunkYKJD2CKV_cjs.galleryItemLabel(entry, t),
    ...entry.titleKey && { title: chunkYKJD2CKV_cjs.galleryItemTitle(entry, t) },
    applied: entry.applied,
    preview: entry.previewSvg,
    ...entry.actions && {
      actions: entry.actions.map((action) => ({
        id: action.id,
        label: caption(t, action.labelKey, action.label)
      }))
    }
  });
  const command = descriptor.command;
  const commandHint = command?.hintKey ? caption(t, command.hintKey, command.hint ?? label) : void 0;
  if (command) {
    chunkYKQC6SDC_cjs.registerIcon(`pptx:gallery-${descriptor.id}`, command.iconPath);
  }
  return {
    id: descriptor.id,
    label,
    moreLabel: more === "pptx.gallery.more" ? `More ${label}` : more,
    disabled: descriptor.disabled,
    disabledReason: descriptor.disabledReason ?? (descriptor.disabled ? commandHint : void 0),
    command: command ? {
      icon: `pptx:gallery-${descriptor.id}`,
      large: command.large,
      hint: commandHint ?? label,
      ...command.pressed !== void 0 && { pressed: command.pressed }
    } : void 0,
    sections: descriptor.sections.map((section) => ({
      title: section.titleKey ? caption(t, section.titleKey, section.title ?? "") : section.title,
      ...section.list && { list: true },
      columns: section.columns,
      tileWidth: section.tileWidth,
      tileHeight: section.tileHeight,
      items: section.items.map(item)
    })),
    inline: chunkYKJD2CKV_cjs.inlineGalleryItems(descriptor).map(item),
    preview: descriptor.previewable === true,
    footer: descriptor.footer?.map((action) => ({
      id: action.id,
      label: caption(t, action.labelKey, action.label),
      ...action.input && { input: action.input },
      ...action.value && { value: action.value }
    }))
  };
}
function definePptxRibbonGallery(registry) {
  if (registry.get("pptx-ui-ribbon-gallery")) {
    return;
  }
  chunkJRDBDVHA_cjs.defineGallery(registry);
  const Base = registry.get("office-ui-gallery");
  const setShared = Object.getOwnPropertyDescriptor(Base.prototype, "state").set;
  class PptxRibbonGallery extends Base {
    static pickEvent = "gallery-pick";
    static previewEvent = "gallery-preview";
    static previewEndEvent = "gallery-preview-end";
    static triggerAttribute = "data-ribbon-gallery";
    static popupAttribute = "data-ribbon-gallery-popup";
    static itemAttribute = "data-gallery-item";
    static compactAttribute = "data-pptx-compact";
    static get observedAttributes() {
      return [...Base.observedAttributes, "data-ribbon-control"];
    }
    #descriptor;
    #t = (key) => key;
    constructor() {
      super();
      if (this.shadowRoot) {
        chunkYKJD2CKV_cjs.attachControlStyles(this.shadowRoot, chunkYKJD2CKV_cjs.bridgeCss("pptx-ui-ribbon-gallery"));
      }
    }
    get descriptor() {
      return this.#descriptor;
    }
    set descriptor(value) {
      this.#descriptor = value;
      this.#watch();
      this.#sync();
      void value?.ready?.then((next) => {
        if (next && this.#descriptor === value) {
          this.#descriptor = next;
          this.#sync();
        }
      });
    }
    get translateLabel() {
      return this.#t;
    }
    set translateLabel(value) {
      this.#t = value;
      this.#sync();
    }
    connectedCallback() {
      attachRibbonGalleryStyles(this.ownerDocument);
      super.connectedCallback();
      if (!this.#unwatch && this.#descriptor?.live) {
        this.descriptor = this.#descriptor.live.rebuild();
      }
    }
    disconnectedCallback() {
      super.disconnectedCallback();
      this.#unwatch?.();
      this.#unwatch = void 0;
    }
    #unwatch;
    /** Follow the viewer state a live descriptor shows (the Draw Borders pen). */
    #watch() {
      this.#unwatch?.();
      this.#unwatch = void 0;
      const live = this.#descriptor?.live;
      if (!live) {
        return;
      }
      this.#unwatch = live.subscribe(() => {
        if (this.#descriptor?.live === live) {
          this.descriptor = live.rebuild();
        }
      });
    }
    /** The ribbon control's own artwork when it has one, else the named pptx glyph. */
    triggerIcon() {
      const doc = this.ownerDocument;
      const controlId = this.getAttribute("data-ribbon-control");
      if (!this.#descriptor?.command && controlId && chunkYKJD2CKV_cjs.RIBBON_CONTROL_ICONS[controlId]) {
        const svg2 = chunkYKJD2CKV_cjs.createRibbonControlIcon(doc, controlId);
        svg2.setAttribute("aria-hidden", "true");
        return svg2;
      }
      if (this.#descriptor?.command) {
        return super.triggerIcon();
      }
      const name = this.getAttribute("icon") ?? "palette";
      const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
      svg.setAttribute("aria-hidden", "true");
      const icon2 = `pptx:${chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS[name] ? name : "palette"}`;
      if (!chunkYKQC6SDC_cjs.getIcon(icon2)) {
        chunkYKQC6SDC_cjs.registerIcon(icon2, chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS[name] ?? chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS.palette ?? "");
      }
      chunkYKQC6SDC_cjs.paintIcon(svg, icon2);
      return svg;
    }
    #sync() {
      setShared.call(
        this,
        this.#descriptor ? officeGalleryState(this.#descriptor, this.#t) : void 0
      );
      const trigger = this.trigger;
      const view = trigger ? trigger.parentElement : this.querySelector(".gallery-panel");
      if (this.#descriptor && !this.isConnected && view && view.parentElement !== this) {
        this.append(view);
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(
    registry,
    "pptx-ui-ribbon-gallery",
    PptxRibbonGallery
  );
}

// raw-css:src/pptx/web-components/contextual-ribbon.css?raw
var contextual_ribbon_default = ":host {\n	display: flex;\n	align-self: stretch;\n}\n\n::slotted(.contextual-fields) {\n	display: grid;\n	grid-template-rows: repeat(3, max-content);\n	grid-auto-flow: column;\n	align-content: center;\n	align-items: center;\n	gap: 2px 8px;\n	padding: 2px;\n}\n";

// src/pptx/web-components/contextual-ribbon.ts
function definePptxContextualRibbon(registry) {
  if (registry.get("pptx-ui-contextual-ribbon")) return;
  chunkYKJD2CKV_cjs.definePptxRibbonCommand(registry);
  definePptxRibbonGallery(registry);
  class ContextualRibbon extends chunkYKQC6SDC_cjs.OfficeElement {
    static styles = chunkYKQC6SDC_cjs.controlStyles(contextual_ribbon_default);
    static properties = {
      group: { type: String },
      state: { attribute: false, noAccessor: true }
    };
    model;
    active;
    renderControls;
    canvasSelection;
    get state() {
      return this.model;
    }
    set state(value) {
      if (value?.element !== this.model?.element || !value?.editable || value.slideIndex !== this.model?.slideIndex || value.element?.type === "chart" && value.selectedIds?.length && (value.selectedIds.length !== 1 || value.selectedIds[0] !== value.element.id)) {
        this.active?.abort();
      }
      this.model = value;
      this.requestUpdate();
    }
    connectedCallback() {
      super.connectedCallback();
      this.canvasSelection = new AbortController();
      watchSmartArtCanvasSelection(this, () => this.requestUpdate(), this.canvasSelection.signal);
      void import('./contextual-ribbon-controls-NQBZLBEI.cjs').then(({ renderContextualControls }) => {
        this.renderControls = renderContextualControls;
        if (this.isConnected) this.requestUpdate();
      });
    }
    disconnectedCallback() {
      this.canvasSelection?.abort();
      super.disconnectedCallback();
      this.active?.abort();
    }
    begin() {
      this.active?.abort();
      const controller = new AbortController();
      this.active = controller;
      return controller.signal;
    }
    render() {
      return lit.html`<slot></slot>`;
    }
    updated() {
      if (!this.group || !this.renderControls || !this.model || !this.isConnected) return;
      const context = {
        host: this,
        group: this.group,
        state: this.model,
        nodeIds: this.model.element?.type === "smartArt" ? selectedSmartArtCanvasNodes(this, this.model.element.id) : [],
        begin: () => this.begin(),
        close: () => this.active?.abort()
      };
      lit.render(this.renderControls(context), this);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-contextual-ribbon", ContextualRibbon);
}

// src/pptx/web-components/pdf-export-dialog-body.ts
var STYLE = `
.pptx-pdf-export { display: grid; gap: var(--office-space-3, 12px); min-width: 280px; font: var(--office-font-size, 14px)/1.4 var(--office-font, inherit); color: var(--office-foreground, inherit); }
.pptx-pdf-export fieldset { margin: 0; padding: 0; border: 0; display: grid; gap: var(--office-space-2, 8px); }
.pptx-pdf-export legend { padding: 0; margin-bottom: var(--office-space-2, 8px); font-weight: 600; }
.pptx-pdf-export label { display: inline-flex; align-items: center; gap: var(--office-space-2, 8px); cursor: pointer; }
.pptx-pdf-export .pptx-pdf-export-slides { display: flex; flex-wrap: wrap; align-items: center; gap: var(--office-space-2, 8px); }
.pptx-pdf-export input { box-sizing: border-box; width: 5em; min-height: 28px; padding: 2px 6px; border: var(--office-border-width, 1px) solid var(--office-border, #8a8886); border-radius: var(--office-radius, 4px); background: var(--office-background, Field); color: var(--office-foreground, FieldText); font: inherit; }
.pptx-pdf-export input:focus-visible { outline: var(--office-focus-width, 2px) solid var(--office-ring, Highlight); outline-offset: 1px; }
.pptx-pdf-export input:disabled { opacity: .5; }
.pptx-pdf-export pptx-ui-select { max-width: 16em; }
.pptx-pdf-export .pptx-pdf-export-selection { display: flex; flex-wrap: wrap; gap: var(--office-space-1, 4px) var(--office-space-3, 12px); max-height: 8em; overflow: auto; padding-inline-start: var(--office-space-4, 24px); }
.pptx-pdf-export .pptx-pdf-export-selection[hidden] { display: none; }
.pptx-pdf-export .pptx-pdf-export-error { margin: 0; color: var(--office-destructive, #a4262c); }
.pptx-pdf-export .pptx-pdf-export-error:empty { display: none; }
`;
function forwardLabel(label, control) {
  label.addEventListener("click", (event) => {
    if (event.target === label || event.target.nodeType === 3) {
      event.preventDefault();
      control.click();
    }
  });
}
function createPdfExportDialogBody(doc, onChange, onSubmit) {
  const element = doc.createElement("div");
  element.className = "pptx-pdf-export";
  element.dataset.testid = "pptx-pdf-export-dialog-body";
  const style = doc.createElement("style");
  style.textContent = STYLE;
  const fieldset = doc.createElement("fieldset");
  const legend = doc.createElement("legend");
  fieldset.append(legend);
  const radios = /* @__PURE__ */ new Map();
  for (const range2 of ["all", "current", "selection", "customShow", "slides"]) {
    const row = doc.createElement("div");
    const label = doc.createElement("label");
    const radio = doc.createElement("pptx-ui-radio");
    radio.name = "pptx-pdf-export-range";
    radio.value = range2;
    radio.dataset.testid = `pptx-pdf-export-range-${range2}`;
    const text = doc.createTextNode("");
    label.append(radio, text);
    forwardLabel(label, radio);
    row.append(label);
    radio.addEventListener("change", () => sync());
    fieldset.append(row);
    radios.set(range2, { radio, text, row });
  }
  const number = (testId) => {
    const input = doc.createElement("input");
    input.type = "text";
    input.inputMode = "numeric";
    input.dataset.testid = testId;
    input.addEventListener("input", () => onChange());
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        onSubmit();
      }
    });
    return input;
  };
  const from = number("pptx-pdf-export-from");
  const to = number("pptx-pdf-export-to");
  const fromLabel = doc.createElement("label");
  const fromText = doc.createTextNode("");
  fromLabel.append(fromText, from);
  const toLabel = doc.createElement("label");
  const toText = doc.createTextNode("");
  toLabel.append(toText, to);
  const slidesRow = radios.get("slides").row;
  slidesRow.className = "pptx-pdf-export-slides";
  slidesRow.append(fromLabel, toLabel);
  const showRow = radios.get("customShow").row;
  const showSelect = doc.createElement("pptx-ui-select");
  showSelect.dataset.testid = "pptx-pdf-export-custom-show";
  showSelect.addEventListener("change", onChange);
  showRow.append(showSelect);
  const selected = doc.createElement("div");
  selected.className = "pptx-pdf-export-selection";
  selected.setAttribute("role", "group");
  selected.dataset.testid = "pptx-pdf-export-selection";
  let slideBoxes = [];
  radios.get("selection").row.append(selected);
  const publish = doc.createElement("label");
  const publishLabel = doc.createTextNode("");
  const layout = doc.createElement("pptx-ui-select");
  layout.dataset.testid = "pptx-pdf-export-publish";
  const layouts = ["slides", "notes", "outline", 1, 2, 3, 4, 6, 9];
  const layoutOptions = layouts.map((kind) => {
    const option = doc.createElement("option");
    option.value = String(kind);
    layout.append(option);
    return option;
  });
  layout.addEventListener("change", onChange);
  publish.append(publishLabel, layout);
  function checkbox() {
    const label = doc.createElement("label");
    const box = doc.createElement("pptx-ui-checkbox");
    const caption2 = doc.createTextNode("");
    box.addEventListener("change", onChange);
    label.append(box, caption2);
    forwardLabel(label, box);
    return {
      label,
      box,
      name(value) {
        caption2.textContent = value;
        box.setAttribute("aria-label", value);
      }
    };
  }
  const archive = checkbox();
  archive.name("PDF/A-2u");
  const properties = checkbox();
  const tagged = checkbox();
  const minimum = checkbox();
  minimum.box.dataset.testid = "pptx-pdf-export-minimum-size";
  const hiddenLabel = doc.createElement("label");
  const hidden = doc.createElement("pptx-ui-checkbox");
  hidden.dataset.testid = "pptx-pdf-export-include-hidden";
  const hiddenText = doc.createTextNode("");
  hiddenLabel.append(hidden, hiddenText);
  forwardLabel(hiddenLabel, hidden);
  hidden.addEventListener("change", () => onChange());
  const errorLine = doc.createElement("p");
  errorLine.className = "pptx-pdf-export-error";
  errorLine.setAttribute("role", "alert");
  errorLine.dataset.testid = "pptx-pdf-export-error";
  element.append(
    style,
    fieldset,
    hiddenLabel,
    publish,
    properties.label,
    tagged.label,
    archive.label,
    minimum.label,
    errorLine
  );
  const range = () => [...radios].find(([, entry]) => entry.radio.checked)?.[0] ?? "all";
  function sync() {
    const slides = range() === "slides";
    from.disabled = !slides;
    to.disabled = !slides;
    const custom = range() === "customShow";
    showSelect.disabled = !custom;
    selected.hidden = range() !== "selection";
    for (const box of slideBoxes) box.disabled = selected.hidden;
    hidden.disabled = custom || range() === "current";
    onChange();
  }
  return {
    element,
    set(choice, slideCount, input) {
      const chosen = new Set(input.selected);
      slideBoxes = Array.from({ length: slideCount }, (_, i) => {
        const label = doc.createElement("label");
        const box = doc.createElement("pptx-ui-checkbox");
        box.checked = chosen.has(i);
        box.setAttribute("aria-label", String(i + 1));
        box.addEventListener("change", onChange);
        label.append(box, doc.createTextNode(String(i + 1)));
        forwardLabel(label, box);
        return box;
      });
      selected.replaceChildren(...slideBoxes.map((box) => box.parentElement));
      radios.get("selection").radio.disabled = !slideCount;
      layout.selectedIndex = 0;
      for (const item of [archive, properties, tagged, minimum]) item.box.checked = false;
      for (const [id, entry] of radios) entry.radio.checked = id === choice.range;
      from.value = String(choice.from);
      to.value = String(choice.to);
      from.title = to.title = `1-${slideCount}`;
      hidden.checked = choice.includeHiddenSlides;
      sync();
    },
    read() {
      const kind = layouts[layout.selectedIndex] ?? "slides";
      const selectedRange = range();
      return {
        range: selectedRange,
        ...selectedRange === "selection" && {
          indexes: slideBoxes.flatMap((box, index) => box.checked ? [index] : [])
        },
        ...(kind !== "slides" || archive.box.checked || properties.box.checked || tagged.box.checked) && {
          publication: {
            ...kind === "outline" ? { outline: true } : { layout: typeof kind === "number" ? { handouts: kind } : kind },
            ...archive.box.checked && { pdfA: true },
            ...properties.box.checked && { includeProperties: true },
            ...tagged.box.checked && { tagged: true }
          }
        },
        ...minimum.box.checked && { optimizeFor: "minimumSize" },
        from: chunkYKJD2CKV_cjs.parsePdfSlideNumber(from.value),
        to: chunkYKJD2CKV_cjs.parsePdfSlideNumber(to.value),
        includeHiddenSlides: hidden.checked,
        ...range() === "customShow" ? { customShowId: showSelect.value } : {}
      };
    },
    setCustomShows(shows) {
      const previous = showSelect.value;
      const options = doc.createDocumentFragment();
      for (const { id, name } of shows) {
        const option = doc.createElement("option");
        option.value = id;
        option.textContent = name;
        options.append(option);
      }
      showSelect.replaceChildren(options);
      showSelect.value = shows.some((show) => show.id === previous) ? previous : shows[0]?.id ?? "";
      showRow.hidden = shows.length === 0;
      if (showRow.hidden && range() === "customShow") radios.get("all").radio.checked = true;
      sync();
    },
    label(text) {
      legend.textContent = text.range;
      radios.get("all").text.textContent = text.all;
      radios.get("current").text.textContent = text.current;
      radios.get("customShow").text.textContent = text.customShow;
      showSelect.setAttribute("aria-label", text.customShow);
      radios.get("selection").text.textContent = text.selection;
      selected.setAttribute("aria-label", text.selection);
      publishLabel.textContent = text.publish;
      properties.name(text.properties);
      tagged.name(text.tagged);
      minimum.name(text.minimumSize);
      for (const [i, kind] of layouts.entries())
        layoutOptions[i].textContent = typeof kind === "number" ? `${text.handouts} (${kind})` : text[kind];
      radios.get("slides").text.textContent = text.slides;
      for (const [id, entry] of radios)
        entry.radio.setAttribute("aria-label", text[id === "slides" ? "slides" : id]);
      fromText.textContent = text.from;
      toText.textContent = text.to;
      from.setAttribute("aria-label", `${text.slides} ${text.from}`);
      to.setAttribute("aria-label", `${text.slides} ${text.to}`);
      hiddenText.textContent = text.includeHidden;
      hidden.setAttribute("aria-label", text.includeHidden);
    },
    error(message) {
      errorLine.textContent = message;
    }
  };
}

// src/pptx/web-components/pdf-export-dialog.ts
var FALLBACK = {
  "pptx.pdfExport.dialog.title": "PDF Options",
  "pptx.pdfExport.dialog.range": "Range",
  "pptx.pdfExport.dialog.all": "All",
  "pptx.pdfExport.dialog.current": "Current slide",
  "pptx.pdfExport.dialog.customShow": "Custom show",
  "pptx.pdfExport.dialog.selection": "Selection",
  "pptx.pdfExport.dialog.publish": "Publish what",
  "pptx.pdfExport.dialog.notes": "Notes pages",
  "pptx.pdfExport.dialog.handouts": "Handouts",
  "pptx.pdfExport.dialog.outline": "Outline",
  "pptx.pdfExport.dialog.properties": "Document properties",
  "pptx.pdfExport.dialog.tagged": "Document structure tags for accessibility",
  "pptx.pdfExport.dialog.minimumSize": "Minimum size (publishing online)",
  "pptx.pdfExport.dialog.tooMany": "Choose up to 2,000 slides per PDF.",
  "pptx.pdfExport.dialog.slides": "Slides",
  "pptx.pdfExport.dialog.from": "From:",
  "pptx.pdfExport.dialog.to": "To:",
  "pptx.pdfExport.dialog.includeHidden": "Include hidden slides",
  "pptx.pdfExport.dialog.export": "Export",
  "pptx.pdfExport.dialog.rangeInvalid": "Enter slide numbers from 1 to {{count}}.",
  "pptx.pdfExport.dialog.rangeEmpty": "There are no slides to export in this range.",
  "pptx.pdfExport.dialog.customShowEmpty": "This custom show has no visible slides to export.",
  "pptx.common.cancel": "Cancel",
  "pptx.smartart.close": "Close"
};
function definePptxPdfExportDialog(registry) {
  if (registry.get("pptx-ui-pdf-export-dialog")) {
    return;
  }
  class PdfExportDialog extends HTMLElement {
    static observedAttributes = ["open"];
    #frame;
    #body;
    #translate;
    #slides = [];
    #customShows = [];
    sources = { selected: [] };
    #current = 0;
    #includeHidden = false;
    /** The user changed a control since the dialog opened; until then new inputs re-seed it. */
    #touched = false;
    #seeding = false;
    get open() {
      return this.hasAttribute("open");
    }
    set open(value) {
      this.toggleAttribute("open", Boolean(value));
    }
    get slides() {
      return this.#slides;
    }
    set slides(value) {
      this.#slides = value ?? [];
      this.#reseed();
    }
    get customShows() {
      return this.#customShows;
    }
    set customShows(value) {
      this.#customShows = value;
      this.#body?.setCustomShows(value);
      this.#reseed();
    }
    get currentSlide() {
      return this.#current;
    }
    set currentSlide(value) {
      this.#current = Number.isFinite(value) ? Math.max(0, Math.floor(value)) : 0;
      this.#reseed();
    }
    get includeHiddenSlides() {
      return this.#includeHidden;
    }
    set includeHiddenSlides(value) {
      this.#includeHidden = Boolean(value);
      this.#reseed();
    }
    get translateLabel() {
      return this.#translate;
    }
    set translateLabel(value) {
      if (value === this.#translate) {
        return;
      }
      this.#translate = value;
      this.#sync();
    }
    connectedCallback() {
      this.#build();
      this.#sync();
      this.#show();
    }
    attributeChangedCallback() {
      if (this.isConnected) {
        this.#show();
      }
    }
    #text(key, params) {
      const value = this.#translate?.(key, params);
      if (value && value !== key) {
        return value;
      }
      const fallback = FALLBACK[key] ?? key;
      return fallback.replace(/\{\{(\w+)\}\}/gu, (_, name) => String(params?.[name] ?? ""));
    }
    #build() {
      if (this.#frame) {
        return;
      }
      const body = createPdfExportDialogBody(
        this.ownerDocument,
        () => {
          if (!this.#seeding) this.#touched = true;
          this.#validate();
        },
        () => this.#export()
      );
      this.#body = body;
      body.setCustomShows(this.#customShows);
      this.#frame = chunkH2E3V352_cjs.createInsertDialogFrame(
        this,
        body.element,
        () => this.#export(),
        () => this.#closed()
      );
      this.#frame.dialog.style.setProperty(
        "--office-dialog-width",
        "min(420px, calc(100vw - 32px))"
      );
      this.#frame.dialog.dataset.testid = "pptx-pdf-export-dialog";
    }
    #sync() {
      if (!this.#frame || !this.#body) {
        return;
      }
      this.#body.label({
        range: this.#text("pptx.pdfExport.dialog.range"),
        all: this.#text("pptx.pdfExport.dialog.all"),
        current: this.#text("pptx.pdfExport.dialog.current"),
        customShow: this.#text("pptx.pdfExport.dialog.customShow"),
        selection: this.#text("pptx.pdfExport.dialog.selection"),
        publish: this.#text("pptx.pdfExport.dialog.publish"),
        notes: this.#text("pptx.pdfExport.dialog.notes"),
        handouts: this.#text("pptx.pdfExport.dialog.handouts"),
        outline: this.#text("pptx.pdfExport.dialog.outline"),
        properties: this.#text("pptx.pdfExport.dialog.properties"),
        tagged: this.#text("pptx.pdfExport.dialog.tagged"),
        minimumSize: this.#text("pptx.pdfExport.dialog.minimumSize"),
        slides: this.#text("pptx.pdfExport.dialog.slides"),
        from: this.#text("pptx.pdfExport.dialog.from"),
        to: this.#text("pptx.pdfExport.dialog.to"),
        includeHidden: this.#text("pptx.pdfExport.dialog.includeHidden")
      });
      this.#validate();
    }
    /** Show the error of the shown choice (Export is disabled while there is one) and return it. */
    #validate() {
      const body = this.#body;
      const frame = this.#frame;
      if (!body || !frame) {
        return void 0;
      }
      const error = chunkYKJD2CKV_cjs.validatePdfExportChoice(
        body.read(),
        this.#slides,
        this.#current,
        this.#customShows
      );
      const message = error ? this.#text(`pptx.pdfExport.dialog.${error}`, { count: this.#slides.length }) : void 0;
      body.error(message ?? "");
      frame.sync(
        this.#text("pptx.pdfExport.dialog.title"),
        this.#text("pptx.smartart.close"),
        this.#text("pptx.common.cancel"),
        this.#text("pptx.pdfExport.dialog.export"),
        !error
      );
      return message;
    }
    #show() {
      const frame = this.#frame;
      const body = this.#body;
      if (!frame || !body || frame.dialog.open === this.open) {
        return;
      }
      if (this.open) {
        this.#touched = false;
        this.#seed();
      }
      frame.dialog.open = this.open;
    }
    /** Show the opening choice for the current inputs. */
    #seed() {
      if (!this.#body) return;
      this.#seeding = true;
      try {
        this.#body.set(
          chunkYKJD2CKV_cjs.initialPdfExportChoice(this.#slides.length, this.#includeHidden),
          this.#slides.length,
          this.sources
        );
      } finally {
        this.#seeding = false;
      }
      this.#sync();
    }
    /** Inputs set after `open` (in any order) still decide the opening choice. */
    #reseed() {
      if (this.open && this.#frame?.dialog.open && !this.#touched) this.#seed();
      else this.#validate();
    }
    #export() {
      const body = this.#body;
      if (!body) {
        return;
      }
      if (this.#validate() !== void 0) {
        return;
      }
      const choice = body.read();
      this.dispatchEvent(
        new CustomEvent("pdf-export-confirm", {
          detail: {
            choice,
            selection: chunkYKJD2CKV_cjs.resolvePdfExportSelection(choice, this.#current, this.#customShows)
          },
          bubbles: true,
          composed: true
        })
      );
      if (this.#frame) {
        this.#frame.dialog.open = false;
      }
      this.#closed();
    }
    #closed() {
      this.removeAttribute("open");
      this.dispatchEvent(new CustomEvent("dialog-close", { bubbles: true, composed: true }));
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-pdf-export-dialog", PdfExportDialog);
}
function definePptxInsertSmartArtDialog(registry) {
  if (registry.get("pptx-ui-insert-smartart-dialog")) {
    return;
  }
  chunkO774OA4W_cjs.defineSmartArtPicker(registry);
  class InsertSmartArtDialog extends HTMLElement {
    static observedAttributes = ["open"];
    #frame;
    #picker;
    #translate;
    #draw;
    #live;
    get open() {
      return this.hasAttribute("open");
    }
    set open(value) {
      this.toggleAttribute("open", Boolean(value));
    }
    get translateLabel() {
      return this.#translate;
    }
    set translateLabel(value) {
      if (value === this.#translate) {
        return;
      }
      this.#translate = value;
      this.#sync();
    }
    get drawPreview() {
      return this.#draw;
    }
    set drawPreview(value) {
      this.#draw = value;
      if (this.#picker) {
        this.#picker.drawPreview = value;
      }
    }
    connectedCallback() {
      this.#build();
      this.#sync();
      this.#show();
    }
    attributeChangedCallback() {
      if (this.isConnected) {
        this.#show();
      }
    }
    #text(key, fallback) {
      return chunkH2E3V352_cjs.insertDialogText(this.#translate, key, fallback);
    }
    #build() {
      if (this.#frame) {
        return;
      }
      const picker = this.ownerDocument.createElement(
        "office-ui-smartart-picker"
      );
      picker.itemsEditor = true;
      picker.drawPreview = this.#draw;
      picker.addEventListener("office-smartart-activate", () => this.#insert());
      picker.addEventListener("office-smartart-change", () => this.#syncFooter());
      this.#picker = picker;
      this.#frame = chunkH2E3V352_cjs.createInsertDialogFrame(
        this,
        picker,
        () => this.#insert(),
        () => this.#closed()
      );
    }
    #sync() {
      const picker = this.#picker;
      if (!picker || !this.#frame) {
        return;
      }
      picker.categories = diagram.DIAGRAM_INSERT_CATEGORIES.map((category) => ({
        id: category.id,
        label: this.#text(chunkYKJD2CKV_cjs.smartArtCategoryLabelKey(category.id), category.label),
        description: this.#text(chunkYKJD2CKV_cjs.smartArtCategoryDescriptionKey(category.id), category.description)
      }));
      picker.layouts = diagram.DIAGRAM_INSERT_PRESETS.map((preset) => ({
        id: preset.layout,
        category: preset.category,
        label: this.#text(chunkYKJD2CKV_cjs.smartArtPresetLabelKey(preset.layout), preset.label),
        family: preset.family,
        defaultItems: preset.defaultItems
      }));
      picker.labels = {
        categories: this.#text("pptx.insertSmartArt.categories", "SmartArt categories"),
        layouts: this.#text("pptx.insertSmartArt.layouts", "SmartArt layouts"),
        items: this.#text("pptx.insertSmartArt.itemsLabel", "Items (one per line)")
      };
      this.#syncFooter();
    }
    #syncFooter() {
      if (!this.#picker || !this.#frame) {
        return;
      }
      this.#frame.sync(
        this.#text("pptx.smartart.insertTitle", "Insert SmartArt"),
        this.#text("pptx.smartart.close", "Close"),
        this.#text("pptx.smartart.cancel", "Cancel"),
        this.#text("pptx.smartart.insert", "Insert"),
        this.#picker.value.layout !== ""
      );
    }
    /** Loads the slide renderer once and switches the tiles to live previews. */
    #loadLivePreviews() {
      if (this.#live || this.#draw) {
        return;
      }
      this.#live = import('./smartart-insert-preview-J4FXOYDC.cjs').then((module) => {
        if (this.#draw || !this.#picker) {
          return;
        }
        const t = (key) => this.#text(key, key);
        this.#picker.drawPreview = (layout, size) => module.buildSmartArtInsertPreview(
          this.ownerDocument,
          t,
          layout.id,
          size
        );
      }).catch(() => void 0);
    }
    #show() {
      const frame = this.#frame;
      const picker = this.#picker;
      if (!frame || !picker || frame.dialog.open === this.open) {
        return;
      }
      if (this.open) {
        const first = diagram.DIAGRAM_INSERT_PRESETS[0];
        picker.value = { layout: first?.layout ?? "", items: [...first?.defaultItems ?? []] };
        this.#loadLivePreviews();
      }
      frame.dialog.open = this.open;
      if (this.open) {
        picker.shadowRoot?.querySelector('[role="option"][aria-selected="true"]')?.focus();
      }
    }
    #insert() {
      const value = this.#picker?.value;
      const preset = diagram.DIAGRAM_INSERT_PRESETS.find((entry) => entry.layout === value?.layout);
      if (!value || !preset) {
        return;
      }
      const items = value.items.length > 0 ? value.items : [...preset.defaultItems];
      this.dispatchEvent(
        new CustomEvent("insert-smartart", {
          detail: { layout: preset.layout, items },
          bubbles: true,
          composed: true
        })
      );
      if (this.#frame) {
        this.#frame.dialog.open = false;
      }
      this.#closed();
    }
    #closed() {
      this.removeAttribute("open");
      this.dispatchEvent(new CustomEvent("dialog-close", { bubbles: true, composed: true }));
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-insert-smartart-dialog", InsertSmartArtDialog);
}

// src/pptx/web-components/present-toolbar-styles.ts
var PRESENT_TOOLBAR_STYLES = `
:host { display: block; }
:host([hidden]) { display: none !important; }
[hidden] { display: none !important; }
.bar {
	position: relative; box-sizing: border-box; display: flex; align-items: center; gap: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.gap}px; width: max-content;
	padding: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paddingY}px ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paddingX}px; border: 1px solid ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.borderColor}; border-radius: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.radius}px;
	background: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.background}; color: #fff; box-shadow: 0 25px 50px -12px rgb(0 0 0 / 50%);
	-webkit-backdrop-filter: blur(12px); backdrop-filter: blur(12px);
	font: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.fontSize}px/${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.lineHeight}px ui-monospace, SFMono-Regular, Menlo, monospace;
}
.group { position: relative; display: flex; align-items: center; }
svg { flex: none; width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.iconSize}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.iconSize}px; }
.timer svg { width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.timerIconSize}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.timerIconSize}px; }
.caret svg { width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.caretIconSize}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.caretIconSize}px; }
button {
	position: relative; box-sizing: border-box; display: flex; align-items: center; justify-content: center;
	width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.buttonSize}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.buttonSize}px; padding: 0; border: 0; border-radius: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.controlRadius}px;
	background: transparent; color: rgb(255 255 255 / 70%); cursor: pointer; touch-action: manipulation;
	transition: color .15s, background-color .15s;
}
button:hover:not(:disabled) { color: #fff; background: rgb(255 255 255 / 10%); }
button:disabled { color: rgb(255 255 255 / 20%); cursor: not-allowed; }
button[aria-pressed="true"] { background: rgb(255 255 255 / 25%); color: #fff; }
button:focus-visible { outline: 2px solid var(--pptx-ring, #818cf8); outline-offset: 1px; }
button.end:hover:not(:disabled), button.clear:not(:disabled):hover { color: #f87171; }
button.caret { width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.caretWidth}px; margin-left: -${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.caretOverlap}px; border-radius: 0 ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.controlRadius}px ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.controlRadius}px 0; color: rgb(255 255 255 / 50%); }
.swatch-bar { position: absolute; bottom: 2px; left: 50%; width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.swatchBarWidth}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.swatchBarHeight}px; border-radius: 9999px; transform: translateX(-50%); }
.divider { flex: none; width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.dividerWidth}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.dividerHeight}px; margin: 0 ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.dividerMarginX}px; background: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.dividerColor}; }
.counter { min-width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.counterMinWidth}px; padding: 0 6px; text-align: center; color: rgb(255 255 255 / 80%); font-variant-numeric: tabular-nums; -webkit-user-select: none; user-select: none; }
.timer { display: flex; align-items: center; gap: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.timerGap}px; padding: 0 4px; color: rgb(255 255 255 / 60%); font-variant-numeric: tabular-nums; -webkit-user-select: none; user-select: none; }
.palette {
	position: absolute; bottom: 100%; left: 50%; z-index: 1; width: max-content; margin-bottom: 8px; transform: translateX(-50%);
	display: grid; grid-template-columns: repeat(${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paletteColumns}, ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.swatchSize}px); gap: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paletteGap}px; padding: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.palettePadding}px;
	border: 1px solid rgb(255 255 255 / 20%); border-radius: 8px; background: #262626; box-shadow: 0 20px 25px -5px rgb(0 0 0 / 40%);
}
button.swatch { width: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.swatchSize}px; height: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.swatchSize}px; border: 2px solid rgb(255 255 255 / 20%); border-radius: 9999px; transition: transform .15s; }
button.swatch:hover:not(:disabled) { transform: scale(1.1); background: inherit; }
button.swatch[aria-pressed="true"] { border-color: #fff; }
button.more { display: none; }
.secondary { display: contents; }
@media ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_COMPACT_QUERY} {
	button.more { display: flex; }
	button.more[aria-expanded="true"] { background: rgb(255 255 255 / 25%); color: #fff; }
	.secondary {
		position: absolute; bottom: 100%; left: 50%; z-index: 1; box-sizing: border-box; display: none;
		flex-wrap: wrap; align-items: center; justify-content: center; gap: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.gap}px;
		width: max-content; max-width: calc(100vw - 16px); margin-bottom: 8px; padding: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paddingY}px ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paddingX}px;
		border: 1px solid ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.borderColor}; border-radius: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.radius}px; background: ${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.background};
		box-shadow: 0 25px 50px -12px rgb(0 0 0 / 50%); transform: translateX(-50%);
	}
	.secondary.open { display: flex; }
	.secondary > .divider { display: none; }
	/* The palettes open above the panel, centred on it, rather than on their tool. */
	.secondary .group { position: static; }
}
@media (pointer: coarse) { button { min-width: 44px; min-height: 44px; } button.swatch { width: 44px; height: 44px; } .palette { grid-template-columns: repeat(${chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_METRICS.paletteColumns}, 44px); } }
@media (forced-colors: active) {
	.bar { border-color: CanvasText; background: Canvas; color: CanvasText; }
	button, .counter, .timer { color: ButtonText; }
	button:hover:not(:disabled) { forced-color-adjust: none; background: Highlight; color: HighlightText; }
	button[aria-pressed="true"], button.swatch[aria-pressed="true"] { border: 2px solid Highlight; }
	button:focus-visible { outline-color: Highlight; }
	.divider { background: CanvasText; } .palette, .secondary { border-color: CanvasText; background: Canvas; }
}
`;

// src/pptx/web-components/present-toolbar-view.ts
var PALETTES = {
  pen: chunkYKJD2CKV_cjs.PEN_COLORS,
  highlighter: chunkYKJD2CKV_cjs.HIGHLIGHTER_COLORS
};
var identity5 = (key) => key;
var MORE_LABEL_KEY = "pptx.presentationToolbar.moreTools";
function createPresentToolbarView(doc, emit) {
  const el = (tag, className = "") => {
    const node = doc.createElement(tag);
    node.className = className;
    return node;
  };
  const buttons = /* @__PURE__ */ new Map();
  const labelled = [];
  const bar = el("div", "bar");
  bar.setAttribute("part", "bar");
  bar.addEventListener("click", (event) => event.stopPropagation());
  let counter;
  let elapsed;
  const bars = /* @__PURE__ */ new Map();
  const palettes = /* @__PURE__ */ new Map();
  let open = null;
  const more = el("button", "more");
  more.type = "button";
  more.dataset.pptxPresentMore = "";
  more.setAttribute("aria-expanded", "false");
  more.setAttribute("aria-controls", "pptx-present-more");
  more.append(createLucideIcon(doc, "ellipsis"));
  labelled.push([more, MORE_LABEL_KEY]);
  const panel = el("div", "secondary");
  panel.id = "pptx-present-more";
  panel.setAttribute("part", "more-panel");
  panel.dataset.pptxPresentMorePanel = "";
  const setMoreOpen = (value) => {
    panel.classList.toggle("open", value);
    more.setAttribute("aria-expanded", String(value));
  };
  const syncPalettes = () => {
    for (const [tool, { box }] of palettes) {
      box.hidden = open !== tool;
    }
  };
  const closePalettes = () => {
    open = null;
    syncPalettes();
    setMoreOpen(false);
  };
  const togglePalette = (tool) => {
    open = open === tool ? null : tool;
    syncPalettes();
  };
  const moreOpen = () => more.getAttribute("aria-expanded") === "true";
  more.addEventListener("click", () => {
    const next = !moreOpen();
    closePalettes();
    setMoreOpen(next);
  });
  bar.addEventListener("keydown", (event) => {
    if (event.key !== "Escape" || !moreOpen()) {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    closePalettes();
    more.focus();
  });
  const button = (id, className, icon2, labelKey) => {
    const node = el("button", className);
    node.type = "button";
    node.dataset.pptxPresentControl = id;
    node.append(createLucideIcon(doc, icon2));
    buttons.set(id, node);
    labelled.push([node, labelKey]);
    return node;
  };
  let group = null;
  for (const control of chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_CONTROLS) {
    const icon2 = control.icon;
    const labelKey = control.labelKey ?? "";
    let node;
    if (control.kind === "divider") {
      node = el("div", "divider");
      node.dataset.pptxPresentControl = control.id;
    } else if (control.kind === "counter") {
      node = counter = el("span", "counter");
      node.dataset.pptxPresentControl = control.id;
    } else if (control.kind === "timer") {
      node = el("div", "timer");
      node.dataset.pptxPresentControl = control.id;
      elapsed = el("span");
      node.append(createLucideIcon(doc, icon2), elapsed);
      labelled.push([node, labelKey]);
    } else {
      const id = control.id;
      node = button(id, control.kind === "caret" ? "caret" : id, icon2, labelKey);
      if (id === "previous" || id === "next") {
        node.addEventListener(
          "click",
          () => emit({ id: "move", direction: id === "next" ? 1 : -1 })
        );
      } else if (id === "pen" || id === "highlighter") {
        const tool = id;
        const swatch = el("span", "swatch-bar");
        bars.set(tool, swatch);
        node.append(swatch);
        node.addEventListener("click", () => {
          closePalettes();
          emit({ id: "tool", tool });
        });
        node.addEventListener("contextmenu", (event) => {
          event.preventDefault();
          togglePalette(tool);
        });
      } else if (id === "pen-color" || id === "highlighter-color") {
        const tool = id === "pen-color" ? "pen" : "highlighter";
        node.addEventListener("click", () => togglePalette(tool));
      } else if (id === "laser" || id === "eraser") {
        node.addEventListener("click", () => {
          closePalettes();
          emit({ id: "tool", tool: id });
        });
      } else if (id === "auto-advance") {
        node.addEventListener("click", () => {
          closePalettes();
          emit({ id: "autoAdvance" });
        });
      } else if (id === "blackboard") {
        node.addEventListener("click", () => {
          closePalettes();
          emit({ id: "blackboard" });
        });
      } else if (id === "clear") {
        node.addEventListener("click", () => {
          closePalettes();
          emit({ id: "clear" });
        });
      } else if (id === "presenter-view") {
        node.addEventListener("click", () => emit({ id: "presenterView" }));
      } else if (id === "end") {
        node.addEventListener("click", () => emit({ id: "end" }));
      }
    }
    const parent = chunkYKJD2CKV_cjs.PRESENT_TOOLBAR_COLLAPSIBLE.includes(control.id) ? panel : bar;
    if (parent === panel && !bar.contains(panel)) {
      bar.append(more, panel);
    }
    if (control.id === "pen" || control.id === "highlighter") {
      group = el("div", "group");
      group.append(node);
      parent.append(group);
    } else if ((control.id === "pen-color" || control.id === "highlighter-color") && group) {
      const tool = control.id === "pen-color" ? "pen" : "highlighter";
      const box = el("div", "palette");
      box.hidden = true;
      const swatches = PALETTES[tool].map((color) => {
        const swatch = el("button", "swatch");
        swatch.type = "button";
        swatch.dataset.color = color;
        swatch.style.backgroundColor = color;
        swatch.addEventListener("click", () => {
          closePalettes();
          emit({ id: "color", tool, color });
        });
        return swatch;
      });
      box.append(...swatches);
      palettes.set(tool, { box, swatches });
      group.append(node, box);
      group = null;
    } else {
      parent.append(node);
    }
  }
  const get = (id) => buttons.get(id);
  const renderElapsed = (startTime) => {
    elapsed.textContent = chunkYKJD2CKV_cjs.formatElapsed(startTime ? Math.max(0, Date.now() - startTime) : 0);
  };
  const renderAutoAdvance = (state, t) => {
    const node = get("auto-advance");
    if (!state) {
      node.remove();
      return;
    }
    const label = t(chunkYKJD2CKV_cjs.showAutoAdvanceLabelKey(state));
    node.setAttribute("aria-label", label);
    node.title = label;
    if (node.dataset.state !== state) {
      node.dataset.state = state;
      node.replaceChildren(createLucideIcon(doc, state === "paused" ? "play" : "pause"));
    }
    if (node.parentElement !== panel) {
      panel.querySelector('[data-pptx-present-control="timer"]')?.after(node);
    }
  };
  return {
    bar,
    closePalettes,
    renderElapsed,
    render(state) {
      const t = state.translate ?? identity5;
      for (const [node, key] of labelled) {
        const text = t(key);
        node.setAttribute("aria-label", text);
        node.title = text;
      }
      counter.textContent = chunkYKJD2CKV_cjs.formatSlideCounter(state.current, state.total);
      get("previous").disabled = state.current <= 0;
      get("next").disabled = state.current >= state.total - 1;
      get("clear").disabled = !(state.hasSlideAnnotations ?? state.hasAnnotations);
      const press = (id, on) => get(id).setAttribute("aria-pressed", String(on));
      for (const tool of ["laser", "pen", "highlighter", "eraser"]) {
        press(tool, state.tool === tool);
      }
      press("blackboard", chunkYKJD2CKV_cjs.presentToolbarBlackboardActive(state));
      press("presenter-view", state.presenterViewActive === true);
      renderAutoAdvance(state.autoAdvance, t);
      const presenterView = get("presenter-view");
      if (state.presenterViewVisible !== true) {
        presenterView.remove();
      } else if (!presenterView.isConnected) {
        bar.insertBefore(presenterView, get("end"));
      }
      bars.get("pen").style.backgroundColor = state.penColor;
      bars.get("highlighter").style.backgroundColor = state.highlighterColor;
      for (const [tool, { swatches }] of palettes) {
        const current = tool === "pen" ? state.penColor : state.highlighterColor;
        for (const swatch of swatches) {
          swatch.setAttribute("aria-pressed", String(swatch.dataset.color === current));
          swatch.setAttribute(
            "aria-label",
            t(
              tool === "pen" ? "pptx.presentationToolbar.penColorValue" : "pptx.presentationToolbar.highlighterColorValue",
              { color: swatch.dataset.color ?? "" }
            )
          );
        }
      }
      renderElapsed(state.startTime);
    }
  };
}

// src/pptx/web-components/present-toolbar.ts
function definePptxPresentToolbar(registry) {
  if (registry.get("pptx-ui-present-toolbar")) {
    return;
  }
  class PresentToolbar extends HTMLElement {
    model = {
      current: 0,
      total: 0,
      tool: "none",
      penColor: "#ff0000",
      highlighterColor: "#ffff00",
      hasAnnotations: false,
      blackout: "none",
      startTime: null
    };
    view = createPresentToolbarView(
      this.ownerDocument,
      (intent) => this.dispatchEvent(
        new CustomEvent("present-toolbar-request", {
          detail: intent,
          bubbles: true,
          composed: true
        })
      )
    );
    tick;
    onOutside = (event) => {
      if (!event.composedPath().includes(this.view.bar)) {
        this.view.closePalettes();
      }
    };
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, PRESENT_TOOLBAR_STYLES);
      root.append(this.view.bar);
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    closePalettes() {
      this.view.closePalettes();
    }
    connectedCallback() {
      this.render();
      this.ownerDocument.addEventListener("mousedown", this.onOutside, true);
      const view = this.ownerDocument.defaultView;
      this.tick = view?.setInterval(() => this.view.renderElapsed(this.model.startTime), 1e3);
    }
    disconnectedCallback() {
      this.ownerDocument.removeEventListener("mousedown", this.onOutside, true);
      this.ownerDocument.defaultView?.clearInterval(this.tick);
      this.tick = void 0;
    }
    render() {
      const t = this.model.translate ?? ((key) => key);
      this.dataset.pptxPresentToolbar = "";
      this.setAttribute("role", "toolbar");
      this.setAttribute("aria-label", t("pptx.toolbar.presentationToolbarAria"));
      this.tabIndex = -1;
      this.view.render(this.model);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-present-toolbar", PresentToolbar);
}

// src/pptx/web-components/presenter-console-styles.ts
var PRESENTER_CONSOLE_STYLES = `
:host { display: block; }
:host([hidden]) { display: none !important; }
.strip {
	box-sizing: border-box; display: flex; flex-wrap: wrap; align-items: center; gap: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.stripGap}px;
	padding: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.stripPaddingY}px ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.stripPaddingX}px; border-bottom: 1px solid var(--pptx-border, #33334d);
	background: var(--pptx-card, #1e1e2e); color: var(--pptx-foreground, #e2e8f0); font: 12px/16px var(--pptx-font,var(--office-font,system-ui,sans-serif));
}
svg { flex: none; width: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.controlIconSize}px; height: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.controlIconSize}px; }
button {
	box-sizing: border-box; display: inline-flex; align-items: center; justify-content: center; gap: 8px;
	min-width: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.controlSize}px; height: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.controlSize}px; padding: 0 8px; border: 0; border-radius: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.controlRadius}px;
	background: var(--pptx-muted, #2a2a3d); color: var(--pptx-foreground, #e2e8f0); font: inherit; cursor: pointer;
	touch-action: manipulation; transition: background-color .15s, color .15s;
}
button:hover:not(:disabled):not([aria-pressed="true"]) { background: var(--pptx-accent, #33334d); }
button[aria-pressed="true"] { background: var(--pptx-primary, #6366f1); color: var(--pptx-primary-foreground, #fff); }
button:disabled { opacity: .5; cursor: not-allowed; }
button:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: 1px; }
.divider { flex: none; width: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.dividerWidth}px; height: ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.dividerHeight}px; margin: 0 ${chunkYKJD2CKV_cjs.PRESENTER_LAYOUT_METRICS.dividerMarginX}px; background: var(--pptx-border, #33334d); }
.spacer { flex: 1; }
@media (pointer: coarse) { button { min-width: 44px; height: 44px; } }
@media (forced-colors: active) {
	.strip { border-bottom-color: CanvasText; background: Canvas; color: CanvasText; }
	button { background: ButtonFace; color: ButtonText; border: 1px solid ButtonText; }
	button[aria-pressed="true"] { border: 2px solid Highlight; }
	button:hover:not(:disabled) { forced-color-adjust: none; background: Highlight; color: HighlightText; }
	button:focus-visible { outline-color: Highlight; }
	.divider { background: CanvasText; }
}
`;

// src/pptx/web-components/presenter-console.ts
var identity6 = (key) => key;
function definePptxPresenterConsole(registry) {
  if (registry.get("pptx-ui-presenter-console")) {
    return;
  }
  class PresenterConsole extends HTMLElement {
    model = { active: [], disabled: [] };
    /** The `controls` list the strip holds now; null for the whole inventory. */
    shown = null;
    strip = this.ownerDocument.createElement("div");
    slots = chunkYKJD2CKV_cjs.PRESENTER_CONSOLE_CONTROLS.map((control) => {
      const doc = this.ownerDocument;
      if (control.kind === "divider" || control.kind === "spacer") {
        const node2 = doc.createElement("span");
        node2.className = control.kind;
        node2.dataset.pptxPresenterControl = control.id;
        return { control, node: node2, icons: /* @__PURE__ */ new Map() };
      }
      const node = doc.createElement("button");
      node.type = "button";
      node.dataset.pptxPresenterControl = control.id;
      const icons = /* @__PURE__ */ new Map();
      for (const name of [control.icon, control.activeIcon]) {
        if (name) {
          const icon2 = createLucideIcon(doc, name);
          icons.set(name, icon2);
        }
      }
      if (control.glyph) {
        node.append(control.glyph);
      }
      node.addEventListener(
        "click",
        () => this.dispatchEvent(
          new CustomEvent("presenter-console-request", {
            detail: { id: control.id },
            bubbles: true,
            composed: true
          })
        )
      );
      return { control, node, icons };
    });
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, PRESENTER_CONSOLE_STYLES);
      this.strip.className = "strip";
      this.strip.setAttribute("part", "strip");
      this.strip.append(...this.slots.map((slot) => slot.node));
      root.append(this.strip);
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      this.render();
    }
    render() {
      const s = this.model;
      const t = s.translate ?? identity6;
      this.dataset.pptxPresenterToolbar = "";
      this.dataset.pptxPresenterStrip = "";
      const shown = s.controls ? s.controls.join(" ") : null;
      if (shown !== this.shown) {
        this.shown = shown;
        const ids = s.controls;
        this.strip.replaceChildren(
          ...this.slots.filter((slot) => !ids || ids.includes(slot.control.id)).map((slot) => slot.node)
        );
      }
      for (const { control, node, icons } of this.slots) {
        if (control.kind === "divider" || control.kind === "spacer") {
          continue;
        }
        const button = node;
        const on = s.active.includes(control.id);
        const labelKey = on && control.activeLabelKey ? control.activeLabelKey : control.labelKey;
        const label = labelKey ? t(labelKey) : "";
        button.setAttribute("aria-label", label);
        button.title = label;
        button.disabled = s.disabled.includes(control.id);
        if (control.kind === "toggle") {
          button.setAttribute("aria-pressed", String(on));
        }
        const icon2 = icons.get(
          (on && control.activeIcon ? control.activeIcon : control.icon) ?? ""
        );
        if (icon2 && button.firstElementChild !== icon2) {
          button.replaceChildren(icon2);
        }
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-presenter-console", PresenterConsole);
}

// src/pptx/web-components/registration-contract.ts
var LEGACY_KEY = /* @__PURE__ */ Symbol.for("pptx-viewer.web-control-contract");
function assertWebControlContract(registry, names) {
  for (const name of names) {
    chunkTZF262D7_cjs.assertContract(registry, name);
    const revision = registry.get(name)?.[LEGACY_KEY];
    if (revision !== void 0 && revision !== chunkTZF262D7_cjs.CONTRACT_REVISION) {
      throw new Error(
        `Incompatible ${name} contract (${revision}; expected ${chunkTZF262D7_cjs.CONTRACT_REVISION}). Use matching viewer bindings in this window.`
      );
    }
  }
}
function markWebControlContract(ctor) {
  chunkTZF262D7_cjs.markContract(ctor);
  Object.defineProperty(ctor, LEGACY_KEY, { value: chunkTZF262D7_cjs.CONTRACT_REVISION });
}
function editableAnimation(animations, elementId) {
  const entry = elementId === void 0 ? void 0 : pptx.animationFor(animations, elementId);
  return entry && (entry.motionPath || [entry.entrance, entry.emphasis, entry.exit].some((preset) => preset && preset !== "none")) ? entry : void 0;
}
function importedPaintEffect(slide, elementId, nodeId) {
  return slide.nativeAnimations?.find(
    (item) => item.targetId && item.presetClass && item.presetId !== void 0 && (item.presetClass !== "path" || item.motionPath) && (nodeId === void 0 ? item.targetId === elementId : item.nodeId === nodeId)
  );
}
function canCaptureAnimationPaint(slide, elementId, nodeId) {
  return Boolean(
    nodeId === void 0 && editableAnimation(slide.animations ?? [], elementId) || importedPaintEffect(slide, elementId, nodeId)
  );
}
function captureAnimationPaint(slide, elementId, nodeId) {
  const entry = (nodeId === void 0 ? editableAnimation(slide.animations ?? [], elementId) : void 0) ?? importedPaintEntry(slide, importedPaintEffect(slide, elementId, nodeId));
  if (!entry) {
    return void 0;
  }
  const { elementId: sourceElementId, ...effect } = entry;
  delete effect.order;
  delete effect.orderFromTimeline;
  delete effect.triggerShapeId;
  delete effect.triggerBookmark;
  delete effect.buildTemplates;
  delete effect.nativeAfterAnimation;
  delete effect.nativeAfterAnimationColor;
  if (entry.trigger && ["onShapeClick", "onMediaBookmark", "onHover"].includes(entry.trigger)) {
    effect.trigger = pptx.DEFAULT_ANIMATION_TRIGGER;
  }
  return { source: { slideId: slide.id, elementId: sourceElementId }, effect };
}
function importedPaintEntry(slide, effect) {
  const { targetId, presetClass, presetId } = effect ?? {};
  if (!effect || !targetId || !presetClass || presetId === void 0) return void 0;
  const slot = { entr: "entrance", emph: "emphasis", exit: "exit", path: "motionPath" }[presetClass];
  const token = pptx.ooxmlToPresetName({ presetClass, presetId }) ?? `${presetClass}.${presetId}`;
  const value = presetClass === "path" ? effect.motionPath : token;
  if (!value) return void 0;
  return {
    elementId: targetId,
    [slot]: value,
    nativePaintTemplate: effect.nodeId === void 0 || !slide.rawTiming ? void 0 : pptx.captureNativeAnimationTemplate(slide.rawTiming, effect.nodeId),
    durationMs: effect.durationMs,
    delayMs: effect.delayMs,
    trigger: effect.interactiveSequence ? effect.trigger : effect.startMode ?? effect.trigger,
    direction: chunkILK3L4ZV_cjs.directionForAnimationSubtype(token, effect.presetSubtype),
    soundRId: effect.soundRId,
    soundPath: effect.soundPath,
    soundName: effect.soundName,
    stopSound: effect.stopSound
  };
}
function applyAnimationPaint(paint, slide, elementId) {
  const sameSlide = paint.source.slideId === slide.id;
  if (sameSlide && paint.source.elementId === elementId) {
    return void 0;
  }
  const animations = slide.animations ?? [];
  const existing = pptx.animationFor(animations, elementId);
  const order = existing ? existing.order : Math.max(
    -1,
    ...animations.map((entry) => entry.order ?? 0),
    ...(slide.animationTimelineAnchors ?? []).map((anchor) => anchor.order)
  ) + 1;
  const effect = { ...paint.effect };
  if (!sameSlide && effect.soundRId) {
    delete effect.soundRId;
    if (!effect.soundPath) delete effect.soundName;
  }
  const next = { ...effect, elementId, order };
  return existing ? animations.map((entry) => entry === existing ? next : entry) : [...animations, next];
}

// src/pptx/render/controller/animation-painter-controller.ts
function createAnimationPainterController() {
  const off = { mode: "off" };
  const store = chunk3RIGT7H6_cjs.createControllerStore(off);
  const cancel = () => store.set(off);
  return {
    getSnapshot: store.getSnapshot,
    subscribe: store.subscribe,
    cancel,
    arm(editing, mode) {
      const current = store.getSnapshot();
      if (current.mode !== "off") {
        if (mode === "locked" && current.mode === "once") {
          store.set({ mode, paint: current.paint });
        }
        return;
      }
      if (editing?.commit && editing.slide) {
        const paint = captureAnimationPaint(
          editing.slide,
          editing.elementId,
          editing.nativeEffectId
        );
        if (paint) {
          store.set({ mode, paint });
        }
      }
    },
    apply(editing, elementId) {
      const current = store.getSnapshot();
      if (current.mode === "off" || !editing?.commit || !editing.slide) {
        return;
      }
      const next = applyAnimationPaint(current.paint, editing.slide, elementId);
      if (next) {
        if (current.mode === "once") {
          cancel();
        }
        editing.commit(next);
      }
    }
  };
}
var RIBBON_ANIMATION_START_MODES = ["onClick", "withPrevious", "afterPrevious"];
function isRibbonAnimationStart(value) {
  return RIBBON_ANIMATION_START_MODES.some((mode) => mode === value);
}
function nativeRibbonTimingTarget(editing) {
  const slide = editing?.slide;
  if (!editing || !slide?.rawTiming) return void 0;
  return slide.nativeAnimations?.find(
    (effect) => effect.nodeId !== void 0 && effect.targetId && effect.presetClass && (editing.nativeEffectId !== void 0 ? effect.nodeId === editing.nativeEffectId : effect.targetId === editing.elementId)
  );
}
function ribbonAnimationTiming(editing) {
  const animations = editing?.slide?.animations ?? [];
  const anchors = editing?.slide?.animationTimelineAnchors ?? [];
  const entry = editableAnimation(animations, editing?.elementId);
  if (!editing?.commit) {
    return void 0;
  }
  const native = !entry || editing.nativeEffectId !== void 0 ? nativeRibbonTimingTarget(editing) : void 0;
  if (editing.nativeEffectId !== void 0 && !native) return void 0;
  if (native?.nodeId !== void 0 && editing.slide?.rawTiming && editing.slide.nativeAnimations) {
    const availability = pptx.nativeAnimationStartAvailability(
      editing.slide.rawTiming,
      editing.slide.nativeAnimations,
      native.nodeId
    );
    const start2 = (native.interactiveSequence ? native.trigger : native.startMode ?? native.trigger) ?? pptx.DEFAULT_ANIMATION_TRIGGER;
    return {
      start: start2 === "afterDelay" ? "afterPrevious" : start2,
      durationMs: native.durationMs ?? pptx.DEFAULT_ANIMATION_DURATION_MS,
      delayMs: native.delayMs ?? 0,
      earlier: false,
      later: false,
      startOptions: availability.options,
      startRefusal: availability.refusal
    };
  }
  if (!entry) return void 0;
  const rows = chunkYKJD2CKV_cjs.buildAnimationTimelineRows(animations, anchors);
  const index = rows.findIndex((row) => row.kind === "editor" && row.elementId === entry.elementId);
  const start = entry.trigger ?? pptx.DEFAULT_ANIMATION_TRIGGER;
  return {
    start: start === "afterDelay" ? "afterPrevious" : start,
    durationMs: entry.durationMs ?? pptx.DEFAULT_ANIMATION_DURATION_MS,
    delayMs: entry.delayMs ?? 0,
    earlier: index > 0,
    later: index >= 0 && index + 1 < rows.length,
    startOptions: RIBBON_ANIMATION_START_MODES,
    startRefusal: void 0
  };
}
function editRibbonAnimationTiming(editing, edit) {
  if (editing?.nativeEffectId !== void 0 && !nativeRibbonTimingTarget(editing)) return "stale";
  const timing = ribbonAnimationTiming(editing);
  const slide = editing?.slide;
  const animations = slide?.animations ?? [];
  const elementId = editing?.elementId;
  const commit = editing?.commit;
  if (!timing || !commit) {
    return;
  }
  const native = editing?.nativeEffectId !== void 0 || !editableAnimation(animations, elementId) ? nativeRibbonTimingTarget(editing) : void 0;
  if (native?.nodeId !== void 0 && slide?.rawTiming && slide.nativeAnimations && edit.field !== "move") {
    const patch = pptx.editNativeEffectTiming(
      slide.rawTiming,
      slide.nativeAnimations,
      native.nodeId,
      edit
    );
    if (patch) commit([...animations], patch);
    return;
  }
  if (!elementId) return;
  switch (edit.field) {
    case "direction":
      commit(chunkILK3L4ZV_cjs.setDirection(animations, elementId, edit.value));
      break;
    case "start":
      if (isRibbonAnimationStart(edit.value) && timing.start !== edit.value) {
        commit(chunkILK3L4ZV_cjs.setTrigger(animations, elementId, edit.value));
      }
      break;
    case "duration":
    case "delay": {
      if (!Number.isFinite(edit.value)) {
        break;
      }
      const setter = edit.field === "duration" ? chunkILK3L4ZV_cjs.setDuration : chunkILK3L4ZV_cjs.setDelay;
      const field = edit.field === "duration" ? "durationMs" : "delayMs";
      const updated = setter(animations, elementId, Math.round(edit.value));
      if (editableAnimation(updated, elementId)?.[field] !== timing[field]) {
        commit(updated);
      }
      break;
    }
    case "move":
      if (edit.value === -1 && timing.earlier || edit.value === 1 && timing.later) {
        commit(
          chunkYKJD2CKV_cjs.moveAnimationTimelineRowBy(
            animations,
            editing.slide?.animationTimelineAnchors ?? [],
            elementId,
            edit.value
          )
        );
      }
      break;
  }
}
function shapeLabels(elements, labels = /* @__PURE__ */ new Map()) {
  for (const element of elements) {
    const text = pptx.hasTextProperties(element) ? element.text?.trim() : void 0;
    labels.set(element.id, element.name?.trim() || text || element.type);
    if (element.type === "group") shapeLabels(element.children, labels);
  }
  return labels;
}
function buildNativeRows(context) {
  const slide = context.editing?.slide;
  if (!slide?.rawTiming) return [];
  const orders = pptx.nativeAnimationClickOrders(slide.rawTiming);
  const anchors = new Set(slide.animationTimelineAnchors?.map((anchor) => anchor.order));
  const labels = shapeLabels(slide.elements ?? []);
  return pptx.groupParagraphBuildSteps(slide.nativeAnimations ?? []).flatMap(({ first: effect }) => {
    const { nodeId, targetId, presetClass, presetId } = effect;
    if (nodeId === void 0 || !targetId || !presetClass || !orders.has(nodeId)) return [];
    const order = orders.get(nodeId);
    const token = `${presetClass}.${presetId}`;
    const preset = pptx.getAnimationPresetInfo(token);
    const effectLabel = chunkJX53WK77_cjs.animationsLabel(
      context,
      chunkUSBRSEJK_cjs.animationCatalogPresetLabelKey(token),
      preset?.label ?? chunkJX53WK77_cjs.animationsLabel(context, "pptx.animation.nativeEffect", "PowerPoint effect")
    );
    return [
      {
        nodeId,
        clickOrder: order !== void 0 && anchors.has(order) ? order : void 0,
        label: `${labels.get(targetId) ?? targetId} \xB7 ${effectLabel}`
      }
    ];
  });
}
function createAnimationPaneController() {
  const store = chunk3RIGT7H6_cjs.createControllerStore({ rows: [] });
  return {
    getSnapshot: store.getSnapshot,
    subscribe: store.subscribe,
    sync(context) {
      const previous = store.getSnapshot();
      const nativeAnimations = context.editing?.slide?.nativeAnimations;
      const sameEffects = previous.nativeAnimations === nativeAnimations;
      if (previous.context === context && sameEffects) return;
      const nodeId = context.paneOpen && sameEffects && context.editing?.slide?.id === previous.context?.editing?.slide?.id && context.editing?.elementId === previous.context?.editing?.elementId ? previous.nodeId : void 0;
      const rows = sameEffects && previous.context?.editing?.slide === context.editing?.slide && previous.context?.translate === context.translate ? previous.rows : buildNativeRows(context);
      store.set({ nodeId, context, nativeAnimations, rows });
    },
    select(nodeId) {
      const previous = store.getSnapshot();
      if (nodeId === previous.nodeId) return;
      if (nodeId !== void 0 && !previous.rows.some((row) => row.nodeId === nodeId)) return;
      store.set({ ...previous, nodeId });
    }
  };
}

// src/pptx/web-components/animation-painter-input.ts
var ANIMATION_PAINTER_SCOPE = "[data-pptx-theme-root]";
function connectAnimationPainterInput(root, actions) {
  let press;
  const view = root.ownerDocument.defaultView;
  const targetId = (target) => {
    const viewport = target instanceof Element ? target.closest("[data-pptx-viewport]") : null;
    return viewport?.closest(ANIMATION_PAINTER_SCOPE) === root ? chunkP27CIE4O_cjs.resolveTopLevelElementId(target, viewport) : null;
  };
  const onDown = (event) => {
    if (!event.isPrimary || event.button !== 0) {
      return;
    }
    const elementId = actions.isArmed() ? targetId(event.target) : null;
    press = elementId ? { pointerId: event.pointerId, elementId, x: event.clientX, y: event.clientY } : void 0;
  };
  const clearPressOnMove = (event) => {
    if (press?.pointerId === event.pointerId && (Math.abs(event.clientX - press.x) > chunkYKJD2CKV_cjs.DRAG_DEAD_ZONE_PX || Math.abs(event.clientY - press.y) > chunkYKJD2CKV_cjs.DRAG_DEAD_ZONE_PX)) {
      press = void 0;
    }
  };
  const onUp = (event) => {
    clearPressOnMove(event);
    if (press?.pointerId === event.pointerId) {
      const { elementId } = press;
      press = void 0;
      if (actions.isArmed()) {
        actions.apply(elementId);
      }
    }
  };
  const onCancel = (event) => {
    if (press?.pointerId === event.pointerId) {
      press = void 0;
    }
  };
  const onClick = (event) => {
    if (event.detail === 0 && actions.isArmed()) {
      const elementId = targetId(event.target);
      if (elementId) {
        actions.apply(elementId);
      }
    }
  };
  const onEscape = (event) => {
    if (event.key === "Escape" && actions.isArmed()) {
      event.preventDefault();
      event.stopPropagation();
      press = void 0;
      actions.cancel();
    }
  };
  root.addEventListener("pointerdown", onDown, true);
  view?.addEventListener("pointermove", clearPressOnMove, true);
  view?.addEventListener("pointerup", onUp, true);
  view?.addEventListener("pointercancel", onCancel, true);
  root.addEventListener("click", onClick, true);
  root.addEventListener("keydown", onEscape, true);
  return () => {
    root.removeEventListener("pointerdown", onDown, true);
    view?.removeEventListener("pointermove", clearPressOnMove, true);
    view?.removeEventListener("pointerup", onUp, true);
    view?.removeEventListener("pointercancel", onCancel, true);
    root.removeEventListener("click", onClick, true);
    root.removeEventListener("keydown", onEscape, true);
  };
}

// src/pptx/web-components/animation-pane-scope.ts
var controllers = /* @__PURE__ */ new WeakMap();
function animationPaneFor(element) {
  const root = element.closest(ANIMATION_PAINTER_SCOPE);
  if (!root) return void 0;
  let controller = controllers.get(root);
  if (!controller) {
    controller = createAnimationPaneController();
    controllers.set(root, controller);
  }
  return controller;
}

// src/pptx/web-components/ribbon-scoped-styles.ts
function attachScopedRibbonStyles(doc, id, tag, css) {
  if (doc.getElementById(id)) {
    return;
  }
  const style = doc.createElement("style");
  style.id = id;
  style.textContent = css.replace(/([^{}]+)\{/gu, (rule, selectors) => {
    if (selectors.trim().startsWith("@")) {
      return rule;
    }
    return `${selectors.split(",").map((selector) => {
      const trimmed = selector.trim();
      return trimmed.startsWith(":host") ? trimmed.replace(":host", tag) : `${tag} ${trimmed}`;
    }).join(",")} {`;
  });
  doc.head.append(style);
}

// src/pptx/web-components/ribbon-strip-gallery.ts
var TILE = "button:not(:disabled)";
function attachStripGalleryExpander(gallery, strip, more) {
  const doc = gallery.ownerDocument;
  let open = false;
  more.setAttribute("aria-haspopup", "true");
  more.setAttribute("aria-expanded", "false");
  const tiles = () => [...strip.querySelectorAll(TILE)];
  const place = () => {
    const box = gallery.getBoundingClientRect();
    strip.style.width = `${Math.round(box.width)}px`;
    chunkJRDBDVHA_cjs.placePopupAt(strip, { left: box.left, top: box.top, bottom: box.top }, { gap: 0 });
  };
  const outside = (event) => {
    if (!event.composedPath().includes(gallery)) close(false);
  };
  const onResize = () => close(false);
  const listen = (on) => {
    const method = on ? "addEventListener" : "removeEventListener";
    doc[method]("pointerdown", outside, true);
    doc.defaultView?.[method]("resize", onResize);
  };
  function close(focusMore = false) {
    if (!open) return;
    open = false;
    delete gallery.dataset["expanded"];
    gallery.style.removeProperty("width");
    for (const name of ["width", "left", "top", "max-height", "overflow-y"]) {
      strip.style.removeProperty(name);
    }
    delete strip.dataset["popupCapped"];
    more.setAttribute("aria-expanded", "false");
    listen(false);
    if (focusMore) more.focus();
  }
  const show = () => {
    if (open) return;
    open = true;
    gallery.style.width = `${Math.round(gallery.getBoundingClientRect().width)}px`;
    gallery.dataset["expanded"] = "";
    more.setAttribute("aria-expanded", "true");
    strip.scrollLeft = 0;
    place();
    listen(true);
    const list = tiles();
    (list.find((tile) => tile.getAttribute("aria-pressed") === "true") ?? list[0])?.focus({
      preventScroll: true
    });
  };
  more.addEventListener("click", () => open ? close(true) : show());
  strip.addEventListener("keydown", (event) => {
    if (!open) return;
    const list = tiles();
    const from = list.indexOf(event.target);
    const move = (index) => {
      event.preventDefault();
      list[(index + list.length) % list.length]?.focus();
    };
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      close(true);
    } else if (event.key === "Tab") {
      close(false);
    } else if (event.key === "ArrowRight" || event.key === "ArrowDown") {
      move(from + 1);
    } else if (event.key === "ArrowLeft" || event.key === "ArrowUp") {
      move(from < 0 ? -1 : from - 1);
    } else if (event.key === "Home") {
      move(0);
    } else if (event.key === "End") {
      move(-1);
    }
  });
  strip.addEventListener("click", (event) => {
    if (open && event.target?.closest?.(TILE)) close(true);
  });
  return {
    get isOpen() {
      return open;
    },
    close
  };
}
var STRIP_GALLERY_EXPANDED_CSS = `
.gallery[data-expanded] .strip { position:fixed; z-index:1300; box-sizing:border-box; flex-wrap:wrap; align-content:flex-start; overflow-x:hidden; overflow-y:auto; padding:4px; border:1px solid var(--pptx-border,#374151); border-radius:4px; background:var(--pptx-popover,var(--pptx-card,#1f1f2e)); color:var(--pptx-popover-foreground,var(--pptx-foreground,#f8fafc)); box-shadow:0 8px 24px #0005; scroll-snap-type:none; }
.gallery[data-expanded] .more { background:var(--pptx-accent,#33334d); }
@media (forced-colors: active) { .gallery[data-expanded] .strip { border-color:ButtonText; } }
`;

// src/pptx/web-components/ribbon-animations-styles.ts
var ANIMATIONS_EXPANDED_CSS = `
.gallery[data-expanded] .strip { flex-direction:column; flex-wrap:nowrap; }
.gallery[data-expanded] .column { flex-wrap:wrap; margin:0; padding:0; border:0; }
.gallery[data-expanded] .column + .column { margin-top:4px; padding-top:4px; border-top:1px solid color-mix(in srgb,var(--pptx-border,#374151) 70%,transparent); }
.gallery[data-expanded] .column::before { content:attr(aria-label); flex-basis:100%; padding:2px 4px 4px; font-size:11px; font-weight:600; }
`;
var RIBBON_ANIMATIONS_STYLES = `
:host { display:inline-flex; align-items:stretch; flex:none; color:var(--pptx-foreground,#f8fafc); font:inherit; }
.stack { display:flex; flex-direction:column; justify-content:flex-start; gap:2px; }
.gallery { display:flex; align-items:stretch; box-sizing:border-box; height:62px; border:1px solid color-mix(in srgb,var(--pptx-border,#374151) 70%,transparent); border-radius:3px; background:color-mix(in srgb,var(--pptx-muted,#2a2a3d) 30%,transparent); }
/* Whole tiles only: eight 54px effects, the rest behind More. */
.strip { display:flex; flex:none; width:min(calc(54px * 8), var(--office-ribbon-strip-max, 100vw)); min-width:0; overflow-x:auto; scrollbar-width:none; scroll-snap-type:x proximity; }
.strip::-webkit-scrollbar { display:none; }
.column { display:flex; flex:none; }
.column + .column { margin-inline-start:4px; padding-inline-start:4px; border-inline-start:1px solid color-mix(in srgb,var(--pptx-border,#374151) 70%,transparent); }
.preset { display:inline-flex; flex-direction:column; align-items:center; justify-content:flex-start; gap:3px; box-sizing:border-box; flex:none; width:54px; height:58px; padding:4px 1px 0; border:1px solid transparent; border-radius:2px; background:transparent; color:var(--pptx-foreground,#f8fafc); font:inherit; font-size:10px; line-height:12px; text-align:center; cursor:pointer; scroll-snap-align:start; }
.preset .name { max-width:100%; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.tile-icon { width:26px; height:26px; flex:none; fill:none; stroke:currentColor; stroke-width:1.4; stroke-linecap:round; stroke-linejoin:round; forced-color-adjust:none; }
.preset[data-tone=entrance] .tile-icon { color:#10b981; fill:color-mix(in srgb,#10b981 25%,transparent); }
.preset[data-tone=emphasis] .tile-icon { color:#f59e0b; fill:color-mix(in srgb,#f59e0b 25%,transparent); }
.preset[data-tone=exit] .tile-icon { color:#ef4444; fill:color-mix(in srgb,#ef4444 25%,transparent); }
.preset[data-tone=path] .tile-icon { color:#0ea5e9; fill:none; }
.preset:hover:not(:disabled) { border-color:var(--pptx-border,#374151); background:var(--pptx-accent,#33334d); }
.preset:disabled { opacity:.35; cursor:default; }
.preset:focus-visible,.more:focus-visible,input:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); outline-offset:-2px; }
.more { flex:none; width:16px; padding:0; border:0; border-inline-start:1px solid color-mix(in srgb,var(--pptx-border,#374151) 70%,transparent); background:transparent; color:inherit; cursor:pointer; }
.more:hover { background:var(--pptx-accent,#33334d); }
.more-icon { width:12px; height:12px; fill:none; stroke:currentColor; stroke-width:1.6; stroke-linecap:round; stroke-linejoin:round; transform:rotate(-90deg); }
.timing { display:grid; grid-template-columns:auto 102px auto; align-items:center; column-gap:6px; font-size:10px; }
.timing-direction { grid-column:1 / 3; grid-row:4; }
.timing-direction[hidden] { display:none; }
.timing-reorder { grid-column:3; grid-row:1 / span 3; align-self:start; }
.timing-reorder button { border:1px solid transparent; border-radius:2px; background:transparent; color:inherit; font:inherit; text-align:start; padding:4px; cursor:pointer; white-space:nowrap; }
.timing-reorder button:hover:not(:disabled) { border-color:var(--pptx-border,#374151); background:var(--pptx-accent,#33334d); }
.timing-reorder button:disabled { opacity:.4; cursor:default; }
pptx-ui-select { min-width:0; font-size:10px; }
input { box-sizing:border-box; height:24px; min-width:0; padding:0 4px; border:1px solid var(--pptx-border,#374151); border-radius:2px; background:var(--pptx-muted,#2a2a3d); color:inherit; font:inherit; font-size:10px; }
input:disabled { opacity:.4; }
input[type=number]::-webkit-inner-spin-button { opacity:1; }
.gallery { max-width:430px; }
[data-ribbon-control="animations.motionPath.gallery"] { max-width:240px; }
@media (pointer:coarse),(max-width:900px) {
	input { min-height:44px; }
}
@media (forced-colors:active) {
	.gallery,input { border-color:ButtonText; }
	.preset { border-color:ButtonText; }
}
`;
function attachRibbonAnimationsStyles(doc) {
  attachScopedRibbonStyles(
    doc,
    "pptx-ui-animations-styles",
    "pptx-ui-ribbon-animations",
    RIBBON_ANIMATIONS_STYLES + STRIP_GALLERY_EXPANDED_CSS + ANIMATIONS_EXPANDED_CSS
  );
}

// src/pptx/web-components/ribbon-animations-gallery-view.ts
var SVG_NS4 = "http://www.w3.org/2000/svg";
var CHEVRON_PATH = "M5 7.5 10 12.5 15 7.5";
function icon(doc, d, className) {
  const svg = doc.createElementNS(SVG_NS4, "svg");
  svg.setAttribute("viewBox", "0 0 20 20");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("class", className);
  const path = doc.createElementNS(SVG_NS4, "path");
  path.setAttribute("d", d);
  svg.append(path);
  return svg;
}
function createAnimationsGalleryView(doc, controlId, aria, columns, pick) {
  const root = doc.createElement("div");
  root.className = "gallery";
  root.dataset.ribbonControl = controlId;
  root.setAttribute("role", "group");
  const strip = doc.createElement("div");
  strip.className = "strip";
  const columnEls = [];
  const buttons = [];
  columns.forEach((column) => {
    const el = doc.createElement("div");
    el.className = "column";
    el.setAttribute("role", "group");
    columnEls.push(el);
    for (const item of column.items) {
      const button = doc.createElement("button");
      button.type = "button";
      button.className = "preset";
      button.dataset.pptxCompact = "";
      button.dataset.tone = column.tone;
      button.dataset.animationPreset = item.value;
      const name = doc.createElement("span");
      name.className = "name";
      button.append(
        icon(
          doc,
          column.tone === "path" ? chunkYKJD2CKV_cjs.RIBBON_ANIMATION_ICON_PATHS.moveRight : chunkYKJD2CKV_cjs.RIBBON_ANIMATION_ICON_PATHS.star,
          "tile-icon"
        ),
        name
      );
      button.addEventListener("click", () => pick(column.key, item.value));
      button.addEventListener("keydown", (event) => {
        if (event.key === " " || event.key === "Enter") {
          event.stopPropagation();
        }
      });
      el.append(button);
      buttons.push({ el: button, item });
    }
    strip.append(el);
  });
  const more = doc.createElement("button");
  more.type = "button";
  more.className = "more";
  more.dataset.pptxCompact = "";
  more.append(icon(doc, CHEVRON_PATH, "more-icon"));
  root.append(strip, more);
  attachStripGalleryExpander(root, strip, more);
  const sync = (state) => {
    root.setAttribute("aria-label", chunkJX53WK77_cjs.animationsLabel(state, aria[0], aria[1]));
    const moreLabel = chunkJX53WK77_cjs.animationsLabel(state, "pptx.animations.moreEffects", "More Effects");
    more.setAttribute("aria-label", moreLabel);
    more.title = moreLabel;
    columns.forEach((column, index) => {
      columnEls[index].setAttribute(
        "aria-label",
        chunkJX53WK77_cjs.animationsLabel(state, column.labelKey, column.fallback)
      );
    });
    const gated = chunkJX53WK77_cjs.animationsGated(state);
    for (const { el, item } of buttons) {
      const label = chunkJX53WK77_cjs.animationsLabel(state, item.labelKey, item.fallback);
      el.querySelector(".name").textContent = label;
      el.title = label;
      el.disabled = gated;
    }
  };
  return { el: root, sync };
}

// src/pptx/web-components/ribbon-animations-timing-view.ts
var START_REFUSAL_TEXT = {
  eventTiming: [
    "pptx.animations.startRefusedEvent",
    "This effect starts on a trigger, so it has no click group to join or leave."
  ],
  nestedTiming: [
    "pptx.animations.startRefusedNested",
    "This effect sits in nested timing containers that cannot be regrouped without loss."
  ],
  conditionTiming: [
    "pptx.animations.startRefusedCondition",
    "This effect or its group starts on a condition other than a delay, so it cannot be regrouped."
  ],
  unmeasuredTiming: [
    "pptx.animations.startRefusedUnmeasured",
    "The previous effect repeats until a condition, so After Previous has no measurable start."
  ]
};
function startRefusalText(text, refusal) {
  if (!refusal)
    return text(
      "pptx.animations.startUnsupported",
      "This effect uses imported triggers or shared timing that limit Start changes."
    );
  const [key, fallback] = START_REFUSAL_TEXT[refusal];
  return text(key, fallback);
}
var START_LABELS = {
  onClick: ["pptx.animations.onClick", "On Click"],
  withPrevious: ["pptx.animations.withPrevious", "With Previous"],
  afterPrevious: ["pptx.animations.afterPrevious", "After Previous"]
};
var instance = 0;
function createAnimationsTimingView(doc, request) {
  const el = doc.createElement("div");
  el.className = "timing";
  instance += 1;
  const direction = doc.createElement("pptx-ui-select");
  direction.addEventListener("change", () => {
    const value = Object.keys(chunkILK3L4ZV_cjs.ANIMATION_DIRECTION_LABEL_KEYS).find(
      (key) => key === direction.value
    );
    if (value && value in chunkILK3L4ZV_cjs.ANIMATION_DIRECTION_LABEL_KEYS) {
      request({ field: "direction", value });
    }
  });
  direction.className = "timing-direction";
  const label = doc.createElement("label");
  const startField = doc.createElement("div");
  const start = doc.createElement("pptx-ui-select");
  start.id = `pptx-animations-start-${instance}`;
  start.dataset.ribbonControl = "animations.timing.start";
  label.htmlFor = start.id;
  start.addEventListener("change", () => {
    if (!start.disabled && isRibbonAnimationStart(start.value)) {
      request({ field: "start", value: start.value });
    }
  });
  startField.style.display = "contents";
  startField.append(label, start);
  el.append(startField);
  const field = (name, min) => {
    const input = doc.createElement("input");
    const caption2 = doc.createElement("label");
    let modelValue = "";
    let modelElementId;
    let modelSlideId;
    let modelNativeEffectId;
    input.id = `pptx-animations-${name}-${instance}`;
    caption2.htmlFor = input.id;
    input.type = "number";
    input.min = min;
    input.max = "10";
    input.step = "0.001";
    input.dataset.ribbonControl = `animations.timing.${name}`;
    input.addEventListener("change", () => {
      if (!input.disabled) {
        request({ field: name, value: input.valueAsNumber * 1e3 });
        input.value = modelValue;
      }
    });
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.stopPropagation();
        input.blur();
      }
    });
    el.append(caption2, input);
    return {
      caption: caption2,
      sync(value, enabled, elementId, slideId, nativeEffectId) {
        input.disabled = !enabled;
        if (value !== modelValue || elementId !== modelElementId || slideId !== modelSlideId || nativeEffectId !== modelNativeEffectId) {
          modelValue = value;
          modelElementId = elementId;
          modelSlideId = slideId;
          modelNativeEffectId = nativeEffectId;
          input.value = value;
        }
      }
    };
  };
  const duration = field("duration", "0.1");
  const delay = field("delay", "0");
  const reorder = doc.createElement("div");
  reorder.className = "timing-reorder stack";
  reorder.dataset.ribbonControl = "animations.timing.reorder";
  const move = (value) => {
    const button = doc.createElement("button");
    button.type = "button";
    button.addEventListener("click", () => request({ field: "move", value }));
    reorder.append(button);
    return button;
  };
  const earlier = move(-1);
  const later = move(1);
  el.append(reorder, direction);
  const sync = (state) => {
    const text = (key, fallback) => chunkJX53WK77_cjs.animationsLabel(state, key, fallback);
    const timing = state.editable ? ribbonAnimationTiming(state.editing) : void 0;
    const editing = state.editing;
    const selected = editing?.nativeEffectId !== void 0 ? nativeRibbonTimingTarget(editing) : void 0;
    const token = selected ? `${selected.presetClass}.${selected.presetId}` : "";
    const dirs = chunkILK3L4ZV_cjs.directionValuesForPreset(token);
    direction.hidden = dirs.length === 0;
    direction.disabled = !state.editable || !editing?.commit;
    direction.setAttribute("aria-label", text("pptx.animation.direction", "Direction"));
    if (dirs.length > 0) {
      const opts = dirs.map((value) => ({
        value,
        label: text(chunkILK3L4ZV_cjs.ANIMATION_DIRECTION_LABEL_KEYS[value], value)
      }));
      if (direction.options.length !== opts.length || opts.some(
        ({ value, label: label2 }, i) => direction.options[i]?.value !== value || direction.options[i]?.textContent !== label2
      )) {
        direction.replaceChildren(...opts.map(({ value, label: label2 }) => new Option(label2, value)));
      }
      direction.value = chunkILK3L4ZV_cjs.directionForAnimationSubtype(token, selected?.presetSubtype) ?? dirs[0] ?? "";
    }
    const mode = timing?.start ?? "onClick";
    const values = isRibbonAnimationStart(mode) ? RIBBON_ANIMATION_START_MODES : [mode, ...RIBBON_ANIMATION_START_MODES];
    const options = values.map((value) => {
      const option = doc.createElement("option");
      option.value = value;
      option.disabled = value !== mode && !timing?.startOptions.some((option2) => option2 === value);
      const [key, fallback] = isRibbonAnimationStart(value) ? START_LABELS[value] : [`pptx.animation.trigger.${value}`, value];
      option.textContent = text(key, fallback);
      return option;
    });
    if (start.options.length !== options.length || options.some((option, index) => !option.isEqualNode(start.options[index]))) {
      start.replaceChildren(...options);
      start.value = mode;
    } else if (start.value !== mode) {
      start.value = mode;
    }
    start.disabled = !timing?.startOptions.length;
    const reason = timing && RIBBON_ANIMATION_START_MODES.some(
      (value) => value !== mode && !timing.startOptions.some((option) => option === value)
    ) ? startRefusalText(text, timing.startRefusal) : "";
    if (reason) start.setAttribute("aria-description", reason);
    else start.removeAttribute("aria-description");
    startField.title = reason;
    start.title = reason;
    label.textContent = text("pptx.animations.start", "Start");
    start.setAttribute("aria-label", label.textContent);
    duration.caption.textContent = text("pptx.animations.duration", "Duration");
    delay.caption.textContent = text("pptx.animations.delay", "Delay");
    const { elementId, slide, nativeEffectId } = state.editing ?? {};
    duration.sync(
      timing ? String(timing.durationMs / 1e3) : "0.5",
      Boolean(timing),
      elementId,
      slide?.id,
      nativeEffectId
    );
    delay.sync(
      timing ? String(timing.delayMs / 1e3) : "0",
      Boolean(timing),
      elementId,
      slide?.id,
      nativeEffectId
    );
    earlier.textContent = text("pptx.animations.moveEarlier", "Move earlier");
    later.textContent = text("pptx.animations.moveLater", "Move later");
    earlier.disabled = !timing?.earlier;
    later.disabled = !timing?.later;
  };
  return { el, sync };
}

// src/pptx/web-components/ribbon-animations-view.ts
var spec = (value) => value;
var humanize = (id) => id.replace(/([a-z\d])([A-Z])/gu, "$1 $2").replace(/^./u, (c) => c.toUpperCase());
var PREVIEW = spec({
  id: "animations.preview.preview",
  icon: "play",
  command: "preview",
  label: ["pptx.animations.preview", "Preview"],
  title: ["pptx.animations.previewTooltip", "Preview animation on selected element"]
});
var EXIT = spec({
  id: "animations.advancedAnimation.addAnimation",
  icon: "star",
  add: { group: "exit", preset: "fadeOut" },
  caret: true,
  label: ["pptx.animations.exitEffects", "Exit Effects"]
});
var PATH = spec({
  icon: "moveRight",
  // One-click default path (Lines: Right), not an entrance preset.
  add: { group: "motionPath", preset: chunkJX53WK77_cjs.DEFAULT_MOTION_PATH_PRESET_ID },
  label: ["pptx.animations.pathAnimation", "Path Animation"]
});
var OPTIONS = spec({
  id: "animations.animation.effectOptions",
  icon: "sparkles",
  command: "effectOptions",
  caret: true,
  label: ["pptx.animations.effectOptions", "Effect Options"]
});
var PANE = spec({
  id: "animations.advancedAnimation.animationPane",
  icon: "panelRight",
  command: "animationPane",
  compact: true,
  ungated: true,
  label: ["pptx.animations.animationPanel", "Animation Panel"],
  title: ["pptx.animations.openPanelTooltip", "Open Animation Panel in Inspector"]
});
var TRIGGER = spec({
  id: "animations.advancedAnimation.trigger",
  icon: "pointerClick",
  command: "trigger",
  compact: true,
  caret: true,
  label: ["pptx.animations.trigger", "Trigger"]
});
var PAINTER = spec({
  id: "animations.advancedAnimation.animationPainter",
  icon: "paintbrush",
  compact: true,
  painter: true,
  label: ["pptx.animations.painter", "Animation Painter"]
});
var REMOVE = spec({
  id: "animations.advancedAnimation.remove",
  icon: "trash",
  command: "remove",
  label: ["pptx.animations.remove", "Remove"],
  title: ["pptx.animations.removeTooltip", "Remove animation from selected element"]
});
var PRESET_COLUMNS = chunkJX53WK77_cjs.ANIMATION_RIBBON_CATEGORIES.map((category) => ({
  key: category.group,
  labelKey: category.labelKey,
  fallback: category.fallback,
  tone: category.group,
  items: category.presets.map((preset) => ({
    value: preset,
    labelKey: chunkUSBRSEJK_cjs.animationPresetLabelKey(preset),
    fallback: humanize(preset)
  }))
}));
var PATH_COLUMNS = chunkJX53WK77_cjs.MOTION_PATH_FAMILIES.map((family) => ({
  key: family,
  labelKey: chunkJX53WK77_cjs.motionPathFamilyLabelKey(family),
  fallback: humanize(family),
  tone: "path",
  items: chunkJX53WK77_cjs.motionPathPresetsByFamily(family).map((preset) => ({
    value: preset.id,
    labelKey: chunkJX53WK77_cjs.motionPathPresetLabelKey(preset.id),
    fallback: humanize(preset.id)
  }))
}));
var CAPTIONS = {
  "animations.preview": ["pptx.animations.preview", "Preview"],
  "animations.animation": ["pptx.animations.animation", "Animation"],
  "animations.motionPath": ["pptx.animation.motionPath", "Motion Paths"],
  "animations.advancedAnimation": ["pptx.animations.advanced", "Advanced Animation"],
  "animations.timing": ["pptx.animations.timing", "Timing"]
};
function createRibbonAnimationsView(doc, actions) {
  const { request, editTiming, armPainter } = actions;
  const groups = /* @__PURE__ */ new Map();
  const group = (id, ...children) => {
    const el = doc.createElement("pptx-ui-ribbon-group");
    el.dataset.ribbonGroup = id;
    el.append(...children);
    groups.set(id, el);
    return el;
  };
  const stack = (...children) => {
    const el = doc.createElement("div");
    el.className = "stack";
    el.append(...children);
    return el;
  };
  const dispatch = (item) => {
    if (item.painter) {
      armPainter("once");
    } else if (item.command) {
      request({ kind: "command", value: item.command });
    } else if (item.add) {
      request({ kind: "add", group: item.add.group, preset: item.add.preset });
    }
  };
  const commands = [];
  const command = (item) => {
    const el = doc.createElement("pptx-ui-ribbon-command");
    if (item.id) {
      el.dataset.ribbonControl = item.id;
    }
    el.setAttribute("icon", item.icon);
    el.toggleAttribute("compact", Boolean(item.compact));
    el.toggleAttribute("caret", Boolean(item.caret));
    el.addEventListener("command-request", (event) => {
      event.stopPropagation();
      dispatch(item);
    });
    if (item.painter) {
      el.addEventListener("dblclick", () => armPainter("locked"));
    }
    el.addEventListener("click", () => {
      if (!item.id && !el.hasAttribute("disabled")) {
        dispatch(item);
      }
    });
    commands.push({ el, spec: item });
    return el;
  };
  const presets = createAnimationsGalleryView(
    doc,
    "animations.animation.gallery",
    ["pptx.animations.galleryAria", "Animation effects: Entrance, Emphasis, and Exit"],
    PRESET_COLUMNS,
    (key, preset) => request({ kind: "add", group: key, preset })
  );
  const paths = createAnimationsGalleryView(
    doc,
    "animations.motionPath.gallery",
    [
      "pptx.animations.motionPathGalleryAria",
      "Motion Paths: Lines, Arcs, Turns, Shapes, and Loops"
    ],
    PATH_COLUMNS,
    (_key, preset) => request({ kind: "add", group: "motionPath", preset })
  );
  const timing = createAnimationsTimingView(doc, editTiming);
  const root = [
    group("animations.preview", command(PREVIEW)),
    group("animations.animation", presets.el, command(OPTIONS)),
    group("animations.motionPath", paths.el),
    group(
      "animations.advancedAnimation",
      command(EXIT),
      command(PATH),
      stack(command(PANE), command(TRIGGER), command(PAINTER)),
      command(REMOVE)
    ),
    group("animations.timing", timing.el)
  ];
  const sync = (state, painterActive, canPaint) => {
    const text = (label) => chunkJX53WK77_cjs.animationsLabel(state, label[0], label[1]);
    for (const [id, el] of groups) {
      el.setAttribute("label", text(CAPTIONS[id]));
    }
    const gated = chunkJX53WK77_cjs.animationsGated(state);
    for (const { el, spec: item } of commands) {
      el.setAttribute("label", text(item.label));
      el.setAttribute("title", text(item.title ?? item.label));
      el.toggleAttribute("disabled", item.painter ? !canPaint : gated && !item.ungated);
      if (item.command === "animationPane" || item.painter) {
        el.setAttribute("pressed", String(item.painter ? painterActive : Boolean(state.paneOpen)));
      }
      const active = item.painter ? painterActive : item.command === "animationPane" ? state.paneOpen : item.command === "preview" ? state.previewActive : false;
      el.toggleAttribute("active", Boolean(active));
    }
    presets.sync(state);
    paths.sync(state);
    timing.sync(state);
  };
  return { groups: root, sync };
}

// src/pptx/web-components/ribbon-animations.ts
function definePptxRibbonAnimations(registry) {
  if (registry.get("pptx-ui-ribbon-animations")) {
    return;
  }
  class RibbonAnimations extends HTMLElement {
    model = { editable: false, hasSelection: false };
    painter = createAnimationPainterController();
    animationPane;
    root = null;
    unsubscribe;
    unsubscribePane;
    disconnectInput;
    view = createRibbonAnimationsView(this.ownerDocument, {
      request: (intent) => {
        if (chunkJX53WK77_cjs.canRequestAnimations(this.model, intent)) {
          this.dispatchEvent(
            new CustomEvent("animations-request", {
              detail: intent,
              bubbles: true,
              composed: true
            })
          );
        }
      },
      editTiming: (edit) => {
        if (this.model.editable) {
          if (editRibbonAnimationTiming(this.effectiveModel.editing, edit) === "stale") {
            this.animationPane?.select(void 0);
            if (this.model.editing?.nativeEffectId !== void 0) {
              this.state = {
                ...this.model,
                editing: { ...this.model.editing, nativeEffectId: void 0 }
              };
            }
          }
          this.render();
        }
      },
      armPainter: (mode) => {
        if (this.model.editable && this.root) {
          this.painter.arm(this.effectiveModel.editing, mode);
        }
      }
    });
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.animationPane?.sync(value);
      if (!value.editable || !value.editing?.slide || !value.editing.commit) {
        this.painter.cancel();
      }
      this.render();
    }
    connectedCallback() {
      attachRibbonAnimationsStyles(this.ownerDocument);
      this.root = this.closest(ANIMATION_PAINTER_SCOPE);
      this.animationPane = animationPaneFor(this);
      this.animationPane?.sync(this.model);
      this.unsubscribePane = this.animationPane?.subscribe(() => this.render());
      if (this.root) {
        this.disconnectInput = connectAnimationPainterInput(this.root, {
          isArmed: () => this.model.editable && this.painter.getSnapshot().mode !== "off",
          apply: (id) => this.painter.apply(this.effectiveModel.editing, id),
          cancel: this.painter.cancel
        });
      }
      this.unsubscribe = this.painter.subscribe(() => {
        this.root?.toggleAttribute(
          "data-pptx-animation-painter",
          this.painter.getSnapshot().mode !== "off"
        );
        this.render();
      });
      this.render();
    }
    disconnectedCallback() {
      this.painter.cancel();
      this.unsubscribe?.();
      this.unsubscribePane?.();
      this.unsubscribePane = void 0;
      this.animationPane = void 0;
      this.disconnectInput?.();
      this.disconnectInput = void 0;
      this.root = null;
    }
    get effectiveModel() {
      const nativeEffectId = this.animationPane?.getSnapshot().nodeId;
      return this.model.editing && nativeEffectId !== void 0 ? { ...this.model, editing: { ...this.model.editing, nativeEffectId } } : this.model;
    }
    render() {
      const model = this.effectiveModel;
      this.view.groups.forEach((el, index) => {
        if (this.children[index] !== el) {
          this.insertBefore(el, this.children[index] ?? null);
        }
      });
      const active = this.painter.getSnapshot().mode !== "off";
      this.view.sync(
        model,
        active,
        active || Boolean(
          this.root && model.editable && model.editing?.commit && model.editing.slide && canCaptureAnimationPaint(
            model.editing.slide,
            model.editing.elementId,
            model.editing.nativeEffectId
          )
        )
      );
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-animations", RibbonAnimations);
}

// raw-css:src/pptx/web-components/animation-effect-rows.css?raw
var animation_effect_rows_default = ":host {\n	display: block;\n	flex: 1;\n	min-width: 0;\n}\n\n:host([hidden]) {\n	display: none;\n}\n\nbutton {\n	display: block;\n	width: 100%;\n	padding: 2px 4px;\n	border: 1px solid transparent;\n	border-radius: 3px;\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	text-align: start;\n	overflow-wrap: anywhere;\n	cursor: pointer;\n}\n\nbutton:hover,\nbutton[aria-pressed='true'] {\n	background: var(--office-surface);\n	color: var(--office-foreground);\n}\n\nbutton[aria-pressed='true'] {\n	border-color: var(--office-accent);\n}\n\n@media (forced-colors: active) {\n	button[aria-pressed='true'] {\n		forced-color-adjust: none;\n		background: Highlight;\n		border-color: Highlight;\n		color: HighlightText;\n	}\n}\n\n:host([all]) {\n	flex: none;\n	max-height: 180px;\n	overflow-y: auto;\n}\n\nh3 {\n	margin: 4px;\n	font: inherit;\n	font-weight: 600;\n}\n";

// src/pptx/web-components/animation-effect-rows.ts
var AnimationEffectRows = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static properties = {
    groupOrder: { type: Number, attribute: "group-order", reflect: true },
    all: chunkYKQC6SDC_cjs.flag
  };
  static styles = chunkYKQC6SDC_cjs.controlStyles(animation_effect_rows_default);
  controller;
  unsubscribe;
  connectedCallback() {
    this.controller = animationPaneFor(this);
    this.unsubscribe = this.controller?.subscribe(() => this.requestUpdate());
    super.connectedCallback();
  }
  disconnectedCallback() {
    this.unsubscribe?.();
    this.unsubscribe = void 0;
    this.controller = void 0;
    super.disconnectedCallback();
  }
  render() {
    const snapshot = this.controller?.getSnapshot();
    const clickOrder = this.groupOrder ?? void 0;
    const all = chunkTZF262D7_cjs.present(this.all);
    if (!snapshot || all && (!snapshot.context?.paneOpen || snapshot.context.hasSelection)) {
      return lit.html`<slot></slot>`;
    }
    const rows = all ? snapshot.rows : snapshot.rows.filter((row) => row.clickOrder === clickOrder);
    if (!rows.length) return lit.html`<slot></slot>`;
    const heading = all && snapshot.context ? lit.html`<h3>${chunkJX53WK77_cjs.animationsLabel(snapshot.context, "pptx.animation.timeline", "Timeline")}</h3>` : null;
    return lit.html`${heading}${repeat_js.repeat(
      rows,
      (row) => row.nodeId,
      (row) => lit.html`
				<button
					type="button"
					data-native-effect-id=${row.nodeId}
					aria-pressed=${String(snapshot?.nodeId === row.nodeId)}
					@click=${() => this.controller?.select(row.nodeId)}
					>${row.label}</button
				>
			`
    )}`;
  }
};
var definePptxAnimationEffectRows = chunkTZF262D7_cjs.definer(
  "pptx-ui-animation-effect-rows",
  () => AnimationEffectRows
);

// src/pptx/web-components/ribbon-draw-keyboard.ts
var CONTROL = "pptx-ui-ribbon-command,pptx-ui-select,button,input[type=range],summary";
var NATIVE_KEYS = [
  " ",
  "Enter",
  "ArrowLeft",
  "ArrowRight",
  "ArrowUp",
  "ArrowDown",
  "Home",
  "End",
  "PageUp",
  "PageDown"
];
function handleDrawKey(host2, event) {
  const target = event.target;
  if (event.defaultPrevented || !(target instanceof HTMLElement) || !NATIVE_KEYS.includes(event.key))
    return;
  if (target.matches("input[type=range],pptx-ui-select[open]")) {
    event.stopPropagation();
    return;
  }
  if (event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
  const step = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0;
  if (!step && event.key !== "Home" && event.key !== "End") return;
  const controls2 = [...host2.querySelectorAll(CONTROL)].filter(
    (control) => !control.matches("[disabled],[aria-disabled=true]") && control.getClientRects().length > 0
  );
  const index = controls2.indexOf(target);
  if (index < 0) return;
  const next = event.key === "Home" ? 0 : event.key === "End" ? controls2.length - 1 : (index + step + controls2.length) % controls2.length;
  event.preventDefault();
  controls2[next]?.focus();
}

// src/pptx/web-components/ribbon-draw-styles.ts
var RIBBON_DRAW_STYLES = `
:host { display:inline-flex; align-items:flex-start; color:var(--pptx-foreground,#f8fafc); font:inherit; }
:host([hidden]),[hidden] { display:none; }
.advanced-row { display:flex; align-items:center; flex-wrap:wrap; gap:4px; min-height:38px; padding-inline:4px; }
.advanced-row button { font:inherit; color:inherit; background:var(--pptx-background,Canvas); border:1px solid var(--pptx-border,GrayText); border-radius:4px; }
.advanced-row button[hidden] { display:none; }
.advanced-row button[aria-disabled=true] { opacity:.55; cursor:default; }
.advanced-status { max-width:180px; font-size:11px; }
.tools,.settings { display:inline-flex; align-items:flex-start; gap:2px; }
.settings { gap:8px; margin-inline-start:6px; padding-inline-start:8px; border-inline-start:1px solid color-mix(in srgb,var(--pptx-border,#374151) 80%,transparent); font-size:12px; }
label { display:flex; flex-wrap:wrap; align-items:center; gap:4px 6px; width:150px; color:var(--pptx-foreground,#f8fafc); }
label > span { flex:0 0 100%; }
button,input,summary { font:inherit; color:inherit; box-sizing:border-box; }
button,summary,input[type=color] { border:1px solid var(--pptx-border,#374151); background:var(--pptx-background,#111827); border-radius:4px; }
button,summary { cursor:pointer; }
button { min-width:28px; min-height:28px; padding:4px; display:inline-flex; align-items:center; justify-content:center; }
button:hover:not(:disabled),summary:hover { background:var(--pptx-accent,#374151); }
button[aria-pressed=true] { background:var(--pptx-primary,#6366f1); color:var(--pptx-primary-foreground,#fff); }
button:disabled,input:disabled { opacity:.4; cursor:default; }
button:focus-visible,summary:focus-visible,input:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); outline-offset:2px; }
svg { width:16px; height:16px; fill:none; stroke:currentColor; stroke-width:1.5; stroke-linecap:round; stroke-linejoin:round; }
details { position:relative; }
/* Pen colour: Office shows the ink colour on the tool; here a swatch sits above its caption. */
summary { box-sizing:border-box; width:56px; height:62px; padding:4px; display:flex; flex-direction:column; align-items:center; justify-content:flex-start; gap:3px; border:0; background:transparent; list-style:none; font-size:12px; line-height:15px; text-align:center; }
summary::-webkit-details-marker { display:none; }
summary[aria-disabled=true] { opacity:.4; cursor:default; }
summary::after { content:''; width:6px; height:6px; margin-top:-3px; border-right:1.5px solid currentColor; border-bottom:1.5px solid currentColor; transform:rotate(45deg) scale(.8); }
.preview { width:30px; height:30px; border:1px solid var(--pptx-border,#374151); border-radius:4px; }
.palette { box-sizing:border-box; position:fixed; z-index:1200; width:240px; max-width:calc(100vw - 16px); max-height:65vh; overflow:auto; padding:8px; background:var(--pptx-popover,#111827); border:1px solid var(--pptx-border,#374151); border-radius:var(--_office-look-menu-radius,6px); box-shadow:var(--_office-look-menu-shadow,0 8px 24px #0005); }
.swatches { display:flex; flex-wrap:wrap; gap:4px; margin:4px 0 8px; }
.swatch { width:28px; height:28px; border:1px solid var(--pptx-border,#374151); }
input[type=color] { width:30px; height:28px; padding:2px; cursor:pointer; }
input[type=range] { width:72px; accent-color:var(--pptx-primary,#6366f1); }
pptx-ui-select { font-size:11px; }
@media (pointer:coarse),(max-width:900px) {
	button,summary,input[type=color],input[type=range] { min-width:44px; min-height:44px; }
	.swatch { width:44px; height:44px; }
	.palette { width:264px; }
}
@media (forced-colors:active) {
	button,summary,input[type=color],.palette { border-color:ButtonText; }
	button[aria-pressed=true] { outline:2px solid Highlight; }
	.preview,.swatch { forced-color-adjust:none; }
}
`;
function attachRibbonDrawStyles(doc) {
  attachScopedRibbonStyles(doc, "pptx-ui-draw-styles", "pptx-ui-ribbon-draw", RIBBON_DRAW_STYLES);
}

// src/pptx/web-components/ribbon-draw-view.ts
function createRibbonDrawView(doc, request) {
  const group = doc.createElement("pptx-ui-ribbon-group");
  group.dataset.ribbonGroup = "draw.tools";
  const root = doc.createElement("div");
  root.className = "tools";
  const tools = chunkYKJD2CKV_cjs.DRAW_RIBBON_TOOLS.map((tool) => {
    const command = doc.createElement("pptx-ui-ribbon-command");
    command.dataset.ribbonControl = `draw.tools.${tool.id}`;
    command.setAttribute("tall", "");
    command.setAttribute("icon-only", "");
    command.setAttribute("icon", tool.icon);
    command.addEventListener("command-request", (event) => {
      event.stopPropagation();
      request({ kind: "tool", value: tool.id });
    });
    root.append(command);
    return command;
  });
  const settings = doc.createElement("div");
  settings.className = "settings";
  const colors = doc.createElement("details");
  colors.dataset.ribbonControl = "draw.tools.penColor";
  const trigger = doc.createElement("summary");
  trigger.dataset.pptxCompact = "";
  const preview = doc.createElement("span");
  preview.className = "preview";
  preview.setAttribute("aria-hidden", "true");
  const colorLabel = doc.createElement("span");
  trigger.append(preview, colorLabel);
  const palette = doc.createElement("div");
  palette.className = "palette";
  const standard = doc.createElement("div");
  standard.className = "swatches";
  const recent = doc.createElement("div");
  recent.className = "swatches";
  recent.dataset.testid = "pptx-color-recent";
  const swatch = (hex, name) => {
    const button = doc.createElement("button");
    button.type = "button";
    button.className = "swatch";
    button.dataset.pptxCompact = "";
    button.dataset.drawColor = hex;
    button.title = name;
    button.setAttribute("aria-label", name);
    button.style.backgroundColor = hex;
    button.addEventListener("click", () => {
      request({ kind: "color", value: hex, committed: true });
      colors.open = false;
      trigger.focus();
    });
    return button;
  };
  standard.append(...chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.map((color) => swatch(color.hex, color.label)));
  const customLabel = doc.createElement("label");
  const customText = doc.createElement("span");
  const colorInput = doc.createElement("input");
  colorInput.type = "color";
  colorInput.addEventListener(
    "input",
    () => request({ kind: "color", value: colorInput.value, committed: false })
  );
  colorInput.addEventListener(
    "change",
    () => request({ kind: "color", value: colorInput.value, committed: true })
  );
  customLabel.append(customText, colorInput);
  palette.append(standard, recent, customLabel);
  colors.append(trigger, palette);
  const widthLabel = doc.createElement("label");
  widthLabel.dataset.ribbonControl = "draw.tools.penWidth";
  const widthText = doc.createElement("span");
  const range = doc.createElement("input");
  range.type = "range";
  range.min = "1";
  range.max = "16";
  range.step = "1";
  range.addEventListener("input", () => request({ kind: "width", value: Number(range.value) }));
  const presets = doc.createElement("pptx-ui-select");
  const customWidth = doc.createElement("option");
  for (const width of chunkYKJD2CKV_cjs.DRAW_WIDTH_PRESETS) {
    const option = doc.createElement("option");
    option.value = String(width);
    option.textContent = `${width} px`;
    presets.append(option);
  }
  presets.addEventListener(
    "change",
    () => request({ kind: "width", value: Number(presets.value) })
  );
  widthLabel.append(widthText, range, presets);
  settings.append(colors, widthLabel);
  group.append(root, settings);
  const placePalette = () => {
    if (!colors.open) {
      return;
    }
    chunkJRDBDVHA_cjs.placePopupAt(palette, trigger.getBoundingClientRect());
  };
  colors.addEventListener("toggle", placePalette);
  let recentKey = "";
  const sync = (state) => {
    group.setAttribute("label", chunkYKJD2CKV_cjs.drawLabel(state, "pptx.ribbon.draw", "Draw"));
    tools.forEach((command, index) => {
      const tool = chunkYKJD2CKV_cjs.DRAW_RIBBON_TOOLS[index];
      const label = chunkYKJD2CKV_cjs.drawLabel(state, tool.key, tool.fallback);
      command.setAttribute("label", label);
      command.setAttribute("title", label);
      command.setAttribute("pressed", String(state.tool === tool.id));
      command.toggleAttribute("active", state.tool === tool.id);
      command.toggleAttribute("disabled", !state.editable);
    });
    colorLabel.textContent = chunkYKJD2CKV_cjs.drawLabel(state, "pptx.ribbon.colour", "Colour");
    customText.textContent = chunkYKJD2CKV_cjs.drawLabel(state, "pptx.ribbon.customColour", "Custom colour");
    widthText.textContent = chunkYKJD2CKV_cjs.drawLabel(state, "pptx.ribbon.width", "Width");
    trigger.title = chunkYKJD2CKV_cjs.drawLabel(state, "pptx.ribbon.penColour", "Pen colour");
    trigger.setAttribute("aria-disabled", String(!state.editable));
    trigger.tabIndex = state.editable ? 0 : -1;
    preview.style.backgroundColor = state.color;
    colorInput.value = state.color;
    range.value = String(state.width);
    range.setAttribute("aria-label", widthText.textContent);
    presets.setAttribute("aria-label", widthText.textContent);
    if (!chunkYKJD2CKV_cjs.DRAW_WIDTH_PRESETS.some((width) => width === state.width)) {
      customWidth.value = String(state.width);
      customWidth.textContent = `${state.width} px`;
      presets.append(customWidth);
    } else {
      customWidth.remove();
    }
    presets.value = String(state.width);
    colorInput.disabled = range.disabled = presets.disabled = !state.editable;
    standard.querySelectorAll("button").forEach((button, index) => {
      const color = chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES[index];
      if (color) {
        const name = chunkFMUIMOOR_cjs.officeColorSwatchLabel(color, state.translate);
        button.title = name;
        button.setAttribute("aria-label", name);
      }
      button.disabled = !state.editable;
      button.setAttribute(
        "aria-pressed",
        String(button.dataset.drawColor?.toLowerCase() === state.color.toLowerCase())
      );
    });
    const nextKey = `${state.editable}:${state.recentColors?.join(",") ?? ""}`;
    if (recentKey !== nextKey) {
      recent.replaceChildren(
        ...(state.recentColors ?? []).filter((hex) => /^#[\da-f]{6}$/iu.test(hex)).map((hex) => {
          const button = swatch(hex, hex);
          button.disabled = !state.editable;
          return button;
        })
      );
      recentKey = nextKey;
    }
    for (const button of recent.querySelectorAll("button")) {
      button.setAttribute(
        "aria-pressed",
        String(button.dataset.drawColor?.toLowerCase() === state.color.toLowerCase())
      );
    }
    if (!state.editable) {
      colors.open = false;
    }
  };
  return { group, sync, colors, trigger, placePalette };
}

// src/pptx/web-components/ribbon-draw.ts
function definePptxRibbonDraw(registry) {
  if (registry.get("pptx-ui-ribbon-draw")) {
    return;
  }
  class RibbonDraw extends HTMLElement {
    static observedAttributes = ["hidden"];
    advanced;
    loading = false;
    loadStatus = this.ownerDocument.createElement("span");
    model = {
      tool: "select",
      color: "#000000",
      width: 3,
      editable: false
    };
    request = (intent) => {
      if (chunkYKJD2CKV_cjs.canRequestDraw(this.model, intent)) {
        if (intent.kind === "tool" || intent.kind === "preset") this.advanced?.toolChanged();
        this.dispatchEvent(
          new CustomEvent("draw-request", { detail: intent, bubbles: true, composed: true })
        );
        this.advanced?.sync();
      }
    };
    view = createRibbonDrawView(this.ownerDocument, this.request);
    outside = (event) => {
      if (!this.contains(event.target)) {
        this.view.colors.open = false;
      }
    };
    position = () => this.view.placePalette();
    escape = (event) => {
      if (event.key === "Escape" && this.view.colors.open) {
        event.preventDefault();
        event.stopPropagation();
        this.view.colors.open = false;
        this.view.trigger.focus();
      }
    };
    constructor() {
      super();
      this.loadStatus.className = "advanced-status";
      this.loadStatus.setAttribute("role", "status");
      this.loadStatus.hidden = true;
      this.view.trigger.addEventListener("click", (event) => {
        if (!this.model.editable) {
          event.preventDefault();
        }
      });
      this.addEventListener("keydown", (event) => {
        this.escape(event);
        handleDrawKey(this, event);
      });
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      attachRibbonDrawStyles(this.ownerDocument);
      this.render();
      this.ownerDocument.addEventListener("pointerdown", this.outside);
      this.ownerDocument.addEventListener("keydown", this.escape);
      this.ownerDocument.defaultView?.addEventListener("resize", this.position);
      this.ownerDocument.addEventListener("scroll", this.position, true);
      this.syncAdvanced();
    }
    disconnectedCallback() {
      this.advanced?.dispose();
      this.advanced = void 0;
      this.view.colors.open = false;
      this.ownerDocument.removeEventListener("pointerdown", this.outside);
      this.ownerDocument.removeEventListener("keydown", this.escape);
      this.ownerDocument.defaultView?.removeEventListener("resize", this.position);
      this.ownerDocument.removeEventListener("scroll", this.position, true);
    }
    attributeChangedCallback() {
      this.syncAdvanced();
    }
    syncAdvanced() {
      if (this.hidden || !this.isConnected) {
        this.advanced?.dispose();
        this.advanced = void 0;
        return;
      }
      if (this.loading || this.advanced) return;
      this.loading = true;
      void import('./ribbon-draw-advanced-AGBKUBBR.cjs').then(({ mountRibbonDrawAdvanced }) => {
        if (this.isConnected && !this.hidden) {
          this.loadStatus.hidden = true;
          this.loadStatus.textContent = "";
          this.advanced = mountRibbonDrawAdvanced(this, () => this.model, this.request);
        }
      }).catch(() => {
        if (this.isConnected && !this.hidden) {
          this.loadStatus.hidden = false;
          this.renderLoadStatus();
        }
      }).finally(() => {
        this.loading = false;
      });
    }
    renderLoadStatus() {
      if (!this.loadStatus.hidden) {
        this.loadStatus.textContent = chunkYKJD2CKV_cjs.drawLabel(
          this.model,
          "pptx.draw.loadFailed",
          "Advanced Draw tools could not load."
        );
      }
    }
    render() {
      if (!this.contains(this.view.group)) {
        this.append(this.view.group, this.loadStatus);
      }
      this.view.sync(this.model);
      this.renderLoadStatus();
      this.advanced?.sync();
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-draw", RibbonDraw);
}

// src/pptx/web-components/ribbon-home-styles.ts
var RIBBON_HOME_TAGS = [
  "pptx-ui-ribbon-home-clipboard",
  "pptx-ui-ribbon-home-font",
  "pptx-ui-ribbon-home-paragraph",
  "pptx-ui-ribbon-home-editing",
  "pptx-ui-ribbon-home-add-ins",
  "pptx-ui-ribbon-home-slides",
  "pptx-ui-ribbon-home-drawing",
  "pptx-ui-ribbon-home-arrange-align",
  "pptx-ui-ribbon-home-arrange-flip",
  "pptx-ui-ribbon-home-arrange-order",
  "pptx-ui-ribbon-home-arrange-edit",
  "pptx-ui-ribbon-home-font-picker",
  "pptx-ui-ribbon-home-arrange-painter",
  "pptx-ui-ribbon-home-arrange-shape",
  "pptx-ui-ribbon-home-picture-size",
  "pptx-ui-ribbon-home-chart-selection"
];
var RIBBON_HOME_STYLES = `
:host { display:contents; }
.home { display:contents; }
.slot[hidden] { display:none !important; }
.free pptx-ui-select, .wrap pptx-ui-select { flex:none; }
/* Groups the element renders itself (Clipboard, Slides): Office's column of rows over a caption. */
.group { position:relative; box-sizing:border-box; display:flex; flex-direction:column; align-items:stretch; justify-content:space-between; min-height:84px; padding:3px 6px 0; }
.group::after { content:''; position:absolute; top:6px; bottom:6px; right:0; width:1px; background:color-mix(in srgb,var(--pptx-border,#475569) 80%,transparent); }
.row { display:flex; align-items:flex-start; gap:2px; flex:1; }
.wrap { display:inline-flex; align-items:center; gap:2px; }
.free { display:inline-flex; align-items:flex-start; gap:2px; }
.slot { position:relative; display:inline-flex; align-items:center; }
.slot[hidden] { display:none !important; }
.text { white-space:nowrap; }
.caption { padding-top:0; color:var(--pptx-muted-foreground,#94a3b8); font-size:11px; line-height:16px; text-align:center; white-space:nowrap; }
/* Clusters are plain flow containers: Office buttons are flat and joined by position, not by a pill. */
.cluster { display:inline-flex; align-items:center; gap:0; }
.cluster[data-stack] { flex-direction:column; align-items:stretch; justify-content:flex-start; gap:0; }
.cluster[data-stack] > button.b { height:22px; min-height:22px; }
.home:not([data-grouped]) .cluster, .home:not([data-grouped]) .free { display:contents; }
button.b { box-sizing:border-box; display:inline-flex; align-items:center; justify-content:center; min-width:28px; height:24px; padding:0 6px; border:0; border-radius:4px; background:transparent; color:var(--pptx-foreground,#f8fafc); font:inherit; font-size:12px; line-height:16px; gap:6px; white-space:nowrap; cursor:pointer; }
button.b[hidden] { display:none !important; }
button.b svg { width:16px; height:16px; flex:none; stroke-width:1.5; }
button.b svg.chev { width:10px; height:10px; stroke-width:2.2; }
.cluster[data-stack] > button.b, .cluster[data-stack] > .slot > button.b { justify-content:flex-start; }
/* Large command: a 32px glyph over a one- or two-line caption, chevron beneath. */
button.b[data-size=large] { flex-direction:column; justify-content:flex-start; min-width:48px; height:66px; padding:3px 6px; gap:2px; line-height:15px; }
button.b[data-size=large] svg:not(.chev) { width:32px; height:32px; stroke-width:1.35; }
button.b[data-size=large] svg.chev { width:9px; height:9px; margin-top:-1px; }
/* The split halves (New Slide): glyph and caption press the main action, the strip below opens the menu. */
.slot[data-pptx-chrome=split-button][data-split-size=large] { flex-direction:column; align-items:stretch; }
.slot > button.b[data-pptx-chrome=split-main][data-size=large] { height:52px; min-width:56px; border-radius:4px 4px 0 0; }
/* WCAG 2.5.8: a 24px target whose face stays 14px tall; the clear 10px below hangs into the group label. */
.slot > button.b[data-pptx-chrome=split-caret][data-size=caret] { min-width:0; height:24px; padding:0; border-radius:0 0 4px 4px; border-left:0; align-self:stretch; border-bottom:10px solid transparent; margin-bottom:-10px; background-clip:padding-box !important; }
.slot > button.b[data-pptx-chrome=split-caret][data-size=caret] svg { width:10px; height:10px; stroke-width:2.2; }
.slot > button.b[data-pptx-chrome=split-caret]:not([data-size]) { min-width:16px; padding:0 2px; border-radius:0 4px 4px 0; align-self:stretch; height:auto; }
.slot > button.b[data-pptx-chrome=split-caret]:not([data-size]) svg { width:10px; height:10px; }
button.b:hover:not(:disabled) { background:var(--pptx-accent,#33334d); }
button.b:active:not(:disabled) { background:color-mix(in srgb,var(--pptx-accent,#33334d) 70%,var(--pptx-primary,#6366f1)); }
button.b[aria-pressed=true] { background:color-mix(in srgb,var(--pptx-primary,#6366f1) 22%,transparent); box-shadow:inset 0 0 0 1px var(--pptx-primary,#6366f1); }
button.b:disabled { opacity:.4; cursor:default; }
button.b:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); outline-offset:-2px; }
/* Row placement for the shared buttons that sit among native controls (see home-rows-css). */
[data-ribbon-control="home.font.increaseFontSize"] { order:3; }
[data-ribbon-control="home.font.decreaseFontSize"] { order:4; }
[data-ribbon-control="home.font.clearFormatting"] { order:5; }
[data-ribbon-control="home.font.bold"] { order:10; }
[data-ribbon-control="home.font.italic"] { order:11; }
[data-ribbon-control="home.font.underline"] { order:12; }
[data-ribbon-control="home.font.shadow"] { order:13; }
[data-ribbon-control="home.font.strikethrough"] { order:14; }
[data-ribbon-control="home.paragraph.decreaseIndent"] { order:3; }
[data-ribbon-control="home.paragraph.increaseIndent"] { order:4; }
[data-ribbon-control="home.paragraph.alignLeft"] { order:10; }
[data-ribbon-control="home.paragraph.alignCenter"] { order:11; }
[data-ribbon-control="home.paragraph.alignRight"] { order:12; }
[data-ribbon-control="home.paragraph.justify"] { order:13; }
[data-ribbon-control="home.drawing.shapes"] { order:1; }
[data-ribbon-control="home.drawing.arrange"] { order:2; }
[data-ribbon-control="home.drawing.shapeFill"] { order:4; }
[data-ribbon-control="home.drawing.shapeOutline"] { order:5; }
input.num { box-sizing:border-box; width:52px; height:26px; padding:0 4px; border:1px solid var(--pptx-border,#475569); border-radius:4px; background:var(--pptx-muted,#2a2a3d); color:var(--pptx-foreground,#f8fafc); font:inherit; font-size:11px; text-align:center; }
input.num:disabled { opacity:.4; }
input.num:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); outline-offset:-2px; }
.popup { box-sizing:border-box; position:fixed; z-index:1200; max-width:calc(100vw - 16px); max-height:min(70vh,520px); overflow:auto; padding:4px 0; border:1px solid var(--pptx-border,#475569); border-radius:var(--_office-look-menu-radius,8px); background:var(--pptx-popover,#111827); color:var(--pptx-popover-foreground,#f8fafc); box-shadow:var(--_office-look-menu-shadow,0 8px 24px #0006); font-size:12px; }
.popup[hidden] { display:none; }
[data-ribbon-control="home.drawing.arrange"] > .popup:not([hidden]) {
	display:flex; flex-direction:column; width:min(248px,calc(100vw - 16px));
}
[data-ribbon-control="home.drawing.arrange"] > .popup > * { flex:none; }
[data-ribbon-control="home.drawing.arrange"] > .popup .item .label { white-space:normal; }
.popup[role=dialog] { padding:8px; }
.popup.grid:not([hidden]) { display:grid; grid-template-columns:repeat(8,30px); gap:2px; padding:6px; max-height:min(70vh,520px); }
.popup.grid .heading { grid-column:1 / -1; padding:6px 2px 2px; }
.popup.grid button.item.cell { width:30px; min-width:0; height:30px; padding:0; justify-content:center; border-radius:4px; }
.popup.grid button.item.cell svg { width:20px; height:20px; stroke-width:1.5; stroke-linecap:round; stroke-linejoin:round; }
.popup .heading { padding:6px 12px 2px; font-size:10px; font-weight:600; color:var(--pptx-muted-foreground,#94a3b8); }
.popup[role=dialog] .heading { padding:4px 0 2px; }
.popup hr { margin:4px 0; border:0; height:1px; background:var(--pptx-border,#475569); }
.popup button.item { box-sizing:border-box; display:flex; align-items:center; gap:8px; width:100%; min-width:120px; padding:6px 12px; border:0; background:transparent; color:inherit; font:inherit; text-align:left; cursor:pointer; }
.popup button.item:hover:not(:disabled), .popup button.item:focus-visible { background:var(--pptx-accent,#33334d); outline:0; }
.popup button.item:disabled { opacity:.4; cursor:default; }
.popup button.item svg { width:14px; height:14px; flex:none; fill:none; stroke:currentColor; stroke-width:1.2; }
.popup button.item .label { flex:1; white-space:nowrap; }
.popup button.item .mark { margin-left:auto; color:var(--pptx-primary,#6366f1); }
.popup .theme-grid { display:grid; gap:2px; justify-content:start; margin-bottom:4px; }
.popup .std-grid { display:grid; grid-template-columns:repeat(6,20px); gap:4px; margin-bottom:6px; }
.popup .recent { display:flex; flex-wrap:wrap; align-items:center; gap:4px; margin-top:4px; font-size:9px; color:var(--pptx-muted-foreground,#94a3b8); }
.popup button.sw { box-sizing:border-box; width:16px; height:16px; min-width:0; min-height:0; padding:0; border:1px solid var(--pptx-border,#475569); border-radius:3px; cursor:pointer; }
.popup .std-grid button.sw, .popup .recent button.sw { width:20px; height:20px; }
.popup button.sw:hover:not(:disabled) { transform:scale(1.15); }
.popup button.sw[aria-pressed=true] { border-color:var(--pptx-primary,#6366f1); box-shadow:0 0 0 1px var(--pptx-primary,#6366f1); }
.popup button.sw:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); outline-offset:1px; }
.popup button.custom { width:100%; padding:4px 0; border:0; background:transparent; color:var(--pptx-muted-foreground,#94a3b8); font:inherit; font-size:10px; cursor:pointer; }
.popup button.custom:hover { color:var(--pptx-foreground,#f8fafc); }
.popup .custom-input { position:absolute; width:1px; height:1px; opacity:0; pointer-events:none; }
.popup[data-testid=layout-gallery-menu] { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:8px; width:620px; padding:12px; }
.popup[data-testid=layout-gallery-menu][hidden] { display:none; }
.popup[data-testid=layout-gallery-menu] button.item.templates { grid-column:1 / -1; width:auto; border-top:1px solid var(--pptx-border,#475569); border-radius:0; margin-top:4px; }
.popup .empty { grid-column:1 / -1; margin:0; padding:12px 8px; color:var(--pptx-muted-foreground,#94a3b8); }
.popup button.tile { display:flex; flex-direction:column; align-items:center; gap:4px; min-width:0; padding:4px; border:2px solid transparent; border-radius:4px; background:transparent; color:inherit; font:inherit; cursor:pointer; }
.popup button.tile:hover { background:var(--pptx-accent,#33334d); }
.popup button.tile[aria-current=true] { border-color:var(--pptx-primary,#6366f1); background:color-mix(in srgb,var(--pptx-primary,#6366f1) 12%,transparent); }
.popup button.tile:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); }
.popup .thumb { position:relative; flex:none; overflow:hidden; border:1px solid color-mix(in srgb,var(--pptx-border,#475569) 70%,transparent); border-radius:2px; box-shadow:0 1px 2px #0004; }
.popup .surface { position:absolute; left:0; top:0; transform-origin:top left; overflow:hidden; }
.popup .frame { position:absolute; box-sizing:border-box; border:0 dashed color-mix(in srgb,var(--pptx-muted-foreground,#94a3b8) 70%,transparent); background:color-mix(in srgb,var(--pptx-background,#111827) 20%,transparent); }
.popup .name { width:100%; overflow:hidden; text-align:center; text-overflow:ellipsis; white-space:nowrap; }
button.b[hidden] { display:none !important; }
@media (pointer:coarse),(max-width:900px) {
	button.b { min-width:44px !important; min-height:44px !important; }
	input.num { min-height:44px; }
	.popup button.item { min-height:44px; }
	.popup button.sw { min-width:28px; min-height:28px; }
}
@media (max-width:700px) { .popup[data-testid=layout-gallery-menu] { grid-template-columns:repeat(2,minmax(0,1fr)); width:min(620px,calc(100vw - 16px)); } }
@media (forced-colors:active) {
	.popup { border:1px solid ButtonText; background:Canvas; color:CanvasText; }
	.popup button.item:hover:not(:disabled), .popup button.item:focus-visible { outline:2px solid Highlight; }
	.popup button.tile[aria-current=true], .popup button.sw[aria-pressed=true] { outline:2px solid Highlight; }
	.cluster { border:1px solid ButtonText; }
	button.b[aria-pressed=true] { outline:2px solid Highlight; outline-offset:-2px; }
	button.b:disabled { color:GrayText; }
}
`;
function attachRibbonHomeStyles(doc) {
  for (const tag of RIBBON_HOME_TAGS) {
    attachScopedRibbonStyles(doc, `${tag}-styles`, tag, RIBBON_HOME_STYLES);
  }
}

// raw-css:src/pptx/web-components/ribbon-home.css?raw
var ribbon_home_default = "/* The Home view is light DOM (scoped document styles); the shadow root only slots it. */\n:host {\n	display: contents;\n}\n\nslot {\n	display: contents;\n}\n";

// src/pptx/web-components/ribbon-home-button.ts
function makeHomeButton(doc, control, request, part) {
  const button = doc.createElement("button");
  button.type = "button";
  button.className = "b";
  if (control.testId && !part) {
    button.dataset.testid = control.testId;
  }
  if (control.danger) {
    button.dataset.tone = "danger";
  }
  button.addEventListener("mousedown", (event) => event.preventDefault());
  button.addEventListener("keydown", (event) => {
    if (event.key === " " || event.key === "Enter") {
      event.stopPropagation();
    }
  });
  button.addEventListener("click", () => {
    if (!button.disabled) {
      const intent = { id: control.id };
      if (part ?? control.part) {
        intent.part = part ?? control.part;
      }
      request(intent);
    }
  });
  return button;
}
function addButtonContent(doc, button, control) {
  if (control.icon !== false) {
    button.append(chunkYKJD2CKV_cjs.createRibbonControlIcon(doc, control.icon ?? control.id));
  }
  if (control.text) {
    const caption2 = doc.createElement("span");
    caption2.className = "text";
    button.append(caption2);
  }
  if (control.colour?.bar) {
    const bar = doc.createElement("span");
    bar.className = "bar";
    bar.dataset.pptxChrome = "color-swatch";
    button.append(bar);
  }
  if (control.large) {
    button.dataset.size = "large";
  }
  if (control.chevron || control.large && control.popup) {
    const chevron = chunkYKJD2CKV_cjs.createRibbonControlIcon(doc, "home.slides.caret");
    chevron.classList.add("chev");
    button.append(chevron);
  }
  for (const [name, value] of Object.entries(control.attrs ?? {})) {
    button.setAttribute(name, value);
  }
}
function syncHomeButton(button, control, state, current, options = {}) {
  const spec3 = options.caret && control.caret ? control.caret : control;
  const label = chunkYKJD2CKV_cjs.homeLabel(state, spec3.labelKey, spec3.fallback);
  const visible = !options.caret && control.text ? chunkYKJD2CKV_cjs.homeLabel(state, control.text.key, control.text.fallback) : void 0;
  const hint = current?.disabled && control.hintKey && !options.caret ? chunkYKJD2CKV_cjs.homeLabel(state, control.hintKey, label) : label;
  button.title = hint;
  button.setAttribute("aria-label", visible ?? label);
  const textEl = button.querySelector(".text");
  if (textEl && visible !== void 0) {
    textEl.textContent = visible;
  }
  button.disabled = Boolean(current?.disabled);
  if (options.hideSelf !== false) {
    button.hidden = Boolean(current?.hidden);
  }
  if (current?.pressed === void 0) {
    button.removeAttribute("aria-pressed");
    delete button.dataset.active;
  } else {
    button.setAttribute("aria-pressed", String(current.pressed));
    if (control.testId && !options.caret) {
      button.dataset.active = String(current.pressed);
    }
  }
  const bar = button.querySelector(".bar");
  if (bar) {
    bar.style.backgroundColor = typeof current?.value === "string" ? current.value : "";
  }
}

// src/pptx/web-components/ribbon-home-colour.ts
function standardSwatches(spec3, state) {
  if (spec3.swatches === "office") {
    return chunkFMUIMOOR_cjs.OFFICE_COLOR_SWATCHES.map((swatch) => ({
      hex: swatch.hex,
      label: chunkFMUIMOOR_cjs.officeColorSwatchLabel(swatch, state.translate)
    }));
  }
  const hexes = spec3.swatches === "shape" ? chunkQAK4BGPO_cjs.RIBBON_SHAPE_SWATCHES : chunkYKJD2CKV_cjs.HOME_HIGHLIGHT_PRESETS;
  return hexes.map((hex) => {
    const english = spec3.swatchLabelPrefix ? `${spec3.swatchLabelPrefix} ${hex}` : hex;
    return {
      hex,
      label: spec3.swatchLabelKey ? chunkYKJD2CKV_cjs.homeLabel(state, spec3.swatchLabelKey, english, { hex }) : english
    };
  });
}
function paintHomeColour(doc, popup, spec3, model, value, state, pick) {
  const current = typeof value === "string" ? value.toLowerCase() : void 0;
  const heading = (key, fallback) => {
    const title = doc.createElement("div");
    title.className = "heading";
    title.textContent = chunkYKJD2CKV_cjs.homeLabel(state, key, fallback);
    return title;
  };
  const swatch = (hex, label, selected, onPick) => {
    const button = doc.createElement("button");
    button.type = "button";
    button.className = "sw";
    button.dataset.pptxCompact = "";
    button.title = label;
    button.setAttribute("aria-label", label);
    button.setAttribute("aria-pressed", String(selected));
    button.style.backgroundColor = hex;
    button.addEventListener("mousedown", (event) => event.preventDefault());
    button.addEventListener("click", onPick);
    return button;
  };
  const sections = [];
  const columns = spec3.theme ? chunk2UF7LPUU_cjs.buildThemeColorSwatchGrid(model?.themeColors, state.translate) : [];
  if (columns.length > 0) {
    const selected = chunkYKJD2CKV_cjs.findSelectedThemeSwatch(columns, model?.selectedRef, current);
    const grid = doc.createElement("div");
    grid.className = "theme-grid";
    grid.style.gridTemplateColumns = `repeat(${columns.length}, auto)`;
    for (const row of chunkYKJD2CKV_cjs.themeColorSwatchRows(columns)) {
      for (const cell of row) {
        if (!cell) {
          grid.append(doc.createElement("span"));
          continue;
        }
        const button = swatch(cell.hex, cell.label, selected === cell, () => {
          const commit = chunkYKJD2CKV_cjs.themeSwatchCommit(cell);
          pick(commit.hex, commit.ref);
        });
        button.dataset.themeSwatch = cell.ref.scheme;
        grid.append(button);
      }
    }
    sections.push(heading("pptx.colorPicker.themeColors", "Theme Colors"), grid);
  }
  const standard = doc.createElement("div");
  standard.className = "std-grid";
  for (const { hex, label } of standardSwatches(spec3, state)) {
    standard.append(swatch(hex, label, current === hex.toLowerCase(), () => pick(hex)));
  }
  sections.push(heading("pptx.colorPicker.standardColors", "Standard Colors"), standard);
  if (model?.recent?.length) {
    const recent = doc.createElement("div");
    recent.className = "recent";
    recent.dataset.testid = "pptx-color-recent";
    const label = chunkYKJD2CKV_cjs.homeLabel(state, "pptx.colorPicker.recentColors", "Recent Colors");
    recent.setAttribute("aria-label", label);
    const caption2 = doc.createElement("span");
    caption2.textContent = label;
    recent.append(caption2);
    for (const hex of model.recent) {
      recent.append(swatch(hex, hex, current === hex.toLowerCase(), () => pick(hex)));
    }
    sections.push(recent);
  }
  if (spec3.custom) {
    const input = doc.createElement("input");
    input.type = "color";
    input.className = "custom-input";
    input.tabIndex = -1;
    input.value = /^#[0-9a-f]{6}$/iu.test(current ?? "") ? current : "#000000";
    input.addEventListener("change", () => pick(input.value));
    const button = doc.createElement("button");
    button.type = "button";
    button.className = "custom";
    button.textContent = chunkYKJD2CKV_cjs.homeLabel(state, "pptx.ribbon.customColour", "Custom colour...");
    button.addEventListener("mousedown", (event) => event.preventDefault());
    button.addEventListener("click", () => input.click());
    sections.push(button, input);
  }
  popup.replaceChildren(...sections);
}

// src/pptx/web-components/ribbon-home-layout.ts
var THUMB_WIDTH = 128;
var THUMB_HEIGHT = 72;
function previewOf(model, path) {
  const previews = model.previews;
  return previews instanceof Map ? previews.get(path) : previews?.[path];
}
function paintHomeLayouts(doc, popup, model, state, artwork, pick) {
  const disposers = [];
  popup.dataset.testid = "layout-gallery-menu";
  const tiles = [];
  if (!model || model.layouts.length === 0) {
    const empty = doc.createElement("p");
    empty.className = "empty";
    empty.textContent = chunkYKJD2CKV_cjs.homeLabel(state, "pptx.layoutGallery.empty", "No layouts available");
    tiles.push(empty);
  }
  for (const layout of model?.layouts ?? []) {
    const current = chunkW3X2UVYQ_cjs.isCurrentLayout(layout, model?.current);
    const preview = model ? previewOf(model, layout.path) : void 0;
    const geometry = chunkIRNHCNLL_cjs.buildLayoutPreviewGeometry(preview, THUMB_WIDTH, THUMB_HEIGHT);
    const tile = doc.createElement("button");
    tile.type = "button";
    tile.className = "tile";
    tile.dataset.layoutPath = layout.path;
    tile.dataset.pptxCompact = "";
    if (current) {
      tile.setAttribute("aria-current", "true");
    }
    const currentLabel = chunkYKJD2CKV_cjs.homeLabel(state, "pptx.layoutGallery.current", "Current layout");
    tile.title = current ? `${layout.name} (${currentLabel})` : layout.name;
    const box = doc.createElement("div");
    box.className = "thumb";
    box.style.width = `${geometry.boxWidth}px`;
    box.style.height = `${geometry.boxHeight}px`;
    box.style.backgroundColor = geometry.backgroundColor;
    const surface = doc.createElement("div");
    surface.className = "surface";
    surface.style.width = `${geometry.surfaceWidth}px`;
    surface.style.height = `${geometry.surfaceHeight}px`;
    surface.style.transform = `scale(${geometry.scale})`;
    for (const [property, value] of Object.entries(geometry.background)) {
      surface.style.setProperty(property, String(value));
    }
    if (preview && artwork) {
      const dispose = artwork(preview, geometry, surface);
      if (dispose) {
        disposers.push(dispose);
      }
    }
    for (const frame of geometry.frames) {
      const outline = doc.createElement("div");
      outline.className = "frame";
      outline.style.cssText = `left:${frame.left}px;top:${frame.top}px;width:${frame.width}px;height:${frame.height}px;border-width:${geometry.frameBorderWidth}px`;
      surface.append(outline);
    }
    box.append(surface);
    const name = doc.createElement("span");
    name.className = "name";
    name.textContent = layout.name;
    tile.append(box, name);
    tile.addEventListener("mousedown", (event) => event.preventDefault());
    tile.addEventListener("click", () => pick(layout.path));
    tiles.push(tile);
  }
  popup.replaceChildren(...tiles);
  return () => {
    for (const dispose of disposers.splice(0)) {
      dispose();
    }
  };
}
function paintSlideTemplatesEntry(doc, popup, state, open) {
  const status = state.controls["home.slides.slideTemplates"];
  if (status?.hidden) {
    return;
  }
  const entry = doc.createElement("button");
  entry.type = "button";
  entry.className = "item templates";
  entry.dataset.pptxCompact = "";
  entry.dataset.ribbonControl = "home.slides.slideTemplates";
  entry.disabled = Boolean(status?.disabled);
  entry.textContent = chunkYKJD2CKV_cjs.homeLabel(state, "pptx.home.slideTemplatesMenu", "Slide Templates...");
  entry.addEventListener("mousedown", (event) => event.preventDefault());
  entry.addEventListener("click", open);
  popup.append(entry);
}

// src/pptx/web-components/ribbon-home-menu.ts
var SVG = "http://www.w3.org/2000/svg";
function shapeGlyph(doc, icon2) {
  const [, spec3] = icon2.split(":");
  const [glyph2, glyphClass = ""] = (spec3 ?? "").split("|");
  const path = chunkYKJD2CKV_cjs.INSERT_SHAPE_GLYPH_PATHS[glyph2];
  if (!path) {
    return void 0;
  }
  const svg = doc.createElementNS(SVG, "svg");
  svg.setAttribute("viewBox", "0 0 16 16");
  svg.setAttribute("aria-hidden", "true");
  svg.style.transform = chunkYKJD2CKV_cjs.insertGlyphTransform(glyphClass);
  const shape = doc.createElementNS(SVG, "path");
  shape.setAttribute("d", path);
  svg.append(shape);
  return svg;
}
function thumbGlyph(doc, path) {
  const svg = doc.createElementNS(SVG, "svg");
  svg.setAttribute("viewBox", chunk2UF7LPUU_cjs.SHAPE_THUMB_VIEW_BOX);
  svg.setAttribute("aria-hidden", "true");
  const shape = doc.createElementNS(SVG, "path");
  shape.setAttribute("d", path);
  svg.append(shape);
  return svg;
}
function paintHomeMenu(doc, menu, items, state, value, pick, grid = false) {
  menu.classList.toggle("grid", grid);
  const rows = [];
  let group;
  const checkable = !grid && (value !== void 0 || items.some((row) => row.checked !== void 0));
  for (const row of items) {
    const heading = row.groupKey ? chunkYKJD2CKV_cjs.homeLabel(state, row.groupKey, row.group ?? "") : row.group;
    if (row.separator && heading === group) {
      const rule = doc.createElement("hr");
      rule.setAttribute("role", "separator");
      rows.push(rule);
    }
    if (heading !== void 0 && heading !== group) {
      const title = doc.createElement("div");
      title.className = "heading";
      title.setAttribute("role", "presentation");
      title.textContent = heading;
      rows.push(title);
    }
    group = heading;
    const button = doc.createElement("button");
    button.type = "button";
    button.className = "item";
    button.dataset.value = row.value;
    button.disabled = Boolean(row.disabled);
    const label = row.label ?? chunkYKJD2CKV_cjs.homeLabel(state, row.labelKey ?? "", row.fallback ?? row.value);
    const checked = row.checked ?? (value !== void 0 && String(value) === row.value);
    button.setAttribute("role", checkable ? "menuitemradio" : "menuitem");
    if (checkable) {
      button.setAttribute("aria-checked", String(checked));
    }
    for (const [name, attr] of Object.entries(row.attrs ?? {})) {
      button.setAttribute(name, attr);
    }
    const glyph2 = row.thumb ? thumbGlyph(doc, row.thumb) : row.icon?.startsWith("shape:") ? shapeGlyph(doc, row.icon) : void 0;
    if (glyph2) {
      button.append(glyph2);
    }
    if (row.disabled && (row.descriptionKey || row.description)) {
      button.title = chunkYKJD2CKV_cjs.homeLabel(state, row.descriptionKey ?? "", row.description ?? "");
      button.setAttribute("aria-description", button.title);
    }
    if (grid && row.thumb) {
      const reason = row.disabled && (row.descriptionKey || row.description);
      button.classList.add("cell");
      button.setAttribute("aria-label", label);
      button.title = reason ? `${label}
${chunkYKJD2CKV_cjs.homeLabel(state, row.descriptionKey ?? "", row.description ?? "")}` : label;
      button.addEventListener("mousedown", (event) => event.preventDefault());
      button.addEventListener("click", () => pick(row.value));
      rows.push(button);
      continue;
    }
    const text = doc.createElement("span");
    text.className = "label";
    text.textContent = label;
    if (row.fontFamily) {
      text.style.fontFamily = row.fontFamily;
    }
    button.append(text);
    if (checked) {
      const mark = doc.createElement("span");
      mark.className = "mark";
      mark.setAttribute("aria-hidden", "true");
      mark.textContent = "\u2022";
      button.append(mark);
    }
    button.addEventListener("mousedown", (event) => event.preventDefault());
    button.addEventListener("click", () => pick(row.value));
    rows.push(button);
  }
  menu.replaceChildren(...rows);
}

// src/pptx/web-components/ribbon-home-popup.ts
var FOCUSABLE = 'button:not(:disabled), [role="menuitem"]:not(button, [aria-disabled="true"]), input';
function menuTargets(menu) {
  return [...menu.querySelectorAll(FOCUSABLE)].filter(
    (item) => item.ownerDocument.defaultView?.getComputedStyle(item).display !== "none"
  );
}
function createHomePopup(doc, slot, trigger, role, label, onChange) {
  const el = doc.createElement("section");
  el.className = "popup";
  el.hidden = true;
  let opened = false;
  let keyboard = false;
  el.addEventListener("click", (event) => keyboard = event.detail === 0, true);
  const reposition = () => {
    if (!opened) {
      return;
    }
    chunkJRDBDVHA_cjs.placePopupAt(el, slot.getBoundingClientRect());
  };
  const scroll = (event) => {
    if (!event.composedPath().includes(el)) reposition();
  };
  const outside = (event) => {
    if (!event.composedPath().includes(slot)) {
      close(false);
    }
  };
  const key = (event) => {
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      close(true);
    } else if (event.key === "Tab") {
      close(false);
    }
  };
  const listen = (on) => {
    const view = doc.defaultView;
    const method = on ? "addEventListener" : "removeEventListener";
    doc[method]("pointerdown", outside, true);
    doc[method]("keydown", key, true);
    view?.[method]("resize", reposition);
    doc[method]("scroll", scroll, true);
  };
  function close(focusTrigger = false) {
    if (!opened) {
      return;
    }
    opened = false;
    const holdsFocus = el.contains(doc.activeElement);
    el.hidden = true;
    el.removeAttribute("role");
    trigger.setAttribute("aria-expanded", "false");
    listen(false);
    if (focusTrigger) {
      trigger.focus();
    } else if (holdsFocus) {
      trigger.focus({ preventScroll: true, focusVisible: false });
    }
    onChange(false);
  }
  function open() {
    if (opened) {
      return;
    }
    opened = true;
    el.hidden = false;
    el.setAttribute("role", role);
    el.setAttribute("aria-label", label());
    trigger.setAttribute("aria-expanded", "true");
    listen(true);
    onChange(true);
    reposition();
    if (!el.contains(doc.activeElement)) {
      menuTargets(el)[0]?.focus({ preventScroll: true });
    }
  }
  el.addEventListener("keydown", (event) => {
    const items = menuTargets(el);
    const index = items.indexOf(doc.activeElement);
    const move = (next) => {
      event.preventDefault();
      items[(next + items.length) % items.length]?.focus();
    };
    if (event.key === "ArrowDown") {
      move(index + 1);
    } else if (event.key === "ArrowUp") {
      move(index < 0 ? -1 : index - 1);
    } else if (event.key === "Home") {
      move(0);
    } else if (event.key === "End") {
      move(-1);
    }
    if (event.key === " " || event.key === "Enter") {
      event.stopPropagation();
    }
  });
  trigger.addEventListener("keydown", (event) => {
    if (event.key === "ArrowDown") {
      event.preventDefault();
      event.stopPropagation();
      open();
      menuTargets(el)[0]?.focus();
    }
  });
  slot.append(el);
  return {
    el,
    get isOpen() {
      return opened;
    },
    get viaKeyboard() {
      return keyboard;
    },
    open,
    close,
    toggle: () => opened ? close(false) : open(),
    reposition
  };
}

// src/pptx/web-components/ribbon-home-signature.ts
function popupSignature(control, current, state) {
  const rows = (current?.items ?? control.items ?? []).map((row) => [
    row.value,
    row.label ?? chunkYKJD2CKV_cjs.homeLabel(state, row.labelKey ?? "", row.fallback ?? row.value),
    row.groupKey ? chunkYKJD2CKV_cjs.homeLabel(state, row.groupKey, row.group ?? "") : row.group,
    row.checked,
    row.disabled,
    row.disabled ? chunkYKJD2CKV_cjs.homeLabel(state, row.descriptionKey ?? "", row.description ?? "") : void 0
  ]);
  const previews = current?.layouts?.previews;
  const previewPaths = previews instanceof Map ? [...previews.keys()] : Object.keys(previews ?? {});
  return JSON.stringify([
    current?.value,
    rows,
    current?.colour,
    current?.layouts && [current.layouts.layouts, current.layouts.current, previewPaths],
    [...chunkYKJD2CKV_cjs.HOME_COLOUR_KEYS, "pptx.layoutGallery.empty", "pptx.layoutGallery.current"].map(
      (key) => chunkYKJD2CKV_cjs.homeLabel(state, key, "")
    )
  ]);
}

// src/pptx/web-components/ribbon-home-controls.ts
function buildPopupControl(ctx, control) {
  const { doc } = ctx;
  const slot = doc.createElement("div");
  slot.className = "slot";
  slot.dataset.ribbonControl = control.id;
  const main = makeHomeButton(
    doc,
    control,
    (intent) => control.caret ? ctx.request(intent) : popup.toggle()
  );
  addButtonContent(doc, main, control);
  slot.append(main);
  const haspopup = control.kind === "menu" ? "menu" : "dialog";
  let caret;
  if (control.caret) {
    slot.dataset.pptxChrome = "split-button";
    if (control.large) slot.dataset.splitSize = "large";
    main.dataset.pptxChrome ??= "split-main";
    caret = makeHomeButton(doc, control, () => popup.toggle(), "caret");
    caret.dataset.pptxChrome = "split-caret";
    if (control.large) {
      caret.dataset.size = "caret";
    }
    caret.append(chunkYKJD2CKV_cjs.createRibbonControlIcon(doc, "home.slides.caret"));
    for (const [name, value] of Object.entries(control.caret.attrs ?? {})) {
      caret.setAttribute(name, value);
    }
    slot.append(caret);
  }
  const trigger = caret ?? main;
  trigger.setAttribute("aria-haspopup", haspopup);
  trigger.setAttribute("aria-expanded", "false");
  let latest = { controls: {} };
  let disposeArtwork;
  let painted = "";
  const key = chunkYKJD2CKV_cjs.homeControlKey(control);
  const popup = createHomePopup(
    doc,
    slot,
    trigger,
    haspopup,
    () => trigger.title,
    (open) => {
      if (open) {
        paint();
      } else {
        disposeArtwork?.();
        disposeArtwork = void 0;
      }
      ctx.popupChange(control.id, open);
    }
  );
  const choose = (picked, ref) => {
    popup.close(popup.viaKeyboard);
    const shapes = control.id === "home.drawing.shapes";
    const value = shapes ? chunkYKJD2CKV_cjs.homeShapeValue(String(picked)) : picked;
    if (shapes) {
      chunk2UF7LPUU_cjs.pushRecentShape(String(value));
    }
    ctx.request(ref ? { id: control.id, value, ref } : { id: control.id, value });
  };
  function paint() {
    const current = latest.controls[key];
    painted = popupSignature(control, current, latest);
    disposeArtwork?.();
    disposeArtwork = void 0;
    if (control.kind === "colour" && control.colour) {
      paintHomeColour(
        doc,
        popup.el,
        control.colour,
        current?.colour,
        current?.value,
        latest,
        (hex, ref) => choose(hex, ref)
      );
    } else if (control.kind === "layout") {
      disposeArtwork = paintHomeLayouts(
        doc,
        popup.el,
        current?.layouts,
        latest,
        ctx.artwork(),
        (path) => choose(path)
      );
      if (control.id === "home.slides.newSlide") {
        paintSlideTemplatesEntry(doc, popup.el, latest, () => {
          popup.close(popup.viaKeyboard);
          ctx.request({ id: "home.slides.slideTemplates" });
        });
      }
    } else {
      paintHomeMenu(
        doc,
        popup.el,
        current?.items ?? control.items ?? [],
        latest,
        current?.value,
        (value) => choose(value),
        Boolean(control.grid)
      );
    }
    popup.reposition();
  }
  const buttons = [[key, main]];
  if (caret) {
    buttons.push([`${control.id}#caret`, caret]);
  }
  return {
    node: slot,
    anchor: slot,
    buttons,
    sync(state) {
      latest = state;
      const current = state.controls[key];
      syncHomeButton(main, control, state, current, { hideSelf: Boolean(caret) });
      if (caret) {
        syncHomeButton(caret, control, state, state.controls[`${control.id}#caret`], {
          caret: true
        });
      } else {
        slot.hidden = Boolean(current?.hidden);
      }
      const triggerState = caret ? state.controls[`${control.id}#caret`] : current;
      if (triggerState?.disabled || triggerState?.hidden || current?.hidden) {
        popup.close();
      } else if (popup.isOpen && popupSignature(control, current, state) !== painted) {
        paint();
      }
    }
  };
}
function selectOptions(doc, rows, state) {
  const nodes = [];
  const signature = [];
  let group;
  for (const row of rows) {
    const option = doc.createElement("option");
    option.value = row.value;
    const label = row.label ?? chunkYKJD2CKV_cjs.homeLabel(state, row.labelKey ?? "", row.fallback ?? row.value);
    option.textContent = label;
    if (row.fontFamily) {
      option.style.fontFamily = row.fontFamily;
      option.dataset.displayLabel = label;
    }
    if (row.description) {
      option.dataset.description = row.description;
    }
    signature.push(`${row.group ?? ""}|${row.value}|${label}|${row.description ?? ""}`);
    if (row.group === void 0) {
      group = void 0;
      nodes.push(option);
      continue;
    }
    if (group?.label !== row.group) {
      group = doc.createElement("optgroup");
      group.label = row.group;
      nodes.push(group);
    }
    group.append(option);
  }
  return { nodes, signature: signature.join("\n") };
}
function buildSelectControl(ctx, control) {
  const { doc } = ctx;
  const select = doc.createElement("pptx-ui-select");
  select.setAttribute("variant", control.select?.icon ? "ribbon-icon" : "ribbon-font");
  select.dataset.ribbonControl = control.id;
  if (control.id === "home.paragraph.lineSpacing") {
    select.setAttribute("commit-on-reselect", "");
  }
  if (control.select?.picker) {
    select.dataset.fontPicker = control.select.picker;
  }
  if (control.select?.icon) {
    const icon2 = chunkYKJD2CKV_cjs.createRibbonControlIcon(doc, control.id);
    icon2.setAttribute("slot", "icon");
    select.append(icon2);
  }
  const key = chunkYKJD2CKV_cjs.homeControlKey(control);
  let signature = "";
  select.addEventListener("change", () => {
    ctx.request({ id: control.id, value: select.value });
  });
  return {
    node: select,
    anchor: select,
    buttons: [],
    sync(state) {
      const current = state.controls[key];
      const label = chunkYKJD2CKV_cjs.homeLabel(state, control.labelKey, control.fallback);
      if (select.getAttribute("aria-label") !== label) {
        select.setAttribute("aria-label", label);
        select.requestUpdate?.();
      }
      select.title = label;
      select.hidden = Boolean(current?.hidden);
      const { nodes, signature: next } = selectOptions(
        doc,
        current?.items ?? control.items ?? [],
        state
      );
      if (next !== signature) {
        signature = next;
        for (const child of [...select.children]) {
          if (child.getAttribute("slot") !== "icon") {
            child.remove();
          }
        }
        select.append(...nodes);
      }
      if (current?.value !== void 0 && select.getAttribute("value") !== String(current.value)) {
        select.value = String(current.value);
      }
      select.disabled = Boolean(current?.disabled);
    }
  };
}
function buildNumberControl(ctx, control) {
  const input = ctx.doc.createElement("input");
  input.type = "number";
  input.className = "num";
  input.dataset.ribbonControl = control.id;
  input.min = String(control.number?.min ?? 0);
  input.max = String(control.number?.max ?? 100);
  input.step = String(control.number?.step ?? 1);
  input.addEventListener("keydown", (event) => event.stopPropagation());
  input.addEventListener("change", () => {
    const next = input.valueAsNumber;
    if (Number.isFinite(next)) {
      ctx.request({ id: control.id, value: Math.max(control.number?.min ?? 0, next) });
    }
  });
  const key = chunkYKJD2CKV_cjs.homeControlKey(control);
  return {
    node: input,
    anchor: input,
    buttons: [],
    sync(state) {
      const current = state.controls[key];
      const label = chunkYKJD2CKV_cjs.homeLabel(state, control.labelKey, control.fallback);
      input.setAttribute("aria-label", label);
      input.title = label;
      input.disabled = Boolean(current?.disabled);
      input.hidden = Boolean(current?.hidden);
      if (typeof current?.value === "number" && ctx.doc.activeElement !== input) {
        input.value = String(current.value);
      }
    }
  };
}

// src/pptx/web-components/ribbon-home-gallery.ts
function galleryElement(ctx, control, chevronOnly) {
  const gallery = ctx.doc.createElement("pptx-ui-ribbon-gallery");
  gallery.setAttribute("mode", "dropdown");
  if (chevronOnly) {
    gallery.setAttribute("chevron-only", "");
  } else {
    gallery.setAttribute("icon", control.gallery?.icon ?? "palette");
    gallery.setAttribute("data-ribbon-control", control.id);
  }
  gallery.addEventListener("gallery-pick", (event) => {
    event.stopPropagation();
    ctx.request({ id: control.id, value: event.detail.itemId });
  });
  return gallery;
}
function syncGallery(gallery, control, state) {
  const current = state.controls[chunkYKJD2CKV_cjs.homeControlKey(control)];
  const translate = state.translate;
  gallery.translateLabel = (key, params) => {
    const value = translate?.(key) ?? key;
    return params ? value.replace(/\{\{\s*(\w+)\s*\}\}/gu, (_, name) => String(params[name] ?? "")) : value;
  };
  const descriptor = current?.gallery?.descriptor;
  gallery.descriptor = descriptor && control.id === "home.drawing.quickStyles" ? { ...descriptor, labelKey: control.labelKey, label: control.fallback } : descriptor;
  gallery.disabled = Boolean(current?.disabled) || Boolean(current?.gallery?.disabled);
}
function buildGalleryControl(ctx, control) {
  const gallery = galleryElement(ctx, control, false);
  return {
    node: gallery,
    anchor: gallery,
    buttons: [],
    sync(state) {
      syncGallery(gallery, control, state);
      gallery.hidden = Boolean(state.controls[chunkYKJD2CKV_cjs.homeControlKey(control)]?.hidden);
    }
  };
}
function buildListToggleControl(ctx, control) {
  const { doc } = ctx;
  const slot = doc.createElement("div");
  slot.className = "slot";
  slot.dataset.ribbonControl = control.id;
  const button = makeHomeButton(doc, control, ctx.request);
  addButtonContent(doc, button, control);
  const gallery = galleryElement(ctx, control, true);
  slot.append(button, gallery);
  const key = chunkYKJD2CKV_cjs.homeControlKey(control);
  return {
    node: slot,
    anchor: slot,
    buttons: [[key, button]],
    sync(state) {
      const current = state.controls[key];
      syncHomeButton(button, control, state, current, { hideSelf: true });
      slot.hidden = Boolean(current?.hidden);
      syncGallery(gallery, control, state);
    }
  };
}

// src/pptx/web-components/ribbon-home-view.ts
function buildButtonControl(ctx, control) {
  const button = makeHomeButton(ctx.doc, control, ctx.request);
  addButtonContent(ctx.doc, button, control);
  if (control.part) {
    button.dataset.part = control.part;
  } else {
    button.dataset.ribbonControl = control.id;
  }
  const key = chunkYKJD2CKV_cjs.homeControlKey(control);
  return {
    node: button,
    anchor: button,
    buttons: [[key, button]],
    sync: (state) => syncHomeButton(button, control, state, state.controls[key])
  };
}
function buildControl(ctx, control) {
  switch (control.kind) {
    case "select":
      return buildSelectControl(ctx, control);
    case "number":
      return buildNumberControl(ctx, control);
    case "gallery":
      return buildGalleryControl(ctx, control);
    case "menu":
    case "colour":
    case "layout":
      return buildPopupControl(ctx, control);
    default:
      return control.gallery ? buildListToggleControl(ctx, control) : buildButtonControl(ctx, control);
  }
}
function createRibbonHomeView(doc, family, request, popupChange, artwork) {
  const spec3 = chunkYKJD2CKV_cjs.RIBBON_HOME_FAMILIES[family];
  const root = doc.createElement("div");
  root.className = "home";
  if (spec3.group) {
    root.dataset.grouped = "";
  }
  const buttons = /* @__PURE__ */ new Map();
  const anchors = /* @__PURE__ */ new Map();
  const built = [];
  const ctx = { doc, request, popupChange, artwork };
  const clusters = spec3.clusters.map((cluster) => {
    const strip = doc.createElement("div");
    strip.className = cluster.free ? "free" : "cluster";
    strip.dataset.pptxChrome = cluster.chrome ?? "control-cluster";
    if (cluster.stack) {
      strip.dataset.stack = "";
    }
    for (const control of cluster.controls) {
      const item = buildControl(ctx, control);
      built.push(item);
      for (const [key, button] of item.buttons) {
        buttons.set(key, button);
      }
      if (!anchors.has(control.id)) {
        anchors.set(control.id, item.anchor);
      }
      strip.append(item.node);
    }
    return strip;
  });
  let content = clusters;
  if (spec3.wrapper) {
    const wrap = doc.createElement("span");
    wrap.className = "wrap";
    wrap.dataset.ribbonControl = spec3.wrapper.id;
    wrap.dataset.pptxChrome = spec3.wrapper.chrome ?? "control-wrapper";
    wrap.append(...clusters);
    anchors.set(spec3.wrapper.id, wrap);
    content = [wrap];
  }
  const group = spec3.group ? doc.createElement("div") : void 0;
  const caption2 = doc.createElement("span");
  if (group) {
    group.className = "group";
    group.dataset.ribbonGroup = spec3.group?.id;
    group.dataset.pptxChrome = "home-group";
    group.setAttribute("role", "group");
    const row = doc.createElement("div");
    row.className = "row";
    if (spec3.group?.rowChrome) {
      row.dataset.pptxChrome = spec3.group.rowChrome;
    }
    row.append(...content);
    caption2.className = "caption";
    caption2.dataset.pptxChrome = "ribbon-group-label";
    group.append(row, caption2);
    root.append(group);
  } else {
    root.append(...content);
  }
  const sync = (state) => {
    if (group && spec3.group) {
      const label = chunkYKJD2CKV_cjs.homeLabel(state, spec3.group.captionKey, spec3.group.fallback);
      caption2.textContent = label;
      group.setAttribute("aria-label", label);
    }
    for (const item of built) {
      item.sync(state);
    }
  };
  const anchor = (id) => anchors.get(id);
  return { root, sync, buttons, anchor };
}

// src/pptx/web-components/ribbon-home.ts
function definePptxRibbonHome(registry, family) {
  const tag = `pptx-ui-ribbon-home-${family}`;
  if (registry.get(tag)) {
    return;
  }
  class RibbonHome extends chunkYKQC6SDC_cjs.OfficeElement {
    static styles = chunkYKQC6SDC_cjs.controlStyles(ribbon_home_default);
    model = { controls: {} };
    layoutArtwork;
    view = createRibbonHomeView(
      this.ownerDocument,
      family,
      (intent) => {
        if (chunkYKJD2CKV_cjs.canRequestHome(family, this.model, intent)) {
          if (intent.id === "home.addIns.addIns") {
            const host2 = chunkZNJIQQX4_cjs.officeAddInsMount(this);
            if (host2)
              void chunkZNJIQQX4_cjs.openOfficeAddIns(
                host2,
                "myAddIns",
                (label) => chunkYKJD2CKV_cjs.homeLabel(this.model, `pptx.addIns.${label}`, label),
                "powerpoint",
                chunkYKJD2CKV_cjs.homeLabel(this.model, "pptx.addIns.manifestLocale", "en")
              );
            return;
          }
          this.dispatchEvent(
            new CustomEvent("home-request", { detail: intent, bubbles: true, composed: true })
          );
        }
      },
      (id, open) => this.dispatchEvent(
        new CustomEvent("home-popup", { detail: { id, open }, bubbles: true, composed: true })
      ),
      () => this.layoutArtwork
    );
    anchor(id) {
      return this.view.anchor(id);
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.sync();
    }
    render() {
      return lit.html`<slot></slot>`;
    }
    connectedCallback() {
      super.connectedCallback();
      attachRibbonHomeStyles(this.ownerDocument);
      this.sync();
    }
    sync() {
      if (!this.contains(this.view.root)) {
        this.append(this.view.root);
      }
      this.view.sync(this.model);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, tag, RibbonHome);
}
var definePptxRibbonHomeClipboard = (registry) => definePptxRibbonHome(registry, "clipboard");
var definePptxRibbonHomeFont = (registry) => definePptxRibbonHome(registry, "font");
var definePptxRibbonHomeParagraph = (registry) => definePptxRibbonHome(registry, "paragraph");
var definePptxRibbonHomeEditing = (registry) => definePptxRibbonHome(registry, "editing");
var definePptxRibbonHomeAddIns = (registry) => definePptxRibbonHome(registry, "add-ins");
var definePptxRibbonHomeSlides = (registry) => definePptxRibbonHome(registry, "slides");
var definePptxRibbonHomeDrawing = (registry) => definePptxRibbonHome(registry, "drawing");
var definePptxRibbonHomeArrangeAlign = (registry) => definePptxRibbonHome(registry, "arrange-align");
var definePptxRibbonHomeArrangeFlip = (registry) => definePptxRibbonHome(registry, "arrange-flip");
var definePptxRibbonHomeArrangeOrder = (registry) => definePptxRibbonHome(registry, "arrange-order");
var definePptxRibbonHomeArrangeEdit = (registry) => definePptxRibbonHome(registry, "arrange-edit");
var definePptxRibbonHomeFontPicker = (registry) => definePptxRibbonHome(registry, "font-picker");
var definePptxRibbonHomeArrangePainter = (registry) => definePptxRibbonHome(registry, "arrange-painter");
var definePptxRibbonHomeArrangeShape = (registry) => definePptxRibbonHome(registry, "arrange-shape");
var definePptxRibbonHomePictureSize = (registry) => definePptxRibbonHome(registry, "picture-size");
var definePptxRibbonHomeChartSelection = (registry) => definePptxRibbonHome(registry, "chart-selection");

// src/pptx/web-components/ribbon-insert-styles.ts
var RIBBON_INSERT_STYLES = `
:host { display:inline-flex; align-items:stretch; flex:none; color:var(--pptx-foreground,#f8fafc); font:inherit; }
[hidden] { display:none !important; }
:host[hidden] { display:none !important; }
.stack { display:flex; flex-direction:column; justify-content:flex-start; gap:2px; }
.trigger,.list button { font:inherit; color:inherit; box-sizing:border-box; }
.trigger { display:inline-flex; align-items:center; justify-content:flex-start; gap:6px; min-height:24px; min-width:0; padding:0 6px; border:0; border-radius:4px; background:transparent; cursor:pointer; font-size:12px; line-height:16px; }
.trigger:hover:not(:disabled),.list button:hover { background:var(--pptx-accent,#33334d); }
.trigger:active:not(:disabled) { background:color-mix(in srgb,var(--pptx-accent,#33334d) 70%,var(--pptx-primary,#6366f1)); }
.trigger:disabled,.list button:disabled { opacity:.35; cursor:not-allowed; }
.trigger:focus-visible,.list button:focus-visible { outline:2px solid var(--pptx-ring,#6366f1); outline-offset:2px; }
svg { width:16px; height:16px; flex:none; fill:none; stroke:currentColor; stroke-width:1.5; stroke-linecap:round; stroke-linejoin:round; }
.trigger svg:first-child { color:var(--pptx-primary,#6366f1); }
.trigger svg:last-child { width:10px; height:10px; margin-inline-start:auto; }
/* Office large command: a 32px glyph over the label with the chevron beneath. */
.trigger.large { flex-direction:column; align-items:center; justify-content:flex-start; gap:2px; min-width:48px; max-width:80px; height:66px; padding:3px 4px; text-align:center; line-height:15px; }
.trigger.large svg:first-child { width:32px; height:32px; stroke-width:1.4; }
.trigger.large svg:last-child { width:8px; height:8px; margin:0; stroke-width:1.8; }
.menu { position:relative; display:inline-flex; }
/* Keep the direct recording button on the same baselines as the Video and Audio menus. */
pptx-ui-ribbon-group[data-ribbon-group="insert.media"]:not([data-scale]) .trigger.large { padding-block-start:var(--office-space-0,2px); }
pptx-ui-ribbon-group[data-ribbon-group="insert.media"][data-scale="icons"] pptx-ui-ribbon-command::part(button) { min-height:var(--office-control-height,24px); height:var(--office-control-height,24px); padding-inline:6px; }
 /* Office split button: the face runs the default command, the chevron below opens the menu. */
.menu.split { flex-direction:column; align-items:stretch; }
.primary { display:flex; flex-direction:column; align-items:center; justify-content:flex-start; gap:2px; box-sizing:border-box; min-width:48px; max-width:80px; height:50px; padding:3px 4px 0; border:0; border-radius:4px 4px 0 0; background:transparent; color:inherit; font:inherit; font-size:12px; line-height:15px; text-align:center; cursor:pointer; }
.primary svg { width:32px; height:32px; flex:none; fill:none; stroke:var(--pptx-primary,#6366f1); stroke-width:1.4; stroke-linecap:round; stroke-linejoin:round; }
.primary:hover:not(:disabled) { background:var(--pptx-accent,#33334d); }
.primary:disabled { opacity:.35; cursor:not-allowed; }
.primary:focus-visible { outline:2px solid var(--pptx-ring,#6366f1); outline-offset:2px; }
.trigger.caret { justify-content:center; width:100%; min-height:0; height:16px; padding:0; border-radius:0 0 4px 4px; }
.trigger.caret svg:first-child { width:8px; height:8px; margin:0; color:inherit; stroke-width:1.8; }
/* Narrow window (Office scaling): a group steps small with labels, then small icons only. */
pptx-ui-ribbon-group[data-scale] .trigger.large { flex-direction:row; align-items:center; justify-content:flex-start; gap:6px; min-width:0; max-width:none; height:24px; padding:0 6px; }
pptx-ui-ribbon-group[data-scale] .trigger.large svg:first-child { width:16px; height:16px; stroke-width:1.5; }
pptx-ui-ribbon-group[data-scale] .trigger.large svg:last-child { width:10px; height:10px; margin-inline-start:auto; }
pptx-ui-ribbon-group[data-scale] .menu.split { flex-direction:row; align-items:center; }
pptx-ui-ribbon-group[data-scale] .primary { flex-direction:row; align-items:center; justify-content:flex-start; gap:6px; min-width:0; max-width:none; height:24px; padding:0 6px; border-radius:4px; }
pptx-ui-ribbon-group[data-scale] .primary svg { width:16px; height:16px; stroke-width:1.5; }
pptx-ui-ribbon-group[data-scale] .trigger.caret { width:18px; height:24px; border-radius:4px; }
pptx-ui-ribbon-group[data-scale="icons"] .label { display:none; }
pptx-ui-ribbon-group[data-scale="icons"] .trigger.large svg:last-child { margin-inline-start:0; }
${TABLE_PICKER_CSS}
.list .heading { padding:4px 12px 2px; font-size:11px; opacity:.7; }
.list.grid .heading { grid-column:1 / -1; padding:2px 2px 0; }
.list button[aria-current] { font-weight:600; background:var(--pptx-accent,#33334d); }
.list { position:fixed; z-index:1200; display:flex; flex-direction:column; min-width:170px; max-width:calc(100vw - 16px); max-height:65vh; overflow:auto; padding:4px 0; background:var(--pptx-popover,#111827); border:1px solid var(--pptx-border,#374151); border-radius:var(--_office-look-menu-radius,6px); box-shadow:var(--_office-look-menu-shadow,0 8px 24px #0005); }
.list[hidden] { display:none; }
.list button { display:flex; align-items:center; gap:8px; width:100%; min-height:28px; padding:4px 12px; border:0; background:transparent; font-size:12px; text-align:left; cursor:pointer; }
.list svg { width:16px; height:16px; }
.list.grid { display:grid; grid-template-columns:repeat(8,32px); gap:2px; min-width:0; padding:6px; }
.list.grid button { width:32px; min-height:32px; height:32px; padding:0; justify-content:center; border-radius:4px; }
.list.grid svg { width:18px; height:18px; }
@media (max-width:767px) {
	:host { flex-wrap:wrap; max-width:100%; }
}
@media (pointer:coarse),(max-width:900px) {
	.list button { min-height:44px; }
	.list.grid { grid-template-columns:repeat(6,44px); }
	.list.grid button { width:44px; height:44px; }
	.trigger { min-height:44px; min-width:44px; }
	.trigger.caret { min-height:24px; height:24px; }
}
@media (forced-colors:active) {
	.list { border-color:ButtonText; }
	.list button[aria-current] { forced-color-adjust:none; background:Highlight; color:HighlightText; }
	.trigger svg:first-child { color:ButtonText; }
	.trigger:focus-visible,.list button:focus-visible { outline-color:Highlight; }
	.trigger:disabled,.primary:disabled { color:GrayText; opacity:1; }
	.primary svg { stroke:ButtonText; }
}
`;
function attachRibbonInsertStyles(doc) {
  attachScopedRibbonStyles(
    doc,
    "pptx-ui-insert-styles",
    "pptx-ui-ribbon-insert",
    RIBBON_INSERT_STYLES
  );
}

// src/pptx/web-components/text-box-drawing.ts
function createTextBoxDrawing(host2, read) {
  const doc = host2.ownerDocument;
  let session;
  function cancel() {
    session?.cancel();
    session = void 0;
  }
  function start() {
    cancel();
    const state = read();
    const target = state.getGraphicTarget?.();
    const slide = target?.slides[target.slideIndex];
    const stage = host2.closest("[data-pptx-editor-chrome]")?.querySelector(chunk6LAV7QXT_cjs.DRAW_STAGE);
    if (!state.editable || !target?.insertTextBox || !slide || !stage) return;
    const { width, height } = target.canvasSize;
    if (!(width > 0 && height > 0)) return;
    const layer = doc.createElement("div");
    layer.dataset.pptxDrawTextBox = "";
    layer.style.cssText = "position:absolute;inset:0;z-index:10000;cursor:crosshair;touch-action:none;user-select:none;pointer-events:auto";
    const hint = doc.createElement("span");
    hint.setAttribute("role", "status");
    hint.style.cssText = "position:absolute;top:12px;left:50%;transform:translateX(-50%);padding:6px 12px;border-radius:4px;background:var(--pptx-popover,#fff);color:var(--pptx-popover-foreground,#222);box-shadow:0 1px 6px #0003;font:14px/1.4 system-ui;text-align:center;pointer-events:none";
    const preview = doc.createElement("div");
    preview.style.cssText = "position:absolute;box-sizing:border-box;border:2px dashed var(--pptx-primary,#b7472a);background:color-mix(in srgb,var(--pptx-primary,#b7472a) 8%,transparent);pointer-events:none";
    preview.hidden = true;
    layer.append(hint, preview);
    stage.append(layer);
    hint.textContent = chunkYKJD2CKV_cjs.insertLabel(state, [
      "pptx.insert.drawTextBoxHint",
      "Drag on the slide to draw a text box. Press Esc to cancel."
    ]);
    const listeners = new AbortController();
    const { signal } = listeners;
    const live = () => {
      const next = read();
      const current = next.editable ? next.getGraphicTarget?.() : void 0;
      return layer.isConnected && current?.slides[current.slideIndex] === slide && current.canvasSize.width === width && current.canvasSize.height === height ? current.insertTextBox : void 0;
    };
    session = {
      current: () => !!live(),
      cancel() {
        listeners.abort();
        layer.remove();
      }
    };
    const point = (event) => chunkYKJD2CKV_cjs.clientToSlidePoint(layer, event.clientX, event.clientY, width, height);
    let drag;
    function bounds(event) {
      if (!drag || drag.id !== event.pointerId) return;
      event.stopPropagation();
      const tap = Math.hypot(event.clientX - drag.clientX, event.clientY - drag.clientY) < 3;
      return chunk6LAV7QXT_cjs.drawnTextBoxBounds({ width, height }, drag.start, point(event), tap);
    }
    layer.addEventListener(
      "pointerdown",
      (event) => {
        event.stopPropagation();
        event.preventDefault();
        if (event.button !== 0 || drag) return;
        drag = {
          id: event.pointerId,
          start: point(event),
          clientX: event.clientX,
          clientY: event.clientY
        };
        layer.setPointerCapture?.(event.pointerId);
        hint.hidden = true;
      },
      { signal }
    );
    layer.addEventListener(
      "pointermove",
      (event) => {
        const box = bounds(event);
        if (!box) return;
        preview.hidden = false;
        preview.style.left = box.x / width * 100 + "%";
        preview.style.top = box.y / height * 100 + "%";
        preview.style.width = box.width / width * 100 + "%";
        preview.style.height = box.height / height * 100 + "%";
      },
      { signal }
    );
    layer.addEventListener(
      "pointerup",
      (event) => {
        const box = bounds(event);
        if (!box) return;
        const insert = live();
        cancel();
        insert?.(box);
      },
      { signal }
    );
    for (const type of ["pointercancel", "lostpointercapture"]) {
      layer.addEventListener(
        type,
        (event) => {
          if (drag?.id === event.pointerId) cancel();
        },
        { signal }
      );
    }
    doc.addEventListener(
      "pointerdown",
      (event) => {
        if (!event.composedPath().includes(layer)) cancel();
      },
      { capture: true, signal }
    );
    doc.addEventListener(
      "keydown",
      (event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          event.stopImmediatePropagation();
          cancel();
          host2.querySelector(
            '[data-ribbon-control="insert.text.textBox"] .trigger'
          )?.focus();
        } else if (event.key === "Tab") cancel();
      },
      { capture: true, signal }
    );
    doc.defaultView?.addEventListener("blur", cancel, { signal });
  }
  return {
    start,
    cancel,
    sync() {
      if (session && !session.current()) cancel();
    }
  };
}

// src/pptx/web-components/ribbon-insert-view.ts
var RECENT_PREFIX = "recent:";
var TEMPLATES_ID = "__slideTemplates__";
var CHART_DIALOG_ID = "__chartDialog__";
var FREEFORM_ICONS = { freeformShape: "penTool", curve: "spline" };
var FREEFORM_FALLBACKS = {
  freeformShape: "Freeform: Shape",
  curve: "Curve"
};
var FREEFORM_TIPS = {
  freeformShape: [
    "pptx.insert.freeformShapeTip",
    "Draw a custom shape with straight segments or freehand lines."
  ],
  curve: ["pptx.insert.curveTip", "Draw a smooth curve by placing points on the slide."]
};
var UNSUPPORTED = ["pptx.insert.unavailable", "Not available in this viewer yet."];
var NEEDS_SELECTION = ["pptx.insert.needsSelection", "Select an object first."];
function createRibbonInsertView(doc, request) {
  const groups = /* @__PURE__ */ new Map();
  const group = (id, ...children) => {
    const el = doc.createElement("pptx-ui-ribbon-group");
    el.dataset.ribbonGroup = id;
    el.append(...children);
    groups.set(id, el);
    return el;
  };
  const stack = (...children) => {
    const el = doc.createElement("div");
    el.className = "stack";
    el.append(...children);
    return el;
  };
  const command = (icon2, compact, run, control) => {
    const el = doc.createElement("pptx-ui-ribbon-command");
    if (control) {
      el.dataset.ribbonControl = control;
    }
    if (control === "insert.symbols.symbol") {
      el.addEventListener("pointerdown", (event) => chunkYKJD2CKV_cjs.preserveInlineSymbolCaret(event, doc));
    }
    el.setAttribute("icon", icon2);
    el.toggleAttribute("compact", compact);
    el.addEventListener("command-request", (event) => event.stopPropagation());
    el.addEventListener("click", () => {
      if (!el.hasAttribute("disabled")) {
        run();
      }
    });
    return el;
  };
  const stageThenInsert = (stage, insert) => {
    request(stage);
    setTimeout(() => request(insert), 50);
  };
  const menus = [];
  const built = [];
  const scales = /* @__PURE__ */ new Map();
  const groupOf = /* @__PURE__ */ new Map();
  for (const spec3 of chunkYKJD2CKV_cjs.INSERT_GROUPS) {
    for (const item of spec3.items.flat()) {
      groupOf.set(item.control, spec3.id);
    }
  }
  const scaleOf = (spec3) => scales.get(groupOf.get(spec3.control) ?? "") ?? "large";
  const applyScale = (el, spec3) => {
    el.toggleAttribute("compact", !spec3.large || scaleOf(spec3) !== "large");
    el.toggleAttribute(
      "icon-only",
      scaleOf(spec3) === "icons" && groupOf.get(spec3.control) !== "insert.addIns"
    );
  };
  const tooltip = (spec3, text, reason) => {
    const lines = [text(spec3.label), text(spec3.tip)];
    if (reason === "unsupported") {
      lines.push(text(UNSUPPORTED));
    } else if (reason === "selection") {
      lines.push(text(NEEDS_SELECTION));
    } else if (reason === "existingCameo") {
      lines.push(text(["pptx.cameo.existing", "This slide already has a Cameo."]));
    }
    return lines.join("\n");
  };
  const addMenu = (spec3, menu, sync2) => {
    menus.push(menu);
    built.push({ spec: spec3, el: menu.el, sync: sync2 });
  };
  const buildShapes = (spec3) => {
    let repaint = () => {
    };
    const menu = createInsertMenu(
      doc,
      spec3.control,
      "shapes",
      (id) => {
        const item = chunk2UF7LPUU_cjs.shapeGalleryItem(id.replace(RECENT_PREFIX, ""));
        if (!item) {
          return;
        }
        const action = item.action;
        if (action.kind === "shape") {
          stageThenInsert(
            { kind: "shapeType", value: action.value },
            { kind: "shape", value: action.value }
          );
        } else if (action.kind === "actionButton") {
          request({ kind: "actionButton", value: action.value });
        } else if (action.kind === "freeform") {
          request({ kind: "freeform", value: action.value });
        } else {
          return;
        }
        chunk2UF7LPUU_cjs.pushRecentShape(item.id);
        repaint();
      },
      { large: true, grid: true }
    );
    addMenu(spec3, menu, (state, text) => {
      repaint = () => {
        const items = [];
        for (const section of chunk2UF7LPUU_cjs.shapeGallerySections()) {
          const heading = text([section.headingKey, section.heading]);
          for (const item of section.items) {
            const name = text([item.labelKey, item.fallback]);
            const unsupported = item.action.kind === "unsupported";
            items.push({
              id: section.id === "recent" ? `${RECENT_PREFIX}${item.id}` : item.id,
              label: name,
              glyph: item.path,
              viewBox: chunk2UF7LPUU_cjs.SHAPE_THUMB_VIEW_BOX,
              section: heading,
              ...unsupported ? { disabled: true, title: `${name}
${text(UNSUPPORTED)}` } : {}
            });
          }
        }
        menu.sync({
          label: text(spec3.label),
          title: tooltip(spec3, text, null),
          items,
          disabled: !state.editable,
          menuLabel: text(["pptx.insert.shapeType", "Shape type"])
        });
      };
      repaint();
    });
    return menu.el;
  };
  const buildChart = (spec3) => {
    const menu = createInsertMenu(
      doc,
      spec3.control,
      "chart",
      (value) => value === CHART_DIALOG_ID ? request({ kind: "chartDialog" }) : stageThenInsert({ kind: "chartType", value }, { kind: "chart", value }),
      { large: true }
    );
    addMenu(spec3, menu, (state, text) => {
      menu.sync({
        label: text(spec3.label),
        title: tooltip(spec3, text, null),
        items: [
          ...chunkUGSHCUGS_cjs.INSERT_CHART_TYPES.map((item) => ({
            id: item.id,
            label: text([item.labelKey, item.label]),
            glyph: chunkYKJD2CKV_cjs.RIBBON_INSERT_ICON_PATHS.chart,
            viewBox: "0 0 20 20"
          })),
          // The whole gallery with previews, grouping and title, as PowerPoint's Chart button opens.
          ...state.chartDialogAvailable ? [
            {
              id: CHART_DIALOG_ID,
              label: text(["pptx.ribbon.insertChartDialog", "Insert Chart..."])
            }
          ] : []
        ],
        disabled: !state.editable,
        menuLabel: text(["pptx.ribbon.chartType", "Chart type"])
      });
    });
    return menu.el;
  };
  const buildAction = (spec3) => {
    const menu = createInsertMenu(
      doc,
      spec3.control,
      "action",
      (value) => request({ kind: "actionButton", value }),
      { large: true }
    );
    addMenu(spec3, menu, (state, text) => {
      const actionTitle = text(["pptx.ribbon.insertActionButton", "Insert action button"]);
      menu.sync({
        label: text(spec3.label),
        title: tooltip(spec3, text, null),
        items: chunkYKJD2CKV_cjs.ACTION_BUTTON_PRESETS.map((item) => ({
          id: item.shapeType,
          label: text([chunkYKJD2CKV_cjs.actionButtonLabelKey(item.shapeType), item.label]),
          glyph: item.iconPath
        })),
        disabled: !state.editable,
        menuLabel: actionTitle
      });
    });
    return menu.el;
  };
  const buildLayouts = (spec3) => {
    const menu = createInsertMenu(
      doc,
      spec3.control,
      spec3.icon,
      (value) => request(value === TEMPLATES_ID ? { kind: "slideTemplates" } : { kind: "newSlide", value }),
      { large: true, split: { primary: () => request({ kind: "newSlide", value: null }) } }
    );
    addMenu(spec3, menu, (state, text) => {
      const status = chunkYKJD2CKV_cjs.insertControlStatus(state, spec3);
      const layouts = state.layouts ?? [];
      menu.sync({
        label: text(spec3.label),
        title: tooltip(spec3, text, status.reason),
        menuTitle: `${text(spec3.label)}: ${text(["pptx.ribbon.groupLayouts", "Layouts"])}`,
        items: [
          ...layouts.map((item) => ({
            id: item.path,
            label: item.name,
            section: text(["pptx.ribbon.groupLayouts", "Layouts"]),
            current: item.path === state.currentLayoutPath
          })),
          // PowerPoint has no Slide Templates button: it ends the New Slide menu.
          ...state.slideTemplatesAvailable ? [
            {
              id: TEMPLATES_ID,
              label: text(["pptx.home.slideTemplatesMenu", "Slide Templates..."])
            }
          ] : []
        ],
        disabled: status.disabled || layouts.length === 0 && state.slideTemplatesAvailable !== true,
        // The face adds a slide from a layout; the menu may still hold Slide Templates.
        primaryDisabled: status.disabled || !chunkYKJD2CKV_cjs.canRequestInsert(state, { kind: "newSlide", value: null }),
        menuLabel: text(["pptx.ribbon.groupLayouts", "Layouts"])
      });
    });
    return menu.el;
  };
  const buildMenu = (spec3) => {
    const entries = spec3.menu ?? [];
    let menu;
    const tablePicker = spec3.picker === "table" ? createTablePicker(doc, (rows, columns) => {
      menu.close();
      request({ kind: "table", rows, columns });
    }) : void 0;
    menu = createInsertMenu(
      doc,
      spec3.control,
      spec3.icon,
      (id) => {
        const item = entries.find((candidate) => candidate.id === id);
        if (item?.intent) {
          request(item.intent);
        }
      },
      {
        large: spec3.large,
        ...tablePicker ? { header: tablePicker.el } : {},
        ...spec3.split && spec3.intent ? { split: { primary: () => request(spec3.intent) } } : {}
      }
    );
    addMenu(spec3, menu, (state, text) => {
      const status = chunkYKJD2CKV_cjs.insertControlStatus(state, spec3);
      if (tablePicker) {
        tablePicker.disabled = !state.editable;
        tablePicker.sync({
          heading: text(["pptx.insert.tablePicker", "Insert Table"]),
          size: (columns, rows) => text(["pptx.insert.tableSize", "{{columns}}x{{rows}} Table"]).replace("{{columns}}", String(columns)).replace("{{rows}}", String(rows))
        });
      }
      const items = entries.map((item) => {
        const enabled = chunkYKJD2CKV_cjs.insertEntryEnabled(state, item);
        return {
          id: item.id,
          label: text(item.label),
          disabled: !enabled,
          ...item.intent ? {} : { title: text(UNSUPPORTED) }
        };
      });
      menu.sync({
        label: text(spec3.label),
        title: tooltip(spec3, text, status.reason),
        menuTitle: `${text(spec3.label)}: ${text(["pptx.insert.options", "Options"])}`,
        items,
        disabled: status.disabled,
        menuLabel: spec3.split ? text(["pptx.insert.options", "Options"]) : text(spec3.label)
      });
    });
    return menu.el;
  };
  const buildButton = (spec3) => {
    const el = command(
      spec3.icon,
      !spec3.large,
      () => spec3.intent && request(spec3.intent),
      spec3.control
    );
    built.push({
      spec: spec3,
      el,
      sync(state, text) {
        const status = chunkYKJD2CKV_cjs.insertControlStatus(state, spec3);
        el.setAttribute("label", text(spec3.label));
        el.setAttribute("title", tooltip(spec3, text, status.reason));
        el.toggleAttribute("disabled", status.disabled);
        el.hidden = status.hidden;
        applyScale(el, spec3);
      }
    });
    return el;
  };
  const build = (spec3) => {
    switch (spec3.special) {
      case "shapes":
        return buildShapes(spec3);
      case "chart":
        return buildChart(spec3);
      case "action":
        return buildAction(spec3);
      case "layouts":
        return buildLayouts(spec3);
      default:
        return spec3.menu ? buildMenu(spec3) : buildButton(spec3);
    }
  };
  let armed = null;
  const freeform = chunk2UF7LPUU_cjs.FREEFORM_TOOL_IDS.map((tool) => {
    const el = command(
      FREEFORM_ICONS[tool],
      true,
      () => request({ kind: "freeform", value: armed === tool ? null : tool })
    );
    el.dataset.pptxDrawingTool = tool;
    return { tool, el };
  });
  const freeformStack = stack(...freeform.map(({ el }) => el));
  const largeLayout = /* @__PURE__ */ new Map();
  const stackKids = /* @__PURE__ */ new Map();
  const shown = /* @__PURE__ */ new Map();
  const arrangeGroup = (id) => {
    const el = groups.get(id);
    const scale = scales.get(id) ?? "large";
    const items = largeLayout.get(id);
    for (const [stackEl, kids] of stackKids) {
      if (items.includes(stackEl)) {
        stackEl.replaceChildren(...kids);
      }
    }
    if (scale === "large") {
      el.replaceChildren(...items);
      return;
    }
    const columns = [];
    let pending = [];
    const flush = () => {
      for (let start = 0; start < pending.length; start += 3) {
        columns.push(stack(...pending.slice(start, start + 3)));
      }
      pending = [];
    };
    for (const item of items) {
      if (item === freeformStack) {
        flush();
        columns.push(item);
      } else if (stackKids.has(item)) {
        pending.push(...stackKids.get(item).filter((kid) => !kid.hidden));
      } else if (!item.hidden) {
        pending.push(item);
      }
    }
    flush();
    el.replaceChildren(...columns);
  };
  const layoutGroup = (id) => {
    const group2 = groups.get(id);
    const active = chunkRC3VAESC_cjs.modalActiveElement(doc);
    const focused = group2 && active instanceof HTMLElement && chunkRC3VAESC_cjs.containsComposed(group2, active) ? active : void 0;
    arrangeGroup(id);
    if (focused?.isConnected && chunkRC3VAESC_cjs.modalActiveElement(doc) !== focused)
      focused.focus({ preventScroll: true });
  };
  const root = chunkYKJD2CKV_cjs.INSERT_GROUPS.map((spec3) => {
    const children = [];
    for (const item of spec3.items) {
      if (Array.isArray(item)) {
        const column = stack(...item.map(build));
        stackKids.set(column, [...column.children]);
        children.push(column);
      } else {
        const control = item;
        children.push(build(control));
        if (control.special === "shapes") {
          children.push(freeformStack);
        }
      }
    }
    const el = group(spec3.id, ...children);
    largeLayout.set(spec3.id, children);
    const scaling = chunkYKJD2CKV_cjs.INSERT_GROUP_SCALING[spec3.id];
    if (spec3.items.flat().length > 1) {
      el.dataset.ribbonScalable = "";
    }
    el.dataset.ribbonPriority = String(scaling?.priority ?? 0);
    if (scaling?.lowValue) {
      el.dataset.ribbonCollapseFirst = "";
    }
    el.setRibbonScale = (scale) => {
      scales.set(spec3.id, scale);
      for (const control of built) {
        if (groupOf.get(control.spec.control) === spec3.id && !control.el.matches(".menu")) {
          applyScale(control.el, control.spec);
        }
      }
      for (const { el: tool } of spec3.id === "insert.illustrations" ? freeform : []) {
        tool.removeAttribute("icon-only");
      }
      layoutGroup(spec3.id);
    };
    return el;
  });
  const sync = (state) => {
    const text = (label) => chunkYKJD2CKV_cjs.insertLabel(state, label);
    armed = state.activeFreeformTool ?? null;
    const disabled = !state.editable;
    for (const [id, el] of groups) {
      el.setAttribute("label", text(chunkYKJD2CKV_cjs.INSERT_GROUP_CAPTIONS[id]));
    }
    for (const control of built) {
      control.sync(state, text);
      control.el.hidden = chunkYKJD2CKV_cjs.insertControlStatus(state, control.spec).hidden;
    }
    for (const [id, scale] of scales) {
      const signature = largeLayout.get(id).flatMap((item) => [item, ...stackKids.get(item) ?? []]).map((item) => item.hidden ? "h" : "v").join("");
      if (scale !== "large" && shown.get(id) !== signature) {
        layoutGroup(id);
      }
      shown.set(id, signature);
    }
    const visible = state.freeformTools ?? [];
    freeformStack.hidden = visible.length === 0;
    for (const { tool, el } of freeform) {
      const label = text([chunk2UF7LPUU_cjs.FREEFORM_TOOL_LABEL_KEYS[tool], FREEFORM_FALLBACKS[tool]]);
      el.setAttribute("label", label);
      el.setAttribute("title", `${label}
${text(FREEFORM_TIPS[tool])}`);
      el.hidden = !visible.includes(tool);
      el.setAttribute("pressed", String(armed === tool));
      el.toggleAttribute("active", armed === tool);
      el.toggleAttribute("disabled", disabled);
    }
  };
  return { root, sync, menus };
}

// src/pptx/web-components/ribbon-insert.ts
function definePptxRibbonInsert(registry) {
  if (registry.get("pptx-ui-ribbon-insert")) {
    return;
  }
  class RibbonInsert extends HTMLElement {
    model = {
      editable: false,
      hasSelection: false,
      shapeType: "rect",
      chartKind: "column"
    };
    drawing = createTextBoxDrawing(this, () => this.model);
    insertGraphic = createGraphicInsert(this, () => this.model);
    view = createRibbonInsertView(this.ownerDocument, (intent) => {
      if (chunkYKJD2CKV_cjs.canRequestInsert(this.model, intent)) {
        if (intent.kind === "drawTextBox") {
          this.drawing.start();
          return;
        }
        if (intent.kind === "addIns") {
          const root = chunkZNJIQQX4_cjs.officeAddInsMount(this);
          if (!root) return;
          this.closeMenus();
          void chunkZNJIQQX4_cjs.openOfficeAddIns(
            root,
            intent.value,
            (label) => chunkYKJD2CKV_cjs.insertLabel(this.model, [`pptx.addIns.${label}`, label]),
            "powerpoint",
            ((pair) => chunkYKJD2CKV_cjs.insertLabel(this.model, pair))([
              "pptx.addIns.manifestLocale",
              "en"
            ])
          );
          return;
        }
        if (intent.kind === "graphic" || intent.kind === "zoom" || intent.kind === "workflow") {
          this.insertGraphic(intent);
          return;
        }
        this.dispatchEvent(
          new CustomEvent("insert-request", { detail: intent, bubbles: true, composed: true })
        );
      }
      queueMicrotask(() => this.view.sync(this.model));
    });
    outside = (event) => {
      if (!this.contains(event.target)) {
        this.closeMenus();
      }
    };
    escape = (event) => {
      const open = this.view.menus.find((menu) => menu.isOpen());
      if (event.key === "Escape" && open) {
        event.preventDefault();
        event.stopPropagation();
        open.close();
        open.trigger.focus();
      }
    };
    position = () => this.view.menus.forEach((menu) => menu.place());
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.drawing.sync();
      this.render();
    }
    connectedCallback() {
      attachRibbonInsertStyles(this.ownerDocument);
      this.render();
      this.ownerDocument.addEventListener("pointerdown", this.outside);
      this.ownerDocument.addEventListener("keydown", this.escape, true);
      this.ownerDocument.defaultView?.addEventListener("resize", this.position);
      this.ownerDocument.addEventListener("scroll", this.position, true);
    }
    disconnectedCallback() {
      this.drawing.cancel();
      this.closeMenus();
      queueMicrotask(() => {
        if (!this.isConnected)
          this.querySelector("office-ui-dialog[open]")?.close();
      });
      this.ownerDocument.removeEventListener("pointerdown", this.outside);
      this.ownerDocument.removeEventListener("keydown", this.escape, true);
      this.ownerDocument.defaultView?.removeEventListener("resize", this.position);
      this.ownerDocument.removeEventListener("scroll", this.position, true);
    }
    focusControl(id) {
      const control = this.querySelector(`[data-ribbon-control="${id}"]`);
      (control?.shadowRoot ?? control)?.querySelector("button")?.focus();
    }
    closeMenus() {
      this.view.menus.forEach((menu) => menu.close());
    }
    render() {
      this.view.root.forEach((el, index) => {
        if (this.children[index] !== el) {
          this.insertBefore(el, this.children[index] ?? null);
        }
      });
      this.view.sync(this.model);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-insert", RibbonInsert);
}

// raw-css:src/pptx/web-components/zoom-cover-control.css?raw
var zoom_cover_control_default = ":host {\n	display: flex;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: 0.375rem;\n	grid-column: 1 / -1;\n}\n\nbutton {\n	min-height: 2rem;\n	max-width: 100%;\n	padding: 0.25rem 0.5rem;\n	color: inherit;\n	font: inherit;\n	border: 1px solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-surface);\n}\n\nbutton:not(:disabled):hover {\n	background: var(--office-selected);\n}\n\nbutton:disabled {\n	opacity: 0.5;\n}\n\n[role='status'] {\n	width: 100%;\n}\n\n:host([hidden]) {\n	display: none;\n}\n";

// src/pptx/web-components/zoom-cover-control.ts
var ZoomCoverControl = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(zoom_cover_control_default);
  static properties = {
    state: { attribute: false, noAccessor: true },
    selectedSection: { state: true },
    busy: { state: true },
    failed: { state: true }
  };
  model = { element: void 0, translate: (key) => key };
  constructor() {
    super();
    this.selectedSection = "";
    this.busy = false;
    this.failed = false;
  }
  get state() {
    return this.model;
  }
  set state(value) {
    const previous = this.model;
    this.model = value;
    if (previous.element?.id !== value.element?.id) {
      this.selectedSection = "";
      this.failed = false;
    }
    this.requestUpdate("state", previous);
  }
  get zoom() {
    const element = this.model.element;
    return element?.type === "zoom" ? element : void 0;
  }
  pickCover() {
    this.renderRoot.querySelector("input")?.click();
  }
  async changeCover(event, sectionId) {
    const input = event.currentTarget;
    const file = input.files?.[0];
    const id = this.zoom?.id;
    input.value = "";
    if (!file || !id || this.busy || this.model.disabled) return;
    this.busy = true;
    this.failed = false;
    try {
      const image = await zoomCover(this.ownerDocument, file);
      if (this.isConnected && this.zoom?.id === id) this.commit(sectionId, image);
    } catch {
      if (this.isConnected && this.zoom?.id === id) this.failed = true;
    } finally {
      this.busy = false;
    }
  }
  commit(sectionId, image) {
    const zoom = this.zoom;
    if (!zoom || this.model.disabled) return;
    const cover = {
      zoomImageType: image === void 0 ? "preview" : "cover",
      imageData: image,
      imagePath: void 0
    };
    if (zoom.zoomType !== "summary") {
      this.fire("zoom-cover-patch", cover);
      return;
    }
    if (!zoom.summaryTargets?.some((tile) => tile.sectionId === sectionId)) return;
    this.fire("zoom-cover-patch", {
      summaryTargets: zoom.summaryTargets.map(
        (tile) => tile.sectionId === sectionId ? { ...tile, ...cover } : tile
      )
    });
  }
  render() {
    const zoom = this.zoom;
    this.toggleAttribute("hidden", !zoom);
    if (!zoom) return lit.nothing;
    const t = this.model.translate;
    const summary = zoom.zoomType === "summary";
    const tiles = summary ? zoom.summaryTargets ?? [] : [];
    const tile = tiles.find(({ sectionId: sectionId2 }) => sectionId2 === this.selectedSection) ?? tiles[0];
    const sectionId = tile?.sectionId ?? "";
    const target = summary ? tile : zoom;
    const disabled = this.busy || this.model.disabled === true;
    return lit.html`
			${summary ? lit.html`<pptx-ui-select
							aria-label=${t("pptx.zoom.summaryZoom")}
							.value=${sectionId}
							.disabled=${disabled}
							@change=${(event) => {
      this.selectedSection = event.currentTarget.value;
    }}
							>${tiles.map(
      ({ sectionId: id, title, targetSlideIndex }) => lit.html`<option value=${id}>${title || `#${targetSlideIndex + 1}`}</option>`
    )}</pptx-ui-select
						>` : lit.nothing}
			<button type="button" ?disabled=${disabled || !target} @click=${this.pickCover}
				>${t("pptx.graphic.zoomChangeCover")}</button
			>
			<button
				type="button"
				?disabled=${disabled || target?.zoomImageType !== "cover"}
				@click=${() => this.commit(sectionId)}
				>${t("pptx.graphic.zoomResetCover")}</button
			>
			<input
				type="file"
				accept=${ZOOM_COVER_TYPES}
				hidden
				@change=${(event) => void this.changeCover(event, sectionId)}
			/>
			${this.failed ? lit.html`<span role="status">${t("pptx.graphic.zoomCoverFailed")}</span>` : lit.nothing}
		`;
  }
};
function definePptxZoomCover(registry) {
  if (registry.get("pptx-ui-zoom-cover")) return;
  chunkYKJD2CKV_cjs.definePptxSelect(registry);
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-zoom-cover", ZoomCoverControl);
}

// raw-css:src/pptx/web-components/cameo-preview.css?raw
var cameo_preview_default = ":host {\n	position: absolute;\n	inset: 0;\n	pointer-events: none;\n}\n\nvideo {\n	display: block;\n	width: 100%;\n	height: 100%;\n	object-fit: cover;\n}\n\nvideo[hidden] {\n	display: none;\n}\n\nbutton {\n	position: absolute;\n	top: 50%;\n	left: 50%;\n	transform: translate(-50%, -50%);\n	border: 1px solid var(--office-border);\n	border-radius: 4px;\n	background: var(--office-background);\n	color: var(--office-foreground);\n	padding: 3px 6px;\n	pointer-events: auto;\n}\n\n.camera-icon {\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n\nbutton[aria-pressed='true'] {\n	top: auto;\n	bottom: 8%;\n	transform: translateX(-50%);\n	border-color: var(--office-selected);\n}\n\n[role='status'] {\n	position: absolute;\n	bottom: 12%;\n	inset-inline: 0;\n	text-align: center;\n	color: var(--office-foreground);\n	background: var(--office-background);\n}\n\n@media (forced-colors: active) {\n	button[aria-pressed='true'] {\n		forced-color-adjust: none;\n		border-color: Highlight;\n		background: Highlight;\n		color: HighlightText;\n	}\n	button:focus-visible {\n		outline: 2px solid Highlight;\n		outline-offset: 2px;\n	}\n}\n";

// src/pptx/web-components/cameo-preview.ts
var PptxUiCameoPreview = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(cameo_preview_default);
  static properties = {
    active: { state: true },
    pending: { state: true },
    unavailable: { state: true },
    cameraLabel: { type: String, attribute: "camera-label" },
    unavailableLabel: { type: String, attribute: "unavailable-label" }
  };
  #request = 0;
  #stream;
  disconnectedCallback() {
    this.#stop();
    super.disconnectedCallback();
  }
  render() {
    return lit.html`
			<video ?hidden=${!this.active} muted playsinline autoplay aria-hidden="true"></video>
			<button
				type="button"
				aria-label=${this.cameraLabel ?? "Cameo"}
				aria-pressed=${Boolean(this.active)}
				?disabled=${this.pending}
				@pointerdown=${(event) => event.stopPropagation()}
				@keydown=${this.#keyDown}
				@click=${this.#toggle}
			>
				<svg class="camera-icon" viewBox="0 0 20 20" aria-hidden="true">
					<path d=${chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS.camera}></path>
				</svg>
			</button>
			${this.unavailable ? lit.html`<span role="status">${this.unavailableLabel ?? "Camera unavailable"}</span>` : ""}
		`;
  }
  #keyDown = (event) => {
    if (event.key === " " || event.key === "Enter") event.stopPropagation();
  };
  #toggle = async (event) => {
    event.stopPropagation();
    if (this.active) {
      this.#stop();
      return;
    }
    if (this.pending) return;
    this.unavailable = false;
    this.pending = true;
    const request = ++this.#request;
    try {
      const stream = await this.ownerDocument.defaultView?.navigator.mediaDevices?.getUserMedia({
        video: true,
        audio: false
      });
      if (!stream) throw new Error("Camera unavailable");
      const video = this.renderRoot.querySelector("video");
      if (request !== this.#request || !this.isConnected || !video) {
        for (const track of stream.getTracks()) track.stop();
        return;
      }
      this.#stream = stream;
      video.srcObject = stream;
      this.active = true;
    } catch {
      if (request === this.#request) {
        this.#stop();
        this.unavailable = true;
      }
    } finally {
      if (request === this.#request) this.pending = false;
    }
  };
  #stop() {
    this.#request++;
    for (const track of this.#stream?.getTracks() ?? []) track.stop();
    this.#stream = void 0;
    const video = this.renderRoot?.querySelector("video");
    if (video) video.srcObject = null;
    this.active = false;
    this.pending = false;
  }
};
function definePptxCameoPreview(registry) {
  chunkTZF262D7_cjs.defineOnce(registry, "pptx-ui-cameo-preview", () => PptxUiCameoPreview);
}

// src/pptx/web-components/ribbon-section.ts
function definePptxRibbonSection(registry) {
  if (registry.get("pptx-ui-ribbon-section")) {
    return;
  }
  chunkYKJD2CKV_cjs.definePptxRibbonGroup(registry);
  chunkYKJD2CKV_cjs.definePptxRibbonCommand(registry);
  chunkJRDBDVHA_cjs.defineRibbonSection(registry);
  const Base = registry.get("office-ui-ribbon-section");
  class PptxRibbonSection extends Base {
    static groupTag = "pptx-ui-ribbon-group";
    static commandTag = "pptx-ui-ribbon-command";
    static groupIdAttribute = "data-ribbon-group";
    static commandIdAttribute = "data-ribbon-control";
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-section", PptxRibbonSection);
}

// src/pptx/web-components/ribbon-add-in.ts
function definePptxRibbonAddIn(registry) {
  if (registry.get("pptx-ui-ribbon-add-in")) {
    return;
  }
  definePptxRibbonSection(registry);
  class PptxRibbonAddIn extends HTMLElement {
    #tab = null;
    #section = null;
    get tab() {
      return this.#tab;
    }
    set tab(value) {
      this.#tab = value ?? null;
      this.#render();
    }
    connectedCallback() {
      this.style.display = "contents";
      this.addEventListener("command-request", this.#request);
      this.#render();
    }
    disconnectedCallback() {
      this.removeEventListener("command-request", this.#request);
    }
    #request = (event) => {
      event.stopPropagation();
      const id = event.detail?.id;
      if (this.#tab && typeof id === "string") chunkYKJD2CKV_cjs.runRibbonAddInCommand(this, this.#tab, id);
    };
    #render() {
      if (!this.isConnected) return;
      if (!this.#section) {
        this.#section = this.ownerDocument.createElement("pptx-ui-ribbon-section");
        this.append(this.#section);
      }
      if (this.#tab) this.dataset.ribbonAddIn = this.#tab.id;
      else delete this.dataset.ribbonAddIn;
      this.#section.groups = this.#tab ? chunkYKJD2CKV_cjs.ribbonAddInGroupViews(this.#tab) : [];
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-add-in", PptxRibbonAddIn);
}

// src/pptx/web-components/ribbon-transitions-styles.ts
var RIBBON_TRANSITIONS_STYLES = `
:host { display:inline-flex; align-items:stretch; flex:none; color:var(--pptx-foreground,#f8fafc); font:inherit; }
.stack { display:flex; flex-direction:column; justify-content:flex-start; gap:4px; }
.gallery { display:flex; align-items:stretch; box-sizing:border-box; height:62px; border:1px solid color-mix(in srgb,var(--pptx-border,#374151) 70%,transparent); border-radius:3px; background:color-mix(in srgb,var(--pptx-muted,#2a2a3d) 30%,transparent); }
/* Whole tiles only: eight 58px presets, the rest behind More. */
.strip { display:flex; flex:none; width:min(calc(58px * 8), var(--office-ribbon-strip-max, 100vw)); min-width:0; overflow-x:auto; scrollbar-width:none; scroll-snap-type:x proximity; }
.strip::-webkit-scrollbar { display:none; }
.more { flex:none; width:16px; padding:0; border:0; border-inline-start:1px solid color-mix(in srgb,var(--pptx-border,#374151) 70%,transparent); background:transparent; color:inherit; cursor:pointer; }
.more:hover { background:var(--pptx-accent,#33334d); }
.more-icon { width:12px; height:12px; fill:none; stroke:currentColor; stroke-width:1.6; stroke-linecap:round; stroke-linejoin:round; transform:rotate(-90deg); }
.field { display:flex; align-items:center; gap:6px; font-size:11px; color:var(--pptx-muted-foreground,#94a3b8); white-space:nowrap; }
.caption { font-size:10px; font-weight:600; color:var(--pptx-foreground,#f8fafc); }
button,input { font:inherit; font-size:11px; color:inherit; box-sizing:border-box; }
.sound-preview,input[type=number],input[type=text] { border:1px solid var(--pptx-border,#374151); border-radius:4px; background:var(--pptx-muted,#1f2937); }
.preset { display:inline-flex; flex-direction:column; align-items:center; justify-content:flex-start; gap:3px; flex:none; width:58px; height:58px; padding:4px 2px 0; border:1px solid transparent; border-radius:2px; background:transparent; font-size:10px; line-height:12px; text-align:center; cursor:pointer; color:var(--pptx-foreground,#f8fafc); scroll-snap-align:start; }
.preset .name { max-width:100%; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.tile-icon { width:36px; height:24px; flex:none; fill:none; stroke:var(--pptx-primary,#6366f1); stroke-width:1.4; stroke-linecap:round; stroke-linejoin:round; }
.preset:hover:not(:disabled) { border-color:var(--pptx-border,#374151); background:var(--pptx-accent,#374151); }
.sound-preview:hover:not(:disabled) { background:var(--pptx-accent,#374151); }
.preset[aria-pressed=true] { border-color:var(--pptx-primary,#6366f1); background:color-mix(in srgb,var(--pptx-primary,#6366f1) 15%,transparent); color:var(--pptx-primary,#6366f1); }
.sound-preview { display:inline-flex; align-items:center; justify-content:center; width:26px; height:26px; padding:0; cursor:pointer; }
.sound-preview svg { width:12px; height:12px; fill:none; stroke:currentColor; stroke-width:1.6; stroke-linecap:round; stroke-linejoin:round; }
pptx-ui-select { width:104px; font-size:11px; }
input[type=number] { width:64px; height:26px; padding:0 4px; text-align:center; }
input[type=text] { width:72px; height:22px; padding:0 4px; text-align:center; }
.check { cursor:pointer; }
.sound-file { display:none; }
input[type=number]::-webkit-inner-spin-button { opacity:1; }
button:disabled,input:disabled { opacity:.4; cursor:default; }
button:focus-visible,input:focus-visible { outline:2px solid var(--pptx-ring,#818cf8); outline-offset:2px; }
.preset:focus-visible,.more:focus-visible { outline-offset:-2px; }
@media (pointer:coarse),(max-width:900px) {
	.sound-preview,input[type=number],input[type=text] { min-height:44px; }
	.sound-preview { min-width:44px; }
	.check { min-height:44px; }
}
@media (forced-colors:active) {
	.preset,.gallery,.sound-preview,input { border-color:ButtonText; }
	.preset[aria-pressed=true] { outline:2px solid Highlight; }
}
`;
function attachRibbonTransitionsStyles(doc) {
  attachScopedRibbonStyles(
    doc,
    "pptx-ui-transitions-styles",
    "pptx-ui-ribbon-transitions",
    RIBBON_TRANSITIONS_STYLES + STRIP_GALLERY_EXPANDED_CSS
  );
}

// src/pptx/web-components/ribbon-transitions-icons.ts
var RIBBON_TRANSITION_TILE_PATHS = {
  none: "M5 3h26v18H5z",
  fade: "M5 3h26v18H5z M9 8h18 M9 12h18 M9 16h18",
  push: "M5 3h26v18H5z M10 12h14 M20 8l4 4-4 4",
  wipe: "M5 3h26v18H5z M18 3v18 M9 12h6 M12 9l3 3-3 3",
  split: "M5 3h26v18H5z M18 3v18 M15 12H9 M11 9l-3 3 3 3 M21 12h6 M25 9l3 3-3 3",
  reveal: "M5 3h18v13H5z M13 8h18v13H13z",
  cut: "M5 3h26v18H5z M21 3v7h10",
  cover: "M5 3h18v13H5z M13 8h18v13H13z M28 18 20 10 M20 15v-5h5",
  uncover: "M5 3h18v13H5z M13 8h18v13H13z M20 10l8 8 M28 13v5h-5"
};
var RIBBON_TRANSITION_TILE_DEFAULT = RIBBON_TRANSITION_TILE_PATHS.none;

// src/pptx/web-components/ribbon-transitions-view.ts
function createRibbonTransitionsView(doc, request) {
  const make = (tag, className) => {
    const el = doc.createElement(tag);
    if (className) {
      el.className = className;
    }
    return el;
  };
  const group = (id, ...children) => {
    const el = doc.createElement("pptx-ui-ribbon-group");
    el.dataset.ribbonGroup = id;
    el.append(...children);
    return el;
  };
  const stack = (...children) => {
    const el = make("div", "stack");
    el.append(...children);
    return el;
  };
  const command = (id, icon2, intent, large = false) => {
    const el = doc.createElement("pptx-ui-ribbon-command");
    if (!large) {
      el.setAttribute("compact", "");
    }
    el.setAttribute("icon", icon2);
    if (id) {
      el.dataset.ribbonControl = id;
      el.addEventListener("command-request", (event) => {
        event.stopPropagation();
        request(intent);
      });
    } else {
      el.addEventListener("click", () => request(intent));
    }
    return el;
  };
  const field = (id, className = "field") => {
    const el = make("label", className);
    el.dataset.ribbonControl = id;
    return el;
  };
  const preview = command("transitions.preview.preview", "play", { kind: "preview" }, true);
  const gallery = make("div", "gallery");
  const strip = make("div", "strip");
  gallery.dataset.ribbonControl = "transitions.transitionToThisSlide.gallery";
  const presets = chunkYKJD2CKV_cjs.RIBBON_TRANSITION_PRESETS.map((preset) => {
    const button = make("button", "preset");
    button.type = "button";
    button.dataset.pptxCompact = "";
    const tile = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
    tile.setAttribute("viewBox", "0 0 36 24");
    tile.setAttribute("aria-hidden", "true");
    tile.setAttribute("class", "tile-icon");
    const tilePath = doc.createElementNS("http://www.w3.org/2000/svg", "path");
    tilePath.setAttribute(
      "d",
      RIBBON_TRANSITION_TILE_PATHS[preset.type] ?? RIBBON_TRANSITION_TILE_DEFAULT
    );
    tile.append(tilePath);
    const name = make("span", "name");
    button.append(tile, name);
    button.addEventListener("click", () => request({ kind: "preset", value: preset.type }));
    strip.append(button);
    return { preset, button, name };
  });
  const more = make("button", "more");
  more.type = "button";
  more.dataset.pptxCompact = "";
  const chevron = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  chevron.setAttribute("viewBox", "0 0 20 20");
  chevron.setAttribute("aria-hidden", "true");
  chevron.setAttribute("class", "more-icon");
  const chevronPath = doc.createElementNS("http://www.w3.org/2000/svg", "path");
  chevronPath.setAttribute("d", "M5 7.5 10 12.5 15 7.5");
  chevron.append(chevronPath);
  more.append(chevron);
  gallery.append(strip, more);
  attachStripGalleryExpander(gallery, strip, more);
  let last;
  const soundFile = make("input", "sound-file");
  soundFile.type = "file";
  soundFile.accept = "audio/*";
  soundFile.addEventListener("change", () => {
    const file = soundFile.files?.[0];
    soundFile.value = "";
    if (file) {
      request({ kind: "soundFile", file });
    }
  });
  const soundField = field("transitions.timing.sound");
  const soundText = make("span");
  const sound = make("pptx-ui-select");
  sound.addEventListener("change", () => {
    if (sound.value === chunkYKJD2CKV_cjs.TRANSITION_SOUND_OTHER_VALUE) {
      soundFile.click();
      sound.value = chunkYKJD2CKV_cjs.transitionSoundSelectedValue(last?.transition);
    } else {
      request({ kind: "sound", value: sound.value });
    }
  });
  const soundPreview = make("button", "sound-preview");
  soundPreview.type = "button";
  soundPreview.dataset.pptxCompact = "";
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 20 20");
  svg.setAttribute("aria-hidden", "true");
  const play = doc.createElementNS("http://www.w3.org/2000/svg", "path");
  play.setAttribute("d", chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS.play);
  svg.append(play);
  soundPreview.append(svg);
  soundPreview.addEventListener("click", () => request({ kind: "soundPreview" }));
  soundField.append(soundText, sound, soundPreview);
  const durationField = field("transitions.timing.duration");
  const durationText = make("span");
  const duration = make("input");
  duration.type = "number";
  duration.min = "0";
  duration.max = String(chunkYKJD2CKV_cjs.TRANSITION_DURATION_MAX_SEC);
  duration.step = "0.25";
  duration.addEventListener("input", () => {
    const value = Number(duration.value);
    if (duration.value !== "" && Number.isFinite(value)) {
      request({
        kind: "duration",
        value: Math.min(chunkYKJD2CKV_cjs.TRANSITION_DURATION_MAX_SEC, Math.max(0, value))
      });
    }
  });
  durationField.append(durationText, duration);
  const applyToAll = command("transitions.timing.applyToAll", "copy", { kind: "applyToAll" });
  const caption2 = make("span", "caption");
  const checkbox = (id, intent) => {
    const row = field(id, "field check");
    const box = doc.createElement("pptx-ui-checkbox");
    const text = make("span");
    box.addEventListener("change", () => request(intent(box.checked)));
    row.append(box, text);
    return { row, box, text };
  };
  const onClick = checkbox("transitions.timing.advanceOnClick", (value) => ({
    kind: "advanceOnClick",
    value
  }));
  const after = checkbox("transitions.timing.advanceAfter", (value) => ({
    kind: "advanceAfter",
    value
  }));
  const afterText = make("input");
  afterText.type = "text";
  afterText.addEventListener(
    "change",
    () => request({ kind: "advanceAfterText", value: afterText.value })
  );
  after.row.append(afterText);
  const inspector = command(void 0, "panelRight", { kind: "inspector" }, true);
  inspector.setAttribute("caret", "");
  inspector.classList.add("inspector");
  const groups = {
    preview: group("transitions.preview", preview),
    gallery: group("transitions.transitionToThisSlide", gallery, inspector),
    timing: group(
      "transitions.timing",
      stack(soundField, durationField, applyToAll),
      stack(caption2, onClick.row, after.row),
      soundFile
    )
  };
  const layout = [groups.preview, groups.gallery, groups.timing];
  let soundKey = "";
  const sync = (state) => {
    const text = (key, fallback, params) => chunkYKJD2CKV_cjs.transitionsLabel(state, key, fallback, params);
    last = state;
    const { draft, editable } = state;
    groups.preview.setAttribute("label", text("pptx.ribbon.preview", "Preview"));
    groups.gallery.setAttribute(
      "label",
      text("pptx.ribbon.transitionToThisSlide", "Transition to This Slide")
    );
    groups.timing.setAttribute("label", text("pptx.animations.timing", "Timing"));
    preview.setAttribute("label", text("pptx.ribbon.preview", "Preview"));
    preview.setAttribute("title", text("pptx.ribbon.previewTransition", "Preview transition"));
    const moreLabel = text("pptx.ribbon.moreTransitions", "More Transitions");
    more.setAttribute("aria-label", moreLabel);
    more.title = moreLabel;
    for (const { preset, button, name: nameEl } of presets) {
      const name = text(preset.labelKey, preset.type[0].toUpperCase() + preset.type.slice(1));
      nameEl.textContent = name;
      button.title = text("pptx.ribbon.transitionTitle", "{{name}} transition", { name });
      button.setAttribute("aria-pressed", String(draft.type === preset.type));
      button.disabled = !editable;
    }
    soundText.textContent = text("pptx.ribbon.sound", "Sound:");
    sound.setAttribute("aria-label", soundText.textContent);
    const options = chunkYKJD2CKV_cjs.transitionSoundOptions(state.transition).map((option) => ({
      value: option.value,
      label: option.i18nKey ? text(option.i18nKey, option.i18nKey) : option.label ?? option.value
    }));
    const nextKey = JSON.stringify(options);
    if (nextKey !== soundKey) {
      soundKey = nextKey;
      sound.replaceChildren(
        ...options.map((option) => {
          const el = make("option");
          el.value = option.value;
          el.textContent = option.label;
          return el;
        })
      );
    }
    sound.value = chunkYKJD2CKV_cjs.transitionSoundSelectedValue(state.transition);
    sound.disabled = !editable;
    const previewLabel = text("pptx.animation.sound.preview", "Preview sound");
    soundPreview.setAttribute("aria-label", previewLabel);
    soundPreview.title = previewLabel;
    soundPreview.disabled = !chunkYKJD2CKV_cjs.transitionStockSoundId(state.transition);
    durationText.textContent = text("pptx.ribbon.duration", "Duration:");
    duration.title = text("pptx.ribbon.transitionDurationTitle", "Transition duration in seconds");
    if (!duration.matches(":focus")) {
      duration.value = String(draft.durationSec);
    }
    duration.disabled = !editable;
    applyToAll.setAttribute("label", text("pptx.headerFooter.applyToAll", "Apply to All"));
    applyToAll.setAttribute(
      "title",
      text("pptx.ribbon.applyTransitionToAll", "Apply transition to all slides")
    );
    applyToAll.toggleAttribute("disabled", !editable);
    caption2.textContent = text("pptx.ribbon.advanceSlide", "Advance Slide");
    onClick.text.textContent = text("pptx.ribbon.onMouseClick", "On Mouse Click");
    onClick.box.setAttribute("aria-label", onClick.text.textContent);
    onClick.box.checked = draft.advanceOnClick;
    onClick.box.disabled = !editable;
    after.text.textContent = text("pptx.ribbon.afterDuration", "After:");
    after.box.setAttribute("aria-label", after.text.textContent);
    after.box.checked = draft.advanceAfter;
    after.box.disabled = !editable;
    const secondsLabel = text(
      "pptx.ribbon.advanceAfterSeconds",
      "Advance after specified duration"
    );
    afterText.setAttribute("aria-label", secondsLabel);
    afterText.title = secondsLabel;
    if (!afterText.matches(":focus")) {
      afterText.value = draft.advanceAfterText;
    }
    afterText.disabled = !editable || !draft.advanceAfter;
    inspector.setAttribute("label", text("pptx.animations.effectOptions", "Effect Options"));
    inspector.setAttribute(
      "title",
      text("pptx.ribbon.openInspectorTransitions", "Open Inspector for full transition options")
    );
    inspector.setAttribute("pressed", String(Boolean(state.inspectorOpen)));
    inspector.toggleAttribute("active", Boolean(state.inspectorOpen));
  };
  return { layout, sync };
}

// src/pptx/web-components/ribbon-transitions.ts
var TYPED_FIELDS = "input[type=text],input[type=number],select";
function definePptxRibbonTransitions(registry) {
  if (registry.get("pptx-ui-ribbon-transitions")) {
    return;
  }
  class RibbonTransitions extends HTMLElement {
    model = {
      draft: { ...chunkYKJD2CKV_cjs.EMPTY_RIBBON_TRANSITION_DRAFT },
      editable: false
    };
    view = createRibbonTransitionsView(this.ownerDocument, (intent) => {
      if (chunkYKJD2CKV_cjs.canRequestTransitions(this.model, intent)) {
        this.dispatchEvent(
          new CustomEvent("transitions-request", {
            detail: intent,
            bubbles: true,
            composed: true
          })
        );
      }
      setTimeout(() => this.view.sync(this.model));
    });
    constructor() {
      super();
      this.addEventListener("keydown", (event) => {
        const typed = event.target?.matches?.(TYPED_FIELDS);
        if (typed || [" ", "Enter", "ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(event.key)) {
          event.stopPropagation();
        }
      });
      this.addEventListener("focusout", () => setTimeout(() => this.view.sync(this.model)));
    }
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      attachRibbonTransitionsStyles(this.ownerDocument);
      this.render();
    }
    render() {
      this.view.layout.forEach((el, index) => {
        if (this.children[index] !== el) {
          this.insertBefore(el, this.children[index] ?? null);
        }
      });
      this.view.sync(this.model);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-transitions", RibbonTransitions);
}

// src/pptx/web-components/ribbon-view-styles.ts
var RIBBON_VIEW_STYLES = `
:host { display:inline-flex; align-items:stretch; flex:none; color:var(--pptx-foreground,#f8fafc); font:inherit; }
.stack { display:flex; flex-direction:column; justify-content:flex-start; gap:2px; }
.guides { display:contents; }
`;
function attachRibbonViewStyles(doc) {
  attachScopedRibbonStyles(doc, "pptx-ui-view-styles", "pptx-ui-ribbon-view", RIBBON_VIEW_STYLES);
}

// src/pptx/web-components/ribbon-view-view.ts
var spec2 = (value) => value;
var VIEWS = [
  spec2({
    id: "view.presentationViews.normal",
    icon: "panelTop",
    command: "normal",
    label: ["pptx.view.normal", "Normal"],
    title: ["pptx.statusBar.normalView", "Normal view"]
  }),
  spec2({
    id: "view.presentationViews.slideSorter",
    icon: "layoutGrid",
    command: "slideSorter",
    label: ["pptx.slideSorter.title", "Slide Sorter"],
    title: ["pptx.view.slideSorterTooltip", "Slide Sorter view"]
  }),
  spec2({
    id: "view.presentationViews.outline",
    icon: "indent",
    command: "outline",
    label: ["pptx.view.outlineView", "Outline View"],
    title: ["pptx.view.outlineViewTooltip", "Outline view: edit the deck as indented text"]
  }),
  spec2({
    id: "view.presentationViews.readingView",
    icon: "book",
    command: "readingView",
    label: ["pptx.view.readingView", "Reading View"]
  })
];
var MASTERS = [
  spec2({
    id: "view.masterViews.slideMaster",
    icon: "presentation",
    command: "slideMaster",
    label: ["pptx.master.title", "Slide Master"],
    title: ["pptx.view.slideMasterTooltip", "Edit slide masters and layouts"]
  }),
  spec2({
    id: "view.masterViews.handoutMaster",
    icon: "grid",
    placeholder: true,
    label: ["pptx.master.handoutMasterTitle", "Handout Master"]
  }),
  spec2({
    id: "view.masterViews.notesMaster",
    icon: "stickyNote",
    placeholder: true,
    label: ["pptx.master.notesMasterTitle", "Notes Master"]
  })
];
var TOGGLES = [
  { id: "view.show.ruler", option: "showRulers", label: ["pptx.ruler.rulers", "Rulers"] },
  {
    id: "view.show.gridlines",
    option: "showGrid",
    label: ["pptx.grid.grid", "Grid"],
    title: ["pptx.grid.toggleGrid", "Toggle Grid"]
  },
  {
    id: "view.show.guides",
    option: "showGuides",
    label: ["pptx.view.guides", "Guides"],
    title: ["pptx.ribbon.toggleGuides", "Toggle center guide lines"]
  },
  {
    id: "view.show.snapToGrid",
    option: "snapToGrid",
    label: ["pptx.grid.snapToGrid", "Snap to Grid"],
    title: ["pptx.ribbon.snapToGridTitle", "Snap elements to grid while moving"]
  }
];
var SHOW = [
  spec2({
    id: "view.show.selectionPane",
    icon: "list",
    command: "selectionPane",
    compact: true,
    label: ["pptx.view.selection", "Selection"],
    title: ["pptx.selectionPane.title", "Selection Pane"]
  }),
  spec2({
    id: "view.show.eyedropper",
    icon: "pipette",
    command: "eyedropper",
    compact: true,
    label: ["pptx.ribbon.eyedropper", "Eyedropper"],
    title: ["pptx.view.eyedropperTooltip", "Eyedropper: sample a colour from the slide"]
  }),
  spec2({
    id: "view.show.snapToShape",
    icon: "grid",
    option: "snapToShape",
    compact: true,
    label: ["pptx.grid.snapToShape", "Snap to Shape"]
  })
];
var ZOOM = [
  spec2({
    id: "view.zoom.zoom",
    icon: "zoomIn",
    label: ["pptx.slideSorter.zoom", "Zoom"]
  }),
  spec2({
    id: "view.zoom.fitToWindow",
    icon: "maximize",
    command: "zoomToFit",
    label: ["pptx.view.zoomToFit", "Zoom to Fit"],
    title: ["pptx.view.zoomToFitTooltip", "Zoom to fit slide in window"]
  })
];
var COLOR_MODES = [
  spec2({
    id: "view.colorGrayscale.color",
    icon: "colorMode",
    colorMode: "color",
    compact: true,
    label: ["pptx.view.colorMode.color", "Color"],
    title: ["pptx.view.colorMode.colorTooltip", "Show the slides in color"]
  }),
  spec2({
    id: "view.colorGrayscale.grayscale",
    icon: "grayMode",
    colorMode: "grayscale",
    compact: true,
    label: ["pptx.view.colorMode.grayscale", "Grayscale"],
    title: ["pptx.view.colorMode.grayscaleTooltip", "Show the slides in grayscale"]
  }),
  spec2({
    id: "view.colorGrayscale.blackAndWhite",
    icon: "bwMode",
    colorMode: "blackAndWhite",
    compact: true,
    label: ["pptx.view.colorMode.blackAndWhite", "Black and White"],
    title: ["pptx.view.colorMode.blackAndWhiteTooltip", "Show the slides in black and white"]
  })
];
var MACROS = spec2({
  id: "view.window.macros",
  icon: "code",
  label: ["pptx.view.macros", "Macros"]
});
function createRibbonViewView(doc, request, openZoom, onColorMode = () => void 0) {
  const groups = /* @__PURE__ */ new Map();
  const group = (id, ...children) => {
    const el = doc.createElement("pptx-ui-ribbon-group");
    el.dataset.ribbonGroup = id;
    el.append(...children);
    groups.set(id, el);
    return el;
  };
  const stack = (...children) => {
    const el = doc.createElement("div");
    el.className = "stack";
    el.append(...children);
    return el;
  };
  const commands = /* @__PURE__ */ new Map();
  const command = (item, id = true) => {
    const el = doc.createElement("pptx-ui-ribbon-command");
    if (id) {
      el.dataset.ribbonControl = item.id;
    }
    el.setAttribute("icon", item.icon);
    el.toggleAttribute("compact", Boolean(item.compact));
    if (item.id === "view.zoom.zoom") {
      el.addEventListener("command-request", (event) => {
        event.stopPropagation();
        openZoom();
      });
    } else if (item.id === "view.window.macros") {
      el.addEventListener("command-request", (event) => {
        event.stopPropagation();
        chunkYKJD2CKV_cjs.requestVbaCommand(el, "macros");
      });
    } else if (item.colorMode) {
      el.addEventListener("command-request", (event) => {
        event.stopPropagation();
        const root2 = chunkYKJD2CKV_cjs.findViewColorRoot(el);
        if (root2 && item.colorMode) chunkYKJD2CKV_cjs.setViewColorMode(root2, item.colorMode);
        onColorMode();
      });
    } else if (item.command !== void 0 || item.option !== void 0) {
      el.addEventListener("command-request", (event) => {
        event.stopPropagation();
        if (item.command) {
          request({ kind: "command", value: item.command });
        } else if (item.option) {
          request({ kind: "option", value: item.option, enabled: !el.hasAttribute("active") });
        }
      });
    }
    commands.set(item.id, { el, spec: item });
    return el;
  };
  const toggles = TOGGLES.map((item) => {
    const el = doc.createElement("pptx-ui-ribbon-toggle");
    el.dataset.ribbonControl = item.id;
    el.addEventListener("toggle-request", (event) => {
      event.stopPropagation();
      request({
        kind: "option",
        value: item.option,
        enabled: event.detail.checked
      });
    });
    return { el, item };
  });
  const guideAxis = (axis) => {
    const el = doc.createElement("pptx-ui-ribbon-command");
    el.setAttribute("compact", "");
    el.setAttribute("icon", "ruler");
    el.addEventListener("click", () => request({ kind: "guide", axis }));
    return el;
  };
  const horizontal = guideAxis("h");
  const vertical = guideAxis("v");
  const guides = doc.createElement("span");
  guides.className = "guides";
  guides.dataset.ribbonControl = "view.show.addGuide";
  guides.append(horizontal, vertical);
  const templates = command({
    id: "view.window.templateEditing",
    icon: "panelTop",
    option: "templateEditing",
    label: ["pptx.ribbon.templatesOff", "Templates Off"]
  });
  templates.dataset.testid = "template-edit-toggle";
  const showCommands = SHOW.map((item) => command(item));
  const root = [
    group("view.presentationViews", ...VIEWS.map((item) => command(item))),
    group("view.masterViews", ...MASTERS.map((item) => command(item))),
    group(
      "view.show",
      // Three columns of three rows keep the Show group as short as every other tab.
      stack(...toggles.slice(0, 3).map(({ el }) => el)),
      stack(toggles[3].el, showCommands[2], showCommands[0]),
      stack(showCommands[1], guides)
    ),
    // One column of small buttons, as in PowerPoint.
    group("view.colorGrayscale", stack(...COLOR_MODES.map((item) => command(item)))),
    group("view.zoom", ...ZOOM.map((item) => command(item))),
    group("view.window", templates, command(MACROS))
  ];
  const color = groups.get("view.colorGrayscale");
  color.dataset.ribbonPriority = "-1";
  color.style.setProperty("--office-collapsed-group-label-max", "56px");
  groups.get("view.window").dataset.ribbonPriority = "1";
  const captions = {
    "view.presentationViews": ["pptx.view.presentationViews", "Presentation Views"],
    "view.masterViews": ["pptx.view.masterViews", "Master Views"],
    "view.show": ["pptx.view.show", "Show"],
    "view.colorGrayscale": ["pptx.view.colorGrayscale", "Color/Grayscale"],
    "view.zoom": ["pptx.slideSorter.zoom", "Zoom"],
    "view.window": ["pptx.view.window", "Window"]
  };
  const sync = (state) => {
    const colorMode = chunkYKJD2CKV_cjs.getViewColorMode(chunkYKJD2CKV_cjs.findViewColorRoot(horizontal));
    const text = (label) => chunkYKJD2CKV_cjs.viewLabel(state, label[0], label[1]);
    for (const [id, el] of groups) {
      el.setAttribute("label", text(captions[id]));
    }
    const active = {
      snapToShape: state.snapToShape,
      templateEditing: state.templateEditing,
      selectionPane: state.selectionPaneOpen,
      eyedropper: state.eyedropperActive
    };
    for (const { el, spec: item } of commands.values()) {
      const key = item.option ?? item.command ?? "";
      el.setAttribute(
        "label",
        item.option === "templateEditing" && state.templateEditing ? text(["pptx.ribbon.templatesOn", "Templates On"]) : text(item.label)
      );
      el.setAttribute("title", text(item.title ?? item.label));
      if (item.colorMode) {
        el.setAttribute("pressed", String(item.colorMode === colorMode));
        el.toggleAttribute("active", item.colorMode === colorMode);
      }
      if (key in active) {
        el.setAttribute("pressed", String(Boolean(active[key])));
        el.toggleAttribute("active", Boolean(active[key]));
      }
      const editOnly = ["slideMaster", "eyedropper", "templateEditing"].includes(key);
      el.toggleAttribute(
        "disabled",
        Boolean(item.placeholder) || item.id === "view.window.macros" && !el.closest("[data-office-vba]:not([disable-macros])") || item.id === "view.zoom.zoom" && !state.zoom || editOnly && !state.editable
      );
      el.toggleAttribute(
        "hidden",
        key === "selectionPane" && state.selectionPaneAvailable === false || key === "eyedropper" && state.eyedropperAvailable === false
      );
    }
    for (const { el, item } of toggles) {
      el.setAttribute("label", text(item.label));
      el.setAttribute("title", text(item.title ?? item.label));
      if (state[item.option]) {
        el.setAttribute("checked", "");
      } else {
        el.removeAttribute("checked");
      }
    }
    horizontal.setAttribute("label", text(["pptx.view.hGuide", "H Guide"]));
    horizontal.setAttribute(
      "title",
      text(["pptx.view.addHorizontalGuide", "Add horizontal guide"])
    );
    vertical.setAttribute("label", text(["pptx.view.vGuide", "V Guide"]));
    vertical.setAttribute("title", text(["pptx.view.addVerticalGuide", "Add vertical guide"]));
  };
  const layout = (state) => root.filter((el) => el.dataset.ribbonGroup !== "view.zoom" || state.zoomAvailable !== false);
  return { layout, sync };
}

// src/pptx/web-components/ribbon-view-zoom.ts
function openViewZoom(host2, state, zoom) {
  if (host2.querySelector("office-ui-dialog[data-view-zoom]")) return;
  const doc = host2.ownerDocument;
  const text = (key, fallback) => chunkYKJD2CKV_cjs.viewLabel(state, key, fallback);
  const body = doc.createElement("div");
  const label = doc.createElement("label");
  const percent = doc.createElement("input");
  percent.type = "number";
  percent.required = true;
  percent.min = String(chunkYKJD2CKV_cjs.ZOOM_MIN_PERCENT);
  percent.max = String(chunkYKJD2CKV_cjs.ZOOM_MAX_PERCENT);
  percent.value = String(Math.round(zoom.getPercent()));
  percent.style.width = "8ch";
  label.append(text("pptx.view.zoomPercent", "Zoom percentage"), " ", percent);
  const presets = doc.createElement("div");
  presets.style.cssText = "display:flex;flex-wrap:wrap;gap:6px;margin-block:12px";
  let fit = false;
  const frame = chunkH2E3V352_cjs.createInsertDialogFrame(host2, body, apply, () => frame.dialog.remove());
  frame.dialog.dataset.viewZoom = "";
  frame.dialog.style.setProperty("--office-dialog-width", "min(380px, calc(100vw - 32px))");
  function apply() {
    if (fit) zoom.fit();
    else if (percent.validity.valid) zoom.setPercent(percent.valueAsNumber);
    else return;
    frame.dialog.close();
  }
  function sync() {
    for (const button of presets.querySelectorAll("button")) {
      button.setAttribute(
        "aria-pressed",
        String(fit ? button.dataset.percent === "fit" : button.dataset.percent === percent.value)
      );
    }
    frame.sync(
      text("pptx.slideSorter.zoom", "Zoom"),
      text("pptx.common.close", "Close"),
      text("pptx.common.cancel", "Cancel"),
      text("pptx.common.ok", "OK"),
      fit || percent.validity.valid
    );
  }
  for (const preset of [400, 200, 100, 75, 50, 33, 25, "fit"]) {
    const button = doc.createElement("button");
    button.type = "button";
    button.dataset.percent = String(preset);
    button.textContent = preset === "fit" ? text("pptx.view.zoomToFit", "Zoom to Fit") : preset + "%";
    button.addEventListener("click", () => {
      fit = preset === "fit";
      percent.value = fit ? "100" : String(preset);
      sync();
    });
    presets.append(button);
  }
  percent.addEventListener("input", () => {
    fit = false;
    sync();
  });
  percent.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      apply();
    }
  });
  body.append(label, presets);
  sync();
  frame.dialog.show();
}

// src/pptx/web-components/ribbon-view.ts
function definePptxRibbonView(registry) {
  if (registry.get("pptx-ui-ribbon-view")) {
    return;
  }
  class RibbonView extends HTMLElement {
    model = {
      editable: false,
      showRulers: false,
      showGrid: false,
      showGuides: false,
      snapToGrid: false,
      snapToShape: false,
      templateEditing: false
    };
    view = createRibbonViewView(
      this.ownerDocument,
      (intent) => {
        if (chunkYKJD2CKV_cjs.canRequestView(this.model, intent)) {
          this.dispatchEvent(
            new CustomEvent("view-request", { detail: intent, bubbles: true, composed: true })
          );
        }
        queueMicrotask(() => this.view.sync(this.model));
      },
      () => {
        const host2 = this.parentElement;
        if (host2 && this.model.zoom) openViewZoom(host2, this.model, this.model.zoom);
      },
      () => this.view.sync(this.model)
    );
    get state() {
      return this.model;
    }
    set state(value) {
      this.model = value;
      this.render();
    }
    connectedCallback() {
      attachRibbonViewStyles(this.ownerDocument);
      this.render();
    }
    render() {
      const wanted = this.view.layout(this.model);
      wanted.forEach((el, index) => {
        if (this.children[index] !== el) {
          this.insertBefore(el, this.children[index] ?? null);
        }
      });
      while (this.children.length > wanted.length) {
        this.lastElementChild?.remove();
      }
      this.view.sync(this.model);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-ribbon-view", RibbonView);
}

// src/pptx/web-components/slide-show-options-styles.ts
var SLIDE_SHOW_OPTIONS_STYLES = `
:host {
	display: inline-flex;
	flex: none;
	align-items: flex-start;
	gap: 8px;
	color: var(--pptx-foreground, #f9fafb);
	font: inherit;
}
.column { display: flex; flex-direction: column; gap: 2px; }
label {
	display: flex;
	align-items: center;
	gap: 4px;
	min-height: 22px;
	padding: 0 4px;
	font-size: 10px;
	white-space: nowrap;
	cursor: pointer;
}
label:has([disabled]) { color: var(--pptx-muted-foreground, #9ca3af); cursor: not-allowed; }
@media (pointer: coarse), (max-width: 767px) {
	label { min-height: 44px; font-size: 12px; }
}
`;

// src/pptx/web-components/slide-show-options.ts
function definePptxSlideShowOptions(registry) {
  if (registry.get("pptx-ui-slide-show-options")) {
    return;
  }
  class SlideShowOptions extends HTMLElement {
    static observedAttributes = ["disabled"];
    properties;
    optionLabels = {};
    rows = /* @__PURE__ */ new Map();
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, SLIDE_SHOW_OPTIONS_STYLES);
      const columns = [document.createElement("div"), document.createElement("div")];
      for (const column of columns) {
        column.className = "column";
      }
      chunkYKJD2CKV_cjs.SLIDE_SHOW_OPTIONS.forEach((option, index) => {
        const label = document.createElement("label");
        const checkbox = document.createElement("pptx-ui-checkbox");
        const text = document.createTextNode("");
        label.append(checkbox, text);
        label.addEventListener("click", (event) => {
          event.preventDefault();
          if (event.target !== checkbox) {
            checkbox.click();
          }
        });
        columns[index < 3 ? 0 : 1].append(label);
        this.rows.set(option.id, { checkbox, text });
        checkbox.addEventListener("change", (event) => {
          event.stopPropagation();
          const change = chunkYKJD2CKV_cjs.slideShowOptionChange(option.id, checkbox.checked);
          this.sync();
          if (!this.disabled && !option.unsupported && change) {
            this.dispatchEvent(
              new CustomEvent("show-options-change", {
                detail: change,
                bubbles: true,
                composed: true
              })
            );
          }
        });
        checkbox.addEventListener("input", (event) => event.stopPropagation());
      });
      columns[1].append(document.createElement("slot"));
      root.append(...columns);
    }
    connectedCallback() {
      this.sync();
    }
    attributeChangedCallback() {
      this.sync();
    }
    get presentationProperties() {
      return this.properties;
    }
    set presentationProperties(value) {
      this.properties = value;
      this.sync();
    }
    get labels() {
      return this.optionLabels;
    }
    set labels(value) {
      this.optionLabels = value ?? {};
      this.sync();
    }
    get disabled() {
      return this.hasAttribute("disabled");
    }
    set disabled(value) {
      this.toggleAttribute("disabled", Boolean(value));
    }
    sync() {
      for (const option of chunkYKJD2CKV_cjs.SLIDE_SHOW_OPTIONS) {
        const row = this.rows.get(option.id);
        const label = this.optionLabels[option.id] ?? option.labelKey;
        row.text.textContent = label;
        row.checkbox.setAttribute("aria-label", label);
        row.checkbox.checked = chunkYKJD2CKV_cjs.readSlideShowOption(this.properties, option.id);
        row.checkbox.disabled = this.disabled || option.unsupported;
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-slide-show-options", SlideShowOptions);
}

// src/pptx/web-components/status-bar-icons.ts
var STATUS_BAR_ICON_PATHS = {
  notes: "M3.5 2.5h9v11h-9zM5 5.5h6M5 8h6M5 10.5h4",
  normal: "M2.5 3.5h11v8h-11zM6 12.5h4",
  sorter: "M2.5 3.5h4v4h-4zM9.5 3.5h4v4h-4zM2.5 9.5h4v4h-4zM9.5 9.5h4v4h-4z",
  slideShow: "M2 3h12M13 3v6.5a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V3M6 14l2-2.5 2 2.5",
  zoomOut: "M3.5 8h9",
  zoomIn: "M8 3.5v9M3.5 8h9"
};

// src/pptx/web-components/status-bar.ts
var ICON_PREFIX = "pptx:status-";
var EMPTY_STATE = { slideCount: 0, activeSlideIndex: 0, saveText: "" };
function officeStatusBarState(state) {
  const t = state.translate ?? ((key) => key);
  const count = Math.max(0, state.slideCount);
  const views = state.showViewModes !== false;
  const view = (id, labelKey, shown = true) => ({
    id,
    icon: `${ICON_PREFIX}${id}`,
    label: t(labelKey),
    pressed: state.viewMode === id,
    hidden: !views || !shown
  });
  return {
    items: [
      {
        id: "counter",
        live: true,
        text: count > 0 ? t("pptx.statusBar.slideOf", {
          current: Math.min(Math.max(state.activeSlideIndex, 0) + 1, count),
          total: count
        }) : t("pptx.statusBar.noSlides")
      },
      { id: "language", text: t("pptx.statusBar.language"), narrowHide: true },
      { id: "save", text: state.saveText, tone: state.saveKind, narrowHide: true },
      // The deck is already shown; its webfonts are still on their way.
      ...state.fontText ? [
        {
          id: "fonts",
          text: state.fontText,
          title: state.fontTitle,
          tone: "saving",
          narrowHide: true
        }
      ] : [],
      // Announced politely and only on steps worth hearing; the visible text above is not live.
      { id: "save-live", text: state.saveAnnouncement ?? "", live: true, srOnly: true }
    ],
    toggles: [
      {
        id: "notes",
        icon: `${ICON_PREFIX}notes`,
        label: t("pptx.statusBar.toggleNotes"),
        text: t("pptx.notes.title"),
        pressed: state.notesExpanded === true,
        hidden: !state.showNotes
      }
    ],
    // Every control stays rendered and named; gating only hides it.
    views: [
      view("normal", "pptx.statusBar.normalView"),
      view("sorter", "pptx.statusBar.slideSorter", state.showSorter !== false),
      view("slideShow", "pptx.statusBar.slideShow", state.showSlideShow !== false)
    ],
    zoom: {
      percent: state.zoomPercent ?? 100,
      hidden: state.zoomPercent === void 0,
      outLabel: t("pptx.statusBar.zoomOut"),
      fitLabel: t("pptx.statusBar.zoomToFit"),
      inLabel: t("pptx.statusBar.zoomIn"),
      outIcon: `${ICON_PREFIX}zoomOut`,
      inIcon: `${ICON_PREFIX}zoomIn`
    }
  };
}
function definePptxStatusBar(registry) {
  if (registry.get("pptx-ui-status-bar")) {
    return;
  }
  for (const [name, d] of Object.entries(STATUS_BAR_ICON_PATHS)) {
    chunkYKQC6SDC_cjs.registerIcon(`${ICON_PREFIX}${name}`, { d, viewBox: "0 0 16 16" });
  }
  chunkJRDBDVHA_cjs.defineStatusBar(registry);
  const Base = registry.get("office-ui-status-bar");
  const setShared = Object.getOwnPropertyDescriptor(Base.prototype, "state").set;
  class PptxStatusBar extends Base {
    static activateEvent = "status-request";
    #model = EMPTY_STATE;
    constructor() {
      super();
      if (this.shadowRoot) {
        chunkYKJD2CKV_cjs.attachControlStyles(this.shadowRoot, chunkYKJD2CKV_cjs.bridgeCss("pptx-ui-status-bar"));
      }
    }
    connectedCallback() {
      super.connectedCallback();
      this.#sync();
    }
    get state() {
      return this.#model;
    }
    set state(value) {
      this.#model = value;
      this.#sync();
    }
    #sync() {
      setShared.call(this, officeStatusBarState(this.#model));
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-status-bar", PptxStatusBar);
}

// src/pptx/web-components/ribbon-actions.ts
function definePptxRibbonActions(registry) {
  if (registry.get("pptx-ui-ribbon-actions")) {
    return;
  }
  chunkJRDBDVHA_cjs.defineRibbonActions(registry);
  const Base = registry.get("office-ui-ribbon-actions");
  class PptxRibbonActions extends Base {
    static commentsEvent = "comments-toggle";
    static shareEvent = "share-request";
    #model;
    constructor() {
      super();
      if (this.shadowRoot) {
        chunkYKJD2CKV_cjs.attachControlStyles(this.shadowRoot, chunkYKJD2CKV_cjs.bridgeCss("pptx-ui-ribbon-actions"));
      }
    }
    get state() {
      return this.#model;
    }
    set state(value) {
      this.#model = value;
      if (value) {
        Object.assign(this, value);
      }
    }
  }
  chunkTZF262D7_cjs.defineElement(
    registry,
    "pptx-ui-ribbon-actions",
    PptxRibbonActions
  );
}

// src/pptx/web-components/subtitle-settings-styles.ts
var SUBTITLE_SETTINGS_STYLES = `
:host { display: inline-flex; }
dialog { box-sizing: border-box; width: min(440px, calc(100vw - 32px)); max-height: calc(100vh - 32px);
 margin: auto; padding: 24px; border: 1px solid var(--pptx-border, #374151); border-radius: 10px;
 background: var(--pptx-background, #181b20); color: var(--pptx-foreground, #f9fafb); font: 14px/1.5 var(--pptx-font,var(--office-font,system-ui,sans-serif)); }
dialog::backdrop { background: #0008; }
h2 { margin: 0 0 12px; font-size: 18px; } p { margin: 0 0 20px; }
label { display: block; margin-bottom: 8px; }
pptx-ui-select { display: block; width: 100%; }
footer { display: flex; justify-content: flex-end; gap: 8px; margin-top: 24px; }
footer button { padding: 8px 16px; min-height: 44px; border: 1px solid var(--pptx-border, #374151);
 border-radius: 6px; background: var(--pptx-secondary, #252830); color: inherit; font: inherit; cursor: pointer; }
footer button:last-child { background: var(--pptx-primary, #6366f1); color: var(--pptx-primary-foreground, #fff); }
footer button:focus-visible { outline: 2px solid var(--pptx-ring, #6366f1); outline-offset: 2px; }
@media (forced-colors: active) { dialog { background: Canvas; color: CanvasText; } footer button { color: ButtonText; } }
`;

// src/pptx/web-components/subtitle-settings.ts
function definePptxSubtitleSettings(registry) {
  if (registry.get("pptx-ui-subtitle-settings")) {
    return;
  }
  class SubtitleSettingsElement extends HTMLElement {
    current = chunkYKJD2CKV_cjs.normalizeSubtitleSettings();
    text = {
      title: "Subtitle Settings",
      language: "Spoken language",
      browserLanguage: "Browser language",
      description: "",
      apply: "Apply",
      cancel: "Cancel"
    };
    command;
    dialog;
    heading;
    description;
    languageLabel;
    language;
    apply;
    cancel;
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, SUBTITLE_SETTINGS_STYLES);
      this.command = document.createElement("pptx-ui-ribbon-command");
      this.command.setAttribute("data-ribbon-control", "slideShow.captions.subtitleSettings");
      this.command.setAttribute("icon", "captions");
      this.command.setAttribute("compact", "");
      this.dialog = document.createElement("dialog");
      this.heading = document.createElement("h2");
      this.description = document.createElement("p");
      this.languageLabel = document.createElement("label");
      this.language = document.createElement("pptx-ui-select");
      this.language.id = "spoken-language";
      this.languageLabel.htmlFor = this.language.id;
      const footer = document.createElement("footer");
      this.cancel = document.createElement("button");
      this.cancel.type = "button";
      this.apply = document.createElement("button");
      this.apply.type = "button";
      footer.append(this.cancel, this.apply);
      this.dialog.append(this.heading, this.description, this.languageLabel, this.language, footer);
      root.append(this.command, this.dialog);
      this.command.addEventListener("command-request", () => this.open());
      this.cancel.addEventListener("click", () => this.close());
      this.dialog.addEventListener("cancel", (event) => {
        event.preventDefault();
        this.close();
      });
      this.dialog.addEventListener("keydown", (event) => {
        event.stopPropagation();
        if (event.key === "Tab") {
          const picker = this.language.shadowRoot?.querySelector("button");
          const controls2 = [
            ...picker && !picker.disabled ? [picker] : [],
            this.cancel,
            this.apply
          ];
          const active = event.composedPath()[0];
          const index = controls2.findIndex((control) => control === active);
          event.preventDefault();
          controls2[(index + (event.shiftKey ? controls2.length - 1 : 1)) % controls2.length].focus();
        }
        if (event.key === "Escape") {
          event.preventDefault();
          this.close();
        }
      });
      this.apply.addEventListener("click", () => {
        const settings = chunkYKJD2CKV_cjs.normalizeSubtitleSettings({ spokenLanguage: this.language.value });
        this.dispatchEvent(
          new CustomEvent("subtitle-settings-change", {
            detail: settings,
            bubbles: true,
            composed: true
          })
        );
        this.close();
      });
    }
    get settings() {
      return { ...this.current };
    }
    set settings(value) {
      this.current = chunkYKJD2CKV_cjs.normalizeSubtitleSettings(value);
    }
    get labels() {
      return this.text;
    }
    set labels(value) {
      this.text = { ...this.text, ...value };
      this.sync();
    }
    get languageDisabled() {
      return this.language.disabled;
    }
    set languageDisabled(value) {
      this.language.disabled = value;
    }
    connectedCallback() {
      this.sync();
    }
    disconnectedCallback() {
      if (this.dialog.open) {
        this.dialog.close();
      }
    }
    open() {
      if (this.dialog.open) {
        return;
      }
      this.sync();
      this.language.value = this.current.spokenLanguage;
      this.dialog.showModal();
      this.language.shadowRoot?.querySelector("button")?.focus();
    }
    close() {
      this.dialog.close();
      this.command.shadowRoot?.querySelector("button")?.focus();
    }
    sync() {
      this.command.setAttribute("label", this.text.title);
      this.dialog.setAttribute("aria-label", this.text.title);
      this.heading.textContent = this.text.title;
      this.description.textContent = this.text.description;
      this.languageLabel.textContent = this.text.language;
      this.language.setAttribute("aria-label", this.text.language);
      this.cancel.textContent = this.text.cancel;
      this.apply.textContent = this.text.apply;
      this.language.replaceChildren(
        ...chunkYKJD2CKV_cjs.SUBTITLE_LANGUAGES.map((value) => {
          const option = document.createElement("option");
          option.value = value;
          option.textContent = value === "auto" ? this.text.browserLanguage : chunkYKJD2CKV_cjs.subtitleLanguageLabel(value);
          return option;
        })
      );
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-subtitle-settings", SubtitleSettingsElement);
}

// src/pptx/web-components/theme-editor-dock.ts
var PHONE_SHEET_Z_INDEX = "69";
function phoneBarTop(host2) {
  const scope = host2.closest("[data-pptx-editor-chrome]") ?? host2.ownerDocument;
  for (const bar of scope.querySelectorAll("pptx-ui-mobile-bar")) {
    const rect = bar.getBoundingClientRect();
    if (rect.height > 0 && rect.width > 0) {
      return rect.top;
    }
  }
  return void 0;
}
function bodyPadding(body) {
  const style = body ? getComputedStyle(body) : void 0;
  const px = (value) => Number.parseFloat(value ?? "") || 0;
  return {
    top: px(style?.paddingTop),
    right: px(style?.paddingRight),
    bottom: px(style?.paddingBottom),
    left: px(style?.paddingLeft)
  };
}
function attachThemeEditorDock(host2, options = {}) {
  if (host2.hasAttribute("inline")) {
    return () => {
    };
  }
  const body = host2.closest("[data-pptx-editor-chrome]")?.querySelector('[data-pptx-chrome="body"]');
  const position = () => {
    const rect = body?.getBoundingClientRect();
    const pad = bodyPadding(body);
    const top = Math.max(0, (rect?.top ?? 0) + pad.top);
    let bottom = Math.min(window.innerHeight, (rect?.bottom ?? window.innerHeight) - pad.bottom);
    const left = Math.max(0, (rect?.left ?? 0) + pad.left);
    const right = Math.min(window.innerWidth, (rect?.right ?? window.innerWidth) - pad.right);
    const narrow = right - left < 768;
    if (options.phoneSheet) {
      const barTop = narrow ? phoneBarTop(host2) : void 0;
      if (barTop !== void 0) {
        bottom = Math.min(bottom, barTop);
      }
      host2.style.zIndex = narrow ? PHONE_SHEET_Z_INDEX : "";
    }
    const width = narrow ? right - left : Math.min(288, right - left);
    const height = Math.max(0, bottom - top) * (narrow ? 0.6 : 1);
    Object.assign(host2.style, {
      left: `${right - width}px`,
      top: `${bottom - height}px`,
      width: `${width}px`,
      height: `${height}px`
    });
  };
  position();
  const observer = typeof ResizeObserver === "undefined" ? void 0 : new ResizeObserver(position);
  if (body) {
    observer?.observe(body);
  }
  window.addEventListener("resize", position);
  window.addEventListener("scroll", position, true);
  return () => {
    observer?.disconnect();
    window.removeEventListener("resize", position);
    window.removeEventListener("scroll", position, true);
  };
}

// src/pptx/web-components/theme-editor-styles.ts
var THEME_EDITOR_STYLES = `
:host { display: block; position: fixed; z-index: 1090; box-sizing: border-box; width: 288px;
 color: var(--pptx-foreground, #e2e8f0); background: var(--pptx-card, #181c20);
 border-left: 1px solid var(--pptx-border, #33334d); box-shadow: -8px 0 24px #0002;
 font: 12px/1.4 var(--pptx-ui-font-family, var(--office-font, system-ui, sans-serif)); }
:host([inline]) { position: static; width: 100%; border: 0; box-shadow: none; }
:host([inline]) .close { display: none; }
* { box-sizing: border-box; }
.panel { display: flex; flex-direction: column; height: 100%; min-height: 0; }
header { display: flex; align-items: center; justify-content: space-between; padding: 10px; flex: none; }
h3 { margin: 0; font-size: 13px; font-weight: 600; }
.content { display: grid; gap: 10px; padding: 0 10px 10px; overflow-y: auto; min-height: 0; }
section { padding: 8px; border: 1px solid var(--pptx-border, #33334d); border-radius: 5px; }
h4, label > span { display: block; margin: 0 0 5px; color: var(--pptx-muted-foreground, #94a3b8); font-size: 10px; }
h4 { text-transform: uppercase; letter-spacing: .03em; font-weight: 500; }
input[type=text], pptx-ui-select { display: block; width: 100%; min-height: 28px; padding: 4px 6px;
 background: var(--pptx-background, #0e1114); border: 1px solid var(--pptx-border, #33334d);
 border-radius: 4px; color: inherit; font: inherit; }
button { color: inherit; font: inherit; background: var(--pptx-secondary, #20252b);
 border: 1px solid var(--pptx-border, #33334d); border-radius: 4px; padding: 5px 7px; cursor: pointer; }
button:hover { background: var(--pptx-accent, #33334d); }
button:disabled, input:disabled { opacity: .45; cursor: default; }
button:focus-visible, input:focus-visible, pptx-ui-select:focus-within { outline: 2px solid var(--pptx-ring, #ec6b3d); outline-offset: 2px; }
.close { border: 0; background: transparent; min-width: 28px; min-height: 28px; }
.presets, .colors { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; }
.preset { text-align: left; font-size: 10px; min-height: 42px; }
.preset[aria-pressed=true] { border-color: var(--pptx-primary, #ec6b3d); }
.swatches { display: flex; height: 12px; overflow: hidden; border-radius: 2px; margin-bottom: 4px; }
.swatches span { flex: 1; }
.colors label { min-width: 0; }
.colors label > span { font-size: 9px; }
.color-row { display: flex; gap: 4px; }
input[type=color] { width: 28px; height: 28px; padding: 0; flex: none; border: 1px solid var(--pptx-border, #33334d); background: transparent; }
.color-row input[type=text] { min-width: 0; font: 10px monospace; }
.font-fields { display: grid; gap: 8px; }
.preview { padding: 8px; border-radius: 4px; display: grid; gap: 4px; margin-top: 8px; }
.actions { display: flex; gap: 6px; padding: 8px 10px; border-top: 1px solid var(--pptx-border, #33334d); flex: none; }
.apply { flex: 1; background: var(--pptx-primary, #ec6b3d); color: var(--pptx-primary-foreground, #fff); border-color: transparent; }
@media (pointer: coarse), (max-width: 767px) { button, input[type=text], pptx-ui-select, .close { min-height: 44px; } }
@media (forced-colors: active) { :host, section, button, input { border-color: CanvasText; }
 button:focus-visible, input:focus-visible { outline-color: Highlight; } }
`;
function createThemeEditorView(root, actions) {
  const doc = root.ownerDocument;
  const panel = doc.createElement("div");
  panel.className = "panel";
  panel.setAttribute("role", "dialog");
  const texts = /* @__PURE__ */ new Map();
  function caption2(key, node) {
    texts.set(key, [...texts.get(key) ?? [], node]);
  }
  function button(key, action, className = "") {
    const node = doc.createElement("button");
    node.type = "button";
    node.className = className;
    caption2(key, node);
    node.addEventListener("click", action);
    return node;
  }
  const header = doc.createElement("header");
  const heading = doc.createElement("h3");
  caption2("title", heading);
  const close = button("close", actions.close, "close");
  header.append(heading, close);
  const content = doc.createElement("div");
  content.className = "content";
  function section(key) {
    const node = doc.createElement("section");
    const title = doc.createElement("h4");
    caption2(key, title);
    node.append(title);
    content.append(node);
    return node;
  }
  function field(key) {
    const label = doc.createElement("label");
    const span = doc.createElement("span");
    caption2(key, span);
    label.append(span);
    return label;
  }
  const name = doc.createElement("input");
  name.type = "text";
  name.addEventListener("input", () => actions.edit((draft) => ({ ...draft, name: name.value })));
  const nameSection = section("themeName");
  nameSection.append(name);
  const presets = section("presetThemes");
  const presetGrid = doc.createElement("div");
  presetGrid.className = "presets";
  const presetButtons = chunkYKJD2CKV_cjs.PRESET_THEMES.map((preset) => {
    const node = doc.createElement("button");
    node.type = "button";
    node.className = "preset";
    node.setAttribute("aria-label", preset.name);
    const swatches = doc.createElement("span");
    swatches.className = "swatches";
    for (const key of ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]) {
      const swatch = doc.createElement("span");
      swatch.style.backgroundColor = preset.colorScheme[key] ?? "";
      swatches.append(swatch);
    }
    node.append(swatches, doc.createTextNode(preset.name));
    node.addEventListener(
      "click",
      () => actions.edit((draft) => ({
        ...draft,
        name: preset.name,
        colorScheme: { ...preset.colorScheme },
        fontScheme: {
          ...draft.fontScheme,
          majorFont: { ...draft.fontScheme.majorFont, latin: preset.majorFont },
          minorFont: { ...draft.fontScheme.minorFont, latin: preset.minorFont }
        }
      }))
    );
    presetGrid.append(node);
    return node;
  });
  presets.append(presetGrid);
  const colors = section("colorScheme");
  const colorGrid = doc.createElement("div");
  colorGrid.className = "colors";
  const colorFields = pptx.THEME_COLOR_SCHEME_KEYS.map((slot) => {
    const label = field(chunkYKJD2CKV_cjs.THEME_EDITOR_COLOR_LABELS[slot]);
    const row = doc.createElement("div");
    row.className = "color-row";
    const picker = doc.createElement("input");
    picker.type = "color";
    const hex = doc.createElement("input");
    hex.type = "text";
    hex.maxLength = 7;
    const edit = (value) => {
      if (/^#[\da-f]{6}$/iu.test(value)) {
        actions.edit((draft) => ({
          ...draft,
          colorScheme: { ...draft.colorScheme, [slot]: value }
        }));
      }
    };
    picker.addEventListener("input", () => edit(picker.value));
    hex.addEventListener("input", () => edit(hex.value));
    row.append(picker, hex);
    label.append(row);
    colorGrid.append(label);
    return { slot, picker, hex };
  });
  colors.append(colorGrid);
  const previewSection = section("preview");
  const shades = doc.createElement("div");
  shades.style.cssText = "display:grid;grid-template-columns:repeat(12,1fr);gap:1px";
  previewSection.append(shades);
  const fonts = doc.createElement("div");
  fonts.className = "font-fields";
  const fontFields = ["majorFont", "minorFont"].map((key, i) => {
    const label = field(i === 0 ? "headingFont" : "bodyFont");
    const select = doc.createElement("pptx-ui-select");
    select.addEventListener(
      "change",
      () => actions.edit((draft) => ({
        ...draft,
        fontScheme: {
          ...draft.fontScheme,
          [key]: { ...draft.fontScheme[key], latin: select.value }
        }
      }))
    );
    label.append(select);
    fonts.append(label);
    return { key, select };
  });
  previewSection.append(fonts);
  const preview = doc.createElement("div");
  preview.className = "preview";
  const previewHeading = doc.createElement("span");
  const previewBody = doc.createElement("span");
  caption2("headingSample", previewHeading);
  caption2("bodySample", previewBody);
  preview.append(previewHeading, previewBody);
  previewSection.append(preview);
  const footer = doc.createElement("div");
  footer.className = "actions";
  footer.append(
    button("applyToPresentation", actions.apply, "apply"),
    button("reset", actions.reset)
  );
  panel.append(header, content, footer);
  root.append(panel);
  return {
    focus: () => name.focus(),
    paint(draft, labels, disabled) {
      for (const [key, nodes] of texts) {
        for (const node of nodes) {
          node.textContent = labels[key] ?? key;
        }
      }
      panel.setAttribute("aria-label", labels.title ?? "Edit Theme");
      close.setAttribute("aria-label", labels.close ?? "Close");
      name.setAttribute("aria-label", labels.themeName ?? "Theme name");
      name.placeholder = labels.themeNamePlaceholder ?? "";
      name.value = draft.name;
      colorFields.forEach(({ slot, picker, hex }) => {
        const text = labels[chunkYKJD2CKV_cjs.THEME_EDITOR_COLOR_LABELS[slot]] ?? slot;
        picker.setAttribute("aria-label", text);
        hex.setAttribute("aria-label", `${text} hex`);
        picker.value = chunkYKJD2CKV_cjs.themeEditorHex(draft.colorScheme[slot]);
        hex.value = draft.colorScheme[slot] ?? "";
      });
      fontFields.forEach(({ key, select }, i) => {
        const value = draft.fontScheme[key]?.latin ?? "";
        const options = [.../* @__PURE__ */ new Set([value, ...chunkYKJD2CKV_cjs.COMMON_FONTS])].filter(Boolean);
        if (Array.from(select.options).map((item) => item.value).join("|") !== options.join("|")) {
          select.replaceChildren(
            ...options.map((font) => {
              const option = doc.createElement("option");
              option.value = font;
              option.textContent = font;
              return option;
            })
          );
        }
        select.value = value;
        select.setAttribute("aria-label", labels[i === 0 ? "headingFont" : "bodyFont"] ?? key);
        select.disabled = disabled;
      });
      presetButtons.forEach(
        (node, i) => node.setAttribute("aria-pressed", String(draft.name === chunkYKJD2CKV_cjs.PRESET_THEMES[i].name))
      );
      shades.replaceChildren(
        ...(chunkYKJD2CKV_cjs.buildThemeColorGrid(draft.colorScheme, (key) => labels[key] ?? key) ?? []).flat().map((cell) => {
          const swatch = doc.createElement("span");
          swatch.style.cssText = `height:10px;background:${cell.hex}`;
          swatch.title = `${cell.colLabel}: ${cell.rowLabel}`;
          return swatch;
        })
      );
      preview.style.backgroundColor = chunkYKJD2CKV_cjs.themeEditorHex(draft.colorScheme.lt1);
      Object.assign(previewHeading.style, {
        color: chunkYKJD2CKV_cjs.themeEditorHex(draft.colorScheme.dk2),
        fontFamily: draft.fontScheme.majorFont?.latin
      });
      Object.assign(previewBody.style, {
        color: chunkYKJD2CKV_cjs.themeEditorHex(draft.colorScheme.dk1),
        fontFamily: draft.fontScheme.minorFont?.latin
      });
      panel.querySelectorAll("input, button").forEach((node) => {
        node.disabled = node !== close && disabled;
      });
    }
  };
}

// src/pptx/web-components/theme-editor.ts
function definePptxThemeEditor(registry) {
  if (registry.get("pptx-ui-theme-editor")) {
    return;
  }
  class ThemeEditorElement extends HTMLElement {
    current;
    draft = chunkYKJD2CKV_cjs.createThemeEditorEdit();
    text = {};
    locked = false;
    dirty = false;
    opener;
    undock;
    view;
    constructor() {
      super();
      const root = this.attachShadow({ mode: "open" });
      chunkYKJD2CKV_cjs.attachControlStyles(root, THEME_EDITOR_STYLES);
      this.view = createThemeEditorView(root, {
        edit: (update) => {
          if (!this.locked) {
            this.draft = update(this.draft);
            this.dirty = true;
            this.paint();
          }
        },
        apply: () => {
          if (!this.locked) {
            this.dispatchEvent(
              new CustomEvent("theme-editor-apply", {
                detail: structuredClone(this.draft),
                bubbles: true,
                composed: true
              })
            );
          }
        },
        reset: () => {
          if (!this.locked) {
            this.draft = chunkYKJD2CKV_cjs.createThemeEditorEdit(this.current);
            this.dirty = false;
            this.paint();
          }
        },
        close: () => this.close()
      });
      root.addEventListener("keydown", (event) => {
        const key = event;
        key.stopPropagation();
        if (key.key === "Escape" && !key.defaultPrevented) {
          key.preventDefault();
          this.close();
        }
      });
    }
    get theme() {
      return this.current;
    }
    set theme(value) {
      this.current = value;
      if (!this.dirty) {
        this.draft = chunkYKJD2CKV_cjs.createThemeEditorEdit(value);
      }
      this.paint();
    }
    get labels() {
      return this.text;
    }
    set labels(value) {
      this.text = { ...value };
      this.paint();
    }
    get disabled() {
      return this.locked;
    }
    set disabled(value) {
      this.locked = value;
      this.paint();
    }
    connectedCallback() {
      let active = document.activeElement;
      while (active?.shadowRoot?.activeElement) {
        active = active.shadowRoot.activeElement;
      }
      this.opener = active instanceof HTMLElement ? active : void 0;
      this.undock = attachThemeEditorDock(this);
      this.paint();
      if (!this.hasAttribute("inline")) {
        queueMicrotask(() => {
          if (this.isConnected) {
            this.view.focus();
          }
        });
      }
    }
    disconnectedCallback() {
      this.undock?.();
      if (document.activeElement === this) {
        this.opener?.focus();
      }
    }
    close() {
      this.opener?.focus();
      this.dispatchEvent(new CustomEvent("theme-editor-close", { bubbles: true, composed: true }));
    }
    paint() {
      this.view.paint(this.draft, this.text, this.locked);
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-theme-editor", ThemeEditorElement);
}

// src/pptx/web-components/chart-format-pane-styles.ts
var CHART_FORMAT_PANE_STYLES = `
:host { display: block; position: fixed; z-index: 1090; box-sizing: border-box; width: 288px;
 color: var(--pptx-foreground, #e2e8f0); background: var(--pptx-card, #181c20);
 border-left: 1px solid var(--pptx-border, #33334d); box-shadow: -8px 0 24px #0002;
 font: 12px/1.4 var(--pptx-ui-font-family, var(--office-font, system-ui, sans-serif)); }
:host([inline]) { position: static; width: 100%; border: 0; box-shadow: none; }
* { box-sizing: border-box; }
.panel { display: flex; flex-direction: column; height: 100%; min-height: 0; }
header { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding: 10px 10px 6px; flex: none; }
h3 { margin: 0; font-size: 14px; font-weight: 600; }
.options-row { display: flex; align-items: end; gap: 6px; padding: 0 10px 6px; flex: none; }
.picker { flex: 1; min-width: 0; }
.picker > span, .caption { display: block; color: var(--pptx-muted-foreground, #94a3b8); font-size: 11px; }
.picker > span { margin-bottom: 3px; }
.tabs { display: flex; gap: 2px; padding: 0 10px; border-bottom: 1px solid var(--pptx-border, #33334d); flex: none; overflow-x: auto; }
.tabs button { border: 0; border-bottom: 2px solid transparent; border-radius: 0; background: transparent; padding: 6px 8px; white-space: nowrap; }
.tabs button[aria-selected=true] { border-bottom-color: var(--pptx-primary, #ec6b3d); font-weight: 600; }
.content { display: grid; align-content: start; gap: 4px; padding: 6px 10px 12px; overflow-y: auto; min-height: 0; flex: 1; }
section { border-bottom: 1px solid var(--pptx-border, #33334d); padding-bottom: 6px; }
.section-toggle { display: flex; width: 100%; align-items: center; gap: 6px; border: 0; background: transparent; padding: 6px 0; font-weight: 600; text-align: left; }
.section-toggle::before { content: ''; width: 0; height: 0; border-left: 5px solid currentColor; border-top: 4px solid transparent; border-bottom: 4px solid transparent; transition: transform .12s; }
.section-toggle[aria-expanded=true]::before { transform: rotate(90deg); }
.fields { display: grid; gap: 6px; padding: 2px 0 4px 11px; }
.radio-group { border: 0; margin: 0; padding: 0; display: grid; gap: 3px; }
.radio-group legend { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0 0 0 0); }
.choice, .field-checkbox { display: flex; align-items: center; gap: 6px; }
.choice .caption, .field-checkbox .caption { color: inherit; font-size: 12px; }
.choice:has(pptx-ui-radio[disabled]) { opacity: .5; }
.field { display: grid; grid-template-columns: 1fr minmax(0, 112px) auto; align-items: center; gap: 6px; }
.field-checkbox { display: flex; }
.unit { color: var(--pptx-muted-foreground, #94a3b8); font-size: 11px; min-width: 14px; }
pptx-ui-select, input[type=number], input[type=text] { display: block; width: 100%; min-height: 26px; padding: 3px 6px; color: inherit; font: inherit;
 background: var(--pptx-background, #0e1114); border: 1px solid var(--pptx-border, #33334d); border-radius: 4px; }
input[type=color] { width: 44px; height: 26px; padding: 0; border: 1px solid var(--pptx-border, #33334d); background: transparent; justify-self: start; }
button { color: inherit; font: inherit; background: var(--pptx-secondary, #20252b);
 border: 1px solid var(--pptx-border, #33334d); border-radius: 4px; padding: 4px 8px; cursor: pointer; }
button:hover:not(:disabled) { background: var(--pptx-accent, #33334d); }
button:disabled, input:disabled { opacity: .5; cursor: default; }
.text-options[aria-pressed=true] { border-color: var(--pptx-primary, #ec6b3d); background: var(--pptx-accent, #33334d); }
.file-button { justify-self: start; }
.close { border: 0; background: transparent; min-width: 28px; min-height: 28px; font-size: 18px; line-height: 1; }
.note { margin: 2px 0 0; color: var(--pptx-muted-foreground, #94a3b8); font-size: 11px; }
button:focus-visible, input:focus-visible { outline: 2px solid var(--pptx-ring, #ec6b3d); outline-offset: 1px; }
@media (pointer: coarse), (max-width: 767px) {
 pptx-ui-select, input[type=number], input[type=text], .close, .tabs button { min-height: 44px; }
 pptx-ui-radio, pptx-ui-checkbox { width: 20px; height: 20px; }
 .choice, .field-checkbox { min-height: 32px; }
 :host(:not([inline])) { border-left: 0; border-top: 1px solid var(--pptx-border, #33334d); border-radius: 12px 12px 0 0; }
}
@media (forced-colors: active) { :host, section, button, input, pptx-ui-select { border-color: CanvasText; }
 .tabs button[aria-selected=true] { border-bottom-color: Highlight; } }
`;

// src/pptx/web-components/chart-format-pane.ts
var echo = (key) => key;
function definePptxChartFormatPane(registry) {
  if (registry.get("pptx-ui-chart-format-pane")) {
    return;
  }
  chunkJRDBDVHA_cjs.defineChartFormatPane(registry);
  const Base = registry.get("office-ui-chart-format-pane");
  class ChartFormatPaneElement extends Base {
    static targetEvent = "chart-format-target";
    static closeEvent = "chart-format-close";
    static controlTags = {
      select: "pptx-ui-select",
      radio: "pptx-ui-radio",
      checkbox: "pptx-ui-checkbox"
    };
    static replayed = [...Base.replayed, "chartData"];
    #data;
    #t = echo;
    #undock;
    constructor() {
      super();
      if (this.shadowRoot) {
        chunkYKJD2CKV_cjs.attachControlStyles(this.shadowRoot, CHART_FORMAT_PANE_STYLES);
      }
    }
    get chartData() {
      return this.#data;
    }
    set chartData(value) {
      this.#data = value;
      this.source = value && chunkYKJD2CKV_cjs.pptxChartFormatSource(value);
    }
    get translateLabel() {
      return this.#t;
    }
    set translateLabel(value) {
      this.#t = value ?? echo;
      super.translateLabel = (key, params) => {
        const pptxKey = chunkYKJD2CKV_cjs.pptxChartFormatKey(key);
        const translated = this.#t(pptxKey, params);
        return translated === pptxKey ? key : translated;
      };
    }
    connectedCallback() {
      super.connectedCallback();
      this.#undock = attachThemeEditorDock(this, { phoneSheet: true });
    }
    disconnectedCallback() {
      super.disconnectedCallback();
      this.#undock?.();
    }
    commit(edit) {
      if (!this.#data) {
        return;
      }
      const next = chunkYKJD2CKV_cjs.applyChartFormatEdit(this.#data, edit);
      if (!next) {
        return;
      }
      this.chartData = next;
      this.dispatchEvent(
        new CustomEvent("chart-format-change", {
          detail: { chartData: next, target: edit.target },
          bubbles: true,
          composed: true
        })
      );
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-chart-format-pane", ChartFormatPaneElement);
}

// src/pptx/web-components/ribbon-command-run.ts
var MAX_FRAMES = 30;
function pressable(control) {
  if (control.matches('button, [role="button"], [role="menuitem"]')) {
    return control;
  }
  return control.shadowRoot?.querySelector("button:not(:disabled)") ?? control.querySelector("button:not(:disabled)") ?? control;
}
function openCollapsedGroup(control) {
  const group = control.closest("[data-ribbon-group][data-collapsed]");
  if (!group || group.hasAttribute("data-open")) {
    return;
  }
  (group.shadowRoot?.querySelector(".face") ?? group.querySelector(':scope > [data-pptx-chrome="ribbon-collapse"]'))?.click();
}
function findControl(root, id) {
  return root.querySelector(`[data-ribbon-control="${CSS.escape(id)}"]`);
}
function runRibbonControl(root, command) {
  if (!command.startsWith(chunkYKJD2CKV_cjs.RIBBON_SEARCH_COMMAND_PREFIX)) {
    return false;
  }
  const id = command.slice(chunkYKJD2CKV_cjs.RIBBON_SEARCH_COMMAND_PREFIX.length);
  const tab = id.split(".")[0] ?? "";
  const view = root.ownerDocument?.defaultView ?? globalThis.window;
  const press = (control) => {
    openCollapsedGroup(control);
    const target = pressable(control);
    target.focus({ preventScroll: true });
    target.click();
  };
  const existing = findControl(root, id);
  if (existing && existing.getClientRects().length > 0) {
    press(existing);
    return true;
  }
  ribbonTabButtons(root).find((button) => button.dataset["tab"] === tab)?.click();
  let frames = 0;
  const wait = () => {
    const control = findControl(root, id);
    if (control) {
      press(control);
    } else if (frames++ < MAX_FRAMES && view) {
      view.requestAnimationFrame(wait);
    }
  };
  if (view) {
    view.requestAnimationFrame(wait);
  } else {
    wait();
  }
  return true;
}

// src/pptx/web-components/title-bar-icons.ts
var TITLE_BAR_ICON_PATHS = {
  save: "M3 2.5h8l2 2v9H3zM5 2.5v4h5v-4M5 13.5v-4h6v4",
  undo: "M6 4 3 7l3 3M3 7h6.5a3.5 3.5 0 0 1 0 7H8",
  redo: "M10 4l3 3-3 3M13 7H6.5a3.5 3.5 0 0 0 0 7H8",
  play: "M4.5 3v10l8-5z",
  printer: "M4.5 6V2.5h7V6M4.5 11.5h-2v-5h11v5h-2M4.5 9.5h7v4h-7z",
  fileDown: "M9 2H4.5v12h7V4.5zM9 2v2.5h2.5M8 6.5v4M6.3 8.8 8 10.5l1.7-1.7",
  plus: "M8 3.5v9M3.5 8h9",
  spellCheck: "M2 10.5 4.5 4l2.5 6.5M3 8.5h3M8 9.5l2 2 4-5",
  zoomIn: "M7 12a5 5 0 1 0 0-10 5 5 0 0 0 0 10zM10.8 10.8 14 14M7 5v4M5 7h4",
  zoomOut: "M7 12a5 5 0 1 0 0-10 5 5 0 0 0 0 10zM10.8 10.8 14 14M5 7h4",
  search: "M7 12a5 5 0 1 0 0-10 5 5 0 0 0 0 10zM10.8 10.8 14 14"
};

// src/pptx/web-components/title-bar.ts
var EMPTY_STATE2 = {
  editing: false,
  searchVisible: false,
  autosave: { enabled: false, statusKey: "" },
  history: { canUndo: false, canRedo: false },
  quickAccess: { visible: false, position: "above", showCommandLabels: false, commandIds: [] }
};
var ICON_PREFIX2 = "pptx:title-";
var identity7 = (key) => key;
function officeTitleBarState(state, placement) {
  const t = state.translate ?? identity7;
  const tip = state.screenTip ?? ((label) => label);
  const available = state.autosave.toggleAvailable !== false;
  const items = chunkYKJD2CKV_cjs.resolveTitleBarStrip(state, placement).map((item) => {
    const label = t(item.id === "save" ? "pptx.titleBar.save" : item.labelKey);
    const pending = item.id === "undo" ? state.history.undoLabel : item.id === "redo" ? state.history.redoLabel : null;
    const tooltip = pending ? t(item.id === "undo" ? "pptx.toolbar.undoAction" : "pptx.toolbar.redoAction", {
      action: pending
    }) : label;
    return {
      id: item.id,
      icon: `${ICON_PREFIX2}${item.icon}`,
      label,
      title: tip(tooltip),
      disabled: item.id === "undo" && !state.history.canUndo || item.id === "redo" && !state.history.canRedo
    };
  });
  return {
    appMark: "P",
    fileName: state.fileName || t(chunkYKJD2CKV_cjs.TITLE_BAR_DEFAULT_FILE_KEY),
    status: state.editing ? t(state.autosave.statusKey) : void 0,
    tone: state.autosave.enabled ? state.autosave.tone : "idle",
    autosave: state.editing ? {
      enabled: state.autosave.enabled,
      available,
      label: t("pptx.titleBar.autoSave"),
      stateLabel: t(
        state.autosave.enabled ? "pptx.titleBar.autoSaveOn" : "pptx.titleBar.autoSaveOff"
      ),
      toggleLabel: t("pptx.titleBar.toggleAutoSave"),
      title: available ? t("pptx.titleBar.toggleAutoSave") : t("pptx.autosave.disabledByHost")
    } : void 0,
    quickAccess: {
      label: t("pptx.options.quickAccess.label"),
      items,
      showLabels: state.quickAccess.showCommandLabels
    },
    search: state.searchVisible ? {
      placeholder: t("pptx.titleBar.searchPlaceholder"),
      label: t("pptx.titleBar.search"),
      heading: t("pptx.titleBar.searchCommands"),
      empty: t("pptx.titleBar.searchNoResults"),
      collapsed: state.searchCollapsed === true,
      match: (query) => chunkYKJD2CKV_cjs.filterCommands(query, t, state.commands).map((entry) => ({
        id: entry.command,
        label: chunkYKJD2CKV_cjs.commandSearchLabel(entry, t),
        category: entry.category
      })),
      content: state.contentSearch === false ? void 0 : (query) => `${t("pptx.titleBar.searchContent")} \u201C${query}\u201D`,
      contentIcon: `${ICON_PREFIX2}search`
    } : void 0
  };
}
function definePptxTitleBar(registry) {
  if (registry.get("pptx-ui-title-bar")) {
    return;
  }
  for (const [name, d] of Object.entries(TITLE_BAR_ICON_PATHS)) {
    chunkYKQC6SDC_cjs.registerIcon(`${ICON_PREFIX2}${name}`, { d, viewBox: "0 0 16 16" });
  }
  chunkJRDBDVHA_cjs.defineTitleBar(registry);
  const Base = registry.get("office-ui-title-bar");
  const setShared = Object.getOwnPropertyDescriptor(Base.prototype, "state").set;
  class PptxTitleBar extends Base {
    static autosaveEvent = "toggle-autosave";
    static searchEvent = "command-search";
    static switchTag = "pptx-ui-switch";
    static searchTag = "pptx-ui-search";
    #model = EMPTY_STATE2;
    constructor() {
      super();
      if (this.shadowRoot) {
        chunkYKJD2CKV_cjs.attachControlStyles(this.shadowRoot, chunkYKJD2CKV_cjs.bridgeCss("pptx-ui-title-bar"));
      }
    }
    get state() {
      return this.#model;
    }
    set state(value) {
      this.#model = value ?? EMPTY_STATE2;
      this.#sync();
    }
    // Both reach the shared element's own callbacks, so the alias keeps its update lifecycle (a
    // skipped `connectedCallback` left `updateComplete` pending for good).
    connectedCallback() {
      this.#sync();
      super.connectedCallback();
    }
    attributeChangedCallback(name, old, value) {
      super.attributeChangedCallback(name, old, value);
      this.#sync();
    }
    /**
     * A `ribbon:` search result runs on the ribbon itself (its tab, then the control), so
     * every binding finds every ribbon command; anything else goes to the host as before.
     */
    fire(type, detail, cancelable = false) {
      const command = detail?.command;
      if (type === "command-search" && typeof command === "string") {
        const scope = this.closest("[data-pptx-editor-chrome]") ?? this.ownerDocument;
        if (runRibbonControl(scope, command)) {
          return true;
        }
      }
      return super.fire(type, detail, cancelable);
    }
    activate(id) {
      const [name, detail] = id === "save" || id === "undo" || id === "redo" ? [id, null] : ["quick-command", { id }];
      this.dispatchEvent(new CustomEvent(name, { detail, bubbles: true, composed: true }));
    }
    rendered() {
      const search = this.shadowRoot?.querySelector('[part="search"]');
      search?.setAttribute("data-pptx-search-surface", "");
      search?.setAttribute("data-pptx-search-input", "");
      const below = this.placement === "belowRibbon";
      this.toggleAttribute("data-pptx-title-bar", !below);
      if (below) {
        this.setAttribute("data-pptx-quick-access", "below");
      } else {
        this.removeAttribute("data-pptx-quick-access");
      }
    }
    #sync() {
      setShared.call(this, officeTitleBarState(this.#model, this.placement));
    }
  }
  chunkTZF262D7_cjs.defineElement(registry, "pptx-ui-title-bar", PptxTitleBar);
}

// src/pptx/web-components/pdf-export-options.ts
function choosePdfExportSelection(container, input) {
  if (!chunkYKJD2CKV_cjs.pdfExportAsksForRange(input.settings) || !container) {
    return Promise.resolve({});
  }
  const doc = container.ownerDocument;
  if (!doc.defaultView?.customElements.get("pptx-ui-pdf-export-dialog")) {
    return Promise.resolve({});
  }
  const dialog = doc.createElement("pptx-ui-pdf-export-dialog");
  dialog.slides = input.slides;
  dialog.customShows = (input.customShows ?? []).map(({ id, name, ...members }) => ({
    id,
    name,
    slideIndexes: chunkYKJD2CKV_cjs.resolveCustomShowIndexes(input.slides, members)
  }));
  dialog.sources = { selected: [...new Set(input.selectedIndexes ?? [input.currentSlide])] };
  dialog.currentSlide = input.currentSlide;
  dialog.includeHiddenSlides = input.settings.includeHiddenSlides;
  dialog.translateLabel = input.translate;
  return new Promise((resolve) => {
    let selection = null;
    dialog.addEventListener("pdf-export-confirm", (event) => {
      selection = event.detail.selection;
      if (input.settings.mode === "pictures")
        selection.publication = { ...selection.publication, pictures: true };
      if (selection.publication?.layout === "notes" && input.notesMaster)
        selection.publication.notesMaster = input.notesMaster;
      if (selection.publication?.includeProperties && input.coreProperties)
        selection.publication.properties = input.coreProperties;
      if (selection.publication && input.notesCanvasSize)
        selection.publication.paper = input.notesCanvasSize;
    });
    dialog.addEventListener("dialog-close", () => {
      dialog.remove();
      resolve(selection);
    });
    container.append(dialog);
    dialog.open = true;
  });
}

// src/pptx/web-components/ribbon-launchers.ts
var LAUNCHER_CHROME = "group-launcher";
var SELECTOR = `[data-pptx-chrome="${LAUNCHER_CHROME}"]`;
var GLYPH = "M2 2h4M2 2v4M10 10 4 4M10 10H7M10 10V7";
function glyph(doc) {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 12 12");
  svg.setAttribute("aria-hidden", "true");
  const path = doc.createElementNS(svg.namespaceURI, "path");
  path.setAttribute("d", GLYPH);
  svg.append(path);
  return svg;
}
function syncLaunchers(content, launchers) {
  for (const group of content.querySelectorAll("[data-ribbon-group]")) {
    const launcher = launchers[group.dataset.ribbonGroup ?? ""];
    if (!launcher || group.parentElement?.closest("[data-ribbon-group]")) {
      continue;
    }
    const label = launcher.label();
    if (group.localName === "pptx-ui-ribbon-group") {
      group.setAttribute("launcher", "");
      group.setAttribute("launcher-label", label);
      continue;
    }
    let button = group.querySelector(`:scope > ${SELECTOR}`);
    if (!button) {
      button = group.ownerDocument.createElement("button");
      button.type = "button";
      button.dataset.pptxChrome = LAUNCHER_CHROME;
      button.append(glyph(group.ownerDocument));
      group.append(button);
    }
    button.title = label;
    button.setAttribute("aria-label", label);
  }
}
function listenForLaunchers(content, launchers) {
  const click = (event) => {
    const button = event.target?.closest?.(SELECTOR);
    const id = button?.closest("[data-ribbon-group]")?.dataset.ribbonGroup;
    if (id) {
      launchers[id]?.run();
    }
  };
  const shared = (event) => {
    const id = event.detail?.id;
    if (id) {
      launchers[id]?.run();
    }
  };
  content.addEventListener("click", click);
  content.addEventListener("launcher-request", shared);
  return () => {
    content.removeEventListener("click", click);
    content.removeEventListener("launcher-request", shared);
  };
}
var HOME_LAUNCHER_GROUPS = ["home.font", "home.paragraph", "home.drawing"];
var HOME_LAUNCHER_SECTIONS = {
  "home.font": "font",
  "home.paragraph": "paragraph",
  "home.drawing": "fill"
};
function homeLaunchers(label, run) {
  return Object.fromEntries(HOME_LAUNCHER_GROUPS.map((id) => [id, { label, run: () => run(id) }]));
}

// src/pptx/web-components/ribbon-overflow.ts
var COLLAPSE_FACE = "ribbon-collapse";
var FACE_SELECTOR = `[data-pptx-chrome="${COLLAPSE_FACE}"]`;
var DESKTOP_MIN_WIDTH = 768;
var EDITOR_CHROME_ROOT = "[data-pptx-editor-chrome]";
var CONTROL_FACE = {
  "home.clipboard": "home.clipboard.paste",
  "home.slides": "home.slides.newSlide",
  "home.font": "home.font.bold",
  "home.paragraph": "home.paragraph.alignLeft",
  "home.editing": "home.editing.find",
  "home.addIns": "home.addIns.addIns",
  "home.drawing": "home.drawing.shapes"
};
var PATH_FACE = {
  "insert.slides": "newSlide",
  "insert.tables": "table",
  "insert.images": "image",
  "insert.camera": "camera",
  "insert.illustrations": "shapes",
  "insert.forms": "forms",
  "insert.addIns": "addIns",
  "insert.links": "link",
  "insert.comments": "messagePlus",
  "insert.text": "textBox",
  "insert.symbols": "equation",
  "insert.media": "video",
  "draw.tools": "pencil",
  "draw.selection": "cursor",
  "draw.pens": "penTool",
  "draw.convert": "shapes",
  "draw.guides": "ruler",
  "draw.replay": "play",
  "design.themes": "palette",
  "design.variants": "palette",
  "design.customize": "paint",
  "design.designer": "lightbulb",
  "transitions.transitionToThisSlide": "sparkles",
  "animations.animation": "star",
  "animations.motionPath": "spline",
  "animations.advancedAnimation": "sparkles",
  "slideShow.startSlideShow": "presentation",
  "slideShow.present": "broadcast",
  "slideShow.setUp": "settings",
  "slideShow.captions": "captions",
  "slideShow.monitors": "monitor",
  "record.record": "record",
  "record.manage": "screenRecording",
  "review.proofing": "spelling",
  "review.language": "languages",
  "review.comments": "message",
  "review.compare": "compare",
  "review.protect": "lock",
  "review.ink": "eyeOff",
  "view.presentationViews": "presentation",
  "view.masterViews": "layoutGrid",
  "view.show": "ruler",
  "view.zoom": "zoomIn",
  "view.color": "palette",
  "view.colorGrayscale": "palette",
  "view.window": "panelRight",
  "view.macros": "code",
  "tableDesign.tableStyleOptions": "settings",
  "tableDesign.drawBorders": "penTool",
  "tableLayout.rowsColumns": "grid",
  "tableLayout.merge": "layoutGrid",
  "tableLayout.alignment": "indent",
  "tableLayout.tableSize": "maximize",
  "chartDesign.chartLayouts": "chart",
  "chartDesign.data": "table",
  "chartDesign.type": "chart",
  "chartFormat.currentSelection": "cursor",
  "smartArtDesign.createGraphic": "shapes",
  "smartArtDesign.layouts": "layoutGrid",
  "videoFormat.poster": "image",
  "playback.bookmarks": "star",
  "playback.editing": "video",
  "playback.options": "settings",
  "playback.audioStyles": "audio"
};
var FAMILY_FACE = {
  clipboard: "copy",
  preview: "play",
  timing: "clock",
  arrange: "layers",
  size: "ruler",
  cellSize: "ruler",
  accessibility: "accessibility",
  adjust: "sparkles",
  shapeStyles: "paint",
  smartArtStyles: "paint",
  chartStyles: "paint",
  tableStyles: "table",
  wordArtStyles: "wordArt",
  pictureStyles: "paintbrush",
  insertShapes: "shapes",
  shapes: "shapes",
  table: "table",
  camera: "camera",
  help: "help",
  reset: "reset"
};
function groupFace(id) {
  return PATH_FACE[id] ?? FAMILY_FACE[id.split(".")[1] ?? ""] ?? "layers";
}
var isGroup = (el) => el instanceof HTMLElement;
var CONTEXTUAL_FORMAT = /^(?!(?:home|insert|draw|design|transitions|animations|slideShow|record|review|view|help)\.)/u;
var MEDIA_FORMAT = /^(?:videoFormat|audioFormat|smartArtFormat)\./u;
var COLLAPSING_GROUPS = /^[A-Za-z]+\.[A-Za-z]+$/u;
var MEDIA_PRIORITY = {
  adjust: 0,
  size: 0,
  arrange: 1,
  wordArtStyles: 2,
  pictureStyles: 3,
  shapeStyles: 3,
  "audioFormat.size": 4
};
var CONTEXTUAL_PRIORITY = {
  arrange: 0,
  accessibility: 0,
  reset: 0,
  size: 1,
  layouts: 1,
  createGraphic: 1,
  insertShapes: 1,
  wordArtStyles: 2,
  adjust: 3,
  pictureStyles: 3,
  shapeStyles: 3,
  smartArtStyles: 3,
  chartStyles: 3,
  tableStyles: 3
};
function groupsOf(content) {
  return [...content.querySelectorAll("[data-ribbon-group]")].filter(
    (el) => isGroup(el) && COLLAPSING_GROUPS.test(el.dataset.ribbonGroup ?? "") && el.getBoundingClientRect().width > 0 && el.parentElement?.closest("[data-ribbon-group]") === null
  );
}
function captionOf(group) {
  return (group.getAttribute("label") ?? group.querySelector(':scope > [data-pptx-chrome="ribbon-group-label"]')?.textContent ?? group.getAttribute("aria-label") ?? "").trim();
}
function faceIcon(doc, id) {
  const control = CONTROL_FACE[id];
  if (control && chunkYKJD2CKV_cjs.RIBBON_CONTROL_ICONS[control]) {
    return chunkYKJD2CKV_cjs.createRibbonControlIcon(doc, control);
  }
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 20 20");
  svg.setAttribute("fill", "none");
  svg.setAttribute("stroke", "currentColor");
  const path = doc.createElementNS(svg.namespaceURI, "path");
  path.setAttribute("d", chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS[groupFace(id)] ?? chunkYKJD2CKV_cjs.RIBBON_ICON_PATHS["layers"] ?? "");
  svg.append(path);
  return svg;
}
function placeCollapsedGroup(group, face) {
  const rect = face.getBoundingClientRect();
  const width = group.ownerDocument.documentElement.clientWidth || (group.ownerDocument.defaultView?.innerWidth ?? 1024);
  const popup = group.shadowRoot?.querySelector(".row") ?? Array.from(group.children).find(
    (child) => !child.matches(
      `${FACE_SELECTOR}, [data-pptx-chrome="ribbon-group-label"], [data-pptx-chrome="group-launcher"]`
    )
  );
  group.style.setProperty("--pptx-collapse-x", "8px");
  const popupWidth = popup?.getBoundingClientRect().width ?? 0;
  group.style.setProperty("--pptx-collapse-y", `${Math.round(rect.bottom + 2)}px`);
  group.style.setProperty(
    "--pptx-collapse-x",
    `${Math.round(Math.max(4, Math.min(rect.left, width - popupWidth - 8)))}px`
  );
}
function ensureFace(group) {
  const id = group.dataset.ribbonGroup ?? "";
  if (group.localName === "pptx-ui-ribbon-group") {
    if (!group.hasAttribute("icon")) {
      group.setAttribute("icon", groupFace(id));
    }
    return;
  }
  const caption2 = captionOf(group);
  let face = group.querySelector(`:scope > ${FACE_SELECTOR}`);
  if (!face) {
    const doc = group.ownerDocument;
    face = doc.createElement("button");
    face.setAttribute("type", "button");
    face.dataset.pptxChrome = COLLAPSE_FACE;
    face.setAttribute("aria-haspopup", "true");
    const label = doc.createElement("span");
    label.className = "label";
    const chevron = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
    chevron.setAttribute("viewBox", "0 0 10 10");
    chevron.setAttribute("class", "chev");
    chevron.setAttribute("aria-hidden", "true");
    const path = doc.createElementNS(chevron.namespaceURI, "path");
    path.setAttribute("d", "m1.5 3.5 3.5 3.5 3.5-3.5");
    chevron.append(path);
    face.append(faceIcon(doc, id), label, chevron);
    group.prepend(face);
  }
  face.querySelector(".label").textContent = caption2;
  face.setAttribute("aria-label", caption2);
  face.title = caption2;
  face.setAttribute("aria-expanded", String(group.hasAttribute("data-open")));
}
function closeAll(content) {
  for (const open of content.querySelectorAll("[data-ribbon-group][data-open]")) {
    open.removeAttribute("data-open");
    (open.shadowRoot?.querySelector(".face") ?? open.querySelector(`:scope > ${FACE_SELECTOR}`))?.setAttribute("aria-expanded", "false");
  }
}
function reflowRibbon(content) {
  const active = chunkRC3VAESC_cjs.modalActiveElement(content.ownerDocument);
  let focusedGroup = null;
  for (let node = active; node && node !== content; ) {
    if (node instanceof HTMLElement && node.hasAttribute("data-ribbon-group")) focusedGroup = node;
    node = node instanceof ShadowRoot ? node.host : node.parentNode;
    if (!node) focusedGroup = null;
  }
  const collapsed = fitRibbon(content);
  if (focusedGroup?.matches("[data-collapsed]:not([data-open])")) {
    const face = focusedGroup.shadowRoot?.querySelector("button.face") ?? focusedGroup.querySelector(`:scope > ${FACE_SELECTOR}`);
    face?.focus({ preventScroll: true });
  }
  return collapsed;
}
function fitRibbon(content) {
  const doc = content.ownerDocument;
  closeAll(content);
  for (const collapsed2 of content.querySelectorAll("[data-ribbon-group][data-collapsed]")) {
    collapsed2.removeAttribute("data-collapsed");
  }
  if ((doc.defaultView?.innerWidth ?? DESKTOP_MIN_WIDTH) < DESKTOP_MIN_WIDTH || !content.closest(EDITOR_CHROME_ROOT)) {
    return [];
  }
  const overflows = () => content.scrollWidth - content.clientWidth > 1;
  const collapsed = [];
  for (const scalable2 of content.querySelectorAll("[data-ribbon-scalable]")) {
    setScale(scalable2, "large");
  }
  limitStrips(content, null);
  if (!overflows()) {
    return collapsed;
  }
  const order = groupsOf(content).map((group, index) => ({ group, index })).sort((a, b) => priorityOf(a.group) - priorityOf(b.group) || b.index - a.index).map(({ group }) => group);
  const collapse = (group) => {
    setScale(group, "large");
    ensureFace(group);
    group.setAttribute("data-collapsed", "");
    collapsed.push(group.dataset.ribbonGroup ?? "");
  };
  const scalable = order.filter((item) => item.hasAttribute("data-ribbon-scalable"));
  const refine = () => {
    const steps = ["large", "small", "icons"];
    for (let changed = true; changed; ) {
      changed = false;
      for (const group of [...scalable].reverse()) {
        const current = steps.indexOf(group.dataset.scale ?? "large");
        if (group.hasAttribute("data-collapsed") || current <= 0) {
          continue;
        }
        setScale(group, steps[current - 1]);
        if (overflows()) {
          setScale(group, steps[current]);
        } else {
          changed = true;
        }
      }
    }
    return collapsed;
  };
  for (const group of order.filter((item) => item.hasAttribute("data-ribbon-collapse-first"))) {
    collapse(group);
    if (!overflows()) {
      return refine();
    }
  }
  for (const width of STRIP_WIDTHS) {
    limitStrips(content, width);
    if (!overflows()) {
      return refine();
    }
  }
  for (const scale of ["small", "icons"]) {
    for (const group of scalable) {
      if (!group.hasAttribute("data-collapsed")) {
        setScale(group, scale);
        if (!overflows()) {
          return refine();
        }
      }
    }
  }
  for (const group of order) {
    if (!group.hasAttribute("data-collapsed")) {
      collapse(group);
      if (!overflows()) {
        break;
      }
    }
  }
  return refine();
}
var STRIP_WIDTHS = [360, 240, 160];
function limitStrips(content, width) {
  if (width === null) {
    content.style.removeProperty("--office-ribbon-strip-max");
    content.style.removeProperty("--office-ribbon-strip-overflow");
    return;
  }
  content.style.setProperty("--office-ribbon-strip-max", `${width}px`);
  content.style.setProperty("--office-ribbon-strip-overflow", "clip");
}
function priorityOf(group) {
  const id = group.dataset.ribbonGroup ?? "";
  const family = id.split(".")[1] ?? "";
  return Number(
    group.dataset.ribbonPriority ?? (CONTEXTUAL_FORMAT.test(id) ? MEDIA_FORMAT.test(id) ? MEDIA_PRIORITY[id] ?? MEDIA_PRIORITY[family] : CONTEXTUAL_PRIORITY[family] : void 0) ?? 0
  );
}
function setScale(group, scale) {
  const current = group.dataset.scale ?? "large";
  if (current === scale) {
    return;
  }
  if (scale === "large") {
    delete group.dataset.scale;
  } else {
    group.dataset.scale = scale;
  }
  group.setRibbonScale?.(
    scale
  );
}
function attachRibbonOverflow(content, options = {}) {
  const doc = content.ownerDocument;
  const view = doc.defaultView;
  let frame = 0;
  let forced = false;
  let lastWidth = -1;
  const schedule = (force = false) => {
    forced ||= force;
    if (frame || !view) {
      return;
    }
    frame = view.requestAnimationFrame(() => {
      frame = 0;
      const rebuild = forced;
      forced = false;
      if (!rebuild && lastWidth === content.clientWidth && content.querySelector("[data-ribbon-group][data-open]")) {
        return;
      }
      observer?.disconnect();
      lastWidth = content.clientWidth;
      reflowRibbon(content);
      for (const scalable of content.querySelectorAll("[data-ribbon-scalable]")) {
        resize?.observe(scalable);
      }
      if (options.launchers) {
        syncLaunchers(content, options.launchers);
      }
      observer?.observe(content, { childList: true, subtree: true });
      if (verifications < 2 && content.scrollWidth - content.clientWidth > 1) {
        verifications += 1;
        schedule(true);
      } else if (content.scrollWidth - content.clientWidth <= 1) {
        verifications = 0;
      }
    });
  };
  let verifications = 0;
  const touchesGroup = (record) => [...record.addedNodes, ...record.removedNodes].some(
    (node) => node instanceof Element && (node.matches("[data-ribbon-group]") || node.querySelector("[data-ribbon-group]") !== null)
  );
  const observer = typeof MutationObserver === "undefined" ? void 0 : new MutationObserver((records) => schedule(records.some(touchesGroup)));
  const resize = typeof ResizeObserver === "undefined" ? void 0 : new ResizeObserver(() => schedule());
  observer?.observe(content, { childList: true, subtree: true });
  resize?.observe(content);
  const onWindowResize = () => schedule();
  view?.addEventListener("resize", onWindowResize);
  const toggleGroup = (group, face) => {
    if (!face || !content.contains(group) || !group.hasAttribute("data-collapsed")) {
      return;
    }
    const open = !group.hasAttribute("data-open");
    closeAll(content);
    if (open) {
      group.setAttribute("data-open", "");
      placeCollapsedGroup(group, face);
      face.setAttribute("aria-expanded", "true");
    }
  };
  const toggle = (event) => {
    const face = event.target?.closest?.(FACE_SELECTOR) ?? null;
    const group = face?.closest("[data-ribbon-group]");
    if (face && group) {
      toggleGroup(group, face);
    }
  };
  const toggleShared = (event) => {
    const group = event.target?.closest?.("[data-ribbon-group]");
    if (group) {
      toggleGroup(group, group.shadowRoot?.querySelector(".face") ?? null);
    }
  };
  const outside = (event) => {
    const open = content.querySelector("[data-ribbon-group][data-open]");
    if (open && !event.composedPath().includes(open)) {
      closeAll(content);
    }
  };
  const escape = (event) => {
    const open = content.querySelector("[data-ribbon-group][data-open]");
    if (event.key === "Escape" && open) {
      event.stopPropagation();
      closeAll(content);
      (open.shadowRoot?.querySelector(".face") ?? open.querySelector(FACE_SELECTOR))?.focus();
    }
  };
  const afterCommand = (event) => {
    const open = content.querySelector("[data-ribbon-group][data-open]");
    const path = event.composedPath();
    const button = path.find(
      (node) => node instanceof HTMLButtonElement
    );
    if (open && path.includes(open) && button && !button.matches(`${FACE_SELECTOR}, .face, [aria-haspopup], [aria-expanded]`)) {
      const face = open.shadowRoot?.querySelector(".face") ?? open.querySelector(FACE_SELECTOR);
      face?.focus();
      closeAll(content);
    }
  };
  content.addEventListener("click", toggle);
  content.addEventListener("ribbon-collapse-toggle", toggleShared);
  content.addEventListener("click", afterCommand, true);
  content.addEventListener("keydown", escape);
  doc.addEventListener("pointerdown", outside, true);
  const stopLaunchers = options.launchers ? listenForLaunchers(content, options.launchers) : void 0;
  schedule(true);
  return () => {
    stopLaunchers?.();
    observer?.disconnect();
    resize?.disconnect();
    view?.removeEventListener("resize", onWindowResize);
    view?.cancelAnimationFrame(frame);
    content.removeEventListener("click", toggle);
    content.removeEventListener("ribbon-collapse-toggle", toggleShared);
    content.removeEventListener("click", afterCommand, true);
    content.removeEventListener("keydown", escape);
    doc.removeEventListener("pointerdown", outside, true);
    closeAll(content);
    for (const collapsed of content.querySelectorAll("[data-ribbon-group][data-collapsed]")) {
      collapsed.removeAttribute("data-collapsed");
    }
    for (const scalable of content.querySelectorAll("[data-ribbon-scalable]")) {
      setScale(scalable, "large");
    }
  };
}

// src/pptx/web-components/context-menu-model.ts
var CONTEXT_MENU_EDITOR_LAYER = 9e3;
var CONTEXT_MENU_PRESENTATION_LAYER = 2147483001;

// src/pptx/web-components/context-menu-items.ts
function contextMenuViewItems(entries, t, isAvailable = () => true) {
  return entries.map((entry) => ({
    id: entry.id,
    label: entry.label ?? t(entry.labelKey),
    separatorBefore: entry.separatorBefore,
    danger: entry.danger,
    disabled: entry.disabled === true || !isAvailable(entry.id),
    checked: entry.checked
  }));
}
function slidePaneViewItems(entries, t, selectedCount) {
  return entries.map((entry) => ({
    id: entry.id,
    label: entry.countLabelKey ? t(entry.labelKey, { count: selectedCount }) : t(entry.labelKey),
    separatorBefore: entry.separatorBefore,
    danger: entry.id === "delete",
    disabled: entry.disabled === true
  }));
}
function presentationViewItems(sections, t) {
  return sections.flatMap(
    (section, sectionIndex) => section.items.map((item, itemIndex) => ({
      id: item.id,
      label: t(item.labelKey),
      separatorBefore: itemIndex === 0 && sectionIndex > 0,
      heading: itemIndex === 0 && section.headingKey ? t(section.headingKey) : void 0
    }))
  );
}

// src/pptx/web-components/index.ts
var controls = [
  ["pptx-ui-search", chunkYKJD2CKV_cjs.definePptxSearchField],
  ["pptx-ui-open-places", chunkYKJD2CKV_cjs.definePptxOpenPlaces],
  ["pptx-ui-connected-services", chunkYKJD2CKV_cjs.definePptxConnectedServices],
  ["pptx-ui-color-grid", chunkYKJD2CKV_cjs.definePptxColorGrid],
  ["pptx-ui-chart-data-sheet", chunkYKJD2CKV_cjs.definePptxChartDataSheet],
  ["pptx-ui-smartart-text-pane", definePptxSmartArtTextPane],
  ["pptx-ui-checkbox", chunkYKJD2CKV_cjs.definePptxCheckbox],
  ["pptx-ui-radio", chunkYKJD2CKV_cjs.definePptxRadio],
  ["pptx-ui-switch", chunkYKJD2CKV_cjs.definePptxSwitch],
  ["pptx-ui-select", chunkYKJD2CKV_cjs.definePptxSelect],
  ["pptx-ui-slide-show-options", definePptxSlideShowOptions],
  ["pptx-ui-compat-toasts", chunkYKJD2CKV_cjs.definePptxCompatToasts],
  ["pptx-ui-dialog-footer", chunkYKJD2CKV_cjs.definePptxDialogFooter],
  ["pptx-ui-mobile-bar", definePptxMobileBar],
  ["pptx-ui-mobile-insert", definePptxMobileInsert],
  ["pptx-ui-mobile-toolbar", definePptxMobileToolbar],
  ["pptx-ui-paste-options", chunkYKJD2CKV_cjs.definePptxPasteOptions],
  ["pptx-ui-present-toolbar", definePptxPresentToolbar],
  ["pptx-ui-presenter-console", definePptxPresenterConsole],
  ["pptx-ui-read-only-banner", chunkYKJD2CKV_cjs.definePptxReadOnlyBanner],
  ["pptx-ui-external-content-bar", chunkYKJD2CKV_cjs.definePptxExternalContentBar],
  ["pptx-ui-export-progress", chunkYKJD2CKV_cjs.definePptxExportProgress],
  ["pptx-ui-ribbon-command", chunkYKJD2CKV_cjs.definePptxRibbonCommand],
  ["pptx-ui-ribbon-animations", definePptxRibbonAnimations],
  ["pptx-ui-animation-effect-rows", definePptxAnimationEffectRows],
  ["pptx-ui-ribbon-draw", definePptxRibbonDraw],
  ["pptx-ui-ribbon-insert", definePptxRibbonInsert],
  ["pptx-ui-zoom-cover", definePptxZoomCover],
  ["pptx-ui-cameo-preview", definePptxCameoPreview],
  ["pptx-ui-ribbon-home-clipboard", definePptxRibbonHomeClipboard],
  ["pptx-ui-ribbon-home-font", definePptxRibbonHomeFont],
  ["pptx-ui-ribbon-home-paragraph", definePptxRibbonHomeParagraph],
  ["pptx-ui-ribbon-home-editing", definePptxRibbonHomeEditing],
  ["pptx-ui-ribbon-home-add-ins", definePptxRibbonHomeAddIns],
  ["pptx-ui-ribbon-home-slides", definePptxRibbonHomeSlides],
  ["pptx-ui-ribbon-home-drawing", definePptxRibbonHomeDrawing],
  ["pptx-ui-ribbon-home-arrange-align", definePptxRibbonHomeArrangeAlign],
  ["pptx-ui-ribbon-home-arrange-flip", definePptxRibbonHomeArrangeFlip],
  ["pptx-ui-ribbon-home-arrange-order", definePptxRibbonHomeArrangeOrder],
  ["pptx-ui-ribbon-home-arrange-edit", definePptxRibbonHomeArrangeEdit],
  ["pptx-ui-ribbon-home-font-picker", definePptxRibbonHomeFontPicker],
  ["pptx-ui-ribbon-home-arrange-painter", definePptxRibbonHomeArrangePainter],
  ["pptx-ui-ribbon-home-arrange-shape", definePptxRibbonHomeArrangeShape],
  ["pptx-ui-ribbon-home-picture-size", definePptxRibbonHomePictureSize],
  ["pptx-ui-picture-ribbon", definePptxPictureRibbon],
  ["pptx-ui-contextual-ribbon", definePptxContextualRibbon],
  ["pptx-ui-ribbon-home-chart-selection", definePptxRibbonHomeChartSelection],
  ["pptx-ui-ribbon-view", definePptxRibbonView],
  ["pptx-ui-ribbon-transitions", definePptxRibbonTransitions],
  ["pptx-ui-ribbon-group", chunkYKJD2CKV_cjs.definePptxRibbonGroup],
  ["pptx-ui-ribbon-section", definePptxRibbonSection],
  ["pptx-ui-ribbon-add-in", definePptxRibbonAddIn],
  ["pptx-ui-ribbon-gallery", definePptxRibbonGallery],
  ["pptx-ui-ribbon-toggle", chunkYKJD2CKV_cjs.definePptxRibbonToggle],
  ["pptx-ui-status-bar", definePptxStatusBar],
  ["pptx-ui-ribbon-actions", definePptxRibbonActions],
  ["pptx-ui-ribbon-tabs", definePptxRibbonTabs],
  ["pptx-ui-notes-toolbar", definePptxNotesToolbar],
  ["pptx-ui-context-menu", chunkYKJD2CKV_cjs.definePptxContextMenu],
  ["pptx-ui-subtitle-settings", definePptxSubtitleSettings],
  ["pptx-ui-theme-editor", definePptxThemeEditor],
  ["pptx-ui-chart-format-pane", definePptxChartFormatPane],
  ["pptx-ui-format-section", definePptxFormatSection],
  ["pptx-ui-title-bar", definePptxTitleBar],
  ["pptx-ui-slide-clipboard", definePptxSlideClipboard],
  ["pptx-ui-options-dialog", definePptxOptionsDialog],
  ["pptx-ui-insert-chart-dialog", chunkYKJD2CKV_cjs.definePptxInsertChartDialog],
  ["pptx-ui-pdf-export-dialog", definePptxPdfExportDialog],
  ["pptx-ui-insert-smartart-dialog", definePptxInsertSmartArtDialog]
];
function registerPptxWebControls() {
  if (typeof window === "undefined" || !window.customElements) {
    return;
  }
  const registry = window.customElements;
  assertWebControlContract(
    registry,
    controls.map(([name]) => name)
  );
  chunkYEHR47HA_cjs.installOfficeUiTheme(document);
  if (!document.getElementById("pptx-ui-control-hosts")) {
    const style = document.createElement("style");
    style.id = "pptx-ui-control-hosts";
    style.textContent = chunkYEHR47HA_cjs.withOfficeThemeCss(
      HOST_STYLES + chunkYKJD2CKV_cjs.OFFICE_TOKEN_BRIDGE,
      controls.map(([name]) => name).join(",")
    );
    document.head.append(style);
  }
  for (const [name, define] of controls) {
    if (!registry.get(name)) {
      define(registry);
      markWebControlContract(registry.get(name));
    }
  }
}

// src/pptx/loader/progressive-slide-preview.ts
var PREVIEW_THUMBNAIL_COUNT = 6;
var SLICE_MS = 8;
function createProgressiveSlidePreview(options) {
  const pendingThumbnails = [];
  let preview;
  let sliceStart = 0;
  function checkCurrent() {
    if (!options.isCurrent()) {
      throw new DOMException("Presentation load superseded", "AbortError");
    }
  }
  async function yieldIfNeeded(view) {
    if (view.performance.now() - sliceStart >= SLICE_MS) {
      await idleTurn(view);
      checkCurrent();
      sliceStart = view.performance.now();
    }
  }
  return {
    async show(handler, progress) {
      checkCurrent();
      const { index, total } = progress;
      if (total < 2) {
        return;
      }
      if (!preview && index < chunkYKJD2CKV_cjs.resolveInitialSlideIndex(options.initialSlide, total)) {
        if (index < PREVIEW_THUMBNAIL_COUNT) {
          pendingThumbnails.push(progress);
        }
        return;
      }
      const host2 = options.getRoot()?.querySelector("[data-pptx-load-preview-host]");
      const view = host2?.ownerDocument.defaultView;
      if (!host2 || !view) {
        return;
      }
      if (!preview) {
        const { makePreview } = await import('./progressive-slide-preview-view-TAR2HVTN.cjs');
        checkCurrent();
        preview = makePreview(host2, options.translate, progress);
        await preview.addSlide(handler, progress, checkCurrent, async () => {
          await afterPaint(view);
          checkCurrent();
          sliceStart = view.performance.now();
        });
        for (const thumbnail of pendingThumbnails) {
          await yieldIfNeeded(view);
          await preview.addSlide(handler, thumbnail, checkCurrent);
        }
        pendingThumbnails.length = 0;
      } else {
        await preview.addSlide(handler, progress, checkCurrent);
      }
      if (index + 1 < total) {
        await yieldIfNeeded(view);
      }
      checkCurrent();
    },
    dispose() {
      pendingThumbnails.length = 0;
      preview?.dispose();
    }
  };
}
function afterPaint(view) {
  return new Promise((resolve) => {
    const timeout = view.setTimeout(() => {
      view.cancelAnimationFrame(frame);
      resolve();
    }, 100);
    let frame = view.requestAnimationFrame(() => {
      frame = view.requestAnimationFrame(() => {
        view.clearTimeout(timeout);
        resolve();
      });
    });
  });
}
function idleTurn(view) {
  return new Promise((resolve) => {
    if (typeof view.requestIdleCallback === "function") {
      view.requestIdleCallback(() => resolve(), { timeout: 32 });
    } else {
      view.setTimeout(resolve, 0);
    }
  });
}

// src/pptx/three-view/view-spec.ts
function isChart3DViewEnabled(flags, chartType) {
  if (!flags || !chartType) {
    return false;
  }
  switch (chartType) {
    case "bar3D":
      return Boolean(flags.barChart3D);
    case "line3D":
      return Boolean(flags.lineChart3D);
    case "area3D":
      return Boolean(flags.areaChart3D);
    case "pie3D":
      return Boolean(flags.pieChart3D);
    case "surface":
      return Boolean(flags.surfaceChart3D);
    default:
      return false;
  }
}
var smartArtSpecs = /* @__PURE__ */ new WeakMap();
var lastByIdSmartArt = /* @__PURE__ */ new Map();
var POSITION_KEYS = /* @__PURE__ */ new Set(["x", "y"]);
function differsOnlyInPosition(a, b) {
  const ra = a;
  const rb = b;
  const keys = /* @__PURE__ */ new Set([...Object.keys(ra), ...Object.keys(rb)]);
  for (const key of keys) {
    if (!POSITION_KEYS.has(key) && ra[key] !== rb[key]) {
      return false;
    }
  }
  return true;
}
function memoised(element, byObject, byId, build) {
  if (byObject.has(element)) {
    return byObject.get(element) ?? null;
  }
  const last = byId.get(element.id);
  const view = last && differsOnlyInPosition(last.element, element) ? last.view : build();
  byObject.set(element, view);
  byId.set(element.id, { element, view });
  return view;
}
function smartArtThreeViewSpec(element) {
  return memoised(element, smartArtSpecs, lastByIdSmartArt, () => {
    const spec3 = chunkYKJD2CKV_cjs.buildSmartArt3DSpecForElement(element);
    return spec3 ? { kind: "smartart", spec: spec3 } : null;
  });
}
function resolveSmartArtThreeViewSpec(element, smartArt3D) {
  if (!smartArt3D || element.type !== "smartArt") {
    return null;
  }
  return smartArtThreeViewSpec(element);
}

// src/pptx/three-view/view-spec-chart.ts
var chartSpecs = /* @__PURE__ */ new WeakMap();
var lastByIdChart = /* @__PURE__ */ new Map();
function chartThreeViewSpec(element) {
  return memoised(element, chartSpecs, lastByIdChart, () => {
    const spec3 = chunkYKJD2CKV_cjs.buildChart3DSpecForElement(element);
    return spec3 ? { kind: "chart", spec: spec3 } : null;
  });
}
function resolveChartThreeViewSpec(element, flags) {
  if (element.type !== "chart" || !isChart3DViewEnabled(flags, element.chartData?.chartType)) {
    return null;
  }
  return chartThreeViewSpec(element);
}

// src/pptx/three-view/chart-events.ts
var THREE_VIEW_EVENTS = {
  state: "pptx-three-state",
  select: "pptx-three-select",
  drag: "pptx-three-drag"
};
function applyChart3DSelect(bridge, part) {
  if (!bridge.canSelect) {
    return;
  }
  if (part) {
    bridge.setSelection({ elementId: bridge.elementId, part });
  } else if (bridge.selectedElementId === bridge.elementId) {
    bridge.setSelection(null);
  }
}
function applyChart3DDrag(bridge, detail) {
  if (!bridge.canSelect) {
    return;
  }
  if (detail.phase === "move") {
    bridge.setDragValue?.(detail.value);
    return;
  }
  bridge.setDragValue?.(null);
  const { part, value } = detail;
  if (!bridge.commitChartData || !bridge.chartData || part.pointIndex === void 0) {
    return;
  }
  bridge.commitChartData(
    chunkPUUOGGFU_cjs.withChartPointValue(bridge.chartData, part.seriesIndex, part.pointIndex, value)
  );
}
function detailOf(event) {
  const detail = event.detail;
  return detail && typeof detail === "object" ? detail : null;
}
function handleThreeViewChartEvent(event, bridge) {
  if (event.type === THREE_VIEW_EVENTS.select) {
    const detail = detailOf(event);
    applyChart3DSelect(bridge, detail?.part ?? null);
    return true;
  }
  if (event.type === THREE_VIEW_EVENTS.drag) {
    const detail = detailOf(event);
    if (detail) {
      applyChart3DDrag(bridge, detail);
    }
    return true;
  }
  return false;
}
function threeViewStateOf(event) {
  if (event.type !== THREE_VIEW_EVENTS.state) {
    return null;
  }
  return detailOf(event)?.state ?? null;
}

// src/pptx/export/clipboard-image.ts
function canCopyImageToClipboard() {
  return typeof ClipboardItem !== "undefined" && typeof navigator !== "undefined" && typeof navigator.clipboard?.write === "function";
}
async function copyPngToClipboard(png) {
  if (!canCopyImageToClipboard()) {
    throw new Error("Image clipboard is unavailable");
  }
  let item;
  try {
    item = new ClipboardItem({ "image/png": png });
  } catch {
  }
  await navigator.clipboard.write([item ?? new ClipboardItem({ "image/png": await png })]);
}
function presentationSaveMimeType(format) {
  return embedding.documentMimeType(`presentation.${format}`);
}
function presentationSavedFormat(bytes, requested) {
  return chunkYKJD2CKV_cjs.presentationOutputFormats.get(bytes) ?? requested;
}
async function deliverSavedPresentation(input) {
  return (await deliverPresentationResult(input)).fileName;
}
async function deliverPresentationResult(input) {
  const { storage, bytes } = input;
  const format = presentationSavedFormat(bytes, input.format);
  let fileName = format === input.format ? input.fileName : chunkYKJD2CKV_cjs.savedPresentationFileName(input.fileName, format);
  const keepOriginal = chunkYKJD2CKV_cjs.presentationCopies.has(bytes);
  const source = input.sourceName?.split(/[\\/]/).pop() ?? "";
  if (keepOriginal && (!source || fileName.toLowerCase() === source.toLowerCase()))
    fileName = fileName.replace(/(\.[^./\\]+)$/, "-copy$1");
  const mimeType = presentationSaveMimeType(format);
  if (storage) {
    const reason = keepOriginal ? "saveAs" : embedding.documentSaveReason(source, fileName, input.reason);
    return embedding.saveToStorageResult(storage, bytes, {
      ...embedding.documentSaveMeta(fileName, reason, mimeType),
      ...keepOriginal ? { keepOriginal: true } : {}
    });
  }
  if (input.download) input.download(fileName, format);
  else downloadBlob(new Blob([bytes], { type: mimeType }), fileName);
  return { fileName, keepOriginal };
}
var SAVE_FAILED_TOAST_CODE = "SAVE_FAILED";
var SAVE_FAILED_TOAST = {
  id: "save-failed",
  code: SAVE_FAILED_TOAST_CODE,
  severity: "warning",
  messageKey: "pptx.autosave.saveFailed"
};
function saveFailureMessage(error) {
  const detail = error instanceof Error ? error.message : String(error);
  return detail ? `Save failed: ${detail}` : "Save failed";
}
function withSaveFailureToast(toasts) {
  return [SAVE_FAILED_TOAST, ...toasts.filter((toast) => toast.id !== SAVE_FAILED_TOAST.id)];
}
function savedPresentationRevision(sources) {
  return chunkYKJD2CKV_cjs.autosaveSnapshotMark("", sources);
}
function isCleanAfterSave(revision, sources) {
  return !chunkYKJD2CKV_cjs.autosaveSourcesChanged(revision, sources);
}
function deckJsonFileName(sourceName) {
  return sanitizeDownloadFilename(`${chunkYKJD2CKV_cjs.presentationBaseName(sourceName)}.json`);
}
function buildDeckJson(data) {
  return pptx.serializePptxToJson(data, { generator: "pptx-viewer", pretty: true });
}
function exportDeckJson(data, sourceName) {
  const fileName = deckJsonFileName(sourceName);
  const json = buildDeckJson(data);
  downloadBlob(new Blob([json], { type: pptx.PPTX_JSON_MIME_TYPE }), fileName);
  return fileName;
}

// src/pptx/export/canvas-jpeg.ts
function canvasToJpegData(canvas, quality = 0.92) {
  const dataUrl = canvas.toDataURL("image/jpeg", quality);
  const base64 = dataUrl.split(",")[1] ?? "";
  const raw = atob(base64);
  const bytes = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) {
    bytes[i] = raw.charCodeAt(i);
  }
  return { bytes, w: canvas.width, h: canvas.height };
}

// src/pptx/export/gif-encoder.ts
function planGifFrames(opts) {
  const { totalSlides, slideDurationMs = 2e3, slideTimingsMs } = opts;
  const plans = [];
  for (let i = 0; i < totalSlides; i++) {
    const ms = slideTimingsMs?.[i] ?? slideDurationMs;
    const delayCs = Math.max(1, Math.round(ms / 10));
    plans.push({ slideIndex: i, delayCs });
  }
  return plans;
}
function msToFrameDelayCs(ms) {
  return Math.max(1, Math.round(ms / 10));
}
var GIF_POST_CAPTURE_MAX_SIDE = 1920;
function clampGifDimensions(width, height, maxSide = GIF_POST_CAPTURE_MAX_SIDE) {
  if (width <= maxSide && height <= maxSide) {
    return { width, height };
  }
  const ratio = Math.min(maxSide / width, maxSide / height);
  return {
    width: Math.floor(width * ratio),
    height: Math.floor(height * ratio)
  };
}
function encodeGif(frames, delay = {}) {
  if (frames.length === 0) {
    throw new Error("[gif-encoder] encodeGif: frames array must not be empty");
  }
  const opts = typeof delay === "number" ? { delayCs: delay } : delay;
  const { delayCs = 200, loopCount = 0 } = opts;
  const width = frames[0].width;
  const height = frames[0].height;
  const out = [];
  writeStr(out, "GIF89a");
  writeU16(out, width);
  writeU16(out, height);
  out.push(112);
  out.push(0);
  out.push(0);
  out.push(33, 255, 11);
  writeStr(out, "NETSCAPE2.0");
  out.push(3, 1);
  writeU16(out, loopCount);
  out.push(0);
  for (const frame of frames) {
    const { palette, indexed } = quantizeFrame(frame.imageData);
    out.push(33, 249, 4);
    out.push(0);
    writeU16(out, frame.delayCs ?? delayCs);
    out.push(0);
    out.push(0);
    out.push(44);
    writeU16(out, 0);
    writeU16(out, 0);
    writeU16(out, width);
    writeU16(out, height);
    out.push(135);
    for (let i = 0; i < 256; i++) {
      out.push(palette[i * 3] ?? 0);
      out.push(palette[i * 3 + 1] ?? 0);
      out.push(palette[i * 3 + 2] ?? 0);
    }
    const minCodeSize = 8;
    out.push(minCodeSize);
    const lzwData = lzwEncode(indexed, minCodeSize);
    let offset = 0;
    while (offset < lzwData.length) {
      const chunkSize = Math.min(255, lzwData.length - offset);
      out.push(chunkSize);
      for (let j = 0; j < chunkSize; j++) {
        out.push(lzwData[offset + j]);
      }
      offset += chunkSize;
    }
    out.push(0);
  }
  out.push(59);
  return new Uint8Array(out);
}
function writeU16(out, value) {
  out.push(value & 255);
  out.push(value >> 8 & 255);
}
function writeStr(out, str) {
  for (let i = 0; i < str.length; i++) {
    out.push(str.charCodeAt(i));
  }
}
function quantizeFrame(imageData) {
  const pixels = imageData.data;
  const numPixels = imageData.width * imageData.height;
  const sampleStep = Math.max(1, Math.floor(numPixels / 1e4));
  const samples = [];
  for (let i = 0; i < numPixels; i += sampleStep) {
    const off = i * 4;
    samples.push([pixels[off], pixels[off + 1], pixels[off + 2]]);
  }
  const buckets = medianCut(samples, 8);
  const palette = new Uint8Array(768);
  const centroids = [];
  for (let b = 0; b < 256; b++) {
    if (b < buckets.length && buckets[b].length > 0) {
      let rSum = 0, gSum = 0, bSum = 0;
      for (const [r, g, bl] of buckets[b]) {
        rSum += r;
        gSum += g;
        bSum += bl;
      }
      const len = buckets[b].length;
      const cr = Math.round(rSum / len);
      const cg = Math.round(gSum / len);
      const cb = Math.round(bSum / len);
      palette[b * 3] = cr;
      palette[b * 3 + 1] = cg;
      palette[b * 3 + 2] = cb;
      centroids.push([cr, cg, cb]);
    } else {
      centroids.push([0, 0, 0]);
    }
  }
  const indexed = new Uint8Array(numPixels);
  for (let i = 0; i < numPixels; i++) {
    const off = i * 4;
    indexed[i] = findNearest(centroids, pixels[off], pixels[off + 1], pixels[off + 2]);
  }
  return { palette, indexed };
}
function medianCut(samples, depth) {
  if (depth === 0 || samples.length <= 1) {
    return [samples];
  }
  let rMin = 255, rMax = 0, gMin = 255, gMax = 0, bMin = 255, bMax = 0;
  for (const [r, g, b] of samples) {
    if (r < rMin) {
      rMin = r;
    }
    if (r > rMax) {
      rMax = r;
    }
    if (g < gMin) {
      gMin = g;
    }
    if (g > gMax) {
      gMax = g;
    }
    if (b < bMin) {
      bMin = b;
    }
    if (b > bMax) {
      bMax = b;
    }
  }
  const rRange = rMax - rMin;
  const gRange = gMax - gMin;
  const bRange = bMax - bMin;
  let channel = 0;
  if (gRange >= rRange && gRange >= bRange) {
    channel = 1;
  } else if (bRange >= rRange && bRange >= gRange) {
    channel = 2;
  }
  samples.sort((a, b) => a[channel] - b[channel]);
  const mid = Math.floor(samples.length / 2);
  return [
    ...medianCut(samples.slice(0, mid), depth - 1),
    ...medianCut(samples.slice(mid), depth - 1)
  ];
}
function findNearest(centroids, r, g, b) {
  let bestIdx = 0;
  let bestDist = Infinity;
  for (let i = 0; i < centroids.length; i++) {
    const [cr, cg, cb] = centroids[i];
    const dist = (r - cr) ** 2 + (g - cg) ** 2 + (b - cb) ** 2;
    if (dist < bestDist) {
      bestDist = dist;
      bestIdx = i;
    }
  }
  return bestIdx;
}
function lzwEncode(indexed, minCodeSize) {
  const clearCode = 1 << minCodeSize;
  const eoiCode = clearCode + 1;
  const out = [];
  let codeSize = minCodeSize + 1;
  let nextCode = eoiCode + 1;
  const maxTableSize = 4096;
  const table = /* @__PURE__ */ new Map();
  const initTable = () => {
    table.clear();
    for (let i = 0; i < clearCode; i++) {
      table.set(String(i), i);
    }
    codeSize = minCodeSize + 1;
    nextCode = eoiCode + 1;
  };
  let bitBuf = 0;
  let bitCount = 0;
  const writeBits = (code, bits) => {
    bitBuf |= code << bitCount;
    bitCount += bits;
    while (bitCount >= 8) {
      out.push(bitBuf & 255);
      bitBuf >>= 8;
      bitCount -= 8;
    }
  };
  initTable();
  writeBits(clearCode, codeSize);
  let current = String(indexed[0]);
  for (let i = 1; i < indexed.length; i++) {
    const next = `${current},${String(indexed[i])}`;
    if (table.has(next)) {
      current = next;
    } else {
      const currentCode = table.get(current);
      if (currentCode !== void 0) {
        writeBits(currentCode, codeSize);
      }
      if (nextCode < maxTableSize) {
        table.set(next, nextCode++);
        if (nextCode > 1 << codeSize && codeSize < 12) {
          codeSize++;
        }
      } else {
        writeBits(clearCode, codeSize);
        initTable();
      }
      current = String(indexed[i]);
    }
  }
  const finalCode = table.get(current);
  if (finalCode !== void 0) {
    writeBits(finalCode, codeSize);
  }
  writeBits(eoiCode, codeSize);
  if (bitCount > 0) {
    out.push(bitBuf & 255);
  }
  return new Uint8Array(out);
}

// src/pptx/export/export-capture-decision.ts
var EXPORT_CAPTURE_BASE_SCALE = 2;
function resolveExportCaptureDecision(imageResolutionScale, format) {
  const scale = EXPORT_CAPTURE_BASE_SCALE * imageResolutionScale;
  if (format === "gif") {
    return { scale, postCaptureMaxSide: GIF_POST_CAPTURE_MAX_SIDE };
  }
  return { scale };
}

// src/pptx/export/notes-page-layout.ts
var SLIDE_AREA_FRACTION = 0.48;
var SECTION_GAP = 6;
var SLIDE_ASPECT_RATIO = 16 / 9;
function computeNotesPageLayout(pageIndex, slideIndex, page = chunkEW5DW5KR_cjs.A4_PORTRAIT) {
  const printableWidth = page.width - page.marginLeft - page.marginRight;
  const printableHeight = page.height - page.marginTop - page.marginBottom;
  const slideAreaHeight = printableHeight * SLIDE_AREA_FRACTION;
  let thumbWidth = printableWidth;
  let thumbHeight = thumbWidth / SLIDE_ASPECT_RATIO;
  if (thumbHeight > slideAreaHeight) {
    thumbHeight = slideAreaHeight;
    thumbWidth = thumbHeight * SLIDE_ASPECT_RATIO;
  }
  const thumbX = (printableWidth - thumbWidth) / 2;
  const thumbY = (slideAreaHeight - thumbHeight) / 2;
  const textAreaY = slideAreaHeight + SECTION_GAP;
  const textAreaHeight = printableHeight - textAreaY;
  return {
    pageIndex,
    slideIndex,
    slideArea: {
      x: thumbX,
      y: thumbY,
      width: thumbWidth,
      height: thumbHeight
    },
    textArea: {
      x: 0,
      y: textAreaY,
      width: printableWidth,
      height: Math.max(0, textAreaHeight)
    }
  };
}
function computeAllNotesPages(slideIndices) {
  return slideIndices.map((slideIndex, idx) => computeNotesPageLayout(idx, slideIndex));
}
function getNotesPrintableArea() {
  return {
    width: chunkEW5DW5KR_cjs.A4_PORTRAIT.width - chunkEW5DW5KR_cjs.A4_PORTRAIT.marginLeft - chunkEW5DW5KR_cjs.A4_PORTRAIT.marginRight,
    height: chunkEW5DW5KR_cjs.A4_PORTRAIT.height - chunkEW5DW5KR_cjs.A4_PORTRAIT.marginTop - chunkEW5DW5KR_cjs.A4_PORTRAIT.marginBottom
  };
}

// src/pptx/export/pdf-notes-layout.ts
var NOTES_PAGE_W = 612;
var NOTES_PAGE_H = 792;
var NOTES_MARGIN = 36;
var NOTES_SLIDE_FRACTION = 2 / 3;
var NOTES_GAP = 18;
var NOTES_FONT_SIZE = 11;
var NOTES_LINE_HEIGHT = 1.4;
var NOTES_BORDER_WIDTH = 0.5;
var NOTES_CONTINUATION_HEADER_SIZE = 9;
function calculateNotesPageLayout(slideWidth, slideHeight) {
  const contentWidth = NOTES_PAGE_W - 2 * NOTES_MARGIN;
  const contentHeight = NOTES_PAGE_H - 2 * NOTES_MARGIN;
  const slideAreaHeight = contentHeight * NOTES_SLIDE_FRACTION;
  const notesAreaHeight = contentHeight - slideAreaHeight - NOTES_GAP;
  const scale = Math.min(contentWidth / slideWidth, slideAreaHeight / slideHeight);
  const imageWidth = slideWidth * scale;
  const imageHeight = slideHeight * scale;
  const imageX = NOTES_MARGIN + (contentWidth - imageWidth) / 2;
  const slideAreaTop = NOTES_PAGE_H - NOTES_MARGIN;
  const imageY = slideAreaTop - imageHeight;
  const notesTextY = imageY - NOTES_GAP;
  const lineHeightPt = NOTES_FONT_SIZE * NOTES_LINE_HEIGHT;
  const maxNotesLines = Math.floor(notesAreaHeight / lineHeightPt);
  return {
    contentWidth,
    contentHeight,
    slideAreaHeight,
    notesAreaHeight,
    imageWidth,
    imageHeight,
    imageX,
    imageY,
    notesTextY,
    maxNotesLines
  };
}
function wrapNotesText(text, maxWidth, fontSize) {
  return chunkJUW2EXXO_cjs.wrapTextByEstimatedWidth(text, maxWidth, fontSize, { keepBlankLines: true });
}
function calculateContinuationPageMaxLines() {
  const contentHeight = NOTES_PAGE_H - 2 * NOTES_MARGIN;
  const headerReserve = NOTES_CONTINUATION_HEADER_SIZE + NOTES_GAP;
  const availableHeight = contentHeight - headerReserve;
  const lineHeightPt = NOTES_FONT_SIZE * NOTES_LINE_HEIGHT;
  return Math.floor(availableHeight / lineHeightPt);
}
function escapePdfText(text) {
  return text.replace(/\\/gu, "\\\\").replace(/\(/gu, "\\(").replace(/\)/gu, "\\)");
}
function buildNotesTextStream(lines, startY) {
  if (lines.length === 0) {
    return "";
  }
  let content = `BT /F1 ${NOTES_FONT_SIZE} Tf 0 0 0 rg `;
  content += `${NOTES_MARGIN} ${startY.toFixed(2)} Td `;
  for (let li = 0; li < lines.length; li++) {
    const line = lines[li];
    if (li === 0) {
      content += `(${escapePdfText(line)}) Tj `;
    } else {
      content += `0 ${(-15.399999999999999).toFixed(2)} Td (${escapePdfText(line)}) Tj `;
    }
  }
  content += "ET\n";
  return content;
}

// src/pptx/export/svg-print.ts
var XML_ESCAPE_MAP = {
  "&": "&amp;",
  "<": "&lt;",
  ">": "&gt;",
  '"': "&quot;",
  "'": "&apos;"
};
function escapeXml(text) {
  return text.replace(/[&<>"']/gu, (ch) => XML_ESCAPE_MAP[ch] || ch);
}
var SAFE_CSS_DECLARATION = /^[a-zA-Z0-9\s():;,.%-]*$/u;
function sanitizeCssDeclaration(value) {
  return SAFE_CSS_DECLARATION.test(value) ? value : "";
}
function sanitizeOrientation(value) {
  return value === "portrait" ? "portrait" : "landscape";
}
var UNSAFE_SVG_SUBSTRINGS = [
  "</section",
  "<script",
  "<foreignobject",
  "<iframe",
  "<embed",
  "<object",
  // eslint-disable-next-line no-script-url -- security deny-list entry: verifies the scheme is rejected, never executed.
  "javascript:"
];
var EVENT_HANDLER_ATTR_RE = /\son\w+\s*=/iu;
function isSafeSvgMarkup(svg) {
  const trimmed = svg.trim();
  if (!trimmed.toLowerCase().startsWith("<svg") || !trimmed.toLowerCase().endsWith("</svg>")) {
    return false;
  }
  const lower = trimmed.toLowerCase();
  if (UNSAFE_SVG_SUBSTRINGS.some((needle) => lower.includes(needle))) {
    return false;
  }
  return !EVENT_HANDLER_ATTR_RE.test(trimmed);
}
function sanitizePixelDimension(value) {
  const numeric = typeof value === "number" ? value : Number(value);
  return Number.isFinite(numeric) && numeric > 0 ? numeric : 1;
}
function sanitizeSlideSvg(svg, width, height) {
  if (!isSafeSvgMarkup(svg)) {
    return "";
  }
  const sanitized = chunk3CYWRMYZ_cjs.sanitizeMarkupOrEmpty(svg, { USE_PROFILES: { svg: true } }).trim();
  if (!sanitized || sanitized.toLowerCase().startsWith("<svg")) {
    return sanitized;
  }
  const safeWidth = sanitizePixelDimension(width);
  const safeHeight = sanitizePixelDimension(height);
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${safeWidth} ${safeHeight}" width="${safeWidth}" height="${safeHeight}">${sanitized}</svg>`;
}
function buildPrintStyleSheet(width, height, customCss) {
  const safeWidth = sanitizePixelDimension(width);
  const safeHeight = sanitizePixelDimension(height);
  return `
    * { box-sizing: border-box; margin: 0; padding: 0; }
    :host, :root {
      width: ${safeWidth}px;
      height: ${safeHeight}px;
      overflow: hidden;
    }
    img { display: block; max-width: 100%; }
    /* Force backgrounds to print */
    * {
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }
    /* Remove scrollbars */
    *::-webkit-scrollbar { display: none !important; }
    * { scrollbar-width: none !important; }
    /* Remove interactive-only elements */
    [data-export-ignore="true"] { display: none !important; }
    ${customCss || ""}
  `.trim();
}
function buildPrintDocument(svgs, width, height, options = {}) {
  const {
    title = "Print",
    orientation = "landscape",
    colorFilter = "",
    scaleToFit = true,
    fontFaceCss = ""
  } = options;
  const safeFontFaceCss = typeof fontFaceCss === "string" ? fontFaceCss.replace(/</gu, "\\3c ") : "";
  const safeOrientation = sanitizeOrientation(orientation);
  const safeColorFilter = sanitizeCssDeclaration(colorFilter);
  const safeWidth = sanitizePixelDimension(width);
  const safeHeight = sanitizePixelDimension(height);
  const svgSizeStyle = scaleToFit ? ".print-slide-page svg { max-width: 100%; max-height: 100%; width: auto; height: auto; }" : `.print-slide-page svg { max-width: none; max-height: none; width: ${safeWidth}px; height: ${safeHeight}px; }`;
  const slidePages = svgs.map((svg, i) => {
    const safeSvg = sanitizeSlideSvg(svg, safeWidth, safeHeight);
    return `<section class="print-slide-page" aria-label="Slide ${i + 1}">
  ${safeSvg}
</section>`;
  }).join("\n");
  return `<!doctype html>
<html>
<head>
  <meta charset="utf-8" />
  <title>${escapeXml(title)}</title>
  <style>
    :root { color-scheme: light; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      background: #fff;
      ${safeColorFilter}
    }
    .print-slide-page {
      page-break-after: always;
      display: flex;
      align-items: center;
      justify-content: center;
      width: 100vw;
      height: 100vh;
      padding: 5mm;
    }
    .print-slide-page:last-child {
      page-break-after: auto;
    }
    ${svgSizeStyle}
    ${safeFontFaceCss}
    @page {
      size: ${safeOrientation};
      margin: 5mm;
    }
    @media print {
      body {
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
    }
    @media screen {
      body {
        background: #e5e7eb;
        display: flex;
        flex-direction: column;
        align-items: center;
        gap: 16px;
        padding: 16px;
      }
      .print-slide-page {
        background: #fff;
        box-shadow: 0 2px 8px rgba(0,0,0,0.15);
        border-radius: 4px;
        page-break-after: auto;
        width: ${safeOrientation === "landscape" ? "297mm" : "210mm"};
        height: ${safeOrientation === "landscape" ? "210mm" : "297mm"};
      }
    }
  </style>
</head>
<body>
  ${slidePages}
</body>
</html>`;
}
function svgToDataUrl(svg) {
  const encoded = encodeURIComponent(svg);
  return `data:image/svg+xml;charset=utf-8,${encoded}`;
}

// src/pptx/export/pdf-slides.ts
var PDF_SLIDES_PAGE_WIDTH_PT = 842;
var PDF_SLIDES_PAGE_HEIGHT_PT = 595;
function buildSlidesPdfBytes(images) {
  const PAGE_W = PDF_SLIDES_PAGE_WIDTH_PT;
  const PAGE_H = PDF_SLIDES_PAGE_HEIGHT_PT;
  const offsets = [];
  let pos = 0;
  const objCount = 2 + images.length * 3;
  const pageObjIds = [];
  const segments = [];
  const emitStr = (s) => {
    segments.push(s);
    pos += s.length;
  };
  const emitBin = (b) => {
    segments.push(b);
    pos += b.length;
  };
  const markObj = () => {
    offsets.push(pos);
  };
  emitStr("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
  markObj();
  emitStr("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
  for (let i = 0; i < images.length; i++) {
    const img = images[i];
    const imgObjId = 3 + i * 3;
    const pageObjId = 3 + i * 3 + 1;
    const contObjId = 3 + i * 3 + 2;
    pageObjIds.push(pageObjId);
    const scale = Math.min(PAGE_W / img.w, PAGE_H / img.h);
    const dw = img.w * scale;
    const dh = img.h * scale;
    const dx = (PAGE_W - dw) / 2;
    const dy = (PAGE_H - dh) / 2;
    markObj();
    const imgHeader = `${imgObjId} 0 obj
<< /Type /XObject /Subtype /Image /Width ${img.w} /Height ${img.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${img.bytes.length} >>
stream
`;
    emitStr(imgHeader);
    emitBin(img.bytes);
    emitStr("\nendstream\nendobj\n");
    markObj();
    emitStr(
      `${pageObjId} 0 obj
<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] /Contents ${contObjId} 0 R /Resources << /XObject << /Img${i} ${imgObjId} 0 R >> >> >>
endobj
`
    );
    const contentStream = `q ${dw.toFixed(2)} 0 0 ${dh.toFixed(2)} ${dx.toFixed(2)} ${dy.toFixed(2)} cm /Img${i} Do Q`;
    markObj();
    emitStr(
      `${contObjId} 0 obj
<< /Length ${contentStream.length} >>
stream
${contentStream}
endstream
endobj
`
    );
  }
  const pagesKids = pageObjIds.map((id) => `${id} 0 R`).join(" ");
  offsets.splice(1, 0, pos);
  emitStr(`2 0 obj
<< /Type /Pages /Kids [${pagesKids}] /Count ${images.length} >>
endobj
`);
  const xrefPos = pos;
  const totalObjs = objCount + 1;
  emitStr(`xref
0 ${totalObjs}
`);
  emitStr("0000000000 65535 f \n");
  for (let i = 0; i < objCount; i++) {
    const off = offsets[i] ?? 0;
    emitStr(`${String(off).padStart(10, "0")} 00000 n 
`);
  }
  emitStr(`trailer
<< /Size ${totalObjs} /Root 1 0 R >>
startxref
${xrefPos}
%%EOF
`);
  return mergeSegments(segments);
}
function buildTiledSlidesPdfBytes(pages) {
  const PAGE_W = PDF_SLIDES_PAGE_WIDTH_PT;
  const PAGE_H = PDF_SLIDES_PAGE_HEIGHT_PT;
  const offsets = [];
  let pos = 0;
  const segments = [];
  const emitStr = (s) => {
    segments.push(s);
    pos += s.length;
  };
  const emitBin = (b) => {
    segments.push(b);
    pos += b.length;
  };
  const markObj = () => {
    offsets.push(pos);
  };
  emitStr("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
  markObj();
  emitStr("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
  let nextObjId = 3;
  const pageObjIds = [];
  for (const pageImages of pages) {
    const imgObjIds = [];
    for (let i = 0; i < pageImages.length; i++) {
      imgObjIds.push(nextObjId);
      nextObjId++;
    }
    const pageObjId = nextObjId++;
    const contObjId = nextObjId++;
    pageObjIds.push(pageObjId);
    for (let idx = 0; idx < pageImages.length; idx++) {
      markObj();
      const { image } = pageImages[idx];
      emitStr(
        `${imgObjIds[idx]} 0 obj
<< /Type /XObject /Subtype /Image /Width ${image.w} /Height ${image.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${image.bytes.length} >>
stream
`
      );
      emitBin(image.bytes);
      emitStr("\nendstream\nendobj\n");
    }
    markObj();
    const xobjectDict = pageImages.map((_, idx) => `/Img${idx} ${imgObjIds[idx]} 0 R`).join(" ");
    emitStr(
      `${pageObjId} 0 obj
<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] /Contents ${contObjId} 0 R /Resources << /XObject << ${xobjectDict} >> >> >>
endobj
`
    );
    const contentStream = pageImages.map((entry, idx) => {
      const { x, y, width, height } = entry.placement;
      const rawY = PAGE_H - y - height;
      return `q ${width.toFixed(2)} 0 0 ${height.toFixed(2)} ${x.toFixed(2)} ${rawY.toFixed(2)} cm /Img${idx} Do Q`;
    }).join(" ");
    markObj();
    emitStr(
      `${contObjId} 0 obj
<< /Length ${contentStream.length} >>
stream
${contentStream}
endstream
endobj
`
    );
  }
  const pagesKids = pageObjIds.map((id) => `${id} 0 R`).join(" ");
  offsets.splice(1, 0, pos);
  emitStr(`2 0 obj
<< /Type /Pages /Kids [${pagesKids}] /Count ${pages.length} >>
endobj
`);
  const objCount = nextObjId - 1;
  const xrefPos = pos;
  const totalObjs = objCount + 1;
  emitStr(`xref
0 ${totalObjs}
`);
  emitStr("0000000000 65535 f \n");
  for (let i = 0; i < objCount; i++) {
    const off = offsets[i] ?? 0;
    emitStr(`${String(off).padStart(10, "0")} 00000 n 
`);
  }
  emitStr(`trailer
<< /Size ${totalObjs} /Root 1 0 R >>
startxref
${xrefPos}
%%EOF
`);
  return mergeSegments(segments);
}
function mergeSegments(segments) {
  const encoder = new TextEncoder();
  let totalLen = 0;
  const encoded = segments.map((s) => {
    if (typeof s === "string") {
      const b = encoder.encode(s);
      totalLen += b.length;
      return b;
    }
    totalLen += s.length;
    return s;
  });
  const result = new Uint8Array(new ArrayBuffer(totalLen));
  let offset = 0;
  for (const chunk of encoded) {
    result.set(chunk, offset);
    offset += chunk.length;
  }
  return result;
}

// src/pptx/export/pdf-vector-export-entry.ts
async function exportSlidesVectorPdf(options) {
  const { exportSlidesVectorPdf: run } = await import('./pdf-vector-export-DTWJTDJF.cjs');
  return run(options);
}

// src/pptx/export/pdf-export-notice.ts
var PDF_EXPORT_NOTICE_ID = "pdf-export-report";
var PDF_EXPORT_NOTICE_CODE = "PDF_EXPORT_APPROXIMATED";
function summarizePdfExport(result) {
  const summary = {
    pictures: 0,
    slidesAsPictures: 0,
    fonts: 0,
    omitted: 0,
    simplified: 0
  };
  const families = /* @__PURE__ */ new Set();
  for (const slide of result.slides) {
    if (slide.mode === "picture") summary.slidesAsPictures++;
    else summary.pictures += slide.pictures ?? 0;
    const categories = /* @__PURE__ */ new Set();
    for (const diagnostic of slide.diagnostics) {
      const category = chunkWB5OUFFX_cjs.pdfDiagnosticCategory(diagnostic.code);
      categories.add(category);
      if (category === "font") families.add(diagnostic.params?.family ?? "");
    }
    if (categories.has("omitted")) summary.omitted++;
    if (categories.has("simplified")) summary.simplified++;
  }
  summary.fonts = families.size;
  return summary;
}
function hasPdfApproximations(summary) {
  return Object.values(summary).some((count) => count > 0);
}
function countPart(name, count) {
  return {
    key: `pptx.pdfExport.summary.${name}.${count === 1 ? "one" : "other"}`,
    params: { count: String(count) }
  };
}
var SUMMARY_ORDER = [
  "pictures",
  "slidesAsPictures",
  "fonts",
  "omitted",
  "simplified"
];
function pdfExportSummaryParts(summary) {
  return SUMMARY_ORDER.filter((name) => summary[name] > 0).map(
    (name) => countPart(name, summary[name])
  );
}
function pdfDiagnosticMessage(diagnostic) {
  const key = chunkWB5OUFFX_cjs.pdfDiagnosticMessageKey(diagnostic.code);
  if (chunkWB5OUFFX_cjs.pdfDiagnosticCategory(diagnostic.code) === "font" && !diagnostic.params?.family)
    return {
      key: `${key}DefaultFamily`,
      params: { substitute: diagnostic.params?.substitute ?? "" }
    };
  return diagnostic.params ? { key, params: diagnostic.params } : { key };
}
function pdfExportNoticeToast(result) {
  if (!result) return void 0;
  const summary = summarizePdfExport(result);
  if (!hasPdfApproximations(summary)) return void 0;
  return {
    id: PDF_EXPORT_NOTICE_ID,
    code: PDF_EXPORT_NOTICE_CODE,
    severity: "info",
    messageKey: "pptx.pdfExport.summary.message",
    parts: pdfExportSummaryParts(summary),
    details: result.diagnostics.map(pdfDiagnosticMessage)
  };
}

// src/pptx/export/pdf-export-run.ts
var PDF_EXPORT_REPORT_PREFIX = "[pptx-viewer] PDF export:";
async function writePdf(options) {
  if (options.settings.mode === "pictures" && !options.vector.publication?.pictures) {
    await options.pictures();
    return void 0;
  }
  const hostFiles = options.hostFonts ? await options.hostFonts.pdfFonts() : [];
  const result = await exportSlidesVectorPdf({
    includeHiddenSlides: options.settings.includeHiddenSlides,
    ...options.vector,
    ...hostFiles.length ? { fonts: chunkYKJD2CKV_cjs.mergePdfFonts(hostFiles, options.vector.fonts ?? []) } : {}
  });
  await options.save(result.blob);
  return result;
}
async function runPdfExport(options) {
  let result;
  try {
    result = await writePdf(options);
  } catch (error) {
    if (!chunkYKJD2CKV_cjs.isExportAbortError(error)) {
      options.notify?.({
        id: PDF_EXPORT_NOTICE_ID,
        code: "PDF_EXPORT_FAILED",
        severity: "warning",
        messageKey: "pptx.pdfExport.failed"
      });
    }
    throw error;
  }
  if (result?.diagnostics.length) {
    console.info(PDF_EXPORT_REPORT_PREFIX, result.diagnostics);
    options.onApproximated?.(result);
  }
  const toast = pdfExportNoticeToast(result);
  if (toast) options.notify?.(toast);
  else options.dismissNotice?.(PDF_EXPORT_NOTICE_ID);
  return result;
}

// src/pptx/export/pdf-notes-builder.ts
function buildNotesPdfBytes(images, meta) {
  const pdfPages = [];
  const continuationMaxLines = calculateContinuationPageMaxLines();
  const continuationTextStartY = NOTES_PAGE_H - NOTES_MARGIN - NOTES_CONTINUATION_HEADER_SIZE - NOTES_GAP;
  for (let i = 0; i < images.length; i++) {
    const img = images[i];
    const slideMeta = meta[i];
    const layout = calculateNotesPageLayout(img.w, img.h);
    const contentWidth = NOTES_PAGE_W - 2 * NOTES_MARGIN;
    const wrappedLines = slideMeta.notes && slideMeta.notes.trim().length > 0 ? wrapNotesText(slideMeta.notes, contentWidth, NOTES_FONT_SIZE) : [];
    const primaryLines = wrappedLines.slice(0, layout.maxNotesLines);
    pdfPages.push({
      kind: "primary",
      imageIndex: i,
      slideNumber: slideMeta.slideNumber,
      lines: primaryLines,
      notesStartY: layout.notesTextY,
      layout
    });
    let remaining = wrappedLines.slice(layout.maxNotesLines);
    while (remaining.length > 0) {
      const chunk = remaining.slice(0, continuationMaxLines);
      remaining = remaining.slice(continuationMaxLines);
      pdfPages.push({
        kind: "continuation",
        slideNumber: slideMeta.slideNumber,
        lines: chunk,
        notesStartY: continuationTextStartY
      });
    }
  }
  let nextObjId = 3;
  const pageEmitPlan = [];
  for (const desc of pdfPages) {
    if (desc.kind === "primary") {
      const imgObjId = nextObjId++;
      const pageObjId = nextObjId++;
      const contObjId = nextObjId++;
      pageEmitPlan.push({ descriptor: desc, imgObjId, pageObjId, contObjId });
    } else {
      const pageObjId = nextObjId++;
      const contObjId = nextObjId++;
      pageEmitPlan.push({ descriptor: desc, pageObjId, contObjId });
    }
  }
  const fontObjId = nextObjId++;
  const objCount = fontObjId;
  const pageObjIds = pageEmitPlan.map((p) => p.pageObjId);
  const segments = [];
  const offsets = Array.from({ length: objCount }, () => 0);
  let pos = 0;
  const emitStr = (s) => {
    segments.push(s);
    pos += s.length;
  };
  const emitBin = (b) => {
    segments.push(b);
    pos += b.length;
  };
  const markObj = (objId) => {
    offsets[objId - 1] = pos;
  };
  emitStr("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
  markObj(1);
  emitStr("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
  for (const plan of pageEmitPlan) {
    const desc = plan.descriptor;
    if (desc.kind === "primary" && plan.imgObjId !== void 0 && plan.imgObjId !== null) {
      const img = images[desc.imageIndex];
      const layout = desc.layout;
      markObj(plan.imgObjId);
      const imgHeader = `${plan.imgObjId} 0 obj
<< /Type /XObject /Subtype /Image /Width ${img.w} /Height ${img.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${img.bytes.length} >>
stream
`;
      emitStr(imgHeader);
      emitBin(img.bytes);
      emitStr("\nendstream\nendobj\n");
      let content = "";
      content += `q ${layout.imageWidth.toFixed(2)} 0 0 ${layout.imageHeight.toFixed(2)} ${layout.imageX.toFixed(2)} ${layout.imageY.toFixed(2)} cm /Img Do Q
`;
      content += `q ${NOTES_BORDER_WIDTH} w 0.6 0.6 0.6 RG ${layout.imageX.toFixed(2)} ${layout.imageY.toFixed(2)} ${layout.imageWidth.toFixed(2)} ${layout.imageHeight.toFixed(2)} re S Q
`;
      const separatorY = layout.imageY - NOTES_GAP / 2;
      content += `q 0.5 w 0.75 0.75 0.75 RG ${NOTES_MARGIN} ${separatorY.toFixed(2)} m ${(NOTES_PAGE_W - NOTES_MARGIN).toFixed(2)} ${separatorY.toFixed(2)} l S Q
`;
      content += `BT /F1 9 Tf 0.4 0.4 0.4 rg ${NOTES_MARGIN} ${(NOTES_PAGE_H - NOTES_MARGIN + 8).toFixed(2)} Td (${escapePdfText(`Slide ${desc.slideNumber}`)}) Tj ET
`;
      content += buildNotesTextStream(desc.lines, desc.notesStartY);
      markObj(plan.pageObjId);
      emitStr(
        `${plan.pageObjId} 0 obj
<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${NOTES_PAGE_W} ${NOTES_PAGE_H}] /Contents ${plan.contObjId} 0 R /Resources << /XObject << /Img ${plan.imgObjId} 0 R >> /Font << /F1 ${fontObjId} 0 R >> >> >>
endobj
`
      );
      markObj(plan.contObjId);
      emitStr(
        `${plan.contObjId} 0 obj
<< /Length ${content.length} >>
stream
${content}
endstream
endobj
`
      );
    } else {
      let content = "";
      content += `BT /F1 ${NOTES_CONTINUATION_HEADER_SIZE} Tf 0.4 0.4 0.4 rg ${NOTES_MARGIN} ${(NOTES_PAGE_H - NOTES_MARGIN + 8).toFixed(2)} Td (${escapePdfText(`Slide ${desc.slideNumber} (continued)`)}) Tj ET
`;
      content += buildNotesTextStream(desc.lines, desc.notesStartY);
      markObj(plan.pageObjId);
      emitStr(
        `${plan.pageObjId} 0 obj
<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${NOTES_PAGE_W} ${NOTES_PAGE_H}] /Contents ${plan.contObjId} 0 R /Resources << /Font << /F1 ${fontObjId} 0 R >> >> >>
endobj
`
      );
      markObj(plan.contObjId);
      emitStr(
        `${plan.contObjId} 0 obj
<< /Length ${content.length} >>
stream
${content}
endstream
endobj
`
      );
    }
  }
  markObj(fontObjId);
  emitStr(
    `${fontObjId} 0 obj
<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>
endobj
`
  );
  const pagesKids = pageObjIds.map((id) => `${id} 0 R`).join(" ");
  markObj(2);
  emitStr(`2 0 obj
<< /Type /Pages /Kids [${pagesKids}] /Count ${pdfPages.length} >>
endobj
`);
  const xrefPos = pos;
  const totalObjs = objCount + 1;
  emitStr(`xref
0 ${totalObjs}
`);
  emitStr("0000000000 65535 f \n");
  for (let i = 0; i < objCount; i++) {
    const off = offsets[i] ?? 0;
    emitStr(`${String(off).padStart(10, "0")} 00000 n 
`);
  }
  emitStr(`trailer
<< /Size ${totalObjs} /Root 1 0 R >>
startxref
${xrefPos}
%%EOF
`);
  return mergeSegments(segments);
}

// src/pptx/export/print-window.ts
function openPendingPrintWindow(preparingLabel) {
  const printWindow = window.open("", "_blank");
  if (!printWindow) {
    return null;
  }
  const safeLabel = chunkUPN5FFKP_cjs.escapeHtml(preparingLabel);
  printWindow.document.open();
  printWindow.document.write(
    `<!doctype html><title>${safeLabel}</title><body style="font:14px system-ui;color:#666;padding:2rem">${safeLabel}</body>`
  );
  printWindow.document.close();
  return printWindow;
}
var NO_SCRIPT_POLICY = `<meta http-equiv="Content-Security-Policy" content="script-src 'none'; object-src 'none'; base-uri 'none'">`;
function withoutScriptPolicy(htmlDocument) {
  const end = openTagEnd(htmlDocument, "head") ?? openTagEnd(htmlDocument, "html") ?? /^\s*<!doctype[^>]*>/iu.exec(htmlDocument)?.[0].length;
  return end === void 0 ? NO_SCRIPT_POLICY + htmlDocument : htmlDocument.slice(0, end) + NO_SCRIPT_POLICY + htmlDocument.slice(end);
}
function openTagEnd(html9, name) {
  const start = new RegExp(`<${name}`, "giu");
  for (let match = start.exec(html9); match; match = start.exec(html9)) {
    const after = match.index + match[0].length;
    const next = html9.charAt(after);
    if (next === ">") return after + 1;
    if (!/\s/u.test(next)) continue;
    const close = html9.indexOf(">", after);
    return close < 0 ? void 0 : close + 1;
  }
  return void 0;
}
function finishPrintWindow(printWindow, htmlDocument) {
  printWindow.document.open();
  printWindow.document.write(withoutScriptPolicy(htmlDocument));
  printWindow.document.close();
  printWindow.focus();
  printWhenLoaded(printWindow);
}
var PRINT_WINDOW_LOAD_FALLBACK_MS = 2e3;
var PRINT_FONTS_WAIT_MS = 1500;
function printWhenFontsReady(doc, print) {
  const fonts = doc?.fonts;
  if (!fonts || fonts.status !== "loading") {
    print();
    return;
  }
  let done = false;
  const run = () => {
    if (done) return;
    done = true;
    print();
  };
  fonts.ready.then(run, run);
  setTimeout(run, PRINT_FONTS_WAIT_MS);
}
function printWhenLoaded(printWindow) {
  let printed = false;
  const run = () => {
    if (printed) return;
    printed = true;
    printWindow.removeEventListener("load", run);
    printWindow.addEventListener("afterprint", () => printWindow.close(), { once: true });
    printWhenFontsReady(printWindow.document, () => {
      printWindow.focus();
      printWindow.print();
    });
  };
  if (printWindow.document.readyState === "complete") {
    setTimeout(run, 0);
    return;
  }
  printWindow.addEventListener("load", run, { once: true });
  setTimeout(run, PRINT_WINDOW_LOAD_FALLBACK_MS);
}
function openPrintWindow(htmlDocument) {
  const printWindow = window.open("", "_blank");
  if (!printWindow) {
    return false;
  }
  finishPrintWindow(printWindow, htmlDocument);
  return true;
}

// src/pptx/export/print-frame.ts
var PRINT_FRAME_FALLBACK_TTL_MS = 6e4;
function printNeedsWindow(env = chunkOCRITRAE_cjs.currentWebKitEnvironment()) {
  return chunkOCRITRAE_cjs.isIosWebKit(env);
}
function printHtmlDocument(htmlDocument, options = {}) {
  if (printNeedsWindow(options.env ?? chunkOCRITRAE_cjs.currentWebKitEnvironment())) {
    return openPrintWindow(htmlDocument);
  }
  return printInHiddenFrame(options.doc ?? document, htmlDocument);
}
function printInHiddenFrame(doc, htmlDocument) {
  const body = doc.body;
  if (!body) return false;
  const frame = doc.createElement("iframe");
  frame.setAttribute("aria-hidden", "true");
  frame.setAttribute("sandbox", "allow-same-origin allow-modals");
  frame.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden";
  const remove = () => frame.remove();
  frame.addEventListener(
    "load",
    () => {
      const win = frame.contentWindow;
      if (!win) {
        remove();
        return;
      }
      win.addEventListener("afterprint", () => setTimeout(remove, 500), { once: true });
      printWhenFontsReady(frame.contentDocument ?? void 0, () => {
        win.focus();
        win.print();
      });
    },
    { once: true }
  );
  frame.srcdoc = htmlDocument;
  body.appendChild(frame);
  setTimeout(remove, PRINT_FRAME_FALLBACK_TTL_MS);
  return true;
}

// src/pptx/export/print-job.ts
var PRINT_WHAT = ["slides", "handouts", "notes", "outline"];
var SLIDE_RANGES = ["all", "current", "custom"];
function printJobTitle(settings) {
  if (settings.printWhat === "notes") {
    return { key: "pptx.print.notesPages" };
  }
  if (settings.printWhat === "outline") {
    return { key: "pptx.print.outline" };
  }
  if (settings.printWhat === "handouts") {
    return { key: "pptx.print.handoutPerPageTitle", params: { count: settings.slidesPerPage } };
  }
  return { key: "pptx.sections.slides" };
}
function definedSettings(settings) {
  return Object.fromEntries(
    Object.entries(settings).filter(([, value]) => value !== void 0)
  );
}
function planPrintJob(settings, deck) {
  const slideCount = deck.slides.length;
  const validated = chunk3CYWRMYZ_cjs.validatePrintSettings(definedSettings(settings), slideCount);
  if (!PRINT_WHAT.includes(validated.printWhat) || !SLIDE_RANGES.includes(validated.slideRange)) {
    return { ok: false, reason: "invalid-settings" };
  }
  const inDeck = chunk3CYWRMYZ_cjs.computeSlideIndices(
    validated.slideRange,
    deck.activeSlideIndex,
    slideCount,
    validated.customRangeFrom,
    validated.customRangeTo
  ).filter((index) => Number.isInteger(index) && index >= 0 && index < slideCount);
  const slideIndices = chunk3CYWRMYZ_cjs.filterHiddenSlideIndices(
    inDeck,
    deck.slides,
    deck.includeHiddenSlides ?? false
  );
  if (slideIndices.length === 0) {
    return { ok: false, reason: "empty-selection" };
  }
  let output = "raster";
  if (validated.printWhat === "outline") {
    output = "outline";
  } else if (validated.printWhat === "slides") {
    output = "vector";
  }
  return {
    ok: true,
    settings: validated,
    printWhat: validated.printWhat,
    slideIndices,
    output,
    openWindowFirst: output === "raster",
    orientation: validated.orientation,
    title: printJobTitle(validated)
  };
}
function printJobRasterFallback(plan) {
  if (plan.output !== "vector") {
    return plan;
  }
  return { ...plan, output: "raster", openWindowFirst: true };
}
function frameSlideSvg(svg, width, height) {
  const end = svg.lastIndexOf("</svg>");
  if (end < 0) {
    return svg;
  }
  const frameWidth = Math.max(0, sanitizePixelDimension(width) - 2);
  const frameHeight = Math.max(0, sanitizePixelDimension(height) - 2);
  const frame = `<rect x="1" y="1" width="${frameWidth}" height="${frameHeight}" fill="none" stroke="#000" stroke-width="2" />`;
  return `${svg.slice(0, end)}${frame}${svg.slice(end)}`;
}
function buildOutlinePrintJobDocument(plan, title, slides) {
  const outline = chunk3CYWRMYZ_cjs.buildOutlineHtml([...plan.slideIndices], slides);
  return chunk3CYWRMYZ_cjs.buildPrintHtmlDocument({
    title,
    bodyHtml: `<div class="outline-page">${outline}</div>`,
    orientation: plan.orientation,
    colorFilter: chunk3CYWRMYZ_cjs.computeColorFilter(plan.settings.colorMode),
    frameSlides: plan.settings.frameSlides,
    scaleToFit: plan.settings.scaleToFit ?? true
  });
}
function buildVectorPrintJobDocument(plan, title, svgs, size, fontFaceCss = chunkYKJD2CKV_cjs.collectPrintFontFaceCss(svgs)) {
  const pages = plan.settings.frameSlides ? svgs.map((svg) => frameSlideSvg(svg, size.width, size.height)) : [...svgs];
  return buildPrintDocument(pages, size.width, size.height, {
    title,
    orientation: plan.orientation,
    colorFilter: chunk3CYWRMYZ_cjs.computeColorFilter(plan.settings.colorMode),
    scaleToFit: plan.settings.scaleToFit ?? true,
    fontFaceCss
  });
}
function buildRasterPrintJobDocument(plan, title, captures, slides, handoutMaster) {
  const images = captures.map((capture) => capture.dataUrl);
  const indices = captures.map((capture) => capture.slideIndex);
  let bodyHtml = chunk3CYWRMYZ_cjs.buildSlidesHtml(images, indices);
  if (plan.printWhat === "notes") {
    bodyHtml = chunk3CYWRMYZ_cjs.buildNotesHtml(images, indices, slides);
  } else if (plan.printWhat === "handouts") {
    bodyHtml = chunk3CYWRMYZ_cjs.buildHandoutsHtml(images, indices, plan.settings.slidesPerPage, handoutMaster);
  }
  return chunk3CYWRMYZ_cjs.buildPrintHtmlDocument({
    title,
    bodyHtml,
    orientation: plan.orientation,
    colorFilter: chunk3CYWRMYZ_cjs.computeColorFilter(plan.settings.colorMode),
    frameSlides: plan.settings.frameSlides,
    scaleToFit: plan.settings.scaleToFit ?? true
  });
}

// src/pptx/export/video-format.ts
var VIDEO_MIME_CANDIDATES = [
  ...chunkFQUX6AUU_cjs.WEBM_MIME_CANDIDATES,
  "video/mp4;codecs=avc1.42E01E",
  "video/mp4;codecs=avc1",
  "video/mp4"
];
var VideoExportUnsupportedError = class extends Error {
  constructor(message = chunkT4QQARNZ_cjs.translationsEn["pptx.export.errorVideoUnsupported"]) {
    super(message);
    this.name = "VideoExportUnsupportedError";
  }
};
function videoContainerOf(mimeType) {
  return /^video\/mp4\b/i.test(mimeType.trim()) ? "mp4" : "webm";
}
function videoFormatOf(mimeType) {
  const container = videoContainerOf(mimeType);
  return { mimeType, container, blobType: `video/${container}` };
}
function browserTypeSupport() {
  if (typeof MediaRecorder === "undefined") return void 0;
  const isTypeSupported = MediaRecorder.isTypeSupported;
  return typeof isTypeSupported === "function" ? (mimeType) => isTypeSupported.call(MediaRecorder, mimeType) : void 0;
}
function pickVideoRecordingFormat(candidates = VIDEO_MIME_CANDIDATES, isTypeSupported = browserTypeSupport()) {
  const first = candidates[0];
  if (first === void 0) return null;
  if (!isTypeSupported) return videoFormatOf(first);
  for (const mimeType of candidates) {
    try {
      if (isTypeSupported(mimeType)) return videoFormatOf(mimeType);
    } catch {
    }
  }
  return null;
}
function requireVideoRecordingFormat(candidates, isTypeSupported) {
  const format = isTypeSupported === void 0 ? pickVideoRecordingFormat(candidates) : pickVideoRecordingFormat(candidates, isTypeSupported);
  if (!format) throw new VideoExportUnsupportedError();
  return format;
}
function videoFileName(baseName, video) {
  const type = typeof video === "string" ? video : "blobType" in video ? video.blobType : video.type;
  return `${baseName}.${videoContainerOf(type)}`;
}
var crc32 = (bytes) => ~digest.crc32(bytes) >>> 0;

// src/pptx/export/png-chunk-builder.ts
var PNG_SIGNATURE = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
function u32be(value) {
  return new Uint8Array([
    value >>> 24 & 255,
    value >>> 16 & 255,
    value >>> 8 & 255,
    value & 255
  ]);
}
function asciiBytes(type) {
  const out = new Uint8Array(type.length);
  for (let i = 0; i < type.length; i++) {
    out[i] = type.charCodeAt(i);
  }
  return out;
}
function concatBytes(parts) {
  const total = parts.reduce((sum, p) => sum + p.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}
function buildPngChunk(type, data) {
  const typeBytes = asciiBytes(type);
  const crc = crc32(concatBytes([typeBytes, data]));
  return concatBytes([u32be(data.length), typeBytes, data, u32be(crc)]);
}
var PNG_COLOR_TYPE_RGBA = 6;
function buildIhdrChunk(width, height) {
  const data = new Uint8Array(13);
  data.set(u32be(width), 0);
  data.set(u32be(height), 4);
  data[8] = 8;
  data[9] = PNG_COLOR_TYPE_RGBA;
  data[10] = 0;
  data[11] = 0;
  data[12] = 0;
  return buildPngChunk("IHDR", data);
}
function buildIendChunk() {
  return buildPngChunk("IEND", new Uint8Array(0));
}
function assemblePng(width, height, idatChunks) {
  return concatBytes([
    PNG_SIGNATURE,
    buildIhdrChunk(width, height),
    ...idatChunks,
    buildIendChunk()
  ]);
}
function buildIdatChunk(zlibBytes) {
  return buildPngChunk("IDAT", zlibBytes);
}

// src/pptx/export/png-row-filter.ts
var RGBA_BYTES_PER_PIXEL = 4;
function filterRowNone(rowRgba) {
  const out = new Uint8Array(rowRgba.length + 1);
  out[0] = 0;
  out.set(rowRgba, 1);
  return out;
}
function filterPixelBlock(pixels, width, height) {
  const rowBytes = width * RGBA_BYTES_PER_PIXEL;
  if (pixels.length !== rowBytes * height) {
    throw new Error(
      `filterPixelBlock: expected ${rowBytes * height} bytes for ${width}x${height} RGBA, got ${pixels.length}`
    );
  }
  const out = new Uint8Array((rowBytes + 1) * height);
  for (let row = 0; row < height; row++) {
    const srcStart = row * rowBytes;
    out[row * (rowBytes + 1)] = 0;
    out.set(pixels.subarray(srcStart, srcStart + rowBytes), row * (rowBytes + 1) + 1);
  }
  return out;
}

// src/pptx/export/streaming-png-encoder.ts
async function concatChunks(parts) {
  const total = parts.reduce((sum, p) => sum + p.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}
async function deflateBlocks(blocks) {
  const cs = new CompressionStream("deflate");
  const writer = cs.writable.getWriter();
  const reader = cs.readable.getReader();
  const outChunks = [];
  const readLoop = (async () => {
    for (; ; ) {
      const { value, done } = await reader.read();
      if (done) {
        break;
      }
      outChunks.push(value);
    }
  })();
  for await (const block of blocks) {
    await writer.write(new Uint8Array(block));
  }
  await writer.close();
  await readLoop;
  return concatChunks(outChunks);
}
async function encodePngFromRowBands(width, height, rowBands) {
  let coveredRows = 0;
  async function* filteredBlocks() {
    for await (const band of rowBands) {
      coveredRows += band.bandHeight;
      yield filterPixelBlock(band.pixels, width, band.bandHeight);
    }
  }
  const zlibBytes = await deflateBlocks(filteredBlocks());
  if (coveredRows !== height) {
    throw new Error(
      `encodePngFromRowBands: row-bands covered ${coveredRows} rows, expected ${height}`
    );
  }
  return assemblePng(width, height, [buildIdatChunk(zlibBytes)]);
}
async function encodePngFromPixels(width, height, pixels) {
  async function* single() {
    yield { pixels, bandHeight: height };
  }
  return encodePngFromRowBands(width, height, single());
}

// src/pptx/export/rasterize-element-tiles.ts
var RASTER_STRATEGY_FALLBACK_WARNING = "[pptx-viewer] raster export:";
function warnStrategyFailed(strategy, error) {
  const detail = error instanceof Error ? error.message : String(error);
  console.warn(
    `${RASTER_STRATEGY_FALLBACK_WARNING} ${strategy} strategy failed, falling back to the next one (${detail})`
  );
}
async function rasterizeElementTiles(element, naturalWidth, naturalHeight, doc, options) {
  const scale = options.scale && options.scale > 0 ? options.scale : 1;
  const maxDim = options.maxCanvasDim ?? chunkWB5OUFFX_cjs.probeMaxCanvasDimension();
  const maxArea = options.maxCanvasArea ?? chunkOCRITRAE_cjs.maxCanvasAreaFor(maxDim);
  const plan = chunkOUZ46KJO_cjs.computeExportTilePlan(naturalWidth * scale, naturalHeight * scale, maxDim, maxArea);
  const body = options.mode === "html2canvas" ? void 0 : await chunkOUZ46KJO_cjs.buildForeignObjectSvgBody(
    element,
    doc,
    {
      width: naturalWidth,
      height: naturalHeight,
      backgroundColor: options.backgroundColor,
      untransformedRoot: options.untransformedRoot
    }
  );
  const strategyOptions = {
    mode: options.mode,
    vectorSvgFallback: options.vectorSvgFallback,
    html2canvasFallback: options.html2canvasFallback,
    onStrategyFailed: options.onStrategyFailed ?? warnStrategyFailed
  };
  const tiles = [];
  let done = 0;
  for (const tile of plan.tiles) {
    const { canvas, strategy } = await chunkWB5OUFFX_cjs.rasterizeWindow(
      body,
      chunkOUZ46KJO_cjs.tileRectToSourceRect(tile, scale),
      { width: tile.width, height: tile.height },
      options.backgroundColor,
      strategyOptions
    );
    tiles.push({
      col: tile.col,
      row: tile.row,
      x: tile.x,
      y: tile.y,
      width: tile.width,
      height: tile.height,
      canvas,
      strategy
    });
    done++;
    options.onTileProgress?.(done, plan.tiles.length);
  }
  return { fullWidth: plan.fullWidth, fullHeight: plan.fullHeight, tiled: plan.tiled, tiles };
}
function groupTilesByRow(tiles) {
  const validTiles = tiles.filter(
    (tile) => Number.isInteger(tile.row) && Number.isInteger(tile.col) && tile.row >= 0 && tile.col >= 0
  );
  const rowCount = validTiles.reduce((max, tile) => Math.max(max, tile.row), 0) + 1;
  return Array.from({ length: rowCount }, (_rowIndex, row) => {
    const tilesInRow = validTiles.filter((tile) => tile.row === row);
    const colCount = tilesInRow.reduce((max, tile) => Math.max(max, tile.col), -1) + 1;
    return Array.from(
      { length: colCount },
      (_columnIndex, col) => tilesInRow.find((tile) => tile.col === col)
    );
  });
}

// src/pptx/export/tile-row-stitch.ts
function combineTileRowPixels(tiles, fullWidth) {
  if (tiles.length === 0) {
    throw new Error("combineTileRowPixels: at least one tile is required");
  }
  const bandHeight = tiles[0].height;
  const totalWidth = tiles.reduce((sum, t) => sum + t.width, 0);
  if (totalWidth !== fullWidth) {
    throw new Error(
      `combineTileRowPixels: tile widths sum to ${totalWidth}, expected ${fullWidth}`
    );
  }
  for (const tile of tiles) {
    if (tile.height !== bandHeight) {
      throw new Error("combineTileRowPixels: every tile in a row must share the same height");
    }
  }
  const out = new Uint8Array(fullWidth * 4 * bandHeight);
  for (let y = 0; y < bandHeight; y++) {
    let xOffset = 0;
    for (const tile of tiles) {
      const rowBytes = tile.width * 4;
      const srcStart = y * rowBytes;
      const destStart = y * fullWidth * 4 + xOffset * 4;
      out.set(tile.pixels.subarray(srcStart, srcStart + rowBytes), destStart);
      xOffset += tile.width;
    }
  }
  return out;
}

// src/pptx/export/rasterize-element.ts
async function stitchTilesToPng(fullWidth, fullHeight, tiles) {
  const rows = groupTilesByRow(tiles);
  async function* rowBands() {
    for (const rowTiles of rows) {
      const pixelTiles = rowTiles.map((tile) => {
        const ctx = tile.canvas.getContext("2d");
        if (!ctx) {
          throw new Error("rasterizeElement: 2D canvas context unavailable while stitching tiles");
        }
        return {
          pixels: ctx.getImageData(0, 0, tile.canvas.width, tile.canvas.height).data,
          width: tile.canvas.width,
          height: tile.canvas.height
        };
      });
      for (const tile of rowTiles) chunkOCRITRAE_cjs.releaseCanvas(tile.canvas);
      yield {
        pixels: combineTileRowPixels(pixelTiles, fullWidth),
        bandHeight: pixelTiles[0].height
      };
    }
  }
  return encodePngFromRowBands(fullWidth, fullHeight, rowBands());
}
async function rasterizeElement(element, naturalWidth, naturalHeight, doc, options) {
  const { fullWidth, fullHeight, tiled, tiles } = await rasterizeElementTiles(
    element,
    naturalWidth,
    naturalHeight,
    doc,
    options
  );
  if (!tiled) {
    const only = tiles[0];
    return {
      kind: "canvas",
      canvas: only.canvas,
      strategy: only.strategy,
      width: only.width,
      height: only.height
    };
  }
  const bytes = await stitchTilesToPng(fullWidth, fullHeight, tiles);
  return {
    kind: "png-bytes",
    bytes,
    width: fullWidth,
    height: fullHeight,
    strategies: tiles.map((t) => t.strategy)
  };
}

// src/pptx/export/export-root-size.ts
function uniformZoomOf(transform) {
  const match = /^matrix\(([^)]*)\)$/u.exec(transform.trim());
  if (!match) {
    return void 0;
  }
  const [a, b, c, d] = (match[1] ?? "").split(",").map(Number);
  if (a === void 0 || b === void 0 || c === void 0 || d === void 0) {
    return void 0;
  }
  return a > 0 && b === 0 && c === 0 && Math.abs(a - d) < 1e-9 ? a : void 0;
}
function measureExportRoot(element) {
  const rect = element.getBoundingClientRect();
  const transform = element.ownerDocument.defaultView?.getComputedStyle(element).transform ?? "none";
  if (uniformZoomOf(transform) !== void 0 && element.offsetWidth > 0 && element.offsetHeight > 0) {
    return { width: element.offsetWidth, height: element.offsetHeight, untransformedRoot: true };
  }
  return {
    width: rect.width || element.offsetWidth,
    height: rect.height || element.offsetHeight,
    untransformedRoot: false
  };
}
function untransformExportClone(clone) {
  for (const property of ["transform", "translate", "rotate", "scale"]) {
    clone.style.setProperty(property, "none");
  }
}

// src/pptx/export/pdf-tile-placement.ts
function placeTileOnPage(tile, fullWidth, fullHeight, pageWidth, pageHeight) {
  const fitScale = fullWidth > 0 && fullHeight > 0 ? Math.min(pageWidth / fullWidth, pageHeight / fullHeight) : 0;
  const fittedWidth = fullWidth * fitScale;
  const fittedHeight = fullHeight * fitScale;
  const offsetX = (pageWidth - fittedWidth) / 2;
  const offsetY = (pageHeight - fittedHeight) / 2;
  return {
    x: offsetX + tile.x * fitScale,
    y: offsetY + tile.y * fitScale,
    width: tile.width * fitScale,
    height: tile.height * fitScale
  };
}

// src/pptx/render/canvas-size-probe.ts
var CANVAS_DIMENSION_CANDIDATES = [
  16384,
  14188,
  11180,
  8192,
  4096,
  2048
];
var MARKER = { r: 17, g: 187, b: 221, a: 255 };
function canvasReportsMarker(factory, dim) {
  try {
    const canvas = factory(dim, 1);
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      return { ok: false, probeFailed: true };
    }
    ctx.fillStyle = `rgba(${MARKER.r},${MARKER.g},${MARKER.b},1)`;
    ctx.fillRect(dim - 1, 0, 1, 1);
    const pixel = ctx.getImageData(dim - 1, 0, 1, 1).data;
    const ok = pixel[0] === MARKER.r && pixel[1] === MARKER.g && pixel[2] === MARKER.b;
    canvas.width = 0;
    canvas.height = 0;
    return { ok, probeFailed: false };
  } catch {
    return { ok: false, probeFailed: false };
  }
}
function probeMaxCanvasDimension2(factory = (w, h) => {
  const el = document.createElement("canvas");
  el.width = w;
  el.height = h;
  return el;
}) {
  for (const dim of CANVAS_DIMENSION_CANDIDATES) {
    const { ok, probeFailed } = canvasReportsMarker(factory, dim);
    if (ok) {
      return dim;
    }
    if (probeFailed) {
      break;
    }
  }
  return CANVAS_DIMENSION_CANDIDATES[CANVAS_DIMENSION_CANDIDATES.length - 1];
}
var cachedMaxDim;
function getMaxCanvasDimension(factory) {
  if (cachedMaxDim === void 0) {
    cachedMaxDim = probeMaxCanvasDimension2(factory);
  }
  return cachedMaxDim;
}

// src/pptx/export/rasterize-element-clamped.ts
function plannedPixels(natural, scale) {
  return Math.max(1, Math.round(natural * scale));
}
function clampScaleToCanvas(naturalWidth, naturalHeight, requestedScale, maxDim, maxArea = Number.POSITIVE_INFINITY) {
  const fullWidth = naturalWidth * requestedScale;
  const fullHeight = naturalHeight * requestedScale;
  const largestEdge = Math.max(fullWidth, fullHeight);
  const edgeFactor = largestEdge > maxDim ? maxDim / largestEdge : 1;
  const area = fullWidth * fullHeight;
  const areaFactor = area > maxArea ? Math.sqrt(maxArea / area) : 1;
  let scale = requestedScale * Math.min(edgeFactor, areaFactor);
  for (let step = 0; step < 64; step++) {
    const width = plannedPixels(naturalWidth, scale);
    const height = plannedPixels(naturalHeight, scale);
    if (width <= maxDim && height <= maxDim && width * height <= maxArea) break;
    scale *= 0.999;
  }
  return scale;
}
async function rasterizeElementClampedToCanvas(element, naturalWidth, naturalHeight, doc, options) {
  const requestedScale = options.scale && options.scale > 0 ? options.scale : 1;
  const maxDim = options.maxCanvasDim ?? getMaxCanvasDimension();
  const maxArea = options.maxCanvasArea ?? chunkOCRITRAE_cjs.maxCanvasAreaFor(maxDim);
  const effectiveScale = clampScaleToCanvas(
    naturalWidth,
    naturalHeight,
    requestedScale,
    maxDim,
    maxArea
  );
  const result = await rasterizeElement(element, naturalWidth, naturalHeight, doc, {
    ...options,
    scale: effectiveScale,
    maxCanvasDim: maxDim,
    maxCanvasArea: maxArea
  });
  if (result.kind !== "canvas") {
    throw new Error(
      "rasterizeElementClampedToCanvas: rasterizeElement still tiled after clamping the scale"
    );
  }
  return { ...result, clamped: effectiveScale < requestedScale, effectiveScale };
}

// src/pptx/export/rasterize-element-tiled-canvas.ts
function tileToRowPixels(tile) {
  const ctx = tile.canvas.getContext("2d");
  if (!ctx) {
    throw new Error(
      "rasterizeElementTiledToCanvas: 2D canvas context unavailable while reading a tile"
    );
  }
  const { data, width, height } = ctx.getImageData(0, 0, tile.canvas.width, tile.canvas.height);
  return { pixels: data, width, height };
}
function stitchTilesToCanvas(doc, fullWidth, fullHeight, tiles) {
  const rows = groupTilesByRow(tiles);
  const buffer = new Uint8ClampedArray(fullWidth * fullHeight * 4);
  let yOffset = 0;
  for (const rowTiles of rows) {
    const pixelTiles = rowTiles.map(tileToRowPixels);
    for (const tile of rowTiles) chunkOCRITRAE_cjs.releaseCanvas(tile.canvas);
    const band = combineTileRowPixels(pixelTiles, fullWidth);
    buffer.set(band, yOffset * fullWidth * 4);
    yOffset += pixelTiles[0].height;
  }
  const canvas = doc.createElement("canvas");
  canvas.width = fullWidth;
  canvas.height = fullHeight;
  const destCtx = canvas.getContext("2d");
  if (!destCtx) {
    throw new Error(
      "rasterizeElementTiledToCanvas: 2D canvas context unavailable for the stitched canvas"
    );
  }
  destCtx.putImageData(new ImageData(buffer, fullWidth, fullHeight), 0, 0);
  return canvas;
}
async function rasterizeElementTiledToCanvas(element, naturalWidth, naturalHeight, doc, options) {
  const { fullWidth, fullHeight, tiled, tiles } = await rasterizeElementTiles(
    element,
    naturalWidth,
    naturalHeight,
    doc,
    options
  );
  if (!tiled) {
    const only = tiles[0];
    return {
      kind: "canvas",
      canvas: only.canvas,
      strategy: only.strategy,
      width: only.width,
      height: only.height,
      tiled: false
    };
  }
  const canvas = stitchTilesToCanvas(doc, fullWidth, fullHeight, tiles);
  return {
    kind: "canvas",
    canvas,
    // Every tile went through the same strategy chain for the same element;
    // the first tile's strategy is representative (matches `rasterizeElement()`'s
    // own `strategies[0]` convention for diagnostics).
    strategy: tiles[0].strategy,
    width: fullWidth,
    height: fullHeight,
    tiled: true
  };
}

// src/pptx/export/save-element-as-picture.ts
function elementPictureFilename(elementName, fallbackLabel) {
  const base2 = elementName?.trim() || fallbackLabel;
  return sanitizeDownloadFilename(`${base2}.png`);
}
async function saveElementAsPicture(node, naturalWidth, naturalHeight, doc, filename, options) {
  const result = await rasterizeElement(node, naturalWidth, naturalHeight, doc, options);
  const blob = await chunkVPL3FOZA_cjs.rasterResultToPngBlob(result);
  downloadBlob(blob, filename);
}
async function rasterizeElementToDataUrl(node, naturalWidth, naturalHeight, doc, options) {
  const result = await rasterizeElement(node, naturalWidth, naturalHeight, doc, options);
  return chunkVPL3FOZA_cjs.rasterResultToPngDataUrl(result);
}
var CAMERA_FORMATS = [
  ...VIDEO_MIME_CANDIDATES.filter((type) => type.startsWith("video/mp4")),
  ...VIDEO_MIME_CANDIDATES.filter((type) => type.startsWith("video/webm"))
];
function recordCameraClip(host2, initial, target, t) {
  const doc = host2.ownerDocument;
  const view = doc.defaultView;
  const mediaDevices = view?.navigator.mediaDevices;
  const Recorder = view?.MediaRecorder;
  const format = Recorder && pickVideoRecordingFormat(CAMERA_FORMATS, Recorder.isTypeSupported?.bind(Recorder));
  const heading = t("pptx.record.cameraClip");
  const dialog = chunkZNJIQQX4_cjs.showOfficeServiceDialog(host2, heading, t("pptx.common.close"));
  const status = doc.createElement("p");
  status.setAttribute("role", "status");
  if (!mediaDevices?.getUserMedia || !Recorder || !format || !view) {
    status.textContent = t("pptx.cameo.unavailable");
    dialog.append(status);
    dialog.show();
    return;
  }
  const preview = doc.createElement("video");
  preview.autoplay = true;
  preview.muted = true;
  preview.playsInline = true;
  preview.style.maxWidth = "100%";
  preview.hidden = true;
  chunkYKJD2CKV_cjs.definePptxCheckbox(view.customElements);
  const mic = doc.createElement("pptx-ui-checkbox");
  const micCaption = t("pptx.record.includeMic");
  mic.setAttribute("aria-label", micCaption);
  const micLabel = doc.createElement("label");
  micLabel.append(mic, ` ${micCaption}`);
  const control = doc.createElement("button");
  control.type = "button";
  control.textContent = t("pptx.titleBar.record");
  dialog.append(micLabel, doc.createTextNode(" "), control, preview, status);
  let stream;
  let recorder;
  let canceled = false;
  let saveRequested = false;
  const current = () => {
    const live = target();
    return !canceled && dialog.open && host2.isConnected && live?.slides === initial.slides && live.slideIndex === initial.slideIndex ? live : void 0;
  };
  const release = () => {
    for (const track of stream?.getTracks() ?? []) track.stop();
    stream = void 0;
    preview.srcObject = null;
  };
  const cancel = () => {
    canceled = true;
    observer.disconnect();
    view.removeEventListener("pagehide", cancel);
    const active = recorder;
    recorder = void 0;
    if (active && active.state !== "inactive") active.stop();
    release();
  };
  const observer = new MutationObserver(() => {
    if (!dialog.isConnected) cancel();
  });
  observer.observe(doc, { childList: true, subtree: true });
  const root = host2.getRootNode();
  if (root !== doc) observer.observe(root, { childList: true, subtree: true });
  view.addEventListener("pagehide", cancel, { once: true });
  dialog.addEventListener("office-dialog-close", cancel, { once: true });
  const fail = () => {
    recorder = void 0;
    release();
    preview.hidden = true;
    control.disabled = false;
    mic.disabled = false;
    control.textContent = t("pptx.titleBar.record");
    status.textContent = t("pptx.record.cameraClipFailed");
  };
  const save = async (chunks) => {
    release();
    if (!current()) {
      dialog.close();
      return;
    }
    const file = new File(chunks, `camera.${format.container}`, { type: format.blobType });
    try {
      const clip = file.size ? await chunkYKJD2CKV_cjs.mediaElementFromFile(file, initial.canvasSize, doc) : null;
      if (clip?.type !== "media") {
        fail();
        return;
      }
      current()?.insert({ ...clip, name: heading, extensionXml: [slideOperations.CAMERA_CLIP_EXTENSION] });
      dialog.close();
    } catch {
      if (current()) fail();
    }
  };
  control.addEventListener("click", async () => {
    control.disabled = true;
    if (recorder?.state === "recording") {
      saveRequested = true;
      recorder.stop();
      return;
    }
    mic.disabled = true;
    status.textContent = "";
    saveRequested = false;
    try {
      stream = await mediaDevices.getUserMedia({ video: true, audio: mic.checked });
      if (!current()) {
        release();
        dialog.close();
        return;
      }
      preview.hidden = false;
      preview.srcObject = stream;
      const active = new Recorder(stream, { mimeType: format.mimeType });
      const chunks = [];
      recorder = active;
      active.addEventListener("dataavailable", ({ data }) => {
        if (data.size) chunks.push(data);
      });
      active.addEventListener(
        "error",
        () => {
          if (recorder === active) fail();
        },
        { once: true }
      );
      active.addEventListener(
        "stop",
        () => {
          if (recorder !== active) return;
          if (saveRequested) void save(chunks);
          else fail();
        },
        { once: true }
      );
      active.start();
      control.disabled = false;
      control.textContent = t("pptx.record.stopAndInsert");
      status.textContent = t("pptx.export.recording");
    } catch {
      if (current()) fail();
    }
  });
  dialog.show();
}

// src/pptx/web-components/ribbon-record-actions.ts
function runRecordRibbonAction(host2, id, target, t) {
  if (id !== "record.camera.cameo" && id !== "record.manage.clear" && id !== "record.manage.reset")
    return;
  const initial = target();
  if (!initial) return;
  const action = id;
  const scopes = ["current", "all"].filter(
    (scope) => chunkYKJD2CKV_cjs.recordScopeAvailable(action, initial, scope)
  );
  if (host2.querySelector("office-ui-dialog[open]")) return;
  const doc = host2.ownerDocument;
  const cameo = action === "record.camera.cameo";
  if (cameo ? !initial.slides[initial.slideIndex] : !scopes.length) return;
  const reset = action === "record.manage.reset";
  const heading = t(
    cameo ? "pptx.record.cameo" : reset ? "pptx.record.resetToCameo" : "pptx.record.clearTimings"
  );
  const dialog = chunkZNJIQQX4_cjs.showOfficeServiceDialog(host2, heading, t("pptx.common.close"));
  let busy = false;
  const liveTarget = (scope) => {
    const live = target();
    return dialog.open && host2.isConnected && live?.slides === initial.slides && (scope === "all" || live.slideIndex === initial.slideIndex) && chunkYKJD2CKV_cjs.recordScopeAvailable(action, live, scope) ? live : void 0;
  };
  for (const scope of scopes) {
    const button = doc.createElement("button");
    button.type = "button";
    button.textContent = t(
      scope === "current" ? "pptx.print.currentSlide" : "pptx.print.allSlides"
    );
    button.addEventListener("click", async () => {
      if (busy) return;
      busy = true;
      try {
        const element = cameo || reset ? await createCameoElement(doc, initial.canvasSize, t("pptx.record.cameo")) : void 0;
        const live = liveTarget(scope);
        if (!live) {
          dialog.close();
          return;
        }
        if (reset && element) {
          live.commitSlides?.(
            live.slides.map((slide, index) => {
              if (scope === "current" && index !== live.slideIndex || !slideOperations.containsCameraClip(slide.elements))
                return slide;
              const elements = slideOperations.removeCameraClips(slide.elements);
              if (!chunkYKJD2CKV_cjs.slideHasCameo(slide)) elements.push({ ...element, id: chunkAG5KC57I_cjs.generateElementId() });
              return { ...slide, elements, isDirty: true };
            })
          );
        } else if (element && scope === "current") live.insert(element);
        else if (element) {
          live.commitSlides?.(
            live.slides.map(
              (slide) => chunkYKJD2CKV_cjs.slideHasCameo(slide) ? slide : {
                ...slide,
                isDirty: true,
                elements: [...slide.elements, { ...element, id: chunkAG5KC57I_cjs.generateElementId() }]
              }
            )
          );
        } else
          live.commitSlides?.(
            slideOperations.clearSlideTimings(live.slides, scope === "current" ? live.slideIndex : void 0)
          );
      } catch {
        const error = doc.createElement("p");
        error.setAttribute("role", "alert");
        error.textContent = t("pptx.graphic.insertFailed");
        dialog.append(error);
        return;
      } finally {
        busy = false;
      }
      dialog.close();
    });
    dialog.append(button, " ");
  }
  if (cameo) {
    const record = doc.createElement("button");
    record.type = "button";
    record.textContent = t("pptx.record.cameraClip");
    record.addEventListener("click", () => {
      if (busy) return;
      const live = target();
      dialog.close();
      if (live?.slides === initial.slides && live.slideIndex === initial.slideIndex) {
        recordCameraClip(host2, live, target, t);
      }
    });
    dialog.append(record);
  }
  dialog.show();
}

// src/pptx/index.ts
registerPptxWebControls();

Object.defineProperty(exports, "resolvePdfTextFont", {
  enumerable: true,
  get: function () { return write.resolvePdfTextFont; }
});
exports.CONTEXT_MENU_EDITOR_LAYER = CONTEXT_MENU_EDITOR_LAYER;
exports.CONTEXT_MENU_PRESENTATION_LAYER = CONTEXT_MENU_PRESENTATION_LAYER;
exports.GIF_POST_CAPTURE_MAX_SIDE = GIF_POST_CAPTURE_MAX_SIDE;
exports.HOME_LAUNCHER_GROUPS = HOME_LAUNCHER_GROUPS;
exports.HOME_LAUNCHER_SECTIONS = HOME_LAUNCHER_SECTIONS;
exports.NOTES_BORDER_WIDTH = NOTES_BORDER_WIDTH;
exports.NOTES_CONTINUATION_HEADER_SIZE = NOTES_CONTINUATION_HEADER_SIZE;
exports.NOTES_FONT_SIZE = NOTES_FONT_SIZE;
exports.NOTES_GAP = NOTES_GAP;
exports.NOTES_LINE_HEIGHT = NOTES_LINE_HEIGHT;
exports.NOTES_MARGIN = NOTES_MARGIN;
exports.NOTES_PAGE_H = NOTES_PAGE_H;
exports.NOTES_PAGE_W = NOTES_PAGE_W;
exports.NOTES_SLIDE_FRACTION = NOTES_SLIDE_FRACTION;
exports.PDF_EXPORT_NOTICE_CODE = PDF_EXPORT_NOTICE_CODE;
exports.PDF_EXPORT_NOTICE_ID = PDF_EXPORT_NOTICE_ID;
exports.PDF_EXPORT_REPORT_PREFIX = PDF_EXPORT_REPORT_PREFIX;
exports.PDF_SLIDES_PAGE_HEIGHT_PT = PDF_SLIDES_PAGE_HEIGHT_PT;
exports.PDF_SLIDES_PAGE_WIDTH_PT = PDF_SLIDES_PAGE_WIDTH_PT;
exports.PNG_COLOR_TYPE_RGBA = PNG_COLOR_TYPE_RGBA;
exports.PNG_SIGNATURE = PNG_SIGNATURE;
exports.PREVIEW_THUMBNAIL_COUNT = PREVIEW_THUMBNAIL_COUNT;
exports.PRINT_FONTS_WAIT_MS = PRINT_FONTS_WAIT_MS;
exports.PRINT_FRAME_FALLBACK_TTL_MS = PRINT_FRAME_FALLBACK_TTL_MS;
exports.PRINT_WINDOW_LOAD_FALLBACK_MS = PRINT_WINDOW_LOAD_FALLBACK_MS;
exports.RASTER_STRATEGY_FALLBACK_WARNING = RASTER_STRATEGY_FALLBACK_WARNING;
exports.RGBA_BYTES_PER_PIXEL = RGBA_BYTES_PER_PIXEL;
exports.SAVE_FAILED_TOAST = SAVE_FAILED_TOAST;
exports.SAVE_FAILED_TOAST_CODE = SAVE_FAILED_TOAST_CODE;
exports.THREE_VIEW_EVENTS = THREE_VIEW_EVENTS;
exports.VIDEO_MIME_CANDIDATES = VIDEO_MIME_CANDIDATES;
exports.VideoExportUnsupportedError = VideoExportUnsupportedError;
exports.applyChart3DDrag = applyChart3DDrag;
exports.applyChart3DSelect = applyChart3DSelect;
exports.assemblePng = assemblePng;
exports.attachRibbonOverflow = attachRibbonOverflow;
exports.buildDeckJson = buildDeckJson;
exports.buildIdatChunk = buildIdatChunk;
exports.buildIendChunk = buildIendChunk;
exports.buildIhdrChunk = buildIhdrChunk;
exports.buildNotesPdfBytes = buildNotesPdfBytes;
exports.buildNotesTextStream = buildNotesTextStream;
exports.buildOutlinePrintJobDocument = buildOutlinePrintJobDocument;
exports.buildPngChunk = buildPngChunk;
exports.buildPrintDocument = buildPrintDocument;
exports.buildPrintStyleSheet = buildPrintStyleSheet;
exports.buildRasterPrintJobDocument = buildRasterPrintJobDocument;
exports.buildSlidesPdfBytes = buildSlidesPdfBytes;
exports.buildTiledSlidesPdfBytes = buildTiledSlidesPdfBytes;
exports.buildVectorPrintJobDocument = buildVectorPrintJobDocument;
exports.calculateContinuationPageMaxLines = calculateContinuationPageMaxLines;
exports.calculateNotesPageLayout = calculateNotesPageLayout;
exports.canCopyImageToClipboard = canCopyImageToClipboard;
exports.canvasToJpegData = canvasToJpegData;
exports.chartThreeViewSpec = chartThreeViewSpec;
exports.choosePdfExportSelection = choosePdfExportSelection;
exports.clampGifDimensions = clampGifDimensions;
exports.clampScaleToCanvas = clampScaleToCanvas;
exports.combineTileRowPixels = combineTileRowPixels;
exports.computeAllNotesPages = computeAllNotesPages;
exports.computeNotesPageLayout = computeNotesPageLayout;
exports.contextMenuViewItems = contextMenuViewItems;
exports.copyPngToClipboard = copyPngToClipboard;
exports.crc32 = crc32;
exports.createProgressiveSlidePreview = createProgressiveSlidePreview;
exports.dataUrlToBlob = dataUrlToBlob;
exports.deckJsonFileName = deckJsonFileName;
exports.deliverPresentationResult = deliverPresentationResult;
exports.deliverSavedPresentation = deliverSavedPresentation;
exports.downloadBlob = downloadBlob;
exports.downloadDataUrl = downloadDataUrl;
exports.elementPictureFilename = elementPictureFilename;
exports.encodeGif = encodeGif;
exports.encodePngFromPixels = encodePngFromPixels;
exports.encodePngFromRowBands = encodePngFromRowBands;
exports.escapePdfText = escapePdfText;
exports.escapeXml = escapeXml;
exports.exportDeckJson = exportDeckJson;
exports.exportSlidesVectorPdf = exportSlidesVectorPdf;
exports.filterPixelBlock = filterPixelBlock;
exports.filterRowNone = filterRowNone;
exports.finishPrintWindow = finishPrintWindow;
exports.frameSlideSvg = frameSlideSvg;
exports.getNotesPrintableArea = getNotesPrintableArea;
exports.groupTilesByRow = groupTilesByRow;
exports.handleThreeViewChartEvent = handleThreeViewChartEvent;
exports.hasPdfApproximations = hasPdfApproximations;
exports.homeLaunchers = homeLaunchers;
exports.isChart3DViewEnabled = isChart3DViewEnabled;
exports.isCleanAfterSave = isCleanAfterSave;
exports.isSafeSvgMarkup = isSafeSvgMarkup;
exports.measureExportRoot = measureExportRoot;
exports.mergeSegments = mergeSegments;
exports.msToFrameDelayCs = msToFrameDelayCs;
exports.openOrDownloadPayload = openOrDownloadPayload;
exports.openPendingPrintWindow = openPendingPrintWindow;
exports.openPrintWindow = openPrintWindow;
exports.openUrlInNewTab = openUrlInNewTab;
exports.pdfDiagnosticMessage = pdfDiagnosticMessage;
exports.pdfExportNoticeToast = pdfExportNoticeToast;
exports.pdfExportSummaryParts = pdfExportSummaryParts;
exports.pickVideoRecordingFormat = pickVideoRecordingFormat;
exports.placeTileOnPage = placeTileOnPage;
exports.planGifFrames = planGifFrames;
exports.planPrintJob = planPrintJob;
exports.presentationSaveMimeType = presentationSaveMimeType;
exports.presentationSavedFormat = presentationSavedFormat;
exports.presentationViewItems = presentationViewItems;
exports.printHtmlDocument = printHtmlDocument;
exports.printJobRasterFallback = printJobRasterFallback;
exports.printNeedsWindow = printNeedsWindow;
exports.printWhenFontsReady = printWhenFontsReady;
exports.printWhenLoaded = printWhenLoaded;
exports.rasterizeElement = rasterizeElement;
exports.rasterizeElementClampedToCanvas = rasterizeElementClampedToCanvas;
exports.rasterizeElementTiledToCanvas = rasterizeElementTiledToCanvas;
exports.rasterizeElementTiles = rasterizeElementTiles;
exports.rasterizeElementToDataUrl = rasterizeElementToDataUrl;
exports.reflowRibbon = reflowRibbon;
exports.registerPptxWebControls = registerPptxWebControls;
exports.requireVideoRecordingFormat = requireVideoRecordingFormat;
exports.resolveChartThreeViewSpec = resolveChartThreeViewSpec;
exports.resolveExportBaseName = resolveExportBaseName;
exports.resolveExportCaptureDecision = resolveExportCaptureDecision;
exports.resolveSmartArtThreeViewSpec = resolveSmartArtThreeViewSpec;
exports.ribbonTab = ribbonTab;
exports.ribbonTabButtons = ribbonTabButtons;
exports.runPdfExport = runPdfExport;
exports.runRecordRibbonAction = runRecordRibbonAction;
exports.sanitizeCssDeclaration = sanitizeCssDeclaration;
exports.sanitizeDownloadFilename = sanitizeDownloadFilename;
exports.sanitizeOrientation = sanitizeOrientation;
exports.sanitizePixelDimension = sanitizePixelDimension;
exports.saveElementAsPicture = saveElementAsPicture;
exports.saveFailureMessage = saveFailureMessage;
exports.savedPresentationRevision = savedPresentationRevision;
exports.slideClipboardLabels = slideClipboardLabels;
exports.slidePaneViewItems = slidePaneViewItems;
exports.smartArtTextPaneLabels = smartArtTextPaneLabels;
exports.smartArtThreeViewSpec = smartArtThreeViewSpec;
exports.summarizePdfExport = summarizePdfExport;
exports.svgToDataUrl = svgToDataUrl;
exports.threeViewStateOf = threeViewStateOf;
exports.uniformZoomOf = uniformZoomOf;
exports.untransformExportClone = untransformExportClone;
exports.videoContainerOf = videoContainerOf;
exports.videoFileName = videoFileName;
exports.videoFormatOf = videoFormatOf;
exports.withSaveFailureToast = withSaveFailureToast;
exports.withoutScriptPolicy = withoutScriptPolicy;
exports.wrapNotesText = wrapNotesText;
