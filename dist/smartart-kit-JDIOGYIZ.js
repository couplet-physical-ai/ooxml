import { h } from './chunk-ZO2SCGFY.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-TETCYCAV.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-DHWAV7LQ.js';
import { defineSmartArtPicker } from './chunk-NZWQF7EA.js';
export { SmartArtTextPaneController, smartArtColorsGalleryState, smartArtStylesGalleryState } from './chunk-NZWQF7EA.js';
import { defineSmartArt } from './chunk-XYDYVK4J.js';
import './chunk-TTNA77S6.js';
import './chunk-ETPATENI.js';
import './chunk-WC5W64BE.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { previewDiagramLayout, resolveDiagramDrawingStyles } from 'ooxml-core/diagram';
import { drawingSchemeColors } from 'ooxml-core/xlsx';
import { DIAGRAM_INSERT_CATEGORIES, DIAGRAM_INSERT_PRESETS } from 'ooxml-core/diagram/ui';
export { appliedDiagramNativeId, findDiagramNativeColor, findDiagramNativeStyle } from 'ooxml-core/diagram/ui';

var smartArtSchemeColors = drawingSchemeColors, objectCacheStatus = (object) => object.cacheGenerated ? "generated-drawing" : "cached-drawing";
function paintSmartArt(ctx, node, obj, theme, size = {
  w: (obj.anchor.ext?.cx ?? 4572e3) / 9525,
  h: (obj.anchor.ext?.cy ?? 2667e3) / 9525
}, pictureResolver) {
  let doc = node.ownerDocument;
  node.classList.add("xg-smartart");
  let label = obj.name || ctx.t("SmartArt graphic");
  node.setAttribute("role", "img"), node.setAttribute("aria-label", label);
  let notice = ctx.t(obj.notice);
  node.title = notice;
  let cached = obj.diagram?.shapes.length ? obj.diagram : void 0, preview = cached ? void 0 : previewDiagramLayout({
    extentEmu: { width: Math.round(size.w * 9525), height: Math.round(size.h * 9525) },
    nodes: obj.nodes,
    layoutId: obj.layoutId,
    family: obj.layoutFamily,
    colorsId: obj.colorsId,
    source: {
      ...obj.layoutSource,
      ...obj.definitions?.layout ? { layoutXml: obj.definitions.layout } : {},
      ...obj.definitions?.colors ? { colorsXml: obj.definitions.colors } : {},
      ...obj.definitions?.quickStyle ? { quickStyleXml: obj.definitions.quickStyle } : {}
    },
    scheme: smartArtSchemeColors(theme),
    minorFont: theme?.minorFont,
    formatScheme: theme?.formatScheme
  }), rawDrawing = cached ?? preview?.drawing, diagram = rawDrawing ? resolveDiagramDrawingStyles(rawDrawing, theme?.formatScheme) : void 0;
  if (node.dataset.rendering = cached ? objectCacheStatus(obj) : preview?.mode ?? "placeholder", preview?.issues.length && (node.title = [notice, ...preview.issues.map((issue) => `${issue.code}: ${issue.message}`)].join(
    `
`
  )), diagram && diagram.shapes.length) {
    defineSmartArt(doc.defaultView?.customElements);
    let art = doc.createElement("office-ui-smartart");
    art.setAttribute("label", label), art.style.width = "100%", art.style.height = "100%", art.schemeColors = smartArtSchemeColors(theme), art.schemeFonts = theme ? { major: theme.majorFont, minor: theme.minorFont } : {}, pictureResolver && (art.pictureResolver = pictureResolver), art.drawing = {
      ...diagram,
      extentEmu: { width: Math.round(size.w * 9525), height: Math.round(size.h * 9525) }
    }, node.append(art);
  } else {
    node.classList.add("xg-smartart-placeholder");
    let list = h(doc, "ul", "xg-smartart-nodes");
    for (let item of obj.nodes) {
      if (!item.text.trim()) continue;
      let entry = h(doc, "li");
      entry.textContent = item.text, item.parentId && obj.nodes.some((n) => n.id === item.parentId && n.text.trim()) && entry.classList.add("xg-smartart-child"), list.append(entry);
    }
    node.append(list);
  }
  if (cached) return;
  let badge = h(doc, "div", "xg-smartart-notice");
  badge.textContent = ctx.t("Drawn with an approximate layout computed here; not Excel-identical."), badge.title = notice, node.append(badge);
}
function chooseSmartArt(ctx) {
  let doc = ctx.host.ownerDocument;
  defineSmartArtPicker(doc.defaultView?.customElements);
  let picker = doc.createElement("office-ui-smartart-picker");
  picker.className = "xve-smartart-picker";
  let t = (key) => ctx.t(key);
  picker.labels = { categories: t("SmartArt categories"), layouts: t("SmartArt layouts") }, picker.categories = DIAGRAM_INSERT_CATEGORIES.map((category) => ({
    id: category.id,
    label: t(`smartart.category.${category.id}`),
    description: t(`smartart.description.${category.id}`)
  })), picker.layouts = DIAGRAM_INSERT_PRESETS.map((preset) => ({
    id: preset.layout,
    category: preset.category,
    label: t(`smartart.layout.${preset.layout}`),
    family: preset.family
  })), picker.value = { layout: DIAGRAM_INSERT_PRESETS[0]?.layout ?? "", items: [] };
  let chosen = () => DIAGRAM_INSERT_PRESETS.find((entry) => entry.layout === picker.value.layout);
  return showDialog(
    ctx,
    {
      name: "insert-smartart",
      heading: "Choose a SmartArt Graphic",
      wide: true,
      body: picker,
      opened: () => picker.shadowRoot?.querySelector('[role="option"][tabindex="0"]')?.focus(),
      submit: chosen
    },
    (open) => picker.addEventListener("office-smartart-activate", () => {
      chosen() && open.element.querySelector(".xve-btn-primary")?.click();
    })
  );
}

export { chooseSmartArt, paintSmartArt };
