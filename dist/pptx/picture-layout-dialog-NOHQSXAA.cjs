'use strict';

var chunkPHTS4U7F_cjs = require('./chunk-PHTS4U7F.cjs');
var chunkO774OA4W_cjs = require('./chunk-O774OA4W.cjs');
var chunkGSZCPUCF_cjs = require('./chunk-GSZCPUCF.cjs');
require('./chunk-GLPYTOQG.cjs');
var chunkRAJSISPT_cjs = require('./chunk-RAJSISPT.cjs');
var chunkAG5KC57I_cjs = require('./chunk-AG5KC57I.cjs');
require('./chunk-H2E3V352.cjs');
require('./chunk-WICUYWD3.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-YKQC6SDC.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
require('./chunk-JUW2EXXO.cjs');
require('./chunk-23WEOWLT.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-FI2ATACZ.cjs');
require('./chunk-3CBZLIWH.cjs');
var pptx = require('ooxml-core/pptx');

function slideOf(slides, id) {
  const index = slides.findIndex((slide) => slide.elements.some((element) => element.id === id));
  return index < 0 ? void 0 : { index, slide: slides[index] };
}
function pictureLayoutTargets(slide, primary, selectedIds) {
  const ids = new Set(selectedIds?.length ? selectedIds : [primary.id]);
  ids.add(primary.id);
  return slide.elements.filter(
    (element) => ids.has(element.id) && pptx.isDirectPicture(element) && chunkGSZCPUCF_cjs.canEditPicture(element) && chunkPOUQZENC_cjs.canInteractWithElement(element, "changeShapeType")
  );
}
function replacePicturesWithDiagram(elements, pictures, diagram) {
  const ids = new Set(pictures.map((picture) => picture.id));
  const last = elements.reduce((top, element, index) => ids.has(element.id) ? index : top, -1);
  return elements.flatMap(
    (element, index) => index === last ? [diagram] : ids.has(element.id) ? [] : [element]
  );
}
async function choosePictureLayout(context) {
  const { host, text, signal, picture } = context;
  const doc = host.ownerDocument;
  chunkO774OA4W_cjs.defineSmartArtPicker(doc.defaultView.customElements);
  const picker = doc.createElement("office-ui-smartart-picker");
  picker.itemsEditor = false;
  const title = text("pptx.pictureFormat.layout", "Picture Layout");
  const dialog = chunkPHTS4U7F_cjs.pictureDialog(context, title, () => void apply(), {
    apply: text("pptx.common.ok", "OK")
  });
  dialog.body.prepend(picker);
  dialog.status.textContent = text("pptx.pictureFormat.processing", "Processing picture\u2026");
  dialog.show();
  const library = await chunkRAJSISPT_cjs.preloadSmartArtBuiltinLayouts();
  if (signal.aborted) return;
  if (!library) {
    dialog.fail();
    return;
  }
  dialog.status.textContent = "";
  picker.categories = [{ id: "picture", label: title }];
  picker.layouts = library.listPictureLayouts().map((entry) => ({
    id: entry.id,
    category: "picture",
    label: text(chunkRAJSISPT_cjs.smartArtLayoutNameKey(entry.title), entry.title),
    family: entry.category === "picture" ? "list" : entry.category
  }));
  picker.labels = {
    categories: title,
    layouts: text("pptx.insertSmartArt.layouts", "SmartArt layouts")
  };
  const ready = () => dialog.sync(Boolean(picker.value.layout));
  picker.addEventListener("office-smartart-change", ready);
  picker.addEventListener("office-smartart-activate", () => void apply());
  ready();
  async function apply() {
    const layoutId = picker.value.layout;
    const state = context.state();
    const slides = state?.slides;
    const found = slides && slideOf(slides, picture.id);
    if (!layoutId || !library || !state?.editable || !state.updateSlides || !found) {
      dialog.fail();
      return;
    }
    dialog.sync(false);
    const targets = pictureLayoutTargets(found.slide, picture, state.selectedIds);
    const imageUrls = /* @__PURE__ */ new Map();
    for (const target of targets) {
      if (target.imageData || !target.imagePath) continue;
      const url = await state.loadImage?.(target.imagePath);
      if (url) imageUrls.set(target.id, url);
    }
    if (signal.aborted) return;
    const diagram = await library.pictureLayoutSmartArt(targets, layoutId, {
      id: chunkAG5KC57I_cjs.generateElementId(),
      imageUrls
    });
    if (signal.aborted) return;
    if (typeof diagram === "string") {
      dialog.fail();
      return;
    }
    const slideId = found.slide.id;
    state.updateSlides(
      (current) => current.map(
        (slide) => slide.id === slideId ? { ...slide, elements: replacePicturesWithDiagram(slide.elements, targets, diagram) } : slide
      )
    );
    dialog.close();
  }
}

exports.choosePictureLayout = choosePictureLayout;
exports.pictureLayoutTargets = pictureLayoutTargets;
exports.replacePicturesWithDiagram = replacePicturesWithDiagram;
