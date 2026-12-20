import { pictureDialog } from './chunk-NYXZ253T.mjs';
import { defineSmartArtPicker } from './chunk-RYLQXMMA.mjs';
import { canEditPicture } from './chunk-KCCUHRXU.mjs';
import './chunk-TR3UU5CV.mjs';
import { preloadSmartArtBuiltinLayouts, smartArtLayoutNameKey } from './chunk-MPAGKGIO.mjs';
import { generateElementId } from './chunk-HNJKP3OP.mjs';
import './chunk-6DMH3WXC.mjs';
import './chunk-JZP2EHXC.mjs';
import './chunk-DR6UF2LR.mjs';
import './chunk-BTTTFDZY.mjs';
import './chunk-SC6PWKD6.mjs';
import './chunk-YHPDOBDI.mjs';
import './chunk-FAW74UET.mjs';
import { canInteractWithElement } from './chunk-X6TKO7DN.mjs';
import './chunk-URZGBAH5.mjs';
import './chunk-MENDPAXT.mjs';
import './chunk-VQJFX45U.mjs';
import './chunk-G5NEBI7N.mjs';
import './chunk-DQJVHXLR.mjs';
import { isDirectPicture } from 'ooxml-core/pptx';

function slideOf(slides, id) {
  const index = slides.findIndex((slide) => slide.elements.some((element) => element.id === id));
  return index < 0 ? void 0 : { index, slide: slides[index] };
}
function pictureLayoutTargets(slide, primary, selectedIds) {
  const ids = new Set(selectedIds?.length ? selectedIds : [primary.id]);
  ids.add(primary.id);
  return slide.elements.filter(
    (element) => ids.has(element.id) && isDirectPicture(element) && canEditPicture(element) && canInteractWithElement(element, "changeShapeType")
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
  defineSmartArtPicker(doc.defaultView.customElements);
  const picker = doc.createElement("office-ui-smartart-picker");
  picker.itemsEditor = false;
  const title = text("pptx.pictureFormat.layout", "Picture Layout");
  const dialog = pictureDialog(context, title, () => void apply(), {
    apply: text("pptx.common.ok", "OK")
  });
  dialog.body.prepend(picker);
  dialog.status.textContent = text("pptx.pictureFormat.processing", "Processing picture\u2026");
  dialog.show();
  const library = await preloadSmartArtBuiltinLayouts();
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
    label: text(smartArtLayoutNameKey(entry.title), entry.title),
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
      id: generateElementId(),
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

export { choosePictureLayout, pictureLayoutTargets, replacePicturesWithDiagram };
