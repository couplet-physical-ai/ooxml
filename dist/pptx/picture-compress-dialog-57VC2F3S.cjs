'use strict';

var chunkPHTS4U7F_cjs = require('./chunk-PHTS4U7F.cjs');
var chunkGSZCPUCF_cjs = require('./chunk-GSZCPUCF.cjs');
var chunkGLPYTOQG_cjs = require('./chunk-GLPYTOQG.cjs');
require('./chunk-H2E3V352.cjs');
var chunkANJCNHMY_cjs = require('./chunk-ANJCNHMY.cjs');
var chunkQEUPLALE_cjs = require('./chunk-QEUPLALE.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-YKQC6SDC.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
var pptx = require('ooxml-core/pptx');

var MAX_BATCH_PICTURES = 200;
var MAX_BATCH_OUTPUT_BYTES = 64 * 1024 * 1024;
function* picturesIn(elements, depth = 0) {
  for (const element of elements) {
    if (pptx.isDirectPicture(element)) yield element;
    else if (element.type === "group" && depth < 32) yield* picturesIn(element.children, depth + 1);
  }
}
function applyCompression(slides, patches) {
  const edit = (list, depth = 0) => {
    let changed = false;
    const result = list.map((element) => {
      if (element.type === "group" && depth < 32) {
        const children = edit(element.children, depth + 1);
        if (children !== element.children) {
          changed = true;
          return { ...element, children };
        }
      }
      if (pptx.isDirectPicture(element)) {
        const patch = patches.get(element);
        if (patch) {
          changed = true;
          return Object.assign({ ...element }, patch);
        }
      }
      return element;
    });
    return changed ? result : list;
  };
  return slides.map((slide) => {
    const elements = edit(slide.elements);
    return elements === slide.elements ? slide : { ...slide, elements };
  });
}
function compressPictures(context) {
  const { host, picture, text, signal } = context;
  const doc = host.ownerDocument;
  const registry = doc.defaultView.customElements;
  chunkQEUPLALE_cjs.defineSelect(registry);
  chunkANJCNHMY_cjs.defineCheckbox(registry);
  const ppi = doc.createElement("office-ui-select");
  ppi.options = ["330", "220", "150", "96"].map((value) => ({ value, label: value }));
  ppi.value = "150";
  const all = doc.createElement("office-ui-checkbox");
  const crop = doc.createElement("office-ui-checkbox");
  const form = doc.createElement("div");
  form.style.cssText = "display:grid;gap:8px";
  form.append(
    chunkPHTS4U7F_cjs.pictureField(ppi, text("pptx.pictureFormat.resolution", "Resolution (pixels per inch)"))
  );
  if (context.state()?.slides && context.state()?.updateSlides) {
    form.append(
      chunkPHTS4U7F_cjs.pictureField(
        all,
        text("pptx.pictureFormat.allPictures", "All pictures in this presentation")
      )
    );
  }
  form.append(
    chunkPHTS4U7F_cjs.pictureField(crop, text("pptx.pictureFormat.deleteCrop", "Delete cropped areas of pictures"))
  );
  let done = false;
  const dialog = chunkPHTS4U7F_cjs.pictureDialog(
    context,
    text("pptx.pictureFormat.compress", "Compress Pictures"),
    () => {
      if (done) {
        dialog.close();
        return;
      }
      dialog.sync(false);
      ppi.disabled = all.disabled = crop.disabled = true;
      dialog.status.textContent = text("pptx.pictureFormat.processing", "Processing picture\u2026");
      void apply().catch(dialog.fail);
    }
  );
  dialog.body.prepend(form);
  dialog.show();
  dialog.sync(true);
  async function apply() {
    const snapshot = context.state();
    const slides = all.checked ? snapshot?.slides : void 0;
    const candidates = slides ? slides.flatMap((slide) => [...picturesIn(slide.elements)]) : [picture];
    const patches = /* @__PURE__ */ new Map();
    const worker = chunkGLPYTOQG_cjs.createPictureWorker(signal);
    let saved = 0;
    let updatedBytes = 0;
    let skipped = 0;
    try {
      for (let index = 0; index < candidates.length; index++) {
        signal.throwIfAborted();
        const entry = candidates[index];
        if (!entry || !chunkGSZCPUCF_cjs.canEditPicture(entry) || !chunkGSZCPUCF_cjs.canProcessPictureRaster(entry) || entry.imageEffects?.backgroundRemoval || entry.imageEffects?.prerenderedCorrections || entry.imageEffects?.artisticPrerenderedEffect || index >= MAX_BATCH_PICTURES || updatedBytes >= MAX_BATCH_OUTPUT_BYTES) {
          skipped++;
          continue;
        }
        try {
          const source = await chunkPHTS4U7F_cjs.pictureSource(context, entry);
          await worker.open(source);
          const result = await worker.send({
            kind: "compress",
            options: {
              width: entry.width,
              height: entry.height,
              ppi: Number(ppi.value),
              crop: [
                entry.cropLeft ?? 0,
                entry.cropTop ?? 0,
                entry.cropRight ?? 0,
                entry.cropBottom ?? 0
              ],
              deleteCrop: crop.checked && chunkPOUQZENC_cjs.canInteractWithElement(entry, "crop") && entry.tileScaleX === void 0 && entry.tileScaleY === void 0
            }
          });
          if (result.kind !== "compressed") throw new Error("Picture compression failed");
          if (!result.deletedCrop && result.image.size >= source.size) continue;
          if (updatedBytes + result.image.size > MAX_BATCH_OUTPUT_BYTES) {
            skipped++;
            continue;
          }
          const data = await chunkGLPYTOQG_cjs.pictureDataUrl(result.image);
          patches.set(entry, {
            ...pptx.replacePicturePatch(data),
            ...result.deletedCrop && pptx.clearPictureCrop()
          });
          updatedBytes += result.image.size;
          saved += source.size - result.image.size;
        } catch {
          skipped++;
        }
      }
    } finally {
      worker.close();
    }
    signal.throwIfAborted();
    const current = context.state();
    if (!current?.editable || current.element !== picture) {
      dialog.fail();
      return;
    }
    if (slides) {
      if (!current.updateSlides || current.slides !== slides) {
        dialog.fail();
        return;
      }
      if (patches.size) current.updateSlides((latest) => applyCompression(latest, patches));
    } else {
      const patch = patches.get(picture);
      if (patch && !chunkPHTS4U7F_cjs.commitPicture(context, patch)) {
        dialog.fail();
        return;
      }
    }
    done = true;
    form.hidden = true;
    const format = new Intl.NumberFormat(doc.documentElement.lang || void 0);
    dialog.status.textContent = [
      text("pptx.pictureFormat.bytesSaved", "Picture bytes saved"),
      format.format(saved),
      "\xB7",
      text("pptx.pictureFormat.picturesSkipped", "Pictures skipped"),
      format.format(skipped)
    ].join(" ");
    dialog.sync(true, text("pptx.common.ok", "OK"));
  }
}

exports.compressPictures = compressPictures;
