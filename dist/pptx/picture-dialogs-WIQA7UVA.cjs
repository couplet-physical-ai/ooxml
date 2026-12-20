'use strict';

var chunkPHTS4U7F_cjs = require('./chunk-PHTS4U7F.cjs');
require('./chunk-GSZCPUCF.cjs');
var chunkEAZ7FO4E_cjs = require('./chunk-EAZ7FO4E.cjs');
var chunkGLPYTOQG_cjs = require('./chunk-GLPYTOQG.cjs');
require('./chunk-H2E3V352.cjs');
var chunkQEUPLALE_cjs = require('./chunk-QEUPLALE.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-POUQZENC.cjs');
require('./chunk-TZF262D7.cjs');
var chunkJLG4BMIR_cjs = require('./chunk-JLG4BMIR.cjs');
require('./chunk-3CBZLIWH.cjs');
var pptx = require('ooxml-core/pptx');

function runPictureDialog(action, context) {
  switch (action) {
    case "changePicture":
      changePicture(context);
      break;
    case "resetPicture":
    case "resetSize":
      void resetPicture(context, action === "resetSize");
      break;
    case "border":
      editPictureBorder(context);
      break;
    case "compress":
      void import('./picture-compress-dialog-57VC2F3S.cjs').then(({ compressPictures }) => {
        if (!context.signal.aborted) compressPictures(context);
      }, context.cancel);
      break;
    case "layout":
      void import('./picture-layout-dialog-NOHQSXAA.cjs').then(({ choosePictureLayout }) => {
        if (!context.signal.aborted) void choosePictureLayout(context);
      }, context.cancel);
      break;
    case "removeBackground":
      void import('./picture-removal-dialog-IQEO35DF.cjs').then(({ removePictureBackground }) => {
        if (!context.signal.aborted) removePictureBackground(context);
      }, context.cancel);
      break;
  }
}
function changePicture(context) {
  const { host, text, signal } = context;
  const input = host.ownerDocument.createElement("input");
  input.type = "file";
  input.accept = "image/png,image/jpeg,.png,.jpg,.jpeg";
  const dialog = chunkPHTS4U7F_cjs.pictureDialog(
    context,
    text("pptx.pictureFormat.changePicture", "Change Picture"),
    () => {
      const file = input.files?.[0];
      if (!file) return;
      dialog.sync(false);
      input.disabled = true;
      void (async () => {
        const worker = chunkGLPYTOQG_cjs.createPictureWorker(signal);
        try {
          const { source } = await worker.open(file);
          const data = await chunkGLPYTOQG_cjs.pictureDataUrl(source);
          const picture = context.picture;
          const removal = picture.imageEffects?.backgroundRemoval;
          const patch = pptx.replacePicturePatch(data);
          if (picture.imageEffects) {
            patch.imageEffects = { ...picture.imageEffects };
            delete patch.imageEffects.artisticPrerenderedEffect;
            delete patch.imageEffects.prerenderedCorrections;
            delete patch.imageEffects.originalImageRelId;
          }
          if (removal) {
            const result = await worker.send({
              kind: "remove",
              marks: {
                foreground: (removal.foregroundMarks ?? []).slice(0, chunkJLG4BMIR_cjs.MAX_PICTURE_MARKS),
                background: (removal.backgroundMarks ?? []).slice(0, chunkJLG4BMIR_cjs.MAX_PICTURE_MARKS)
              },
              preview: false
            });
            if (result.kind !== "removed") throw new Error("Cannot apply background removal");
            Object.assign(
              patch,
              pptx.removePictureBackgroundPatch(
                { ...picture, imageEffects: patch.imageEffects },
                await chunkGLPYTOQG_cjs.pictureDataUrl(result.image),
                data,
                result.removal
              )
            );
          }
          if (chunkPHTS4U7F_cjs.commitPicture(context, patch)) dialog.close();
          else dialog.fail();
        } finally {
          worker.close();
          input.disabled = false;
        }
      })().catch(dialog.fail);
    }
  );
  input.addEventListener("change", () => dialog.sync(Boolean(input.files?.length)));
  dialog.body.prepend(
    chunkPHTS4U7F_cjs.pictureField(input, text("pptx.pictureFormat.chooseRaster", "Choose a PNG or JPEG"))
  );
  dialog.show();
}
async function resetPicture(context, resize) {
  const { text, picture, signal } = context;
  const title = resize ? text("pptx.pictureFormat.resetSize", "Reset Picture & Size") : text("pptx.pictureFormat.resetPicture", "Reset Picture");
  const dialog = chunkPHTS4U7F_cjs.pictureDialog(context, title, () => dialog.close());
  dialog.status.textContent = text("pptx.pictureFormat.processing", "Processing picture\u2026");
  dialog.show();
  try {
    const hasOriginal = Boolean(picture.imageEffects?.backgroundRemoval);
    const source = await chunkPHTS4U7F_cjs.pictureSource(context, picture, hasOriginal);
    signal.throwIfAborted();
    const worker = chunkGLPYTOQG_cjs.createPictureWorker(signal);
    try {
      const { source: validated, width, height } = await worker.open(source);
      const patch = pptx.resetPicturePatch(picture, {
        ...hasOriginal && { original: await chunkGLPYTOQG_cjs.pictureDataUrl(validated) },
        ...resize && { size: { width, height } }
      });
      if (chunkPHTS4U7F_cjs.commitPicture(context, patch)) dialog.close();
      else dialog.fail();
    } finally {
      worker.close();
    }
  } catch {
    dialog.fail();
  }
}
function editPictureBorder(context) {
  const { host, picture, text } = context;
  const doc = host.ownerDocument;
  const color = doc.createElement("input");
  color.type = "color";
  const stroke = picture.shapeStyle?.strokeColor;
  color.value = stroke && /^#[\da-f]{6}$/iu.test(stroke) ? stroke : "#000000";
  const weight = doc.createElement("input");
  weight.type = "number";
  weight.min = "0";
  weight.max = "75";
  weight.step = "any";
  weight.required = true;
  weight.value = String(Math.round((picture.shapeStyle?.strokeWidth || 4 / 3) * 75) / 100);
  chunkQEUPLALE_cjs.defineSelect(doc.defaultView.customElements);
  const dash = doc.createElement("office-ui-select");
  dash.options = chunkEAZ7FO4E_cjs.STROKE_DASH_OPTIONS.filter(({ value }) => value !== "custom").map((option) => ({
    value: option.value,
    label: text(option.i18nKey, option.label)
  }));
  dash.value = picture.shapeStyle?.strokeDash ?? "solid";
  const dialog = chunkPHTS4U7F_cjs.pictureDialog(context, text("pptx.pictureFormat.border", "Picture Border"), () => {
    const selected = chunkEAZ7FO4E_cjs.STROKE_DASH_OPTIONS.find((option) => option.value === dash.value);
    if (!selected || !weight.validity.valid) return;
    if (chunkPHTS4U7F_cjs.commitPicture(
      context,
      pptx.pictureBorderPatch(picture, {
        color: color.value,
        width: weight.valueAsNumber * 4 / 3,
        dash: selected.value
      })
    ))
      dialog.close();
    else dialog.fail();
  });
  weight.addEventListener("input", () => dialog.sync(weight.validity.valid));
  dialog.body.prepend(
    chunkPHTS4U7F_cjs.pictureField(color, text("pptx.pictureFormat.borderColor", "Color")),
    chunkPHTS4U7F_cjs.pictureField(weight, text("pptx.pictureFormat.borderWeight", "Weight (pt)")),
    chunkPHTS4U7F_cjs.pictureField(dash, text("pptx.strokeEffects.strokeDash", "Dashes"))
  );
  dialog.show();
  dialog.sync(true);
}

exports.runPictureDialog = runPictureDialog;
