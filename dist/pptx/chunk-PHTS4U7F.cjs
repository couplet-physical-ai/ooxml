'use strict';

var chunkGSZCPUCF_cjs = require('./chunk-GSZCPUCF.cjs');
var chunkGLPYTOQG_cjs = require('./chunk-GLPYTOQG.cjs');
var chunkH2E3V352_cjs = require('./chunk-H2E3V352.cjs');

// src/pptx/web-components/picture-dialog-frame.ts
function pictureDialog(context, title, apply, options = {}) {
  const { host, text, signal } = context;
  const doc = host.ownerDocument;
  const body = doc.createElement("div");
  body.style.cssText = "display:grid;gap:12px";
  const status = doc.createElement("div");
  status.setAttribute("role", "status");
  body.append(status);
  const frame = chunkH2E3V352_cjs.createInsertDialogFrame(host, body, apply, context.cancel);
  frame.dialog.dataset.pictureDialog = "";
  signal.addEventListener(
    "abort",
    () => {
      frame.dialog.close();
      frame.dialog.remove();
    },
    { once: true }
  );
  const sync = (ready, action = options.apply ?? text("pptx.common.apply", "Apply")) => frame.sync(
    title,
    text("pptx.common.close", "Close"),
    options.cancel ?? text("pptx.common.cancel", "Cancel"),
    action,
    ready
  );
  return {
    body,
    status,
    sync,
    show() {
      sync(false);
      frame.dialog.show();
    },
    fail() {
      status.textContent = text(
        "pptx.pictureFormat.failed",
        "This picture could not be processed."
      );
      sync(false);
    },
    close: context.cancel
  };
}
function pictureField(control, label) {
  const field = control.ownerDocument.createElement("label");
  field.style.cssText = "display:flex;align-items:center;gap:8px";
  if (control.matches("office-ui-select, office-ui-checkbox"))
    control.setAttribute("aria-label", label);
  if (control.matches("office-ui-checkbox")) field.append(control, label);
  else field.append(label, control);
  return field;
}
function commitPicture(context, patch) {
  const state = context.state();
  if (context.signal.aborted || !state?.editable || state.element !== context.picture || !chunkGSZCPUCF_cjs.canEditPicture(context.picture))
    return false;
  state.patch(context.picture.id, patch);
  return true;
}
async function pictureSource(context, picture, original = false) {
  const path = original ? picture.originalPicturePath : picture.imagePath;
  const available = original ? picture.originalPictureData : picture.imageData;
  const packagePart = path && !/^(?:[a-z][a-z\d+.-]*:|\/\/)/iu.test(path) && /\.(?:png|jpe?g)$/iu.test(path);
  const source = available || packagePart && await context.state()?.loadImage?.(path);
  if (!source) throw new Error("Picture source is unavailable");
  return chunkGLPYTOQG_cjs.localPictureBlob(source, context.signal);
}

exports.commitPicture = commitPicture;
exports.pictureDialog = pictureDialog;
exports.pictureField = pictureField;
exports.pictureSource = pictureSource;
