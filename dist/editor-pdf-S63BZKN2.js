import { collectLocalFontFiles } from './chunk-UD6PDPQN.js';
import { exportDocxPdf } from './chunk-CXLEF4KP.js';
import { editorPageStatus } from './chunk-CY25UOY3.js';
import { currentModel } from './chunk-463Q2PDG.js';
import { docToModel } from './chunk-K4FGM2B5.js';
import './chunk-FYS4BTHB.js';
import './chunk-PHLBU5RE.js';
import './chunk-SJPO6FLV.js';
import './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import './chunk-QGWYIPRI.js';
import './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import { mergePdfFonts } from './chunk-XI5HL4OA.js';
import './chunk-NAKEBNZ7.js';
import './chunk-IQYJ42MR.js';
import './chunk-47WTSTKU.js';
import './chunk-XGNGEFUC.js';
import './chunk-MZW4NEOO.js';

// src/docx/pdf/browser-picture-decoder.ts
async function decodePictureInBrowser(bytes, contentType) {
  if (typeof createImageBitmap != "function" || typeof document > "u") return;
  let bitmap;
  try {
    bitmap = await createImageBitmap(new Blob([new Uint8Array(bytes)], { type: contentType }));
  } catch {
    return;
  }
  try {
    let scale = Math.min(1, 4096 / Math.max(bitmap.width, bitmap.height)), width = Math.max(1, Math.round(bitmap.width * scale)), height = Math.max(1, Math.round(bitmap.height * scale)), canvas = document.createElement("canvas");
    canvas.width = width, canvas.height = height;
    let context = canvas.getContext("2d");
    return context ? (context.drawImage(bitmap, 0, 0, width, height), { width, height, rgba: context.getImageData(0, 0, width, height).data }) : void 0;
  } finally {
    bitmap.close();
  }
}

// src/docx/pdf/selection-model.ts
function selectionModel(state, model) {
  let { from, to, empty } = state.selection;
  if (empty) return;
  let doc = state.doc.cut(from, to);
  if (!(!doc.childCount || !doc.textContent.trim() && !hasLeaf(doc)))
    return docToModel(doc, model);
}
function hasLeaf(doc) {
  let found = false;
  return doc.descendants((node) => found ? false : (node.isLeaf && !node.isText && (found = true), !found)), found;
}

// src/docx/pdf/editor-pdf.ts
async function editorPdf(core, options = {}) {
  let { pages, ...rest } = options, model = currentModel(core), range;
  if (pages === "current") {
    let status = editorPageStatus(core);
    if (!status) throw new RangeError("The current page is only known in Print Layout.");
    range = { from: status.current, to: status.current };
  } else if (pages === "selection") {
    let state = core.view?.state, selected = state ? selectionModel(state, model) : void 0;
    if (!selected) throw new RangeError("There is no selection to export.");
    model = selected;
  } else range = pages;
  let media = (partName) => core.loaded?.media?.get(partName) ?? core.inserts.pendingMedia.get(partName)?.bytes, host = await core.hostFonts.pdfFonts(), fonts = options.fonts ? mergePdfFonts(options.fonts, host) : mergePdfFonts(
    host,
    typeof document > "u" ? [] : await collectLocalFontFiles(document)
  );
  return exportDocxPdf(model, {
    decodePicture: decodePictureInBrowser,
    ...rest,
    ...range ? { pages: range } : {},
    fonts,
    media
  });
}

export { editorPdf };
