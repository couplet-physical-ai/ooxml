import { canReplaceImage, editableTargets, locatePicture, sourceAttrs, showRefusal } from './chunk-AGA6RDYI.js';
import { readBytes, pictureSize } from './chunk-MXVJ7MH6.js';
import { selectedPicturePos, pictureOf } from './chunk-2AZB2GWX.js';
import './chunk-SSC5GBMW.js';
import './chunk-QGWYIPRI.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import { replacePictureImage } from 'ooxml-core/docx';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { RASTER_IMAGE_LIMITS, inspectRasterImage } from 'ooxml-core/drawingml';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';

async function readReplacement(source, locale) {
  if (source.size > RASTER_IMAGE_LIMITS.maxImageBytes)
    throw new Error(translate(locale, "The picture is too large to use."));
  let bytes = await readBytes(source), info;
  try {
    info = inspectRasterImage(bytes);
  } catch {
    throw new Error(translate(locale, "Choose a PNG, JPEG or GIF picture."));
  }
  let drawn = await pictureSize(new Blob([bytes.slice()], { type: info.mimeType }));
  return {
    part: { bytes, contentType: info.mimeType },
    widthPx: drawn.width || info.pixelWidth,
    heightPx: drawn.height || info.pixelHeight
  };
}
async function changePicture(host, source, chosen = host.view()?.state) {
  let view = host.view();
  if (!view || !chosen || view.isDestroyed) return false;
  let locale = host.locale(), pos = selectedPicturePos(chosen);
  if (pos === void 0 || !view.editable) return false;
  let { doc } = chosen, target = { node: doc.nodeAt(pos), pos }, { node } = target;
  if (!canReplaceImage(node)) return false;
  let refused = async () => (await showRefusal(view, host.protection(), locale), false);
  try {
    if (!editableTargets(chosen, [target]).length) return await refused();
    let next = await readReplacement(source, locale);
    if (host.view() !== view || view.isDestroyed || !view.editable) return !1;
    let at = locatePicture(target, doc, view.state.doc), { selection } = view.state;
    if (at === void 0 || !(selection instanceof NodeSelection) || selection.from !== at)
      return !1;
    if (!editableTargets(view.state, [{ node, pos: at }]).length) return await refused();
    let partName = host.newMediaPartName(next.part.contentType), image = replacePictureImage(pictureOf(node), {
      partName,
      contentType: next.part.contentType,
      widthPx: next.widthPx,
      heightPx: next.heightPx
    });
    host.stageMedia(partName, next.part), host.pendingMedia.set(partName, next.part);
    let history = wordYjsPluginKey.getState(view.state);
    history?.stopCapturing();
    let tr = view.state.tr.setNodeMarkup(at, void 0, {
      ...node.attrs,
      ...sourceAttrs(node),
      partName,
      contentType: image.contentType,
      svgPartName: null,
      widthPx: image.widthPx,
      heightPx: image.heightPx,
      pictureFill: JSON.stringify(image.pictureFill)
    });
    view.dispatch(closeHistory(tr));
    let shown;
    return view.state.doc.descendants((child, childPos) => (child.attrs.partName === partName && (shown = childPos), shown === void 0)), shown === void 0 ? await refused() : (view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, shown))), history?.stopCapturing(), host.refresh?.(), !0);
  } catch (cause) {
    return host.reportError(cause instanceof Error ? cause : new Error(String(cause))), false;
  }
}
async function clipboardPicture() {
  let items = await navigator.clipboard?.read?.() ?? [];
  for (let item of items) {
    let type = item.types.find((t) => /^image\/(png|jpeg|gif)$/.test(t));
    if (type) return item.getType(type);
  }
}
async function changePictureFromClipboard(host, chosen = host.view()?.state) {
  let blob;
  try {
    blob = await clipboardPicture();
  } catch (cause) {
    return host.reportError(cause instanceof Error ? cause : new Error(String(cause))), false;
  }
  return blob ? changePicture(host, blob, chosen) : (host.reportError(new Error(translate(host.locale(), "The clipboard has no picture."))), false);
}

export { changePicture, changePictureFromClipboard, clipboardPicture, readReplacement };
