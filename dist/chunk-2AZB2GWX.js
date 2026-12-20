import { schema } from './chunk-QGWYIPRI.js';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import { drawingWrapOf, formatPicture, setDrawingWrap, setPictureCrop, setPictureShape, cropPictureToAspect } from 'ooxml-core/docx';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { patchPictureEffects } from 'ooxml-core/drawingml';

var VML_CROP_REASON = "Cropping is unavailable for legacy VML pictures.", VML_EDIT_REASON = "This edit is unavailable for legacy VML pictures.", parse = (value) => {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
};
function isPictureNode(node) {
  return !!(node && node.type === schema.nodes.image && node.attrs.partName && !node.attrs.unsupported && !node.attrs.shape && !node.attrs.chart && !node.attrs.diagram && !node.attrs.payload && !node.attrs.textBoxEditable && (node.attrs.vmlFloat || node.attrs.pictureFill || !node.attrs.relId));
}
function selectedPicturePos(state) {
  let { selection } = state;
  return selection instanceof NodeSelection && isPictureNode(selection.node) ? selection.from : void 0;
}
function pictureOf(node) {
  let placement = parse(node.attrs.placement), geometry = parse(node.attrs.geometry), outline = parse(node.attrs.outline), frameFill = parse(node.attrs.frameFill), effects = parse(node.attrs.effects), picture3d = parse(node.attrs.picture3d), inlineEffectExtentPx = parse(
    node.attrs.inlineEffectExtentPx
  );
  return {
    relId: String(node.attrs.relId),
    partName: String(node.attrs.partName),
    contentType: String(node.attrs.contentType),
    widthPx: Number(node.attrs.widthPx),
    heightPx: Number(node.attrs.heightPx),
    // A picture inserted in this session has no source fill yet; it is a plain picture fill.
    pictureFill: parse(node.attrs.pictureFill) ?? {
      kind: "picture"
    },
    ...node.attrs.anchored ? { anchored: true } : {},
    ...node.attrs.vmlFloat === true ? { vmlFloat: true } : {},
    ...node.attrs.vmlPicture === true ? { vmlPicture: true } : {},
    ...placement ? { placement } : {},
    ...geometry ? { geometry } : {},
    ...outline && { outline },
    ...frameFill && { frameFill },
    ...effects && { effects },
    ...picture3d && { picture3d },
    ...inlineEffectExtentPx && { inlineEffectExtentPx }
  };
}
function pictureWrapOf(node) {
  return drawingWrapOf(!!node.attrs.anchored, parse(node.attrs.placement));
}
function applyPicture(view, pos, image) {
  let node = view.state.doc.nodeAt(pos);
  if (!view.editable || !isPictureNode(node)) return false;
  let history = wordYjsPluginKey.getState(view.state);
  history?.stopCapturing();
  let tr = view.state.tr.setNodeMarkup(pos, void 0, {
    ...node.attrs,
    widthPx: image.widthPx,
    heightPx: image.heightPx,
    anchored: !!image.anchored,
    placement: image.placement ? JSON.stringify(image.placement) : null,
    pictureFill: image.pictureFill ? JSON.stringify(image.pictureFill) : null,
    geometry: image.geometry ? JSON.stringify(image.geometry) : null,
    frameFill: image.frameFill ? JSON.stringify(image.frameFill) : null,
    outline: image.outline ? JSON.stringify(image.outline) : null,
    effects: image.effects ? JSON.stringify(image.effects) : null,
    picture3d: image.picture3d ? JSON.stringify(image.picture3d) : null,
    inlineEffectExtentPx: image.inlineEffectExtentPx ? JSON.stringify(image.inlineEffectExtentPx) : null
  });
  return view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos)))), history?.stopCapturing(), true;
}
function formatPictureAt(view, pos, edit) {
  let node = view.state.doc.nodeAt(pos);
  if (!view.editable || !isPictureNode(node) || node.attrs.vmlFloat || node.attrs.vmlPicture)
    return false;
  let next;
  try {
    next = formatPicture(pictureOf(node), edit);
  } catch {
    return false;
  }
  return applyPicture(view, pos, next);
}
function floatOrigin(view, pos) {
  try {
    let picture = view.nodeDOM(pos), $pos = view.state.doc.resolve(pos), paragraph = $pos.depth > 0 ? view.nodeDOM($pos.before()) : null;
    if (!(picture instanceof HTMLElement) || !(paragraph instanceof HTMLElement)) return {};
    let box = paragraph.getBoundingClientRect(), scale = paragraph.offsetWidth ? box.width / paragraph.offsetWidth : 1, offsetXPx = (picture.getBoundingClientRect().left - box.left) / (scale || 1);
    return Number.isFinite(offsetXPx) ? { offsetXPx: Math.max(0, offsetXPx) } : {};
  } catch {
    return {};
  }
}
function setPictureWrap(view, wrap, at) {
  let pos = at ?? selectedPicturePos(view.state), node = pos === void 0 ? void 0 : view.state.doc.nodeAt(pos);
  if (pos === void 0 || !isPictureNode(node) || pictureWrapOf(node) === wrap || node.attrs.vmlFloat && wrap === "inline") return false;
  let origin = node.attrs.anchored ? void 0 : floatOrigin(view, pos);
  return applyPicture(view, pos, setDrawingWrap(pictureOf(node), wrap, origin));
}
function setPictureCropAt(view, pos, crop, size) {
  let node = view.state.doc.nodeAt(pos);
  if (!isPictureNode(node) || node.attrs.vmlFloat && !node.attrs.vmlPicture) return false;
  let cropped = setPictureCrop(pictureOf(node), crop);
  return applyPicture(view, pos, size ? { ...cropped, ...size } : cropped);
}
function setPictureShapeAt(view, pos, preset) {
  let node = view.state.doc.nodeAt(pos);
  return !isPictureNode(node) || node.attrs.vmlFloat || node.attrs.vmlPicture ? false : applyPicture(view, pos, setPictureShape(pictureOf(node), preset));
}
function cropPictureToAspectAt(view, pos, ratio) {
  let node = view.state.doc.nodeAt(pos), [width, height] = ratio.split(":").map(Number);
  return !isPictureNode(node) || node.attrs.vmlFloat && !node.attrs.vmlPicture || !width || !height ? false : applyPicture(view, pos, cropPictureToAspect(pictureOf(node), width, height));
}
function setGraphicsFillAt(view, pos, patch) {
  let node = view.state.doc.nodeAt(pos);
  if (!isPictureNode(node) || !node.attrs.svgPartName) return false;
  let picture = pictureOf(node), fill = picture.pictureFill ?? { kind: "picture" }, effects = patchPictureEffects(fill.effects ?? [], patch);
  return applyPicture(view, pos, { ...picture, pictureFill: { ...fill, effects } });
}
function selectPictureAt(view, target) {
  let dom = target instanceof Element ? target.closest(".dve-picture") : null;
  if (!dom || !view.dom.contains(dom)) return false;
  let pos;
  try {
    pos = view.posAtDOM(dom, 0);
  } catch {
    return false;
  }
  let at = [pos, pos - 1].find((candidate) => isPictureNode(view.state.doc.nodeAt(candidate)));
  if (at === void 0) return false;
  let { selection } = view.state;
  return selection instanceof NodeSelection && selection.from === at || view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, at))), true;
}

export { VML_CROP_REASON, VML_EDIT_REASON, cropPictureToAspectAt, floatOrigin, formatPictureAt, isPictureNode, pictureOf, pictureWrapOf, selectPictureAt, selectedPicturePos, setGraphicsFillAt, setPictureCropAt, setPictureShapeAt, setPictureWrap };
