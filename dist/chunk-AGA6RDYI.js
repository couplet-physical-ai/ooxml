import { isPictureNode } from './chunk-2AZB2GWX.js';
import { translate } from './chunk-Z7YCQDRB.js';
import { canReplacePictureImage, pictureSourceMark } from 'ooxml-core/docx';
import { editRestrictionOf, inlineNodeRun, violatesControlLock } from 'ooxml-core/docx/ui';

function refusalReason(protection, locale) {
  let restricted = editRestrictionOf(protection) || protection?.enforced && protection.edit === "forms";
  return translate(
    locale,
    restricted ? "Editing is restricted by document protection" : "Contents cannot be edited"
  );
}
function canReplaceImage(node) {
  let image = isPictureNode(node) && inlineNodeRun(node)?.image;
  return !!(image && canReplacePictureImage(image)) && !node.marks.some((mark) => mark.type.name === "deletion");
}
var sourceAttrs = (node) => pictureSourceMark({
  relId: String(node.attrs.relId ?? ""),
  partName: String(node.attrs.partName),
  ...node.attrs.sourcePartName ? { sourcePartName: String(node.attrs.sourcePartName) } : {}
}), letsThrough = (state, tr) => !violatesControlLock(tr, state) && state.plugins.every((plugin) => plugin.spec.filterTransaction?.call(plugin, tr, state) ?? true);
function editableTargets(state, targets) {
  let probe = (some) => {
    let { tr } = state;
    for (let { pos, node } of some)
      tr.setNodeMarkup(pos, void 0, { ...node.attrs, partName: `${node.attrs.partName}?` });
    return letsThrough(state, tr);
  };
  return !targets.length || probe(targets) ? [...targets] : targets.length === 1 ? [] : targets.filter((target) => probe([target]));
}
function locatePicture({ node, pos }, before, after) {
  if (before === after) return pos;
  let start = before.content.findDiffStart(after.content), end = before.content.findDiffEnd(after.content);
  if (start === null || !end || pos < start) return pos;
  let moved = pos >= end.a ? pos + end.b - end.a : void 0;
  if (moved !== void 0 && moved >= 0 && after.nodeAt(moved) === node) return moved;
  let found = [];
  return after.descendants((child, at) => {
    child === node && found.push(at);
  }), found.length === 1 ? found[0] : void 0;
}
async function showRefusal(view, protection, locale) {
  let { showProtectionNotice } = await import('./protection-notice-JNKPQUMW.js');
  showProtectionNotice(view, refusalReason(protection, locale));
}

export { canReplaceImage, editableTargets, locatePicture, refusalReason, showRefusal, sourceAttrs };
