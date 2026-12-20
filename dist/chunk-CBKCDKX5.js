import { selectedGroupMember, editSelectedMember } from './chunk-IGOO5A6Z.js';
import { defaultDrawingWrap, nextFloatHeight } from './chunk-SSC5GBMW.js';
import { schema } from './chunk-QGWYIPRI.js';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import { placementForWrap, drawingWrapOf, isDirectionalPreset, DEFAULT_DRAWN_SHAPE, newShape } from 'ooxml-core/docx';

var MIN_SIZE = 4, parse = (value) => {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
};
function selectedShape(state) {
  let { selection } = state;
  if (!(selection instanceof NodeSelection) || selection.node.type !== schema.nodes.image)
    return;
  let spec = parse(selection.node.attrs.shape);
  if (!spec) return;
  let placement = parse(selection.node.attrs.placement), member = selectedGroupMember(state);
  return {
    ...member ? { member } : {},
    pos: selection.from,
    spec,
    widthPx: Number(selection.node.attrs.widthPx),
    heightPx: Number(selection.node.attrs.heightPx),
    anchored: !!selection.node.attrs.anchored,
    placement
  };
}
var memberLine = ({ member }) => member.shape?.line ?? member.picture?.outline, solid = (hex) => ({
  kind: "solid",
  color: { kind: "srgb", value: hex.replace("#", "").toUpperCase(), transforms: [] }
});
function apply(view, selected, change) {
  let node = view.state.doc.nodeAt(selected.pos);
  if (!view.editable || !node || !selected.spec.editable && change.anchored === void 0)
    return false;
  let attrs = {
    ...node.attrs,
    ...change.spec ? { shape: JSON.stringify(change.spec) } : {},
    ...change.widthPx !== void 0 ? { widthPx: Math.max(MIN_SIZE, Math.round(change.widthPx)) } : {},
    ...change.heightPx !== void 0 ? { heightPx: Math.max(MIN_SIZE, Math.round(change.heightPx)) } : {},
    ...change.anchored !== void 0 ? { anchored: change.anchored } : {},
    ...change.placement !== void 0 ? { placement: change.placement ? JSON.stringify(change.placement) : null } : {},
    ...change.text ? { textBoxContent: null } : {}
  }, tr = view.state.tr.setNodeMarkup(selected.pos, void 0, attrs);
  return view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, selected.pos)))), true;
}
function setShapeFill(view, value) {
  let selected = selectedShape(view.state);
  if (!selected) return false;
  if (selected.member)
    return !!selected.member.member.shape && editSelectedMember(view, {
      fill: value === "default" ? null : value === "none" ? { kind: "none" } : solid(value)
    });
  let { fill: _old, ...rest } = selected.spec, spec = value === "default" ? rest : { ...rest, fill: value === "none" ? { kind: "none" } : solid(value) };
  return apply(view, selected, { spec });
}
function setShapeOutline(view, value) {
  let selected = selectedShape(view.state);
  if (!selected) return false;
  let { line: old, ...rest } = selected.spec, fill = value === "default" ? void 0 : value === "none" ? { kind: "none" } : solid(value);
  if (selected.member) {
    let line = memberLine(selected.member);
    return value === "default" && !line?.widthEmu && !line?.dash ? editSelectedMember(view, { line: null }) : editSelectedMember(view, { line: { ...line, ...fill ? { fill } : {} } });
  }
  return value === "default" && !old?.widthEmu && !old?.dash ? apply(view, selected, { spec: rest }) : apply(view, selected, {
    spec: { ...rest, line: { ...old, ...fill ? { fill } : {} } }
  });
}
function setShapeWeight(view, points) {
  let selected = selectedShape(view.state);
  if (!selected || !(points > 0)) return false;
  if (selected.member)
    return editSelectedMember(view, {
      line: { ...memberLine(selected.member), widthEmu: Math.round(points * 12700) }
    });
  let line = { ...selected.spec.line, widthEmu: Math.round(points * 12700) };
  return apply(view, selected, { spec: { ...selected.spec, line } });
}
function setShapeText(view, lines) {
  let selected = selectedShape(view.state);
  if (selected?.member)
    return !!selected.member.member.shape && editSelectedMember(view, { text: lines });
  if (!selected?.spec.textEditable) return false;
  let { text: _old, ...rest } = selected.spec;
  return apply(view, selected, {
    spec: lines.some(Boolean) ? { ...rest, text: lines } : rest,
    text: true
  });
}
function setShapeSize(view, widthPx, heightPx) {
  let selected = selectedShape(view.state);
  if (selected?.member) {
    let { box } = selected.member;
    return editSelectedMember(view, {
      box: { ...box, width: widthPx ?? box.width, height: heightPx ?? box.height }
    });
  }
  return selected ? apply(view, selected, {
    ...widthPx !== void 0 ? { widthPx } : {},
    ...heightPx !== void 0 ? { heightPx } : {}
  }) : false;
}
function setShapeWrap(view, wrap) {
  let selected = selectedShape(view.state);
  if (!selected) return false;
  if (wrap === "inline") return apply(view, selected, { anchored: false, placement: null });
  let placement = placementForWrap(selected.anchored ? selected.placement : void 0, wrap);
  return apply(view, selected, { anchored: true, placement });
}
function shapeWrapOf(shape) {
  return drawingWrapOf(shape.anchored, shape.placement);
}
function insertDrawnShape(view, preset, pos, rect) {
  if (!view.editable) return false;
  let $pos = view.state.doc.resolve(Math.min(pos, view.state.doc.content.size)), depth = $pos.depth;
  for (; depth > 0 && $pos.node(depth).type.name !== "paragraph"; ) depth--;
  if (depth === 0) return false;
  let insertAt = $pos.start(depth), directional = isDirectionalPreset(preset), widthPx = Math.max(MIN_SIZE, Math.round(rect.widthPx ?? DEFAULT_DRAWN_SHAPE.widthPx)), heightPx = Math.max(
    directional ? 1 : MIN_SIZE,
    Math.round(rect.heightPx ?? (directional ? 0 : DEFAULT_DRAWN_SHAPE.heightPx))
  ), spec = {
    ...newShape(preset),
    ...rect.flipH ? { flipH: true } : {},
    ...rect.flipV ? { flipV: true } : {}
  }, wrap = defaultDrawingWrap(view.dom.ownerDocument, "shape") ?? "front", placement = wrap === "inline" ? void 0 : placementForWrap(void 0, wrap, {
    offsetXPx: rect.x,
    offsetYPx: rect.y
  }), node = schema.nodes.image.create({
    unsupported: "Shape",
    widthPx,
    heightPx,
    anchored: !!placement,
    placement: placement ? JSON.stringify({ ...placement, relativeHeight: nextFloatHeight(view.state.doc) }) : null,
    shape: JSON.stringify(spec)
  }), tr = view.state.tr.insert(insertAt, node);
  return view.dispatch(
    closeHistory(tr.setSelection(NodeSelection.create(tr.doc, insertAt))).scrollIntoView()
  ), true;
}

export { insertDrawnShape, selectedShape, setShapeFill, setShapeOutline, setShapeSize, setShapeText, setShapeWeight, setShapeWrap, shapeWrapOf };
