import { isPictureNode } from './chunk-2AZB2GWX.js';
import { NodeSelection } from 'prosemirror-state';
import { DecorationSet, Decoration } from 'prosemirror-view';

function isArrangeDrawing(node) {
  return !!(node?.type.name === "image" && (node.attrs.shape || isPictureNode(node)));
}
var DrawingSelection = class _DrawingSelection extends NodeSelection {
  constructor(doc, positions, primary) {
    super(doc.resolve(primary));
    this.positions = positions;
  }
  positions;
  eq(other) {
    return other instanceof _DrawingSelection && this.anchor === other.anchor && this.positions.length === other.positions.length && this.positions.every((pos, index) => pos === other.positions[index]);
  }
  map(doc, mapping) {
    let positions = this.positions.flatMap((pos) => {
      let mapped = mapping.mapResult(pos);
      return !mapped.deleted && isArrangeDrawing(doc.nodeAt(mapped.pos)) ? [mapped.pos] : [];
    }), primary = mapping.map(this.anchor), fallback = positions[0];
    if (fallback === void 0) return super.map(doc, mapping);
    let anchor = positions.includes(primary) ? primary : fallback;
    return positions.length === 1 ? NodeSelection.create(doc, anchor) : new _DrawingSelection(doc, positions, anchor);
  }
};
function drawingPositions(state) {
  let { selection } = state;
  return selection instanceof DrawingSelection ? selection.positions : selection instanceof NodeSelection && isArrangeDrawing(selection.node) ? [selection.from] : [];
}
function selectDrawing(view, pos, extend) {
  let { doc } = view.state;
  if (!isArrangeDrawing(doc.nodeAt(pos))) return;
  let previous = drawingPositions(view.state), next = extend ? previous.includes(pos) ? previous.filter((item) => item !== pos) : [...previous, pos] : [pos], primary = next.includes(pos) ? pos : next[0] ?? pos, selection = next.length > 1 ? new DrawingSelection(doc, next, primary) : NodeSelection.create(doc, primary);
  view.dispatch(view.state.tr.setSelection(selection));
}
function extendsDrawingSelection(event) {
  return event.ctrlKey || event.metaKey || event.shiftKey;
}
function selectOnDrawingMouseDown(view, event) {
  if (event.button !== 0 || !extendsDrawingSelection(event) || view.dom.classList.contains("dve-drawing-shape") || !(event.target instanceof Element))
    return false;
  let drawing = event.target.closest(".dve-shape, .dve-picture");
  if (!drawing || !view.dom.contains(drawing)) return false;
  let pos = view.posAtDOM(drawing, 0), node = view.state.doc.nodeAt(pos);
  return !isArrangeDrawing(node) || !node.attrs.anchored ? false : (event.preventDefault(), selectDrawing(view, pos, true), view.focus(), true);
}
function secondaryDrawingDecorations(state) {
  return state.selection instanceof DrawingSelection ? DecorationSet.create(
    state.doc,
    state.selection.positions.flatMap((pos) => {
      let node = state.doc.nodeAt(pos);
      return node && pos !== state.selection.from ? [Decoration.node(pos, pos + node.nodeSize, { class: "dve-drawing-secondary" })] : [];
    })
  ) : DecorationSet.empty;
}

export { drawingPositions, extendsDrawingSelection, isArrangeDrawing, secondaryDrawingDecorations, selectDrawing, selectOnDrawingMouseDown };
