import { equationMarkup } from './chunk-UCEOZMBU.js';
import { schema } from './chunk-QGWYIPRI.js';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { convertOmmlToLatex, parseOmml } from 'ooxml-core/math';

function selectedEquation(state) {
  let { selection } = state;
  if (!(selection instanceof NodeSelection) || selection.node.type !== schema.nodes.equation)
    return;
  let latex = "";
  try {
    latex = convertOmmlToLatex(parseOmml(String(selection.node.attrs.omml)));
  } catch {
    latex = "";
  }
  return { pos: selection.from, latex, display: !!selection.node.attrs.display };
}
function aloneOnItsLine(state) {
  let { $from } = state.selection;
  return $from.parent.type.name === "paragraph" && $from.parent.textContent.trim() === "" && $from.parent.childCount <= 1;
}
function insertEquation(view, latex, display = aloneOnItsLine(view.state)) {
  if (!view.editable) return "unavailable";
  let omml = equationMarkup(latex, display);
  if (!omml) return "invalid";
  let node = schema.nodes.equation.create({ omml, display });
  return view.dispatch(closeHistory(view.state.tr.replaceSelectionWith(node, false)).scrollIntoView()), "done";
}
function updateEquation(view, pos, latex, display) {
  let node = view.state.doc.nodeAt(pos);
  if (!view.editable || node?.type !== schema.nodes.equation) return "unavailable";
  let omml = equationMarkup(latex, display);
  if (!omml) return "invalid";
  let tr = view.state.tr.setNodeMarkup(pos, void 0, { ...node.attrs, omml, display });
  return view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos)))), "done";
}
function insertEquationXml(view, omml, display = aloneOnItsLine(view.state)) {
  if (!view.editable) return;
  let node = schema.nodes.equation.create({ omml, display }), tr = closeHistory(view.state.tr.replaceSelectionWith(node, false)), pos = tr.selection.from - node.nodeSize;
  if (tr.doc.nodeAt(pos)?.type === schema.nodes.equation)
    return view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)).scrollIntoView()), pos;
}
function insertEquationAfterSelection(view, latex) {
  if (!view.editable) return false;
  let { selection } = view.state;
  selection instanceof NodeSelection && selection.node.type === schema.nodes.equation && view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, selection.to)));
  let display = aloneOnItsLine(view.state), omml = equationMarkup(latex, display);
  return !!(omml && insertEquationXml(view, omml, display) !== void 0);
}
function setEquationXml(view, pos, omml) {
  let node = view.state.doc.nodeAt(pos);
  if (!view.editable || node?.type !== schema.nodes.equation) return false;
  if (node.attrs.omml === omml) return true;
  let tr = view.state.tr.setNodeMarkup(pos, void 0, { ...node.attrs, omml });
  return view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos))), true;
}
function equationsIn(state) {
  let found = [];
  return state.doc.descendants((node, pos) => {
    node.type === schema.nodes.equation && found.push([pos, String(node.attrs.omml), !!node.attrs.display]);
  }), found;
}

export { aloneOnItsLine, equationsIn, insertEquation, insertEquationAfterSelection, insertEquationXml, selectedEquation, setEquationXml, updateEquation };
