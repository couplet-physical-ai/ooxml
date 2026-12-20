import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import { shapeSpecOf } from './chunk-SSC5GBMW.js';
import { signedTwips, editGroupMember, isEditableMember, groupMemberBox, deleteGroupMember } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import { PluginKey, NodeSelection, Plugin } from 'prosemirror-state';
import { DecorationSet, Decoration } from 'prosemirror-view';

var WORD_FALLBACK_MARGINS = {
  left: signedTwips(108),
  right: signedTwips(108),
  top: signedTwips(0),
  bottom: signedTwips(0)
};
function inheritedCellMargins(json) {
  return typeof json == "string" ? JSON.parse(json) : WORD_FALLBACK_MARGINS;
}
function textDirectionCellAvailable(state) {
  let { $from, $to } = state.selection;
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type.name === "table")
      return $from.node(depth).attrs.structureEditable !== false && $to.depth > depth && $to.node(depth) === $from.node(depth);
  return false;
}
function tablePropertiesContext(state) {
  let { $from, $to } = state.selection;
  for (let depth = $from.depth; depth > 0; depth--) {
    let table = $from.node(depth);
    if (table.type.name !== "table") continue;
    if (table.attrs.structureEditable === false || $to.depth <= depth || $to.node(depth) !== table || $from.depth <= depth)
      return null;
    let rows = [], cells = [], pos = $from.start(depth);
    return table.forEach((row, offset, index) => {
      index >= $from.index(depth) && index <= $to.index(depth) && rows.push({ pos: pos + offset, properties: row.attrs.properties ?? {} }), row.forEach((cell, cellOffset) => {
        let cellPos = pos + offset + 1 + cellOffset;
        Math.max(state.selection.from, cellPos + 1) <= Math.min(state.selection.to, cellPos + cell.nodeSize - 1) && cells.push({
          pos: cellPos,
          margins: cell.attrs.margins ? JSON.parse(cell.attrs.margins) : {},
          verticalAlign: cell.attrs.verticalAlign ?? void 0
        });
      });
    }), {
      pos: $from.before(depth),
      table,
      rows,
      cells,
      margins: table.attrs.cellMargins ? JSON.parse(table.attrs.cellMargins) : {},
      inheritedMargins: inheritedCellMargins(table.attrs.inheritedCellMargins)
    };
  }
  return null;
}
function applyTableProperties(view, rowPatch, marginPatch, cellMarginPatch, cellAlignment, { alignment, indentTwips } = {}) {
  let context = tablePropertiesContext(view.state);
  if (!view.editable || !context) return false;
  if (!Object.keys(rowPatch).length && !Object.keys(marginPatch).length && cellMarginPatch === void 0 && cellAlignment === void 0 && alignment === void 0 && indentTwips === void 0)
    return true;
  let tr = view.state.tr;
  alignment !== void 0 && alignment !== context.table.attrs.alignment && tr.setNodeAttribute(context.pos, "alignment", alignment), indentTwips !== void 0 && indentTwips !== context.table.attrs.indentTwips && tr.setNodeAttribute(context.pos, "indentTwips", indentTwips);
  for (let row of Object.keys(rowPatch).length ? context.rows : []) {
    let properties = { ...row.properties, ...rowPatch };
    for (let key of Object.keys(properties))
      properties[key] === void 0 && delete properties[key];
    tr.setNodeAttribute(row.pos, "properties", properties), tr.setNodeAttribute(
      row.pos,
      "heightPx",
      properties.heightTwips ? properties.heightTwips / 15 : null
    );
  }
  if (Object.keys(marginPatch).length && tr.setNodeAttribute(
    context.pos,
    "cellMargins",
    JSON.stringify({ ...context.margins, ...marginPatch })
  ), cellMarginPatch !== void 0 || cellAlignment !== void 0)
    for (let cell of context.cells)
      cellMarginPatch !== void 0 && tr.setNodeAttribute(
        cell.pos,
        "margins",
        cellMarginPatch === null ? null : JSON.stringify({ ...cell.margins, ...cellMarginPatch })
      ), cellAlignment !== void 0 && tr.setNodeAttribute(cell.pos, "verticalAlign", cellAlignment);
  return dispatchTableEdit(view, tr), true;
}
var groupMemberKey = new PluginKey("dve-group-member"), sizeOf = (node) => ({
  widthPx: Number(node.attrs.widthPx),
  heightPx: Number(node.attrs.heightPx)
});
function resolve(state, ref) {
  if (!ref) return;
  let { selection } = state;
  if (!(selection instanceof NodeSelection) || selection.from !== ref.pos) return;
  let group = shapeSpecOf(selection.node);
  if (!group || !isEditableMember(group, ref.index)) return;
  let size = sizeOf(selection.node);
  return {
    ...ref,
    node: selection.node,
    group,
    member: group.groupChildren[ref.index],
    box: groupMemberBox(group, ref.index, size),
    size
  };
}
function selectedGroupMember(state) {
  return resolve(state, groupMemberKey.getState(state));
}
function selectGroupMember(view, pos, index) {
  let tr = view.state.tr;
  (!(tr.selection instanceof NodeSelection) || tr.selection.from !== pos) && tr.setSelection(NodeSelection.create(tr.doc, pos)), view.dispatch(tr.setMeta(groupMemberKey, index === void 0 ? null : { pos, index }));
}
function dispatchGroup(view, selected, group, member) {
  let tr = view.state.tr.setNodeAttribute(selected.pos, "shape", JSON.stringify(group));
  tr.setSelection(NodeSelection.create(tr.doc, selected.pos)).setMeta(groupMemberKey, member), view.dispatch(closeHistory(tr));
}
function editSelectedMember(view, change) {
  let selected = selectedGroupMember(view.state);
  if (!selected || !view.editable) return false;
  let group = editGroupMember(selected.group, selected.size, selected.index, change);
  return dispatchGroup(view, selected, group, { pos: selected.pos, index: selected.index }), true;
}
function deleteSelectedMember(view) {
  let selected = selectedGroupMember(view.state);
  if (!selected || !view.editable) return false;
  let group = deleteGroupMember(selected.group, selected.index);
  return group ? dispatchGroup(view, selected, group, null) : view.dispatch(
    view.state.tr.delete(selected.pos, selected.pos + selected.node.nodeSize).scrollIntoView()
  ), true;
}
function groupMemberPlugin() {
  return new Plugin({
    key: groupMemberKey,
    state: {
      init: () => null,
      apply(tr, value, _old, state) {
        let meta = tr.getMeta(groupMemberKey), next = meta !== void 0 ? meta : value && { ...value, pos: tr.mapping.map(value.pos) };
        return resolve(state, next) ? next : null;
      }
    },
    props: {
      decorations(state) {
        let ref = groupMemberKey.getState(state);
        return ref ? DecorationSet.create(state.doc, [
          Decoration.node(ref.pos, ref.pos + 1, {}, { groupMember: ref.index })
        ]) : null;
      },
      handleKeyDown(view, event) {
        let selected = selectedGroupMember(view.state);
        if (!selected) return false;
        if (event.key === "Escape")
          return selectGroupMember(view, selected.pos, void 0), true;
        if (event.key === "Delete" || event.key === "Backspace")
          return deleteSelectedMember(view) || true;
        let step = event.ctrlKey || event.metaKey ? 1 : 10, delta = {
          ArrowLeft: [-step, 0],
          ArrowRight: [step, 0],
          ArrowUp: [0, -step],
          ArrowDown: [0, step]
        }[event.key];
        if (!delta) return false;
        let { box } = selected;
        return editSelectedMember(view, { box: { ...box, x: box.x + delta[0], y: box.y + delta[1] } }), true;
      }
    }
  });
}

export { applyTableProperties, editSelectedMember, groupMemberPlugin, selectGroupMember, selectedGroupMember, tablePropertiesContext, textDirectionCellAvailable };
