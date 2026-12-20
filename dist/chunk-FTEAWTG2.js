import { dispatchIsolatedCommand, REMOTE_TRANSACTION_META } from 'ooxml-core/docx/ui';
import { isHistoryTransaction } from 'prosemirror-history';
import { PluginKey, Plugin, TextSelection, Selection, AllSelection, NodeSelection } from 'prosemirror-state';

// src/docx/view-outline-selection.ts
var outlineKey = new PluginKey("docx-outline");
function positionVisible({ visible }, $pos) {
  let index = $pos.index(0);
  return !!(visible[index] || $pos.depth === 0 && visible[index - 1]);
}
function seekVisible(doc, { entries, visible }, index, direction) {
  for (let i = index; i >= 0 && i < entries.length; i += direction) {
    let entry = entries[i];
    if (!entry || !visible[i]) continue;
    let edge = direction === 1 ? entry.pos : entry.pos + entry.node.nodeSize, candidate = Selection.findFrom(doc.resolve(edge), direction);
    if (candidate && candidate.from >= entry.pos && candidate.from < entry.pos + entry.node.nodeSize)
      return candidate;
  }
}
function visibleSelection(state, previous, direction) {
  let projection = outlineKey.getState(state);
  if (!projection) return;
  let selection = state.selection;
  if (selection instanceof AllSelection)
    return outlineKey.getState(previous)?.visible.includes(true) ? void 0 : seekVisible(state.doc, projection, 0, 1);
  let head = selection instanceof NodeSelection ? selection.$from : selection.$head, headVisible = selection instanceof NodeSelection ? projection.visible[head.index(0)] : positionVisible(projection, head), anchorVisible = positionVisible(projection, selection.$anchor);
  if (headVisible && anchorVisible) return;
  let index = (headVisible ? selection.$anchor : head).index(0), target = seekVisible(state.doc, projection, index, direction) ?? seekVisible(state.doc, projection, index, direction === 1 ? -1 : 1) ?? new AllSelection(state.doc);
  if (!selection.empty && selection instanceof TextSelection && target instanceof TextSelection) {
    if (anchorVisible) return TextSelection.create(state.doc, selection.anchor, target.head);
    if (headVisible) return TextSelection.create(state.doc, target.head, selection.head);
  }
  return target;
}
function selectedBranches(state) {
  let projection = outlineKey.getState(state), { from, to, empty, $from, $to } = state.selection;
  if (!projection || empty) return;
  let { entries, visible, collapsed } = projection, start = from, end = to;
  for (let i = $from.index(0); i <= $to.index(0); i++) {
    let entry = entries[i];
    !entry || !visible[i] || !collapsed.has(entry.id) || entry.end <= i + 1 || from > entry.pos + 1 || to < entry.pos + entry.node.nodeSize - 1 || (start = Math.min(start, entry.pos), end = Math.max(end, entries[entry.end]?.pos ?? state.doc.content.size));
  }
  return start === from && end === to ? void 0 : { from: start, to: end };
}
function deleteCollapsedOutlineBranches(state) {
  let range = selectedBranches(state);
  return range && state.tr.deleteRange(range.from, range.to);
}
function blockedBoundary(view, direction, end) {
  let projection = outlineKey.getState(view.state), index = view.state.selection.$head.index(0) + direction;
  return projection?.visible[index] === false && view.endOfTextblock(end) ? { projection, index } : void 0;
}
function outlineSelectionPlugin(project) {
  let deletion = (view, direction) => {
    if (!view.editable) return false;
    let tr = deleteCollapsedOutlineBranches(view.state);
    return tr ? (dispatchIsolatedCommand(view.state, view.dispatch, tr.scrollIntoView()), true) : view.state.selection.empty && !!blockedBoundary(view, direction, direction === 1 ? "forward" : "backward");
  };
  return new Plugin({
    key: outlineKey,
    state: {
      init: (_config, state) => project(state.doc),
      apply: (tr, value) => tr.docChanged || tr.getMeta(outlineKey) ? project(tr.doc) : value
    },
    filterTransaction(tr, state) {
      return !tr.docChanged || !!outlineKey.getState(state)?.visible.includes(true) || isHistoryTransaction(tr) || !!tr.getMeta(REMOTE_TRANSACTION_META);
    },
    appendTransaction(transactions, previous, state) {
      let direction = !transactions.some((tr) => tr.getMeta(outlineKey)) && state.selection.head > previous.selection.head ? 1 : -1, selection = visibleSelection(state, previous, direction);
      return selection && !selection.eq(state.selection) ? state.tr.setSelection(selection).setMeta("addToHistory", false).scrollIntoView() : null;
    },
    props: {
      decorations: (state) => outlineKey.getState(state)?.decorations,
      transformCopied(slice, view) {
        let range = selectedBranches(view.state);
        return range ? view.state.doc.slice(range.from, range.to) : slice;
      },
      handleKeyDown(view, event) {
        if (event.key === "Delete" || event.key === "Backspace")
          return deletion(view, event.key === "Delete" ? 1 : -1);
        let arrow = event.key.slice(5).toLowerCase();
        if (!event.key.startsWith("Arrow") || arrow !== "up" && arrow !== "down" && arrow !== "left" && arrow !== "right" || event.altKey || event.ctrlKey || event.metaKey || !event.shiftKey && !view.state.selection.empty)
          return false;
        let direction = arrow === "down" || arrow === "right" ? 1 : -1, boundary = blockedBoundary(view, direction, arrow);
        if (!boundary) return false;
        let { state } = view, target = seekVisible(state.doc, boundary.projection, boundary.index, direction);
        if (target) {
          let selection = event.shiftKey && target instanceof TextSelection ? TextSelection.create(state.doc, state.selection.anchor, target.head) : target;
          view.dispatch(state.tr.setSelection(selection).scrollIntoView());
        }
        return true;
      },
      handleDOMEvents: {
        beforeinput(view, event) {
          if (!(event instanceof InputEvent) || !event.inputType.startsWith("delete")) return false;
          let handled = deletion(view, event.inputType.endsWith("Backward") ? -1 : 1);
          return handled && event.preventDefault(), handled;
        },
        cut(view, event) {
          if (!view.editable || !event.clipboardData) return false;
          let tr = deleteCollapsedOutlineBranches(view.state);
          if (!tr) return false;
          let { dom, text } = view.serializeForClipboard(view.state.selection.content());
          return event.clipboardData.setData("text/html", dom.innerHTML), event.clipboardData.setData("text/plain", text), event.preventDefault(), dispatchIsolatedCommand(
            view.state,
            view.dispatch,
            tr.scrollIntoView().setMeta("uiEvent", "cut")
          ), true;
        }
      }
    }
  });
}

export { deleteCollapsedOutlineBranches, outlineKey, outlineSelectionPlugin };
