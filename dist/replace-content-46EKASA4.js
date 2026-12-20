import { assertReplaceable } from './chunk-X7BQSM3D.js';
import { keepProtection } from './chunk-LLGB4QNL.js';
import { TextSelection } from 'prosemirror-state';

async function replaceWordContent(core, opened, open) {
  let check = () => assertReplaceable({
    open: core.element.isConnected && !!core.view,
    readOnly: core.readOnly,
    // A room still being joined would replace the content just as well.
    shared: core.collab.active || core.room.busy || !!core.room.wanted,
    changed: core.revision !== opened.revision
  });
  if (check(), assertReplaceable({ open: core.loadGeneration === opened.loadGeneration }), core.loading) throw new Error("Wait for the document to finish loading.");
  let restoreView;
  try {
    await open({
      begin(session) {
        check(), keepOriginal(core, session), core.mailings?.stopPreview(), restoreView = viewState(core);
      }
    });
  } finally {
    restoreView && (core.shell.chrome?.setSaveState("dirty"), core.notifyChange(), restoreView());
  }
  assertReplaceable({ open: !!restoreView });
}
function keepOriginal(core, session) {
  let { loaded } = core;
  session.model.warnings = [.../* @__PURE__ */ new Set([...core.model.warnings, ...session.model.warnings])], loaded && (keepProtection(loaded, session), loaded.requiresConversionCopy && (session.requiresConversionCopy = true)), (core.requiresMacroCopy || core.requiresSignatureCopy || loaded?.vba?.hasProject && !session.vba?.hasProject) && core.recovery?.protect();
}
function viewState(core) {
  let { view } = core, { canvas } = core.shell, { from, to } = view.state.selection, focused = view.hasFocus(), scroll = canvas && { top: canvas.scrollTop, left: canvas.scrollLeft };
  return () => {
    let next = core.view;
    if (!next) return;
    let { doc, tr } = next.state, at = (position) => doc.resolve(Math.min(position, doc.content.size));
    next.dispatch(tr.setSelection(TextSelection.between(at(from), at(to)))), focused && next.focus(), canvas && scroll && (canvas.scrollTop = scroll.top, canvas.scrollLeft = scroll.left);
  };
}

export { replaceWordContent };
