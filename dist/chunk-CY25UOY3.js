// src/docx/pdf/pdf-context.ts
function editorPageStatus(core) {
  if (core.pages.viewMode === "print")
    return core.shell.printLayout?.pageStatus() ?? void 0;
}
function editorPdfContext(core) {
  let selection = core.view?.state.selection;
  return {
    pages: editorPageStatus(core),
    hasSelection: !!(selection && !selection.empty)
  };
}

export { editorPageStatus, editorPdfContext };
