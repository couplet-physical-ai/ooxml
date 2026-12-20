// src/docx/ribbon-history-keys.ts
function historyKey(event) {
  if (!(event.ctrlKey || event.metaKey) || event.altKey) return;
  let key = event.key.toLowerCase();
  if (key === "z") return event.shiftKey ? "redo" : "undo";
  if (key === "y" && !event.shiftKey) return "redo";
}
function editsOwnText(event) {
  let target = event.composedPath()[0];
  return target instanceof HTMLElement ? target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement || target instanceof HTMLSelectElement || target.isContentEditable : false;
}
function attachRibbonHistoryKeys(ribbon, run) {
  ribbon.addEventListener("keydown", (event) => {
    let key = historyKey(event);
    !key || event.defaultPrevented || editsOwnText(event) || (event.preventDefault(), event.stopPropagation(), run(key));
  });
}

export { attachRibbonHistoryKeys, editsOwnText };
