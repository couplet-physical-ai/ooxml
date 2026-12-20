// src/docx/events.ts
var DOCX_EDITOR_EVENTS = [
  "document-change",
  "document-error",
  "document-warning",
  "readonly-change",
  "ribbon-action",
  "ribbon-customize",
  "file-command",
  "page-change",
  "dirty-change",
  "presence-send",
  "collaboration-send",
  "collaboration-change",
  "office-ribbon-add-in",
  "field-select",
  "selection-change",
  "document-load",
  "zoom-change",
  "mode-change"
];
function on(target, name, listener) {
  target.addEventListener(name, (event) => listener(event));
}
function emit(target, name, detail, options = {}) {
  return target.dispatchEvent(
    new CustomEvent(name, {
      detail,
      bubbles: true,
      composed: true,
      ...options
    })
  );
}

export { DOCX_EDITOR_EVENTS, emit, on };
