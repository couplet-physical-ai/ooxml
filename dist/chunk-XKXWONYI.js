// src/docx/document-views.ts
var DOCUMENT_VIEWS = [
  ["draft", "Draft"],
  ["print", "Print Layout"],
  ["web", "Web Layout"],
  ["read", "Read Mode"],
  ["outline", "Outline"],
  ["focus", "Focus"]
];
function isDocumentView(value) {
  return DOCUMENT_VIEWS.some(([mode]) => mode === value);
}
function mountViewStyle(host, css) {
  let style = host.element.ownerDocument.createElement("style");
  return style.textContent = css, host.frame.append(style), style;
}

export { DOCUMENT_VIEWS, isDocumentView, mountViewStyle };
