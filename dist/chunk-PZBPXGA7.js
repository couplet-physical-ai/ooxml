// src/docx/focus-view.ts
function focusView(view) {
  view && typeof document < "u" && typeof document.execCommand == "function" && view.focus();
}

export { focusView };
