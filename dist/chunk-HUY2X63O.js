// src/chrome/selection-pane.ts
function selectionPaneFrame(doc, dismiss) {
  let element = doc.createElement("aside");
  element.hidden = true;
  let header = doc.createElement("header"), heading = doc.createElement("h2"), close = doc.createElement("button");
  close.type = "button", close.textContent = "\xD7";
  let list = doc.createElement("ul");
  header.append(heading, close), element.append(header, list);
  let hide = () => {
    element.hidden = true, dismiss();
  };
  return close.addEventListener("click", hide), element.addEventListener("keydown", (event) => {
    event.key === "Escape" && (event.preventDefault(), event.stopPropagation(), hide());
  }), { element, heading, close, list, hide };
}

export { selectionPaneFrame };
