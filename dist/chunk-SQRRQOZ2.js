import { setDisabledReason } from './chunk-YWXTCBDD.js';
import { group, stack, tool } from './chunk-MYBHPSZO.js';
import { translate } from './chunk-Z7YCQDRB.js';

// src/docx/references-ribbon.ts
var REFERENCE_LABELS = {
  markEntry: "Mark entry",
  insertIndex: "Insert index",
  updateIndex: "Update index",
  sources: "Manage sources",
  citation: "Insert citation",
  editCitation: "Edit citation",
  style: "Citation style",
  bibliography: "Bibliography",
  worksCited: "Works cited",
  updateBibliography: "Update bibliography",
  markAuthority: "Mark citation",
  insertAuthority: "Insert table of authorities",
  updateAuthority: "Update table of authorities"
};
function buildReferences(panel) {
  let command = (key, icon, inline = false) => {
    let button = tool(
      REFERENCE_LABELS[key],
      icon,
      { type: "references", key },
      { large: !inline, inline }
    );
    return button.dataset.references = key, [
      "markEntry",
      "insertIndex",
      "sources",
      "citation",
      "editCitation",
      "style",
      "markAuthority",
      "insertAuthority"
    ].includes(key) && button.setAttribute("aria-haspopup", "dialog"), button;
  };
  panel.append(
    group(
      "Index",
      command("markEntry", "addText"),
      stack(command("insertIndex", "toc", true), command("updateIndex", "updateTable", true))
    ),
    group(
      "Citations & Bibliography",
      command("citation", "crossReference"),
      stack(
        command("editCitation", "caption", true),
        command("sources", "table", true),
        command("style", "changeCase", true)
      ),
      stack(
        command("bibliography", "toc", true),
        command("worksCited", "toc", true),
        command("updateBibliography", "updateTable", true)
      )
    ),
    group(
      "Table of Authorities",
      command("markAuthority", "addText"),
      stack(
        command("insertAuthority", "toc", true),
        command("updateAuthority", "updateTable", true)
      )
    )
  );
}
function referencesReason(core, key) {
  if (core.loading || !core.view?.editable || !core.host.canEditOutsideBody())
    return "references.unavailable";
  let { $from, $to } = core.view.state.selection;
  if (key === "markEntry" || key === "markAuthority" || key === "citation")
    return !$from.sameParent($to) || $from.parent.type.name !== "paragraph" ? "references.paragraph" : void 0;
  if (key === "editCitation") {
    let isCitation = (instr) => typeof instr == "string" && /^\s*CITATION(?:\s|$)/i.test(instr);
    if (!$from.marks().some(
      (mark) => mark.type.name === "field" && isCitation(mark.attrs.instr) && !mark.attrs.locked
    ) && ![$from.nodeBefore, $from.nodeAfter].some(
      (node) => node?.marks.some(
        (mark) => mark.type.name === "field" && isCitation(mark.attrs.instr) && !mark.attrs.locked
      )
    ))
      return "references.selectCitation";
  }
}
function syncReferencesRibbon(core) {
  for (let button of core.shell.toolbar?.querySelectorAll(
    "[data-references]"
  ) ?? []) {
    let command = Object.entries(REFERENCE_LABELS).find(
      ([key2]) => key2 === button.dataset.references
    );
    if (!command) continue;
    let [key, label] = command, reason = referencesReason(core, key);
    setDisabledReason(
      button,
      reason ? translate(core.locale, reason) : void 0,
      translate(core.locale, label)
    );
  }
}

export { REFERENCE_LABELS, buildReferences, referencesReason, syncReferencesRibbon };
