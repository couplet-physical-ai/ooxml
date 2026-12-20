import { group, stack, row, tool } from './chunk-MYBHPSZO.js';
import { translate } from './chunk-Z7YCQDRB.js';

// src/docx/mailings-ribbon.ts
function buildMailings(panel) {
  let command = (key, label, icon, inline = false) => {
    let navigation = ["first", "previous", "next", "last"].includes(key), button = tool(
      label,
      icon,
      { type: "mailings", key },
      navigation ? {} : { large: !inline, inline }
    );
    return button.dataset.mailings = key, key === "preview" || key === "highlight" ? button.setAttribute("aria-pressed", "false") : !navigation && key !== "updateLabels" && button.setAttribute("aria-haspopup", "dialog"), button;
  };
  panel.append(
    group(
      "Create",
      command("envelopes", "Envelopes", "envelope"),
      command("labels", "Labels", "table")
    ),
    group(
      "Start Mail Merge",
      command("start", "Start Mail Merge", "envelope"),
      command("source", "Select Recipients", "select"),
      command("recipients", "Edit Recipient List", "table")
    ),
    group(
      "Write & Insert Fields",
      command("highlight", "Highlight Merge Fields", "highlight"),
      command("address", "Address Block", "textBox"),
      command("greeting", "Greeting Line", "textBox"),
      command("field", "Insert Merge Field", "field"),
      stack(
        command("rules", "Rules", "field", true),
        command("match", "Match Fields", "field", true),
        command("updateLabels", "Update Labels", "updateTable", true)
      )
    ),
    group(
      "Preview Results",
      command("preview", "Preview Results", "find"),
      stack(
        row(
          command("first", "First recipient", "firstRecord", true),
          command("previous", "Previous recipient", "previousRecord", true),
          command("next", "Next recipient", "nextRecord", true),
          command("last", "Last recipient", "lastRecord", true)
        ),
        command("find", "Find Recipient", "find", true),
        command("check", "Check for Errors", "spelling", true)
      )
    ),
    group("Finish", command("finish", "Finish & Merge", "envelope"))
  );
}
function mailingsReason(core, key, state = core.mailings?.state) {
  if (core.loading || state?.busy) return "mailings.busy";
  if (!core.view || !core.host.canEditOutsideBody()) return "mailings.editUnavailable";
  if (state?.preview && [
    "start",
    "envelopes",
    "labels",
    "updateLabels",
    "address",
    "greeting",
    "field",
    "rules",
    "match"
  ].includes(key))
    return "mailings.exitPreview";
  if (key === "updateLabels" && (core.model.mailMerge?.mainDocumentType !== "mailingLabels" || core.model.blocks[0]?.type !== "table"))
    return "mailings.selectLabelTemplate";
  if (["address", "greeting", "field", "rules"].includes(key)) {
    let { $from, $to } = core.view.state.selection;
    if (core.targetView() !== core.view || !$from.sameParent($to) || !$from.parent.inlineContent)
      return "mailings.selectText";
  }
  if (["field", "match", "address", "greeting"].includes(key) && !state?.hasFields || key === "recipients" && !state?.hasSource) return "mailings.chooseSource";
  if (["preview", "find", "finish"].includes(key) && !state?.count) return "mailings.noRecipients";
  if (key === "first" || key === "previous" || key === "next" || key === "last") {
    if (!state?.preview) return "mailings.startPreview";
    if ((key === "first" || key === "previous") && state.record <= 1) return "mailings.atFirst";
    if ((key === "next" || key === "last") && state.record >= state.count) return "mailings.atLast";
  }
}
function syncMailingsRibbon(core) {
  for (let button of core.shell.toolbar?.querySelectorAll("[data-mailings]") ?? []) {
    let key = button.dataset.mailings, reason = mailingsReason(core, key);
    button.disabled = reason !== void 0;
    let label = button.dataset.localearialabel ?? button.getAttribute("aria-label") ?? "";
    button.title = translate(core.locale, reason ?? label), (key === "preview" || key === "highlight") && button.setAttribute("aria-pressed", String(!!core.mailings?.state[key]));
  }
}

export { buildMailings, mailingsReason, syncMailingsRibbon };
