// src/chrome/quick-access.ts
var QUICK_ACCESS_COMMANDS = [
  { id: "save", label: "Save", icon: "save", kind: "file" },
  { id: "undo", label: "Undo", icon: "undo", kind: "history" },
  { id: "redo", label: "Redo", icon: "redo", kind: "history" },
  { id: "new", label: "New", icon: "plus", kind: "file" },
  { id: "open", label: "Open", icon: "folder", kind: "file" },
  { id: "print", label: "Print", icon: "print", kind: "file" }
], QUICK_ACCESS_DEFAULTS = {
  qatVisible: true,
  qatPosition: "above",
  qatShowLabels: false,
  qatCommands: "save,undo,redo"
};
function normalize(value) {
  return !value || typeof value != "object" ? QUICK_ACCESS_DEFAULTS : {
    qatVisible: !("qatVisible" in value) || value.qatVisible !== false,
    qatPosition: "qatPosition" in value && value.qatPosition === "below" ? "below" : "above",
    qatShowLabels: "qatShowLabels" in value && value.qatShowLabels === true,
    qatCommands: "qatCommands" in value && typeof value.qatCommands == "string" ? [...new Set(value.qatCommands.split(","))].filter((id) => QUICK_ACCESS_COMMANDS.some((command) => command.id === id)).join(",") : QUICK_ACCESS_DEFAULTS.qatCommands
  };
}
function createQuickAccessPreferences(doc, product, isHidden) {
  let key = `ooxml.${product}.quickAccessToolbar`, read = () => {
    try {
      return normalize(JSON.parse(doc.defaultView?.localStorage.getItem(key) ?? "null"));
    } catch {
      return QUICK_ACCESS_DEFAULTS;
    }
  }, values = read();
  return {
    get values() {
      return values;
    },
    commands: () => QUICK_ACCESS_COMMANDS.filter((command) => !isHidden(command)),
    apply(draft, changed) {
      let edits = changed.filter((key2) => Object.hasOwn(QUICK_ACCESS_DEFAULTS, key2));
      if (!edits.length) return false;
      let patch = Object.fromEntries(edits.map((key2) => [key2, draft[key2]]));
      values = normalize({ ...values, ...patch });
      try {
        doc.defaultView?.localStorage.setItem(
          key,
          JSON.stringify(normalize({ ...read(), ...patch }))
        );
      } catch {
      }
      return true;
    }
  };
}
function createQuickAccessToolbar({
  titleBar,
  preferences,
  run
}) {
  let container = titleBar.ownerDocument.createElement("div");
  container.dataset.quickAccessRow = "", container.hidden = true;
  let row = titleBar.ownerDocument.createElement("office-ui-title-bar");
  row.setAttribute("placement", "belowRibbon"), row.setAttribute("mobile-quick-access", ""), row.setAttribute("part", "quick-access-toolbar");
  let activate = (event) => {
    let id = event.detail.command, command = preferences.commands().find((entry) => entry.id === id);
    command && run(command);
  };
  for (let bar of [titleBar, row]) bar.addEventListener("office-command", activate);
  return {
    row: container,
    render(t, stateFor) {
      let { qatVisible, qatCommands, qatPosition, qatShowLabels } = preferences.values, commands = new Map(
        preferences.commands().map((command) => [command.id, command])
      ), items = qatVisible ? qatCommands.split(",").flatMap((id) => {
        let command = commands.get(id);
        if (!command) return [];
        let label = t(command.label);
        return [{ id, icon: command.icon, label, title: label, ...stateFor(command) }];
      }) : [], quickAccess = { label: t("Quick access"), items, showLabels: qatShowLabels }, below = qatPosition === "below" && items.length > 0;
      return container.hidden = !below, below ? (row.state = { fileName: "", quickAccess }, row.parentNode || container.append(row)) : row.remove(), qatPosition === "above" ? quickAccess : void 0;
    }
  };
}

export { QUICK_ACCESS_DEFAULTS, createQuickAccessPreferences, createQuickAccessToolbar };
