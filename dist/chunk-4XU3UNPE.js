import { withHostMenuCommands, isHostMenuEntry, resolveHostMenuCommands, withoutHiddenEntries } from 'ooxml-core/embedding';

// src/embedding/host-menu.ts
function withHostMenuItems(items, commands, context) {
  let rows = withHostMenuCommands(items, commands, context), host = /* @__PURE__ */ new Map();
  return {
    items: rows.map((row) => isHostMenuEntry(row) ? (host.set(row.id, row), {
      id: row.id,
      label: row.label,
      ...row.separatorBefore ? { separatorBefore: true } : {},
      ...row.disabled ? { disabled: true } : {},
      ...row.icon ? { icon: row.icon } : {}
    }) : row),
    run(id) {
      let entry = host.get(id);
      return entry ? (entry.onSelect(), true) : false;
    }
  };
}
var HOST_CHILD = "data-host-command", hostRuns = /* @__PURE__ */ new WeakMap();
function listen(menu) {
  let runs = /* @__PURE__ */ new Map();
  return hostRuns.set(menu, runs), menu.addEventListener("office-command", (event) => {
    let id = event.detail?.command;
    id && runs.get(id)?.onSelect();
  }), runs;
}
function syncHostMenuChildren(menu, commands, context) {
  for (let child of [...menu.querySelectorAll(`:scope > [${HOST_CHILD}]`)]) child.remove();
  let doc = menu.ownerDocument, { top, bottom } = resolveHostMenuCommands(commands, context), runs = hostRuns.get(menu) ?? listen(menu);
  runs.clear();
  let item = (entry) => {
    runs.set(entry.id, entry);
    let row = doc.createElement("office-ui-menu-item");
    return row.setAttribute(HOST_CHILD, ""), row.setAttribute("command", entry.id), row.setAttribute("label", entry.label), entry.icon && row.setAttribute("icon", entry.icon), entry.disabled && row.setAttribute("disabled", ""), row;
  }, separator = () => {
    let rule = doc.createElement("office-ui-menu-separator");
    return rule.setAttribute(HOST_CHILD, ""), rule;
  }, builtIn = menu.children.length > 0;
  top.length && menu.prepend(...top.map(item), ...builtIn ? [separator()] : []), bottom.length && menu.append(...builtIn || top.length ? [separator()] : [], ...bottom.map(item));
}
var TIDY_HIDDEN = "data-separator-tidy";
function tidyMenuSeparators(menu) {
  let isSeparator = (node) => node.localName === "office-ui-menu-separator", separators = [], rows = [], pending = [];
  for (let child of menu.children)
    if (child instanceof HTMLElement) {
      if (isSeparator(child)) {
        if (child.hidden && !child.hasAttribute(TIDY_HIDDEN)) continue;
        separators.push(child), pending.push(child);
        continue;
      }
      rows.push({ row: child, before: pending, separatorBefore: pending.length > 0 }), pending = [];
    }
  let starts = new Map(
    withoutHiddenEntries(rows, (entry) => entry.row.hidden !== false).map((entry) => [
      entry.row,
      entry.separatorBefore
    ])
  ), shown = /* @__PURE__ */ new Set(), carried = [];
  for (let entry of rows) {
    if (carried = [...carried, ...entry.before], !starts.has(entry.row)) continue;
    let separator = carried.at(-1);
    starts.get(entry.row) && separator && shown.add(separator), carried = [];
  }
  for (let separator of separators) {
    let hide = !shown.has(separator);
    separator.hidden = hide, separator.toggleAttribute(TIDY_HIDDEN, hide);
  }
}

export { syncHostMenuChildren, tidyMenuSeparators, withHostMenuItems };
