import { pivotEdit, openContextMenu } from './chunk-JO2VRKC6.js';
import './chunk-NX7OJ4HQ.js';
import { selectedPivot } from './chunk-43JYBO5P.js';
import './chunk-4XU3UNPE.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { pivotFieldLayout, pivotLayoutsEqual, pivotGroupableDateFields, pivotChecklistFields, pivotFieldChecked, checkPivotField, removePivotField, pivotAreaItems, PIVOT_AREAS, pivotLayoutPatch, removePivotItem, movePivotField, pivotSubtotalFields } from 'ooxml-core/xlsx';
import { unavailableReason } from 'ooxml-core/xlsx/ui';

var DRAG = "application/x-xve-pivot-field";
function renderChecklist(host, list, current, search, reason, onChecked) {
  let { ctx } = host, needle = search.trim().toLowerCase(), names = pivotChecklistFields(current.pivot).filter(
    (name) => name.toLowerCase().includes(needle)
  );
  list.replaceChildren();
  for (let name of names) {
    let row = host.make("li", "xve-pivot-pane-field");
    row.dataset.field = name;
    let box = host.make("input");
    box.type = "checkbox", box.checked = pivotFieldChecked(current.layout, name), box.disabled = !!reason;
    let text = host.make("span");
    text.textContent = name;
    let wrap = host.make("label");
    wrap.append(box, text), row.append(wrap), row.draggable = !reason, row.addEventListener("dragstart", (event) => {
      host.dragged = { area: "rows", index: -1, kind: "field", field: name }, event.dataTransfer?.setData(DRAG, name), event.dataTransfer && (event.dataTransfer.effectAllowed = "move");
    }), row.addEventListener("dragend", () => host.dragged = void 0), box.addEventListener("change", () => {
      let live = host.state();
      if (!live) return;
      onChecked(name);
      let result = box.checked ? checkPivotField(live.context, live.layout, name) : removePivotField(live.layout, name), after = box.checked ? pivotAreaItems(
        "layout" in result ? result.layout : live.layout,
        live.pivot.calculatedField
      ) : void 0, area = after && PIVOT_AREAS.find((a) => after[a].some((i) => i.field === name));
      host.commit(
        result,
        box.checked ? ctx.t("{field} added to {area}.", { field: name, area: host.areaName(area ?? "rows") }) : ctx.t("{field} removed.", { field: name })
      ), onChecked(void 0), "layout" in result || (box.checked = !box.checked);
    }), list.append(row);
  }
  if (!names.length) {
    let empty = host.make("li", "xve-pivot-pane-empty");
    empty.textContent = ctx.t("No fields match."), list.append(empty);
  }
}
var AREA_MOVES = [
  ["filters", "Move to Report Filter"],
  ["rows", "Move to Row Labels"],
  ["columns", "Move to Column Labels"],
  ["values", "Move to Values"]
];
function pivotItemMenu(pivot, item, actions, disabled) {
  let last = actions.count(item.area) - 1, entry = (id, label, action, off = false) => ({
    id,
    label,
    action,
    disabled: disabled || off
  }), entries = [
    entry("up", "Move Up", () => actions.move(item, item.area, item.index - 1), item.index <= 0),
    entry(
      "down",
      "Move Down",
      () => actions.move(item, item.area, item.index + 1),
      item.index >= last
    ),
    entry("start", "Move to Beginning", () => actions.move(item, item.area, 0), item.index <= 0),
    entry("end", "Move to End", () => actions.move(item, item.area, last + 1), item.index >= last)
  ];
  if (AREA_MOVES.filter(
    ([area]) => area !== item.area && (item.kind !== "axis-values" || area === "rows" || area === "columns") && (item.kind !== "calculated" || false)
  ).forEach(([area, label], i) => {
    let move = entry(`to-${area}`, label, () => actions.move(item, area));
    entries.push(i === 0 ? { ...move, separatorBefore: true } : move);
  }), item.kind === "field" || item.kind === "measure") {
    entries.push({
      ...entry("remove", "Remove Field", () => actions.remove(item)),
      separatorBefore: true
    });
    let inSettings = item.kind === "measure" || pivotSubtotalFields(pivot).includes(item.field);
    entries.push(
      entry(
        "settings",
        item.kind === "measure" ? "Value Field Settings..." : "Field Settings...",
        () => actions.settings(item),
        !inSettings
      )
    );
  }
  return entries;
}

// src/xlsx/pivot-fields-areas.ts
function areaActions(host) {
  let { ctx } = host, moveTo = (item, to, at) => {
    let current = host.state();
    if (!current) return;
    let name = item.kind === "axis-values" ? ctx.t("Values") : item.field, result = movePivotField(current.context, current.layout, item, to, at);
    if ("error" in result) return host.commit(result, "");
    let items = pivotAreaItems(result.layout, current.pivot.calculatedField)[to], found = item.kind === "measure" || to === "values" ? Math.min(at ?? items.length, Math.max(items.length - 1, 0)) : items.findIndex(
      (entry) => item.kind === "axis-values" ? entry.kind === "axis-values" : entry.field === item.field
    ), position = Math.max(found, 0);
    host.commit(
      result,
      ctx.t("{field} is in {area}, position {position} of {count}.", {
        field: name,
        area: host.areaName(to),
        position: position + 1,
        count: items.length
      }),
      { area: to, index: position }
    );
  }, removeItem = (item) => {
    let current = host.state();
    current && host.commit(
      removePivotItem(current.layout, item),
      ctx.t("{field} removed.", { field: item.field || ctx.t("Values") })
    );
  }, settings = (item) => {
    let current = host.state();
    current && (item.kind === "measure" ? import('./pivots-TPQTZICL.js').then(
      ({ openPivotTable }) => openPivotTable(ctx, {
        kind: "settings",
        binding: { sheet: current.t.sheet, pivot: current.pivot, role: "value" }
      })
    ) : ctx.dialogs.open("pivot-field-settings", { field: item.field }));
  };
  return { moveTo, removeItem, menuAt: (item, x, y, restore) => {
    let current = host.state();
    if (!current) return;
    let items = pivotAreaItems(current.layout, current.pivot.calculatedField);
    openContextMenu(
      ctx,
      pivotItemMenu(
        current.pivot,
        item,
        {
          move: (entry, to, at) => moveTo(entry, to, at),
          remove: removeItem,
          settings,
          count: (area) => items[area].length
        },
        !!host.reason()
      ),
      x,
      y,
      { restoreFocus: () => restore?.focus() }
    );
  } };
}
function focusArea(areas, area, index) {
  let options = [...areas.querySelectorAll(`[data-area="${area}"] [role="option"]`)], target = options[Math.min(index, options.length - 1)];
  target ? target.focus() : areas.querySelector(`[data-area="${area}"]`)?.focus();
}
function optionKeydown(host, actions, event, item, node) {
  let options = [...node.parentElement?.querySelectorAll('[role="option"]') ?? []], at = options.indexOf(node), key = event.key, handled = () => {
    event.preventDefault(), event.stopPropagation();
  }, step = key === "ArrowUp" || key === "ArrowLeft" ? -1 : key === "ArrowDown" || key === "ArrowRight" ? 1 : 0;
  if (event.altKey && (key === "ArrowUp" || key === "ArrowDown"))
    handled(), host.reason() || actions.moveTo(item, item.area, item.index + step);
  else if (event.altKey && (key === "Home" || key === "End"))
    handled(), host.reason() || actions.moveTo(item, item.area, key === "Home" ? 0 : options.length);
  else if (step)
    handled(), options[Math.min(Math.max(at + step, 0), options.length - 1)]?.focus();
  else if (key === "Home" || key === "End")
    handled(), options[key === "Home" ? 0 : options.length - 1]?.focus();
  else if (key === "Delete" && !host.reason())
    handled(), actions.removeItem(item);
  else if (key === "Enter" || key === "ContextMenu" || key === "F10" && event.shiftKey) {
    handled();
    let box = node.getBoundingClientRect();
    actions.menuAt(item, box.left + 8, box.bottom, node);
  }
}
function dropIndex(listbox, y) {
  let options = [...listbox.querySelectorAll('[role="option"]')], before = options.findIndex((node) => {
    let box = node.getBoundingClientRect();
    return y < box.top + box.height / 2;
  });
  return before < 0 ? options.length : before;
}
function optionNode(host, actions, item, total, locked) {
  let { ctx } = host, node = host.make("li", "xve-pivot-pane-item");
  node.setAttribute("role", "option"), node.setAttribute("aria-selected", "false"), node.tabIndex = item.index === 0 ? 0 : -1;
  let name = item.kind === "axis-values" ? ctx.t("Values") : item.caption;
  node.dataset.index = String(item.index), node.dataset.field = item.field, node.setAttribute(
    "aria-label",
    ctx.t("{field}, position {position} of {count}", {
      field: name,
      position: item.index + 1,
      count: total
    })
  );
  let label = host.make("span", "xve-pivot-pane-item-name");
  label.textContent = (item.kind === "axis-values" ? "\u03A3 " : "") + name;
  let arrow = host.make("span", "xve-pivot-pane-item-menu");
  return arrow.setAttribute("aria-hidden", "true"), arrow.textContent = "\u25BE", arrow.addEventListener("click", (event) => {
    event.stopPropagation(), actions.menuAt(item, event.clientX, event.clientY, node);
  }), node.append(label, arrow), node.title = locked ? host.reason() ?? "" : "", node.draggable = !locked && item.kind !== "calculated", node.addEventListener("dragstart", (event) => {
    host.dragged = item, event.dataTransfer?.setData(DRAG, item.field), event.dataTransfer && (event.dataTransfer.effectAllowed = "move");
  }), node.addEventListener("dragend", () => host.dragged = void 0), node.addEventListener("keydown", (event) => optionKeydown(host, actions, event, item, node)), node.addEventListener("contextmenu", (event) => {
    event.preventDefault(), actions.menuAt(item, event.clientX, event.clientY, node);
  }), node;
}
function renderAreas(host, actions, areas, current, reason) {
  let items = pivotAreaItems(current.layout, current.pivot.calculatedField);
  areas.replaceChildren();
  for (let area of PIVOT_AREAS) {
    let section = host.make("section", "xve-pivot-pane-area"), title = host.make("h3");
    title.textContent = host.areaName(area);
    let listbox = host.make("ul");
    listbox.setAttribute("role", "listbox"), listbox.setAttribute("aria-label", host.areaName(area)), listbox.dataset.area = area, listbox.tabIndex = items[area].length ? -1 : 0, listbox.append(
      ...items[area].map((item) => optionNode(host, actions, item, items[area].length, !!reason))
    ), listbox.addEventListener("dragover", (event) => {
      !host.dragged || reason || (event.preventDefault(), listbox.classList.add("xve-pivot-pane-over"));
    }), listbox.addEventListener("dragleave", () => listbox.classList.remove("xve-pivot-pane-over")), listbox.addEventListener("drop", (event) => {
      event.preventDefault(), listbox.classList.remove("xve-pivot-pane-over");
      let item = host.dragged;
      host.dragged = void 0, item && !host.reason() && actions.moveTo(item, area, dropIndex(listbox, event.clientY));
    }), section.append(title, listbox), areas.append(section);
  }
}

// src/xlsx/pivot-fields-pane.ts
var AREA_LABEL = {
  filters: "Filters",
  columns: "Columns",
  rows: "Rows",
  values: "Values"
}, gate = pivotEdit({ id: "pivot.fields-pane", label: "PivotTable Fields", run: () => {
} });
function createPivotFieldsPane(ctx, element) {
  let doc = element.ownerDocument, make = (tag, className) => {
    let node = doc.createElement(tag);
    return className && (node.className = className), node;
  }, heading = make("h2"), close = make("button", "xve-icon-button");
  close.type = "button", close.textContent = "\xD7";
  let header = make("header");
  header.append(heading, close);
  let note = make("p", "xve-pivot-pane-note");
  note.hidden = true;
  let search = make("input");
  search.type = "search";
  let group = make("div", "xve-pivot-pane-group");
  group.setAttribute("role", "group");
  let list = make("ul", "xve-pivot-pane-fields");
  group.append(list);
  let areas = make("div", "xve-pivot-pane-areas"), defer = make("input");
  defer.type = "checkbox";
  let deferLabel = make("label", "xve-pivot-pane-defer"), deferText = make("span");
  deferLabel.append(defer, deferText);
  let update = make("button", "xve-pivot-pane-update");
  update.type = "button";
  let footer = make("div", "xve-pivot-pane-footer");
  footer.append(deferLabel, update);
  let live = make("div", "xve-pivot-pane-live");
  live.setAttribute("role", "status"), live.setAttribute("aria-live", "polite"), element.append(header, note, search, group, areas, footer, live);
  let held = /* @__PURE__ */ new Map(), deferred = /* @__PURE__ */ new Set(), focusAt, focusCheck, signature = "", lastSaid = "", opener = null, onDismiss = () => {
  }, say = (message) => {
    let text = message === lastSaid ? `${message}\xA0` : message;
    lastSaid = text, live.textContent = "", live.textContent = text;
  }, disabledReason = () => {
    if (!(!ctx.readOnly() && (gate.enabled?.(ctx) ?? true)))
      return ctx.readOnly() ? ctx.t("Read-only") : unavailableReason(ctx, gate) ?? ctx.t("Select an editable PivotTable.");
  }, state = () => {
    let selected = selectedPivot(ctx);
    if (!selected) return;
    let key = `${selected.t.sheet}:${selected.pivot.name}`, base = pivotFieldLayout(selected.pivot), layout = base, pending = held.get(key);
    pending && (pivotLayoutsEqual(pending.base, base) ? layout = pending.layout : (held.delete(key), say(ctx.t("The report changed, so the deferred layout was discarded."))));
    let dates, context = {
      pivot: selected.pivot,
      get dates() {
        return dates ??= /* @__PURE__ */ new Set([
          ...selected.pivot.dateFields ?? [],
          ...pivotGroupableDateFields(selected.t.workbook, selected.t.sheet, selected.pivot)
        ]), dates;
      }
    };
    return { ...selected, key, layout, context };
  }, keepActiveCell = (name, sheet) => {
    let pivot = ctx.workbook()?.sheets[sheet]?.pivotTables?.find((entry) => entry.name === name);
    if (!pivot || selectedPivot(ctx)?.pivot.name === name) return;
    let at = pivot.location.start;
    ctx.selection.set({ active: at, anchor: at, ranges: [{ start: at, end: at }] });
  }, write = (current, layout, message) => {
    try {
      current.t.session.updatePivotTable(
        current.t.sheet,
        current.pivot.name,
        pivotLayoutPatch(current.pivot, layout)
      );
    } catch (error) {
      return focusAt = void 0, say(ctx.t(error instanceof Error ? error.message : String(error))), render(true);
    }
    keepActiveCell(current.pivot.name, current.t.sheet), say(message), render(true);
  }, host = {
    ctx,
    make,
    state,
    reason: disabledReason,
    areaName: (area) => ctx.t(AREA_LABEL[area]),
    commit: (result, message, focus) => {
      let current = state();
      if (!(!current || disabledReason())) {
        if ("error" in result) return say(ctx.t(result.error));
        if (!pivotLayoutsEqual(result.layout, current.layout)) {
          if (focus && (focusAt = focus), deferred.has(current.key)) {
            let base = pivotFieldLayout(current.pivot);
            return pivotLayoutsEqual(result.layout, base) ? held.delete(current.key) : held.set(current.key, { base, layout: result.layout }), say(message), render(true);
          }
          write(current, result.layout, message);
        }
      }
    },
    say,
    dragged: void 0
  }, actions = areaActions(host), render = (force = false) => {
    let current = state(), reason = disabledReason(), next = JSON.stringify([
      current?.layout,
      current?.pivot.calculatedField,
      current?.pivot.fields,
      search.value,
      reason,
      ctx.locale(),
      current && held.has(current.key),
      current && deferred.has(current.key)
    ]);
    !force && next === signature || (signature = next, heading.textContent = ctx.t("PivotTable Fields"), element.setAttribute("aria-label", heading.textContent), close.setAttribute("aria-label", ctx.t("Close")), close.title = ctx.t("Close"), search.setAttribute("aria-label", ctx.t("Search fields")), search.placeholder = ctx.t("Search"), group.setAttribute("aria-label", ctx.t("Choose fields to add to report")), deferText.textContent = ctx.t("Defer Layout Update"), update.textContent = ctx.t("Update"), note.hidden = !reason, note.textContent = reason ?? "", defer.disabled = !!reason, defer.checked = !!current && deferred.has(current.key), update.disabled = !!reason || !current || !held.has(current.key), list.replaceChildren(), areas.replaceChildren(), current && (renderChecklist(host, list, current, search.value, reason, (name) => focusCheck = name), renderAreas(host, actions, areas, current, reason), focusCheck && ([...list.children].find(
      (node) => node.dataset.field === focusCheck
    )?.querySelector("input")?.focus(), focusCheck = void 0), focusAt && (focusArea(areas, focusAt.area, focusAt.index), focusAt = void 0)));
  }, applyPending = () => {
    let current = state(), pending = current && held.get(current.key);
    !current || !pending || disabledReason() || (held.delete(current.key), write(current, pending.layout, ctx.t("Layout updated.")));
  };
  return search.addEventListener("input", () => render()), defer.addEventListener("change", () => {
    let key = state()?.key;
    key && (defer.checked ? deferred.add(key) : (deferred.delete(key), applyPending()), render(true));
  }), update.addEventListener("click", () => {
    applyPending(), render(true);
  }), close.addEventListener("click", () => onDismiss()), element.addEventListener("keydown", (event) => {
    event.key !== "Escape" || event.defaultPrevented || (event.preventDefault(), event.stopPropagation(), onDismiss());
  }), {
    refresh: () => render(),
    onDismiss(handler) {
      onDismiss = handler;
    },
    focus(trigger) {
      opener = trigger, render(true), search.focus();
    },
    restoreFocus() {
      opener instanceof HTMLElement && opener.isConnected ? opener.focus({ preventScroll: true }) : ctx.grid()?.focus(), opener = null;
    }
  };
}

export { createPivotFieldsPane };
