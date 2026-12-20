import { selectedPivot, pivotEditing } from './chunk-43JYBO5P.js';
import { withHostMenuItems } from './chunk-4XU3UNPE.js';
import { defineContextMenu } from './chunk-H3QEETLK.js';
import { hideFromTopLayer, showInTopLayer } from './chunk-QHBIZZ3I.js';
import { modalActiveElement } from './chunk-CNLG6MPB.js';
import { supportsPivotCondition, pivotFilterConnections, supportsPivotFormulaField, calculatedItemFields, pivotRowFields, pivotColumnFields, validationAt, rangeContains, cellView, pivotHasSlicers } from 'ooxml-core/xlsx';
import { icon, rowHeaderMenu, columnHeaderMenu, tabMenu, cellMenu, activeRef, selectionRef, unavailableReason } from 'ooxml-core/xlsx/ui';
import { withoutHiddenEntries } from 'ooxml-core/embedding';

// src/xlsx/pivot-fields-pane-slot.ts
var slots = /* @__PURE__ */ new WeakMap();
function pivotFieldsPaneOpen(ctx) {
  return slots.get(ctx)?.element.hidden === false;
}
async function togglePivotFieldsPane(ctx, opener) {
  await slots.get(ctx)?.toggle(opener ?? modalActiveElement(ctx.root));
}
function createPivotFieldsPaneSlot(ctx) {
  let element = ctx.host.ownerDocument.createElement("aside");
  element.className = "xve-pivot-pane", element.hidden = true, element.tabIndex = -1;
  let pane, loading, automatic = true, load = () => loading ??= import('./pivot-fields-pane-23P42U5Q.js').then(({ createPivotFieldsPane }) => {
    if (!pane && !element.isConnected) {
      loading = void 0;
      return;
    }
    pane ??= createPivotFieldsPane(ctx, element), pane.onDismiss(() => {
      automatic = false, hide(true);
    });
  }).catch((error) => {
    throw loading = void 0, error;
  }), hide = (restoreFocus) => {
    if (element.hidden) return;
    let focused = element.contains(ctx.root.activeElement);
    element.hidden = true, ctx.requestRender(), restoreFocus ? pane?.restoreFocus() : focused && ctx.grid()?.focus();
  }, show = async (opener) => {
    await load();
    let selected = selectedPivot(ctx);
    !pane || !selected || (element.hidden = false, opener ? pane.focus(opener) : pane.refresh(), ctx.requestRender());
  };
  return slots.set(ctx, {
    element,
    async toggle(opener) {
      if (!element.hidden)
        return automatic = false, hide(true);
      automatic = true, await show(opener);
    }
  }), {
    element,
    refresh() {
      if (!selectedPivot(ctx)) return hide(false);
      element.hidden ? automatic && show(null).catch(() => {
      }) : pane?.refresh();
    }
  };
}

// src/xlsx/commands/pivot-context.ts
var selectedReason = "Select an editable PivotTable.", pivotConnection = (ctx) => {
  let selected = selectedPivot(ctx);
  return !!selected && pivotHasSlicers(selected.t.workbook, selected.t.ws.sheetId, selected.pivot.name);
}, pivotEdit = (command) => pivotEditing({
  icon: icon("table"),
  lock: "objects",
  unavailable: selectedReason,
  ...command,
  enabled: (ctx) => !!selectedPivot(ctx) && (command.enabled?.(ctx) ?? true)
});
function patchCommand(id, label, patch, options = {}) {
  return pivotEdit({
    id: `pivot.${id}`,
    label,
    ...options,
    run: (ctx) => {
      let selected = selectedPivot(ctx);
      selected && selected.t.session.updatePivotTable(
        selected.t.sheet,
        selected.pivot.name,
        patch(selected.pivot)
      );
    }
  });
}
function displayCommand(flag, id, label, fallback) {
  return patchCommand(
    id,
    label,
    (pivot) => ({ display: { [flag]: !(pivot.display?.[flag] ?? fallback) } }),
    {
      checked: (ctx) => selectedPivot(ctx)?.pivot.display?.[flag] ?? fallback
    }
  );
}
var multiRows = (ctx) => {
  let pivot = selectedPivot(ctx)?.pivot;
  return !!pivot?.secondRowField && pivot.valuesAxis !== "rows";
};
function pivotAnalyzeCommands() {
  let input = (id, label) => pivotEdit({
    id: `pivot.${id}`,
    label,
    ...id === "source" ? {
      enabled: (ctx) => !pivotConnection(ctx),
      unavailable: "Remove connected slicers and timelines before changing the source."
    } : {},
    run: async (ctx) => (await import('./pivot-context-JS2AGKKE.js')).openPivotInput(ctx, id)
  });
  return [
    input("name", "PivotTable Name"),
    input("source", "Change Data Source"),
    input("move", "Move PivotTable"),
    {
      id: "pivot.field-list",
      label: "Field List",
      icon: icon("table"),
      unavailable: selectedReason,
      enabled: (ctx) => !!selectedPivot(ctx),
      checked: pivotFieldsPaneOpen,
      run: (ctx, opener) => togglePivotFieldsPane(ctx, opener instanceof HTMLElement ? opener : void 0)
    },
    pivotEdit({
      id: "pivot.refresh-all",
      label: "Refresh All PivotTables",
      enabled: (ctx) => !ctx.workbook()?.sheets.some((sheet) => sheet.pivotTables?.length && sheet.protection?.sheet),
      unavailable: "Refresh All requires editable PivotTables on unprotected worksheets.",
      run: (ctx) => ctx.session()?.refreshAllPivotTables()
    }),
    pivotEdit({
      id: "pivot.clear-filters",
      label: "Clear Filters",
      run: (ctx) => {
        let selected = selectedPivot(ctx);
        if (!selected) return;
        let { t, pivot } = selected;
        t.session.batch("Clear Filters", () => {
          for (let timeline of t.workbook.slicers?.timelineCaches ?? [])
            timeline.selection && timeline.pivots.some((p) => p.tabId === t.ws.sheetId && p.name === pivot.name) && t.session.setTimelineSelection(timeline.name, null);
          t.session.updatePivotTable(t.sheet, pivot.name, {
            condition: null,
            moreConditions: [],
            itemFilters: [],
            pageFilter: pivot.pageFilter ? { field: pivot.pageFilter.field } : null
          });
        });
      }
    }),
    {
      id: "pivot.select",
      label: "Entire PivotTable",
      icon: icon("table"),
      unavailable: selectedReason,
      enabled: (ctx) => !!selectedPivot(ctx),
      run: (ctx) => {
        let selected = selectedPivot(ctx);
        if (selected) {
          let { location } = selected.pivot;
          ctx.selection.set({
            ranges: [location],
            active: selected.t.active,
            anchor: location.start
          });
        }
      }
    },
    ...[true, false].map(
      (collapsed) => patchCommand(
        collapsed ? "collapse-field" : "expand-field",
        collapsed ? "Collapse Field" : "Expand Field",
        () => ({ display: { collapsed } }),
        {
          enabled: (ctx) => multiRows(ctx) && !!selectedPivot(ctx)?.pivot.display?.collapsed !== collapsed,
          unavailable: "Select an expandable outer row field with Values on columns."
        }
      )
    ),
    displayCommand("showDrill", "show-drill", "+/- Buttons", true),
    displayCommand("showHeaders", "show-headers", "Field Headers", true),
    pivotEdit({
      id: "pivot.condition",
      label: "Label and Value Filters",
      enabled: (ctx) => {
        let pivot = selectedPivot(ctx)?.pivot;
        return !!pivot && supportsPivotCondition(pivot) && !pivotConnection(ctx);
      },
      unavailable: "Label and value filters require an ungrouped PivotTable without report filters, hidden items, slicers or calculated fields.",
      run: async (ctx) => (await import('./pivot-context-JS2AGKKE.js')).openPivotCondition(ctx)
    }),
    pivotEdit({
      id: "pivot.connections",
      label: "Filter Connections",
      icon: icon("filter"),
      enabled: (ctx) => {
        let selected = selectedPivot(ctx);
        if (!selected || selected.pivot.slicerCacheId === void 0) return false;
        let { t, pivot } = selected;
        return pivotFilterConnections(t.workbook, t.sheet, pivot.name).length > 0;
      },
      unavailable: "This PivotTable has no connected slicers or timelines.",
      run: async (ctx) => (await import('./pivot-context-JS2AGKKE.js')).openPivotConnections(ctx)
    }),
    ...[
      ["drill-down", "Drill Down"],
      ["drill-up", "Drill Up"]
    ].map(([id, label]) => ({
      id: `pivot.${id}`,
      label,
      icon: icon("table"),
      enabled: () => false,
      unavailable: "This command requires a PivotTable model the editor does not support.",
      run: () => {
      }
    })),
    pivotEdit({
      id: "pivot.calculated-field",
      label: "Calculated Field",
      enabled: (ctx) => {
        let pivot = selectedPivot(ctx)?.pivot;
        return !!pivot && supportsPivotFormulaField(pivot) && (pivot.additionalValues?.length ?? 0) + +!!pivot.calculatedField < 15;
      },
      unavailable: "Calculated fields need a PivotTable without custom subtotals, with space for another value field.",
      run: async (ctx) => (await import('./pivot-context-JS2AGKKE.js')).openCalculatedField(ctx)
    }),
    pivotEdit({
      id: "pivot.calculated-item",
      label: "Calculated Item",
      enabled: (ctx) => {
        let pivot = selectedPivot(ctx)?.pivot;
        if (!pivot) return false;
        let eligible = new Set(calculatedItemFields(pivot));
        return !!pivot.calculatedItems?.length || [...pivotRowFields(pivot), ...pivotColumnFields(pivot)].some(
          (field) => eligible.has(field)
        );
      },
      unavailable: "Choose an ungrouped source field for calculated items.",
      run: async (ctx) => (await import('./pivot-calculated-item-2A2M7GCK.js')).openCalculatedItem(ctx)
    })
  ];
}
var ACTION_COMMANDS = { rename: "sheet.rename" };
function menuEntryCommand(entry) {
  return entry.command ? entry.command : entry.action ? ACTION_COMMANDS[entry.id] : void 0;
}
function visibleMenuEntries(entries, isHidden) {
  return withoutHiddenEntries(entries, (entry) => {
    let command = menuEntryCommand(entry);
    return command !== void 0 && isHidden(command);
  });
}
var hosts = /* @__PURE__ */ new WeakMap();
function provideContextMenuHost(ctx, host) {
  hosts.set(ctx, host);
}
var HOST_DELEGATED = {
  "format.cells": "onOpenFormatCells"
};
function hiddenIn(ctx, axis) {
  let ws = ctx.workbook()?.sheets[ctx.activeSheet()];
  if (!ws) return false;
  for (let r of ctx.selection.get().ranges) {
    let from = axis === "row" ? r.start.row : r.start.col, to = Math.min(axis === "row" ? r.end.row : r.end.col, from + 2e3);
    for (let i = from; i <= to; i++)
      if (axis === "row" ? ws.rowInfo.get(i)?.hidden : ws.columns.some((c) => i >= c.min && i <= c.max && c.hidden)) return true;
  }
  return false;
}
function menuEntries(ctx, input) {
  let readOnly = ctx.readOnly(), workbook = ctx.workbook();
  if (input.kind === "row" || input.kind === "column") {
    let axis = input.kind === "row" ? "row" : "col", state = { readOnly, hiddenInSelection: input.hiddenInSelection ?? hiddenIn(ctx, axis) };
    return input.kind === "row" ? rowHeaderMenu(state) : columnHeaderMenu(state);
  }
  if (input.kind === "tab") {
    let sheets = workbook?.sheets ?? [], visible = sheets.filter((s) => s.state === "visible").length, { rename } = input, entries2 = tabMenu(
      {
        readOnly,
        structureLocked: workbook?.structureLocked === true,
        visibleSheets: visible,
        hiddenSheets: sheets.length - visible,
        protected: sheets[input.sheet]?.protection?.sheet === true
      },
      { rename: rename ?? (() => {
      }) }
    );
    return rename ? entries2 : entries2.map((e) => e.action ? { ...e, disabled: true } : e);
  }
  let sheet = workbook?.sheets[ctx.activeSheet()], at = ctx.selection.get().active, rule = workbook ? validationAt(workbook, ctx.activeSheet(), at.row, at.col) : void 0, entries = cellMenu({
    readOnly,
    hasComment: !!sheet?.comments.some((c) => c.address.row === at.row && c.address.col === at.col),
    hasLink: !!sheet?.hyperlinks.some((l) => rangeContains(l.range, at)),
    hasList: rule?.type === "list"
  });
  if (!workbook || !sheet) return entries;
  let view = cellView(workbook, ctx.activeSheet(), at.row, at.col);
  if (view.linkedData) {
    let card = view.linkedData;
    entries.unshift({
      id: "linked-data-card",
      label: "Show Data Type Card",
      action: async () => {
        let { showLinkedData } = await import('./rich-values-PNB24ACG.js');
        await showLinkedData(ctx, card);
      }
    });
  } else view.picture && entries.unshift(
    {
      id: "picture.place-over-cells",
      command: "picture.place-over-cells",
      label: "Place over Cells"
    },
    { id: "picture.cell-alt-text", command: "picture.cell-alt-text", label: "Alt Text" }
  );
  return entries;
}
function entryEnabled(ctx, entry) {
  if (entry.disabled) return false;
  if (entry.command) {
    let delegated = HOST_DELEGATED[entry.command];
    return delegated && !ctx.commands.get(entry.command) ? hosts.get(ctx)?.available(delegated) ?? false : !!ctx.commands.get(entry.command) && ctx.commands.isEnabled(entry.command);
  }
  return !!entry.action;
}
function contextMenuModel(ctx, input, build) {
  let current = () => visibleMenuEntries(build(), (command) => ctx.commands.isHidden(command)), selection = ctx.selection.get(), items = current().map((entry) => ({
    id: entry.id,
    label: ctx.t(entry.label),
    ...entry.command ? { command: entry.command } : {},
    enabled: entryEnabled(ctx, entry),
    ...entry.checked === void 0 ? {} : { checked: entry.checked },
    ...entry.shortcut ? { shortcut: entry.shortcut } : {},
    ...entry.separatorBefore ? { separatorBefore: true } : {}
  }));
  return {
    menu: input.kind,
    menuSheet: input.sheet,
    readOnly: ctx.readOnly(),
    sheet: ctx.activeSheet(),
    sheetName: ctx.workbook()?.sheets[ctx.activeSheet()]?.name ?? "",
    selection: selectionRef(selection),
    activeCell: activeRef(selection),
    items,
    async execute(id) {
      input.kind === "tab" && input.sheet !== ctx.activeSheet() && ctx.setActiveSheet(input.sheet);
      let grid = ctx.grid();
      if (grid?.isEditing() && !grid.commitEdit()) return false;
      let entry = current().find((candidate) => candidate.id === id);
      if (!entry || !entryEnabled(ctx, entry)) return false;
      let delegated = entry.command ? HOST_DELEGATED[entry.command] : void 0;
      return delegated && entry.command && !ctx.commands.get(entry.command) ? hosts.get(ctx)?.delegate(delegated) ?? false : entry.command ? ctx.commands.run(entry.command, entry.arg) : (await entry.action?.(), true);
    }
  };
}
function offerToHost(ctx, input, build, x, y) {
  let handler = hosts.get(ctx)?.handler();
  return handler ? handler({ ...contextMenuModel(ctx, input, build), x, y }) === true : false;
}
function nativeMenuChange(ctx, input, build, x, y) {
  let none = { hidden: /* @__PURE__ */ new Set(), commands: [] }, hook = hosts.get(ctx)?.itemsHook?.();
  if (!hook) return none;
  let request = { ...contextMenuModel(ctx, input, build), x, y }, result = hook(request);
  if (!result) return none;
  let seen = /* @__PURE__ */ new Set(), commands = [];
  for (let item of result.add ?? []) {
    if (!item.id || seen.has(item.id)) continue;
    seen.add(item.id);
    let disabled = () => item.requiresEdit === true && ctx.readOnly() || (typeof item.enabled == "function" ? !item.enabled() : item.enabled === false);
    commands.push({
      id: item.id,
      label: item.label,
      group: item.position ?? "top",
      disabled,
      onSelect: () => {
        disabled() || item.onSelect(request);
      }
    });
  }
  return { hidden: new Set(result.hide ?? []), commands };
}
function liftIntoTopLayer(element) {
  if (typeof element.showPopover != "function") return;
  let style = element.style;
  style.right = style.bottom = "auto", style.margin = style.padding = "0", style.border = "0", style.background = "transparent", style.overflow = "visible", showInTopLayer(element);
}
var openMenus = /* @__PURE__ */ new WeakMap();
var closeContextMenu = (ctx) => openMenus.get(ctx)?.close();
function entryDisabled(ctx, entry) {
  return entry.disabled ? true : entry.command ? !ctx.commands.get(entry.command) || !ctx.commands.isEnabled(entry.command) : !entry.action;
}
function openContextMenu(ctx, all, x, y, options = {}) {
  if (openMenus.get(ctx)?.close(), options.offer && offerToHost(ctx, options.offer.input, options.offer.build, x, y))
    return options.restoreFocus?.(), { close: () => {
    }, element: ctx.host.ownerDocument.createElement("div") };
  let change = options.offer ? nativeMenuChange(ctx, options.offer.input, options.offer.build, x, y) : void 0, shown = visibleMenuEntries(all, (id) => ctx.commands.isHidden(id)), entries = change?.hidden.size ? withoutHiddenEntries(shown, (entry) => change.hidden.has(entry.id)) : shown, hostCommands = [...options.host?.commands ?? [], ...change?.commands ?? []];
  if (entries.length === 0 && hostCommands.length === 0)
    return options.restoreFocus?.(), { close: () => {
    }, element: ctx.host.ownerDocument.createElement("div") };
  defineContextMenu();
  let doc = ctx.host.ownerDocument, win = doc.defaultView, element = doc.createElement("office-ui-context-menu"), closed = false, disposeDismiss = () => {
  }, close = (restore = false) => {
    closed || (closed = true, hideFromTopLayer(element), element.remove(), disposeDismiss(), openMenus.get(ctx) === handle && openMenus.delete(ctx), options.onClose?.(), restore && options.restoreFocus?.());
  }, handle = { close: () => close(false), element }, rows = entries.map((entry) => {
    let disabled = entryDisabled(ctx, entry), command = disabled && entry.command ? ctx.commands.get(entry.command) : void 0, title = command && unavailableReason(ctx, command);
    return {
      id: entry.id,
      label: ctx.t(entry.label),
      disabled,
      ...title ? { title } : {},
      ...entry.separatorBefore ? { separatorBefore: true } : {},
      ...entry.checked === void 0 ? {} : { checked: entry.checked },
      ...entry.shortcut ? { shortcut: entry.shortcut } : {}
    };
  }), extra = hostCommands.length ? withHostMenuItems(rows, hostCommands, options.host?.context) : { items: rows, run: () => false };
  if (element.state = { x, y, label: ctx.t("Context menu"), items: extra.items }, element.addEventListener("office-menu-request", (event) => {
    let id = event.detail.id;
    if (id.startsWith("host:")) {
      close(true), extra.run(id);
      return;
    }
    let entry = entries.find((candidate) => candidate.id === id);
    !entry || entryDisabled(ctx, entry) || (close(true), entry.command ? ctx.commands.run(entry.command, entry.arg) : entry.action?.());
  }), element.addEventListener(
    "office-menu-close",
    (event) => close(event.detail.reason !== "outside")
  ), ctx.root.append(element), liftIntoTopLayer(element), options.above !== void 0) {
    let height = element.getBoundingClientRect().height;
    height && options.above - height >= 4 && (element.style.top = `${options.above - height}px`);
  }
  let dismiss = () => close(false), onScroll = (event) => {
    event.composedPath().includes(element) || close(false);
  }, watching = false, watch = () => {
    closed || watching || (watching = true, doc.addEventListener("scroll", onScroll, true), ctx.root.addEventListener("scroll", onScroll, true));
  }, frame = win?.requestAnimationFrame?.(watch);
  return frame === void 0 && watch(), win?.addEventListener("resize", dismiss), win?.addEventListener("blur", dismiss), disposeDismiss = () => {
    frame !== void 0 && win?.cancelAnimationFrame?.(frame), doc.removeEventListener("scroll", onScroll, true), ctx.root.removeEventListener("scroll", onScroll, true), win?.removeEventListener("resize", dismiss), win?.removeEventListener("blur", dismiss);
  }, openMenus.set(ctx, handle), handle;
}

export { closeContextMenu, contextMenuModel, createPivotFieldsPaneSlot, menuEntries, multiRows, openContextMenu, patchCommand, pivotAnalyzeCommands, pivotEdit, provideContextMenuHost };
