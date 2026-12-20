import { referenceListShown, referenceTyped, usesR1C1 } from './chunk-CJMPS4RE.js';
import { assertPivotEditingAvailable } from './chunk-43JYBO5P.js';
import { textInput, select, checkbox, text, field, fieldset } from './chunk-WF4LZ3FD.js';
import { showDialog, button } from './chunk-HTFW6GJW.js';
import { pivotTableAt, formatRange, formatAddress, pivotAxisChoices, parseAddress, pivotPageSourceData, pivotRowFields, pivotValuesIndex, pivotPageItems, pivotDateFormat, formatValue, pivotPageItemLabel } from 'ooxml-core/xlsx';
import { target } from 'ooxml-core/xlsx/ui';

function pivotPageControls(ctx, initial, data, date1904 = false) {
  let source = select(ctx, [["", "(None)"]], initial?.field ?? ""), item = select(ctx, [["", "(All)"]], ""), values = [], loaded = false, recordSource, itemField, loadItems = (chosen) => {
    let current = data().records;
    if (current !== recordSource || source.value !== itemField) {
      recordSource = current, itemField = source.value;
      let report = data();
      values = source.value ? pivotPageItems(report, source.value) : [];
      let dateFormat = report.dateFields?.includes(source.value) ? pivotDateFormat(report, source.value) : void 0, caption = (value) => dateFormat && typeof value == "number" ? formatValue(value, dateFormat, { date1904 }).text : String(pivotPageItemLabel(value));
      item.replaceChildren();
      for (let [value, label, placeholder] of [
        ["", "(All)", true],
        ...values.map((v, i) => [String(i), caption(v), v === null || v === ""])
      ]) {
        let option = ctx.host.ownerDocument.createElement("option");
        option.value = value, option.textContent = placeholder ? ctx.t(label) : label, item.append(option);
      }
    }
    item.value = chosen === void 0 ? "" : String(values.findIndex((v) => JSON.stringify(v) === JSON.stringify(chosen))), item.selectedIndex < 0 && (item.value = ""), item.disabled = !source.value;
  };
  return source.addEventListener("change", () => loadItems()), {
    source,
    item,
    body: [field(ctx, "Report Filter Field:", source), field(ctx, "Report Filter Item:", item)],
    update: (excluded) => {
      let old = loaded ? source.value : initial?.field ?? "", fields = data().fields;
      source.replaceChildren();
      for (let name of ["", ...fields.filter((name2) => !excluded.includes(name2))]) {
        let option = ctx.host.ownerDocument.createElement("option");
        option.value = name, option.textContent = name || ctx.t("(None)"), source.append(option);
      }
      source.value = old, source.selectedIndex < 0 && (source.value = "");
      let chosen = loaded ? source.value === old && item.value !== "" ? values[Number(item.value)] : void 0 : initial?.item;
      loadItems(chosen), loaded = true, item.disabled = !source.value;
    },
    read: () => source.value ? {
      field: source.value,
      ...item.value !== "" ? { item: values[Number(item.value)] } : {}
    } : null
  };
}

// src/xlsx/dialogs/pivot-rows.ts
var MAX_EXTRA_ROWS = 62, LABELS = {
  row: {
    add: "Add Row Field",
    remove: "Remove Row Field",
    group: "Additional Row Field",
    field: "Row Field:",
    marker: "pivotRow"
  },
  column: {
    add: "Add Column Field",
    remove: "Remove Column Field",
    group: "Additional Column Field",
    field: "Column Field:",
    marker: "pivotColumn"
  }
}, pivotRowControls = (ctx, initial, changed, initialFields = []) => pivotFieldListControls(ctx, "row", initial, changed, initialFields), pivotColumnControls = (ctx, initial, changed, initialFields = []) => pivotFieldListControls(ctx, "column", initial, changed, initialFields);
function pivotFieldListControls(ctx, axis, initial, changed, initialFields = []) {
  let text2 = LABELS[axis], doc = ctx.host.ownerDocument, host = doc.createElement("div"), controls = [], fields = [...initialFields], ready = false, add = button(ctx, text2.add), load = (control, preferred = control.value) => {
    control.replaceChildren(
      ...fields.map((name) => {
        let option = doc.createElement("option");
        return option.value = name, option.textContent = name, option;
      })
    ), control.value = fields.includes(preferred) ? preferred : fields[0] ?? "";
  }, append = (name) => {
    if (controls.length >= MAX_EXTRA_ROWS) return;
    let source = select(ctx, [], name ?? "");
    load(source, name ?? fields.find((candidate) => !used().includes(candidate)));
    let remove = button(ctx, text2.remove), element = fieldset(ctx, text2.group, field(ctx, text2.field, source), remove);
    element.dataset[text2.marker] = "";
    let entry = { element, field: source };
    source.addEventListener("change", () => changed()), remove.addEventListener("click", () => {
      controls.splice(controls.indexOf(entry), 1), element.remove(), add.disabled = false, changed();
    }), controls.push(entry), host.insertBefore(element, add), add.disabled = controls.length >= MAX_EXTRA_ROWS, ready && changed();
  }, used = () => controls.map((entry) => entry.field.value);
  host.append(add);
  for (let name of initial) append(name);
  return ready = true, add.addEventListener("click", () => append()), {
    host,
    count: () => controls.length,
    /** Offers these source fields to every chooser, keeping the ones still available. */
    load: (names) => {
      fields = names;
      for (let entry of controls) load(entry.field);
    },
    /** Hides the whole group (and keeps its choices) while the second row field is empty. */
    enable: (enabled) => {
      add.disabled = !enabled || controls.length >= MAX_EXTRA_ROWS;
      for (let entry of controls) entry.field.disabled = !enabled;
    },
    read: () => controls.map((entry) => entry.field.value)
  };
}

// src/xlsx/dialogs/pivot-values.ts
var formatIds = 0;
function pivotNumberFormatControl(ctx, initial, changed) {
  let doc = ctx.host.ownerDocument, element = doc.createElement("div");
  element.className = "xve-pivot-number-format";
  let open = button(ctx, "Number Format"), current = doc.createElement("span");
  current.dataset.pivotNumberFormat = "", current.id = `xve-pivot-format-${++formatIds}`, open.setAttribute("aria-describedby", current.id);
  let code = initial ?? "", show = () => {
    current.textContent = code || ctx.t("General"), open.title = `${ctx.t("Number Format")}: ${current.textContent}`;
  };
  return show(), open.addEventListener("click", async () => {
    let result = await ctx.dialogs.open("format-cells", {
      dxf: { numFmt: code || "General" },
      numberOnly: true
    });
    if (!result || typeof result != "object") return;
    let next = result.numFmt && result.numFmt !== "General" ? result.numFmt : "";
    next !== code && (code = next, show(), changed());
  }), element.append(open, current), { element, read: () => code };
}
var PIVOT_AGGREGATE_OPTIONS = [
  ["sum", "Sum"],
  ["count", "Count"],
  ["average", "Average"],
  ["min", "Min"],
  ["max", "Max"],
  ["product", "Product"],
  ["countNums", "Count Numbers"],
  ["stdDev", "StdDev"],
  ["stdDevp", "StdDevp"],
  ["var", "Var"],
  ["varp", "Varp"]
];
function pivotValueControls(ctx, initial, changed, initialFields = []) {
  let doc = ctx.host.ownerDocument, host = doc.createElement("div"), controls = [], fields = [...initialFields], ready = false, add = button(ctx, "Add Value Field"), load = (control, preferred = control.value) => {
    control.replaceChildren(
      ...fields.map((name) => {
        let option = doc.createElement("option");
        return option.value = name, option.textContent = name, option;
      })
    ), control.value = fields.includes(preferred) ? preferred : fields.at(-1) ?? "";
  }, append = (initial2) => {
    if (controls.length >= 15) return;
    let source = select(ctx, [], initial2?.field ?? "");
    load(source, initial2?.field ?? fields.at(-1));
    let aggregate = select(ctx, PIVOT_AGGREGATE_OPTIONS, initial2?.aggregate ?? "sum"), caption = textInput(ctx, initial2?.caption ?? ""), automaticCaption = !initial2 || initial2.caption === `${initial2.aggregate[0].toUpperCase()}${initial2.aggregate.slice(1)} of ${initial2.field}`;
    caption.addEventListener("input", () => {
      automaticCaption = false;
    });
    let defaultCaption = () => {
      caption.value = `${aggregate.value[0].toUpperCase()}${aggregate.value.slice(1)} of ${source.value}`;
    };
    initial2 || defaultCaption(), source.addEventListener("change", () => {
      automaticCaption && defaultCaption();
    }), aggregate.addEventListener("change", () => {
      automaticCaption && defaultCaption();
    });
    let format = pivotNumberFormatControl(ctx, initial2?.numberFormat, () => changed()), remove = button(ctx, "Remove Value Field"), element = fieldset(
      ctx,
      "Additional Value Field",
      field(ctx, "Value Field:", source),
      field(ctx, "Summarize Values By:", aggregate),
      field(ctx, "Value Caption:", caption),
      format.element,
      remove
    );
    element.dataset.pivotValue = "";
    let row = { element, field: source, aggregate, caption, format };
    remove.addEventListener("click", () => {
      controls.splice(controls.indexOf(row), 1), element.remove(), add.disabled = false, changed();
    }), controls.push(row), host.insertBefore(element, add), add.disabled = controls.length >= 15, ready && changed();
  };
  host.append(add);
  for (let value of initial) append(value);
  return ready = true, add.addEventListener("click", () => append()), {
    host,
    count: () => controls.length,
    load: (names) => {
      fields = names;
      for (let row of controls) {
        let old = row.field.value, prefix = `${row.aggregate.value[0].toUpperCase()}${row.aggregate.value.slice(1)} of `;
        load(row.field), row.caption.value === prefix + old && (row.caption.value = prefix + row.field.value);
      }
    },
    read: () => controls.map((row) => ({
      field: row.field.value,
      aggregate: row.aggregate.value,
      caption: row.caption.value,
      ...row.format.read() ? { numberFormat: row.format.read() } : {}
    }))
  };
}

// src/xlsx/dialogs/pivots.ts
function placementValue(pivot) {
  let fields = pivotRowFields(pivot).length, at = pivotValuesIndex(pivot);
  return at < 0 || at >= fields ? "last" : at === 0 ? "first" : at === 1 && fields === 2 ? "between" : String(at);
}
var positionOf = (value) => value === "first" || value === "last" || value === "between" ? value : Number(value);
function sourceShown(ctx, text2) {
  return /[:!]/.test(text2) ? referenceListShown(ctx, [text2], "") : text2;
}
function sourceTyped(ctx, text2) {
  return usesR1C1(ctx) ? referenceTyped(ctx, text2) : text2;
}
function openPivotTable(ctx, mode = { kind: "table" }) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let settings = mode.kind === "settings", binding = settings ? mode.binding : void 0, sheet = binding?.sheet ?? t.sheet, pivot = settings ? binding?.pivot ?? pivotTableAt(t.ws, t.active) : void 0;
  if (settings && !pivot) return Promise.resolve(void 0);
  let chart = mode.kind === "chart", source = textInput(
    ctx,
    sourceShown(ctx, pivot?.source ?? (chart ? mode.source : formatRange(t.range)))
  ), destination = textInput(
    ctx,
    referenceListShown(
      ctx,
      [
        formatAddress(
          pivot?.location.start ?? (chart ? { row: 2, col: 0 } : { row: t.range.start.row, col: t.range.end.col + 2 })
        )
      ],
      ""
    )
  );
  source.disabled = settings, destination.disabled = settings;
  let row = select(ctx, [], ""), second = select(ctx, [["", "(None)"]], ""), layout = select(
    ctx,
    [
      ["compact", "Compact Form"],
      ["outline", "Outline Form"],
      ["tabular", "Tabular Form"]
    ],
    pivot ? pivot.layout ?? "tabular" : "compact"
  ), position = select(
    ctx,
    [
      ["top", "Above each group"],
      ["bottom", "Below each group"]
    ],
    pivot?.subtotalPosition ?? (pivot ? "bottom" : "top")
  ), more = pivotRowControls(
    ctx,
    pivot?.moreRowFields ?? [],
    () => updateRows(),
    pivot ? pivotAxisChoices(pivot) : []
  ), moreColumns = pivotColumnControls(
    ctx,
    pivot?.moreColumnFields ?? [],
    () => updateRows(),
    pivot ? pivotAxisChoices(pivot) : []
  ), subtotals = checkbox(ctx, "Show subtotals", pivot?.subtotals !== false), tabularNotice = text(ctx, "Tabular layout displays subtotals below groups."), repeat = checkbox(ctx, "Repeat row labels", pivot?.repeatLabels ?? false), column = select(ctx, [["", "(None)"]], ""), value = select(ctx, [], ""), aggregate = select(ctx, PIVOT_AGGREGATE_OPTIONS, pivot?.aggregate ?? "sum"), valueFormat = pivotNumberFormatControl(ctx, pivot?.valueNumberFormat, () => updateRows()), axis = select(
    ctx,
    [
      ["columns", "Values on Columns"],
      ["rows", "Values on Rows"]
    ],
    pivot?.valuesAxis ?? "columns"
  ), multipleNotice = text(ctx, "Values are listed after the row fields."), valuesPlacement = select(ctx, [["last", "After row fields"]], "last"), placementChoices = "", placementWanted = pivot ? placementValue(pivot) : "last", placeValues = (names) => {
    let signature = names.join("");
    if (signature === placementChoices) return;
    placementChoices = signature;
    let options = [
      ["first", ctx.t("Before row fields")],
      ...names.slice(0, -1).map(
        (name, i) => names.length === 2 ? ["between", ctx.t("Between row fields")] : [String(i + 1), ctx.t("After {field}", { field: name })]
      ),
      ["last", ctx.t("After row fields")]
    ];
    valuesPlacement.replaceChildren(
      ...options.map(([value2, text2]) => {
        let option = ctx.host.ownerDocument.createElement("option");
        return option.value = value2, option.textContent = text2, option;
      })
    ), valuesPlacement.value = options.some(([value2]) => value2 === placementWanted) ? placementWanted : "last";
  };
  valuesPlacement.addEventListener("change", () => placementWanted = valuesPlacement.value);
  let extras = pivotValueControls(
    ctx,
    pivot?.additionalValues ?? [],
    () => {
      updateRows();
    },
    pivot?.fields
  ), pageData = pivot ?? {
    fields: [],
    records: []
  }, page = pivotPageControls(ctx, pivot?.pageFilter, () => pageData, t.workbook.date1904), loadFields = () => {
    let fields;
    try {
      let data = pivot ?? pivotPageSourceData(t.workbook, t.sheet, sourceTyped(ctx, source.value));
      fields = data.fields, pageData = pivot ?? data;
    } catch {
      fields = [], pageData = pivot ?? { fields: [], records: [] };
    }
    extras.load(fields);
    let axisFields = pivot ? pivotAxisChoices({ ...pivot, fields, records: pageData.records }) : fields;
    more.load(axisFields), moreColumns.load(axisFields);
    for (let [control, chosen, optional] of [
      [row, pivot?.rowField, false],
      [second, pivot?.secondRowField, true],
      [column, pivot?.columnField, true],
      [value, pivot?.valueField, false]
    ]) {
      let choices = control === value ? fields : axisFields, previous = chosen ?? control.value;
      control.replaceChildren();
      for (let name of [...optional ? [""] : [], ...choices]) {
        let option = ctx.host.ownerDocument.createElement("option");
        option.value = name, option.textContent = name || ctx.t("(None)"), control.append(option);
      }
      choices.includes(previous ?? "") || optional && !previous ? control.value = previous ?? "" : control === value && (control.value = fields.at(-1) ?? "");
    }
  };
  source.addEventListener("change", loadFields), loadFields();
  let updateRows = () => {
    extras.load(pageData.fields.filter((name) => name !== page.source.value)), axis.disabled = extras.count() === 0, axis.disabled && (axis.value = "columns"), more.enable(!!second.value), moreColumns.enable(!!column.value), page.update([
      row.value,
      second.value,
      ...more.read(),
      column.value,
      ...moreColumns.read(),
      value.value,
      ...extras.read().map((v) => v.field)
    ]);
    for (let option of second.options)
      option.disabled = !!page.source.value && option.value === page.source.value;
    let rowsAxis = axis.value === "rows", rowNames = [row.value, second.value, ...second.value ? more.read() : []].filter(
      Boolean
    );
    placeValues(rowNames), valuesPlacement.disabled = !rowsAxis, valuesPlacement.disabled && (valuesPlacement.value = "last");
    let placed = valuesPlacement.value;
    multipleNotice.textContent = placed === "first" ? ctx.t("Values are listed before the row fields.") : placed === "between" ? ctx.t("Values are listed between the row fields.") : placed === "last" ? ctx.t("Values are listed after the row fields.") : ctx.t("Values are listed after {field}.", {
      field: rowNames[Number(placed) - 1] ?? ""
    }), multipleNotice.hidden = !rowsAxis;
    let before = placed === "first" ? 0 : placed === "last" ? rowNames.length : placed === "between" ? 1 : Number(placed), valuesLate = rowsAxis && before > rowNames.length - 2;
    subtotals.input.disabled = !second.value || !!pivot?.fieldSubtotals?.some((entry) => entry.field === pivot.rowField), repeat.input.disabled = !second.value && !rowsAxis || layout.value === "compact", position.disabled = !second.value || !subtotals.input.checked || layout.value === "tabular" || valuesLate, tabularNotice.textContent = ctx.t(
      rowsAxis ? "Values on rows display subtotals below groups." : "Tabular layout displays subtotals below groups."
    ), tabularNotice.hidden = !second.value || !subtotals.input.checked || !(layout.value === "tabular" || valuesLate);
  };
  axis.addEventListener("change", updateRows), valuesPlacement.addEventListener("change", updateRows), layout.addEventListener("change", updateRows), subtotals.input.addEventListener("change", updateRows);
  for (let control of [page.source, row, column, value, extras.host])
    control.addEventListener("change", updateRows);
  return second.addEventListener("change", updateRows), source.addEventListener("change", updateRows), updateRows(), showDialog(ctx, {
    name: settings ? "pivot-settings" : chart ? "create-pivot-chart" : "create-pivot-table",
    heading: settings ? "PivotTable Settings" : chart ? "PivotChart" : "Create PivotTable",
    body: [
      field(ctx, "Source Range:", source),
      field(ctx, "Destination Cell:", destination),
      field(ctx, "Row Field:", row),
      field(ctx, "Second Row Field:", second),
      more.host,
      field(ctx, "Report Layout:", layout),
      subtotals.wrapper,
      field(ctx, "Subtotal Position:", position),
      tabularNotice,
      repeat.wrapper,
      field(ctx, "Column Field:", column),
      moreColumns.host,
      ...page.body,
      field(ctx, "Value Field:", value),
      field(ctx, "Summarize Values By:", aggregate),
      valueFormat.element,
      extras.host,
      field(ctx, "Values Axis:", axis),
      field(ctx, "Values Placement:", valuesPlacement),
      multipleNotice
    ],
    opened: () => {
      (binding?.role === "filter" ? page.item : binding?.role === "legend" ? column : binding?.role === "value" ? aggregate : settings ? row : source).focus();
    },
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let pageFilter = page.read(), options = {
        ...pageFilter ? { pageFilter } : {},
        rowField: row.value,
        valuesAxis: axis.value,
        valuesPosition: positionOf(valuesPlacement.value),
        layout: layout.value,
        subtotalPosition: position.value,
        secondRowField: second.value,
        moreRowFields: second.value ? more.read() : [],
        subtotals: subtotals.input.checked,
        repeatLabels: repeat.input.checked,
        columnField: column.value,
        moreColumnFields: column.value ? moreColumns.read() : [],
        valueField: value.value,
        aggregate: aggregate.value,
        additionalValues: extras.read(),
        valueNumberFormat: valueFormat.read()
      };
      if (pivot)
        ((pivot.pageFilter?.field ?? "") !== (pageFilter?.field ?? "") || JSON.stringify(pivot.pageFilter?.item) !== JSON.stringify(pageFilter?.item) || pivot.rowField !== options.rowField || (pivot.valuesAxis ?? "columns") !== options.valuesAxis || placementValue(pivot) !== valuesPlacement.value || (pivot.layout ?? "tabular") !== options.layout || (pivot.subtotalPosition ?? "bottom") !== options.subtotalPosition || (pivot.secondRowField ?? "") !== options.secondRowField || JSON.stringify(pivot.moreRowFields ?? []) !== JSON.stringify(options.moreRowFields) || pivot.subtotals !== false !== options.subtotals || (pivot.repeatLabels ?? false) !== options.repeatLabels || (pivot.columnField ?? "") !== options.columnField || JSON.stringify(pivot.moreColumnFields ?? []) !== JSON.stringify(options.moreColumnFields) || pivot.valueField !== options.valueField || pivot.aggregate !== options.aggregate || (pivot.valueNumberFormat ?? "") !== options.valueNumberFormat || JSON.stringify(pivot.additionalValues ?? []) !== JSON.stringify(options.additionalValues)) && t.session.updatePivotTable(sheet, pivot.name, { ...options, pageFilter });
      else {
        let at = parseAddress(referenceTyped(ctx, destination.value).replaceAll("$", ""));
        if (!at) throw new Error("The reference is not valid.");
        let insertion = {
          ...options,
          source: sourceTyped(ctx, source.value),
          locale: ctx.locale()
        };
        chart ? mode.create(at, insertion) : (t.session.createPivotTable(t.sheet, at, insertion), ctx.selection.set({ ranges: [{ start: at, end: at }], active: at, anchor: at }));
      }
      return true;
    }
  });
}

export { openPivotTable };
