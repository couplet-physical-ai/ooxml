import './chunk-NX7OJ4HQ.js';
import { selectedPivot, assertPivotEditingAvailable } from './chunk-43JYBO5P.js';
import { textInput, field, select, el, checkbox, text } from './chunk-WF4LZ3FD.js';
import { showDialog, button } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { formatAddress, parseAddress, pivotRowFields, pivotFieldCondition, isDateCondition, pivotConditionPatch, pivotFilterConnections, pivotFormulaReference } from 'ooxml-core/xlsx';

async function openPivotInput(ctx, kind) {
  let selected = selectedPivot(ctx);
  if (!selected) return;
  let { t, pivot } = selected, [heading, label, original] = kind === "name" ? ["PivotTable Name", "PivotTable Name", pivot.name] : kind === "source" ? ["Change Data Source", "Source Range:", pivot.source] : ["Move PivotTable", "Destination Cell:", formatAddress(pivot.location.start)], input = textInput(ctx, original);
  input.maxLength = kind === "source" ? 512 : 255, await showDialog(ctx, {
    name: `pivot-${kind}`,
    heading,
    body: field(ctx, label, input),
    opened: () => {
      input.focus(), input.select();
    },
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let value = input.value.trim();
      if (value === original) return true;
      if (kind === "source")
        return t.session.refreshPivotTable(t.sheet, pivot.name, { source: value }), true;
      let patch;
      if (kind === "move") {
        let destination = parseAddress(value.replaceAll("$", ""));
        if (!destination) throw new Error("The reference is not valid.");
        patch = { destination };
      } else patch = { [kind]: value };
      return t.session.updatePivotTable(t.sheet, pivot.name, patch), patch.destination && ctx.selection.set({
        active: patch.destination,
        anchor: patch.destination,
        ranges: [{ start: patch.destination, end: patch.destination }]
      }), true;
    }
  });
}
var CONDITION_CHOICES = [
  ["", "(None)"],
  ["captionEqual", "Label Equals"],
  ["captionNotEqual", "Label Does Not Equal"],
  ["captionBeginsWith", "Label Begins With"],
  ["captionNotBeginsWith", "Label Does Not Begin With"],
  ["captionEndsWith", "Label Ends With"],
  ["captionNotEndsWith", "Label Does Not End With"],
  ["captionContains", "Label Contains"],
  ["captionNotContains", "Label Does Not Contain"],
  ["captionGreaterThan", "Label Greater Than"],
  ["captionGreaterThanOrEqual", "Label Greater Than Or Equal To"],
  ["captionLessThan", "Label Less Than"],
  ["captionLessThanOrEqual", "Label Less Than Or Equal To"],
  ["captionBetween", "Label Between"],
  ["captionNotBetween", "Label Not Between"],
  ["valueEqual", "Value Equals"],
  ["valueNotEqual", "Value Does Not Equal"],
  ["valueGreaterThan", "Value Greater Than"],
  ["valueGreaterThanOrEqual", "Value Greater Than Or Equal To"],
  ["valueLessThan", "Value Less Than"],
  ["valueLessThanOrEqual", "Value Less Than Or Equal To"],
  ["valueBetween", "Value Between"],
  ["valueNotBetween", "Value Not Between"],
  ["top:count", "Top Items"],
  ["top:percent", "Top Percent"],
  ["top:sum", "Top Sum"],
  ["bottom:count", "Bottom Items"],
  ["bottom:percent", "Bottom Percent"],
  ["bottom:sum", "Bottom Sum"]
], choiceOf = (c) => c ? c.kind === "count" || c.kind === "percent" || c.kind === "sum" ? `${c.bottom ? "bottom" : "top"}:${c.kind}` : c.kind : "";
async function openPivotCondition(ctx) {
  let selected = selectedPivot(ctx);
  if (!selected) return;
  let { t, pivot } = selected, rows = pivotRowFields(pivot), target = select(
    ctx,
    rows.map((name) => [name, name]),
    rows[0],
    true
  ), kind = select(ctx, CONDITION_CHOICES, ""), measures = [
    pivot.valueCaption,
    ...(pivot.additionalValues ?? []).map(({ caption }) => caption)
  ], measure = select(
    ctx,
    measures.map((name, index) => [String(index), name]),
    "0",
    true
  ), value = textInput(ctx, "");
  value.maxLength = 255;
  let value2 = textInput(ctx, "");
  value2.maxLength = 255;
  let measureField = field(ctx, "Value Field:", measure), valueField = field(ctx, "Value:", value), value2Field = field(ctx, "And:", value2), sync = () => {
    let choice = kind.value;
    measureField.hidden = !choice || choice.startsWith("caption"), valueField.hidden = !choice, value2Field.hidden = !choice.endsWith("Between");
  }, load = () => {
    let active = pivotFieldCondition(pivot, target.value), current = active && !isDateCondition(active) ? active : void 0;
    kind.value = choiceOf(current), measure.value = String(current && "measure" in current ? current.measure : 0), value.value = current ? String(current.value) : "", value2.value = current && "value2" in current && current.value2 !== void 0 ? String(current.value2) : "", sync();
  };
  kind.addEventListener("change", sync), target.addEventListener("change", load), load(), await showDialog(ctx, {
    name: "pivot-condition",
    heading: "Label and Value Filters",
    body: [
      field(ctx, "Field:", target),
      field(ctx, "Filter:", kind),
      measureField,
      valueField,
      value2Field
    ],
    opened: () => kind.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let choice = kind.value, existing = pivotFieldCondition(pivot, target.value);
      if (!choice && existing && isDateCondition(existing)) return;
      let between = choice.endsWith("Between"), condition = null;
      if (choice.startsWith("caption"))
        condition = {
          kind: choice,
          value: value.value,
          ...between ? { value2: value2.value } : {}
        };
      else if (choice) {
        let number = Number(value.value), high = Number(value2.value);
        if (!value.value.trim() || !Number.isFinite(number) || between && (!value2.value.trim() || !Number.isFinite(high)))
          throw new Error("Choose a measure and enter a finite filter value.");
        let index = Number(measure.value), [direction, top] = choice.split(":");
        condition = top ? {
          kind: top,
          measure: index,
          value: number,
          ...direction === "bottom" ? { bottom: true } : {}
        } : {
          kind: choice,
          measure: index,
          value: number,
          ...between ? { value2: high } : {}
        };
      }
      return t.session.updatePivotTable(
        t.sheet,
        pivot.name,
        pivotConditionPatch(pivot, target.value, condition)
      ), true;
    }
  });
}
async function openPivotConnections(ctx) {
  let selected = selectedPivot(ctx);
  if (!selected) return;
  let { t, pivot } = selected, book = t.workbook.slicers;
  if (!book) return;
  let ids = t.workbook.sheets.map((sheet) => sheet.sheetId), list = el(ctx, "div", "xve-checklist");
  list.setAttribute("role", "group"), list.setAttribute("aria-label", ctx.t("Filter Connections"));
  let boxes = pivotFilterConnections(t.workbook, t.sheet, pivot.name).map((entry) => {
    let box = checkbox(ctx, entry.label, entry.connected);
    return box.wrapper.querySelector("span").textContent = entry.label, box.input.setAttribute("aria-label", entry.label), box.input.disabled = entry.connected && !entry.others.length, list.append(box.wrapper), { entry, input: box.input };
  });
  await showDialog(ctx, {
    name: "pivot-connections",
    heading: "Filter Connections",
    body: list,
    opened: () => boxes.find(({ input }) => !input.disabled)?.input.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let current = selectedPivot(ctx);
      if (current?.pivot !== pivot || current.t.session !== t.session || current.t.workbook.slicers !== book || current.t.workbook.sheets.length !== ids.length || ids.some((id, i) => current.t.workbook.sheets[i]?.sheetId !== id))
        throw new Error("The workbook changed. Reopen Report Connections.");
      return t.session.batch("Filter Connections", () => {
        for (let { entry, input } of boxes) {
          if (entry.connected === input.checked) continue;
          let refs = [...entry.others];
          input.checked && refs.push({ sheet: t.sheet, name: pivot.name }), t.session.setSlicerConnections(entry.cache, refs);
        }
      }), true;
    }
  });
}
async function openCalculatedField(ctx) {
  let selected = selectedPivot(ctx);
  if (!selected) return;
  let { t, pivot } = selected, legacy = pivot.calculatedField, existing = [
    ...legacy ? [{ name: legacy.name, formula: `${legacy.field}*${legacy.factor}` }] : [],
    ...pivot.formulaFields ?? []
  ], name = textInput(ctx, existing[0]?.name ?? "");
  name.maxLength = 255;
  let names = el(ctx, "datalist");
  names.id = `xve-calc-names-${Math.random().toString(36).slice(2)}`;
  for (let entry of existing) {
    let option = el(ctx, "option");
    option.value = entry.name, names.append(option);
  }
  name.setAttribute("list", names.id);
  let formula = textInput(ctx, existing[0] ? `=${existing[0].formula}` : "=");
  formula.maxLength = 8192;
  let fields = select(
    ctx,
    [...pivot.fields, ...existing.map((entry) => entry.name)].map((field2) => [field2, field2]),
    pivot.fields[0],
    true
  ), insert = button(ctx, "Insert Field");
  insert.addEventListener("click", () => {
    let at = formula.selectionStart ?? formula.value.length, end = formula.selectionEnd ?? at, text2 = pivotFormulaReference(fields.value);
    formula.setRangeText(text2, at, end, "end"), formula.focus();
  }), name.addEventListener("change", () => {
    let match = existing.find((entry) => entry.name === name.value.trim());
    match && (formula.value = `=${match.formula}`);
  }), await showDialog(ctx, {
    name: "pivot-calculated-field",
    heading: "Calculated Field",
    body: [
      names,
      field(ctx, "Name:", name),
      field(ctx, "Formula:", formula),
      field(ctx, "Fields:", fields),
      insert,
      text(ctx, "Clear the formula to delete the calculated field.")
    ],
    opened: () => name.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let label = name.value.trim(), body = formula.value.trim().replace(/^=/, "").trim(), known = existing.some((entry) => entry.name === label);
      if (!label || !body && !known)
        throw new Error("Enter a unique name and a formula over the PivotTable fields.");
      let formulaFields = body ? known ? existing.map((entry) => entry.name === label ? { name: label, formula: body } : entry) : [...existing, { name: label, formula: body }] : existing.filter((entry) => entry.name !== label), shown = new Set(pivot.additionalValues?.map((value) => value.field)), additionalValues = [
        ...pivot.additionalValues ?? [],
        ...legacy && !shown.has(legacy.name) ? [{ field: legacy.name, caption: legacy.caption }] : [],
        ...body && !known ? [{ field: label }] : []
      ];
      return t.session.updatePivotTable(t.sheet, pivot.name, {
        formulaFields,
        additionalValues,
        ...legacy ? { calculatedField: null } : {}
      }), true;
    }
  });
}

export { openCalculatedField, openPivotCondition, openPivotConnections, openPivotInput };
