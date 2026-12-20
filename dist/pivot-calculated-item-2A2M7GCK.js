import './chunk-NX7OJ4HQ.js';
import { selectedPivot, assertPivotEditingAvailable } from './chunk-43JYBO5P.js';
import { select, textInput, el, field, text } from './chunk-WF4LZ3FD.js';
import { button, showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { pivotRowFields, pivotColumnFields, calculatedItemFields, calculatedItemReference, pivotFilterItems, pivotPageItemLabel, pivotPageItems } from 'ooxml-core/xlsx';

async function openCalculatedItem(ctx) {
  let selected = selectedPivot(ctx);
  if (!selected) return;
  let { t, pivot } = selected, existing = pivot.calculatedItems ?? [], axes = [...pivotRowFields(pivot), ...pivotColumnFields(pivot)], eligible = new Set(calculatedItemFields(pivot)), choices = [
    .../* @__PURE__ */ new Set([
      ...existing.map((item) => item.field),
      ...axes.filter((field2) => eligible.has(field2))
    ])
  ], fields = select(
    ctx,
    choices.map((name2) => [name2, name2]),
    choices[0],
    true
  ), name = textInput(ctx, existing[0]?.name ?? "");
  name.maxLength = 255;
  let names = el(ctx, "datalist");
  names.id = `xve-calc-items-${Math.random().toString(36).slice(2)}`, name.setAttribute("list", names.id);
  let formula = textInput(ctx, existing[0] ? `=${existing[0].formula}` : "=");
  formula.maxLength = 8192;
  let items = select(ctx, [], void 0, true), scope = select(ctx, [], void 0, true), region = el(ctx, "div"), named = () => existing.find(
    (entry) => entry.field === fields.value && entry.name.toLowerCase() === name.value.trim().toLowerCase()
  ), readArea = () => [], chooseFormula = () => {
    let current = named();
    if (region.replaceChildren(), readArea = () => [], !current) return;
    if (scope.value !== "new") {
      let entry = scope.value ? current.overrides?.[Number(scope.value)] : void 0;
      formula.value = `=${entry?.formula ?? current.formula}`;
      return;
    }
    let picks = [];
    for (let axis of axes) {
      if (axis === current.field || !eligible.has(axis)) continue;
      let source = { ...pivot };
      delete source.calculatedItems;
      let values = pivotFilterItems(source, axis);
      if (!values?.length) continue;
      let input = select(
        ctx,
        [
          ["", ctx.t("(All)")],
          ...values.map((value, i) => [String(i), String(pivotPageItemLabel(value))])
        ],
        "",
        true
      ), row = el(ctx, "label");
      row.append(axis, input), region.append(row), picks.push(() => input.value ? [{ field: axis, item: values[Number(input.value)] }] : []);
    }
    readArea = () => picks.flatMap((pick) => pick()), formula.value = `=${current.formula}`;
  }, showAreas = () => {
    let current = named();
    scope.replaceChildren();
    let add = (label, value) => {
      let option = el(ctx, "option");
      option.value = value, option.textContent = label, scope.append(option);
    };
    add(ctx.t("Default formula"), "");
    for (let [i, entry] of (current?.overrides ?? []).entries())
      add(
        entry.when.map((rule) => `${rule.field} = ${pivotPageItemLabel(rule.item)}`).join(", "),
        String(i)
      );
    current && axes.some((axis) => axis !== current.field && eligible.has(axis)) && add(ctx.t("New intersection"), "new"), scope.disabled = scope.options.length <= 1, chooseFormula();
  };
  scope.addEventListener("change", chooseFormula);
  let fillItems = () => {
    let local = existing.filter((entry) => entry.field === fields.value);
    name.value = local[0]?.name ?? "", formula.value = local[0] ? `=${local[0].formula}` : "=", names.replaceChildren();
    for (let entry of local) {
      let option = el(ctx, "option");
      option.value = entry.name, names.append(option);
    }
    items.replaceChildren();
    for (let item of pivotPageItems(pivot, fields.value)) {
      let option = el(ctx, "option");
      option.value = option.textContent = String(pivotPageItemLabel(item)), items.append(option);
    }
    showAreas();
  };
  fillItems(), fields.addEventListener("change", fillItems);
  let insert = button(ctx, "Insert Item");
  insert.addEventListener("click", () => {
    if (!items.value) return;
    let at = formula.selectionStart ?? formula.value.length, end = formula.selectionEnd ?? at;
    formula.setRangeText(calculatedItemReference(fields.value, items.value), at, end, "end"), formula.focus();
  }), name.addEventListener("input", showAreas), await showDialog(ctx, {
    name: "pivot-calculated-item",
    heading: "Insert Calculated Item",
    body: [
      names,
      field(ctx, "Field:", fields),
      field(ctx, "Name:", name),
      field(ctx, "Formula scope:", scope),
      region,
      field(ctx, "Formula:", formula),
      field(ctx, "Items:", items),
      insert,
      text(
        ctx,
        "Clear an override to use the default formula. Clear the default to delete the item."
      )
    ],
    opened: () => name.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let label = name.value.trim(), body = formula.value.trim().replace(/^=/, "").trim(), matches = (item) => item.field === fields.value && item.name.toLowerCase() === label.toLowerCase(), known = named();
      if (!label || !fields.value || !body && !known)
        throw new Error("Enter a unique item name and a formula over the items of its field.");
      if (scope.value && known) {
        let overrides = [...known.overrides ?? []];
        if (scope.value === "new") {
          let when = readArea();
          if (!when.length || !body)
            throw new Error("Choose at least one item and enter a formula.");
          overrides.push({ when, formula: body });
        } else if (body) {
          let at = Number(scope.value);
          overrides[at] = { ...overrides[at], formula: body };
        } else overrides.splice(Number(scope.value), 1);
        let next = { ...known };
        overrides.length ? next.overrides = overrides : delete next.overrides;
        let calculatedItems2 = existing.map((entry2) => entry2 === known ? next : entry2);
        return t.session.updatePivotTable(t.sheet, pivot.name, { calculatedItems: calculatedItems2 }), true;
      }
      let entry = { ...known, field: fields.value, name: label, formula: body }, calculatedItems = body ? known ? existing.map((item) => matches(item) ? entry : item) : [...existing, entry] : existing.filter((item) => !matches(item));
      return t.session.updatePivotTable(t.sheet, pivot.name, { calculatedItems }), true;
    }
  });
}

export { openCalculatedItem };
