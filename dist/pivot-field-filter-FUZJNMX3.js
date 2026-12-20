import { openPivotTable } from './chunk-NIPGK5IB.js';
import './chunk-CJMPS4RE.js';
import { assertPivotEditingAvailable } from './chunk-43JYBO5P.js';
import { select, el, field, textInput, checkbox } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { PIVOT_DATE_COMPARISONS, PIVOT_DATE_RELATIVE, PIVOT_DATE_CALENDAR, pivotChartTable, pivotTableAt, pivotRowFields, pivotColumnFields, pivotDateFilterField, pivotConditionPatch, pivotFilterItems, hiddenItemKeys, pivotValueKey, formatValue, pivotDateFormat, pivotPageItemLabel, pivotFieldCondition, isDateCondition, parseCellInput } from 'ooxml-core/xlsx';
import { target } from 'ooxml-core/xlsx/ui';

var COMPARISON_LABELS = {
  dateEqual: "Equals...",
  dateNotEqual: "Does Not Equal...",
  dateOlderThan: "Before...",
  dateOlderThanOrEqual: "Before Or Equal To...",
  dateNewerThan: "After...",
  dateNewerThanOrEqual: "After Or Equal To...",
  dateBetween: "Between...",
  dateNotBetween: "Not Between..."
}, RELATIVE_LABELS = {
  tomorrow: "Tomorrow",
  today: "Today",
  yesterday: "Yesterday",
  nextWeek: "Next Week",
  thisWeek: "This Week",
  lastWeek: "Last Week",
  nextMonth: "Next Month",
  thisMonth: "This Month",
  lastMonth: "Last Month",
  nextQuarter: "Next Quarter",
  thisQuarter: "This Quarter",
  lastQuarter: "Last Quarter",
  nextYear: "Next Year",
  thisYear: "This Year",
  lastYear: "Last Year",
  yearToDate: "Year to Date"
}, MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December"
], calendarLabel = (kind) => kind.startsWith("Q") ? `Quarter ${kind.slice(1)}` : MONTHS[Number(kind.slice(1)) - 1], DATE_FILTER_CHOICES = [
  ["", "(None)"],
  ...PIVOT_DATE_COMPARISONS.map((kind) => [kind, COMPARISON_LABELS[kind]]),
  ...PIVOT_DATE_RELATIVE.map((kind) => [kind, RELATIVE_LABELS[kind]]),
  ...PIVOT_DATE_CALENDAR.map((kind) => [kind, calendarLabel(kind)])
];
function dateFilterSection(ctx, pivot) {
  let date1904 = ctx.session()?.workbook.date1904 ?? false, kind = select(ctx, DATE_FILTER_CHOICES, ""), value = textInput(ctx, ""), value2 = textInput(ctx, ""), whole = checkbox(ctx, "Whole Days", true), kindRow = field(ctx, "Date Filters", kind), valueRow = field(ctx, "Value:", value), value2Row = field(ctx, "And:", value2), target2, show = (date) => date === void 0 || target2 === void 0 ? "" : formatValue(date, pivotDateFormat(pivot, target2), { date1904 }).text, sync = () => {
    let choice = kind.value, comparison = PIVOT_DATE_COMPARISONS.includes(choice);
    kindRow.hidden = target2 === void 0, valueRow.hidden = target2 === void 0 || !comparison, value2Row.hidden = valueRow.hidden || !choice.endsWith("Between"), whole.wrapper.hidden = valueRow.hidden;
  };
  kind.addEventListener("change", sync);
  let parse = (input) => {
    let parsed = parseCellInput(input.value.trim(), { date1904 }).value;
    if (typeof parsed != "number" || !Number.isFinite(parsed))
      throw new Error("Enter valid dates for the date filter.");
    return parsed;
  };
  return {
    nodes: [kindRow, valueRow, value2Row, whole.wrapper],
    show(name) {
      target2 = pivotDateFilterField(pivot, name);
      let current = target2 ? pivotFieldCondition(pivot, target2) : void 0, dated = current && isDateCondition(current) ? current : void 0;
      kind.value = dated?.kind ?? "";
      let compared = dated && PIVOT_DATE_COMPARISONS.includes(dated.kind) ? dated : void 0;
      value.value = compared ? show(compared.value) : "", value2.value = compared ? show(compared.value2) : "", whole.input.checked = compared ? !!compared.wholeDay : true, sync();
    },
    read() {
      if (target2 === void 0) return;
      let choice = kind.value, existing = pivotFieldCondition(pivot, target2);
      if (!choice && existing && !isDateCondition(existing)) return;
      if (!choice) return { field: target2, condition: null };
      if (!PIVOT_DATE_COMPARISONS.includes(choice))
        return { field: target2, condition: { kind: choice } };
      let between = choice.endsWith("Between"), wholeDay = whole.input.checked, low = parse(value), high = between ? parse(value2) : void 0;
      return {
        field: target2,
        condition: {
          kind: choice,
          value: wholeDay ? Math.floor(low) : low,
          ...high !== void 0 ? { value2: wholeDay ? Math.floor(high) : high } : {},
          ...wholeDay ? { wholeDay: true } : {}
        }
      };
    }
  };
}

// src/xlsx/dialogs/pivot-field-filter.ts
function openPivotChartField(ctx, props) {
  let t = target(ctx), bound = t && pivotChartTable(t.workbook, props.chart);
  if (bound)
    return props.role === "value" || props.role === "filter" || !bound.pivot.fields.includes(props.field) ? openPivotTable(ctx, { kind: "settings", binding: { ...bound, role: props.role } }) : openItems(ctx, bound.sheet, bound.pivot, props.field);
}
function openPivotFieldFilter(ctx) {
  let t = target(ctx), pivot = t && pivotTableAt(t.ws, t.active);
  if (t && pivot) return openItems(ctx, t.sheet, pivot);
}
function openItems(ctx, sheet, pivot, initial) {
  let t = target(ctx);
  if (!t) return;
  let fields = [...pivotRowFields(pivot), ...pivotColumnFields(pivot)].filter(
    (name) => pivot.fields.includes(name) || pivotDateFilterField(pivot, name) !== void 0
  ), dates = dateFilterSection(ctx, pivot), choice = select(
    ctx,
    fields.map((name) => [name, name]),
    initial ?? fields[0],
    true
  ), list = el(ctx, "div");
  list.setAttribute("role", "group");
  let date1904 = t.workbook.date1904, describe = () => {
    list.setAttribute("aria-label", choice.value), dates.show(choice.value);
    let dated = pivot.dateFields?.includes(choice.value) ?? false, items2 = pivotFilterItems(pivot, choice.value), hidden = hiddenItemKeys(pivot, choice.value);
    if (!items2?.length)
      return list.textContent = ctx.t("This field has no supported items or has too many items to list."), [];
    let controls = items2.map((value) => {
      let label = el(ctx, "label", "xve-check"), input = el(ctx, "input");
      input.type = "checkbox", input.checked = !hidden.has(pivotValueKey(value));
      let name = value === null || value === "" ? ctx.t("(blank)") : dated && typeof value == "number" ? formatValue(value, pivotDateFormat(pivot, choice.value), { date1904 }).text : String(pivotPageItemLabel(value));
      return label.append(input, name), { label, input, value };
    });
    return list.replaceChildren(...controls.map(({ label }) => label)), controls;
  }, items = describe();
  return choice.addEventListener("change", () => {
    items = describe();
  }), showDialog(ctx, {
    name: "pivot-field-filter",
    heading: "Filter PivotTable Field",
    body: [field(ctx, "Field:", choice), ...dates.nodes, list],
    opened: () => choice.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let date = dates.read(), conditions = date ? pivotConditionPatch(pivot, date.field, date.condition) : void 0;
      if (!items.length)
        return conditions && t.session.updatePivotTable(sheet, pivot.name, conditions), true;
      let hidden = items.filter(({ input }) => !input.checked).map(({ value }) => value), filters = (pivot.itemFilters ?? []).filter((entry) => entry.field !== choice.value);
      return hidden.length && filters.push({ field: choice.value, hidden }), t.session.updatePivotTable(sheet, pivot.name, { itemFilters: filters, ...conditions }), true;
    }
  });
}

export { openPivotChartField, openPivotFieldFilter };
