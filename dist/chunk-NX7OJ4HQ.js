import { pivotEditing, selectedPivot } from './chunk-43JYBO5P.js';
import { pivotGroupableFields, pivotGroupableDateFields, pivotSubtotalFields, pivotChartTable, pivotChartButtons } from 'ooxml-core/xlsx';
import { editing, icon, structureLocked, target, activeChart } from 'ooxml-core/xlsx/ui';

// src/xlsx/pivot-chart-fields.ts
var PIVOT_CHART_FIELDS = [
  { role: "filter", label: "Report filter", command: "chart.pivot-field-buttons-filter" },
  { role: "axis", label: "Axis field", command: "chart.pivot-field-buttons-axis" },
  { role: "legend", label: "Legend field", command: "chart.pivot-field-buttons-legend" },
  { role: "value", label: "Value field", command: "chart.pivot-field-buttons-value" }
];

// src/xlsx/commands/pivots.ts
var selected = selectedPivot;
function fieldButtons(id, label, role) {
  let checked = (ctx) => {
    let chart = activeChart(ctx)?.chart;
    if (!chart?.chartSpace?.pivotSource) return false;
    let visible = pivotChartButtons(chart);
    return role ? visible.has(role) : visible.size > 0;
  };
  return editing({
    id,
    label,
    icon: icon("filter"),
    lock: "objects",
    unavailable: "Select an editable PivotChart linked to a worksheet PivotTable.",
    enabled: (ctx) => {
      let chart = activeChart(ctx)?.chart, workbook = ctx.workbook();
      return !!chart && !!workbook && !chart.editBlocked && !!pivotChartTable(workbook, chart);
    },
    checked,
    run: (ctx) => {
      let t = target(ctx), active = activeChart(ctx);
      t && active && t.session.showPivotChartButtons(t.sheet, active.index, !checked(ctx), role);
    }
  });
}
function pivotCommands() {
  return [
    // A new PivotTable is shared like any other, whichever cell it starts from.
    editing({
      id: "insert.pivot-table",
      label: "PivotTable",
      icon: icon("table"),
      lock: "objects",
      run: (ctx) => {
        ctx.dialogs.open("create-pivot-table");
      }
    }),
    pivotEditing({
      id: "insert.pivot-chart",
      label: "PivotChart",
      icon: icon("chartType"),
      lock: "objects",
      unavailable: "Select a source range, table or PivotTable in an editable workbook.",
      enabled: (ctx) => !!selected(ctx) || !structureLocked(ctx) && target(ctx)?.ranges.length === 1,
      run: async (ctx) => (await import('./pivot-charts-MLR4I4GV.js')).insertPivotChart(ctx)
    }),
    pivotEditing({
      id: "insert.recommended-pivot-tables",
      label: "Recommended PivotTables",
      icon: icon("table"),
      lock: "objects",
      unavailable: "Select a source range or table in an editable workbook.",
      enabled: (ctx) => !structureLocked(ctx) && (!!selected(ctx) || target(ctx)?.ranges.length === 1),
      run: async (ctx) => (await import('./pivot-charts-MLR4I4GV.js')).openRecommendedPivotTables(ctx)
    }),
    fieldButtons("chart.pivot-field-buttons", "Field Buttons"),
    ...PIVOT_CHART_FIELDS.map(({ command, label, role }) => fieldButtons(command, label, role)),
    pivotEditing({
      id: "pivot.filter-field",
      label: "Filter PivotTable Field",
      icon: icon("filter"),
      lock: "objects",
      unavailable: "Select a PivotTable to filter its fields.",
      enabled: (ctx) => !!selected(ctx),
      run: (ctx) => {
        ctx.dialogs.open("pivot-field-filter");
      }
    }),
    pivotEditing({
      id: "pivot.settings",
      label: "PivotTable Settings",
      icon: icon("table"),
      lock: "objects",
      enabled: (ctx) => !!selected(ctx),
      run: (ctx) => {
        ctx.dialogs.open("pivot-settings");
      }
    }),
    pivotEditing({
      id: "pivot.refresh",
      label: "Refresh PivotTable",
      icon: icon("table"),
      lock: "objects",
      enabled: (ctx) => !!selected(ctx),
      run: (ctx) => {
        let selection = selected(ctx);
        selection && selection.t.session.refreshPivotTable(selection.t.sheet, selection.pivot.name);
      }
    }),
    pivotEditing({
      id: "pivot.group",
      label: "Group Field",
      icon: icon("table"),
      lock: "objects",
      enabled: (ctx) => {
        let selection = selected(ctx);
        return !!selection && pivotGroupableFields(selection.pivot).length > 0;
      },
      run: (ctx) => {
        ctx.dialogs.open("pivot-group");
      }
    }),
    pivotEditing({
      id: "pivot.group-selection",
      label: "Group Selection",
      icon: icon("table"),
      lock: "objects",
      enabled: (ctx) => {
        let selection = selected(ctx), workbook = ctx.workbook();
        return !!selection && !!workbook && ((selection.pivot.dateGroups?.length ?? 0) > 0 || pivotGroupableDateFields(workbook, selection.t.sheet, selection.pivot).length > 0);
      },
      run: (ctx) => {
        ctx.dialogs.open("pivot-group-dates");
      }
    }),
    pivotEditing({
      id: "pivot.ungroup",
      label: "Ungroup",
      icon: icon("table"),
      lock: "objects",
      enabled: (ctx) => {
        let pivot = selected(ctx)?.pivot;
        return !!(pivot?.fieldGroups?.length || pivot?.dateGroups?.length);
      },
      run: (ctx) => {
        let selection = selected(ctx);
        selection && selection.t.session.updatePivotTable(selection.t.sheet, selection.pivot.name, {
          fieldGroups: [],
          dateGroups: []
        });
      }
    }),
    pivotEditing({
      id: "pivot.field-settings",
      label: "Field Settings",
      icon: icon("table"),
      lock: "objects",
      enabled: (ctx) => {
        let pivot = selected(ctx)?.pivot;
        return !!pivot && pivotSubtotalFields(pivot).length > 0;
      },
      run: (ctx) => {
        ctx.dialogs.open("pivot-field-settings");
      }
    }),
    pivotEditing({
      id: "pivot.delete",
      label: "Delete PivotTable",
      icon: icon("clear"),
      lock: "objects",
      enabled: (ctx) => !!selected(ctx),
      run: (ctx) => {
        let selection = selected(ctx);
        selection && selection.t.session.deletePivotTable(selection.t.sheet, selection.pivot.name);
      }
    })
  ];
}

export { PIVOT_CHART_FIELDS, pivotCommands };
