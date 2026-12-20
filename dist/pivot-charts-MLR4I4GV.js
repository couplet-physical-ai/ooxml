import { openPivotTable } from './chunk-NIPGK5IB.js';
import { loadChartUiKit } from './chunk-RJWGCC4B.js';
import './chunk-CJMPS4RE.js';
import './chunk-43JYBO5P.js';
import { text, select, el, field } from './chunk-WF4LZ3FD.js';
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
import { pivotTableAt, pivotSourceRange, recommendedPivotTables, rangeContains, formatRange } from 'ooxml-core/xlsx';
import { target, tableAt, regionOf } from 'ooxml-core/xlsx/ui';

function selectedPivotSource(t) {
  if (t.ranges.length !== 1) throw new Error("Select the source range or a table.");
  let table = tableAt(t.ws, t.active);
  return table?.headerRow && rangeContains(table.range, t.range.start) && rangeContains(table.range, t.range.end) ? table.name : formatRange(regionOf(t, 1e5));
}
function pivotChartAnchor(pivot) {
  let { start, end } = pivot.location;
  return {
    from: { ...end.col < 16380 ? { row: start.row, col: end.col + 2 } : { row: Math.min(end.row + 2, 1048575), col: start.col }, rowOffset: 0, colOffset: 0 },
    ext: { cx: 4572e3, cy: 2743200 }
  };
}
async function insertPivotChart(ctx) {
  let t = target(ctx);
  if (!t) return;
  await loadChartUiKit();
  let pivot = pivotTableAt(t.ws, t.active);
  if (!pivot) {
    await openPivotTable(ctx, {
      kind: "chart",
      source: selectedPivotSource(t),
      create: (at, options) => {
        let source = pivotSourceRange(t.workbook, t.sheet, options.source).source, host = t.sheet, index2 = 0;
        t.session.batch("PivotChart", () => {
          host = t.session.addSheet();
          let name = t.session.createPivotTable(host, at, { ...options, source }), created = t.workbook.sheets[host]?.pivotTables?.find(
            (entry) => entry.name === name
          );
          if (!created) throw new Error("The selected PivotTable is not available.");
          index2 = t.session.addPivotChart(host, host, name, pivotChartAnchor(created));
        }), ctx.setActiveSheet(host), ctx.selection.set({ drawing: index2 });
      }
    });
    return;
  }
  let index = t.session.addPivotChart(t.sheet, t.sheet, pivot.name, pivotChartAnchor(pivot));
  ctx.selection.set({ drawing: index });
}
async function openRecommendedPivotTables(ctx) {
  let t = target(ctx);
  if (!t) return;
  let options = await recommendedPivotTables(
    t.workbook,
    t.sheet,
    pivotTableAt(t.ws, t.active)?.source ?? selectedPivotSource(t),
    ctx.locale()
  );
  if (t.session !== ctx.session() || t.sheet !== ctx.activeSheet()) return;
  if (!options.length) {
    await showDialog(ctx, {
      name: "recommended-pivot-tables",
      heading: "Recommended PivotTables",
      body: text(
        ctx,
        "No recommendations for this source. Select data with headers and a numeric field."
      ),
      okLabel: null
    });
    return;
  }
  let choice = select(
    ctx,
    options.map(({ options: options2 }, index) => [
      String(index),
      ctx.t(options2.dateGroups ? "{value} by {field} (year and month)" : "{value} by {field}", {
        value: options2.valueField,
        field: options2.rowField
      })
    ]),
    "0",
    true
  ), preview = el(ctx, "table");
  preview.setAttribute("aria-label", ctx.t("Preview"));
  let previewBox = el(ctx, "div", "xve-results");
  previewBox.append(preview);
  let render = () => {
    let rows = (options[Number(choice.value)]?.preview ?? []).map((values, index) => {
      let tr = el(ctx, "tr");
      return values.forEach((value) => {
        let cell = el(ctx, index === 0 ? "th" : "td");
        cell.textContent = value && typeof value == "object" ? value.error : String(value ?? ""), tr.append(cell);
      }), tr;
    });
    preview.replaceChildren(...rows);
  };
  choice.addEventListener("change", render), render(), await showDialog(ctx, {
    name: "recommended-pivot-tables",
    heading: "Recommended PivotTables",
    body: [
      field(ctx, "PivotTable", choice),
      text(ctx, "Preview uses a sample of the source data."),
      previewBox
    ],
    okLabel: "Insert",
    opened: () => choice.focus(),
    submit: () => {
      let report = options[Number(choice.value)];
      if (!report) return;
      let sheet = t.sheet, destination = { row: 2, col: 0 };
      return t.session.batch("Recommended PivotTables", () => {
        sheet = t.session.addSheet(), t.session.createPivotTable(sheet, destination, report.options);
      }), ctx.setActiveSheet(sheet), ctx.selection.set({
        ranges: [{ start: destination, end: destination }],
        active: destination,
        anchor: destination
      }), true;
    }
  });
}

export { insertPivotChart, openRecommendedPivotTables };
