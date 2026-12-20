import { csvImportOptions } from './chunk-FYG2QEIY.js';
import { select, field } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-T6EMGSYR.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import { pickFile } from './chunk-KELTLSIO.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { target } from 'ooxml-core/xlsx/ui';

var ACCEPT = { text: ".csv,.tsv,.txt", workbook: ".xlsx,.xlsm,.xlsb,.xls" };
function showConversionWarnings(ctx, warnings) {
  let doc = ctx.host.ownerDocument, list = doc.createElement("ul");
  list.className = "xve-checklist";
  let shown = warnings.slice(0, 20);
  for (let warning of shown) {
    let item = doc.createElement("li");
    item.textContent = warning, list.append(item);
  }
  let body = [list];
  if (shown.length < warnings.length) {
    let more = doc.createElement("p");
    more.textContent = ctx.t("Showing {shown} of {count} conversion warnings.", {
      shown: shown.length,
      count: warnings.length
    }), body.push(more);
  }
  showDialog(ctx, {
    name: "csv-conversions",
    heading: "CSV conversion warnings",
    body,
    okLabel: null
  });
}
async function openGetData(ctx, props) {
  let t = target(ctx);
  if (!t) return;
  let kind = props.kind ?? "text", file = await pickFile(ctx.root, ACCEPT[kind]);
  if (file)
    try {
      let { loadWorkbook, importAsTable } = await import('ooxml-core/xlsx/load'), source = await loadWorkbook(file.bytes, {
        fileName: file.name,
        csv: csvImportOptions()
      }), sheet, named = source.sheets.filter((s) => s.rows.size > 0);
      if (kind === "workbook" && named.length > 1) {
        let picker = select(
          ctx,
          named.map((s) => [String(source.sheets.indexOf(s)), s.name]),
          void 0,
          !0
        ), chosen = await showDialog(ctx, {
          name: "get-data-sheet",
          heading: "Select Sheet",
          body: [field(ctx, "Sheet:", picker)],
          opened: () => picker.focus(),
          submit: () => Number(picker.value)
        });
        if (chosen === void 0) return;
        sheet = chosen;
      }
      if (target(ctx)?.session !== t.session) return;
      let result = importAsTable(
        t.session,
        source,
        sheet === void 0 ? {} : { sheet }
      );
      t.session.workbook.activeSheet = result.sheet, ctx.setActiveSheet(result.sheet), ctx.toast(
        ctx.t(
          result.truncated ? "Loaded {name}; some data was cut to fit the limits." : "Loaded {name}.",
          {
            name: file.name
          }
        ),
        result.truncated ? "warning" : "info"
      ), source.format === "csv" && source.warnings.length && showConversionWarnings(ctx, source.warnings);
    } catch (error) {
      let { GetDataError } = await import('ooxml-core/xlsx/load'), message = error instanceof GetDataError ? error.message : `${ctx.t("The file could not be loaded.")} ${error instanceof Error ? error.message : ""}`;
      ctx.toast(ctx.t(message.trim()), "warning");
    }
}

export { openGetData };
