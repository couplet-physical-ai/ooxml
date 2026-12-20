import { refreshConnection } from './chunk-3P37NCBN.js';
import './chunk-6TLAP6L6.js';
import './chunk-NRC5S5AV.js';
import './chunk-WF4LZ3FD.js';
import './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { connectionsOf, queryTargets } from 'ooxml-core/xlsx/links';
import { target, dataEditBlock } from 'ooxml-core/xlsx/ui';

async function refreshAll(ctx) {
  let t = target(ctx);
  if (!t) return;
  let provider = ctx.dataSources?.()?.connections, failures = [], refreshed = 0, blocked = dataEditBlock(ctx);
  if (provider && !blocked)
    for (let connection of connectionsOf(t.workbook)) {
      if (!queryTargets(t.workbook, connection.id).length) continue;
      let result = await refreshConnection(ctx, t, connection);
      result.ok ? refreshed++ : failures.push(result.message);
    }
  try {
    t.session.refreshAllPivotTables();
  } catch {
  }
  t.session.calculateNow({ full: true }), ctx.requestRender(), failures.length ? ctx.toast(failures[0] ?? "", "warning") : refreshed ? ctx.toast(ctx.t("Refreshed {count} connection(s).", { count: refreshed }), "info") : blocked && connectionsOf(t.workbook).length ? ctx.toast(ctx.t(blocked), "info") : !provider && connectionsOf(t.workbook).length && ctx.toast(
    ctx.t("Recalculated. Connections were not refreshed because the host provides no data."),
    "info"
  );
}

export { refreshAll };
