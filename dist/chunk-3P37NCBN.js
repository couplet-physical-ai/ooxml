import { callProvider } from './chunk-6TLAP6L6.js';
import { confirmDialog } from './chunk-NRC5S5AV.js';
import { listBox, el, text, textInput, textArea, checkbox, numberInput, invalid, field } from './chunk-WF4LZ3FD.js';
import { button, showDialog } from './chunk-HTFW6GJW.js';
import { queryTargets, REFRESH_MAX_COLUMNS, REFRESH_MAX_ROWS, applyConnectionData, RefreshError, connectionMessage, deleteConnection, connectionsOf, setConnectionProperties, ConnectionError } from 'ooxml-core/xlsx/links';
import { dataEditBlock, target, displayAddress } from 'ooxml-core/xlsx/ui';

var NO_PROVIDER = "Refreshing a connection needs the host to provide its data (customization.dataSources.connections).", messageOf = (error) => error instanceof Error ? error.message : String(error), describeConnection = (c) => ({
  id: c.id,
  name: c.name,
  kind: c.kind,
  ...c.description ? { description: c.description } : {},
  ...c.source ? { source: c.source } : {},
  ...c.queryName ? { queryName: c.queryName } : {}
});
function requireCurrent(ctx, t, connection) {
  let blocked = dataEditBlock(ctx);
  if (blocked) throw new Error(blocked);
  if (ctx.session() !== t.session || !connectionsOf(t.workbook).includes(connection))
    throw new Error("This query table cannot be refreshed.");
}
async function refreshConnection(ctx, t, connection) {
  let provider = ctx.dataSources?.()?.connections, blocked = dataEditBlock(ctx);
  if (blocked) return { ok: false, message: ctx.t(blocked) };
  if (!provider) return { ok: false, message: ctx.t(NO_PROVIDER) };
  let descriptor = describeConnection(connection);
  if (provider.canRefresh && !provider.canRefresh(descriptor))
    return { ok: false, message: ctx.t("The host cannot refresh this connection.") };
  let targets = queryTargets(t.workbook, connection.id);
  if (!targets.length) return { ok: false, message: ctx.t("No query table uses this connection.") };
  if (targets.some((target2) => target2.disabled))
    return { ok: false, message: ctx.t("This query table cannot be refreshed.") };
  try {
    requireCurrent(ctx, t, connection);
    let changed = !1, stop = t.session.onChange(() => {
      changed = !0;
    }), result = await callProvider(
      (signal) => provider.refresh({
        connection: descriptor,
        maxRows: REFRESH_MAX_ROWS,
        maxColumns: REFRESH_MAX_COLUMNS,
        signal
      })
    ).finally(stop);
    if (requireCurrent(ctx, t, connection), changed || ctx.dataSources?.()?.connections !== provider)
      throw new Error(
        "The workbook changed during refresh. Refresh again to use the current data."
      );
    let outcomes = applyConnectionData(t.session, connection.id, result), rows = outcomes.reduce((n, o) => n + o.rows, 0);
    return {
      ok: !0,
      message: ctx.t("{name}: {rows} row(s) loaded.", { name: connection.name, rows }) + (outcomes.some((o) => o.truncated) ? ` ${ctx.t("Some data was cut to fit the limits.")}` : "")
    };
  } catch (error) {
    let text2 = error instanceof RefreshError ? error.message : messageOf(error), where = error instanceof RefreshError && error.cell ? ` (${error.cell})` : "";
    return { ok: false, message: `${connection.name}: ${ctx.t(text2)}${where}` };
  }
}
async function properties(ctx, t, c) {
  let name = textInput(ctx, c.name), description = textArea(ctx, c.description ?? "", 3), background = checkbox(ctx, "Enable background refresh", c.background), every = checkbox(ctx, "Refresh every", c.interval !== void 0), minutes = numberInput(ctx, c.interval ?? 60, 1, 32767);
  minutes.setAttribute("aria-label", ctx.t("minutes"));
  let unit = el(ctx, "span", "xve-field-label");
  unit.textContent = ctx.t("minutes");
  let onLoad = checkbox(ctx, "Refresh data when opening the file", c.refreshOnLoad), interval = el(ctx, "div", "xve-row");
  return interval.append(every.wrapper, minutes, unit), await showDialog(ctx, {
    name: "connection-properties",
    heading: "Connection Properties",
    body: [
      field(ctx, "Connection name:", name),
      field(ctx, "Description:", description),
      background.wrapper,
      interval,
      onLoad.wrapper
    ],
    opened: () => name.focus(),
    submit: () => {
      name.removeAttribute("aria-invalid");
      try {
        return requireCurrent(ctx, t, c), setConnectionProperties(t.session, c.id, {
          name: name.value,
          description: description.value,
          background: background.input.checked,
          refreshOnLoad: onLoad.input.checked,
          interval: every.input.checked ? Number(minutes.value) : null
        }), !0;
      } catch (error) {
        if (error instanceof ConnectionError)
          return invalid(ctx, error.problem === "interval" ? minutes : name, error.message);
        throw error;
      }
    }
  }) === true;
}
function openConnections(ctx) {
  let found = target(ctx);
  if (!found) return Promise.resolve(void 0);
  let t = found, list = listBox(ctx, "Connections", () => sync()), details = el(ctx, "div", "xve-note");
  details.setAttribute("role", "status");
  let power = text(
    ctx,
    "Power Query (M) queries are kept in the file but run only in Microsoft Excel. Refreshing needs data from the host."
  ), props = button(ctx, "Properties..."), refresh = button(ctx, "Refresh"), del = button(ctx, "Delete"), provider = ctx.dataSources?.()?.connections, all = () => connectionsOf(t.workbook), chosen = () => {
    let id = Number(list.value());
    return all().find((c) => c.id === id);
  }, last = "";
  function sync() {
    let c = chosen(), blocked = dataEditBlock(ctx), reason = blocked ? ctx.t(blocked) : "";
    props.disabled = !c || !!blocked, del.disabled = !c || !!blocked || !!c.usedElsewhere, props.title = reason, del.title = reason || (c?.usedElsewhere ? ctx.t(connectionMessage("in-use")) : "");
    let targets = c ? queryTargets(t.workbook, c.id) : [], disabled = targets.some((target2) => target2.disabled), usable = !!c && !!provider && !blocked && targets.length > 0 && !disabled;
    if (refresh.disabled = !usable, refresh.title = reason || (provider ? disabled ? ctx.t("This query table cannot be refreshed.") : c && !usable ? ctx.t("No query table uses this connection.") : "" : ctx.t(NO_PROVIDER)), !c) {
      details.textContent = ctx.t("This workbook has no data connections.");
      return;
    }
    let parts = [
      `${ctx.t("Type")}: ${ctx.t(c.powerQuery ? "Power Query" : c.kind)}`,
      c.queryName ? `${ctx.t("Query")}: ${c.queryName}` : "",
      c.source ? `${ctx.t("Source")}: ${displayAddress(c.source)}` : "",
      c.queryTables.length ? `${ctx.t("Loaded to")}: ${c.queryTables.join(", ")}` : "",
      c.description ?? "",
      last
    ].filter(Boolean);
    details.textContent = parts.join(". ");
  }
  let rebuild = () => {
    let keep = list.value();
    list.setItems(all().map((c) => [String(c.id), c.name])), all().length && list.select(
      keep !== void 0 && all().some((c) => String(c.id) === keep) ? keep : String(all()[0]?.id)
    ), sync();
  };
  return props.addEventListener("click", () => {
    let c = chosen();
    c && properties(ctx, t, c).then(rebuild);
  }), refresh.addEventListener("click", () => {
    let c = chosen();
    c && (refresh.disabled = true, refreshConnection(ctx, t, c).then((result) => {
      last = result.message, ctx.toast(result.message, result.ok ? "info" : "warning"), rebuild();
    }));
  }), del.addEventListener("click", () => {
    let c = chosen();
    c && confirmDialog(ctx, {
      heading: "Delete Connection",
      message: c.queryTables.length ? "Deleting this connection stops its query tables from refreshing. The data stays in the sheet. You can undo this." : "Delete this connection? You can undo this.",
      okLabel: "Delete"
    }).then((ok) => {
      if (ok) {
        try {
          requireCurrent(ctx, t, c), deleteConnection(t.session, c.id);
        } catch (error) {
          ctx.toast(ctx.t(messageOf(error)), "warning");
        }
        last = "", rebuild();
      }
    });
  }), rebuild(), showDialog(ctx, {
    name: "queries-connections",
    heading: "Queries & Connections",
    okLabel: null,
    cancelLabel: "Close",
    wide: true,
    buttons: [props, refresh, del],
    body: [list.element, details, power],
    opened: () => list.element.focus()
  }).then(() => {
  });
}

export { openConnections, refreshConnection };
