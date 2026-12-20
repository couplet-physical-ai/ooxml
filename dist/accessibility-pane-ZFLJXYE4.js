import { setDrawingSelection } from './chunk-TQ3S3PT2.js';
import { checkAccessibility, cellView, formatAddress, formatRange } from 'ooxml-core/xlsx';
import { readableTextColor } from 'ooxml-core/color';
import { sheetLocked } from 'ooxml-core/xlsx/ui';

var SECTIONS = ["error", "warning", "tip"];
function place(ctx, issue) {
  let { location: at, sheetName } = issue, where = at.kind === "cell" ? formatAddress(at.at) : at.kind === "range" || at.kind === "table" ? formatRange(at.range) : "";
  return where ? `${sheetName}!${where}` : sheetName || ctx.t("Sheet");
}
function message(ctx, issue) {
  let name = issue.subject ?? "", spot = place(ctx, issue);
  switch (issue.rule) {
    case "missing-alt-text":
      return ctx.t("Missing alt text: {name} ({place})", {
        name: name || ctx.t("Object"),
        place: spot
      });
    case "no-header-row":
      return ctx.t("No header row specified: {name} ({place})", { name, place: spot });
    case "merged-cells":
      return ctx.t("Merged cells: {place}", { place: spot });
    case "default-sheet-name":
      return ctx.t("Default sheet name: {name}", { name });
    case "low-contrast":
      return ctx.t("Hard-to-read text contrast: {name} ({place})", { name, place: spot });
    case "unclear-hyperlink":
      return ctx.t("Unclear hyperlink text: {name} ({place})", { name, place: spot });
    case "hidden-sheet":
      return ctx.t("Hidden sheet: {name}", { name });
    case "reading-order":
      return ctx.t("Check reading order: {name}", { name });
  }
}
function fixLabel(ctx, issue) {
  switch (issue.rule) {
    case "missing-alt-text":
      return ctx.t("Add Alt Text");
    case "no-header-row":
      return ctx.t("Turn On Header Row");
    case "merged-cells":
      return ctx.t("Unmerge Cells");
    case "default-sheet-name":
      return ctx.t("Rename Sheet");
    case "low-contrast":
      return ctx.t("Use Readable Text Color");
    default:
      return;
  }
}
function goTo(ctx, issue) {
  ctx.activeSheet() !== issue.sheet && ctx.setActiveSheet(issue.sheet);
  let { location } = issue, to;
  if (location.kind === "cell" ? to = location.at : (location.kind === "range" || location.kind === "table") && (to = location.range.start), location.kind === "drawing") {
    let drawing = ctx.workbook()?.sheets[issue.sheet]?.drawings[location.index];
    setDrawingSelection(ctx, [location.index]), drawing && ctx.grid()?.scrollTo(drawing.anchor.from);
    return;
  }
  if (!to) return;
  let range = location.kind === "range" || location.kind === "table" ? location.range : { start: to, end: to };
  ctx.selection.set({ active: to, anchor: to, ranges: [range] }), ctx.grid()?.scrollTo(to);
}
function canFix(ctx, issue) {
  if (ctx.readOnly() || !ctx.session()) return false;
  if (issue.rule === "default-sheet-name") return !ctx.workbook()?.structureLocked;
  if (issue.location.kind === "sheet") return false;
  let sheet = ctx.workbook()?.sheets[issue.sheet];
  if (issue.rule === "missing-alt-text") {
    let drawing = issue.location.kind === "drawing" ? sheet?.drawings[issue.location.index] : void 0;
    return !!drawing && (drawing.kind === "image" || drawing.kind === "unsupported" && !!drawing.shape) && !sheetLocked(ctx, "objects");
  }
  return !sheet?.protection?.sheet;
}
async function fix(ctx, issue) {
  let session = ctx.session(), sheet = session?.workbook.sheets[issue.sheet];
  if (!session || !sheet) return;
  let { location } = issue;
  switch (issue.rule) {
    case "missing-alt-text":
      if (location.kind !== "drawing") return;
      goTo(ctx, issue), await ctx.commands.run("drawing.alt-text");
      return;
    case "no-header-row":
      location.kind === "table" && session.updateTable(issue.sheet, location.name, { headerRow: true });
      return;
    case "merged-cells":
      location.kind === "range" && session.unmerge(issue.sheet, location.range);
      return;
    case "low-contrast": {
      if (location.kind !== "cell") return;
      let view = cellView(session.workbook, issue.sheet, location.at.row, location.at.col), fill = view.fill && "background" in view.fill ? view.fill.background : "#ffffff", rgb = readableTextColor(fill).replace("#", "").toUpperCase();
      session.applyStyle(issue.sheet, [{ start: location.at, end: location.at }], {
        font: { color: { rgb: `FF${rgb}` } }
      });
      return;
    }
    case "default-sheet-name":
      await ctx.dialogs.open("rename-sheet", issue.sheet);
      return;
    default:
      return;
  }
}
function createAccessibilityPane(ctx, element) {
  let doc = element.ownerDocument, opener = null, heading = doc.createElement("h2"), close = doc.createElement("button");
  close.type = "button", close.className = "xve-icon-button", close.textContent = "\xD7";
  let header = doc.createElement("header");
  header.append(heading, close);
  let list = doc.createElement("div");
  element.append(header, list);
  function dismiss() {
    element.hidden = true, ctx.requestRender(), opener instanceof HTMLElement && opener.isConnected ? opener.focus({ preventScroll: true }) : ctx.grid()?.focus(), opener = null;
  }
  close.addEventListener("click", dismiss), element.addEventListener("keydown", (event) => {
    event.key !== "Escape" || event.defaultPrevented || (event.preventDefault(), event.stopPropagation(), dismiss());
  });
  let issues = [], truncated = false, dirty = true, timer, rescan = () => {
    let workbook = ctx.workbook(), report = workbook ? checkAccessibility(workbook, { maxCells: 5e4 }) : { issues: [], truncated: false };
    issues = report.issues, truncated = report.truncated, dirty = false, timer = void 0, render();
  };
  ctx.onModelChange(() => {
    element.hidden || (dirty = true, timer ??= setTimeout(rescan, 250));
  });
  let signature = "";
  function render() {
    if (element.hidden) return;
    let locale = ctx.locale(), title = ctx.t("Accessibility");
    heading.textContent = title, element.setAttribute("aria-label", title), close.setAttribute("aria-label", ctx.t("Close"));
    let next = JSON.stringify([locale, issues, truncated, ctx.readOnly()]);
    if (next === signature) return;
    signature = next;
    let focusedIndex = doc.activeElement?.dataset?.issue, children = [], intro = doc.createElement("p");
    intro.textContent = issues.length ? ctx.t("Inspection Results") : ctx.t("No accessibility issues found. Anyone should be able to read your workbook."), intro.setAttribute("role", "status"), children.push(intro);
    for (let severity of SECTIONS) {
      let items = issues.filter((issue) => issue.severity === severity);
      if (!items.length) continue;
      let section = doc.createElement("section");
      section.dataset.severity = severity;
      let h3 = doc.createElement("h3");
      h3.textContent = severity === "error" ? ctx.t("Errors ({count})", { count: items.length }) : severity === "warning" ? ctx.t("Warnings ({count})", { count: items.length }) : ctx.t("Tips ({count})", { count: items.length });
      let ul = doc.createElement("ul");
      ul.className = "xve-a11y-list";
      for (let issue of items) {
        let index = issues.indexOf(issue), li = doc.createElement("li"), go = doc.createElement("button");
        go.type = "button", go.dataset.issue = String(index), go.dataset.rule = issue.rule, go.textContent = message(ctx, issue), go.title = ctx.t("Go To"), go.addEventListener("click", () => goTo(ctx, issue)), li.append(go);
        let label = fixLabel(ctx, issue);
        if (label) {
          let apply = doc.createElement("button");
          apply.type = "button", apply.dataset.fix = String(index), apply.textContent = label, apply.disabled = !canFix(ctx, issue), apply.disabled && (apply.title = ctx.t(
            ctx.readOnly() ? "Read-only" : issue.rule === "missing-alt-text" ? "Select a picture or shape to add alt text." : "This sheet or workbook is protected."
          )), apply.addEventListener("click", () => {
            fix(ctx, issue);
          }), li.append(apply);
        }
        ul.append(li);
      }
      section.append(h3, ul), children.push(section);
    }
    if (truncated) {
      let note = doc.createElement("p");
      note.textContent = ctx.t(
        "Some results are not listed. Fix the ones shown, then the pane checks again."
      ), children.push(note);
    }
    list.replaceChildren(...children), focusedIndex !== void 0 && list.querySelector(`[data-issue="${focusedIndex}"]`)?.focus();
  }
  return {
    refresh: () => {
      !element.hidden && dirty && timer === void 0 ? rescan() : render();
    },
    toggle(trigger) {
      if (!element.hidden) return dismiss();
      opener = trigger, element.hidden = false, dirty = true, rescan(), (list.querySelector("button") ?? close).focus(), ctx.requestRender();
    }
  };
}

export { createAccessibilityPane };
