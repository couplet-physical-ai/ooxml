import { canEditNow, commitPending } from './chunk-LMV3ELI2.js';
import { displayText, mergeWouldDiscard, rangesIntersect, styleAt, effectiveStyleId, rangeContains, formulaToR1C1, navigate, currentRegion, findRangeCell, usedRange, normalizeRange, isSpilledCell } from 'ooxml-core/xlsx';
import { calcVbaHost, excelVbaHost, VbaHostError } from 'ooxml-core/vba/run';
import { excelHostExtras } from 'ooxml-core/vba/run/excel';

var NAVIGATION_PROBES = 1e5;
function workbookVbaHost(core, signal, basic = false) {
  let source = core.workbook, readOnly = () => !!signal?.aborted || core.workbook !== source || !core.vba.enabled || !canEditNow(core) || !!core.collab.wanted, sheetSession = (sheet) => {
    let session = core.session, index = source?.sheets.indexOf(sheet) ?? -1;
    if (!source || !session || index < 0 || readOnly() || !commitPending(core) || core.session !== session || source.sheets[index] !== sheet || readOnly())
      throw new VbaHostError(1004);
    return { session, index, book: source };
  }, writable = (sheet, range, action) => {
    let { session, index, book } = sheetSession(sheet);
    if (action === "format" || action === "runs") {
      if (sheet.protection?.sheet && !sheet.protection.allow?.includes("formatCells"))
        throw new VbaHostError(1004);
      if (action === "format") return { session, index };
    }
    if (action === "merge" && sheet.protection?.sheet) throw new VbaHostError(1004);
    for (let merge of sheet.merges)
      if (rangesIntersect(merge, range)) {
        if (action === "write" || action === "runs") {
          if (range.start.row !== merge.start.row || range.start.col !== merge.start.col || range.end.row !== merge.start.row || range.end.col !== merge.start.col)
            throw new VbaHostError(1004);
        } else if (!rangeContains(range, merge.start) || !rangeContains(range, merge.end))
          throw new VbaHostError(1004);
      }
    for (let array of session.arrayFormulas?.(index, range) ?? [])
      if (action === "merge" || !rangeContains(range, array.start) || !rangeContains(range, array.end))
        throw new VbaHostError(1004);
    for (let row = range.start.row; row <= range.end.row; row++)
      for (let col = range.start.col; col <= range.end.col; col++) {
        if (sheet.protection?.sheet && action !== "runs" && styleAt(book, effectiveStyleId(sheet, row, col)).protection?.locked !== false)
          throw new VbaHostError(1004);
        let cell = sheet.rows.get(row)?.get(col);
        if (isSpilledCell(cell) || cell?.arrayRange && !cell.dynamicArray && (!rangeContains(range, cell.arrayRange.start) || !rangeContains(range, cell.arrayRange.end)))
          throw new VbaHostError(1004);
      }
    return { session, index };
  }, current = (sheet) => {
    if (!source || signal?.aborted || core.workbook !== source || !core.vba.enabled || sheet && !source.sheets.includes(sheet))
      throw new VbaHostError(1004);
    return source;
  }, worksheets = () => current().sheets.filter((sheet) => !sheet.carriedSheet), isAddin = () => {
    let book = current();
    return book.format === "xlam" || book.format === "xls" && !!book.legacyAddin;
  }, visibleIndex = (sheet) => {
    let { index } = sheetSession(sheet);
    if (isAddin() || sheet.state !== "visible") throw new VbaHostError(1004);
    return index;
  };
  return (basic ? calcVbaHost : excelVbaHost)({
    name: () => (current(), core.fileName),
    codeName: () => current().codeName ?? "ThisWorkbook",
    names: () => current().definedNames,
    isAddin,
    extras: excelHostExtras,
    // Only the open workbook is read: `current` refuses once it was replaced or closed, and
    // every sheet name in the formula comes from a port that `current(sheet)` has vouched for.
    evaluate: (formula) => {
      if (current(), !core.session) throw new VbaHostError(1004);
      return core.session.calc.evaluateArray(formula, { sheet: core.activeSheet, row: 0, col: 0 });
    },
    activeTab: () => core.activeSheet,
    carriedTabs: () => current().sheets.filter((sheet) => sheet.carriedSheet).map((sheet) => ({
      identity: sheet,
      get name() {
        return current(sheet), sheet.name;
      },
      get index() {
        return current(sheet).sheets.indexOf(sheet) + 1;
      },
      get state() {
        return current(sheet), sheet.state;
      },
      get kind() {
        return current(sheet), sheet.carriedKind;
      },
      get codeName() {
        return current(sheet), sheet.codeName;
      }
    })),
    selection: (active) => {
      if (isAddin()) return;
      let selection = core.selection.get();
      if (selection.sheet === core.activeSheet) {
        if (active) return { start: selection.active, end: selection.active };
        if (selection.ranges.length > 256) throw new VbaHostError(1004);
        return selection.ranges.map((area) => normalizeRange(area));
      }
    },
    activeSheet: () => {
      let active = current().sheets[core.activeSheet];
      return active ? worksheets().indexOf(active) : -1;
    },
    readOnly,
    sheets: () => worksheets().map((sheet) => ({
      identity: sheet,
      ...sheet.codeName ? { codeName: sheet.codeName } : {},
      get name() {
        return current(sheet), sheet.name;
      },
      get index() {
        return current(sheet).sheets.indexOf(sheet) + 1;
      },
      get state() {
        return current(sheet), sheet.state;
      },
      get protected() {
        return current(sheet), !!sheet.protection?.sheet;
      },
      rename: (name) => {
        let { session, index } = sheetSession(sheet);
        try {
          session.renameSheet(index, name);
        } catch {
          throw new VbaHostError(1004);
        }
      },
      setVisible: (state) => {
        let { session, index } = sheetSession(sheet);
        try {
          session.setSheetState(index, state);
        } catch {
          throw new VbaHostError(1004);
        }
        current(sheet).sheets[core.activeSheet] === sheet && sheet.state !== "visible" && core.setActiveSheet(current().activeSheet);
      },
      activate: () => core.setActiveSheet(visibleIndex(sheet)),
      batch: (apply) => {
        let { session } = sheetSession(sheet);
        try {
          session.batch("VBA", apply);
        } catch (error) {
          throw error instanceof VbaHostError ? error : new VbaHostError(1004);
        }
      },
      select: (range, activate, areas = [range]) => {
        let index = visibleIndex(sheet);
        if (index !== core.activeSheet) throw new VbaHostError(1004);
        let active = { ...range.start }, selection = core.selection.get(), keep = activate && selection.sheet === index && selection.ranges.some((area) => rangeContains(normalizeRange(area), active));
        if (sheet.protection?.sheet) {
          let allow = sheet.protection.allow, locked = allow?.includes("selectLockedCells"), unlocked = allow?.includes("selectUnlockedCells");
          if (!locked || !unlocked) {
            if (!locked && !unlocked) throw new VbaHostError(1004);
            let probes = NAVIGATION_PROBES, book = current(sheet);
            for (let { start, end } of keep ? [{ start: active, end: active }] : areas) {
              if (probes -= (end.row - start.row + 1) * (end.col - start.col + 1), probes < 0) throw new VbaHostError(1004);
              for (let row = start.row; row <= end.row; row++)
                for (let col = start.col; col <= end.col; col++)
                  if (!(styleAt(book, effectiveStyleId(sheet, row, col)).protection?.locked === false ? unlocked : locked))
                    throw new VbaHostError(1004);
            }
          }
        }
        core.selection.set(
          keep ? { ...selection, active } : { sheet: index, active, anchor: { ...active }, ranges: [...areas] }
        ), current(sheet).sheets[core.activeSheet] === sheet && core.ctx.grid()?.scrollTo(active);
      },
      usedRange: () => (current(sheet), usedRange(sheet)),
      visibility: () => (current(sheet), {
        rowInfo: sheet.rowInfo,
        columns: sheet.columns,
        hiddenByDefault: sheet.format?.zeroHeight === true
      }),
      find: (range, query, after, previous) => {
        try {
          return findRangeCell(current(sheet), sheet, range, query, after, previous);
        } catch {
          throw new VbaHostError(1004);
        }
      },
      currentRegion: (cell) => {
        current(sheet);
        try {
          return currentRegion(sheet, cell, NAVIGATION_PROBES);
        } catch {
          throw new VbaHostError(1004);
        }
      },
      end: (cell, key) => {
        current(sheet);
        try {
          return navigate(sheet, cell, key, void 0, NAVIGATION_PROBES);
        } catch {
          throw new VbaHostError(1004);
        }
      },
      formula: (row, col) => (current(sheet), sheet.rows.get(row)?.get(col)?.formula),
      formulaR1C1: (row, col) => {
        current(sheet);
        let formula = sheet.rows.get(row)?.get(col)?.formula;
        return formula === void 0 ? void 0 : formulaToR1C1(formula, { row, col });
      },
      cellStyle: (row, col) => {
        let book = current(sheet);
        return {
          style: styleAt(book, effectiveStyleId(sheet, row, col)),
          defaultFont: styleAt(book, 0).font,
          theme: book.theme
        };
      },
      richText: (row, col) => {
        current(sheet);
        let cell = sheet.rows.get(row)?.get(col);
        if (!(!cell || cell.formula !== void 0 || typeof cell.value != "string"))
          return { text: cell.value, runs: cell.richText };
      },
      setRichText: (row, col, runs) => {
        let at = { start: { row, col }, end: { row, col } }, { session, index } = writable(sheet, at, "runs");
        session.setCellRichText(index, row, col, runs);
      },
      applyStyle: (range, patch) => {
        let { session, index } = writable(sheet, range, "format");
        session.applyStyle(index, [range], patch);
      },
      clearFormats: (range) => {
        let { session, index } = writable(sheet, range, "format");
        for (let merge of sheet.merges)
          if (rangesIntersect(merge, range) && (!rangeContains(range, merge.start) || !rangeContains(range, merge.end)))
            throw new VbaHostError(1004);
        session.clearRange(index, range, "formats");
      },
      numberFormat: (row, col) => styleAt(current(sheet), effectiveStyleId(sheet, row, col)).numFmt ?? "General",
      protection: (row, col, key) => styleAt(current(sheet), effectiveStyleId(sheet, row, col)).protection?.[key] ?? key === "locked",
      groups: (range, kind) => {
        let index = current(sheet).sheets.indexOf(sheet);
        if (kind === "merge")
          return sheet.merges.filter((merge) => rangesIntersect(merge, range));
        let arrays = core.session?.arrayFormulas?.(index, range);
        if (!arrays) throw new VbaHostError(438);
        return arrays;
      },
      setNumberFormat: (range, numFmt) => {
        let { session, index } = writable(sheet, range, "format");
        session.applyStyle(index, [range], { numFmt });
      },
      merge: (range, mode) => {
        let { session, index } = writable(sheet, range, "merge");
        if (mode === "unmerge") return session.unmerge(index, range);
        if (mergeWouldDiscard(sheet, range, mode)) throw new VbaHostError(1004);
        session.merge(index, range, mode);
      },
      text: (row, col) => displayText(current(sheet), sheet.rows.get(row)?.get(col)),
      read: (row, col) => (current(sheet), sheet.rows.get(row)?.get(col)?.value ?? null),
      clearContents: (range) => {
        let { session, index } = writable(sheet, range, "clear");
        session.clearRange(index, range, "contents");
      },
      write: (range, values) => {
        let { session, index } = writable(sheet, range, "write");
        session.setRangeValues(index, range.start, values);
      },
      writeFormulas: (range, values, options) => {
        let { session, index } = writable(sheet, range, "write");
        if (!session.setRangeFormulas) throw new VbaHostError(438);
        try {
          session.setRangeFormulas(index, range.start, values, options);
        } catch {
          throw new VbaHostError(1004);
        }
      }
    }))
  });
}

export { workbookVbaHost };
