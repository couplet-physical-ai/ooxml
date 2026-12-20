import { replaceTargets } from './chunk-SFVDSG4U.js';
import { deleteBookmark, bookmarkNameProblem, bookmarkRanges, setBookmark, readFontFormat, paragraphFormatOf, resolvedAttrs, paragraphAttrChanges } from './chunk-XWL74VPF.js';
import { restructureContext, cellEditTransaction, paragraphIdFactory } from './chunk-GQ6ZFMWB.js';
import './chunk-FYS4BTHB.js';
import { runOf, tableStyleAt } from './chunk-JNQGRNCT.js';
import './chunk-SJPO6FLV.js';
import './chunk-FU4VYB3J.js';
import { gridOf, keysOf, slotsOf } from './chunk-KDY46UHK.js';
import './chunk-DIJFUTVY.js';
import { DEFAULT_FILE_NAME } from './chunk-ZZUX2FBI.js';
import './chunk-LACM3QU7.js';
import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import './chunk-QGWYIPRI.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-NAKEBNZ7.js';
import './chunk-IQYJ42MR.js';
import './chunk-47WTSTKU.js';
import './chunk-S6CZSDGM.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-XGNGEFUC.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import { TextSelection, EditorState } from 'prosemirror-state';
import { closeHistory } from 'prosemirror-history';
import { VbaHostError, writerVbaHost, wordVbaHost } from 'ooxml-core/vba/run';
import { closeRect, applyRunFormattingPatch } from 'ooxml-core/docx/ui';
import { alignFromJustification } from 'ooxml-core/docx';

var mark = "\r\x07";
function storySlots(table) {
  if (!table.attrs.structureEditable && !table.attrs.restructurable) return;
  let height = table.childCount, grid = gridOf(table), count = 0, merged = false;
  if (!height || grid && grid.length * height > 65536) return;
  for (let r = 0; r < height; r++) {
    let row = table.child(r);
    if (row.attrs.properties?.gridBefore || row.attrs.properties?.gridAfter) return;
    for (let i = 0; i < row.childCount; i++) {
      let cell = row.child(i), { colspan, rowspan } = cell.attrs;
      if (!Number.isSafeInteger(colspan) || colspan < 1 || !Number.isSafeInteger(rowspan) || rowspan < 1 || rowspan + r > height || (rowspan > 1 || cell.attrs.continueKeys) && keysOf(cell).length !== rowspan - 1 || ((colspan > 1 || rowspan > 1) && (merged = true), count += colspan * rowspan, count > 65536 || !cell.childCount)) return;
      for (let p = 0; p < cell.childCount; p++) if (cell.child(p).type.name !== "paragraph") return;
    }
  }
  if (!table.attrs.structureEditable && !merged) return;
  let rows = slotsOf(table), width = grid?.length ?? rows[0].reduce((n, slot) => n + slot.span, 0);
  if (!(!width || width * height !== count || rows.some((row) => !row.length || row.at(-1).col + row.at(-1).span !== width)))
    return rows;
}
function bodyStory(doc, formatAcrossCells = true) {
  let paragraphs = [], chunks = [], entries = [], rowEnds = /* @__PURE__ */ new Map(), start = 0, push = (s) => {
    chunks.push(s), start += s.length;
  }, paragraph = (node, pos, cellEnd) => {
    let text2 = node.textBetween(
      0,
      node.content.size,
      "",
      (leaf) => leaf.type.name === "hardBreak" ? "\v" : "\uFFFC"
    );
    paragraphs.push({
      start,
      end: start + text2.length,
      pos: pos + 1,
      editableOffsets: text2.length === node.content.size
    }), push(text2), push(cellEnd ? mark : "\r");
  }, endRow = () => {
    push(mark);
    let last = paragraphs.at(-1);
    last && rowEnds.set(start, last.end);
  }, fallbackEnds = /* @__PURE__ */ new Set(), visit = (node, pos, parent, index) => {
    if (node.type.name === "tableRow" && fallbackEnds.add(pos + node.nodeSize - 2), node.type.name !== "paragraph") return true;
    let cellEnd = parent?.type.name === "tableCell" && index === parent.childCount - 1;
    return paragraph(node, pos, cellEnd), cellEnd && fallbackEnds.has(pos + node.nodeSize) && endRow(), false;
  };
  doc.descendants((node, pos, parent, index) => {
    if (node.type.name !== "table" || parent !== doc) return visit(node, pos, parent, index);
    let entry = { start, end: start };
    entries.push(entry);
    let slots = storySlots(node);
    if (!slots)
      node.descendants(
        (child, offset, parent2, index2) => visit(child, pos + 1 + offset, parent2, index2)
      );
    else {
      let rows = [];
      node.forEach((_row, rowOffset, r) => {
        let cellPos = pos + rowOffset + 2;
        rows.push(
          slots[r].map(({ cell, span: span2, offset }) => {
            let from = start;
            return offset ? (push(mark), { start: from, end: start, columnSpan: span2, continuation: true }) : (cell.forEach(
              (p, offset2, index2) => paragraph(p, cellPos + 1 + offset2, index2 === cell.childCount - 1)
            ), cellPos += cell.nodeSize, {
              start: from,
              end: start,
              columnSpan: span2,
              rowSpan: cell.attrs.rowspan
            });
          })
        ), endRow();
      }), entry.rows = rows;
    }
    return entry.end = start, false;
  }), doc.lastChild?.type.name === "table" && chunks.push("\r");
  let text = chunks.join("") || "\r", convert = (offset, from) => {
    let lo = 0, hi = paragraphs.length;
    for (; lo < hi; ) {
      let mid = lo + hi >>> 1;
      paragraphs[mid][from] <= offset ? lo = mid + 1 : hi = mid;
    }
    let paragraph2 = paragraphs[lo - 1];
    if (!paragraph2?.editableOffsets) return;
    let delta = offset - paragraph2[from];
    if (!(delta < 0 || delta > paragraph2.end - paragraph2.start))
      return (from === "pos" ? paragraph2.start : paragraph2.pos) + delta;
  }, span = (from, to) => {
    let start2 = convert(from, "pos"), end = convert(to, "pos");
    return start2 === void 0 || end === void 0 ? void 0 : { start: start2, end };
  }, visibleEnd = (end) => rowEnds.get(end) ?? end - 2, positions = (start2, end) => {
    let from = convert(start2, "start"), to = convert(end, "start");
    if (from === void 0 || to === void 0) throw new VbaHostError(4605);
    return { from, to };
  }, ranges, bookmarks = () => ranges ??= bookmarkRanges(doc).flatMap(({ name, from, to }) => {
    let bounds = span(from, to);
    return bounds ? [{ name, ...bounds }] : [];
  }), tables = () => {
    if (entries.length > 4096) throw new VbaHostError(7);
    return entries;
  };
  return { text, paragraphs, positions, formatPositions: (start2, end) => {
    for (let table of tables()) {
      if (table.start > end) break;
      if (!(table.end <= start2)) {
        if (!table.rows) throw new VbaHostError(4605);
        if (!formatAcrossCells && !table.rows.some(
          (row) => row.some((cell) => !cell.continuation && cell.start <= start2 && end <= cell.end - 2)
        ))
          throw new VbaHostError(4605);
      }
    }
    let skipped = 0;
    for (; end - start2 >= mark.length && convert(end, "start") === void 0 && text.endsWith(mark, end); ) {
      if (++skipped > 4096) throw new VbaHostError(7);
      end -= mark.length;
    }
    return positions(start2, end);
  }, span, bookmarks, tables, visibleEnd };
}
function unsupported() {
  throw new VbaHostError(4605, "The table cannot be restructured without losing document content.");
}
function plainTable(core, table) {
  let source = core.model.blocks.find(
    (block) => block.type === "table" && block.id === table.attrs.id
  );
  if (source?.type === "table") {
    (source.contentControl || source.outerContentControls?.length) && unsupported();
    for (let row of source.rows)
      for (let cell of row)
        (cell.cellRevision || cell.contentControl) && unsupported(), cell.verticalMerge === "continue" && (cell.sourceBlocks?.length || cell.nestedTables?.length || cell.paragraphs.length !== 1 || cell.paragraphs[0].runs.some((run) => run.text !== "")) && unsupported();
  }
  (table.attrs.contentControl || table.attrs.propertyRevision) && unsupported();
  let paragraphs = /* @__PURE__ */ new Set();
  return table.descendants((node) => {
    let a = node.attrs;
    (a.contentControl || a.outerContentControls?.length || a.cellRevision || a.propertyRevision || a.properties?.revision || a.properties?.contentControl || a.permissions || a.bookmarks?.length || a.bookmarkAnchors || a.markRevision || a.markInsertion || a.numberingRevision || a.formatRevision) && unsupported(), node.type.name === "paragraph" && node.childCount && paragraphs.add(node), node.isInline && (!node.isText || node.marks.some(
      (mark2) => [
        "field",
        "insertion",
        "deletion",
        "comment",
        "inlineCommentAnchors",
        "contentControl"
      ].includes(mark2.type.name)
    )) && unsupported();
  }), paragraphs;
}
function editDocumentTable(core, view, story, edit) {
  if (core.targetView() !== view) throw new VbaHostError(4605);
  let { doc, selection } = view.state, destination = edit.kind === "merge" ? edit.destination : edit.source, { from, to } = story.positions(
    Math.min(edit.source, destination),
    Math.max(edit.source, destination)
  ), ctx = restructureContext(view, true, TextSelection.create(doc, from, to));
  (!ctx || ctx.nested) && unsupported();
  let { table, tablePos } = ctx, width = ctx.skeleton.grid?.length;
  width || unsupported();
  let split = edit.kind === "split" ? edit : void 0;
  if ((table.childCount + (split?.rows ?? 1) - 1) * (width + (split?.columns ?? 1) - 1) > 4096) throw new VbaHostError(7);
  if (edit.kind === "merge") {
    let rect = closeRect(ctx.skeleton, ctx.mergeRect), first = ctx.selected[0].slot, last = ctx.selected.at(-1).slot;
    (!rect || rect.firstCol !== first.col || rect.firstRow !== first.row || rect.lastCol !== last.col + last.span - 1 || rect.lastRow !== last.row + Number(last.cell.attrs.rowspan) - 1) && unsupported();
  }
  let paragraphs = plainTable(core, table), tr = cellEditTransaction(view, ctx, paragraphIdFactory(view), split);
  tr || unsupported();
  let result = tr.doc.nodeAt(tablePos);
  (!result || result.type.name !== "table") && unsupported(), result.descendants((node) => {
    node.type.name === "paragraph" && node.childCount && !paragraphs.delete(node) && unsupported();
  }), paragraphs.size && unsupported();
  let current = story.tables().findIndex((t) => t.start <= edit.source && t.end > edit.source);
  if (bodyStory(tr.doc).tables()[current]?.rows || unsupported(), (selection.to <= tablePos || selection.from >= tablePos + table.nodeSize) && tr.setSelection(selection.map(tr.doc, tr.mapping)), dispatchTableEdit(view, tr), view.state.doc === doc) throw new VbaHostError(4605);
}
function targets(doc, body, { start, end }, model) {
  let { from, to } = body.formatPositions(start, end), a = doc.resolve(from), b = doc.resolve(to);
  if (![1, 4].includes(a.depth) || ![1, 4].includes(b.depth)) throw new VbaHostError(4605);
  let first = a.start(), last = b.end();
  if (last - first > 1e6) throw new VbaHostError(7);
  let entries = [], nodes = 0;
  if (doc.nodesBetween(first, last, (node, pos) => {
    if (++nodes > 4096) throw new VbaHostError(7);
    if (node.type.name !== "paragraph") return;
    let attrs = resolvedAttrs(node.attrs, model, tableStyleAt(doc, pos, model)?.paragraph);
    if (attrs.spacingBeforeAuto || attrs.spacingAfterAuto || /\b(?:beforeLines|afterLines|beforeAutospacing|afterAutospacing)\s*=/u.test(
      String(attrs.sourceParagraphPropertiesXml ?? "")
    ) || attrs.justification && !["both", "left", "right", "start", "end", "justify", "center"].includes(
      String(attrs.justification)
    ))
      throw new VbaHostError(4605);
    entries.push({ node, pos, attrs });
  }), !entries.length) throw new VbaHostError(4605);
  return { entries, first, last };
}
function changes({ node, attrs }, patch) {
  let { align, ...spacing } = patch;
  if (align === "start" || align === "end")
    return {
      align: alignFromJustification(align, attrs.direction === "rtl"),
      justification: align
    };
  let out = paragraphAttrChanges(node, align ? { align } : spacing);
  return align === "justify" && (out.justification = "both"), out;
}
function documentParagraphFormat(live, writable, story, model, guard) {
  return {
    paragraphFormat(span, logical) {
      let { doc } = live().state, { entries } = targets(doc, story(doc), span, model()), values = entries.map(({ attrs }) => {
        let { align, beforePt, afterPt } = paragraphFormatOf(attrs), jc = attrs.justification, relative = jc === "start" || jc === "end" ? jc : attrs.align ? void 0 : "start";
        return { align: logical && relative ? relative : align, beforePt, afterPt };
      }), first = values[0], common = (field) => values.every((v) => v[field] === first[field]) ? first[field] : null;
      return { align: common("align"), beforePt: common("beforePt"), afterPt: common("afterPt") };
    },
    formatParagraph(span, patch) {
      let view = writable(), { state } = view, { doc } = state, { entries, first, last } = targets(doc, story(doc), span, model());
      guard(doc, first, last);
      let tr = state.tr;
      for (let entry of entries) {
        let { attrs } = entry.node;
        if (attrs.contentControl || attrs.outerContentControls || attrs.permissions || attrs.markRevision || attrs.markInsertion || attrs.formatRevision || attrs.numberingRevision)
          throw new VbaHostError(4605);
        for (let [key, value] of Object.entries(changes(entry, patch)))
          attrs[key] !== value && tr.setNodeAttribute(entry.pos, key, value);
      }
      if (tr.docChanged && (view.dispatch(closeHistory(tr.setStoredMarks(state.storedMarks))), view.state.doc === doc))
        throw new VbaHostError(4605);
    }
  };
}
function target(state, body, { start, end }, active, writing) {
  let { doc, selection } = state, text = body.text, stop = end;
  if (end > start && text[end - 1] === "\r" ? stop-- : end - start >= 2 && text.endsWith("\r\x07", end) && (stop -= 2), /[\ufffc\p{Cs}]/u.test(text.slice(start, stop)) || /[\uDC00-\uDFFF]/u.test(text.charAt(start)))
    throw new VbaHostError(4605);
  let { from, to } = body.formatPositions(start, stop);
  if (from === to) {
    let point = doc.resolve(from), { attrs } = point.parent;
    if (writing && (attrs.contentControl || attrs.outerContentControls || attrs.permissions || attrs.formatRevision))
      throw new VbaHostError(4605);
    if (active && start === end && selection instanceof TextSelection && selection.empty && selection.from === from)
      return selection;
    if (writing && start === end && !active) return TextSelection.create(doc, from);
    if (writing)
      throw new VbaHostError(4605, "Only a visible insertion point can set typing properties.");
    let after = point.nodeAfter;
    if (after?.isText) return TextSelection.create(doc, from, from + after.nodeSize);
  }
  let pieces = 0;
  return doc.nodesBetween(from, to, (node) => {
    if (++pieces > 4096) throw new VbaHostError(7);
    if (writing) {
      if (node.type.name === "paragraph" && (node.attrs.contentControl || node.attrs.outerContentControls || node.attrs.permissions || node.attrs.formatRevision))
        throw new VbaHostError(4605);
      if (node.isInline && (!node.isText && node.type.name !== "hardBreak" || node.marks.some((mark2) => mark2.attrs.props?.formatRevision)))
        throw new VbaHostError(4605);
    }
  }), TextSelection.create(doc, from, to);
}
function properties(patch, node) {
  if (patch.family !== void 0) {
    let { ascii: _ascii, hAnsi: _hAnsi, ...scripts } = runOf(node)?.fontTheme ?? {};
    return {
      fontFamily: patch.family,
      fontFamilyHAnsi: void 0,
      fontTheme: Object.keys(scripts).length ? scripts : void 0
    };
  }
  return patch.size !== void 0 ? { fontSize: patch.size } : patch.bold !== void 0 ? { bold: patch.bold } : { italic: patch.italic };
}
function documentFont(live, writable, story, guard) {
  let revision, pending = /* @__PURE__ */ new Map(), at = (doc, pos) => (revision !== doc && (revision = doc, pending.clear()), pending.get(pos));
  return {
    insertionMarks(doc, pos) {
      return at(doc, pos)?.marks ?? doc.resolve(pos).marks();
    },
    writerCaret: {
      font(point) {
        let { state } = live(), { from } = story(state.doc).positions(point, point), selection = TextSelection.create(state.doc, from);
        return { ...readFontFormat(state, selection), ...at(state.doc, from)?.patch };
      },
      formatFont(point, patch) {
        let view = writable(), { state } = view, selection = target(
          state,
          story(state.doc),
          { start: point, end: point },
          false,
          true
        ), pos = selection.from;
        guard(state.doc, pos, pos);
        let prior = at(state.doc, pos);
        if (!prior && pending.size >= 256) throw new VbaHostError(7);
        let draft = EditorState.create({
          doc: state.doc,
          selection,
          storedMarks: prior?.marks ?? selection.$from.marks()
        });
        applyRunFormattingPatch((_state, node) => properties(patch, node))(
          draft,
          (tr) => {
            if (!tr.storedMarks) throw new VbaHostError(4605);
            pending.set(pos, { marks: tr.storedMarks, patch: { ...prior?.patch, ...patch } });
          },
          view
        );
      }
    },
    font(span, active) {
      let { state } = live();
      return readFontFormat(state, target(state, story(state.doc), span, active, false));
    },
    formatFont(span, patch, active) {
      let view = writable(), { state } = view, selection = target(state, story(state.doc), span, active, true);
      if (guard(state.doc, selection.from, selection.to), selection.empty && !active) return;
      let draft = selection.empty ? state : EditorState.create({ doc: state.doc, selection });
      applyRunFormattingPatch((_state, node) => properties(patch, node))(
        draft,
        (tr) => {
          if (selection.empty) {
            view.dispatch(tr);
            return;
          }
          if (!tr.doc.eq(state.doc) && (tr.setSelection(state.selection.map(tr.doc, tr.mapping)).setStoredMarks(
            state.storedMarks
          ), view.dispatch(closeHistory(tr)), view.state.doc === state.doc))
            throw new VbaHostError(4605);
        },
        view
      );
    }
  };
}

// src/docx/vba-host.ts
function requirePlainRange(core, doc, from, to, operation) {
  let a = doc.resolve(from), b = doc.resolve(to), joins = !a.sameParent(b), refuse = () => {
    throw new VbaHostError(4605, "This range contains document structure that must be preserved.");
  }, sameCell = a.depth === 4 && b.depth === 4 && a.node(-1).type.name === "tableCell" && a.before(-1) === b.before(-1);
  operation !== "format" && joins && !sameCell && (a.depth !== 1 || b.depth !== 1) && refuse();
  let sectionEnds = new Set(core.model.sections?.slice(0, -1).map((s) => s.endsAtBlockId)), protectedMarks = [
    "field",
    "insertion",
    "deletion",
    "comment",
    "inlineCommentAnchors",
    "contentControl"
  ], special = (node) => node?.marks.some((mark2) => protectedMarks.includes(mark2.type.name)) || node?.type.name === "hardBreak" && node.attrs.format;
  (special(a.nodeAfter) || special(a.nodeBefore)) && refuse(), doc.nodesBetween(from, to, (node) => {
    if (node.isInline)
      return (special(node) || !node.isText && node.type.name !== "hardBreak") && refuse(), false;
    if (node.type.name === "table" || node.type.name === "tableCell" || node.type.name === "tableRow")
      return (node.attrs.contentControl || node.attrs.cellRevision || node.attrs.propertyRevision || node.attrs.properties?.contentControl || node.attrs.properties?.revision) && refuse(), true;
    if (node.type.name === "paragraph" && sameCell && (node.attrs.contentControl || node.attrs.outerContentControls || node.attrs.permissions) && refuse(), joins && node.type.name !== "paragraph" && refuse(), node.type.name === "paragraph" && (joins || operation === "split")) {
      let attrs = node.attrs;
      (attrs.contentControl || attrs.outerContentControls || attrs.permissions || attrs.bookmarks?.length || attrs.bookmarkAnchors || attrs.markRevision || attrs.markInsertion || attrs.numberingRevision || attrs.formatRevision || sectionEnds.has(attrs.id)) && refuse();
    }
    return true;
  });
}
function documentVbaHost(core, signal, dialect = "word") {
  let generation = core.loadGeneration, current, snapshot, story = (doc) => ((!snapshot || current !== doc) && (current = doc, snapshot = bodyStory(doc, dialect === "word")), snapshot), live = () => {
    let view = core.view;
    if (signal?.aborted || generation !== core.loadGeneration || !view || view.isDestroyed)
      throw new VbaHostError(424);
    return view;
  }, writableMetadata = () => {
    let view = live();
    if (!view.editable || core.readOnly || !core.canEditBody() || core.collab.active || core.recordsChanges() || core.model.protection?.enforced)
      throw new VbaHostError(70);
    return view;
  }, selected, host = dialect === "writer" ? writerVbaHost : wordVbaHost, guard = (doc, from, to) => requirePlainRange(core, doc, from, to, "format"), font = documentFont(live, writableMetadata, story, guard), paragraph = documentParagraphFormat(live, writableMetadata, story, () => core.model, guard), preserveSelection = (apply) => {
    let view = live(), before = view.state;
    apply();
    let { selection, doc } = view.state;
    selected?.selection === before.selection && selected.doc === before.doc && selection instanceof TextSelection && selection.eq(before.selection) && (selected = { ...selected, selection, doc });
  };
  return host({
    font: font.font,
    writerCaret: font.writerCaret,
    formatFont: (...args) => preserveSelection(() => font.formatFont(...args)),
    paragraphFormat: paragraph.paragraphFormat,
    formatParagraph: (...args) => preserveSelection(() => paragraph.formatParagraph(...args)),
    tables: () => story(live().state.doc).tables(),
    editTable: (edit) => {
      let view = writableMetadata();
      editDocumentTable(core, view, story(view.state.doc), edit);
    },
    name: () => core.shell.chrome?.fileName ?? core.pendingFileName ?? DEFAULT_FILE_NAME,
    revision: () => core.view?.state.doc,
    selection: () => {
      let view = live(), { doc, selection } = view.state;
      if (!(core.targetView() !== view || !(selection instanceof TextSelection)))
        return selected?.selection === selection && selected.doc === doc ? { start: selected.start, end: selected.end } : story(doc).span(selection.from, selection.to);
    },
    select: ({ start, end }) => {
      let view = live();
      if (core.targetView() !== view) throw new VbaHostError(4605);
      let { doc } = view.state, body = story(doc), tail = body.text.endsWith("\r") ? body.text.length - 1 : body.text.length, visibleEnd = end - start >= 2 && body.text.endsWith("\r\x07", end) ? body.visibleEnd(end) : end, { from, to } = body.positions(Math.min(start, tail), Math.min(visibleEnd, tail)), selection = TextSelection.create(doc, from, to);
      view.dispatch(view.state.tr.setSelection(selection).scrollIntoView()), selected = { selection, doc, start, end };
    },
    bookmarks: () => story(live().state.doc).bookmarks(),
    setBookmark: (name, { start, end }) => {
      let view = writableMetadata();
      if (bookmarkNameProblem(name)) throw new VbaHostError(5828);
      let { doc } = view.state, { from, to } = story(doc).positions(start, end);
      if (bookmarkRanges(doc).filter(
        (b) => b.name.toLowerCase() === name.toLowerCase()
      ).some((b) => !story(doc).span(b.from, b.to))) throw new VbaHostError(4605);
      if (view.dispatch(closeHistory(setBookmark(view.state.tr, name, from, to))), doc === view.state.doc) throw new VbaHostError(4605);
    },
    deleteBookmark: (name) => {
      let view = writableMetadata(), { doc } = view.state;
      if (!deleteBookmark(view, name) || doc === view.state.doc) throw new VbaHostError(4605);
    },
    text: () => {
      if (signal?.aborted || generation !== core.loadGeneration) throw new VbaHostError(424);
      let view = core.view;
      return view && !view.isDestroyed ? story(view.state.doc).text : "\r";
    },
    replaceText: ({ start, end }, value, typing) => {
      let view = core.view;
      if (signal?.aborted || generation !== core.loadGeneration || !view || view.isDestroyed || !view.editable || core.readOnly || !core.canEditBody() || core.model.protection?.enforced || core.collab.active)
        throw new VbaHostError(70, "The document is read-only.");
      if (core.recordsChanges())
        throw new VbaHostError(4605, "Range.Text editing requires Track Changes to be off.");
      let { doc } = view.state, { paragraphs, text } = story(doc), replacement = value.replace(/\r\n?|\n/g, "\r"), keepsMark = end > start && text[end - 1] === "\r" && (end === text.length || replacement.endsWith("\r")), to = keepsMark ? end - 1 : end;
      keepsMark && replacement.endsWith("\r") && (replacement = replacement.slice(0, -1));
      let first = paragraphs.find((item) => item.start <= start && start <= item.end), last = paragraphs.find((item) => item.start <= to && to <= item.end);
      if (!first?.editableOffsets || !last?.editableOffsets || /[\p{Cs}\u0000-\u0008\u000c\u000e-\u001f\ufffc\ufffe\uffff]/u.test(replacement))
        throw new VbaHostError(4605, "This range cannot be replaced with plain text.");
      let fromPos = first.pos + start - first.start, toPos = last.pos + to - last.start, selected2 = text.slice(start, to);
      if (/[\p{Cs}\uFFFC\u0007]/u.test(selected2) || /[\uDC00-\uDFFF]/u.test(text.charAt(start)))
        throw new VbaHostError(
          4605,
          "The range contains part of a character or an embedded object."
        );
      if (selected2 !== replacement) {
        if (requirePlainRange(
          core,
          doc,
          fromPos,
          toPos,
          replacement.includes("\r") ? "split" : "replace"
        ), (replacement.match(/[\r\v]/g)?.length ?? 0) > 4096) throw new VbaHostError(7);
        let { selection, storedMarks } = view.state, useMarks = typing && storedMarks && selection.empty && selection.from === fromPos && fromPos === toPos, tr = replaceTargets(view.state, [
          {
            from: fromPos,
            to: toPos,
            ...fromPos === toPos && {
              insertionMarks: useMarks ? storedMarks : font.insertionMarks(doc, fromPos)
            },
            parts: [{ kind: "text", text: replacement }]
          }
        ]), expected = text.slice(0, start) + replacement + text.slice(to);
        if (bodyStory(tr.doc).text !== expected)
          throw new VbaHostError(4605, "The replacement would change surrounding text.");
        if (view.dispatch(tr), view.state.doc === doc) throw new VbaHostError(4605, "The selected text is protected.");
      }
      return start + replacement.length + (keepsMark ? 1 : 0);
    }
  });
}

export { documentVbaHost };
