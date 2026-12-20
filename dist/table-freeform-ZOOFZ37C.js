import { paintCellBorder } from './chunk-BO7GNTYD.js';
import { paragraphIdFactory } from './chunk-GQ6ZFMWB.js';
import { slotsOf, skeletonOf, nodeFromResult } from './chunk-KDY46UHK.js';
import { freeformTableReason } from './chunk-MEMDL3FU.js';
import './chunk-XHJJUU4V.js';
import './chunk-JSYSA4ZH.js';
import './chunk-3LT6TJYK.js';
import './chunk-ZZUX2FBI.js';
import './chunk-WOFLDOT6.js';
import './chunk-SQRRQOZ2.js';
import './chunk-2AZB2GWX.js';
import './chunk-ANRZNAGD.js';
import './chunk-CBKCDKX5.js';
import './chunk-IGOO5A6Z.js';
import './chunk-LACM3QU7.js';
import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import './chunk-SSC5GBMW.js';
import './chunk-XKXWONYI.js';
import './chunk-RGEZWTHL.js';
import { schema } from './chunk-QGWYIPRI.js';
import './chunk-6IHET2RT.js';
import './chunk-QXQX7BJN.js';
import './chunk-YWXTCBDD.js';
import './chunk-PRM37JPW.js';
import './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-4KOXU7WR.js';
import './chunk-T6EMGSYR.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-TTNA77S6.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { DEFAULT_TABLE_BORDERS } from 'ooxml-core/docx';
import { drawTableLine, eraseTableEdge, drawnTableBox, DEFAULT_TABLE_LOOK, RESTRUCTURE_TABLE_META } from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';
import { Selection } from 'prosemirror-state';

var MIN_DRAG_PX = 6;
function cellTarget(doc, inside) {
  let $pos = doc.resolve(inside);
  for (let depth = $pos.depth; depth >= 2; depth--) {
    let cell = $pos.node(depth);
    if (cell.type.name !== "tableCell") continue;
    let table = $pos.node(depth - 2);
    if (table.type.name !== "table") return;
    let slots = slotsOf(table);
    for (let row = 0; row < slots.length; row++) {
      let index = slots[row]?.findIndex((slot) => slot.cell === cell && !slot.offset) ?? -1;
      if (!(index < 0))
        return {
          table,
          tablePos: $pos.before(depth - 2),
          nested: depth - 3 >= 0 && $pos.node(depth - 3).type.name === "tableCell",
          row,
          index,
          nodeRow: $pos.index(depth - 2),
          nodeColumn: $pos.index(depth - 1)
        };
    }
    return;
  }
}
function hitCell(view, target) {
  let element = target instanceof Element ? target.closest("td, .dve-print-cell") : null;
  if (!element) return;
  let inside;
  if (element instanceof HTMLTableCellElement && view.dom.contains(element))
    try {
      inside = view.posAtDOM(element, 0);
    } catch {
      return;
    }
  else {
    let id = element.dataset.tableCellParagraph;
    if (!id) return;
    view.state.doc.descendants((node, pos) => inside !== void 0 ? false : (node.type.name === "paragraph" && node.attrs.id === id && (inside = pos + 1), inside === void 0));
  }
  let found = inside === void 0 ? void 0 : cellTarget(view.state.doc, inside);
  return found && { ...found, element, rtl: getComputedStyle(element).direction === "rtl" };
}
function replaceTable(view, hit, result) {
  let replacement = nodeFromResult(hit.table, result, hit.nested);
  if (!replacement) return false;
  let tr = view.state.tr.replaceWith(
    hit.tablePos,
    hit.tablePos + hit.table.nodeSize,
    replacement
  );
  return tr.setMeta(RESTRUCTURE_TABLE_META, true), tr.setSelection(Selection.near(tr.doc.resolve(hit.tablePos + 1), 1)), dispatchTableEdit(view, tr), true;
}
function drawLineInCell(view, target, orientation, fraction, defaultWidthTwips) {
  let result = drawTableLine(
    skeletonOf(target.table),
    { orientation, row: target.row, index: target.index, fraction },
    paragraphIdFactory(view),
    defaultWidthTwips ? { defaultWidthTwips } : {}
  );
  return !!(result && replaceTable(view, target, result));
}
function eraseCellSide(view, target, side, fraction = 0.5) {
  let edge = { row: target.row, index: target.index, side, fraction }, outcome = eraseTableEdge(skeletonOf(target.table), edge, paragraphIdFactory(view));
  return outcome.kind === "merged" ? replaceTable(view, target, outcome.table) ? void 0 : "tableTab.eraseRefused" : outcome.kind === "outer" ? target.table.attrs.structureEditable !== false && paintCellBorder(view, target.tablePos, target.nodeRow, target.nodeColumn, side, null) ? void 0 : "tableTab.eraseOuterRefused" : "tableTab.eraseRefused";
}
function insertDrawnTable(view, pos, widthTwips, heightTwips) {
  let table = drawnTable(view, widthTwips, heightTwips);
  if (!table) return false;
  let tr = view.state.tr.insert(pos, table), after = pos + table.nodeSize;
  return after >= tr.doc.content.size && tr.insert(after, schema.nodes.paragraph.create({ id: paragraphIdFactory(view)() })), tr.setSelection(Selection.near(tr.doc.resolve(pos + 1), 1)), dispatchTableEdit(view, tr.scrollIntoView()), true;
}
function nearestSide(hit, x, y) {
  let rect = hit.element.getBoundingClientRect(), across = rect.width ? (x - rect.left) / rect.width : 0.5, down = rect.height ? (y - rect.top) / rect.height : 0.5, sides = [
    ["top", Math.abs(y - rect.top)],
    ["bottom", Math.abs(rect.bottom - y)],
    ["left", Math.abs(x - rect.left)],
    ["right", Math.abs(rect.right - x)]
  ];
  sides.sort((a, b) => a[1] - b[1]);
  let [screen, distance] = sides[0] ?? ["top", 1 / 0], side = hit.rtl && (screen === "left" || screen === "right") ? screen === "left" ? "right" : "left" : screen, fraction = side === "left" || side === "right" ? down : hit.rtl ? 1 - across : across;
  return { edge: { row: hit.row, index: hit.index, side, fraction }, distance };
}
function insertionPos(view, x, y) {
  let bounds = view.dom.getBoundingClientRect(), found = view.posAtCoords({
    left: Math.min(bounds.right - 1, Math.max(bounds.left + 1, x)),
    top: Math.min(bounds.bottom - 1, Math.max(bounds.top + 1, y))
  }), $pos = view.state.doc.resolve(found?.pos ?? view.state.selection.from);
  if ($pos.depth < 1) return $pos.pos;
  let before = $pos.before(1), block = view.nodeDOM(before), box = block instanceof HTMLElement ? block.getBoundingClientRect() : void 0;
  return box && y > box.top + box.height / 2 ? $pos.after(1) : before;
}
function drawnTable(view, width, height) {
  let box = drawnTableBox(width, height);
  if (!box) return;
  let newId = paragraphIdFactory(view), properties = { heightTwips: box.heightTwips, heightRule: "atLeast" }, cell = schema.nodes.tableCell.create(
    { widthTwips: box.widthTwips },
    schema.nodes.paragraph.create({ id: newId() })
  );
  return schema.nodes.table.create(
    {
      id: `${newId()}-table`,
      borders: JSON.stringify(DEFAULT_TABLE_BORDERS),
      tablePropertiesKnown: true,
      tableLook: DEFAULT_TABLE_LOOK,
      tableLayout: "fixed",
      grid: JSON.stringify([box.widthTwips]),
      widthTwips: box.widthTwips
    },
    schema.nodes.tableRow.create({ heightPx: box.heightTwips / 15, properties }, cell)
  );
}
function startFreeformTable(core, canvas, mode, signal) {
  let preview = document.createElement("div");
  preview.className = "dve-table-draw-preview", preview.hidden = true;
  let status = document.createElement("div");
  status.className = "dve-table-draw-status", status.setAttribute("role", "status"), canvas.append(preview, status), signal.addEventListener("abort", () => {
    preview.remove(), status.remove();
  });
  let say = (key) => {
    status.textContent = key ? translate(core.locale, key) : "";
  }, start, showPreview = (x, y) => {
    if (!start) return;
    let left = Math.min(start.x, x), top = Math.min(start.y, y), width = Math.abs(x - start.x), height = Math.abs(y - start.y);
    if (mode === "draw" && start.hit) {
      let cell = start.hit.element.getBoundingClientRect();
      width >= height ? [top, height, left, width] = [start.y, 0, cell.left, cell.width] : [left, width, top, height] = [start.x, 0, cell.top, cell.height];
    }
    Object.assign(preview.style, {
      left: `${left}px`,
      top: `${top}px`,
      width: `${width}px`,
      height: `${height}px`
    }), preview.hidden = mode === "erase" || Math.max(width, height) < MIN_DRAG_PX;
  }, view = () => core.view;
  canvas.addEventListener(
    "pointerdown",
    (event) => {
      let editor = view();
      if (event.button !== 0 || !editor || !(event.target instanceof Node) || !canvas.contains(event.target) || preview.contains(event.target)) return;
      event.preventDefault(), event.stopImmediatePropagation();
      let reason = freeformTableReason(core);
      if (say(reason), !reason) {
        start = { x: event.clientX, y: event.clientY, hit: hitCell(editor, event.target) };
        try {
          canvas.setPointerCapture(event.pointerId);
        } catch {
        }
      }
    },
    { capture: true, signal }
  ), canvas.addEventListener("pointermove", (event) => showPreview(event.clientX, event.clientY), {
    signal
  }), canvas.addEventListener(
    "pointercancel",
    () => {
      start = void 0, preview.hidden = true;
    },
    { signal }
  ), canvas.addEventListener(
    "pointerup",
    (event) => {
      let from = start;
      start = void 0, preview.hidden = true;
      let editor = view();
      if (!from || !editor || (event.preventDefault(), event.stopImmediatePropagation(), freeformTableReason(core))) return;
      let dx = event.clientX - from.x, dy = event.clientY - from.y, dragged = Math.max(Math.abs(dx), Math.abs(dy)) >= MIN_DRAG_PX;
      if (mode === "erase") return erase(editor, from, event);
      if (dragged) {
        if (from.hit) return split(editor, from.hit, from, event, Math.abs(dx) >= Math.abs(dy));
        insertDrawn(editor, from, event);
      }
    },
    { capture: true, signal }
  );
  let split = (editor, hit, from, end, horizontal) => {
    let rect = hit.element.getBoundingClientRect(), fraction = horizontal ? ((from.y + end.clientY) / 2 - rect.top) / (rect.height || 1) : ((from.x + end.clientX) / 2 - rect.left) / (rect.width || 1), drawn = drawLineInCell(
      editor,
      hit,
      horizontal ? "horizontal" : "vertical",
      !horizontal && hit.rtl ? 1 - fraction : fraction,
      twipsFromPixels(core.contentWidth())
    );
    say(drawn ? void 0 : "tableTab.drawLineRefused");
  }, erase = (editor, from, end) => {
    let last = hitCell(editor, document.elementFromPoint(end.clientX, end.clientY)), candidates = [
      from.hit && { hit: from.hit, ...nearestSide(from.hit, from.x, from.y) },
      last && { hit: last, ...nearestSide(last, end.clientX, end.clientY) }
    ].filter((entry) => entry !== void 0);
    candidates.sort((a, b) => a.distance - b.distance);
    let choice = candidates[0];
    choice && say(eraseCellSide(editor, choice.hit, choice.edge.side, choice.edge.fraction));
  }, insertDrawn = (editor, from, end) => {
    let bounds = editor.dom.getBoundingClientRect(), scale = editor.dom.offsetWidth ? bounds.width / editor.dom.offsetWidth : 1, width = twipsFromPixels(Math.abs(end.clientX - from.x) / (scale || 1)), height = twipsFromPixels(Math.abs(end.clientY - from.y) / (scale || 1)), maxWidth = twipsFromPixels(core.contentWidth()), pos = insertionPos(editor, Math.min(from.x, end.clientX), Math.min(from.y, end.clientY));
    say(
      insertDrawnTable(editor, pos, Math.min(width, maxWidth || width), height) ? void 0 : "tableTab.drawTooSmall"
    );
  };
}

export { cellTarget, drawLineInCell, eraseCellSide, insertDrawnTable, startFreeformTable };
