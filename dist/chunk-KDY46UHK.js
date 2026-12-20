import { schema } from './chunk-QGWYIPRI.js';
import { tableGrid, rowSpanOf, continuationsOf } from 'ooxml-core/docx/ui';

var keysOf = (cell) => {
  try {
    let parsed = JSON.parse(String(cell.attrs.continueKeys ?? "[]"));
    return Array.isArray(parsed) ? parsed.map(String) : [];
  } catch {
    return [];
  }
}, gridOf = (table) => {
  try {
    let parsed = table.attrs.grid ? JSON.parse(String(table.attrs.grid)) : void 0;
    if (!Array.isArray(parsed)) return;
    let widths = parsed.map(Number);
    return widths.every((width) => Number.isSafeInteger(width) && width >= 0) ? widths : void 0;
  } catch {
    return;
  }
};
function slotsOf(table) {
  let pending = /* @__PURE__ */ new Map(), rows = [];
  return table.forEach((row, _offset, r) => {
    let carried = [...pending.get(r) ?? []].sort((a, b) => a.col - b.col), slots = [], cells = [];
    row.forEach((cell) => cells.push(cell));
    let col = Number(row.attrs.properties?.gridBefore) || 0, next = 0;
    for (; carried.length || next < cells.length; ) {
      let continued = carried[0];
      if (continued && continued.col === col) {
        slots.push(continued), col += continued.span, carried.shift();
        continue;
      }
      let cell = cells[next++];
      if (!cell) break;
      let span = Number(cell.attrs.colspan) || 1, key = String(cell.attrs.sourceCellKey || cell.firstChild?.attrs.id || "");
      slots.push({ row: r, col, span, cell, offset: 0, key });
      let rowspan = Number(cell.attrs.rowspan) || 1, names = keysOf(cell);
      for (let k = 1; k < rowspan; k++)
        pending.set(r + k, [
          ...pending.get(r + k) ?? [],
          { row: r + k, col, span, cell, offset: k, key: names[k - 1] ?? `${key}~${k}` }
        ]);
      col += span;
    }
    rows.push(slots);
  }), rows;
}
var json = (value) => {
  try {
    return typeof value == "string" ? JSON.parse(value) : void 0;
  } catch {
    return;
  }
};
function skeletonOf(table) {
  let rows = slotsOf(table).map(
    (slots) => slots.map((slot) => {
      let { cell } = slot, base = slot.offset === 0 ? { paragraphs: [] } : { paragraphs: [{ type: "paragraph", id: slot.key, runs: [{ text: "" }] }] };
      slot.span > 1 && (base.gridSpan = slot.span);
      let width = cell.attrs.widthTwips;
      if (width != null && (base.widthTwips = width), slot.offset > 0)
        return base.verticalMerge = "continue", base;
      Number(cell.attrs.rowspan) > 1 && (base.verticalMerge = "restart"), cell.forEach((child) => {
        if (child.type.name === "paragraph") {
          let text = child.textContent || (child.childCount ? "\uFFFC" : "");
          base.paragraphs.push({
            type: "paragraph",
            id: String(child.attrs.id),
            runs: [{ text }]
          });
        } else child.type.name === "table" ? (base.sourceBlocks ??= []).push({ type: "table", id: String(child.attrs.id), rows: [] }) : (base.nestedTables ??= []).push({ rows: [] });
      }), base.paragraphs.length || base.paragraphs.push({ type: "paragraph", id: slot.key, runs: [{ text: "" }] }), cell.attrs.verticalAlign && (base.verticalAlign = cell.attrs.verticalAlign), cell.attrs.directShadingFill && (base.shadingFill = String(cell.attrs.directShadingFill));
      let borders = json(cell.attrs.directBorders);
      borders && (base.borders = borders);
      let margins = json(cell.attrs.margins);
      return margins && (base.margins = margins), base;
    })
  ), model = { type: "table", id: String(table.attrs.id), rows }, grid = gridOf(table);
  grid && (model.grid = grid);
  let properties = [];
  return table.forEach((row) => properties.push(structuredClone(row.attrs.properties ?? {}))), properties.some((entry) => Object.keys(entry).length) && (model.rowProperties = properties), model;
}
var FORMAT_KEYS = [
  "style",
  "align",
  "justification",
  "direction",
  "spacingBeforeTwips",
  "spacingAfterTwips",
  "lineSpacingTwips",
  "lineSpacingRule",
  "indentLeftTwips",
  "indentRightTwips",
  "indentStartTwips",
  "indentEndTwips",
  "firstLineTwips",
  "hangingTwips"
];
function paragraphNode(model, known) {
  let existing = known.get(model.id);
  if (existing) return existing;
  let attrs = { id: model.id }, source = model;
  for (let key of FORMAT_KEYS) source[key] !== void 0 && (attrs[key] = source[key]);
  return schema.nodes.paragraph.create(attrs);
}
function nodeFromResult(old, result, nested) {
  let grid = tableGrid(result);
  if (!grid) return;
  let cellOf = /* @__PURE__ */ new Map(), known = /* @__PURE__ */ new Map();
  for (let row of slotsOf(old))
    for (let slot of row)
      slot.offset || slot.cell.forEach((child) => {
        child.type.name === "paragraph" && (known.set(String(child.attrs.id), child), cellOf.set(String(child.attrs.id), slot.cell));
      });
  let rows = grid.rows.map((entries, r) => {
    let cells = [];
    for (let entry of entries) {
      let model = entry.cell;
      if (model.verticalMerge === "continue") continue;
      let rowspan = rowSpanOf(grid, entry), keys = continuationsOf(grid, entry).map((c) => c.cell.paragraphs[0]?.id ?? ""), ids = model.paragraphs.map((p) => p.id), source = ids.map((id) => cellOf.get(id)).find(Boolean), attrs = {
        ...source?.attrs ?? {},
        sourceCellKey: ids.includes(String(source?.firstChild?.attrs.id)) ? source?.attrs.sourceCellKey || ids[0] || "" : ids[0] || "",
        colspan: entry.span,
        rowspan,
        widthTwips: model.widthTwips ?? null,
        continueKeys: keys.length ? JSON.stringify(keys) : null
      };
      source || Object.assign(attrs, {
        verticalAlign: model.verticalAlign ?? null,
        shadingFill: model.shadingFill ?? null,
        directShadingFill: model.shadingFill ?? null,
        borders: model.borders ? JSON.stringify(model.borders) : null,
        directBorders: model.borders ? JSON.stringify(model.borders) : null,
        margins: model.margins ? JSON.stringify(model.margins) : null,
        contentControl: null
      });
      let content = [], wanted = new Set(ids);
      source?.forEach((child) => {
        (child.type.name !== "paragraph" || wanted.has(String(child.attrs.id))) && content.push(child);
      });
      let present = new Set(content.map((child) => String(child.attrs.id)));
      for (let paragraph of model.paragraphs)
        present.has(paragraph.id) || content.push(paragraphNode(paragraph, known));
      cells.push(schema.nodes.tableCell.create(attrs, content));
    }
    let properties = result.rowProperties?.[r], height = properties?.heightTwips;
    return schema.nodes.tableRow.create(
      {
        heightPx: height ? height / 15 : null,
        properties: properties && Object.keys(properties).length ? properties : null
      },
      cells
    );
  });
  return schema.nodes.table.create(
    {
      ...old.attrs,
      structureEditable: !nested && rows.every((row) => row.childCount === (result.grid?.length ?? row.childCount)) && rows.every(
        (row) => row.children.every(
          (cell) => cell.attrs.colspan === 1 && cell.attrs.rowspan === 1 && cell.children.every((block) => block.type === schema.nodes.paragraph)
        )
      ),
      restructurable: true,
      grid: result.grid ? JSON.stringify(result.grid) : null
    },
    rows
  );
}

export { gridOf, keysOf, nodeFromResult, skeletonOf, slotsOf };
