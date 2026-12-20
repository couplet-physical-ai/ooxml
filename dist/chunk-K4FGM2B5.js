import { paragraphNodeWithBookmarks, sameBookmarkAnchors, modelBookmarkAnchors } from './chunk-FYS4BTHB.js';
import { sectionsOf } from './chunk-PHLBU5RE.js';
import { runToInlineNodes, appendInlineNode } from './chunk-FU4VYB3J.js';
import { gridOf, slotsOf } from './chunk-KDY46UHK.js';
import { schema } from './chunk-QGWYIPRI.js';
import { computeListLabels, numberNotesInOrder, styleCatalogsOf, sectionLayoutJson, sectionsFromLayout, displayListLabel, cellSourceBlocks, resolveTableCellMargins, tablePropertyRevisions, formatNoteNumber, twips, signedTwips, removedByEdit, TABLE_PROPERTY_KEYS, ROW_PROPERTY_KEYS, CELL_PROPERTY_KEYS } from 'ooxml-core/docx';
import { ReplaceStep } from 'prosemirror-transform';
import { Mark } from 'prosemirror-model';
import { notePartsJson, sectionPartsJson, restoreSectionParts, commentThreadsFromDoc, restoreNoteParts, paragraphAttrs, tableGrid, tableCellViews, tableViewAttrs, sameJson, sameRuns, PARAGRAPH_KEEP_KEYS, PARAGRAPH_EAST_ASIAN_KEYS, paragraphFromAttrs, withPriorAttributes, parseBordersJson, rowSpanOf } from 'ooxml-core/docx/ui';

// src/docx/style-catalog-state.ts
function withStyleCatalogs(model, doc) {
  let change = doc.attrs.styleCatalogs;
  if (!change) return model;
  let { numberingToInstall, ...catalogs } = change;
  if (numberingToInstall) {
    let previous = model.numberingCatalog;
    model = {
      ...model,
      numberingCatalog: {
        ...previous,
        nums: { ...numberingToInstall.nums, ...previous?.nums },
        abstractNums: { ...numberingToInstall.abstractNums, ...previous?.abstractNums },
        warnings: previous?.warnings ?? []
      }
    };
  }
  if (catalogs.paragraphStyles === model.paragraphStyles && catalogs.characterStyles === model.characterStyles && catalogs.tableStyles === model.tableStyles)
    return model;
  let { paragraphStyles: _p, characterStyles: _r, tableStyles: _t, ...rest } = model, paragraphStyles = catalogs.paragraphStyles, current = model.paragraphStyles;
  if (!paragraphStyles || !current) return { ...rest, ...catalogs };
  let styles = paragraphStyles.styles;
  for (let [id, retained] of Object.entries(current.styles)) {
    if (!/^ListNumber[2-5]?$/u.test(id) || styles[id] || !retained.numbering) continue;
    let num = model.numberingCatalog?.nums[String(retained.numbering.numId)];
    num && model.numberingCatalog?.abstractNums[num.abstractNumId]?.levels[0]?.paragraphStyleId === id && (styles === paragraphStyles.styles && (styles = { ...styles }), styles[id] = retained);
  }
  for (let [id, style] of Object.entries(paragraphStyles.styles)) {
    let existing = current.styles[id];
    if (!existing || existing.numbering === style.numbering) continue;
    styles === paragraphStyles.styles && (styles = { ...styles });
    let { numbering: _numbering, ...rest2 } = style;
    styles[id] = { ...rest2, ...existing.numbering && { numbering: existing.numbering } };
  }
  return {
    ...rest,
    ...catalogs,
    paragraphStyles: styles === paragraphStyles.styles ? paragraphStyles : { ...paragraphStyles, styles }
  };
}
var priorTables = /* @__PURE__ */ new WeakMap(), cellKey = (cell) => cell.paragraphs[0]?.id ?? "";
function tableRevisionAttribute(table) {
  let revisions = tablePropertyRevisions(table), named = revisions.find((revision) => revision.author) ?? revisions[0];
  if (!named) return null;
  let cells = {};
  for (let row of table.rows)
    for (let cell of row) cell.formatRevision && (cells[cellKey(cell)] = cell.formatRevision);
  return {
    id: named.id,
    author: named.author,
    date: named.date ?? "",
    source: {
      ...table.formatRevision && { table: table.formatRevision },
      ...table.gridRevision && { grid: table.gridRevision },
      cells
    }
  };
}
function fields(source, keys) {
  let record = source;
  return Object.fromEntries(keys.map((key) => [key, structuredClone(record[key] ?? null)]));
}
function withTableRevision(node, table, convert, before) {
  let change = node.attrs.propertyRevision;
  delete table.formatRevision, delete table.gridRevision;
  for (let row of table.rows) for (let cell of row) delete cell.formatRevision;
  if (!change) return table;
  if (change.source) {
    let { table: own, grid, cells = {} } = change.source;
    own && (table.formatRevision = own), grid && (table.gridRevision = grid);
    for (let row of table.rows)
      for (let cell of row) {
        let revision2 = cells[cellKey(cell)];
        revision2 && (cell.formatRevision = revision2);
      }
    return table;
  }
  if (!change.prior) return table;
  let prior = priorTables.get(change.prior);
  prior || (prior = before ? structuredClone(before) : convert(withPriorAttributes(node, change.prior)), priorTables.set(change.prior, prior));
  let revision = (kind, suffix, previous) => ({
    id: `${change.id}${suffix}`,
    kind,
    author: change.author,
    date: change.date,
    previousProperties: previous
  });
  table.formatRevision = revision("tableChange", "", fields(prior, TABLE_PROPERTY_KEYS)), (table.grid || prior.grid) && (table.gridRevision = revision("tableChange", "-grid", { grid: prior.grid ?? null }));
  let rows = table.rowProperties ??= [];
  return table.rows.forEach((row, rowIndex) => {
    let properties = rows[rowIndex] ??= {}, before2 = prior.rowProperties?.[rowIndex] ?? {};
    properties.formatRevision = revision(
      "rowChange",
      `-r${rowIndex}`,
      fields(before2, ROW_PROPERTY_KEYS)
    ), row.forEach((cell, cellIndex) => {
      let priorCell = prior.rows[rowIndex]?.[cellIndex];
      priorCell && (cell.formatRevision = revision(
        "cellChange",
        `-r${rowIndex}c${cellIndex}`,
        fields(priorCell, CELL_PROPERTY_KEYS)
      ));
    });
  }), table;
}
var keyOf = (cell) => cell.paragraphs[0]?.id ?? "";
function structureChanged(node, prior) {
  let fromNode = slotsOf(node).map(
    (row) => row.map((slot) => [
      slot.key,
      slot.span,
      slot.offset ? "continue" : Number(slot.cell.attrs.rowspan) > 1 ? "restart" : "",
      slot.cell.attrs.widthTwips ?? null
    ])
  ), layout = tableGrid(prior), fromModel = prior.rows.map(
    (row, r) => row.map((cell, index) => {
      let entry = layout?.rows[r]?.[index], merge = cell.verticalMerge === "restart" && layout && entry && rowSpanOf(layout, entry) === 1 ? "" : cell.verticalMerge ?? "";
      return [keyOf(cell), cell.gridSpan ?? 1, merge, cell.widthTwips ?? null];
    })
  ), rowShape = (properties) => {
    let { contentControl: _control, ...rest } = properties ?? {};
    return rest;
  }, rowsFromNode = [];
  node.forEach((row) => rowsFromNode.push(rowShape(row.attrs.properties)));
  let rowsFromModel = prior.rows.map((_, r) => rowShape(prior.rowProperties?.[r]));
  return JSON.stringify(fromNode) !== JSON.stringify(fromModel) || JSON.stringify(gridOf(node) ?? null) !== JSON.stringify(prior.grid ?? null) || JSON.stringify(rowsFromNode) !== JSON.stringify(rowsFromModel);
}
function convertRestructuredTable(node, prior, convertParagraph, convertNested, heldControl2) {
  let updated = structuredClone(prior);
  updated.structureEditable = node.attrs.structureEditable === true, node.attrs.restructurable ? updated.restructurable = true : delete updated.restructurable;
  let sources = /* @__PURE__ */ new Map();
  for (let row of prior.rows) for (let cell of row) sources.set(keyOf(cell), cell);
  let before = tableGrid(prior), merged = /* @__PURE__ */ new Map();
  for (let entry of before?.rows.flat() ?? [])
    entry.cell.verticalMerge === "restart" && merged.set(keyOf(entry.cell), rowSpanOf(before, entry));
  updated.rows = slotsOf(node).map(
    (slots) => slots.map((slot) => {
      let base = sources.get(slot.key), cell = base ? structuredClone(base) : { paragraphs: [] };
      slot.span > 1 ? cell.gridSpan = slot.span : delete cell.gridSpan;
      let width = slot.cell.attrs.widthTwips;
      if (width != null ? cell.widthTwips = width : delete cell.widthTwips, slot.offset > 0)
        return cell.verticalMerge = "continue", cell.paragraphs.length || (cell.paragraphs = [{ type: "paragraph", id: slot.key, runs: [{ text: "" }] }]), cell;
      Number(slot.cell.attrs.rowspan) > 1 ? cell.verticalMerge = "restart" : (updated.structureEditable || !(base?.verticalMerge === "restart" && (merged.get(slot.key) ?? 1) === 1)) && delete cell.verticalMerge;
      let paragraphs = [], nested = [];
      slot.cell.forEach((child) => {
        child.type.name === "paragraph" ? paragraphs.push(convertParagraph(child)) : child.type.name === "table" && nested.push(child);
      }), paragraphs.length && (cell.paragraphs = paragraphs);
      let attrs = slot.cell.attrs;
      (!base || attrs.shadingEdited) && (delete cell.shadingThemeFill, attrs.directShadingFill ? cell.shadingFill = String(attrs.directShadingFill) : delete cell.shadingFill);
      let borders = typeof attrs.directBorders == "string" ? attrs.directBorders : null;
      borders ? cell.borders = JSON.parse(borders) : base || delete cell.borders, typeof attrs.margins == "string" && (cell.margins = JSON.parse(attrs.margins)), typeof attrs.verticalAlign == "string" && (cell.verticalAlign = attrs.verticalAlign), delete cell.contentControl, Object.assign(cell, heldControl2(slot.cell, base?.contentControl));
      let index = 0;
      return cell.sourceBlocks && (cell.sourceBlocks = cell.sourceBlocks.map((block) => {
        let target = block.type === "table" ? nested[index++] : void 0;
        return target && block.type === "table" ? convertNested(target, block) : block;
      })), cell;
    })
  );
  let grid = gridOf(node);
  grid && (updated.grid = grid);
  let properties = [];
  return node.forEach((row) => properties.push(structuredClone(row.attrs.properties ?? {}))), properties.some((entry) => Object.keys(entry).length) ? updated.rowProperties = properties : delete updated.rowProperties, updated;
}

// src/docx/table-model-adapter.ts
function cellKey2(cell) {
  return cell.paragraphs[0]?.id ?? "";
}
function readWidthTwips(value) {
  return typeof value == "number" && Number.isSafeInteger(value) && value >= 0 ? twips(value) : void 0;
}
function readWidthPercent(value) {
  return typeof value == "number" && Number.isFinite(value) && value >= 0 ? value : void 0;
}
function tableNode(block, paragraphNode2, tableStyles, theme, nested = false) {
  let layout = tableGrid(block), rows = tableCellViews(block, tableStyles, theme).map((views, rowIndex) => {
    let cells = views.map(({ cell, rowspan, continues, attrs }) => {
      let children = cell.sourceBlocks ? cellSourceBlocks(cell).map(
        (child) => child.type === "paragraph" ? paragraphNode2(child) : tableNode(child, paragraphNode2, tableStyles, theme, true)
      ) : [
        ...cell.paragraphs.map(paragraphNode2),
        ...(cell.nestedTables ?? []).map(
          (preview) => schema.nodes.nestedTablePreview.create({ rowsJson: JSON.stringify(preview.rows) })
        )
      ];
      return schema.node(
        "tableCell",
        {
          sourceCellKey: cellKey2(cell),
          colspan: cell.gridSpan ?? 1,
          rowspan,
          continueKeys: continues.length ? JSON.stringify(continues.map(cellKey2)) : null,
          widthTwips: attrs.widthTwips,
          widthPercent: cell.widthPercent ?? null,
          verticalAlign: attrs.verticalAlign,
          textDirection: cell.textDirection ?? null,
          shadingFill: attrs.shadingFill,
          directShadingFill: cell.shadingFill ?? null,
          borders: attrs.borders,
          directBorders: cell.borders ? JSON.stringify(cell.borders) : null,
          margins: attrs.margins,
          styleVerticalAlign: attrs.styleVerticalAlign,
          styleMargins: attrs.styleMargins,
          contentControl: cell.contentControl ?? null,
          // A merged-away cell's change shows on the cell it merged into.
          cellRevision: cell.cellRevision ?? continues.find((next) => next.cellRevision)?.cellRevision ?? null
        },
        children
      );
    }), heightTwips = block.rowProperties?.[rowIndex]?.heightTwips;
    return schema.node(
      "tableRow",
      {
        heightPx: heightTwips ? heightTwips / 15 : null,
        properties: block.rowProperties?.[rowIndex] ?? null
      },
      cells
    );
  });
  return schema.node(
    "table",
    {
      id: block.id,
      tablePropertiesKnown: true,
      tableStyleId: block.style ?? "",
      tableLook: block.look ?? null,
      tableLayout: block.layout ?? null,
      // Nested tables edit their text on the page; their grid and merges stay as authored.
      structureEditable: !nested && block.structureEditable !== false,
      restructurable: block.restructurable === true || nested && block.structureEditable !== false && !!layout,
      grid: block.grid ? JSON.stringify(block.grid) : null,
      layout: block.layout ?? null,
      ...tableViewAttrs(block, tableStyles),
      inheritedCellMargins: JSON.stringify(
        resolveTableCellMargins(block.style ? { style: block.style } : {}, tableStyles)
      ),
      contentControl: block.contentControl ?? null,
      propertyRevision: tableRevisionAttribute(block)
    },
    rows
  );
}
function tablePropertiesFromNode(node, prior) {
  let { attrs } = node, fallback = attrs.tablePropertiesKnown ? void 0 : prior, look = attrs.tableLook ?? fallback?.look, layout = attrs.tableLayout === "fixed" || attrs.tableLayout === "autofit" ? attrs.tableLayout : fallback?.layout, grid = gridOf(node)?.map(twips) ?? fallback?.grid, widthTwips = readWidthTwips(attrs.widthTwips) ?? fallback?.widthTwips, widthPercent = readWidthPercent(attrs.widthPercent) ?? fallback?.widthPercent, borders = parseBordersJson(attrs.borders) ?? fallback?.borders, alignment = attrs.alignment, indentTwips = attrs.indentTwips;
  return {
    // A change writes a physical alignment; otherwise keep the source's logical start/end.
    ...(alignment === "left" || alignment === "center" || alignment === "right") && alignment !== prior?.alignment && { alignment, justification: alignment },
    ...typeof indentTwips == "number" && Number.isSafeInteger(indentTwips) && {
      indentTwips: signedTwips(indentTwips)
    },
    ...look && { look },
    ...layout && { layout },
    ...grid && { grid },
    ...widthTwips != null && { widthTwips },
    ...widthPercent != null && { widthPercent },
    ...borders && { borders }
  };
}
function heldControl(node, prior) {
  let control = node.attrs.contentControl ?? prior;
  return control && (node.attrs.contentControl || !removedByEdit(control)) ? { contentControl: structuredClone(control) } : {};
}
var tableControl = (node, prior) => heldControl(node, prior?.contentControl);
function tableFormattingFromNode(node) {
  let rowProperties = [];
  return node.forEach((row) => rowProperties.push(structuredClone(row.attrs.properties ?? {}))), {
    rowProperties: rowProperties.some((row) => Object.keys(row).length) ? rowProperties : void 0,
    cellMargins: typeof node.attrs.cellMargins == "string" ? JSON.parse(node.attrs.cellMargins) : void 0
  };
}
function convertSimpleTable(node, convertParagraph, prior) {
  let priorCells = /* @__PURE__ */ new Map();
  for (let row of prior?.rows ?? []) for (let cell of row) priorCells.set(cellKey2(cell), cell);
  let legacy = !node.attrs.tablePropertiesKnown, rows = [];
  return node.forEach((row) => {
    let cells = [];
    row.forEach((cell) => {
      let paragraphs = [];
      cell.forEach((paragraph) => {
        paragraph.type.name === "paragraph" && paragraphs.push(convertParagraph(paragraph));
      });
      let source = priorCells.get(String(cell.attrs.sourceCellKey || "")), {
        paragraphs: _previous,
        borders: _borders,
        margins: _margins,
        verticalAlign: _verticalAlign,
        textDirection: _textDirection,
        widthTwips: _widthTwips,
        widthPercent: _widthPercent,
        contentControl: _control,
        ...properties
      } = source ?? { paragraphs: [] }, direct = typeof cell.attrs.directBorders == "string" ? cell.attrs.directBorders : null, widthTwips = readWidthTwips(cell.attrs.widthTwips), widthPercent = readWidthPercent(cell.attrs.widthPercent) ?? (legacy ? source?.widthPercent : void 0);
      if (cells.push({
        ...structuredClone(properties),
        ...widthTwips !== void 0 && { widthTwips },
        ...widthPercent !== void 0 && { widthPercent },
        ...direct ? { borders: JSON.parse(direct) } : {},
        .../^(lrTb|tbRl|btLr|tb|rl|lr|tbV|rlV|lrV|lrTbV|tbLrV|tbRlV)$/.test(
          String(cell.attrs.textDirection)
        ) ? { textDirection: cell.attrs.textDirection } : {},
        ...typeof cell.attrs.verticalAlign == "string" ? { verticalAlign: cell.attrs.verticalAlign } : {},
        ...typeof cell.attrs.margins == "string" ? { margins: JSON.parse(cell.attrs.margins) } : {},
        ...heldControl(cell, source?.contentControl),
        paragraphs
      }), cell.attrs.shadingEdited) {
        let target = cells[cells.length - 1];
        delete target.shadingThemeFill, delete target.percentageShading, target.shadingFill = String(cell.attrs.directShadingFill), cell.attrs.directShadingThemeFill && (target.shadingThemeFill = structuredClone(cell.attrs.directShadingThemeFill));
      }
    }), rows.push(cells);
  }), rows;
}
function convertMergedTable(node, prior, convertParagraph) {
  let updated = structuredClone(prior);
  delete updated.contentControl, Object.assign(updated, tableControl(node, prior));
  let cellByKey = /* @__PURE__ */ new Map();
  for (let row of updated.rows) for (let cell of row) cellByKey.set(cellKey2(cell), cell);
  return node.forEach((row, _offset, index) => {
    let properties = updated.rowProperties?.[index];
    if (!properties) return;
    delete properties.contentControl;
    let control = row.attrs.properties?.contentControl;
    control && (properties.contentControl = structuredClone(control));
  }), node.forEach(
    (row) => row.forEach((cellNode) => {
      let target = cellByKey.get(String(cellNode.attrs.sourceCellKey || ""));
      if (!target) return;
      let paragraphs = [], nested = [];
      cellNode.forEach((child) => {
        child.type.name === "paragraph" ? paragraphs.push(convertParagraph(child)) : child.type.name === "table" && nested.push(child);
      }), paragraphs.length && (target.paragraphs = paragraphs);
      let control = target.contentControl;
      delete target.contentControl, Object.assign(target, heldControl(cellNode, control));
      let index = 0;
      target.sourceBlocks && (target.sourceBlocks = target.sourceBlocks.map((block) => {
        let node2 = block.type === "table" ? nested[index++] : void 0;
        return node2 && block.type === "table" ? convertStructuredTable(node2, block, convertParagraph) : block;
      }));
    })
  ), updated;
}
function convertStructuredTable(node, prior, convertParagraph) {
  if (!node.attrs.restructurable && node.attrs.structureEditable === false || !structureChanged(node, prior))
    return convertMergedTable(node, prior, convertParagraph);
  let updated = convertRestructuredTable(
    node,
    prior,
    convertParagraph,
    (inner, innerPrior) => convertStructuredTable(inner, innerPrior, convertParagraph),
    heldControl
  );
  return delete updated.contentControl, Object.assign(updated, tableControl(node, prior)), updated;
}

// src/docx/table-copy.ts
function tableBlockIds(table, ids = /* @__PURE__ */ new Set()) {
  ids.add(table.id);
  for (let cell of table.rows.flat()) {
    for (let paragraph of cell.paragraphs) ids.add(paragraph.id);
    for (let block of cell.sourceBlocks ?? [])
      block.type === "table" ? tableBlockIds(block, ids) : ids.add(block.id);
  }
  return ids;
}
function withOwnIds(copy, source, freshId) {
  let taken = tableBlockIds(source), renamed = /* @__PURE__ */ new Map(), pair = (current, original) => current.rows.forEach(
    (row, r) => row.forEach((cell, c) => {
      let before = original?.rows[r]?.[c];
      cell.paragraphs.forEach((paragraph, index) => {
        let old = before?.paragraphs[index]?.id;
        old && old !== paragraph.id && !taken.has(paragraph.id) && renamed.set(old, paragraph.id);
      });
    })
  ), fresh = (block, prefix) => {
    if (!taken.has(block.id)) return block;
    let id = renamed.get(block.id);
    return id || renamed.set(block.id, id = freshId(prefix)), { ...block, id };
  }, table = (current, original) => (pair(current, original), {
    ...current,
    rows: current.rows.map(
      (row, r) => row.map((cell, c) => {
        let originalNested = (original?.rows[r]?.[c]?.sourceBlocks ?? []).filter(
          (block) => block.type === "table"
        ), nested = 0;
        return {
          ...cell,
          paragraphs: cell.paragraphs.map((paragraph) => fresh(paragraph, "p")),
          ...cell.sourceBlocks && {
            sourceBlocks: cell.sourceBlocks.map(
              (block) => block.type === "table" ? fresh(table(block, originalNested[nested++]), "t") : fresh(block, "p")
            )
          }
        };
      })
    )
  });
  return table(copy, source);
}

// src/docx/document-information-attr.ts
function documentInformationJson(model) {
  let info = {};
  model.properties && (info.properties = model.properties);
  let { bibliography: _sources, ...local } = model.packageInformation ?? {};
  return Object.keys(local).length && (info.packageInformation = local), JSON.stringify(info);
}
function readDocumentInformation(value) {
  if (typeof value == "string")
    try {
      let parsed = JSON.parse(value);
      return parsed && typeof parsed == "object" ? parsed : void 0;
    } catch {
      return;
    }
}
function withBibliographySources(model, xml, localPart) {
  let { bibliography, ...local } = model.packageInformation ?? {};
  if (typeof xml == "string")
    return xml === bibliography?.xml ? model : {
      ...model,
      packageInformation: {
        ...local,
        bibliography: { ...localPart ? { part: localPart } : {}, xml }
      }
    };
  if (xml !== null || !bibliography) return model;
  let { packageInformation: _info, ...rest } = model;
  return Object.keys(local).length ? { ...model, packageInformation: local } : rest;
}

// src/docx/model-adapter.ts
function paragraphNode(paragraph, labels, noteNumber) {
  let label = labels.get(paragraph.id), children = paragraph.runs.flatMap((run) => runToInlineNodes(run, noteNumber));
  return paragraphNodeWithBookmarks(
    paragraph,
    children,
    (bookmarkAnchors) => schema.node(
      "paragraph",
      {
        ...paragraphAttrs(paragraph),
        bookmarkAnchors,
        listLabelText: label ? displayListLabel(label.text, label.markerFormat?.fontFamily) : null,
        listSuffix: label?.suffix ?? null,
        listIndentLeftTwips: label?.indentLeftTwips ?? null,
        listHangingTwips: label?.hangingTwips ?? null,
        listFirstLineTwips: label?.firstLineTwips ?? null
      },
      children
    )
  );
}
function modelToDoc(model) {
  let labels = computeListLabels(model), footnoteOrder = numberNotesInOrder(model.blocks, "footnote"), endnoteOrder = numberNotesInOrder(model.blocks, "endnote"), noteNumber = (kind, id) => {
    let number = (kind === "footnote" ? footnoteOrder : endnoteOrder).get(id) ?? 1, format = kind === "footnote" ? model.footnoteNumFmt ?? "decimal" : model.endnoteNumFmt ?? "lowerRoman";
    return { number, label: formatNoteNumber(number, format) };
  }, blocks = model.blocks.map((block) => block.type === "paragraph" ? paragraphNode(block, labels, noteNumber) : tableNode(
    block,
    (paragraph) => paragraphNode(paragraph, labels, noteNumber),
    model.tableStyles,
    model.theme
  ));
  return schema.node(
    "doc",
    {
      pageWidth: model.page.width,
      pageHeight: model.page.height,
      marginTop: model.page.marginTop,
      marginRight: model.page.marginRight,
      marginBottom: model.page.marginBottom,
      marginLeft: model.page.marginLeft,
      sections: model.sections ? sectionLayoutJson(model.sections) : null,
      sectionParts: sectionPartsJson(model.sections),
      noteParts: notePartsJson(model),
      commentThreads: JSON.stringify(model.comments ?? []),
      documentInformation: documentInformationJson(model),
      mailMerge: model.mailMerge ?? null,
      bibliographySources: model.packageInformation?.bibliography?.xml ?? null,
      styleCatalogs: styleCatalogsOf(model),
      documentTheme: model.theme ?? null,
      evenAndOddHeaders: !!model.evenAndOddHeaders,
      trackChanges: !!model.trackChanges,
      trackFormatting: model.trackFormatting !== false,
      trackMoves: model.trackMoves !== false,
      pageColor: model.pageColor ?? null,
      pageColorTheme: model.pageColorTheme ?? null,
      autoHyphenation: !!model.autoHyphenation,
      footnoteNumFmt: model.footnoteNumFmt ?? null,
      endnoteNumFmt: model.endnoteNumFmt ?? null
    },
    blocks
  );
}
function keepHeaderFooterSections(prior, blocks, doc) {
  let source = prior?.find((section2) => section2.headers || section2.footers);
  if (!source) return {};
  let page = {
    width: doc.attrs.pageWidth,
    height: doc.attrs.pageHeight,
    marginTop: doc.attrs.marginTop,
    marginRight: doc.attrs.marginRight,
    marginBottom: doc.attrs.marginBottom,
    marginLeft: doc.attrs.marginLeft
  }, [section] = sectionsOf({ blocks, page });
  return section ? {
    sections: [
      {
        ...section,
        ...source.headers ? { headers: source.headers } : {},
        ...source.footers ? { footers: source.footers } : {}
      }
    ]
  } : {};
}
function withDocumentInformation(model, value, previous) {
  if (value === previous) return model;
  let info = readDocumentInformation(value);
  if (!info) return model;
  let { properties: _properties, packageInformation: _info, ...rest } = model;
  return { ...rest, ...info };
}
function pageColorKept(prior, attrs) {
  return (attrs.pageColor ?? null) === (prior.pageColor ?? null) && JSON.stringify(attrs.pageColor ? attrs.pageColorTheme ?? null : null) === JSON.stringify(prior.pageColor ? prior.pageColorTheme ?? null : null);
}
function onlyNoteNumbersDiffer(node, previous) {
  if (node === previous) return true;
  if (!node.sameMarkup(previous) || node.childCount !== previous.childCount) return false;
  for (let i = 0; i < node.childCount; i++) {
    let child = node.child(i), before = previous.child(i);
    if (!(child === before || child.eq(before)) && (child.type.name !== "noteReference" || before.type !== child.type || !Mark.sameSet(child.marks, before.marks) || Object.keys(child.attrs).some(
      (key) => key !== "number" && key !== "label" && !sameJson(child.attrs[key], before.attrs[key])
    )))
      return false;
  }
  return true;
}
function convertParagraphNode(node, previous, nextId) {
  let runs = [];
  node.forEach((child) => appendInlineNode(runs, child)), runs.length || runs.push({ text: "" });
  let id = String(node.attrs.id || nextId());
  if (previous && (previous.sourceParagraphPropertiesXml ?? null) === (node.attrs.sourceParagraphPropertiesXml ?? null) && (previous.restoredParagraphPropertiesXml ?? null) === (node.attrs.restoredParagraphPropertiesXml ?? null) && sameJson(previous.markRevision ?? null, node.attrs.markRevision ?? null) && sameJson(previous.markInsertion ?? null, node.attrs.markInsertion ?? null) && sameJson(previous.numberingRevision ?? null, node.attrs.numberingRevision ?? null) && sameJson(previous.formatRevision ?? null, node.attrs.formatRevision ?? null) && sameRuns(previous.runs, runs) && previous.align === (node.attrs.align ?? void 0) && previous.justification === (node.attrs.justification ?? void 0) && previous.outlineLevel === (node.attrs.outlineLevel ?? void 0) && previous.direction === (node.attrs.direction ?? void 0) && (previous.style || "") === (node.attrs.style || "") && previous.spacingBeforeTwips === (node.attrs.spacingBeforeTwips ?? void 0) && previous.spacingAfterTwips === (node.attrs.spacingAfterTwips ?? void 0) && previous.lineSpacingTwips === (node.attrs.lineSpacingTwips ?? void 0) && previous.lineSpacingRule === (node.attrs.lineSpacingRule ?? void 0) && previous.indentLeftTwips === (node.attrs.indentLeftTwips ?? void 0) && previous.indentRightTwips === (node.attrs.indentRightTwips ?? void 0) && previous.indentStartTwips === (node.attrs.indentStartTwips ?? void 0) && previous.indentEndTwips === (node.attrs.indentEndTwips ?? void 0) && previous.firstLineTwips === (node.attrs.firstLineTwips ?? void 0) && previous.hangingTwips === (node.attrs.hangingTwips ?? void 0) && (previous.numbering?.numId ?? null) === (node.attrs.numId ?? null) && (previous.numbering ? previous.numbering.level : null) === (node.attrs.ilvl ?? null) && (previous.pageBreakBefore ?? null) === node.attrs.pageBreakBefore && sameJson(previous.tabStops ?? null, node.attrs.tabStops ?? null) && [...PARAGRAPH_KEEP_KEYS, ...PARAGRAPH_EAST_ASIAN_KEYS].every(
    (key) => (previous[key] ?? null) === (node.attrs[key] ?? null)
  ) && sameJson(previous.dropCap ?? null, node.attrs.dropCap ?? null) && sameJson(previous.frame ?? null, node.attrs.frame ?? null) && sameJson(previous.borders ?? null, node.attrs.borders ?? null) && JSON.stringify(previous.percentageShading ?? null) === JSON.stringify(node.attrs.percentageShading ?? null) && (previous.shadingFill ?? null) === (node.attrs.shadingFill ?? null) && sameJson(previous.shadingThemeFill ?? null, node.attrs.shadingThemeFill ?? null) && sameJson(previous.bookmarks ?? [], node.attrs.bookmarks ?? []) && sameBookmarkAnchors(previous, node, runs) && sameJson(previous.permissions ?? null, node.attrs.permissions ?? null) && sameJson(previous.contentControl ?? null, node.attrs.contentControl ?? null) && sameJson(previous.outerContentControls ?? null, node.attrs.outerContentControls ?? null))
    return previous;
  let paragraph = paragraphFromAttrs(node.attrs, id, runs), anchors = modelBookmarkAnchors(node, runs, previous);
  return anchors && (paragraph.bookmarkAnchors = anchors), paragraph;
}
var convertedFrom = /* @__PURE__ */ new WeakMap();
function docToModel(doc, prior, previousDoc) {
  let model = convertDocToModel(doc, prior, previousDoc);
  return convertedFrom.set(model, doc), model;
}
function convertDocToModel(doc, prior, previousDoc) {
  if (previousDoc && convertedFrom.get(prior) === previousDoc && doc.attrs === previousDoc.attrs && doc.childCount === previousDoc.childCount && doc.childCount === prior.blocks.length) {
    let changedIndices = [], fastEligible = true;
    for (let i = 0; i < doc.childCount; i++) {
      let cur = doc.child(i);
      if (cur === previousDoc.child(i)) continue;
      let priorBlock = prior.blocks[i], id = String(cur.attrs.id || "");
      if (cur.type.name !== "paragraph" || !priorBlock || priorBlock.type !== "paragraph" || !id || priorBlock.id !== id) {
        fastEligible = false;
        break;
      }
      changedIndices.push(i);
    }
    if (fastEligible) {
      if (changedIndices.length === 0) return prior;
      let nextId2 = 0, anyChanged = false, blocks2 = prior.blocks.slice();
      for (let idx of changedIndices) {
        let priorParagraph = prior.blocks[idx];
        if (onlyNoteNumbersDiffer(doc.child(idx), previousDoc.child(idx))) continue;
        let updated = convertParagraphNode(
          doc.child(idx),
          priorParagraph,
          () => `p-edit-${++nextId2}`
        );
        updated !== priorParagraph && (blocks2[idx] = updated, anyChanged = true);
      }
      return anyChanged ? { ...prior, blocks: blocks2 } : prior;
    }
  }
  let nextId = 0, previousParagraphs = /* @__PURE__ */ new Map(), priorTables2 = /* @__PURE__ */ new Map(), duplicateIds = /* @__PURE__ */ new Set(), remember = (paragraph) => {
    previousParagraphs.has(paragraph.id) && duplicateIds.add(paragraph.id), previousParagraphs.set(paragraph.id, paragraph);
  }, rememberTable = (table) => {
    for (let row of table.rows)
      for (let cell of row) {
        cell.paragraphs.forEach(remember);
        for (let block of cell.sourceBlocks ?? [])
          block.type === "table" && rememberTable(block);
      }
  };
  for (let block of prior.blocks)
    block.type === "paragraph" ? remember(block) : (priorTables2.has(block.id) && duplicateIds.add(block.id), priorTables2.set(block.id, block), rememberTable(block));
  let unchanged = /* @__PURE__ */ new WeakMap(), unchangedTables = /* @__PURE__ */ new WeakMap(), previousNodes = /* @__PURE__ */ new Map();
  previousDoc?.descendants((node) => {
    if (duplicateIds.has(String(node.attrs.id))) return true;
    if (node.type.name === "paragraph") {
      let paragraph = previousParagraphs.get(String(node.attrs.id));
      return paragraph && (unchanged.set(node, paragraph), previousNodes.set(paragraph.id, node)), false;
    }
    if (node.type.name === "table") {
      let table = priorTables2.get(String(node.attrs.id));
      table && unchangedTables.set(node, table);
    }
    return true;
  });
  let convertParagraph = (node) => {
    let cached = unchanged.get(node);
    if (cached) return cached;
    let id = String(node.attrs.id || ""), previous = id ? previousParagraphs.get(id) : void 0, previousNode = previous && previousNodes.get(id);
    return previous && previousNode && onlyNoteNumbersDiffer(node, previousNode) ? previous : convertParagraphNode(node, previous, () => `p-edit-${++nextId}`);
  }, docIds, freshId = (prefix) => {
    if (!docIds) {
      let ids = /* @__PURE__ */ new Set();
      doc.descendants((node) => {
        node.attrs.id && ids.add(String(node.attrs.id));
      }), docIds = ids;
    }
    let id = "";
    do
      id = `${prefix}-edit-${++nextId}`;
    while (docIds.has(id));
    return docIds.add(id), id;
  }, convertTable = (node) => {
    let id = String(node.attrs.id || `t-edit-${++nextId}`), copiedFrom = node.attrs.copiedFrom, prior2 = priorTables2.get(id) ?? (typeof copiedFrom == "string" ? priorTables2.get(copiedFrom) : void 0), asParagraph = (n) => convertParagraph(n);
    if (prior2 && (prior2.structureEditable === false || node.attrs.structureEditable === false && node.attrs.restructurable)) {
      let table = { ...convertStructuredTable(node, prior2, asParagraph), id };
      return prior2.id === id ? table : withOwnIds(table, prior2, freshId);
    } else {
      let {
        style: priorStyle,
        look: _look,
        layout: _layout,
        grid: _grid,
        widthTwips: _width,
        widthPercent: _percent,
        borders: _borders,
        structureEditable: _structureEditable,
        restructurable: _restructurable,
        ...descriptors
      } = prior2 ?? {}, style = typeof node.attrs.tableStyleId == "string" ? node.attrs.tableStyleId : priorStyle;
      return {
        ...prior2 && { ...descriptors, contentControl: void 0 },
        type: "table",
        id,
        ...style && { style },
        ...tablePropertiesFromNode(node, prior2),
        rows: convertSimpleTable(node, asParagraph, prior2),
        ...tableFormattingFromNode(node),
        ...prior2?.structureEditable !== void 0 || node.attrs.structureEditable === false ? { structureEditable: node.attrs.structureEditable === true } : {},
        ...node.attrs.restructurable ? { restructurable: true } : {},
        ...tableControl(node, prior2)
      };
    }
  }, blocks = [];
  doc.forEach((node) => {
    if (node.type.name === "paragraph" && blocks.push(convertParagraph(node)), node.type.name === "table") {
      let cached = unchangedTables.get(node);
      if (cached) {
        blocks.push(cached);
        return;
      }
      blocks.push(
        withTableRevision(
          node,
          convertTable(node),
          convertTable,
          priorTables2.get(String(node.attrs.id))
        )
      );
    }
  });
  let {
    sections: priorSections,
    footnotes: priorFootnotes,
    endnotes: priorEndnotes,
    comments: priorComments,
    evenAndOddHeaders: _evenOdd,
    trackChanges: _trackChanges,
    trackFormatting: _trackFormatting,
    trackMoves: _trackMoves,
    pageColor: _pageColor,
    pageColorTheme: _pageColorTheme,
    pageFill: priorPageFill,
    autoHyphenation: _hyphenation,
    mailMerge: priorMailMerge,
    ...kept
  } = prior, documentInformation = previousDoc ? withDocumentInformation(
    kept,
    doc.attrs.documentInformation,
    previousDoc.attrs.documentInformation
  ) : kept, rest = withBibliographySources(
    documentInformation,
    doc.attrs.bibliographySources,
    prior.packageInformation?.bibliography?.part
  ), sectionLayout = typeof doc.attrs.sections == "string" ? sectionsFromLayout(doc.attrs.sections, priorSections, blocks) : keepHeaderFooterSections(priorSections, blocks, doc).sections, sections = typeof doc.attrs.sectionParts == "string" && sectionLayout ? restoreSectionParts(sectionLayout, doc.attrs.sectionParts, blocks) : sectionLayout, threads = commentThreadsFromDoc(doc), mailMerge = previousDoc ? doc.attrs.mailMerge ?? void 0 : priorMailMerge;
  return {
    ...previousDoc && previousDoc.attrs.styleCatalogs !== doc.attrs.styleCatalogs ? withStyleCatalogs(rest, doc) : rest,
    ...threads === void 0 ? priorComments !== void 0 ? { comments: priorComments } : {} : threads.length ? { comments: threads } : {},
    ...restoreNoteParts(doc.attrs.noteParts, {
      ...priorFootnotes ? { footnotes: priorFootnotes } : {},
      ...priorEndnotes ? { endnotes: priorEndnotes } : {}
    }),
    blocks,
    ...mailMerge && { mailMerge },
    ...doc.attrs.evenAndOddHeaders ? { evenAndOddHeaders: true } : {},
    trackChanges: !!doc.attrs.trackChanges,
    trackFormatting: doc.attrs.trackFormatting !== false,
    trackMoves: doc.attrs.trackMoves !== false,
    ...doc.attrs.pageColor ? { pageColor: String(doc.attrs.pageColor) } : {},
    ...doc.attrs.pageColor && doc.attrs.pageColorTheme ? { pageColorTheme: structuredClone(doc.attrs.pageColorTheme) } : {},
    // Saving a new page colour replaces w:background, and its fill with it.
    ...priorPageFill && pageColorKept(prior, doc.attrs) ? { pageFill: priorPageFill } : {},
    ...doc.attrs.autoHyphenation ? { autoHyphenation: true } : {},
    ...sections ? { sections } : {},
    page: {
      width: doc.attrs.pageWidth,
      height: doc.attrs.pageHeight,
      marginTop: doc.attrs.marginTop,
      marginRight: doc.attrs.marginRight,
      marginBottom: doc.attrs.marginBottom,
      marginLeft: doc.attrs.marginLeft
    }
  };
}
function isInlineOnlyTransactions(transactions) {
  if (!transactions || transactions.length === 0) return false;
  for (let tr of transactions)
    for (let step of tr.steps) {
      if (!(step instanceof ReplaceStep)) return false;
      let { slice } = step;
      if (slice.openStart !== 0 || slice.openEnd !== 0) return false;
      for (let i = 0; i < slice.content.childCount; i++)
        if (!slice.content.child(i).isInline) return false;
    }
  return true;
}
function assignMissingParagraphIds(state, transactions) {
  if (isInlineOnlyTransactions(transactions)) return null;
  let found = { paragraph: /* @__PURE__ */ new Map(), table: /* @__PURE__ */ new Map() }, missing = [];
  state.doc.descendants((node, pos) => {
    let kind = node.type.name;
    if (kind !== "paragraph" && kind !== "table") return;
    let id = String(node.attrs.id || "");
    if (!id) {
      kind === "paragraph" && missing.push({ pos, attrs: node.attrs });
      return;
    }
    let list = found[kind].get(id);
    list ? list.push({ pos, attrs: node.attrs }) : found[kind].set(id, [{ pos, attrs: node.attrs }]);
  });
  let repeated = (kind) => [...found[kind]].filter(([, list]) => list.length > 1), paragraphs = repeated("paragraph"), tables = repeated("table");
  if (missing.length === 0 && paragraphs.length === 0 && tables.length === 0) return null;
  let keptAt = keptPositions(new Set([...paragraphs, ...tables].map(([id]) => id)), transactions), copies = (list) => list.flatMap(([id, nodes]) => {
    let keep = nodes.find((node) => node.pos === keptAt.get(id)) ?? nodes[0];
    return nodes.filter((node) => node !== keep);
  }), transaction = state.tr, rename = (items, prefix, taken) => {
    let used = /* @__PURE__ */ new Set(), next = 1;
    for (let item of items.sort((a, b) => a.pos - b.pos)) {
      let generated = "";
      do
        generated = `${prefix}-edit-${next++}`;
      while (taken.has(generated) || used.has(generated));
      used.add(generated), transaction = transaction.setNodeMarkup(item.pos, void 0, {
        ...item.attrs,
        id: generated,
        // A copied table keeps where it came from, so its structure is built from that table.
        ...prefix === "t" && { copiedFrom: item.attrs.copiedFrom ?? item.attrs.id }
      });
    }
  };
  return rename([...missing, ...copies(paragraphs)], "p", found.paragraph), rename(copies(tables), "t", found.table), transaction.docChanged ? transaction : null;
}
function keptPositions(ids, transactions) {
  let kept = /* @__PURE__ */ new Map(), before = transactions?.[0]?.before;
  return !before || ids.size === 0 || before.descendants((node, pos) => {
    let id = String(node.attrs.id || "");
    if (node.type.name !== "paragraph" && node.type.name !== "table" || !ids.has(id) || kept.has(id)) return;
    let mapped = pos;
    for (let tr of transactions) {
      let result = tr.mapping.mapResult(mapped, 1);
      if (result.deletedAfter) {
        mapped = null;
        break;
      }
      mapped = result.pos;
    }
    mapped !== null && kept.set(id, mapped);
  }), kept;
}

export { assignMissingParagraphIds, docToModel, modelToDoc, withBibliographySources, withStyleCatalogs };
