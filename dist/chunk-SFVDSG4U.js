import { insertedParagraphAttrs } from './chunk-DIJFUTVY.js';
import { translate } from './chunk-Z7YCQDRB.js';
import { Slice, Fragment } from 'prosemirror-model';
import { hasFormatCriteria, hasReplaceFormat, normalizeFormatColor } from 'ooxml-core/docx';
import { findMatches, expectDefined, insertedTextMarks, FIND_PARAGRAPH_MARK, FIND_OBJECT, FIND_LINE_BREAK, FIND_PAGE_BREAK } from 'ooxml-core/docx/ui';

function positionMatchesFormat(doc, pos, criteria) {
  if (pos < 0 || pos >= doc.content.size) return false;
  let $pos = doc.resolve(pos), para = $pos.parent;
  if (criteria.alignment !== void 0 && (para.attrs.align ?? (para.attrs.direction === "rtl" ? "right" : "left")) !== criteria.alignment)
    return false;
  let marks = $pos.nodeAfter?.isText ? $pos.nodeAfter.marks : $pos.nodeBefore?.isText ? $pos.nodeBefore.marks : $pos.marks();
  if (criteria.styleId !== void 0) {
    let paraStyle = (para.attrs.style || "Normal").toLowerCase(), charStyle = String(
      marks.find((m) => m.type.name === "characterStyle")?.attrs.id ?? ""
    ).toLowerCase(), want = criteria.styleId.toLowerCase();
    if (paraStyle !== want && charStyle !== want) return false;
  }
  if (criteria.bold !== void 0 && marks.some((m) => m.type.name === "bold") !== criteria.bold || criteria.italic !== void 0 && marks.some((m) => m.type.name === "italic") !== criteria.italic || criteria.underline !== void 0 && marks.some((m) => m.type.name === "underline") !== criteria.underline)
    return false;
  let font = marks.find((m) => m.type.name === "font");
  if (criteria.fontFamily !== void 0 && String(font?.attrs.family ?? "").trim().toLowerCase() !== criteria.fontFamily.trim().toLowerCase() || criteria.fontSizePt !== void 0 && Number(font?.attrs.size) !== criteria.fontSizePt)
    return false;
  if (criteria.color !== void 0) {
    let actual = font?.attrs.color ? normalizeFormatColor(String(font.attrs.color)) : void 0;
    if (!actual || actual !== normalizeFormatColor(criteria.color)) return false;
  }
  if (criteria.highlight !== void 0) {
    let actual = marks.find((m) => m.type.name === "highlight")?.attrs.color;
    if (criteria.highlight === "none") {
      if (actual && actual !== "none") return false;
    } else if (actual !== criteria.highlight)
      return false;
  }
  return true;
}
function applyFormatPatchToMarks(schema, marks, patch) {
  let next = [...marks], toggle = (name, value) => {
    if (value === void 0) return;
    let type = schema.marks[name];
    type && (next = next.filter((m) => m.type !== type), value && next.push(type.create()));
  };
  if (toggle("bold", patch.bold), toggle("italic", patch.italic), toggle("underline", patch.underline), patch.fontFamily !== void 0 || patch.fontSizePt !== void 0 || patch.color !== void 0) {
    let fontType = schema.marks.font;
    if (fontType) {
      let existing = next.find((m) => m.type === fontType), attrs = {
        family: existing?.attrs.family ?? null,
        size: existing?.attrs.size ?? null,
        color: existing?.attrs.color ?? null
      };
      patch.fontFamily !== void 0 && (attrs.family = patch.fontFamily), patch.fontSizePt !== void 0 && (attrs.size = patch.fontSizePt), patch.color !== void 0 && (attrs.color = patch.color === null ? null : normalizeFormatColor(patch.color)), next = next.filter((m) => m.type !== fontType), (attrs.family || attrs.size || attrs.color) && next.push(fontType.create(attrs));
    }
  }
  if (patch.highlight !== void 0) {
    let hlType = schema.marks.highlight;
    hlType && (next = next.filter((m) => m.type !== hlType), patch.highlight !== null && patch.highlight !== "none" && next.push(hlType.create({ color: patch.highlight })));
  }
  if (patch.characterStyleId !== void 0) {
    let csType = schema.marks.characterStyle;
    csType && (next = next.filter((m) => m.type !== csType), patch.characterStyleId !== null && next.push(csType.create({ id: patch.characterStyleId })));
  }
  return next;
}
function applyFormatPatchToParagraphAttrs(attrs, patch) {
  if (patch.alignment === void 0 && patch.styleId === void 0) return attrs;
  let next = { ...attrs };
  return patch.alignment !== void 0 && (next.align = patch.alignment, next.justification = null), patch.styleId !== void 0 && (next.style = patch.styleId === null ? "" : patch.styleId), next;
}
function formatSummary(locale, spec) {
  if (!spec) return "";
  let parts = [];
  return spec.fontFamily && parts.push(spec.fontFamily), spec.fontSizePt !== void 0 && parts.push(`${spec.fontSizePt} pt`), spec.bold === true && parts.push(translate(locale, "Bold")), spec.bold === false && parts.push(translate(locale, "Not Bold")), spec.italic === true && parts.push(translate(locale, "Italic")), spec.italic === false && parts.push(translate(locale, "Not Italic")), spec.underline === true && parts.push(translate(locale, "Underline")), spec.underline === false && parts.push(translate(locale, "No Underline")), typeof spec.color == "string" && parts.push(spec.color), typeof spec.highlight == "string" && parts.push(`${translate(locale, "Highlight")}: ${spec.highlight}`), spec.alignment && parts.push(spec.alignment), typeof spec.styleId == "string" && parts.push(spec.styleId), parts.join(", ");
}

// src/docx/search-document.ts
function findableText(doc) {
  let text = "", from = [], to = [], add = (char, start, end) => {
    text += char, from.push(start), to.push(end);
  }, previous = null, inline = (parent, start) => {
    parent.forEach((child, offset) => {
      let pos = start + offset;
      if (child.isText) {
        let value = child.text ?? "";
        for (let index = 0; index < value.length; index++)
          add(value.charAt(index), pos + index, pos + index + 1);
      } else child.type.name === "hardBreak" ? add(FIND_LINE_BREAK, pos, pos + child.nodeSize) : child.type.name === "pageBreak" && child.attrs.kind !== "column" ? add(FIND_PAGE_BREAK, pos, pos + child.nodeSize) : child.isLeaf ? add(FIND_OBJECT, pos, pos + child.nodeSize) : inline(child, pos + 1);
    });
  }, block = (parent, start) => {
    parent.forEach((child, offset) => {
      let pos = start + offset;
      if (child.isTextblock) {
        let contentStart = pos + 1;
        previous && add(
          previous.parent === parent ? FIND_PARAGRAPH_MARK : FIND_OBJECT,
          previous.end,
          contentStart
        ), inline(child, contentStart), previous = { parent, end: pos + child.nodeSize - 1 };
      } else child.isLeaf ? (add(FIND_OBJECT, pos, pos + child.nodeSize), previous = null) : block(child, pos + 1);
    });
  };
  return block(doc, 0), { text, from, to };
}
function findFormatOnlyDocumentMatches(doc, flat, criteria) {
  let matches = [], spanStart = -1, spanParaPos = -1, flush = (endIndex) => {
    if (spanStart < 0 || endIndex <= spanStart) return;
    let from = expectDefined(flat.from[spanStart], "match start"), to = expectDefined(flat.to[endIndex - 1], "match end"), text = flat.text.slice(spanStart, endIndex);
    matches.push({ from, to, text, groups: [text] }), spanStart = -1, spanParaPos = -1;
  };
  for (let i = 0; i < flat.text.length; i++) {
    let ch = flat.text.charAt(i), pos = flat.from[i];
    if (ch === FIND_PARAGRAPH_MARK || ch === FIND_OBJECT) {
      flush(i);
      continue;
    }
    if (positionMatchesFormat(doc, pos, criteria)) {
      let paraPos = doc.resolve(pos).before(doc.resolve(pos).depth);
      spanStart < 0 ? (spanStart = i, spanParaPos = paraPos) : paraPos !== spanParaPos && (flush(i), spanStart = i, spanParaPos = paraPos);
    } else
      flush(i);
  }
  return flush(flat.text.length), matches;
}
function findDocumentMatches(doc, query, options = {}) {
  let criteria = options.format, hasCriteria = hasFormatCriteria(criteria);
  if (!query && !hasCriteria) return [];
  let flat = findableText(doc);
  if (!query && criteria) return findFormatOnlyDocumentMatches(doc, flat, criteria);
  let raw = findMatches(flat.text, query, options);
  return (criteria && hasCriteria ? raw.filter((match) => {
    for (let i = match.start; i < match.end; i++)
      if (!positionMatchesFormat(doc, flat.from[i], criteria)) return false;
    return true;
  }) : raw).map((match) => ({
    from: expectDefined(flat.from[match.start], "match start"),
    to: expectDefined(flat.to[match.end - 1], "match end"),
    text: match.text,
    groups: match.groups
  }));
}
function marksAt(doc, pos) {
  let $pos = doc.resolve(pos);
  return $pos.nodeAfter?.isText ? $pos.nodeAfter.marks : $pos.nodeBefore?.isText ? $pos.nodeBefore.marks : $pos.marks();
}
function replacementParagraphs(schema, parts, marks) {
  let paragraphs = [[]], buffer = "", flush = () => {
    if (!buffer) return;
    paragraphs[paragraphs.length - 1]?.push(schema.text(buffer, insertedTextMarks(marks, buffer))), buffer = "";
  }, inline = (node) => {
    flush(), paragraphs[paragraphs.length - 1]?.push(node);
  }, text = (value) => {
    for (let char of value)
      char === FIND_PARAGRAPH_MARK ? (flush(), paragraphs.push([])) : char === FIND_LINE_BREAK ? inline(
        expectDefined(schema.nodes.hardBreak, "hardBreak node type").create(null, null, marks)
      ) : char === FIND_PAGE_BREAK ? inline(
        expectDefined(schema.nodes.pageBreak, "pageBreak node type").create(
          { kind: "page" },
          null,
          marks
        )
      ) : char !== FIND_OBJECT && (buffer += char);
  };
  for (let part of parts)
    part.kind === "text" ? text(part.text) : part.kind === "paragraph" ? (flush(), paragraphs.push([])) : part.kind === "lineBreak" ? text(FIND_LINE_BREAK) : part.kind === "pageBreak" ? text(FIND_PAGE_BREAK) : part.kind === "tab" ? text("	") : part.kind === "optionalHyphen" ? text("\xAD") : part.kind === "nonBreakingHyphen" ? text("\u2011") : text("\xA0");
  return flush(), paragraphs;
}
function replaceTargets(state, targets, replaceFormat) {
  let { schema } = state, ids = /* @__PURE__ */ new Set();
  state.doc.descendants((node) => {
    typeof node.attrs.id == "string" && node.attrs.id && ids.add(node.attrs.id);
  });
  let counter = 0, nextId = () => {
    let id = "";
    do
      id = `dve-find-${++counter}`;
    while (ids.has(id));
    return ids.add(id), id;
  }, paragraph = expectDefined(schema.nodes.paragraph, "paragraph node type"), patch = hasReplaceFormat(replaceFormat) ? replaceFormat : void 0, transaction = state.tr;
  for (let target of [...targets].sort((left, right) => right.from - left.from)) {
    let $from = state.doc.resolve(target.from), baseAttrs = $from.parent.attrs, patchedAttrs = patch ? applyFormatPatchToParagraphAttrs(baseAttrs, patch) : baseAttrs;
    if (patch && target.parts.length === 0) {
      let originalMarks = marksAt(state.doc, target.from), nextMarks = applyFormatPatchToMarks(schema, originalMarks, patch), text = state.doc.textBetween(target.from, target.to, `
`);
      if (text && (transaction = transaction.replaceWith(
        target.from,
        target.to,
        schema.text(text, insertedTextMarks(nextMarks, text))
      )), patchedAttrs !== baseAttrs) {
        let paraPos = $from.before($from.depth);
        transaction = transaction.setNodeMarkup(paraPos, void 0, patchedAttrs);
      }
      continue;
    }
    let baseMarks = target.insertionMarks ?? marksAt(state.doc, target.from), marks = patch ? applyFormatPatchToMarks(schema, baseMarks, patch) : baseMarks, nodes = replacementParagraphs(schema, target.parts, marks).map(
      (content, index) => paragraph.create(
        index === 0 ? patchedAttrs : { ...insertedParagraphAttrs(patchedAttrs), id: nextId() },
        content
      )
    );
    if (transaction = transaction.replace(
      target.from,
      target.to,
      new Slice(Fragment.from(nodes), 1, 1)
    ), patch && patchedAttrs !== baseAttrs) {
      let paraPos = $from.before($from.depth), mapped = transaction.mapping.map(paraPos);
      transaction.doc.nodeAt(mapped)?.type === paragraph && (transaction = transaction.setNodeMarkup(mapped, void 0, patchedAttrs));
    }
  }
  return transaction;
}

export { findDocumentMatches, formatSummary, replaceTargets };
