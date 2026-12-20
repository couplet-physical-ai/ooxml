import { effectiveFont, bookmarkRanges } from './chunk-XWL74VPF.js';
import { docToModel } from './chunk-K4FGM2B5.js';
import { PICTURE_TYPES, readBytes, newPicturePartName, fitPicture } from './chunk-MXVJ7MH6.js';
import { deleteCollapsedOutlineBranches } from './chunk-FTEAWTG2.js';
import { schema } from './chunk-QGWYIPRI.js';
import { closeHistory } from 'prosemirror-history';
import { PluginKey, TextSelection, Plugin, NodeSelection } from 'prosemirror-state';
import { borderThemeReference, borderThemeFields, fieldResultRanges, inlineNodeRun, runToInlineNodes, markGenerated, emptySimpleFieldResult, formattingLimited, deleteFieldSelection } from 'ooxml-core/docx/ui';
import { resolveNumberingLevel, isHeadingListKind, wordClipboardPictures, clipboardPictureLimit, wordClipboardPicture, simpleTextBoxDrawing, styleRefSource, computedFields, isFieldLocked, parseStyleReference, bodyStyleRefResult, fieldName, COMPUTED_FIELD_NAMES, PAGE_FIELD_NAMES, withFieldCodeFormatting, fieldResultRun, createListDefinition, linkStylesToList, createPictureBulletList, headingListLevels, ensureListDefinition } from 'ooxml-core/docx';
import { Slice, Mark, Fragment } from 'prosemirror-model';
import { ReplaceStep } from 'prosemirror-transform';
import { wordArtRgb, normalizeWordArtGradient } from 'ooxml-core/drawingml';
import { reviewSourceLength } from 'ooxml-core/docx/layout';

var LINES = 3;
function readDropCap(view) {
  let pair = findPair(view);
  if (!pair) return;
  let body = view.state.doc.nodeAt(pair.bodyPos), frame = pair.framePos === void 0 ? void 0 : view.state.doc.nodeAt(pair.framePos), text = frame?.firstChild ?? body.firstChild;
  if (!text?.isText) return;
  let cap = frame?.attrs.dropCap;
  return {
    style: cap?.style ?? "none",
    lines: cap?.lines ?? LINES,
    distanceTwips: cap?.distanceTwips ?? 0,
    fontFamily: effectiveFont(view.state, text, frame ?? body, (pair.framePos ?? pair.bodyPos) + 1).family
  };
}
function findPair(view) {
  let { $from } = view.state.selection;
  if ($from.parent.type.name !== "paragraph") return;
  let index = $from.index($from.depth - 1), container = $from.node($from.depth - 1), here = $from.before();
  if ($from.parent.attrs.dropCap)
    return container.maybeChild(index + 1)?.type.name === "paragraph" ? { framePos: here, bodyPos: here + $from.parent.nodeSize } : void 0;
  let previous = index > 0 ? container.child(index - 1) : void 0;
  return previous?.attrs.dropCap ? { framePos: here - previous.nodeSize, bodyPos: here } : { bodyPos: here };
}
function capMarks(node, size, family) {
  let marks = node.marks.filter((mark) => mark.type !== schema.marks.font), font = node.marks.find((mark) => mark.type === schema.marks.font);
  return [
    ...marks,
    schema.marks.font.create({ ...font?.attrs, size, ...family ? { family } : {} })
  ];
}
function plainMarks(node) {
  return node.marks.flatMap((mark) => mark.type !== schema.marks.font ? [mark] : mark.attrs.family || mark.attrs.color ? [schema.marks.font.create({ ...mark.attrs, size: null })] : []);
}
function setDropCap(view, style, options) {
  if (!view.editable || options && (!Number.isInteger(options.lines) || options.lines < 1 || options.lines > 10 || options.distanceTwips !== void 0 && (!Number.isSafeInteger(options.distanceTwips) || options.distanceTwips < 0)))
    return false;
  let pair = findPair(view);
  if (!pair) return false;
  let { doc } = view.state, body = doc.nodeAt(pair.bodyPos), frame = pair.framePos === void 0 ? void 0 : doc.nodeAt(pair.framePos), tr = view.state.tr;
  if (style === "none") {
    if (!frame) return false;
    let letters = [];
    return frame.forEach(
      (child) => letters.push(child.isText ? schema.text(child.text, plainMarks(child)) : child)
    ), tr = tr.insert(pair.bodyPos + 1, letters).delete(pair.framePos, pair.framePos + frame.nodeSize), tr.setSelection(TextSelection.near(tr.doc.resolve(pair.framePos + 1))), view.dispatch(closeHistory(tr).scrollIntoView()), true;
  }
  let previous = frame?.attrs.dropCap, lines2 = options?.lines ?? previous?.lines ?? LINES, cap = {
    ...previous,
    style,
    lines: lines2,
    ...options?.distanceTwips !== void 0 ? { distanceTwips: options.distanceTwips } : {}
  }, bodyText = body.firstChild, base = effectiveFont(
    view.state,
    bodyText?.isText ? bodyText : schema.text("x"),
    body,
    pair.bodyPos + 1
  ).size;
  if (frame) {
    if (tr = tr.setNodeMarkup(pair.framePos, void 0, {
      ...frame.attrs,
      dropCap: cap,
      ...options ? { lineSpacingRule: "exact", lineSpacingTwips: Math.round(base * lines2 * 1.2 * 20) } : {}
    }), options) {
      let offset = pair.framePos + 1;
      frame.forEach((child) => {
        if (child.isText) {
          tr.removeMark(offset, offset + child.nodeSize, schema.marks.font);
          let font = capMarks(child, Math.round(base * lines2 * 1.65), options.fontFamily).at(-1);
          tr.addMark(offset, offset + child.nodeSize, font);
        }
        offset += child.nodeSize;
      });
    }
    return view.dispatch(closeHistory(tr)), true;
  }
  let letter = body.firstChild;
  if (!letter?.isText || !letter.text || /^\s/.test(letter.text)) return false;
  let first = letter.text.codePointAt(0), char = String.fromCodePoint(first), size = Math.round(base * lines2 * 1.65), initial = schema.text(char, capMarks(letter, size, options?.fontFamily)), frameNode = schema.nodes.paragraph.create(
    {
      dropCap: cap,
      lineSpacingRule: "exact",
      lineSpacingTwips: Math.round(base * lines2 * 1.2 * 20),
      spacingBeforeTwips: 0,
      spacingAfterTwips: 0
    },
    initial
  );
  return tr = tr.delete(pair.bodyPos + 1, pair.bodyPos + 1 + char.length).insert(pair.bodyPos, frameNode), tr.setSelection(TextSelection.near(tr.doc.resolve(pair.bodyPos + frameNode.nodeSize + 1))), view.dispatch(closeHistory(tr).scrollIntoView()), true;
}
var PEN = { style: "single", sizeEighthPoints: 4, spacePoints: 1 }, SIDES_OF = {
  bottom: ["bottom"],
  top: ["top"],
  left: ["left"],
  right: ["right"],
  all: ["top", "bottom", "left", "right"],
  outside: ["top", "bottom", "left", "right"],
  insideH: ["between"]
};
function selectedParagraphs(state) {
  let positions = [];
  return state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
    node.type.name === "paragraph" && positions.push(pos);
  }), !positions.length && state.selection.$from.parent.type.name === "paragraph" && positions.push(state.selection.$from.before()), positions;
}
var bordersOf = (attrs) => typeof attrs.borders == "object" && attrs.borders ? attrs.borders : {};
function setShading(view, value, theme) {
  if (!view.editable || value !== null && !/^#[0-9a-f]{6}$/i.test(value)) return false;
  let tr = view.state.tr;
  for (let pos of selectedParagraphs(view.state)) {
    let node = tr.doc.nodeAt(pos);
    node && (tr = tr.setNodeMarkup(pos, void 0, {
      ...node.attrs,
      shadingFill: value ? value.toUpperCase() : null,
      shadingThemeFill: value && theme ? theme : null,
      percentageShading: null
    }));
  }
  return tr.docChanged ? (view.dispatch(closeHistory(tr)), true) : false;
}
function insertHorizontalLine(view) {
  if (!view.editable) return false;
  let { $from } = view.state.selection, at = $from.parent.type.name === "paragraph" ? $from.after() : view.state.doc.content.size, line = schema.nodes.paragraph.create({
    borders: { bottom: { ...PEN, sizeEighthPoints: 6 } }
  }), after = schema.nodes.paragraph.create(), tr = view.state.tr.insert(at, [line, after]);
  return view.dispatch(
    closeHistory(
      tr.setSelection(TextSelection.create(tr.doc, at + line.nodeSize + 1))
    ).scrollIntoView()
  ), true;
}
function setBorders(view, preset) {
  if (!view.editable) return false;
  if (preset === "horizontal") return insertHorizontalLine(view);
  if (preset === "insideV") return false;
  let positions = selectedParagraphs(view.state), sides = preset === "none" ? [] : SIDES_OF[preset], allHave = preset !== "none" && positions.every((pos) => {
    let borders = bordersOf(view.state.doc.nodeAt(pos)?.attrs ?? {});
    return sides.every((side) => borders[side] && borders[side]?.style !== "none");
  }), tr = view.state.tr;
  for (let pos of positions) {
    let node = tr.doc.nodeAt(pos);
    if (!node) continue;
    let next;
    if (preset === "none") next = null;
    else {
      let merged = { ...bordersOf(node.attrs) };
      for (let side of sides)
        allHave ? delete merged[side] : merged[side] = { ...PEN };
      next = Object.keys(merged).length ? merged : null;
    }
    tr = tr.setNodeMarkup(pos, void 0, { ...node.attrs, borders: next });
  }
  return tr.docChanged ? (view.dispatch(closeHistory(tr)), true) : false;
}
var HEX = /^#?[0-9a-f]{6}$/i, asHex = (value) => typeof value == "string" && HEX.test(value) ? `#${value.replace("#", "")}` : null;
function readBordersAndShading(state) {
  let node = state.doc.nodeAt(selectedParagraphs(state)[0] ?? -1), borders = bordersOf(node?.attrs ?? {}), pen = borders.top ?? borders.bottom ?? borders.left ?? borders.right, style = pen?.style;
  return {
    sides: Object.fromEntries(
      ["top", "bottom", "left", "right"].map((side) => [
        side,
        !!(borders[side] && borders[side]?.style !== "none")
      ])
    ),
    style: style === "double" || style === "dotted" || style === "dashed" ? style : "single",
    sizeEighthPoints: pen?.sizeEighthPoints ?? PEN.sizeEighthPoints,
    color: asHex(pen?.color),
    fill: asHex(node?.attrs.shadingFill),
    ...asHex(pen?.color) && pen?.themeColor ? { colorTheme: borderThemeReference(pen) } : {},
    ...asHex(node?.attrs.shadingFill) && node?.attrs.shadingThemeFill ? { fillTheme: node.attrs.shadingThemeFill } : {}
  };
}
function applyBordersAndShading(view, settings) {
  if (!view.editable) return false;
  let fill = asHex(settings.fill)?.toUpperCase() ?? null, color = asHex(settings.color), tr = view.state.tr;
  for (let pos of selectedParagraphs(view.state)) {
    let node = tr.doc.nodeAt(pos);
    if (!node) continue;
    let borders = { ...bordersOf(node.attrs) };
    for (let side of ["top", "bottom", "left", "right"])
      settings.sides[side] ? borders[side] = {
        ...PEN,
        style: settings.style,
        sizeEighthPoints: settings.sizeEighthPoints,
        ...color ? { color, ...borderThemeFields(settings.colorTheme) } : {}
      } : delete borders[side];
    tr = tr.setNodeMarkup(pos, void 0, {
      ...node.attrs,
      borders: Object.keys(borders).length ? borders : null,
      shadingFill: fill,
      // A Theme Colors fill stores its reference; an unchanged fill keeps its theme colour.
      shadingThemeFill: fill ? settings.fillTheme ?? (fill === (asHex(node.attrs.shadingFill)?.toUpperCase() ?? null) ? node.attrs.shadingThemeFill ?? null : null) : null,
      percentageShading: null
    });
  }
  return tr.docChanged ? (view.dispatch(closeHistory(tr)), true) : false;
}
function paragraphPositions(view) {
  let { state } = view, positions = [];
  return state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
    node.type.name === "paragraph" && positions.push(pos);
  }), !positions.length && state.selection.$from.parent.type.name === "paragraph" && positions.push(state.selection.$from.before()), positions;
}
function listKindOf(node, catalog) {
  if (node.attrs.numId == null) return null;
  let level = catalog ? resolveNumberingLevel(catalog, String(node.attrs.numId), node.attrs.ilvl ?? 0) : void 0;
  return level ? level.numFmt === "bullet" ? "bullet" : "decimal" : "other";
}
function selectionIsListKind(view, kind, catalog) {
  let positions = paragraphPositions(view);
  return positions.length ? positions.every((pos) => listKindOf(view.state.doc.nodeAt(pos), catalog) === kind) : false;
}
function toggleList(view, alreadyKind, ensureNumId) {
  if (!view.editable) return;
  let positions = paragraphPositions(view);
  if (!positions.length) return;
  let transaction = closeHistory(view.state.tr);
  if (alreadyKind)
    for (let pos of positions) {
      let node = transaction.doc.nodeAt(pos);
      node && (transaction = transaction.setNodeMarkup(pos, void 0, {
        ...node.attrs,
        numId: null,
        ilvl: null
      }));
    }
  else {
    let numId = ensureNumId();
    for (let pos of positions) {
      let node = transaction.doc.nodeAt(pos);
      if (!node) continue;
      let level = node.attrs.numId != null ? node.attrs.ilvl ?? 0 : 0;
      transaction = transaction.setNodeMarkup(pos, void 0, {
        ...node.attrs,
        numId,
        ilvl: level
      });
    }
  }
  view.dispatch(transaction.scrollIntoView());
}
function removeList(view) {
  if (!view.editable) return false;
  let positions = paragraphPositions(view).filter(
    (pos) => view.state.doc.nodeAt(pos)?.attrs.numId != null
  );
  if (!positions.length) return false;
  let transaction = closeHistory(view.state.tr);
  for (let pos of positions) {
    let node = transaction.doc.nodeAt(pos);
    node && (transaction = transaction.setNodeMarkup(pos, void 0, {
      ...node.attrs,
      numId: null,
      ilvl: null
    }));
  }
  return view.dispatch(transaction.scrollIntoView()), true;
}
function changeListLevel(view, delta) {
  if (!view.editable) return false;
  let positions = paragraphPositions(view).filter(
    (pos) => view.state.doc.nodeAt(pos)?.attrs.numId != null
  );
  if (!positions.length) return false;
  let transaction = closeHistory(view.state.tr);
  for (let pos of positions) {
    let node = transaction.doc.nodeAt(pos);
    if (!node) continue;
    let level = Math.min(8, Math.max(0, Number(node.attrs.ilvl ?? 0) + delta));
    transaction = transaction.setNodeMarkup(pos, void 0, { ...node.attrs, ilvl: level });
  }
  return view.dispatch(transaction.scrollIntoView()), true;
}
var exitListOnEmptyEnter = (state, dispatch, view) => {
  if (view && !view.editable) return false;
  let node = state.selection.$from.parent;
  if (node.type.name !== "paragraph" || node.attrs.numId == null || node.content.size !== 0)
    return false;
  if (!dispatch) return true;
  let pos = state.selection.$from.before();
  return dispatch(state.tr.setNodeMarkup(pos, void 0, { ...node.attrs, numId: null, ilvl: null })), true;
};
function levelCommand(delta) {
  return (state, dispatch, view) => {
    if (view && !view.editable) return false;
    let node = state.selection.$from.parent;
    if (node.type.name !== "paragraph" || node.attrs.numId == null) return false;
    if (!dispatch) return true;
    let pos = state.selection.$from.before(), level = Math.min(8, Math.max(0, Number(node.attrs.ilvl ?? 0) + delta));
    return dispatch(state.tr.setNodeMarkup(pos, void 0, { ...node.attrs, ilvl: level })), true;
  };
}
var indentListItem = levelCommand(1), outdentListItem = levelCommand(-1);
function applyCustomList(view, model, levels) {
  toggleList(view, false, () => {
    let created = createListDefinition(model.numberingCatalog, levels);
    model.numberingCatalog = created.catalog;
    let linked = linkStylesToList(model.paragraphStyles, levels, created.numId);
    return linked && (model.paragraphStyles = linked), created.numId;
  });
}
function applyPictureBulletList(view, model, picture) {
  toggleList(view, false, () => {
    let created = createPictureBulletList(model.numberingCatalog, picture);
    return model.numberingCatalog = created.catalog, created.numId;
  });
}
function runListAction(view, key2, model) {
  if (key2 === "remove") removeList(view);
  else if (key2 === "increaseLevel") changeListLevel(view, 1);
  else if (key2 === "decreaseLevel") changeListLevel(view, -1);
  else if (isHeadingListKind(key2))
    toggleList(view, false, () => {
      let levels = headingListLevels(key2).map(
        (level) => model.paragraphStyles?.styles[level.paragraphStyleId] ? level : (({ paragraphStyleId: _removed, ...rest }) => rest)(level)
      ), created = createListDefinition(model.numberingCatalog, levels);
      model.numberingCatalog = created.catalog;
      let linked = linkStylesToList(model.paragraphStyles, levels, created.numId);
      return linked && (model.paragraphStyles = linked), created.numId;
    });
  else if (key2 === "multilevel" || key2 === "outline")
    toggleList(view, false, () => {
      let created = ensureListDefinition(model.numberingCatalog, key2);
      return model.numberingCatalog = created.catalog, created.numId;
    });
  else {
    let kind = key2 === "bullet" ? "bullet" : "decimal", already = selectionIsListKind(view, kind, model.numberingCatalog);
    toggleList(view, already, () => {
      let created = ensureListDefinition(model.numberingCatalog, kind);
      return model.numberingCatalog = created.catalog, created.numId;
    });
  }
}

// src/files/clipboard-rtf.ts
function clipboardRtf(data, html, plain, textOnly = false) {
  if (!data || html || textOnly && plain) return;
  let source = data.getData("text/rtf") || data.getData("application/rtf");
  return readClipboardRtf(source, plain);
}
function readClipboardRtf(source, plain = "") {
  if (!source || !/^\s*\{\\rtf1\b/i.test(source)) return;
  let fallback = { html: "", text: plain };
  return import('ooxml-core/docx/load').then(({ rtfClipboardContent }) => rtfClipboardContent(source)).then(
    (content) => content ?? fallback,
    () => fallback
  );
}
var DROPPABLE = /* @__PURE__ */ new Set([...Object.keys(PICTURE_TYPES), "image/svg+xml"]);
function pictureFiles(data) {
  return Array.from(data?.files ?? []).filter((file) => DROPPABLE.has(file.type.toLowerCase()));
}
function dragHasPicture(data) {
  if (!data?.types.includes("Files")) return false;
  let items = Array.from(data.items ?? []);
  return !items.length || items.some((item) => item.kind === "file" && (!item.type || DROPPABLE.has(item.type)));
}
function caretAtPoint(view, clientX, clientY) {
  let found;
  try {
    found = view.posAtCoords({ left: clientX, top: clientY });
  } catch {
    return false;
  }
  return found ? (view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(found.pos)))), true) : false;
}
async function insertAll(host, files) {
  for (let file of files) if (!await host.insert(file)) return;
}
function attachPictureDrop(canvas, host) {
  let listeners = new AbortController(), options = { capture: true, signal: listeners.signal };
  return canvas.addEventListener(
    "dragover",
    (event) => {
      let view = host.editableView();
      !view || view.dragging || !dragHasPicture(event.dataTransfer) || (event.preventDefault(), event.dataTransfer && (event.dataTransfer.dropEffect = "copy"));
    },
    options
  ), canvas.addEventListener(
    "drop",
    (event) => {
      let view = host.editableView(), files = pictureFiles(event.dataTransfer);
      if (!view || view.dragging || !files.length) return;
      event.preventDefault(), event.stopPropagation();
      let { clientX, clientY } = event;
      host.placeCaret?.(clientX, clientY) || caretAtPoint(view, clientX, clientY), insertAll(host, files);
    },
    options
  ), () => listeners.abort();
}
function pictureClipboardPlugin(accepts, insert) {
  return new Plugin({
    props: {
      handlePaste(view, event) {
        let data = event.clipboardData;
        if (!view.editable || !data || !accepts(view) || data.getData("text/html") || data.getData("text/plain")) return false;
        let files = pictureFiles(data);
        return files.length ? (insertAll({ editableView: () => view, insert }, files), true) : false;
      }
    }
  });
}

// src/docx/word-pictures.ts
var key = new PluginKey("wordClipboardPictures");
function stageWordPictures(view, html, fallback) {
  let stage = key.get(view.state)?.spec.stage;
  return stage?.(html, fallback);
}
function wordPicturesPlugin(host, pending, paste) {
  let serial = 0;
  return new Plugin({
    key,
    stage(html, fallback) {
      let sources = wordClipboardPictures(html), remaining = clipboardPictureLimit;
      return sources.map((source, index) => {
        if (index >= 128 || remaining <= 0) return;
        let image = wordClipboardPicture(source, sources.length === 1 ? fallback : void 0);
        if (!image || image.bytes.length > remaining) return;
        remaining -= image.bytes.length;
        let partName = host.newMediaPartName?.(image.type) ?? newPicturePartName(image.type), part = { bytes: image.bytes, contentType: image.type };
        return host.stageMedia?.(partName, part), pending.set(partName, part), {
          relId: "",
          partName,
          contentType: image.type,
          ...fitPicture(image.width, image.height, host.contentWidth())
        };
      });
    },
    props: {
      handleDOMEvents: {
        paste(view, event) {
          let generation = ++serial, data = event.clipboardData;
          if (!view.editable || !data || host.view() !== view) return false;
          let html = data.getData("text/html"), sources = wordClipboardPictures(html);
          if (!sources.length) return false;
          let text = data.getData("text/plain"), files = pictureFiles(data), file = sources.length === 1 && files.length === 1 ? files[0] : void 0;
          if (file && file.size <= clipboardPictureLimit && !/^data:/i.test(sources[0])) {
            event.preventDefault();
            let { doc, selection } = view.state;
            return readBytes(file).catch(() => {
            }).then((bytes) => {
              serial !== generation || view.isDestroyed || !view.editable || host.view() !== view || view.state.doc !== doc || !selection.eq(view.state.selection) || !view.hasFocus() || paste(view, html, text, bytes);
            }), true;
          }
          return sources.some((source) => /^data:image\//i.test(source)) ? (event.preventDefault(), paste(view, html, text), true) : false;
        }
      }
    }
  });
}

// src/docx/paste-options.ts
var PasteController = class {
  /** The payload the next paste transaction comes from, captured before ProseMirror reads it. */
  payload = null;
  /** How the next paste is applied; `source` for an ordinary paste. */
  option = "source";
  /** Set when pasting again: the first paste's destination style. */
  targetStyle = null;
}, pasteOptionsKey = new PluginKey("dvePasteOptions"), DISMISS = "dismiss", MERGE_MARKS = /* @__PURE__ */ new Set(["bold", "italic", "underline", "strike", "verticalAlign", "link"]);
function mergeFragment(fragment, style) {
  let nodes = [];
  return fragment.forEach((node) => {
    if (node.isText) {
      nodes.push(node.mark(node.marks.filter((mark) => MERGE_MARKS.has(mark.type.name))));
      return;
    }
    let content = mergeFragment(node.content, style);
    if (node.type.name !== "paragraph") {
      nodes.push(node.copy(content));
      return;
    }
    let attrs = node.type.create().attrs;
    nodes.push(
      node.type.create(
        { ...attrs, style, numId: node.attrs.numId, ilvl: node.attrs.ilvl },
        content,
        node.marks
      )
    );
  }), Fragment.from(nodes);
}
function mergeSlice(slice, style) {
  return new Slice(mergeFragment(slice.content, style), slice.openStart, slice.openEnd);
}
function endsOffer(tr) {
  return tr.getMeta(pasteOptionsKey) === DISMISS ? true : tr.getMeta("appendedTransaction") ? false : tr.steps.some((step) => step instanceof ReplaceStep);
}
function pasteOptionsPlugin(controller) {
  let pasteGeneration = 0;
  return new Plugin({
    key: pasteOptionsKey,
    controller,
    state: {
      init: () => null,
      apply(tr, value, oldState, newState) {
        if (tr.getMeta("uiEvent") === "paste" && tr.docChanged && controller.payload) {
          let range = {
            from: tr.mapping.map(oldState.selection.from, -1),
            to: newState.selection.to,
            payload: controller.payload,
            // A native text-only paste does not go through pastePayload. Mark the
            // available text choice instead of checking a disabled HTML command.
            option: controller.payload.html ? controller.option : "text",
            targetStyle: controller.targetStyle ?? String(oldState.selection.$from.parent.attrs.style ?? "")
          };
          return controller.payload = null, controller.option = "source", controller.targetStyle = null, range;
        }
        if (!value || endsOffer(tr)) return null;
        if (!tr.docChanged) return value;
        let from = tr.mapping.map(value.from, -1), to = tr.mapping.map(value.to, 1);
        return to > from ? { ...value, from, to } : null;
      }
    },
    props: {
      handleDOMEvents: {
        paste(view, event) {
          let generation = ++pasteGeneration, data = event.clipboardData;
          controller.payload = data ? { html: data.getData("text/html") || null, text: data.getData("text/plain") } : null;
          let payload = controller.payload;
          if (!view.editable || !payload || data?.files?.length) return false;
          let rtf = clipboardRtf(data, payload.html ?? "", payload.text);
          if (rtf) {
            event.preventDefault();
            let { doc, selection } = view.state;
            return controller.payload = null, rtf.then((content) => {
              generation !== pasteGeneration || view.isDestroyed || !view.hasFocus() || view.state.doc !== doc || !selection.eq(view.state.selection) || (content.html || content.text) && pastePayload(view, content, content.html ? "source" : "text");
            }), true;
          }
          return false;
        }
      },
      transformPasted(slice, view) {
        let { $from } = view.state.selection, result = slice;
        if (controller.option !== "source") {
          let style = controller.targetStyle ?? $from.parent.attrs.style;
          result = mergeSlice(result, String(style ?? ""));
        }
        return controller.targetStyle !== null && result.openStart > 0 && $from.parentOffset === 0 && result.content.firstChild?.type.name === "paragraph" && (result = new Slice(result.content, 0, result.openEnd)), result;
      }
    }
  });
}
var controllerOf = (view) => pasteOptionsKey.get(view.state)?.spec?.controller;
function pastePayload(view, payload, option, targetStyle = null) {
  if (!view.editable) return false;
  let controller = controllerOf(view);
  if (option === "text" ? !payload.text : !payload.html) return false;
  if (controller) {
    if (option !== "text" && payload.html && !payload.pictures) {
      let pictures = stageWordPictures(view, payload.html);
      pictures?.length && (payload = { ...payload, pictures });
    }
    controller.payload = payload, controller.option = option, controller.targetStyle = targetStyle;
  }
  view.focus();
  try {
    return option === "text" ? view.pasteText(payload.text) : view.pasteHTML(payload.html ?? "");
  } finally {
    controller && (controller.payload = null, controller.option = "source", controller.targetStyle = null);
  }
}
var pastedRange = (view) => pasteOptionsKey.getState(view.state) ?? null;
function applyPasteOption(view, option) {
  let range = pastedRange(view);
  if (!range || !view.editable || range.option === option || (option === "text" ? !range.payload.text : !range.payload.html)) return false;
  let { doc } = view.state, selection = TextSelection.between(doc.resolve(range.from), doc.resolve(range.to));
  return view.dispatch(closeHistory(view.state.tr.setSelection(selection))), pastePayload(view, range.payload, option, range.targetStyle);
}
function dismissPasteOptions(view) {
  return pastedRange(view) ? (view.dispatch(view.state.tr.setMeta(pasteOptionsKey, DISMISS)), true) : false;
}
var lines = (value) => {
  if (typeof value != "string") return [];
  try {
    let parsed2 = JSON.parse(value);
    return Array.isArray(parsed2) ? parsed2.map(String) : [];
  } catch {
    return [];
  }
};
function selectedTextBox(state) {
  let { selection } = state;
  if (!(selection instanceof NodeSelection) || selection.node.type !== schema.nodes.image)
    return null;
  let attrs = selection.node.attrs;
  if (!attrs.textBoxEditable) return null;
  let style = parsed(attrs.textBoxContent)?.wordArt, fill = wordArtRgb(style?.fill), outline = wordArtRgb(style?.outline), shadow = wordArtRgb(style?.shadow), gradient = normalizeWordArtGradient(style?.gradient);
  return {
    pos: selection.from,
    settings: {
      lines: lines(attrs.textBoxText),
      widthPx: Number(attrs.widthPx),
      heightPx: Number(attrs.heightPx),
      border: attrs.textBoxBorder !== false,
      ...fill ? {
        wordArt: {
          fill,
          ...gradient ? { gradient } : {},
          ...outline ? { outline } : {},
          ...shadow ? { shadow } : {},
          ...style?.warp ? { warp: style.warp } : {}
        }
      } : {}
    }
  };
}
var parsed = (value) => {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
};
function textBoxDrawingAttrs(nextLines, border, attrs = {}, wordArt) {
  let shape = parsed(attrs.shape), content = parsed(attrs.textBoxContent), drawing = simpleTextBoxDrawing(nextLines, border, {
    ...shape ? { shape } : {},
    ...content || wordArt ? { textBoxContent: { blocks: [], ...content, ...wordArt ? { wordArt } : {} } } : {},
    ...wordArt ? {} : { textBoxText: lines(attrs.textBoxText) },
    textBoxBorder: attrs.textBoxBorder !== false
  });
  return {
    shape: JSON.stringify(drawing.shape),
    textBoxContent: JSON.stringify(drawing.textBoxContent)
  };
}
var attrsFor = (settings, attrs) => ({
  unsupported: "Text box",
  textBoxText: JSON.stringify(settings.lines),
  ...textBoxDrawingAttrs(settings.lines, settings.border, attrs, settings.wordArt),
  textBoxEditable: true,
  textBoxBorder: settings.border,
  widthPx: settings.widthPx,
  heightPx: settings.heightPx
});
function insertTextBox(view, settings) {
  if (!view.editable) return false;
  let node = schema.nodes.image.create(attrsFor(settings));
  return view.dispatch(closeHistory(view.state.tr.replaceSelectionWith(node, false)).scrollIntoView()), true;
}
function updateTextBox(view, pos, settings) {
  let node = view.state.doc.nodeAt(pos);
  if (!view.editable || !node || node.type !== schema.nodes.image || !node.attrs.textBoxEditable)
    return false;
  let tr = view.state.tr.setNodeMarkup(pos, void 0, {
    ...node.attrs,
    ...attrsFor(settings, node.attrs)
  });
  return view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos)))), true;
}
var REFERENCE = /^\s*(REF|PAGEREF)\s+("[^"]+"|\S+)(.*)$/i;
function plainSwitches(rest) {
  return !/\\/.test(rest.replace(/\\h\b/gi, "").replace(/\\\*\s+\S+/g, ""));
}
function bookmarkTargets(doc) {
  let targets = /* @__PURE__ */ new Map();
  for (let { name, from, to } of bookmarkRanges(doc))
    name && !targets.has(name) && targets.set(name, {
      paragraph: doc.resolve(from).parent,
      text: doc.textBetween(from, to, " ", "")
    });
  return targets;
}
function captionLabel(paragraph) {
  let text = paragraph.textContent, number;
  return paragraph.forEach((child) => {
    seqLabelOf(child) !== void 0 && (number = child.text ?? "");
  }), number === void 0 ? void 0 : text.slice(0, text.indexOf(number) + number.length).trim();
}
function fieldNameMarker(paragraph, index) {
  let marker = (at) => {
    let child = paragraph.maybeChild(at);
    return child?.type.name === "fieldMarker" ? child : void 0;
  };
  if (marker(index - 1)?.attrs.kind !== "separate") return;
  let name;
  for (let at = index - 2; at >= 0; at--) {
    let child = marker(at);
    if (child?.attrs.kind === "begin") return name;
    if (child?.attrs.kind !== "code") return;
    /\S/.test(String(child.attrs.code ?? "")) && (name = child);
  }
}
function emptyFields(doc) {
  let found = [];
  return doc.descendants((node, pos) => {
    if (node.type.name !== "paragraph") return true;
    let open = [];
    return node.forEach((child, offset) => {
      if (child.type.name !== "fieldMarker") return;
      let top = open.at(-1), kind = child.attrs.kind;
      if (kind === "begin") open.push({ instr: "", paragraph: node, begin: child, from: offset });
      else if (kind === "code" && top && top.separate === void 0) {
        let code = String(child.attrs.code ?? "");
        top.instr += code, top.code ??= child, !top.name && /\S/.test(code) && (top.name = child);
      } else if (kind === "separate" && top) top.separate = offset + child.nodeSize;
      else if (kind === "end" && top) {
        open.pop();
        let { separate, ...field } = top;
        separate === offset && found.push({ ...field, instr: field.instr.trim(), at: pos + 1 + offset, to: offset + 1 });
      }
    }), false;
  }), found;
}
function emptyStyleRefResults(doc, source) {
  let results = [];
  for (let field of emptyFields(doc)) {
    let reference = parseStyleReference(field.instr);
    if (!reference || isFieldLocked(inlineNodeRun(field.begin))) continue;
    let at = source.index.get(String(field.paragraph.attrs.id)), paragraph = at === void 0 ? void 0 : source.paragraphs[at], own = paragraph && runsAt(paragraph, field.from, field.to), text = paragraph && bodyStyleRefResult(source, reference, paragraph, own), code = reference.charFormat ? field.name ?? field.code : field.code, run = code && inlineNodeRun(code);
    text && run && results.push({
      at: field.at,
      nodes: runToInlineNodes(fieldResultRun(run, field.instr, text), schema)
    });
  }
  return results;
}
function codeFormattedResult(result, code, text) {
  let codeRun = inlineNodeRun(code);
  return codeRun ? runToInlineNodes(withFieldCodeFormatting(result.run, codeRun, text), schema) : void 0;
}
function textMarks(node) {
  return node.isText ? node.marks : runToInlineNodes({ ...inlineNodeRun(node), text: " " }, schema)[0].marks;
}
function formattedAs(doc, result, nodes) {
  let marks = nodes[0] && textMarks(nodes[0]), same = marks !== void 0;
  for (let part of result.parts)
    doc.nodesBetween(part.from, part.to, (node) => {
      node.isInline && marks && !Mark.sameSet(textMarks(node), marks) && (same = false);
    });
  return same;
}
function fieldIdentity(run) {
  return run?.field ? JSON.stringify([
    run.field.instr,
    run.field.simple === true,
    run.fieldInstanceId ?? null,
    run.fieldFlags?.locked ?? null,
    run.fieldFlags?.dirty ?? null
  ]) : void 0;
}
var removed = (run) => run?.revision?.kind === "delete" || run?.revision?.kind === "moveFrom";
function resultRun(node) {
  let run = (node.isText ? schema.marks.field.isInSet(node.marks) !== void 0 : node.type.name === "hardBreak" && String(node.attrs.format ?? "").includes('"field"')) ? inlineNodeRun(node) : void 0;
  return run?.field ? run : void 0;
}
function fieldResults(doc) {
  let spans = [];
  return doc.descendants((node, pos) => {
    if (node.type.name !== "paragraph") return true;
    let open;
    return node.forEach((child, offset) => {
      let identity = fieldIdentity(resultRun(child)), at = pos + 1 + offset;
      identity === void 0 ? open = void 0 : open?.identity === identity ? open.to = at + child.nodeSize : spans.push(open = { from: at, to: at + child.nodeSize, identity });
    }), false;
  }), spans.flatMap(({ from, to }) => {
    let parts = [], text = "", first, shown, gone = false;
    doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isInline) return true;
      if (removed(inlineNodeRun(node))) gone = true;
      else {
        let last = parts.at(-1);
        last?.to === pos ? last.to = pos + node.nodeSize : parts.push({ from: pos, to: pos + node.nodeSize }), text += node.isText ? node.text : `
`, shown ??= node, node.isText && (first ??= node);
      }
      return false;
    });
    let run = shown && inlineNodeRun(first ?? shown);
    if (!run) return [];
    let marks = textMarks(first ?? shown), mark = schema.marks.field.isInSet(marks);
    return [{ from, to, text, mark, marks, parts, run, removed: gone }];
  });
}
function resultNodes(field, text) {
  return text.split(/(\n)/).flatMap(
    (piece) => piece === `
` ? runToInlineNodes({ ...field.run, text: piece }, schema) : piece ? [schema.text(piece, field.marks)] : []
  );
}
function runsAt(paragraph, start, end) {
  let offset = 0, from, to;
  return paragraph.runs.forEach((run, index) => {
    let next = offset + reviewSourceLength(run);
    from === void 0 && next > start && (from = index), offset < end && (to = index), offset = next;
  }), from === void 0 || to === void 0 ? void 0 : { from, to };
}
function refreshFieldResults(tr, pageOf, captionsOnly = false, model, options = {}) {
  let start = tr.steps.length, scope = {
    ...options,
    inScope: (from, to) => {
      if (!options.ranges) return true;
      let mapping = tr.mapping.slice(start);
      return options.ranges.some(
        (range) => from >= mapping.map(range.from, -1) && to <= mapping.map(range.to, 1)
      );
    }
  };
  for (let label of new Set(
    fieldResultRanges(tr.doc).filter((run) => scope.inScope(run.from, run.to)).map((run) => seqLabelOf(schema.text("x", [run.mark]))).filter((label2) => label2 !== void 0).map((label2) => label2.toLowerCase())
  ))
    renumberCaptions(tr, label);
  for (let pass = 0; pass < 3 && refreshPass(tr, pageOf, captionsOnly, model, scope); pass++) ;
  return tr;
}
var CLOCK_FIELD_NAMES = /* @__PURE__ */ new Set(["DATE", "TIME"]);
function refreshPass(tr, pageOf, captionsOnly, model, scope) {
  let targets = bookmarkTargets(tr.doc), current = model && !captionsOnly && tr.docChanged ? docToModel(tr.doc, model, tr.before) : model, source = current && !captionsOnly ? styleRefSource(current) : void 0, computed = current && !captionsOnly ? computedFields(current, {
    errors: true,
    explicitUpdate: true,
    ...scope.pages && { pages: scope.pages },
    ...scope.now && { now: scope.now },
    ...scope.numberPicture && { numberPicture: scope.numberPicture },
    ...scope.tableReferences && { tableReferences: scope.tableReferences },
    ...scope.fileName && { fileName: scope.fileName }
  }) : void 0, computes = (name) => COMPUTED_FIELD_NAMES.has(name.startsWith("=") ? "=" : name) || scope.now !== void 0 && CLOCK_FIELD_NAMES.has(name) || scope.pages !== void 0 && PAGE_FIELD_NAMES.has(name), changes = [];
  for (let run of fieldResults(tr.doc)) {
    if (!scope.inScope(run.from, run.to) || isFieldLocked(inlineNodeRun(schema.text("x", run.marks)))) continue;
    let styleRef = source && parseStyleReference(String(run.mark.attrs.instr ?? ""));
    if (styleRef) {
      let $from = tr.doc.resolve(run.from), at = source.index.get(String($from.parent.attrs.id)), paragraph = at === void 0 ? void 0 : source.paragraphs[at], field = paragraph && runsAt(paragraph, run.from - $from.start(), run.to - $from.start()), text2 = paragraph && bodyStyleRefResult(source, styleRef, paragraph, field), code = styleRef.charFormat ? fieldNameMarker($from.parent, $from.index()) : void 0, formatted = code && text2 ? codeFormattedResult(run, code, text2) : void 0;
      text2 !== void 0 && (text2 !== run.text || formatted && !formattedAs(tr.doc, run, formatted)) && changes.push({ run, text: text2, ...formatted ? { formatted } : {} });
      continue;
    }
    let instr = String(run.mark.attrs.instr ?? "");
    if (computed && computes(fieldName(instr))) {
      let $from = tr.doc.resolve(run.from), at = source?.index.get(String($from.parent.attrs.id)), paragraph = at === void 0 ? void 0 : source?.paragraphs[at], field = paragraph && runsAt(paragraph, run.from - $from.start(), run.to - $from.start()), result = paragraph && field && computed.result({ from: field.from, instr }, paragraph);
      if (result) {
        let formatted = result.bold ? runToInlineNodes({ ...run.run, text: result.text, bold: true }, schema) : void 0;
        (result.text !== run.text || formatted && !formattedAs(tr.doc, run, formatted)) && changes.push({ run, text: result.text, ...formatted ? { formatted } : {} });
      }
      continue;
    }
    let match = REFERENCE.exec(instr);
    if (!match || !plainSwitches(match[3] ?? "")) continue;
    let bookmark = targets.get((match[2] ?? "").replace(/^"|"$/g, "")), target = bookmark?.paragraph;
    if (!target || captionsOnly && captionLabel(target) === void 0) continue;
    let text;
    if (match[1].toUpperCase() === "PAGEREF") text = pageOf?.(String(target.attrs.id));
    else {
      let label = captionLabel(target), whole = bookmark.text.trim();
      text = label !== void 0 && run.text.trim().length <= label.length ? label : whole;
    }
    text && text !== run.text && changes.push({ run, text });
  }
  let edits = changes.map(({ run, text, formatted }) => ({
    at: run.from,
    apply: () => {
      let [first, ...rest] = run.parts;
      for (let part of rest.reverse()) tr.delete(part.from, part.to);
      text ? markGenerated(tr, formatted ?? []).replaceWith(
        first.from,
        first.to,
        formatted ?? resultNodes(run, text)
      ) : run.removed ? tr.delete(first.from, first.to) : (tr.replaceWith(first.from, first.to, schema.text("x", run.marks)), emptySimpleFieldResult(tr, first.from, first.from + 1) || tr.delete(first.from, first.from + 1));
    }
  }));
  if (source)
    for (let { at, nodes } of emptyStyleRefResults(tr.doc, source))
      scope.inScope(at, at) && edits.push({ at, apply: () => {
        markGenerated(tr, nodes).insert(at, nodes);
      } });
  for (let edit of edits.sort((a, b) => b.at - a.at)) edit.apply();
  return edits.length > 0;
}

// src/docx/caption-commands.ts
var CAPTION_LABELS = ["Figure", "Table", "Equation"], seqInstruction = (label) => ` SEQ ${label} \\* ARABIC `, SEQ = /^\s*SEQ\s+(\S+)/i;
function seqLabelOf(node) {
  if (!node.isText) return;
  let mark = node.marks.find((item) => item.type === schema.marks.field);
  return mark ? SEQ.exec(String(mark.attrs.instr ?? ""))?.[1] : void 0;
}
function renumberCaptions(tr, label) {
  let fields = [];
  tr.doc.descendants((node, pos) => {
    seqLabelOf(node)?.toLowerCase() === label.toLowerCase() && fields.push({ from: pos, to: pos + node.nodeSize, node });
  });
  for (let index = fields.length - 1; index >= 0; index--) {
    let { from, to, node } = fields[index];
    isFieldLocked(inlineNodeRun(node)) || node.text !== String(index + 1) && tr.replaceWith(from, to, schema.text(String(index + 1), node.marks));
  }
  return tr;
}
function insertCaption(view, options) {
  if (!view.editable) return false;
  let { $from } = view.state.selection, index = $from.index(0), at = 0;
  view.state.doc.forEach((node, offset, i) => {
    i === index && (at = options.position === "above" ? offset : offset + node.nodeSize);
  });
  let italic = options.style || formattingLimited(view.state) ? [] : [schema.marks.italic.create()], number = schema.text("1", [
    ...italic,
    schema.marks.field.create({ instr: seqInstruction(options.label), simple: true })
  ]), content = [
    schema.text(`${options.labelText} `, italic),
    number,
    ...options.text.trim() ? [schema.text(`: ${options.text.trim()}`, italic)] : []
  ], paragraph = schema.nodes.paragraph.create(
    options.style ? { style: options.style } : {},
    content
  ), tr = view.state.tr.insert(at, paragraph);
  return refreshFieldResults(tr, void 0, true), view.dispatch(closeHistory(tr).scrollIntoView()), true;
}
async function copyOrCut(view, op) {
  if (view.state.selection.empty || op === "cut" && !view.editable) return false;
  if (view.focus(), typeof document.execCommand == "function" && document.execCommand(op)) return true;
  if (typeof navigator > "u" || !navigator.clipboard) return false;
  let { doc, selection } = view.state, { dom, text } = view.serializeForClipboard(selection.content());
  try {
    if (navigator.clipboard.write && typeof ClipboardItem < "u")
      await navigator.clipboard.write([
        new ClipboardItem({
          "text/html": new Blob([dom.innerHTML], { type: "text/html" }),
          "text/plain": new Blob([text], { type: "text/plain" })
        })
      ]);
    else if (navigator.clipboard.writeText) await navigator.clipboard.writeText(text);
    else return !1;
  } catch {
    return false;
  }
  return op === "cut" && !view.isDestroyed && view.editable && view.state.doc.eq(doc) && view.state.selection.eq(selection) && view.dispatch(
    (deleteCollapsedOutlineBranches(view.state) ?? deleteFieldSelection(view.state) ?? view.state.tr.deleteSelection()).scrollIntoView().setMeta("uiEvent", "cut")
  ), true;
}
async function clipboardReadAllowed() {
  if (typeof navigator > "u" || !navigator.clipboard?.read && !navigator.clipboard?.readText)
    return false;
  try {
    return (await navigator.permissions?.query({ name: "clipboard-read" }))?.state !== "denied";
  } catch {
    return true;
  }
}
async function readClipboardItems(clipboard) {
  let read = clipboard.read.bind(clipboard);
  try {
    return await read({ unsanitized: ["text/html"] });
  } catch (error) {
    if (error instanceof TypeError) return read();
    throw error;
  }
}
async function readClipboardContents() {
  let clipboard = typeof navigator > "u" ? void 0 : navigator.clipboard;
  if (!clipboard) return null;
  if (!clipboard.read) return { html: null, text: await clipboard.readText() };
  let contents = { html: null, text: null };
  for (let item of await readClipboardItems(clipboard)) {
    contents.html === null && item.types.includes("text/html") && (contents.html = await (await item.getType("text/html")).text()), contents.text === null && item.types.includes("text/plain") && (contents.text = await (await item.getType("text/plain")).text());
    let type = item.types.find((key2) => key2 === "text/rtf" || key2 === "application/rtf");
    if (type && !contents.rtf)
      try {
        let rich = await readClipboardRtf(await (await item.getType(type)).text());
        rich?.html && (contents.rtf = rich);
      } catch {
      }
  }
  return contents.text === null && contents.rtf && (contents.text = contents.rtf.text), contents;
}
async function pasteClipboard(view, plainText = false) {
  if (!view.editable) return false;
  let { doc, selection } = view.state;
  try {
    let contents = await readClipboardContents();
    if (!contents || !view.editable || view.isDestroyed || view.state.doc !== doc || !selection.eq(view.state.selection)) return !1;
    if (!plainText && !contents.html && contents.rtf)
      return pastePayload(view, contents.rtf, "source");
    let payload = { html: contents.html, text: contents.text ?? "" };
    return !plainText && contents.html !== null ? contents.html ? pastePayload(view, payload, "source") : !0 : contents.text === null ? !1 : contents.text ? pastePayload(view, payload, "text") : !0;
  } catch {
    return false;
  }
}

export { CAPTION_LABELS, PasteController, applyBordersAndShading, applyCustomList, applyPasteOption, applyPictureBulletList, attachPictureDrop, clipboardReadAllowed, copyOrCut, dismissPasteOptions, exitListOnEmptyEnter, indentListItem, insertCaption, insertTextBox, listKindOf, outdentListItem, pasteClipboard, pasteOptionsPlugin, pastePayload, pastedRange, pictureClipboardPlugin, readBordersAndShading, readClipboardContents, readDropCap, refreshFieldResults, runListAction, selectedTextBox, selectionIsListKind, seqLabelOf, setBorders, setDropCap, setShading, stageWordPictures, textBoxDrawingAttrs, updateTextBox, wordPicturesPlugin };
