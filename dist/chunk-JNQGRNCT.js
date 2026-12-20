import { createCanvasMeasurer } from './chunk-SJPO6FLV.js';
import { appendInlineNode } from './chunk-FU4VYB3J.js';
import { slotsOf, gridOf } from './chunk-KDY46UHK.js';
import { onFontSetChange } from './chunk-XGNGEFUC.js';
import { effectiveTextScalePercent, reviewParagraphFormatting, resolveThemeColorReference, reviewRunFormatting, resolveRunFormatting, isValidLanguageTag, resolveTableStyleFormatting } from 'ooxml-core/docx';
import { PluginKey, Plugin } from 'prosemirror-state';
import { paragraphFromAttrs, resolveThemeFontReference, ligatureStyle, textEffectStyle, smallCapsRuns, wordHighlightColors, smallCapsSizePt } from 'ooxml-core/docx/ui';
import { ptToPx, runFontSizePt, tokenizeRun, cssFontStack } from 'ooxml-core/docx/layout';
import { segmentByScript } from 'ooxml-core/text';
import { DecorationSet, Decoration } from 'prosemirror-view';
import { Mapping, StepMap } from 'prosemirror-transform';

var grids = /* @__PURE__ */ new WeakMap();
function tableGeometry(table) {
  let cached = grids.get(table);
  if (cached) return cached;
  let slots = slotsOf(table), columns = gridOf(table)?.length ?? Math.max(
    1,
    ...slots.map((row) => {
      let last = row.at(-1);
      return last ? last.col + last.span : 0;
    })
  ), starts = slots.map(
    (row) => row.filter((slot) => slot.offset === 0).map((slot) => slot.col)
  ), geometry = { columns, starts };
  return grids.set(table, geometry), geometry;
}
function cellFormatting(table, model) {
  let prior = table.attrs.tablePropertiesKnown ? void 0 : model.blocks.find((block) => block.type === "table" && block.id === table.attrs.id), styleId = table.attrs.tableStyleId ?? (prior?.type === "table" ? prior.style : void 0);
  if (!styleId || !model.tableStyles) return;
  let look = table.attrs.tableLook ?? (prior?.type === "table" ? prior.look : void 0), { columns, starts } = tableGeometry(table);
  return (row, cell) => resolveTableStyleFormatting(
    styleId,
    model.tableStyles,
    look,
    row,
    table.childCount,
    starts[row]?.[cell] ?? 0,
    columns
  );
}
function tableStyleAt(doc, pos, model) {
  if (!model?.tableStyles) return;
  let $pos = doc.resolve(pos);
  for (let depth = $pos.depth - 2; depth > 0; depth--) {
    let table = $pos.node(depth);
    if (table.type.name === "table")
      return cellFormatting(table, model)?.($pos.index(depth), $pos.index(depth + 1));
  }
}
function visitStyledParagraphs(doc, model, visit, from = 0, to = doc.childCount) {
  let walk = (node, pos2, tableStyle) => {
    if (node.type.name === "paragraph") {
      visit(node, pos2, tableStyle);
      return;
    }
    if (node.type.name !== "table" || !model.tableStyles) {
      node.forEach((child, offset) => walk(child, pos2 + 1 + offset, tableStyle));
      return;
    }
    let resolve = cellFormatting(node, model);
    node.forEach((row, rowOffset, rowIndex) => {
      row.forEach((cell, cellOffset, cellIndex) => {
        let formatting = resolve?.(rowIndex, cellIndex), start = pos2 + rowOffset + cellOffset + 3;
        cell.forEach((child, offset) => walk(child, start + offset, formatting));
      });
    });
  }, pos = 0;
  for (let index = 0; index < to; index++) {
    let node = doc.child(index);
    index >= from && walk(node, pos), pos += node.nodeSize;
  }
}
var smallCapsPieceCss = (sizePt) => `text-transform:uppercase;font-size:${sizePt === void 0 ? "0.8em" : `${smallCapsSizePt(sizePt)}pt`} !important`;
function smallCapsNodes(text, sizePt) {
  return smallCapsRuns(text, 0).map((part) => {
    let piece = text.slice(part.from, part.to);
    if (!part.small) return document.createTextNode(piece);
    let small = document.createElement("span");
    return small.className = "dve-small-caps", small.style.cssText = smallCapsPieceCss(sizePt), small.textContent = piece, small;
  });
}
function appendSmallCaps(el, text, sizePt) {
  el.append(...smallCapsNodes(text, sizePt));
}
function applySmallCaps(root, sizePt) {
  let walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), texts = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) texts.push(node);
  for (let text of texts)
    text.data && !(text.parentElement?.classList.contains("dve-small-caps") ?? false) && text.replaceWith(...smallCapsNodes(text.data, sizePt));
}
var graphemes = new Intl.Segmenter(void 0, { granularity: "grapheme" });
function scaledSegments(text, formatting, family, measurer) {
  let factor = effectiveTextScalePercent(formatting.textScalePercent) / 100;
  if (factor === 1) return [];
  let size = formatting.fontSize ?? 11, spacing = (formatting.characterSpacingTwips ?? 0) / 15, font = {
    family: family ?? "Calibri",
    sizePx: ptToPx(
      runFontSizePt(
        size,
        formatting.verticalAlign === "superscript" || formatting.verticalAlign === "subscript"
      )
    ),
    ...formatting.bold ? { bold: true } : {},
    ...formatting.italic ? { italic: true } : {},
    ...formatting.smallCaps ? { smallCaps: true } : {},
    ...formatting.ligatures ? { ligatures: formatting.ligatures } : {},
    ...formatting.kerningHalfPoints === void 0 ? {} : {
      kerning: formatting.kerningHalfPoints > 0 && size >= formatting.kerningHalfPoints / 2 ? "normal" : "none"
    }
  };
  return tokenizeRun(text, 0).flatMap((token) => {
    if (token.kind !== "word" && token.kind !== "space") return [];
    let shapedText = formatting.caps ? token.text.toUpperCase() : token.text, glyphWidth = measurer.widthOf(shapedText, font), count = [...graphemes.segment(shapedText)].length, nativeSpacing = spacing / factor, nativeWidth = Math.max(0, glyphWidth + count * nativeSpacing), advance = Math.max(0, glyphWidth * factor + count * spacing);
    return token.kind === "space" ? [
      {
        from: token.sourceStart,
        to: token.sourceStart + token.text.length,
        css: `display:inline;white-space:pre-wrap;font-family:${cssFontStack(font.family)};font-size:${font.sizePx}px;letter-spacing:${advance - glyphWidth}px`
      }
    ] : [
      {
        from: token.sourceStart,
        to: token.sourceStart + token.text.length,
        css: `display:inline-block;white-space:pre;font-family:${cssFontStack(font.family)};font-size:${font.sizePx}px;transform:scaleX(${factor});transform-origin:left center;letter-spacing:${nativeSpacing}px;margin-right:${advance - nativeWidth}px`
      }
    ];
  });
}
function scaleMeasurer() {
  return createCanvasMeasurer({ drawnWidths: true });
}
function scaledParagraphBreaks(paragraph, start) {
  let text = "";
  paragraph.forEach((child) => {
    text += child.isText ? child.text : "	";
  });
  let decorations = [
    Decoration.node(start - 1, start + paragraph.content.size + 1, {
      style: "white-space:pre"
    })
  ];
  for (let token of tokenizeRun(text, 0))
    token.kind !== "word" || token.sourceStart === 0 || decorations.push(
      Decoration.widget(
        start + token.sourceStart,
        (view) => {
          let breakPoint = view.dom.ownerDocument.createElement("wbr");
          return breakPoint.setAttribute("aria-hidden", "true"), breakPoint;
        },
        { side: -1, key: `scaled-break:${start + token.sourceStart}`, ignoreSelection: true }
      )
    );
  return decorations;
}
function displayParagraph(node, mode) {
  return reviewParagraphFormatting(paragraphFromAttrs(node.attrs, String(node.attrs.id), []), mode);
}
var ORIGINAL_PARAGRAPH_RESET = "margin:0;margin-inline-start:0;margin-inline-end:0;text-indent:0;line-height:1.2;direction:ltr;border:none;background-color:transparent;float:none";
function reviewRunCss(format) {
  let css = [];
  return format.highlight && format.highlight !== "none" ? css.push(`background-color:${wordHighlightColors[format.highlight]}`) : format.shadingFill && /^#[0-9a-f]{6}$/i.test(format.shadingFill) && css.push(`background-color:${format.shadingFill}`), format.doubleStrike || format.underlineStyle === "double" ? css.push("text-decoration-style:double") : format.underlineStyle && /dot/i.test(format.underlineStyle) ? css.push("text-decoration-style:dotted") : format.underlineStyle && /dash/i.test(format.underlineStyle) ? css.push("text-decoration-style:dashed") : format.underlineStyle && /wav/i.test(format.underlineStyle) && css.push("text-decoration-style:wavy"), format.underlineColor && /^#[0-9a-f]{6}$/i.test(format.underlineColor) && css.push(`text-decoration-color:${format.underlineColor}`), css.join(";");
}

// src/docx/decoration-cache.ts
var DecorationCache = class {
  doc;
  inputs = [];
  value;
  get(doc, inputs) {
    return doc === this.doc && this.sameInputs(inputs) ? this.value : void 0;
  }
  /** The last set and its document when it was built from the same inputs, to update in place. */
  previous(inputs) {
    return this.doc && this.value && this.sameInputs(inputs) ? { doc: this.doc, value: this.value } : void 0;
  }
  sameInputs(inputs) {
    return inputs.length === this.inputs.length && inputs.every((input, index) => input === this.inputs[index]);
  }
  set(doc, inputs, value) {
    return this.doc = doc, this.inputs = inputs, this.value = value, value;
  }
  clear() {
    this.doc = void 0, this.value = void 0, this.inputs = [];
  }
}, AttributeCache = class {
  entries = /* @__PURE__ */ new WeakMap();
  resolve(attributes, inputs, create) {
    let cached = this.entries.get(attributes);
    if (cached && inputs.length === cached.inputs.length && inputs.every((input, index) => input === cached.inputs[index]))
      return cached.value;
    let value = create();
    return this.entries.set(attributes, { inputs, value }), value;
  }
};
var ParagraphDecorationBuilder = class {
  descriptors = [];
  inline(from, to, attrs, spec) {
    return this.descriptors.push({ from, to, attrs, spec, kind: "inline" }), Decoration.inline(from, to, attrs, spec);
  }
  node(from, to, attrs, spec) {
    return this.descriptors.push({ from, to, attrs, spec, kind: "node" }), Decoration.node(from, to, attrs, spec);
  }
}, ParagraphDecorationCache = class {
  entries = /* @__PURE__ */ new WeakMap();
  get(node, inputs) {
    let cached = this.entries.get(node);
    return cached && inputs.length === cached.inputs.length && inputs.every((input, index) => input === cached.inputs[index]) ? cached : void 0;
  }
  set(node, inputs, builder, hasScale) {
    let entry = { inputs, descriptors: builder.descriptors, hasScale };
    return this.entries.set(node, entry), entry;
  }
  place(value, start) {
    return value.descriptors.map(
      (entry) => Decoration[entry.kind](start + entry.from - 1, start + entry.to - 1, entry.attrs, entry.spec)
    );
  }
};
function textblockEdit(before, after) {
  if (before === after || before.type !== after.type || before.attrs !== after.attrs) return null;
  let start = before.content.findDiffStart(after.content), end = before.content.findDiffEnd(after.content);
  if (start === null || !end) return null;
  let endA = end.a, endB = end.b, overlap = start - Math.min(endA, endB);
  overlap > 0 && (endA += overlap, endB += overlap);
  let $a = before.resolve(start), $b = after.resolve(start), block = $a.parent, next = $b.parent;
  return !block.isTextblock || $a.depth !== $b.depth || $a.start() !== $b.start() || endA > $a.end() || endB > $b.end() || !block.sameMarkup(next) ? null : {
    pos: $a.before(),
    before: block,
    after: next,
    map: new Mapping([new StepMap([start, endA - start, endB - start])])
  };
}
function blockAt(doc, pos) {
  let offset = 0;
  for (let index = 0; index < doc.childCount; index++) {
    let end = offset + doc.child(index).nodeSize;
    if (pos < end) return { index, offset };
    offset = end;
  }
  return { index: doc.childCount, offset };
}
function blockRangeEdit(before, after, maxBlocks = 1 / 0) {
  if (before === after || before.type !== after.type || before.attrs !== after.attrs) return null;
  let start = before.content.findDiffStart(after.content), end = before.content.findDiffEnd(after.content);
  if (start === null || !end) return null;
  let overlap = start - Math.min(end.a, end.b), endA = end.a + Math.max(0, overlap), endB = end.b + Math.max(0, overlap), first = blockAt(before, start), last = (doc, pos) => {
    let { index, offset } = blockAt(doc, pos);
    return offset === pos ? { index, end: pos } : { index: index + 1, end: offset + doc.child(index).nodeSize };
  }, lastBefore = last(before, endA), lastAfter = last(after, endB);
  if (lastBefore.index < first.index || lastAfter.index < first.index || lastBefore.index - first.index > maxBlocks || lastAfter.index - first.index > maxBlocks || before.content.size - lastBefore.end !== after.content.size - lastAfter.end)
    return null;
  let from = first.offset;
  return {
    from,
    toBefore: lastBefore.end,
    toAfter: lastAfter.end,
    fromIndex: first.index,
    toIndexBefore: lastBefore.index,
    toIndexAfter: lastAfter.index,
    map: new Mapping([new StepMap([from, lastBefore.end - from, lastAfter.end - from])])
  };
}
function incrementalBlockLimit(doc) {
  return Math.max(32, doc.childCount >> 2);
}
var SetConstructor = DecorationSet, setInternals = (set) => set, decorationInternals = (decoration) => decoration, probe = setInternals(DecorationSet.empty), supported = Array.isArray(probe.local) && Array.isArray(probe.children), byPos = (a, b) => a.from - b.from || a.to - b.to;
function fitsTopLevel(decoration, start, end) {
  let { inline, widget } = decorationInternals(decoration);
  return widget ? true : inline ? decoration.from < decoration.to : decoration.from === start && decoration.to === end;
}
function createDecorationSet(doc, decorations) {
  if (!supported) return DecorationSet.create(doc, decorations);
  let sorted = decorations.slice().sort(byPos), local = [], children = [], next = 0, valid = true;
  for (doc.forEach((child, start) => {
    let end = start + child.nodeSize, inside;
    for (; next < sorted.length && sorted[next].from < end; next++) {
      let decoration = sorted[next];
      if (decoration.from > start && decoration.to < end && !child.isLeaf) {
        (inside ??= []).push(
          decorationInternals(decoration).copy(
            decoration.from - start - 1,
            decoration.to - start - 1
          )
        );
        continue;
      }
      fitsTopLevel(decoration, start, end) || (valid = false), local.push(decoration);
    }
    if (!inside) return;
    let subtree = DecorationSet.create(child, inside);
    subtree !== DecorationSet.empty && children.push(start, end, subtree);
  }); next < sorted.length; next++) {
    let decoration = sorted[next];
    fitsTopLevel(decoration, doc.content.size, doc.content.size) || (valid = false), local.push(decoration);
  }
  return valid ? local.length || children.length ? new SetConstructor(local, children) : DecorationSet.empty : DecorationSet.create(doc, decorations);
}
function removeDecorations(set, stale) {
  if (!stale.length) return set;
  if (!supported) return set.remove([...stale]);
  let { local = [], children = [] } = setInternals(set), types = /* @__PURE__ */ new Map();
  for (let decoration of stale) {
    let type = decoration.type, same = types.get(type);
    same ? same.push(decoration) : types.set(type, [decoration]);
  }
  let removed = /* @__PURE__ */ new Set(), kept = local.filter((decoration) => {
    let match = types.get(decoration.type)?.find((gone) => gone.from === decoration.from && gone.to === decoration.to);
    return match && removed.add(match), !match;
  }), rest = stale.filter((decoration) => !removed.has(decoration)), trimmed = kept.length === local.length ? set : kept.length || children.length ? new SetConstructor(kept, children) : DecorationSet.empty;
  return rest.length ? trimmed.remove(rest) : trimmed;
}
function withChildLookup(set) {
  if (!supported || set === DecorationSet.empty) return set;
  let { local = [], children = [] } = setInternals(set);
  if (local.some((decoration) => decorationInternals(decoration).inline)) return set;
  let below = children.length ? new SetConstructor([], children) : DecorationSet.empty, lookup = Object.create(set);
  return lookup.forChild = (offset, node) => below.forChild(offset, node), lookup;
}

// src/docx/decoration-ranges.ts
function decorationsWithin(set, from, to) {
  return set.find(from, to).filter((decoration) => decoration.from >= from && decoration.to <= to);
}
function themeFontOf(formatting, theme) {
  return theme ? resolveThemeFontReference(theme, formatting.fontTheme?.ascii, "ascii") : void 0;
}
var safeColor = (value) => value && /^#[0-9a-f]{6}$/i.test(value) ? value : void 0;
function runFormattingCss(formatting, theme, direct = {}, fontFallbacks) {
  let css = [], script = formatting.verticalAlign === "superscript" || formatting.verticalAlign === "subscript";
  formatting.ligatures && css.push(ligatureStyle(formatting.ligatures)), formatting.bold ? css.push("font-weight:700") : direct.bold && css.push("font-weight:400"), formatting.italic ? css.push("font-style:italic") : direct.italic && css.push("font-style:normal");
  let lines = [
    formatting.underline ? "underline" : "",
    formatting.strike || formatting.doubleStrike ? "line-through" : ""
  ].filter(Boolean);
  lines.length && css.push(`text-decoration-line:${lines.join(" ")}`), formatting.underline && formatting.underlineStyle === "dotted" && direct.underline === void 0 && direct.underlineStyle === void 0 && !formatting.strike && !formatting.doubleStrike ? css.push("text-decoration-style:dotted") : formatting.doubleStrike && !formatting.strike && !formatting.underline && css.push("text-decoration-style:double"), formatting.caps ? css.push("text-transform:uppercase") : direct.caps && css.push("text-transform:none"), formatting.smallCaps ? css.push("font-variant-caps:small-caps") : direct.smallCaps && css.push("font-variant-caps:normal");
  let effect = textEffectStyle(formatting);
  effect ? css.push(effect) : (direct.outline === false || direct.shadow === false || direct.emboss === false || direct.imprint === false) && css.push("text-shadow:none;-webkit-text-stroke:0;-webkit-text-fill-color:currentColor"), Number.isFinite(formatting.fontSize) && formatting.fontSize && css.push(`font-size:${runFontSizePt(formatting.fontSize, script)}pt`), formatting.verticalAlign && direct.verticalAlign === void 0 && css.push(
    `vertical-align:${formatting.verticalAlign === "baseline" ? "baseline" : formatting.verticalAlign === "superscript" ? "super" : "sub"}`
  );
  let family = themeFontOf(formatting, theme) ?? formatting.fontFamily;
  family && css.push(`font-family:${cssFontStack(family, fontFallbacks?.get(family.toLowerCase()))}`);
  let color = (formatting.colorTheme && theme ? safeColor(resolveThemeColorReference(formatting.colorTheme, theme)) : void 0) ?? safeColor(formatting.color);
  if (color && css.push(`color:${color}`), theme) {
    let underline = formatting.underline && formatting.underlineColorTheme && safeColor(resolveThemeColorReference(formatting.underlineColorTheme, theme));
    underline && css.push(`text-decoration-color:${underline}`);
  }
  let shading = (theme && formatting.shadingThemeFill ? safeColor(resolveThemeColorReference(formatting.shadingThemeFill, theme)) : void 0) ?? (direct.shadingFill === void 0 && direct.shadingThemeFill === void 0 && direct.highlight === void 0 ? safeColor(formatting.shadingFill) : void 0);
  if (shading && css.push(`background-color:${shading}`), formatting.characterSpacingTwips !== void 0 && css.push(`letter-spacing:${formatting.characterSpacingTwips / 20}pt`), formatting.positionHalfPoints !== void 0 && direct.positionHalfPoints === void 0 && (script && direct.verticalAlign === void 0 ? css.push("position:relative", `top:${-formatting.positionHalfPoints / 2}pt`) : css.push(`vertical-align:${formatting.positionHalfPoints / 2}pt`)), formatting.kerningHalfPoints !== void 0) {
    let threshold = formatting.kerningHalfPoints / 2;
    css.push(
      `font-kerning:${threshold > 0 && (formatting.fontSize ?? 11) >= threshold ? "normal" : "none"}`
    );
  }
  return css.join(";");
}

// src/docx/run-styles.ts
function runOf(node) {
  let runs = [];
  return appendInlineNode(runs, node), runs[0];
}
function sizedText(text, resolved) {
  let complexSize = resolved.fontSizeComplexScript;
  if (complexSize === void 0 || complexSize === resolved.fontSize)
    return [{ text, startIndex: 0, formatting: resolved }];
  let complex = { ...resolved, fontSize: complexSize }, pieces = [];
  for (let { text: part, startIndex, script } of segmentByScript(text)) {
    let formatting = script === "complexScript" ? complex : resolved, previous = pieces.at(-1);
    previous?.formatting === formatting ? previous.text += part : pieces.push({ text: part, startIndex, formatting });
  }
  return pieces;
}
var runStylesKey = new PluginKey("dve-run-styles");
function styleModelOf(state) {
  return runStylesKey.get(state)?.spec?.getModel?.();
}
function runStylesPlugin(getModel, getMode = () => "all") {
  let measurer = scaleMeasurer(), cache = new DecorationCache(), paragraphs = new ParagraphDecorationCache();
  return new Plugin({
    key: runStylesKey,
    getModel,
    view(view) {
      let fonts = view.dom.ownerDocument.fonts;
      return { destroy: onFontSetChange(fonts, () => {
        measurer = scaleMeasurer(), cache.clear(), view.dispatch(view.state.tr.setMeta("addToHistory", false).setMeta(runStylesKey, "fonts"));
      }) };
    },
    props: {
      decorations(state) {
        let model = getModel(), mode = getMode(), inputs = [
          model.characterStyles,
          model.paragraphStyles,
          model.theme,
          model.fontFallbacks,
          model.tableStyles,
          model.overrideTableStyleFontSizeAndJustification,
          model.latentStyles,
          model.usesImplicitNormalStyle,
          mode
        ], cached = cache.get(state.doc, inputs);
        if (cached) return cached;
        let visitParagraph = (decorations2, paragraph, position, tableStyleRun) => {
          let inputs2 = [
            model.characterStyles,
            model.paragraphStyles,
            model.theme,
            model.fontFallbacks,
            model.overrideTableStyleFontSizeAndJustification,
            mode,
            measurer,
            JSON.stringify(tableStyleRun)
          ], cached2 = paragraphs.get(paragraph, inputs2);
          if (cached2) {
            decorations2.push(...paragraphs.place(cached2, position)), cached2.hasScale && decorations2.push(...scaledParagraphBreaks(paragraph, position));
            return;
          }
          let start = 1, localDecorations = [], builder = new ParagraphDecorationBuilder(), paragraphStyleId = displayParagraph(paragraph, mode).value.style, hasScale = false;
          paragraph.forEach((child, offset) => {
            if (!child.isInline || child.type.name === "equation") return;
            let current = runOf(child);
            if (!current) return;
            let projected = reviewRunFormatting(current, mode), run = projected.value, resolved = resolveRunFormatting(run, {
              runCatalog: model.characterStyles,
              paragraphCatalog: model.paragraphStyles,
              paragraphStyleId,
              ...tableStyleRun ? { tableStyleRun } : {},
              overrideTableStyleFontSizeAndJustification: model.overrideTableStyleFontSizeAndJustification
            }), originalAttrs = mode === "original" ? {
              ...run.language && isValidLanguageTag(run.language) ? { lang: run.language } : {},
              ...run.rtl !== void 0 ? { dir: run.rtl ? "rtl" : "ltr" } : {},
              ...projected.error ? { "data-review-format-error": projected.error } : {}
            } : {}, hidden = resolved.vanish === true;
            if (!child.isText) {
              localDecorations.push(
                builder.node(start + offset, start + offset + child.nodeSize, {
                  style: `${runFormattingCss(resolved, model.theme, void 0, model.fontFallbacks)};${reviewRunCss(resolved)}`,
                  ...run.language && isValidLanguageTag(run.language) ? { lang: run.language } : {},
                  ...run.rtl !== void 0 ? { dir: run.rtl ? "rtl" : "ltr" } : {},
                  ...projected.error ? { "data-review-format-error": projected.error } : {},
                  ...hidden ? { class: "dve-hidden-text" } : {}
                })
              );
              return;
            }
            for (let { text, startIndex, formatting } of sizedText(child.text ?? "", resolved)) {
              let script = formatting.verticalAlign === "superscript" || formatting.verticalAlign === "subscript", style = mode === "original" ? `${runFormattingCss(formatting, model.theme, void 0, model.fontFallbacks)};${reviewRunCss(formatting)}` : runFormattingCss(formatting, model.theme, run, model.fontFallbacks), from = start + offset + startIndex, segments = scaledSegments(
                text,
                formatting,
                themeFontOf(formatting, model.theme) ?? formatting.fontFamily,
                measurer
              );
              if (segments.length) {
                hasScale = true;
                for (let segment of segments)
                  localDecorations.push(
                    builder.inline(
                      from + segment.from,
                      from + segment.to,
                      {
                        style: `${style};${segment.css}`,
                        ...originalAttrs,
                        class: `dve-scaled-text${hidden ? " dve-hidden-text" : ""}`
                      },
                      { segment: startIndex + segment.from }
                    )
                  );
              } else (style || hidden) && localDecorations.push(
                builder.inline(from, from + text.length, {
                  ...originalAttrs,
                  ...style ? { style } : {},
                  ...hidden ? { class: "dve-hidden-text" } : {}
                })
              );
              if (formatting.smallCaps && !formatting.caps)
                for (let part of smallCapsRuns(text, 0))
                  part.small && localDecorations.push(
                    builder.inline(from + part.from, from + part.to, {
                      class: "dve-small-caps",
                      style: smallCapsPieceCss(
                        formatting.fontSize === void 0 ? void 0 : runFontSizePt(formatting.fontSize, script)
                      )
                    })
                  );
            }
          }), hasScale && decorations2.push(...scaledParagraphBreaks(paragraph, position));
          let value = paragraphs.set(paragraph, inputs2, builder, hasScale);
          decorations2.push(...paragraphs.place(value, position));
        }, previous = cache.previous(inputs), edit = previous && textblockEdit(previous.doc, state.doc);
        if (edit && edit.after.type.name === "paragraph") {
          let fresh = [];
          visitParagraph(
            fresh,
            edit.after,
            edit.pos + 1,
            tableStyleAt(state.doc, edit.pos + 1, model)?.run
          );
          let stale = decorationsWithin(
            previous.value,
            edit.pos,
            edit.pos + edit.before.nodeSize
          );
          return cache.set(
            state.doc,
            inputs,
            previous.value.remove(stale).map(edit.map, state.doc).add(state.doc, fresh)
          );
        }
        let range = previous && blockRangeEdit(previous.doc, state.doc, incrementalBlockLimit(state.doc));
        if (range) {
          let fresh = [];
          visitStyledParagraphs(
            state.doc,
            model,
            (node, pos, tableStyle) => visitParagraph(fresh, node, pos + 1, tableStyle?.run),
            range.fromIndex,
            range.toIndexAfter
          );
          let stale = decorationsWithin(previous.value, range.from, range.toBefore);
          return cache.set(
            state.doc,
            inputs,
            previous.value.remove(stale).map(range.map, state.doc).add(state.doc, fresh)
          );
        }
        let decorations = [];
        return visitStyledParagraphs(
          state.doc,
          model,
          (node, pos, tableStyle) => visitParagraph(decorations, node, pos + 1, tableStyle?.run)
        ), cache.set(state.doc, inputs, createDecorationSet(state.doc, decorations));
      }
    }
  });
}

export { AttributeCache, DecorationCache, ORIGINAL_PARAGRAPH_RESET, appendSmallCaps, applySmallCaps, blockRangeEdit, createDecorationSet, decorationsWithin, displayParagraph, incrementalBlockLimit, removeDecorations, runFormattingCss, runOf, runStylesPlugin, scaleMeasurer, scaledSegments, styleModelOf, tableStyleAt, textblockEdit, themeFontOf, visitStyledParagraphs, withChildLookup };
