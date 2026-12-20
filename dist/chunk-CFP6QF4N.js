import { getBevelLightingFilterMarkup, getCameraTransform } from './chunk-XVNMXENO.js';
import { scaleMeasurer, scaledSegments, themeFontOf, applySmallCaps, runFormattingCss } from './chunk-JNQGRNCT.js';
import { runToInlineNodes } from './chunk-FU4VYB3J.js';
import { schema, paragraphStyle } from './chunk-QGWYIPRI.js';
import { onFontSetChange } from './chunk-XGNGEFUC.js';
import { pictureNeedsSvg, pictureSvg } from './chunk-A4IPOXYP.js';
import { picturePaint } from './chunk-ETPATENI.js';
import { DOMSerializer, Fragment } from 'prosemirror-model';
import { shapePaint, runFontSizePt, floatTopOnPage } from 'ooxml-core/docx/layout';
import { imageContentType, wordArtCssShadow, WARP_PATH_GENERATORS, renderWordArtSvg, WORD_ART_SIZE_PT } from 'ooxml-core/drawingml';
import { docxPartOfHref, PICTURE_FRAME_ID, EMU_PER_PIXEL, pictureFrameSvg, reviewParagraphFormatting, resolveParagraphFormatting, isRunHiddenForReview, reviewRunFormatting, resolveRunFormatting, effectiveTextScalePercent } from 'ooxml-core/docx';
import { pictureFloatStyle, paragraphAttrs } from 'ooxml-core/docx/ui';
import { Plugin } from 'prosemirror-state';

// src/docx/preview-scale-fonts.ts
var registries = /* @__PURE__ */ new WeakMap();
function refreshPreviewScaleWithFonts(element, text, formatting, family) {
  let fonts = element.ownerDocument.fonts;
  if (!fonts?.addEventListener) return;
  let entries = registries.get(fonts);
  if (!entries) {
    entries = /* @__PURE__ */ new Set(), registries.set(fonts, entries);
    let registry = entries, refresh = () => {
      let measurer = scaleMeasurer();
      for (let entry of registry) {
        let target = entry.element.deref();
        if (!target?.isConnected) {
          registry.delete(entry);
          continue;
        }
        let segment = scaledSegments(entry.text, entry.formatting, entry.family, measurer)[0];
        segment && (target.style.cssText = segment.css);
      }
    };
    onFontSetChange(fonts, refresh), fonts.ready?.then(refresh);
  }
  entries.add({ element: new WeakRef(element), text, formatting, family });
}

// src/docx/preview-run-styles.ts
function stylePreviewRuns(element, block, model, serializer, mode = "all") {
  let measurer = scaleMeasurer(), paragraphs = block.type === "paragraph" ? [block] : block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)), elements = block.type === "paragraph" ? [element] : [...element.querySelectorAll("p")];
  paragraphs.forEach((current, index) => {
    let target = elements[index];
    if (!target) return;
    let projected = reviewParagraphFormatting(current, mode), paragraph = projected.value, effective = model.paragraphStyles ? resolveParagraphFormatting(paragraph, model.paragraphStyles) : paragraph;
    target.style.cssText = paragraphStyle({ ...paragraph, ...effective }), projected.error && (target.dataset.reviewFormatError = projected.error), target.replaceChildren();
    for (let currentRun of paragraph.runs) {
      if (isRunHiddenForReview(currentRun, mode)) continue;
      let projectedRun = reviewRunFormatting(currentRun, mode), run = projectedRun.value, resolved = resolveRunFormatting(run, {
        runCatalog: model.characterStyles,
        paragraphCatalog: model.paragraphStyles,
        paragraphStyleId: paragraph.style
      }), contents = serializer.serializeFragment(Fragment.fromArray(runToInlineNodes(run)));
      if (run.text && effectiveTextScalePercent(resolved.textScalePercent) !== 100) {
        let walker = document.createTreeWalker(contents, NodeFilter.SHOW_TEXT), texts = [], text;
        for (; text = walker.nextNode(); ) texts.push(text);
        for (let text2 of texts) {
          let segments = scaledSegments(
            text2.data,
            resolved,
            themeFontOf(resolved, model.theme) ?? resolved.fontFamily,
            measurer
          );
          if (!segments.length) continue;
          let fragment = document.createDocumentFragment(), from = 0;
          for (let segment of segments) {
            fragment.append(text2.data.slice(from, segment.from));
            let span2 = document.createElement("span");
            span2.className = "dve-scaled-text", span2.style.cssText = segment.css, span2.textContent = text2.data.slice(segment.from, segment.to), refreshPreviewScaleWithFonts(
              span2,
              span2.textContent,
              resolved,
              themeFontOf(resolved, model.theme) ?? resolved.fontFamily
            ), fragment.append(span2), from = segment.to;
          }
          fragment.append(text2.data.slice(from)), text2.replaceWith(fragment);
        }
      }
      resolved.smallCaps && !resolved.caps && applySmallCaps(
        contents,
        resolved.fontSize === void 0 ? void 0 : runFontSizePt(
          resolved.fontSize,
          resolved.verticalAlign === "superscript" || resolved.verticalAlign === "subscript"
        )
      );
      let css = runFormattingCss(resolved, model.theme, run);
      if (!css && !resolved.vanish && !projectedRun.error) {
        target.append(contents);
        continue;
      }
      let span = document.createElement("span");
      span.style.cssText = css, projectedRun.error && (span.dataset.reviewFormatError = projectedRun.error), resolved.vanish && run.vanish === void 0 && (span.className = "dve-hidden-text"), span.append(contents), target.append(span);
    }
  });
}
function pageAnchorOf(placement, heightPx) {
  let from = placement.relativeFromV;
  if (!((!from || from === "paragraph") && !placement.alignV && placement.offsetYPercent === void 0))
    return {
      relativeFromV: from ?? "paragraph",
      offsetYPx: placement.offsetYPx ?? 0,
      ...placement.offsetYPercent !== void 0 ? { offsetYPercent: placement.offsetYPercent } : {},
      ...placement.effectExtentPx ? { effectExtentPx: placement.effectExtentPx } : {},
      ...placement.alignToTwips ? { alignToTwips: true } : {},
      ...placement.truncateOffsetsToTwips && placement.align ? { offsetFromEffectBounds: true } : {},
      ...placement.alignV ? { alignV: placement.alignV } : {},
      heightPx,
      flow: placement.wrap !== "none"
    };
}
function paragraphTopOnPage(y, breaks, page) {
  let text = Math.max(1, page.heightPx - page.marginTopPx - page.marginBottomPx), start = breaks.filter((top) => top <= y).at(-1) ?? 0;
  return page.marginTopPx + (y - start) % text;
}
function length(style, name, fallback) {
  let value = Number.parseFloat(style.getPropertyValue(name));
  return Number.isFinite(value) ? value : fallback;
}
function anchorLine(drawing, paragraph, start, zoom) {
  let range = drawing.ownerDocument.createRange();
  range.setStartBefore(drawing), range.collapse(true);
  let box = range.getBoundingClientRect?.(), size = length(
    getComputedStyle(paragraph),
    "line-height",
    box?.height ? box.height / zoom : 0
  ), offset = box?.height ? (box.top - paragraph.getBoundingClientRect().top) / zoom - (size - box.height / zoom) / 2 : 0;
  return { start: start + offset, size };
}
function placePageAnchors(root) {
  let drawings = root.querySelectorAll("[data-page-anchor]");
  if (!drawings.length) return;
  let style = (root.closest(".dve-paper") ?? root).style, page = {
    heightPx: length(style, "--dve-page-height", 1056),
    marginTopPx: length(style, "--dve-margin-top", 96),
    marginBottomPx: length(style, "--dve-margin-bottom", 96)
  }, box = root.getBoundingClientRect(), zoom = root.offsetWidth && box.width / root.offsetWidth || 1, top = (element) => (element.getBoundingClientRect().top - box.top) / zoom, breaks = Array.from(
    root.querySelectorAll('[data-docx-break="page"]'),
    (marker) => top(marker.closest("p") ?? marker) + (marker.closest("p")?.offsetHeight ?? 0)
  ).sort((a, b) => a - b);
  for (let drawing of drawings) {
    let anchor;
    try {
      anchor = JSON.parse(drawing.dataset.pageAnchor ?? "");
    } catch {
      continue;
    }
    let paragraph = drawing.closest("p, li, td, th") ?? drawing.parentElement;
    if (!paragraph) continue;
    let y = top(paragraph), start = paragraphTopOnPage(y, breaks, page), size = paragraph.getBoundingClientRect().height / zoom, line = anchor.relativeFromV === "line" ? anchorLine(drawing, paragraph, start, zoom) : void 0, target = floatTopOnPage(anchor, page, { start, size }, line), parent = drawing.offsetParent, origin = !anchor.flow && parent ? top(parent) + parent.clientTop : y, offset = Math.round((target - start + y - origin) * 100) / 100;
    anchor.flow ? drawing.style.marginTop = `${offset}px` : drawing.style.top = `${offset}px`;
  }
}
function pageAnchorPlugin() {
  return new Plugin({
    view(view) {
      let frame = 0, schedule = () => {
        frame || typeof requestAnimationFrame != "function" || (frame = requestAnimationFrame(() => {
          frame = 0, placePageAnchors(view.dom);
        }));
      }, width = 0, observer = typeof ResizeObserver > "u" ? void 0 : new ResizeObserver(([entry]) => {
        !entry || width === entry.contentRect.width || (width = entry.contentRect.width, schedule());
      });
      return observer?.observe(view.dom), schedule(), {
        update: schedule,
        destroy: () => {
          observer?.disconnect(), frame && cancelAnimationFrame(frame);
        }
      };
    }
  });
}

// src/docx/picture-3d.ts
var serial = 0;
function applyPicture3d(svg, picture3d, width, height) {
  if (!picture3d) return;
  let doc = svg.ownerDocument, bevel = getBevelLightingFilterMarkup(
    `docx-picture-${++serial}`,
    picture3d.shape,
    picture3d.scene
  );
  if (bevel) {
    let parsed = new DOMParser().parseFromString(
      `<svg xmlns="http://www.w3.org/2000/svg">${bevel.filterMarkup}</svg>`,
      "image/svg+xml"
    ).documentElement.firstElementChild, ns = "http://www.w3.org/2000/svg", defs = svg.querySelector("defs") ?? svg.insertBefore(doc.createElementNS(ns, "defs"), svg.firstChild);
    if (parsed?.localName === "filter") {
      defs.append(doc.importNode(parsed, true));
      let group = doc.createElementNS(ns, "g");
      group.setAttribute("filter", `url(#${bevel.id})`);
      for (let node of Array.from(svg.childNodes)) node !== defs && group.append(node);
      svg.append(group);
    }
  }
  let camera = getCameraTransform(picture3d.scene, { width, height }), turns = [];
  if (camera.matrix3d) turns.push(camera.matrix3d);
  else if (!camera.cameraFlatFace)
    for (let [axis, degrees] of [
      ["X", camera.rotateX],
      ["Y", camera.rotateY],
      ["Z", camera.rotateZ]
    ])
      degrees && turns.push(`rotate${axis}(${degrees}deg)`);
  turns.length && (camera.perspective && turns.unshift(`perspective(${camera.perspective})`), svg.style.transform = turns.join(" "), camera.transformOrigin && (svg.style.transformOrigin = camera.transformOrigin));
}
var serial2 = 0;
function pictureFrameElement(doc, markup, idPrefix, fill, url, width, height, picture3d) {
  let unique = `${idPrefix}-${++serial2}`, parsed = new DOMParser().parseFromString(
    markup.split(idPrefix).join(unique),
    "image/svg+xml"
  ).documentElement;
  if (parsed.localName !== "svg" || parsed.querySelector("parsererror")) return;
  let svg = doc.importNode(parsed, true), defs = svg.querySelector("defs") ?? svg.insertBefore(doc.createElementNS("http://www.w3.org/2000/svg", "defs"), svg.firstChild), { paint } = picturePaint(doc, defs, fill ?? { kind: "picture" }, url, {
    width,
    height
  });
  for (let path of svg.querySelectorAll("[data-picture-fill]")) path.setAttribute("fill", paint);
  return svg.style.width = "100%", svg.style.height = "100%", svg.classList.add("dve-picture-frame"), applyPicture3d(svg, picture3d, width, height), svg;
}
var FLOAT_PROPERTIES = [
  "left",
  "top",
  "margin-left",
  "margin-right",
  "margin-top",
  "margin-bottom",
  "shape-outside",
  "shape-margin"
];
function effectExtentStyle(value) {
  if (typeof value != "string") return {};
  try {
    let extent = JSON.parse(value), style = {};
    for (let side of ["left", "top", "right", "bottom"]) {
      let px = extent[side];
      typeof px == "number" && Number.isFinite(px) && px && (style[`margin-${side}`] = `${px}px`);
    }
    return style;
  } catch {
    return {};
  }
}
function placePicture(dom, node, base = ["dve-picture"]) {
  let float = node.attrs.anchored ? pictureFloatStyle(node.attrs.placement, Number(node.attrs.widthPx)) ?? {
    classes: [],
    style: {}
  } : {
    classes: [],
    style: base.includes("dve-picture") ? effectExtentStyle(node.attrs.inlineEffectExtentPx) : {}
  };
  dom.className = [...base, ...float.classes].filter(Boolean).join(" ");
  for (let name of FLOAT_PROPERTIES) dom.style.removeProperty(name);
  for (let [name, value] of Object.entries(float.style)) dom.style.setProperty(name, value);
  let placement = node.attrs.anchored ? parsePlacement(node.attrs.placement) : void 0, anchor = placement && pageAnchorOf(placement, Number(node.attrs.heightPx));
  anchor ? dom.dataset.pageAnchor = JSON.stringify(anchor) : delete dom.dataset.pageAnchor;
}
function parsePlacement(value) {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
}
function resolvePictureParts(svg, url) {
  for (let image of Array.from(svg.getElementsByTagName("image"))) {
    let part = docxPartOfHref(image.getAttribute("href") ?? "");
    if (part === void 0) continue;
    let source = url?.(part, imageContentType(part));
    source ? image.setAttribute("href", source) : image.removeAttribute("href");
  }
}

// src/docx/picture-paint.ts
var json = (value) => typeof value == "string" ? JSON.parse(value) : void 0;
function frameMarkup(node, theme) {
  if (!(!node.attrs.effects && !node.attrs.outline && !node.attrs.geometry && !node.attrs.picture3d))
    return pictureFrameSvg(
      {
        ...node.attrs.effects ? { effects: json(node.attrs.effects) } : {},
        ...node.attrs.outline ? { outline: json(node.attrs.outline) } : {},
        ...node.attrs.geometry ? { geometry: json(node.attrs.geometry) } : {},
        ...node.attrs.picture3d ? { picture3d: json(node.attrs.picture3d) } : {},
        widthPx: Number(node.attrs.widthPx),
        heightPx: Number(node.attrs.heightPx)
      },
      theme,
      PICTURE_FRAME_ID
    );
}
function paintPicture(content, node, urlFor, painted, theme) {
  let width = Number(node.attrs.widthPx), height = Number(node.attrs.heightPx);
  width > 0 && height > 0 && (content.style.aspectRatio = `${width} / ${height}`);
  let src = node.attrs.svgPartName && urlFor(String(node.attrs.svgPartName), "image/svg+xml") || urlFor(String(node.attrs.partName), String(node.attrs.contentType));
  src && content.setAttribute("src", src), content.classList.toggle("dve-image-missing", !src);
  let fill = typeof node.attrs.pictureFill == "string" ? JSON.parse(node.attrs.pictureFill) : void 0, markup = src ? frameMarkup(node, theme) : void 0, framed = src && markup ? pictureFrameElement(
    content.ownerDocument,
    markup,
    PICTURE_FRAME_ID,
    fill,
    src,
    width,
    height,
    json(node.attrs.picture3d)
  ) : void 0;
  if (framed)
    return painted ? painted.replaceWith(framed) : content.after(framed), content.style.display = "none", framed;
  if (!src || !pictureNeedsSvg(fill)) {
    painted && (painted.remove(), content.style.removeProperty("display"));
    return;
  }
  let next = pictureSvg(content.ownerDocument, fill, src, width, height);
  return painted ? painted.replaceWith(next) : content.after(next), content.style.display = "none", next;
}

// src/docx/ink-view.ts
var painter, loading;
function inkNodeView(node) {
  let dom = document.createElement("span");
  dom.contentEditable = "false", dom.dataset.docxInk = "";
  let paint = (next) => {
    node = next, dom.style.width = `${Number(next.attrs.widthPx) || 1}px`, dom.style.height = `${Number(next.attrs.heightPx) || 1}px`, painter ? painter.paintInk(dom, node) : (loading ??= import('./ink-node-view-DDFU3LQX.js').then((module) => painter = module)).then(
      (module) => module.paintInk(dom, node),
      () => loading = void 0
    );
  };
  return paint(node), {
    dom,
    update: (next) => next.type === node.type && !!(next.attrs.ink || next.attrs.legacyInk) && (paint(next), true),
    selectNode: () => dom.classList.add("dve-ink-selected"),
    deselectNode: () => dom.classList.remove("dve-ink-selected"),
    ignoreMutation: () => true
  };
}

// src/docx/story-render.ts
function parse(value) {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
}
function blockNode(block) {
  if (block.type === "paragraph") {
    let children = block.runs.flatMap((run) => runToInlineNodes(run));
    return schema.node("paragraph", paragraphAttrs(block), children);
  }
  let rows = block.rows.map(
    (row) => schema.node(
      "tableRow",
      null,
      row.map(
        (cell) => schema.node(
          "tableCell",
          null,
          cell.paragraphs.map((paragraph) => blockNode(paragraph))
        )
      )
    )
  );
  return schema.node("table", { id: block.id, structureEditable: false }, rows);
}
function storySerializer(model, options) {
  let base = DOMSerializer.fromSchema(schema), image = base.nodes.image, drawing = (node) => {
    if (options.omitFloating && node.attrs.anchored) {
      let omitted = document.createElement("span");
      return omitted.className = "dve-floating-omitted", omitted.hidden = true, omitted;
    }
    if (node.attrs.shape) return shapeElement(node, model, options.pictureUrl);
    if (node.attrs.ink || node.attrs.legacyInk) return inkNodeView(node).dom;
    let content = DOMSerializer.renderSpec(document, image(node)).dom;
    if (content.tagName !== "IMG" || !options.pictureUrl) return content;
    let frame = document.createElement("span");
    return placePicture(frame, node), frame.append(content), paintPicture(content, node, options.pictureUrl), frame;
  };
  return new DOMSerializer({ ...base.nodes, image: drawing }, base.marks);
}
function renderStoryPreview(blocks, model, mode = "all", pictureUrl) {
  return renderBlocks(blocks, model, mode, {
    omitFloating: true,
    ...pictureUrl ? { pictureUrl } : {}
  });
}
function renderBlocks(blocks, model, mode = "all", options = {}) {
  let serializer = storySerializer(model, options), fragment = document.createDocumentFragment();
  for (let block of blocks) {
    let element = serializer.serializeNode(blockNode(block));
    element.dataset.reviewDisplay = mode, model && stylePreviewRuns(element, block, model, serializer, mode), fragment.append(element);
  }
  return fragment;
}
var DEFAULT_INSETS_EMU = {
  insetLeftEmu: 91440,
  insetTopEmu: 45720,
  insetRightEmu: 91440,
  insetBottomEmu: 45720
};
function paintWordArtEffects(element, content) {
  let style = content.wordArt;
  style && (style.outline && /^[0-9a-f]{6}$/i.test(style.outline) && (element.style.webkitTextStroke = `1px #${style.outline}`, element.style.paintOrder = "stroke fill"), element.style.textShadow = wordArtCssShadow(style) ?? "");
}
var warpSequence = 0;
function wordArtWarpElement(content, width, height) {
  let style = content.wordArt;
  if (!style || !style.gradient && (!style.warp || !Object.hasOwn(WARP_PATH_GENERATORS, style.warp.preset)))
    return;
  let paragraphs = content.blocks.flatMap((block) => block.type === "paragraph" ? [block] : []), lines = paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join(""));
  if (!lines.some(Boolean)) return;
  let element = document.createElement("div");
  return element.className = "dve-text-box-content", element.style.padding = "0", element.innerHTML = renderWordArtSvg({
    id: `dve-word-art-${++warpSequence}`,
    style,
    lines,
    width,
    height,
    fontPx: (paragraphs[0]?.runs[0]?.fontSize ?? WORD_ART_SIZE_PT) * (96 / 72)
  }), element;
}
function textBoxContentElement(content, model, color, pictureUrl) {
  let element = document.createElement("div");
  element.className = "dve-text-box-content", paintWordArtEffects(element, content), color && /^#[0-9a-f]{6}$/i.test(color) && (element.style.color = color);
  let inset = (side) => `${Math.round((content[side] ?? DEFAULT_INSETS_EMU[side]) / EMU_PER_PIXEL * 100) / 100}px`, upward = content.vertical === "vert270";
  element.style.padding = (upward ? [
    inset("insetBottomEmu"),
    inset("insetLeftEmu"),
    inset("insetTopEmu"),
    inset("insetRightEmu")
  ] : [
    inset("insetTopEmu"),
    inset("insetRightEmu"),
    inset("insetBottomEmu"),
    inset("insetLeftEmu")
  ]).join(" "), content.vertical && content.vertical !== "horz" && element.classList.add(upward ? "dve-text-box-upward" : "dve-text-box-vertical"), content.wrap === "none" && element.classList.add("dve-text-box-nowrap"), element.style.justifyContent = content.anchor === "ctr" ? "center" : content.anchor === "b" ? "flex-end" : "flex-start", element.append(renderBlocks(content.blocks, model, "all", pictureUrl ? { pictureUrl } : {}));
  for (let block of element.querySelectorAll("[data-id]")) block.removeAttribute("data-id");
  return element;
}
var shapeSequence = 0;
function paintShape(dom, holder, node, theme, model, selected = false, pictureUrl) {
  let spec = parse(node.attrs.shape), content = parse(node.attrs.textBoxContent), width = Number(node.attrs.widthPx), height = Number(node.attrs.heightPx);
  placePicture(dom, node, ["dve-shape", selected ? "dve-shape-selected" : ""]), dom.classList.contains("dve-float-absolute") && (dom.classList.add("dve-shape-floating"), dom.classList.toggle("dve-shape-behind", dom.classList.contains("dve-float-behind"))), dom.dataset.shapePreset = spec?.preset ?? "", dom.style.width = `${width}px`, dom.style.height = `${height}px`;
  let paint = spec ? shapePaint(
    {
      shape: spec,
      widthPx: width,
      heightPx: height,
      ...content ? { textBoxContent: content } : {}
    },
    theme,
    void 0,
    `dve-shape-${++shapeSequence}`
  ) : {}, svg = paint.chart?.svg;
  if (holder.replaceChildren(), svg) {
    let parsed = new DOMParser().parseFromString(svg, "image/svg+xml").documentElement;
    parsed.localName === "svg" && (resolvePictureParts(parsed, pictureUrl), holder.append(document.importNode(parsed, true)));
  } else holder.textContent = String(node.attrs.unsupported ?? "Shape");
  svg && paint.textBox && holder.append(
    wordArtWarpElement(paint.textBox, width, height) ?? textBoxContentElement(paint.textBox, model, paint.chart?.textColor, pictureUrl)
  );
}
function shapeElement(node, model, pictureUrl) {
  let dom = document.createElement("span"), holder = document.createElement("span");
  return holder.className = "dve-shape-drawing", dom.append(holder), dom.contentEditable = "false", paintShape(dom, holder, node, model?.theme, model, false, pictureUrl), dom;
}

export { inkNodeView, pageAnchorPlugin, paintPicture, paintShape, paintWordArtEffects, pictureFrameElement, placePicture, renderStoryPreview, resolvePictureParts, textBoxContentElement, wordArtWarpElement };
