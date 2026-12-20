import { wordArtWarpElement, paintWordArtEffects, textBoxContentElement, pictureFrameElement, resolvePictureParts } from './chunk-CFP6QF4N.js';
import { appendSmallCaps } from './chunk-JNQGRNCT.js';
import { usesSyntheticItalic } from './chunk-SJPO6FLV.js';
import { pictureNeedsSvg, pictureSvg } from './chunk-A4IPOXYP.js';
import { pageLineNumberMarks, pageBorderRect } from 'ooxml-core/docx/pdf-export';
export { suppressedLineNumberParagraphs } from 'ooxml-core/docx/pdf-export';
import { isRunHiddenForReview, PICTURE_FRAME_ID, WASHOUT_CSS_FILTER, effectiveTextScalePercent, DOCX_PART_HREF } from 'ooxml-core/docx';
import { pageNumberValues, createPageStories, headerFooterSlotForPage, cssFontStack, footnoteTrailingPx, paragraphFrameBounds, paragraphShadowRects, paragraphBorderBands, borderShadowRects, cellVerticalOffset, cellTextFrameTransform, runFontSizePt, DEFAULT_FONT_FAMILY, DEFAULT_FONT_SIZE_PT, ligatureCss, contentControlTagMetrics, contentControlTagOutlineWidth, contentControlTagStyle, tagPathData, contentControlTagOutline, contentControlTagMarker, contentControlTagTitleOffset, fontMetrics } from 'ooxml-core/docx/layout';
export { pageNumbers } from 'ooxml-core/docx/layout';
import { cssBorderSide, borderShadowCss, leaderCharacter, tabLeaderRun, emphasisStyle, textEffectStyle, leaderOriginPx } from 'ooxml-core/docx/ui';

var LABEL_WIDTH_PX = 40;
function lineNumberLabel(mark) {
  let label = document.createElement("span");
  return label.className = "dve-print-line-number", label.textContent = String(mark.number), Object.assign(label.style, {
    left: `${mark.leftPx ?? mark.rightPx - LABEL_WIDTH_PX}px`,
    ...mark.leftPx !== void 0 ? { textAlign: "left" } : {},
    top: `${mark.topPx}px`,
    height: `${mark.heightPx}px`,
    lineHeight: `${mark.heightPx}px`
  }), label;
}

// src/docx/print-border-width.ts
var widths = /* @__PURE__ */ new WeakMap();
function measuredBorderWidth(css, fallback) {
  if (!css || fallback === 0) return 0;
  let view = document.defaultView;
  if (!view) return fallback;
  let cache = widths.get(document);
  cache || (cache = /* @__PURE__ */ new Map(), widths.set(document, cache));
  let key = `${view.devicePixelRatio}|${css}`, cached = cache.get(key);
  if (cached !== void 0) return cached;
  let probe = document.createElement("span");
  probe.dataset.printBorderProbe = "true", probe.setAttribute("aria-hidden", "true"), Object.assign(probe.style, {
    position: "fixed",
    visibility: "hidden",
    pointerEvents: "none",
    left: "-10000px",
    top: "0px",
    width: "0px",
    height: "0px",
    borderLeft: css
  });
  let parent = document.body ?? document.documentElement;
  if (!parent) return fallback;
  parent.append(probe);
  try {
    let actual = Number.parseFloat(view.getComputedStyle(probe).borderLeftWidth), width = Number.isFinite(actual) ? actual : fallback;
    return cache.set(key, width), width;
  } finally {
    probe.remove();
  }
}
var cssBorder = (border) => border ? `${border.widthPx}px ${border.style} ${border.color}` : "", BORDER_CENTRE_PX = 0.32;
function verticalRule(border, gridlinePx, heightPx) {
  let rule = document.createElement("div");
  rule.className = "dve-print-cell-rule", rule.setAttribute("aria-hidden", "true");
  let css = cssBorder(border), width = measuredBorderWidth(css, border.widthPx);
  return Object.assign(rule.style, {
    position: "absolute",
    top: "0px",
    left: `${gridlinePx + BORDER_CENTRE_PX - width / 2}px`,
    width: "0px",
    height: `${heightPx}px`,
    borderLeft: css,
    pointerEvents: "none",
    zIndex: "1"
  }), rule;
}
function geometryOf(row, index, widthPx) {
  let given = row.geometry?.[index];
  if (given) return given;
  let share = widthPx / Math.max(1, row.cells.length);
  return {
    xPx: share * index,
    widthPx: share,
    paddingLeftPx: 0,
    paddingRightPx: 0,
    contentHeightPx: 0
  };
}
function renderTable(box, columnWidthPx, renderParagraph, originXPx = 0) {
  let table = document.createElement("div");
  return table.className = "dve-print-block dve-print-table", table.setAttribute("role", "table"), table.style.top = `${box.yPx}px`, table.style.height = `${box.heightPx}px`, box.widthPx !== void 0 && (table.style.width = `${box.widthPx}px`), box.xPx && (table.style.left = `${box.xPx}px`), box.rows.forEach((row, rowIndex) => {
    let rowEl = document.createElement("div");
    rowEl.className = "dve-print-row", rowEl.setAttribute("role", "row"), rowEl.style.top = `${row.yPx}px`, rowEl.style.height = `${row.heightPx}px`, row.repeated && (rowEl.dataset.repeated = "true");
    let lastRow = rowIndex === box.rows.length - 1;
    rowEl.style.isolation = "isolate";
    let frameLayers = [], rules = [];
    row.cells.forEach((paragraphs, cellIndex) => {
      let geometry = geometryOf(row, cellIndex, columnWidthPx), cell = document.createElement("div");
      cell.className = "dve-print-cell", geometry.mergeOriginId && (cell.dataset.mergeOrigin = geometry.mergeOriginId), paragraphs[0] && (cell.dataset.tableCellParagraph = paragraphs[0].blockId), cell.setAttribute("role", "cell"), Object.assign(cell.style, {
        left: `${geometry.xPx}px`,
        width: `${geometry.widthPx}px`,
        height: `${row.heightPx}px`
      }), geometry.shading && (cell.style.background = geometry.shading);
      let borders = geometry.borders;
      if (borders?.right?.shadow || borders?.bottom?.shadow)
        for (let rect of borderShadowRects(borders, geometry.widthPx, row.heightPx)) {
          let strip = document.createElement("div");
          strip.className = "dve-print-cell-shadow", strip.setAttribute("aria-hidden", "true"), Object.assign(strip.style, {
            position: "absolute",
            left: `${geometry.xPx + rect.xPx}px`,
            top: `${rect.yPx}px`,
            width: `${rect.widthPx}px`,
            height: `${rect.heightPx}px`,
            backgroundColor: rect.color,
            pointerEvents: "none",
            zIndex: "1"
          }), rules.push(strip);
        }
      let lastCell = cellIndex === row.cells.length - 1;
      cell.style.borderTop = cssBorder(borders?.top), lastRow && (cell.style.borderBottom = cssBorder(borders?.bottom)), borders?.left && rules.push(verticalRule(borders.left, geometry.xPx, row.heightPx)), lastCell && borders?.right && rules.push(verticalRule(borders.right, geometry.xPx + geometry.widthPx, row.heightPx));
      let left = measuredBorderWidth(cssBorder(borders?.left), borders?.left?.widthPx ?? 0), right = lastCell ? measuredBorderWidth(cssBorder(borders?.right), borders?.right?.widthPx ?? 0) : 0, contentX = originXPx + (box.xPx ?? 0) + geometry.xPx + (geometry.borderInsetsReserved ? 0 : borders?.left?.widthPx ?? 0) + geometry.paddingLeftPx, content = document.createElement("div");
      content.className = "dve-print-cell-content", content.style.zIndex = "2";
      let offset = cellVerticalOffset(geometry, row.heightPx);
      geometry.mergeRows && geometry.mergeRows > 1 && (cell.style.overflow = "visible", rowEl.style.zIndex = "1"), Object.assign(content.style, {
        left: `${geometry.paddingLeftPx + (geometry.borderInsetsReserved ? 0 : left)}px`,
        right: `${geometry.paddingRightPx + (geometry.borderInsetsReserved ? 0 : right)}px`,
        top: `${offset - measuredBorderWidth(cssBorder(borders?.top), borders?.top?.widthPx ?? 0)}px`
      });
      let rotation = geometry.textRotation;
      if (rotation) {
        let top = measuredBorderWidth(cssBorder(borders?.top), borders?.top?.widthPx ?? 0);
        Object.assign(content.style, {
          left: `${rotation.xPx}px`,
          top: `${rotation.yPx - top}px`,
          right: "auto",
          width: `${rotation.lengthPx}px`,
          transformOrigin: "0 0",
          transform: `rotate(${rotation.degrees}deg)`
        });
      }
      let textFrame = geometry.textFrame;
      textFrame && (cell.style.overflow = "visible", rowEl.style.zIndex = "1", Object.assign(content.style, {
        left: "0px",
        top: `${-measuredBorderWidth(cssBorder(borders?.top), borders?.top?.widthPx ?? 0)}px`,
        right: "auto",
        bottom: "auto",
        width: `${textFrame.heightPx}px`,
        height: `${textFrame.widthPx}px`,
        overflow: "hidden",
        transformOrigin: "0 0",
        transform: `matrix(${cellTextFrameTransform(textFrame).join(",")})`
      }));
      let nestedTables = row.cellTables?.[cellIndex] ?? [];
      if (nestedTables.length) {
        let layer = document.createElement("div");
        layer.className = "dve-print-cell-frame-layer", layer.setAttribute("aria-hidden", "true"), Object.assign(layer.style, {
          position: "absolute",
          left: `${geometry.xPx}px`,
          top: "0px",
          width: `${geometry.widthPx}px`,
          height: `${row.heightPx}px`,
          overflowX: "visible",
          overflowY: "clip",
          pointerEvents: "none",
          zIndex: "1"
        }), geometry.borderInsetsReserved || (layer.style.boxSizing = "border-box", layer.style.borderLeft = cssBorder(borders?.left), layer.style.borderLeftColor = "transparent");
        let origin = document.createElement("div");
        origin.className = "dve-print-cell-frame-origin", Object.assign(origin.style, {
          position: "absolute",
          left: `${geometry.paddingLeftPx}px`,
          top: `${offset}px`
        });
        for (let nested of nestedTables) {
          let frame = renderTable(nested, nested.widthPx ?? geometry.widthPx, () => null);
          frame.classList.add("dve-print-nested-table"), frame.setAttribute("aria-hidden", "true"), frame.style.pointerEvents = "none", origin.append(frame);
        }
        layer.append(origin), frameLayers.push(layer);
      }
      for (let paragraph of paragraphs) {
        let element = renderParagraph(paragraph, textFrame ? 0 : contentX);
        element && content.append(element);
      }
      cell.append(content), rowEl.append(cell);
    }), rowEl.append(...rules, ...frameLayers), table.append(rowEl);
  }), table;
}

// src/docx/print-page-window.ts
var PrintPageWindow = class {
  constructor(root, virtual) {
    this.root = root;
    this.virtual = virtual;
  }
  root;
  virtual;
  pages = [];
  mounted = /* @__PURE__ */ new Map();
  revision = 0;
  add(sheet, draw) {
    this.pages.push({ sheet, draw }), this.root.append(sheet);
  }
  sheet(index) {
    return this.pages[index]?.sheet;
  }
  update(index, draw) {
    let page = this.pages[index];
    page && (this.mounted.has(index) && this.unmount(index), page.draw = draw);
  }
  resize(count, virtual) {
    this.virtual = virtual;
    for (let index = this.pages.length - 1; index >= count; index--)
      this.mounted.has(index) && this.unmount(index), this.pages.pop()?.sheet.remove();
  }
  mount(index) {
    if (this.mounted.has(index)) return;
    let page = this.pages[index];
    page && (this.mounted.set(index, page.draw()), this.changed());
  }
  unmount(index) {
    this.mounted.get(index)?.(), this.mounted.delete(index), this.pages[index]?.sheet.replaceChildren(), this.changed();
  }
  changed() {
    this.root.dataset.renderVersion = String(++this.revision);
  }
  /** Mounts the pages around `center`; `pinned` pages stay mounted wherever the window is. */
  show(center, pinned) {
    let keep = new Set([pinned].flat().filter((index) => index !== void 0));
    if (!this.virtual) return this.all();
    let first = Math.max(0, center - 2), last = Math.min(this.pages.length - 1, center + 2);
    for (let index of this.mounted.keys())
      (index < first || index > last) && !keep.has(index) && this.unmount(index);
    for (let index = first; index <= last; index++) this.mount(index);
    for (let index of keep) this.mount(index);
  }
  all() {
    for (let index = 0; index < this.pages.length; index++) this.mount(index);
  }
  snapshot(index) {
    let existed = this.mounted.has(index);
    this.mount(index);
    let clone = this.pages[index]?.sheet.cloneNode(true);
    return existed || this.unmount(index), clone;
  }
};
var SVG = "http://www.w3.org/2000/svg", num = (value) => String(Number(value.toFixed(3)));
function svgElement(doc, name, attributes) {
  let element = doc.createElementNS(SVG, name);
  for (let [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
  return element;
}
function paintPrintContentControlTag(span, fragment) {
  let edge = fragment.contentControlTag;
  if (!edge) return;
  let doc = span.ownerDocument, structural = !!fragment.blockContentControlTag, style = contentControlTagStyle, advancePt = fragment.widthPx * 72 / 96, heightPt = contentControlTagMetrics.boxHeightPt, widthPt = contentControlTagOutlineWidth(edge, advancePt, structural), svg = svgElement(doc, "svg", {
    class: "dve-print-content-control-tag-shape",
    viewBox: `0 0 ${num(advancePt)} ${num(heightPt)}`,
    width: num(fragment.widthPx),
    height: num(heightPt * 96 / 72),
    overflow: "visible"
  });
  if (svg.append(
    svgElement(doc, "path", {
      d: tagPathData(contentControlTagOutline(edge, widthPt)),
      fill: structural ? style.blockFill : style.fill,
      "fill-rule": "evenodd",
      stroke: style.stroke,
      "stroke-width": num(style.strokeWidthPt),
      "stroke-linejoin": "round"
    })
  ), structural) {
    let { arrow, bar } = contentControlTagMarker(edge, widthPt), marker = {
      fill: style.stroke,
      stroke: style.stroke,
      "stroke-width": num(style.marker.strokeWidthPt)
    };
    svg.append(
      svgElement(doc, "path", {
        d: `M ${arrow.map(([x, y]) => `${num(x)} ${num(y)}`).join(" L ")} Z`,
        ...marker
      }),
      svgElement(doc, "rect", {
        x: num(bar.x),
        y: num(bar.y),
        width: num(bar.width),
        height: num(bar.height),
        ...marker
      })
    );
  }
  let title = svgElement(doc, "text", {
    x: num(contentControlTagTitleOffset(edge, structural)),
    y: num(style.titleBaselinePt),
    fill: style.text,
    "font-size": num(contentControlTagMetrics.fontSizePt)
  });
  title.textContent = fragment.text, svg.append(title), span.replaceChildren(svg);
}
function pageBorderBox(page, borders) {
  let css = {
    top: cssBorderSide(borders.top),
    left: cssBorderSide(borders.left),
    bottom: cssBorderSide(borders.bottom),
    right: cssBorderSide(borders.right)
  }, rect = pageBorderRect(page, borders);
  if (!rect || !rect.bands && !Object.values(css).some(Boolean)) return null;
  let box = document.createElement("div");
  if (box.className = "dve-print-page-border", box.setAttribute("aria-hidden", "true"), Object.assign(box.style, {
    position: "absolute",
    boxSizing: "border-box",
    boxShadow: borderShadowCss(borders) ?? "",
    pointerEvents: "none",
    left: `${rect.leftPx}px`,
    top: `${rect.topPx}px`,
    width: `${rect.widthPx}px`,
    height: `${rect.heightPx}px`,
    zIndex: borders.zOrder === "back" ? "0" : "2"
  }), rect.bands)
    for (let band of rect.bands) {
      let strip = document.createElement("span"), channel = Math.round(band.grey * 255);
      Object.assign(strip.style, {
        position: "absolute",
        left: `${band.leftPx - rect.leftPx}px`,
        top: `${band.topPx - rect.topPx}px`,
        width: `${band.widthPx}px`,
        height: `${band.heightPx}px`,
        backgroundColor: `rgb(${channel} ${channel} ${channel})`
      }), box.append(strip);
    }
  else
    for (let [side, value] of Object.entries(css))
      value && box.style.setProperty(`border-${side}`, value);
  return box;
}

// src/docx/print-fragment-hit.ts
var graphemes = new Intl.Segmenter(void 0, { granularity: "grapheme" });
function textOffset(element, clientX) {
  let walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT), texts = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) texts.push(node);
  if (!texts.length) return;
  let range = element.ownerDocument.createRange();
  if (typeof range.getBoundingClientRect != "function") return;
  let rtl = getComputedStyle(element).direction === "rtl", nearest, base = 0;
  for (let text of texts) {
    for (let segment of graphemes.segment(text.textContent ?? "")) {
      range.setStart(text, segment.index), range.setEnd(text, segment.index + segment.segment.length);
      let rect = range.getBoundingClientRect();
      if (rect.width)
        for (let [x, offset] of [
          [rtl ? rect.right : rect.left, base + segment.index],
          [rtl ? rect.left : rect.right, base + segment.index + segment.segment.length]
        ]) {
          let distance = Math.abs(clientX - x);
          (!nearest || distance < nearest.distance) && (nearest = { distance, offset });
        }
    }
    base += text.length;
  }
  return nearest?.offset;
}
function resolveFragmentClick(fragments, clientX) {
  let nearest;
  for (let hit of fragments) {
    if (hit.fragment.sourceStart === void 0 || hit.fragment.sourceEnd === void 0) continue;
    let rect2 = hit.element.getBoundingClientRect(), distance = Math.max(rect2.left - clientX, clientX - rect2.right, 0);
    (!nearest || distance < nearest.distance) && (nearest = { hit, distance });
  }
  if (!nearest) return;
  let { element, fragment } = nearest.hit, start = fragment.sourceStart, end = fragment.sourceEnd;
  if (start === end) return start;
  if (fragment.text.length === end - start && !fragment.leader && !fragment.object) {
    let measured = textOffset(element, clientX);
    if (measured !== void 0) return Math.min(end, start + measured);
  }
  let rect = element.getBoundingClientRect(), ratio = rect.width ? Math.min(1, Math.max(0, (clientX - rect.left) / rect.width)) : 0;
  if (fragment.text.length === end - start && !fragment.leader && !fragment.object) {
    let desired = (end - start) * ratio, boundaries = [
      0,
      ...[...graphemes.segment(fragment.text)].map((part) => part.index + part.segment.length)
    ];
    return start + boundaries.reduce(
      (nearest2, boundary) => Math.abs(boundary - desired) < Math.abs(nearest2 - desired) ? boundary : nearest2,
      0
    );
  }
  return start + Math.round((end - start) * ratio);
}

// src/docx/picture-transform.ts
function pictureTransformCss(transform) {
  return transform ? `rotate(${Number(transform.rotation) || 0}deg) scale(${transform.flipH ? -1 : 1}, ${transform.flipV ? -1 : 1})` : "";
}
function isSafeSvgHref(value) {
  let trimmed = value.trim();
  return trimmed.startsWith("#") || /^data:image\//iu.test(trimmed) || trimmed.startsWith(DOCX_PART_HREF);
}
function sanitizeChartSvg(svg) {
  let elements = [svg, ...Array.from(svg.getElementsByTagName("*"))];
  for (let element of elements) {
    let name = element.localName.toLowerCase();
    if (name === "script" || name === "foreignobject") {
      element.remove();
      continue;
    }
    for (let attr of Array.from(element.attributes)) {
      let unsafeHref = attr.localName === "href" && !isSafeSvgHref(attr.value);
      (/^on/iu.test(attr.name) || unsafeHref) && element.removeAttribute(attr.name);
    }
  }
}
function chartElement(chart, pictureUrl) {
  let element = document.createElement("div");
  element.dataset.docxChart = chart.svg ? "1" : "frame", chart.ink && (element.dataset.ink = "");
  let svg = chart.svg ? new DOMParser().parseFromString(chart.svg, "image/svg+xml").documentElement : void 0;
  return svg && svg.localName === "svg" ? (sanitizeChartSvg(svg), resolvePictureParts(svg, pictureUrl), element.classList.add("dve-print-chart"), chart.shape && element.classList.add("dve-print-shape"), element.title = chart.label, element.append(document.importNode(svg, true))) : (element.classList.add("dve-print-picture-missing", "dve-print-chart-frame"), element.textContent = chart.label), element;
}
function pictureShadowCss(shadow) {
  let alpha = Math.round(Math.max(0, Math.min(1, shadow.opacity)) * 255).toString(16).padStart(2, "0"), color = shadow.color.startsWith("#") ? shadow.color : `#${shadow.color}`;
  return `drop-shadow(${shadow.dx}px ${shadow.dy}px ${shadow.blur / 2}px ${color}${alpha})`;
}
function pictureElement(object, pictureUrl, model, textBoxLayer2) {
  if (object.rule) {
    let box = document.createElement("div");
    box.className = "dve-print-horizontal-rule", Object.assign(box.style, { position: "absolute", width: `${object.widthPx}px` }), box.style.height = `${object.heightPx}px`;
    let rule = document.createElement("span");
    return Object.assign(rule.style, {
      position: "absolute",
      left: "0",
      width: "100%",
      bottom: `${2.52 * (4 / 3)}px`,
      height: `${object.rule.heightPx}px`,
      background: object.rule.color,
      ...object.rule.shaded ? { boxShadow: "inset 0.32px 0.32px 0 #a0a0a0, inset -0.32px -0.32px 0 #e3e3e3" } : {}
    }), box.append(rule), box;
  }
  if (object.noteSeparator) {
    let rule = document.createElement("span");
    return rule.className = "dve-print-note-rule", Object.assign(rule.style, {
      position: "absolute",
      width: `${object.widthPx}px`,
      height: "1px",
      borderTop: "1px solid currentColor"
    }), rule;
  }
  if (object.inlineText && textBoxLayer2) {
    let box = document.createElement("div");
    return box.className = "dve-print-picture", Object.assign(box.style, {
      position: "absolute",
      width: object.widthPx + "px",
      height: object.heightPx + "px"
    }), box.append(textBoxLayer2(object.inlineText, void 0)), box;
  }
  if (object.chart) {
    let element2 = chartElement(object.chart, pictureUrl);
    if (object.altText && element2.setAttribute("aria-label", object.altText), element2.classList.add("dve-print-picture"), element2.style.position = "absolute", element2.style.width = `${object.widthPx}px`, element2.style.height = `${object.heightPx}px`, object.chart.svg && object.chart.shape && object.textBox) {
      let warp = wordArtWarpElement(object.textBox, object.widthPx, object.heightPx);
      if (warp)
        element2.append(warp);
      else if (object.textBoxLayout && textBoxLayer2) {
        let layer = textBoxLayer2(object.textBoxLayout, object.chart.textColor);
        if (object.chart.rotation) {
          let { frame } = object.textBoxLayout;
          layer.style.transformOrigin = `${object.widthPx / 2 - frame.xPx}px ${object.heightPx / 2 - frame.yPx}px`, layer.style.transform = `rotate(${object.chart.rotation}deg)`;
        }
        paintWordArtEffects(layer, object.textBox), element2.append(layer);
      } else
        element2.append(
          textBoxContentElement(object.textBox, model, object.chart.textColor, pictureUrl)
        );
    }
    if (object.chart.svg && object.chart.shape && object.groupTextBoxes?.length && textBoxLayer2)
      for (let child of object.groupTextBoxes) {
        let layer = textBoxLayer2(child.layout, child.textColor);
        if (layer.style.left = `${child.xPx + child.layout.frame.xPx}px`, layer.style.top = `${child.yPx + child.layout.frame.yPx}px`, child.rotation) {
          let { frame } = child.layout;
          layer.style.transformOrigin = `${child.widthPx / 2 - frame.xPx}px ${child.heightPx / 2 - frame.yPx}px`, layer.style.transform = `rotate(${child.rotation}deg)`;
        }
        element2.append(layer);
      }
    return element2;
  }
  let url = object.partName ? pictureUrl?.(object.partName, object.contentType) : void 0, framed = url && object.frameSvg ? pictureFrameElement(
    document,
    object.frameSvg,
    PICTURE_FRAME_ID,
    object.pictureFill,
    url,
    object.widthPx,
    object.heightPx,
    object.picture3d
  ) : void 0;
  if (framed) {
    let element2 = document.createElement("span");
    return element2.className = "dve-print-picture", Object.assign(element2.style, {
      position: "absolute",
      width: `${object.widthPx}px`,
      height: `${object.heightPx}px`,
      transform: pictureTransformCss(object.transform)
    }), object.altText && (element2.setAttribute("role", "img"), element2.setAttribute("aria-label", object.altText)), element2.append(framed), element2;
  }
  let shadow = object.shadow;
  if (url && (url.startsWith("blob:") || url.startsWith("data:")) && shadow?.extent && !shadow.blur && !pictureNeedsSvg(object.pictureFill)) {
    let element2 = document.createElement("span");
    element2.className = "dve-print-picture", Object.assign(element2.style, {
      position: "absolute",
      width: `${object.widthPx}px`,
      height: `${object.heightPx}px`
    });
    let mask = document.createElement("span");
    mask.setAttribute("aria-hidden", "true"), Object.assign(mask.style, {
      position: "absolute",
      left: `${shadow.dx}px`,
      top: `${shadow.dy}px`,
      width: `${shadow.extent.widthPx}px`,
      height: `${shadow.extent.heightPx}px`,
      background: shadow.color.startsWith("#") ? shadow.color : `#${shadow.color}`,
      opacity: String(shadow.opacity),
      maskImage: `url(${JSON.stringify(url)})`,
      maskSize: "100% 100%",
      pointerEvents: "none"
    });
    let picture = document.createElement("img");
    return picture.src = url, picture.alt = object.altText ?? "", Object.assign(picture.style, { position: "absolute", width: "100%", height: "100%" }), element2.append(mask, picture), element2;
  }
  if (url && object.pictureFill && pictureNeedsSvg(object.pictureFill)) {
    let element2 = document.createElement("span");
    return element2.className = "dve-print-picture", element2.style.position = "absolute", element2.style.width = `${object.widthPx}px`, element2.style.height = `${object.heightPx}px`, object.altText && (element2.setAttribute("role", "img"), element2.setAttribute("aria-label", object.altText)), element2.style.transform = pictureTransformCss(object.transform), shadow && !shadow.extent && (element2.style.filter = pictureShadowCss(shadow)), element2.append(pictureSvg(document, object.pictureFill, url, object.widthPx, object.heightPx)), element2;
  }
  let element = document.createElement(url ? "img" : "div");
  return url ? (element.src = url, element.alt = object.altText ?? "") : element.classList.add("dve-print-picture-missing"), element.classList.add("dve-print-picture"), element.style.position = "absolute", element.style.width = `${object.widthPx}px`, element.style.height = `${object.heightPx}px`, element.style.transform = pictureTransformCss(object.transform), shadow && !shadow.extent && (element.style.filter = pictureShadowCss(shadow)), element;
}
function textBoxLayer(layout, color, renderBlock2, originXPx = 0, originYPx = 0) {
  let frame = document.createElement("div");
  frame.className = "dve-print-text-box", Object.assign(frame.style, {
    left: `${layout.frame.xPx}px`,
    top: `${layout.frame.yPx}px`,
    width: `${layout.frame.widthPx}px`,
    height: `${layout.frame.heightPx}px`
  }), color && /^#[0-9a-f]{6}$/i.test(color) && (frame.style.color = color);
  let length = layout.rotation ? layout.frame.heightPx : layout.frame.widthPx, depth = layout.rotation ? layout.frame.widthPx : layout.frame.heightPx, text = document.createElement("div");
  text.className = "dve-print-text-box-text", text.style.width = `${length}px`, text.style.height = `${depth}px`, layout.rotation === 90 && (text.style.transform = `translate(${depth}px, 0) rotate(90deg)`), layout.rotation === 270 && (text.style.transform = `translate(0, ${length}px) rotate(-90deg)`);
  for (let block of layout.blocks)
    text.append(
      renderBlock2(
        block,
        length,
        leaderOriginPx(
          layout.rotation,
          originXPx + layout.frame.xPx,
          originYPx + layout.frame.yPx,
          length
        )
      )
    );
  for (let line of text.querySelectorAll("[data-block-id]"))
    delete line.dataset.blockId;
  return frame.append(text), frame;
}

// src/docx/revision-classes.ts
var REVISION_CLASSES = {
  insert: "dve-revision-insert",
  delete: "dve-revision-delete",
  moveTo: "dve-revision-move dve-revision-insert",
  moveFrom: "dve-revision-move dve-revision-delete"
};
function addRevisionClasses(element, kind) {
  let classes = REVISION_CLASSES[kind];
  classes && element.classList.add(...classes.split(" "));
}

// src/docx/print-revision-marks.ts
function markRevisedText(element, style) {
  addRevisionClasses(element, style.revision), element.dataset.revisionId = style.id, element.style.color = `var(--dve-revision-color, ${style.color})`;
}
function markRevisedDrawing(element, style) {
  element.classList.add("dve-print-revised-drawing"), addRevisionClasses(element, style.revision), element.dataset.revisionId = style.id, element.style.setProperty("--dve-print-revision-author-color", style.color);
}
function revisedFloatAnchors(floats) {
  let anchors;
  for (let float of floats ?? []) {
    if (!float.revision) continue;
    anchors ??= /* @__PURE__ */ new Map();
    let offsets = anchors.get(float.blockId) ?? [];
    offsets.push(float.revision.anchorOffset), anchors.set(float.blockId, offsets);
  }
  return anchors;
}
function holdsRevisedAnchor(line, blockId, anchors) {
  let offsets = anchors?.get(blockId);
  return offsets ? offsets.some(
    (offset) => offset >= line.sourceStart && (offset < line.sourceEnd || line.sourceStart === line.sourceEnd)
  ) : false;
}

// src/docx/print-layout.ts
function leaderElement(fragment, media, originXPx) {
  let el = document.createElement("span");
  styleFragment(el, { ...fragment, text: "" }, media), el.classList.add("dve-print-leader");
  let scale = effectiveTextScalePercent(fragment.textScalePercent) / 100;
  if (el.style.width = `${fragment.widthPx / scale}px`, el.style.overflow = "hidden", leaderCharacter(fragment.leader)) {
    let sizePt = runFontSizePt(fragment.fontSizePt, !!fragment.script), font = {
      family: fragment.fontFamily ?? DEFAULT_FONT_FAMILY,
      sizePx: sizePt * 96 / 72,
      ...fragment.fontFallback ? { fallback: fragment.fontFallback } : {},
      ...fragment.bold ? { bold: true } : {},
      ...fragment.italic ? { italic: true } : {}
    }, run = media.measurer && tabLeaderRun(
      media.measurer,
      fragment.leader,
      fragment.widthPx,
      font,
      originXPx,
      fragment.xPx,
      fragment.leaderPreviousStopPx,
      scale * 100,
      fragment.characterSpacingPx
    );
    if (run)
      return el.style.left = `${run.xPx}px`, el.style.width = `${run.widthPx / scale}px`, el.textContent = run.text, el.style.letterSpacing = `${run.advancePx / scale - media.measurer.widthOf(leaderCharacter(fragment.leader), font)}px`, el;
    el.style.textAlign = "right", el.textContent = leaderCharacter(fragment.leader).repeat(
      Math.ceil(fragment.widthPx / (scale * font.sizePx * 0.25)) + 1
    ), el.style.direction = "rtl";
  } else
    el.classList.remove("dve-print-text"), el.style.height = "1em", el.style.borderBottom = "2px solid currentColor";
  return el;
}
function styleFragment(el, fragment, media) {
  el.style.position = "absolute", el.style.left = `${fragment.xPx}px`, el.style.whiteSpace = "pre", fragment.bold && (el.style.fontWeight = "700");
  let syntheticItalic = usesSyntheticItalic(fragment.fontFamily, fragment.bold, fragment.italic);
  fragment.italic && !syntheticItalic && (el.style.fontStyle = "italic"), el.style.fontFamily = cssFontStack(fragment.fontFamily, fragment.fontFallback), fragment.emphasis && (el.style.cssText += `;${emphasisStyle(fragment.emphasis)}`), el.style.fontSize = `${runFontSizePt(fragment.fontSizePt, !!fragment.script)}pt`;
  let scale = effectiveTextScalePercent(fragment.textScalePercent) / 100;
  if (fragment.text || (el.style.width = `${fragment.widthPx / scale}px`), (scale !== 1 || syntheticItalic) && (el.style.transform = [
    scale !== 1 ? `scaleX(${scale})` : "",
    syntheticItalic ? "skewX(-18.435deg)" : ""
  ].filter(Boolean).join(" "), el.style.transformOrigin = syntheticItalic ? "left var(--dve-print-baseline, center)" : "left center"), fragment.characterSpacingPx !== void 0 && (el.style.letterSpacing = `${fragment.characterSpacingPx / scale}px`), fragment.kerningThresholdPt !== void 0 && (el.style.fontKerning = fragment.kerningThresholdPt > 0 && (fragment.fontSizePt ?? DEFAULT_FONT_SIZE_PT) >= fragment.kerningThresholdPt ? "normal" : "none"), fragment.topPx !== void 0 && (el.style.top = `${fragment.topPx}px`), fragment.boxHeightPx !== void 0) {
    let baseline = fragment.contentControlTag ? void 0 : textBaseline(fragment, media);
    baseline === void 0 ? el.style.lineHeight = `${fragment.boxHeightPx}px` : (el.classList.add("dve-print-text"), el.style.height = `${fragment.boxHeightPx}px`, el.style.setProperty("--dve-print-baseline", `${baseline}px`));
  }
  fragment.reviewStyle ? markRevisedText(el, fragment.reviewStyle) : fragment.color && (el.style.color = fragment.color), fragment.background && (el.style.backgroundColor = fragment.background), fragment.textEffects && (el.style.cssText += `;${textEffectStyle(fragment.textEffects)}`), fragment.mergeField && (el.dataset.mergeField = ""), el.style.fontVariantLigatures = ligatureCss(fragment.ligatures ?? "none");
  let lines = [
    (fragment.underline || fragment.reviewStyle && "underline" in fragment.reviewStyle) && "underline",
    (fragment.strike || fragment.reviewStyle && "strike" in fragment.reviewStyle) && "line-through"
  ].filter(Boolean);
  lines.length && (el.style.textDecorationLine = lines.join(" ")), fragment.underlineColor && !fragment.strike && !fragment.reviewStyle && (el.style.textDecorationColor = fragment.underlineColor), fragment.doubleStrike && !fragment.underline && (el.style.textDecorationStyle = "double"), fragment.bidiDirection && (el.dir = fragment.bidiDirection), fragment.bidiOverride && (el.style.unicodeBidi = "bidi-override"), fragment.smallCaps && fragment.text ? appendSmallCaps(el, fragment.text, runFontSizePt(fragment.fontSizePt, !!fragment.script)) : el.textContent = fragment.text;
}
function textBaseline(fragment, media) {
  if (!media.measurer || fragment.boxHeightPx === void 0) return;
  let sizePt = runFontSizePt(fragment.fontSizePt, !!fragment.script), { ascent, descent } = fontMetrics(media.measurer, {
    family: fragment.fontFamily ?? DEFAULT_FONT_FAMILY,
    sizePx: sizePt * 96 / 72,
    ...fragment.fontFallback ? { fallback: fragment.fontFallback } : {},
    ...fragment.bold ? { bold: true } : {},
    ...fragment.italic ? { italic: true } : {}
  });
  return (fragment.boxHeightPx - ascent - descent) / 2 + ascent;
}
function renderLine(line, blockId, hitboxes, media, originXPx) {
  let lineEl = document.createElement("div");
  lineEl.className = "dve-print-line", (line.fragments.some((fragment) => fragment.reviewStyle) || holdsRevisedAnchor(line, blockId, media.revisedAnchors)) && (lineEl.classList.add("dve-print-line-revised"), lineEl.style.setProperty(
    "--dve-change-bar-left",
    String(Math.max(2, originXPx - 24) - originXPx) + "px"
  )), lineEl.dataset.blockId = blockId, lineEl.dataset.sourceStart = String(line.sourceStart), lineEl.dataset.sourceEnd = String(line.sourceEnd), lineEl.style.top = `${line.yPx}px`, lineEl.style.height = `${line.heightPx}px`, line.baselinePx !== void 0 && (lineEl.dataset.baseline = String(line.baselinePx));
  let fragments = [];
  for (let fragment of line.fragments) {
    if (fragment.object) {
      let { object } = fragment, frame = object.inlinePictureFrame, shift = frame?.sideways ? (object.widthPx - object.heightPx) / 2 : 0, left = fragment.xPx + (frame?.left ?? 0) - shift, picture = printPicture(object, media, originXPx + left);
      fragment.color && (picture.style.color = fragment.color), fragment.reviewStyle && markRevisedDrawing(picture, fragment.reviewStyle), fragment.object.formCheckbox && fragment.background && (picture.style.backgroundColor = fragment.background), picture.style.left = `${left}px`, picture.style.top = `${(fragment.topPx ?? 0) + shift}px`, picture.dataset.sourceStart = String(fragment.sourceStart ?? 0), picture.dataset.sourceEnd = String(fragment.sourceEnd ?? 0), lineEl.append(picture), fragments.push({ element: picture, fragment });
      continue;
    }
    if (fragment.leader) {
      let leader = leaderElement(fragment, media, originXPx);
      leader.dataset.sourceStart = String(fragment.sourceStart ?? 0), leader.dataset.sourceEnd = String(fragment.sourceEnd ?? 0), lineEl.append(leader), fragments.push({ element: leader, fragment });
      continue;
    }
    if (!fragment.text && fragment.widthPx === 0) continue;
    let span = document.createElement("span");
    styleFragment(span, fragment, media), fragment.contentControlTag && (span.className = "dve-print-content-control-tag", span.dataset.tagEdge = fragment.contentControlTag, span.setAttribute("aria-hidden", "true"), span.style.width = `${fragment.widthPx}px`, fragment.boxHeightPx !== void 0 && (span.style.height = `${fragment.boxHeightPx}px`), paintPrintContentControlTag(span, fragment)), span.dataset.sourceStart = String(fragment.sourceStart ?? 0), span.dataset.sourceEnd = String(fragment.sourceEnd ?? 0), lineEl.append(span), fragments.push({ element: span, fragment });
  }
  return hitboxes.push({
    element: lineEl,
    blockId,
    sourceStart: line.sourceStart,
    sourceEnd: line.sourceEnd,
    fragments
  }), lineEl;
}
var cssEdge = (frame, side) => {
  let line = frame.borders?.[side];
  return line && !line.compound ? line.widthPx : 0;
};
function paragraphFrame(frame, boxHeightPx) {
  let el = document.createElement("div");
  el.className = "dve-print-paragraph-frame";
  let { topPx, heightPx } = paragraphFrameBounds(frame, boxHeightPx);
  Object.assign(el.style, {
    left: `${frame.leftPx}px`,
    ...topPx ? { top: `${topPx}px` } : {},
    width: `${frame.widthPx}px`,
    height: `${heightPx}px`
  }), frame.shading && (el.style.background = frame.shading);
  for (let rect of paragraphShadowRects(frame, heightPx)) {
    let shadow = document.createElement("div");
    shadow.className = "dve-print-paragraph-shadow", Object.assign(shadow.style, {
      // Absolute children use the padding box, inside the frame's own CSS borders.
      left: `${rect.xPx - cssEdge(frame, "left")}px`,
      top: `${rect.yPx - cssEdge(frame, "top")}px`,
      width: `${rect.widthPx}px`,
      height: `${rect.heightPx}px`,
      backgroundColor: rect.color
    }), el.append(shadow);
  }
  for (let side of ["top", "right", "bottom", "left"]) {
    let line = frame.borders?.[side];
    if (!line) continue;
    if (!line.compound) {
      el.style.setProperty(`border-${side}`, `${line.widthPx}px ${line.style} ${line.color}`);
      continue;
    }
    let horizontal = side === "top" || side === "bottom";
    for (let band of paragraphBorderBands(line)) {
      let stroke = document.createElement("div");
      stroke.className = "dve-print-paragraph-border-band", stroke.style.position = "absolute", stroke.style.backgroundColor = line.color;
      let far = side === "bottom" || side === "right";
      stroke.style[side] = `${far ? line.widthPx - band.offsetPx - band.widthPx : band.offsetPx}px`, stroke.style[horizontal ? "height" : "width"] = `${band.widthPx}px`;
      for (let edge of horizontal ? ["left", "right"] : ["top", "bottom"]) {
        let adjacent = frame.borders?.[edge];
        stroke.style[edge] = `${adjacent && !adjacent.compound ? -adjacent.widthPx : 0}px`;
      }
      el.append(stroke);
    }
  }
  return el;
}
function renderStoryBlocks(blocks, media, widthPx, originXPx = 0) {
  return blocks.map((box) => renderBlock(box, [], media, widthPx, originXPx));
}
function renderBlock(box, hitboxes, media, columnWidthPx, originXPx = 0) {
  if (box.kind === "paragraph") {
    let el = document.createElement("div");
    el.className = "dve-print-block", el.style.top = `${box.yPx}px`, el.style.height = `${box.heightPx}px`, box.xPx !== void 0 && (el.style.left = `${box.xPx}px`), box.widthPx !== void 0 && (el.style.width = `${box.widthPx}px`), box.nested && (el.dataset.nested = "true");
    let readOnly = box.readOnly || media.readOnlyParagraphs?.has(box.blockId);
    readOnly && (el.dataset.readOnly = "true", el.title = "Read-only content"), box.frame && el.append(paragraphFrame(box.frame, box.heightPx));
    let paragraphX = originXPx + (box.xPx ?? 0);
    for (let line of box.lines)
      el.append(renderLine(line, box.blockId, readOnly ? [] : hitboxes, media, paragraphX));
    return el;
  }
  return renderTable(
    box,
    columnWidthPx,
    (paragraph, contentXPx) => renderBlock(paragraph, hitboxes, media, columnWidthPx, contentXPx),
    originXPx
  );
}
function footnoteArea(page, hitboxes, media) {
  let notes = page.footnotes ?? [], heightPx = page.footnoteHeightPx ?? notes.reduce((sum, note) => sum + note.heightPx, 0), widthPx = page.widthPx - page.marginLeftPx - page.marginRightPx, area = document.createElement("div");
  area.className = "dve-print-footnotes", area.setAttribute("aria-label", "Footnotes"), Object.assign(area.style, {
    left: `${page.marginLeftPx}px`,
    width: `${widthPx}px`,
    top: `${page.heightPx - page.marginBottomPx - footnoteTrailingPx(page) - heightPx}px`,
    height: `${heightPx}px`
  });
  let appendSeparator = (story, x, y, width, continued) => {
    let separator = document.createElement("div");
    if (story) {
      separator.className = "dve-print-custom-footnote-separator", Object.assign(separator.style, {
        position: "absolute",
        left: `${x}px`,
        top: `${y - story.heightPx}px`,
        width: `${width}px`,
        height: `${story.heightPx}px`
      });
      for (let paragraph of story.paragraphs)
        separator.append(renderBlock(paragraph, [], media, width, x + page.marginLeftPx));
    } else
      separator.className = "dve-print-footnote-separator", continued && separator.classList.add("dve-print-footnote-continuation-separator"), Object.assign(separator.style, {
        left: `${x}px`,
        top: `${y - 7}px`,
        width: `${continued ? width : Math.min(192, width)}px`
      });
    area.append(separator);
  };
  if (page.footnoteColumnAreas)
    for (let column of page.footnoteColumnAreas)
      appendSeparator(column.separator, column.xPx, column.yPx, column.widthPx, column.continued);
  else
    appendSeparator(
      page.footnoteSeparator,
      0,
      0,
      widthPx,
      notes.some((note) => note.continued)
    );
  for (let note of notes) {
    let noteEl = document.createElement("div");
    noteEl.className = "dve-print-footnote", noteEl.dataset.noteId = note.id, note.continued && (noteEl.dataset.continued = "true"), Object.assign(noteEl.style, {
      left: `${note.xPx ?? 0}px`,
      width: `${note.widthPx ?? widthPx}px`,
      top: `${note.yPx}px`,
      height: `${note.heightPx}px`
    });
    for (let block of note.blocks ?? note.paragraphs)
      noteEl.append(
        renderBlock(
          block,
          hitboxes,
          media,
          note.widthPx ?? widthPx,
          page.marginLeftPx + (note.xPx ?? 0)
        )
      );
    area.append(noteEl);
  }
  return area;
}
function printPicture(object, media, originXPx = 0, originYPx = 0) {
  return pictureElement(
    object,
    media.pictureUrl,
    media.model,
    (layout, color) => textBoxLayer(
      layout,
      color,
      (block, widthPx, boxXPx) => renderBlock(block, [], media, widthPx, boxXPx),
      originXPx,
      originYPx
    )
  );
}
function renderPrintLayout(result, pictureUrl, options = {}) {
  let container = document.createElement("div");
  container.className = "dve-print-pages";
  let hits = /* @__PURE__ */ new Map(), window = new PrintPageWindow(container, options.virtual ?? false), previousPages = [], plainPages = /* @__PURE__ */ new WeakMap();
  function canReusePlainPage(page) {
    let plain = plainPages.get(page);
    return plain === void 0 && (plain = !page.floats?.length && !page.footnotes?.length && page.columns.every(
      (column) => column.blocks.every(
        (block) => block.kind === "paragraph" && block.lines.every((line) => line.fragments.every((fragment) => !fragment.object))
      )
    ), plainPages.set(page, plain)), plain;
  }
  let update = (result2, options2) => {
    let media = {
      pictureUrl,
      model: options2.model,
      measurer: options2.measurer,
      readOnlyParagraphs: options2.readOnlyParagraphs
    }, counter = { next: 1, section: -1 };
    result2.pages.forEach((page, pageIndex) => {
      let existing = window.sheet(pageIndex);
      if (existing && options2.reusePlainPages && page === previousPages[pageIndex] && canReusePlainPage(page))
        return;
      let sheet = existing ?? document.createElement("div");
      sheet.className = "dve-print-page", sheet.dataset.pageIndex = String(pageIndex), sheet.style.width = `${page.widthPx}px`, sheet.style.height = `${page.heightPx}px`;
      let labels = options2.lineNumbers ? pageLineNumberMarks(
        page,
        options2.lineNumbers,
        counter,
        options2.suppressedLineNumberParagraphs
      ).map(lineNumberLabel) : [], draw = () => {
        let hitboxes = [], revisedAnchors = revisedFloatAnchors(page.floats), pageMedia = revisedAnchors ? { ...media, revisedAnchors } : media, borders = options2.pageBorders?.[page.sectionIndex], borderBox = borders ? pageBorderBox(page, borders) : null;
        borderBox && sheet.append(borderBox);
        for (let column of page.columns) {
          let previous = page.columns[page.columns.indexOf(column) - 1];
          if ((column.separator ?? page.columnSeparator) && previous && (previous.sectionIndex ?? page.sectionIndex) === (column.sectionIndex ?? page.sectionIndex)) {
            let rule = document.createElement("div");
            rule.className = "dve-print-column-rule", Object.assign(rule.style, {
              position: "absolute",
              left: `${page.marginLeftPx + (previous.xPx + previous.widthPx + column.xPx) / 2}px`,
              top: `${page.marginTopPx + (column.startYPx ?? 0)}px`,
              height: `${(column.endYPx ?? page.heightPx - page.marginTopPx - page.marginBottomPx) - (column.startYPx ?? 0)}px`,
              borderLeft: "1px solid currentColor"
            }), sheet.append(rule);
          }
          let columnEl = document.createElement("div");
          columnEl.className = "dve-print-column", columnEl.style.top = `${page.marginTopPx}px`, columnEl.style.left = `${page.marginLeftPx + column.xPx}px`, columnEl.style.width = `${column.widthPx}px`, columnEl.style.height = `${page.heightPx - page.marginTopPx - page.marginBottomPx}px`;
          for (let block of column.blocks)
            columnEl.append(
              renderBlock(
                block,
                hitboxes,
                pageMedia,
                column.widthPx,
                page.marginLeftPx + column.xPx
              )
            );
          sheet.append(columnEl);
        }
        page.footnotes?.length && sheet.append(footnoteArea(page, hitboxes, media));
        for (let float of page.floats ?? []) {
          let picture = printPicture(float, media, float.xPx, float.yPx);
          picture.classList.add("dve-print-float"), picture.dataset.blockId = float.blockId, picture.dataset.floatIndex = String(float.index), picture.dataset.originX = String(float.originXPx), picture.dataset.originY = String(float.originYPx), float.behindText && picture.classList.add("dve-print-float-behind"), float.revision && markRevisedDrawing(picture, float.revision.style), picture.style.left = `${float.xPx}px`, picture.style.top = `${float.yPx}px`, sheet.append(picture);
        }
        sheet.append(...labels), options2.onPageRender?.(sheet, pageIndex);
        for (let hit of hitboxes) hits.set(hit.element, hit);
        return () => {
          for (let hit of hitboxes) hits.delete(hit.element);
        };
      };
      existing ? window.update(pageIndex, draw) : window.add(sheet, draw);
    }), window.resize(result2.pages.length, options2.virtual ?? false), previousPages = result2.pages, options2.deferInitialShow || window.show(0);
  };
  return update(result, options), {
    element: container,
    get pageCount() {
      return previousPages.length;
    },
    update,
    dispose() {
      window.resize(0, false), container.remove();
    },
    showPages: (center, pinned) => window.show(center, pinned),
    renderAll: () => window.all(),
    pageSnapshot: (index) => window.snapshot(index),
    resolveClick(target, clientX) {
      let line = target.closest(".dve-print-line"), hit = line ? hits.get(line) : void 0;
      if (!hit) return null;
      let precise = resolveFragmentClick(hit.fragments, clientX);
      if (precise !== void 0) return { blockId: hit.blockId, offset: precise };
      let rect = hit.element.getBoundingClientRect(), ratio = rect.width > 0 ? Math.min(1, Math.max(0, (clientX - rect.left) / rect.width)) : 0, span = Math.max(0, hit.sourceEnd - hit.sourceStart), offset = hit.sourceStart + Math.round(span * ratio);
      return { blockId: hit.blockId, offset };
    }
  };
}
var WASHOUT_FILTER = WASHOUT_CSS_FILTER;
function pictureWatermarkElement(spec, page, url) {
  let widthPx = spec.widthPt * 4 / 3, heightPx = spec.heightPt * 4 / 3, left = page.marginLeftPx ?? 0, top = page.marginTopPx ?? 0, areaWidth = page.widthPx - left - (page.marginRightPx ?? 0), areaHeight = page.heightPx - top - (page.marginBottomPx ?? 0), layer = document.createElement(url ? "img" : "div");
  return url ? layer.src = url : layer.classList.add("dve-print-picture-missing"), layer.className = `${layer.className} dve-print-watermark dve-print-watermark-picture`.trim(), layer.setAttribute("aria-hidden", "true"), url && (layer.alt = ""), Object.assign(layer.style, {
    position: "absolute",
    left: `${left + (areaWidth - widthPx) / 2}px`,
    top: `${top + (areaHeight - heightPx) / 2}px`,
    width: `${widthPx}px`,
    height: `${heightPx}px`,
    pointerEvents: "none",
    userSelect: "none",
    WebkitUserSelect: "none",
    zIndex: "0",
    ...spec.washout ? { filter: WASHOUT_FILTER } : {}
  }), layer;
}
function headerFooterElement(kind) {
  let element = document.createElement("div");
  return element.className = `dve-print-${kind}`, element.setAttribute("aria-label", kind === "header" ? "Header" : "Footer"), element;
}
function watermarkElement(content, page, reviewDisplayMode = "all", pictureUrl) {
  let image = content.blocks.flatMap((block) => block.type === "paragraph" ? block.runs : []).find(
    (run) => !isRunHiddenForReview(run, reviewDisplayMode) && (run.image?.watermark || run.image?.pictureWatermark)
  )?.image, picture = image?.pictureWatermark;
  if (picture)
    return pictureWatermarkElement(
      picture,
      page,
      pictureUrl?.(picture.partName, picture.contentType)
    );
  let spec = image?.watermark;
  if (!spec?.text) return null;
  let chars = Math.max(1, [...spec.text].length), span = Math.min(page.widthPx * (spec.layout === "diagonal" ? 0.78 : 0.7), 560), layer = document.createElement("div");
  return layer.className = "dve-print-watermark", layer.setAttribute("aria-hidden", "true"), layer.textContent = spec.text, Object.assign(layer.style, {
    position: "absolute",
    left: "0",
    top: "0",
    width: `${page.widthPx}px`,
    height: `${page.heightPx}px`,
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    pointerEvents: "none",
    userSelect: "none",
    WebkitUserSelect: "none",
    whiteSpace: "nowrap",
    overflow: "hidden",
    fontSize: `${Math.max(12, Math.min(220, span / (chars * 0.6)))}px`,
    fontWeight: "700",
    color: /^#[0-9a-f]{6}$/i.test(spec.color) ? spec.color : "#c0c0c0",
    opacity: spec.semitransparent ? "0.5" : "1",
    transform: spec.layout === "diagonal" ? "rotate(-45deg)" : "none",
    zIndex: "0",
    ...spec.fontFamily ? { fontFamily: cssFontStack(spec.fontFamily) } : {}
  }), layer;
}
function createPageDecorator(model, pages, now, pictureUrl, reviewDisplayMode, measurer, englishHyphenation) {
  let numbers = pageNumberValues(model, pages), stories = createPageStories(
    model,
    pages,
    measurer,
    {
      reviewDisplayMode,
      refreshPageReferences: true,
      ...englishHyphenation && { englishHyphenation }
    },
    void 0,
    now
  );
  return (sheet, index) => {
    let page = pages[index];
    if (!page) return;
    let section = model.sections?.[page.sectionIndex];
    Object.assign(sheet.dataset, {
      sectionIndex: String(page.sectionIndex),
      headerFooterSlot: headerFooterSlotForPage(model, page, numbers[index] ?? index + 1),
      marginTop: String(page.marginTopPx),
      marginBottom: String(page.marginBottomPx),
      marginLeft: String(page.marginLeftPx),
      marginRight: String(page.marginRightPx),
      headerDistance: String((section?.headerDistanceTwips ?? 720) / 15),
      footerDistance: String((section?.footerDistanceTwips ?? 720) / 15)
    });
    let media = { model, pictureUrl, measurer };
    for (let story of stories(index)) {
      let element = headerFooterElement(story.kind);
      element.style.left = `${story.x}px`, element.style.width = `${story.widthPx}px`, element.style.height = `${story.heightPx}px`, element.style[story.kind === "header" ? "top" : "bottom"] = `${story.distancePx}px`, element.append(...renderStoryBlocks(story.blocks, media, story.widthPx, story.x)), sheet.append(element);
      for (let float of story.floats) {
        let picture = printPicture(float, media, float.xPx, float.yPx);
        picture.classList.add("dve-print-float"), picture.dataset.story = story.kind, float.behindText && picture.classList.add("dve-print-float-behind"), float.revision && markRevisedDrawing(picture, float.revision.style), picture.style.left = `${float.xPx}px`, picture.style.top = `${float.yPx}px`, float.behindText ? element.before(picture) : sheet.append(picture);
      }
      if (story.kind === "header") {
        let mark = watermarkElement(story.content, page, reviewDisplayMode, pictureUrl);
        mark && sheet.prepend(mark);
      }
    }
  };
}

export { addRevisionClasses, createPageDecorator, headerFooterElement, pictureTransformCss, renderPrintLayout };
