'use strict';

var chunkRW3O45XF_cjs = require('./chunk-RW3O45XF.cjs');
var chunkYCZ6I3OF_cjs = require('./chunk-YCZ6I3OF.cjs');
var chunkSAW5MK3X_cjs = require('./chunk-SAW5MK3X.cjs');
var chunkTQCABOK2_cjs = require('./chunk-TQCABOK2.cjs');
var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');
var chunk2UF7LPUU_cjs = require('./chunk-2UF7LPUU.cjs');
var chunkIRNHCNLL_cjs = require('./chunk-IRNHCNLL.cjs');
var chunkYLDAB7ZK_cjs = require('./chunk-YLDAB7ZK.cjs');
var chunk6LJ6INEY_cjs = require('./chunk-6LJ6INEY.cjs');
var chunkNTXHQHCS_cjs = require('./chunk-NTXHQHCS.cjs');
var chunkLPX27W27_cjs = require('./chunk-LPX27W27.cjs');
var chunk23WEOWLT_cjs = require('./chunk-23WEOWLT.cjs');
var chunkKCPJIUXR_cjs = require('./chunk-KCPJIUXR.cjs');
var chunkFI2ATACZ_cjs = require('./chunk-FI2ATACZ.cjs');
var chunk3CYWRMYZ_cjs = require('./chunk-3CYWRMYZ.cjs');
var chunkT4QQARNZ_cjs = require('./chunk-T4QQARNZ.cjs');
var pptx = require('ooxml-core/pptx');

// src/pptx/dom/chart-engine.ts
var STATE = /* @__PURE__ */ Symbol.for("ooxml-ui.pptx.chart-engine");
function state() {
  const scope = globalThis;
  scope[STATE] ??= { listeners: /* @__PURE__ */ new Set() };
  return scope[STATE];
}
function pptxChartEngine() {
  return state().engine;
}
function loadPptxChartEngine() {
  const current = state();
  if (current.engine) return Promise.resolve(current.engine);
  current.loading ??= import('./chart-engine-entry-RSNYT6OZ.cjs').then(
    (engine) => {
      current.engine = engine;
      current.loading = void 0;
      for (const listener of [...current.listeners]) listener(engine);
      return engine;
    },
    (error) => {
      current.loading = void 0;
      throw error;
    }
  );
  return current.loading;
}
function onPptxChartEngine(listener) {
  const { listeners } = state();
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}
function hasPptxCharts(elements) {
  if (!elements) return false;
  for (const element of elements) {
    if (element.type === "chart") return true;
    if (element.type === "group" && hasPptxCharts(element.children)) return true;
  }
  return false;
}
function deckHasPptxCharts(slides, templates) {
  for (const slide of slides) if (hasPptxCharts(slide.elements)) return true;
  for (const elements of templates ?? []) if (hasPptxCharts(elements)) return true;
  return false;
}
var renderLazyChartElement = (element, zIndex, context) => {
  const engine = pptxChartEngine();
  if (engine) return engine.renderChartElement(element, zIndex, context);
  if (element.type !== "chart") return null;
  loadPptxChartEngine().catch(() => void 0);
  const frame = chunkSAW5MK3X_cjs.createEl(
    context.document,
    "div",
    "pptxv-element pptxv-chart",
    chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
  );
  frame.dataset.elementId = element.id;
  frame.dataset.chartPending = "true";
  return frame;
};
function merge3dStyle(base, computed) {
  if (!computed) {
    return;
  }
  const shadows = [base["boxShadow"], computed.extrusionBoxShadow, computed.boxShadow].filter((s) => s !== void 0 && s !== "").map(String);
  if (shadows.length > 0) {
    base["boxShadow"] = shadows.join(", ");
  }
  if (computed.transform) {
    base["transform"] = base["transform"] ? `${String(base["transform"])} ${computed.transform}` : computed.transform;
  }
  if (computed.perspective) {
    base["perspective"] = computed.perspective;
  }
  if (computed.perspectiveOrigin) {
    base["perspectiveOrigin"] = computed.perspectiveOrigin;
  }
  if (computed.transformOrigin) {
    base["transformOrigin"] = computed.transformOrigin;
  }
  if (computed.transformStyle) {
    base["transformStyle"] = computed.transformStyle;
  }
  if (computed.willChange) {
    base["willChange"] = computed.willChange;
  }
  if (computed.filter) {
    base["filter"] = base["filter"] ? `${String(base["filter"])} ${computed.filter}` : computed.filter;
  }
  if (computed.backgroundImage) {
    base["backgroundImage"] = base["backgroundImage"] ? `${computed.backgroundImage}, ${String(base["backgroundImage"])}` : computed.backgroundImage;
  }
  if (computed.background && base["background"] === void 0) {
    base["background"] = computed.background;
  }
  if (computed.opacity !== void 0 && base["opacity"] === void 0) {
    base["opacity"] = computed.opacity;
  }
}
function getShapeFillStrokeStyle(el, animatesFill, animatesStroke) {
  const frame = chunkYKJD2CKV_cjs.getFrameEffectStyle(el);
  if (frame) {
    return { ...frame };
  }
  if (!pptx.hasShapeProperties(el)) {
    return {};
  }
  const ss = el.shapeStyle;
  const style = {};
  if (ss) {
    const fill = animatesFill ? void 0 : chunk23WEOWLT_cjs.getComputedFillStyle(el);
    for (const [key, value] of Object.entries(fill ?? {})) {
      if (value !== void 0) {
        style[key] = value;
      }
    }
    const stroke = chunk23WEOWLT_cjs.getComputedStrokeStyle(el);
    if (stroke.borderWidth > 0) {
      if (animatesStroke) {
        style["borderWidth"] = stroke.cssBorderWidth;
        style["borderStyle"] = stroke.borderStyle ?? "solid";
      } else {
        style["border"] = stroke.border ?? "";
      }
    }
    if (stroke.strokeLinejoin) {
      style["strokeLinejoin"] = stroke.strokeLinejoin;
    }
    if (stroke.strokeLinecap) {
      style["strokeLinecap"] = stroke.strokeLinecap;
    }
    if (stroke.strokeMiterlimit !== void 0) {
      style["strokeMiterlimit"] = stroke.strokeMiterlimit;
    }
  }
  const fx = chunk23WEOWLT_cjs.getComputedEffectStyle(el);
  if (fx.boxShadow) {
    style["boxShadow"] = fx.boxShadow;
  }
  if (fx.filter) {
    style["filter"] = fx.filter;
  }
  if (fx.mixBlendMode) {
    style["mixBlendMode"] = fx.mixBlendMode;
  }
  if (fx.opacity !== void 0) {
    const elementOpacity = typeof el.opacity === "number" ? el.opacity : 1;
    style["opacity"] = elementOpacity * fx.opacity;
  }
  if (fx.overflowVisible) {
    style["overflow"] = "visible";
  }
  merge3dStyle(style, chunkYKJD2CKV_cjs.getComputed3dStyle(el));
  if (chunkYKJD2CKV_cjs.passesClicksThroughBox(el)) {
    style["pointerEvents"] = "none";
  }
  const geometry = chunkYKJD2CKV_cjs.resolveShapeGeometry(el);
  switch (geometry.kind) {
    case "bare":
      style["backgroundColor"] = "transparent";
      style["border"] = "none";
      return style;
    case "strokeOnly":
      style["backgroundColor"] = "transparent";
      delete style["backgroundImage"];
      style["border"] = "none";
      return style;
    case "borderRadius":
      style["borderRadius"] = geometry.radius;
      return style;
    case "clipPath":
      style["clipPath"] = geometry.clipPath;
      return style;
    case "lineEdge":
      style["backgroundColor"] = "transparent";
      style["border"] = "none";
      style["borderTop"] = chunkFI2ATACZ_cjs.screenBorder(
        geometry.strokeWidth,
        chunk23WEOWLT_cjs.getCssBorderDashStyle(el.shapeStyle?.strokeDash),
        el.shapeStyle?.strokeColor ?? chunk23WEOWLT_cjs.DEFAULT_STROKE_COLOR
      );
      return style;
    default:
      return style;
  }
}
function getTextBlockStyle(el) {
  if (!pptx.hasTextProperties(el)) {
    return {};
  }
  const base = chunkYKJD2CKV_cjs.buildTextBlockStyle(el, {
    fallbackColor: chunk23WEOWLT_cjs.DEFAULT_TEXT_COLOR,
    bodyLayout: true,
    pxLengths: true
  });
  const scene3d = chunkYKJD2CKV_cjs.buildTextBody3DSceneStyle(el.textStyle, { width: el.width, height: el.height });
  if (!scene3d) {
    return base;
  }
  const merged = { ...base, ...scene3d };
  const transform = chunkSAW5MK3X_cjs.composeTransforms(base.transform, scene3d.transform);
  if (transform !== void 0) {
    merged.transform = transform;
  }
  return merged;
}

// src/pptx/dom/elements/text-run-content.ts
function appendRunContent(doc, host, run) {
  if (run.findMatch) {
    const mark = chunkSAW5MK3X_cjs.createEl(doc, "mark", void 0, chunkYKJD2CKV_cjs.findMatchMarkStyle(run.findMatch));
    mark.setAttribute(chunkYKJD2CKV_cjs.FIND_MATCH_ATTRIBUTE, run.findMatch);
    host.appendChild(mark);
    appendRunPieces(doc, mark, run);
    return;
  }
  appendRunPieces(doc, host, run);
}
function appendRunPieces(doc, host, run) {
  if (run.tabLines) {
    appendTabLines(doc, host, run.tabLines);
    return;
  }
  const pieces = run.scriptRuns ?? run.underlineWordPieces;
  if (pieces) {
    appendStyledPieces(doc, host, pieces);
    return;
  }
  host.appendChild(doc.createTextNode(run.text));
}
function appendTabLines(doc, host, lines) {
  lines.forEach((line, li) => {
    const lineHost = chunkSAW5MK3X_cjs.createEl(doc, "span", void 0, {
      display: "inline-block",
      whiteSpace: "nowrap"
    });
    for (const piece of line.pieces) {
      if (piece.leaderStyle) {
        const leader = chunkSAW5MK3X_cjs.createEl(doc, "span", void 0, piece.leaderStyle);
        leader.setAttribute("aria-hidden", "true");
        leader.textContent = piece.leaderText ?? "";
        lineHost.appendChild(leader);
      }
      for (const word of piece.words ?? [piece]) {
        const textSpan = chunkSAW5MK3X_cjs.createEl(doc, "span", void 0, word.style);
        if (word.caps) {
          appendStyledPieces(doc, textSpan, word.caps);
        } else {
          textSpan.textContent = word.text;
        }
        lineHost.appendChild(textSpan);
      }
    }
    host.appendChild(lineHost);
    if (li < lines.length - 1) {
      host.appendChild(doc.createElement("br"));
    }
  });
}
function appendStyledPieces(doc, host, pieces) {
  for (const piece of pieces) {
    if (piece.style) {
      const span = chunkSAW5MK3X_cjs.createEl(doc, "span", void 0, piece.style);
      span.textContent = piece.text;
      host.appendChild(span);
    } else {
      host.appendChild(doc.createTextNode(piece.text));
    }
  }
}

// src/pptx/dom/elements/text-block.ts
var NEWLINE_RUN = "\n";
function createRunBaseNode(doc, run) {
  if (run.equation) {
    const host = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-inline-equation", run.style);
    const math = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-equation-math", {
      display: "inline-block",
      verticalAlign: "middle",
      fontFamily: "'Cambria Math', 'STIX Two Math', serif"
    });
    math.innerHTML = chunkYKJD2CKV_cjs.runEquationMathMl(run.equation);
    host.appendChild(math);
    if (run.equation.number) {
      const number = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-equation-number", {
        whiteSpace: "nowrap",
        marginInlineStart: "0.5em"
      });
      number.textContent = `(${run.equation.number})`;
      host.appendChild(number);
    }
    return host;
  }
  if (run.hyperlink && chunkYKJD2CKV_cjs.isRunHyperlinkClickable(run.hyperlink)) {
    const link = chunkSAW5MK3X_cjs.createEl(doc, "a", "pptxv-link", run.style);
    link.setAttribute("data-pptx-hyperlink", run.hyperlink.url);
    link.setAttribute("role", "link");
    link.tabIndex = 0;
    link.style.cursor = "pointer";
    if (run.hyperlink.href) link.setAttribute("href", run.hyperlink.href);
    link.setAttribute("target", run.hyperlink.target ?? "_blank");
    link.setAttribute("rel", run.hyperlink.rel ?? "noopener noreferrer");
    if (run.hyperlink.tooltip) {
      link.setAttribute("title", run.hyperlink.tooltip);
    }
    appendRunContent(doc, link, run);
    return link;
  }
  if (run.ruby) {
    const ruby = doc.createElement("ruby");
    chunkSAW5MK3X_cjs.applyStyleMap(ruby, run.style);
    appendRunContent(doc, ruby, run);
    const openParen = doc.createElement("rp");
    openParen.textContent = "(";
    ruby.appendChild(openParen);
    const annotation = doc.createElement("rt");
    chunkSAW5MK3X_cjs.applyStyleMap(annotation, run.ruby.style);
    annotation.textContent = run.ruby.text;
    ruby.appendChild(annotation);
    const closeParen = doc.createElement("rp");
    closeParen.textContent = ")";
    ruby.appendChild(closeParen);
    return ruby;
  }
  const span = chunkSAW5MK3X_cjs.createEl(doc, "span");
  chunkSAW5MK3X_cjs.applyStyleMap(span, run.style);
  appendRunContent(doc, span, run);
  return span;
}
function createRunNode(doc, run) {
  const base = createRunBaseNode(doc, run);
  if (!run.reflection) {
    return base;
  }
  const wrapper = chunkSAW5MK3X_cjs.createEl(doc, "span", void 0, {
    position: "relative",
    display: "inline-block"
  });
  wrapper.appendChild(base);
  const mirror = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-text-reflection", { ...run.reflection });
  mirror.setAttribute("aria-hidden", "true");
  const mirrorInner = chunkSAW5MK3X_cjs.createEl(doc, "span");
  chunkSAW5MK3X_cjs.applyStyleMap(mirrorInner, run.style);
  appendRunContent(doc, mirrorInner, run);
  mirror.appendChild(mirrorInner);
  wrapper.appendChild(mirror);
  return wrapper;
}
function renderTextBlock(doc, paragraphs, textStyle, build) {
  const block = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-text", textStyle);
  for (const para of paragraphs) {
    const paraStyle = {
      // This paragraph's own `text-align` / BiDi `direction` / kinsoku rules,
      // when it overrides the body's. Spread first so the explicit geometry
      // below always wins.
      ...para.paragraphStyle,
      margin: 0,
      marginLeft: para.marginLeftPx !== void 0 ? `${para.marginLeftPx}px` : 0
    };
    if (para.lineHeight !== void 0) {
      paraStyle.lineHeight = para.lineHeight;
    }
    if (para.spaceBeforePx !== void 0) {
      paraStyle.marginTop = `${para.spaceBeforePx}px`;
    }
    if (para.spaceAfterPx !== void 0) {
      paraStyle.marginBottom = `${para.spaceAfterPx}px`;
    }
    if (para.strutFontSizePx !== void 0) {
      paraStyle.fontSize = `${para.strutFontSizePx}px`;
    }
    const p = chunkSAW5MK3X_cjs.createEl(doc, "p", "pptxv-para", paraStyle);
    if (para.textIndentPx !== void 0) {
      p.style.textIndent = `${para.textIndentPx}px`;
    }
    const picture = para.bulletPicture;
    if (picture?.src) {
      const image = chunkSAW5MK3X_cjs.createEl(doc, "img", "pptxv-bullet-image", {
        width: `${picture.sizePx}px`,
        height: `${picture.sizePx}px`,
        display: "inline-block",
        verticalAlign: "middle",
        marginInlineEnd: "4px",
        objectFit: "contain"
      });
      image.src = picture.src;
      image.alt = picture.accessibleLabel;
      image.setAttribute("draggable", "false");
      p.appendChild(image);
    } else if (para.bulletMarker !== void 0) {
      const bullet = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-bullet");
      chunkSAW5MK3X_cjs.applyStyleMap(bullet, para.bulletStyle);
      if (para.bulletPicture) {
        bullet.setAttribute("aria-label", para.bulletPicture.accessibleLabel);
      }
      bullet.textContent = para.bulletMarker;
      p.appendChild(bullet);
    }
    const spec = build ? chunkYKJD2CKV_cjs.buildTextBuildSpec(
      build.elementId,
      paragraphs.indexOf(para),
      para.runs.filter((run) => run.text !== NEWLINE_RUN).map((run) => ({ text: run.text, style: run.style })),
      build.states
    ) : void 0;
    if (spec && spec.granularity !== "paragraph") {
      for (const span of spec.spans ?? []) {
        const node = chunkSAW5MK3X_cjs.createEl(doc, "span");
        chunkSAW5MK3X_cjs.applyStyleMap(node, { ...span.style ?? {}, ...chunkYKJD2CKV_cjs.textBuildSpanStyle(span) });
        if (span.animId) {
          node.setAttribute("data-anim-id", span.animId);
        }
        node.textContent = span.text;
        p.appendChild(node);
      }
      block.appendChild(p);
      continue;
    }
    let runHost = p;
    if (spec) {
      const wrapper = chunkSAW5MK3X_cjs.createEl(doc, "span");
      chunkSAW5MK3X_cjs.applyStyleMap(wrapper, chunkYKJD2CKV_cjs.textBuildSpanStyle(spec));
      if (spec.animId) {
        wrapper.setAttribute("data-anim-id", spec.animId);
      }
      p.appendChild(wrapper);
      runHost = wrapper;
    }
    for (const run of para.runs) {
      if (run.text === NEWLINE_RUN) {
        runHost.appendChild(doc.createElement("br"));
        continue;
      }
      runHost.appendChild(createRunNode(doc, run));
    }
    if (para.isEmpty) {
      runHost.appendChild(doc.createElement("br"));
    }
    block.appendChild(p);
  }
  return block;
}
var renderConnectorElement = (element, zIndex, context) => {
  const doc = context.document;
  const ss = pptx.hasShapeProperties(element) ? element.shapeStyle : void 0;
  const strokeWidth = Math.max(0, ss?.strokeWidth ?? 2);
  const strokeColor = ss?.strokeColor ?? chunk23WEOWLT_cjs.DEFAULT_STROKE_COLOR;
  const strokeOpacity = ss?.strokeOpacity ?? 1;
  const dashArray = chunkLPX27W27_cjs.buildDashArray(
    ss?.strokeDash,
    strokeWidth,
    ss?.customDashSegments,
    ss?.lineCap
  );
  const w = Math.max(element.width, 1);
  const h = Math.max(element.height, 1);
  const wrapper = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-element pptxv-connector", {
    position: "absolute",
    left: `${element.x}px`,
    top: `${element.y}px`,
    width: `${element.width}px`,
    height: `${element.height}px`,
    zIndex,
    pointerEvents: "none",
    overflow: "visible",
    // Base stroke colour lives on the wrapper (an inherited SVG property) so a
    // `p:animClr` `stroke.color` keyframe applied to this `[data-element-id]`
    // wrapper cascades down to the painted `stroke: inherit` strands below.
    stroke: strokeColor
  });
  wrapper.dataset.elementId = element.id;
  if (element.rotation) {
    wrapper.style.transform = `rotate(${element.rotation}deg)`;
  }
  if (typeof element.opacity === "number") {
    wrapper.style.opacity = String(element.opacity);
  }
  if (element.hidden) {
    wrapper.style.display = "none";
  }
  const lineGlow = chunk23WEOWLT_cjs.getLineGlowFilterCss(ss);
  if (lineGlow) {
    wrapper.style.filter = lineGlow;
  }
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", { width: w, height: h, viewBox: `0 0 ${w} ${h}` });
  svg.setAttribute("style", "overflow:visible;display:block");
  const seed = chunk23WEOWLT_cjs.svgIdToken(element.id);
  const defs = chunkSAW5MK3X_cjs.createSvgEl(doc, "defs");
  const lineShadow = chunk23WEOWLT_cjs.getLineShadowParams(ss);
  const shadowId = lineShadow ? `${seed}-line-shadow` : void 0;
  if (lineShadow && shadowId) {
    const filter = chunkSAW5MK3X_cjs.createSvgEl(doc, "filter", {
      id: shadowId,
      x: "-50%",
      y: "-50%",
      width: "200%",
      height: "200%"
    });
    filter.appendChild(
      chunkSAW5MK3X_cjs.createSvgEl(doc, "feDropShadow", {
        dx: lineShadow.offsetX,
        dy: lineShadow.offsetY,
        stdDeviation: lineShadow.blur / 2,
        "flood-color": lineShadow.color,
        "flood-opacity": lineShadow.opacity
      })
    );
    defs.appendChild(filter);
  }
  const startArrow = chunk23WEOWLT_cjs.normalizeArrow(ss?.connectorStartArrow);
  const endArrow = chunk23WEOWLT_cjs.normalizeArrow(ss?.connectorEndArrow);
  const startMarkerId = startArrow ? `${seed}-start` : void 0;
  const endMarkerId = endArrow ? `${seed}-end` : void 0;
  if (startArrow && startMarkerId) {
    defs.appendChild(
      buildMarker(context, startMarkerId, startArrow, strokeColor, {
        width: ss?.connectorStartArrowWidth,
        length: ss?.connectorStartArrowLength
      })
    );
  }
  if (endArrow && endMarkerId) {
    defs.appendChild(
      buildMarker(context, endMarkerId, endArrow, strokeColor, {
        width: ss?.connectorEndArrowWidth,
        length: ss?.connectorEndArrowLength
      })
    );
  }
  if (defs.childNodes.length > 0) {
    svg.appendChild(defs);
  }
  const compound = ss?.compoundLine;
  const offsets = chunk23WEOWLT_cjs.getCompoundLineOffsets(compound, strokeWidth);
  const widths = chunk23WEOWLT_cjs.getCompoundLineWidths(compound, strokeWidth);
  const shapeType = pptx.hasShapeProperties(element) ? element.shapeType : void 0;
  const usePath = chunk23WEOWLT_cjs.connectorNeedsPath(shapeType) && pptx.hasShapeProperties(element);
  const pathData = usePath ? pptx.getConnectorPathGeometry(element).pathData : void 0;
  const rw = Math.max(element.width, 0);
  const rh = Math.max(element.height, 0);
  const x1 = element.flipHorizontal ? rw : 0;
  const y1 = element.flipVertical ? rh : 0;
  const x2 = element.flipHorizontal ? 0 : rw;
  const y2 = element.flipVertical ? 0 : rh;
  const snapTransform = chunkYKJD2CKV_cjs.connectorSnapTransform(element, !usePath, offsets.length, strokeWidth);
  const hit = chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
    class: "pptxv-connector-hit",
    d: pathData ?? `M${x1},${y1} L${x2},${y2}`,
    fill: "none",
    stroke: "transparent",
    "stroke-width": chunkYKJD2CKV_cjs.connectorHitStrokeWidth(strokeWidth),
    "stroke-linecap": "round",
    "stroke-linejoin": "round"
  });
  hit.style.pointerEvents = "stroke";
  svg.appendChild(hit);
  const cappedD = chunkLPX27W27_cjs.connectorSquareCapPath(
    pathData ?? `M${x1},${y1} L${x2},${y2}`,
    ss,
    strokeWidth,
    offsets.length > 1 || startMarkerId !== void 0 || endMarkerId !== void 0
  );
  const paintD = cappedD ?? pathData;
  offsets.forEach((offset, idx) => {
    const strandWidth = Math.max(widths[idx] ?? strokeWidth, 1);
    const stroke = {
      // Inherit the wrapper's base stroke so a colour animation cascades.
      stroke: "inherit",
      "stroke-width": strandWidth,
      "stroke-opacity": strokeOpacity,
      "stroke-dasharray": dashArray,
      "stroke-linecap": chunk23WEOWLT_cjs.svgLineCap(ss?.lineCap, dashArray !== void 0),
      "marker-start": idx === 0 && startMarkerId ? `url(#${startMarkerId})` : void 0,
      "marker-end": idx === offsets.length - 1 && endMarkerId ? `url(#${endMarkerId})` : void 0,
      filter: shadowId ? `url(#${shadowId})` : void 0
    };
    let node;
    if (paintD !== void 0) {
      node = chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
        d: paintD,
        fill: "none",
        "stroke-linejoin": "round",
        ...stroke
      });
      if (offset !== 0) {
        node.style.transform = `translate(0, ${offset}px)`;
      }
    } else {
      node = chunkSAW5MK3X_cjs.createSvgEl(doc, "line", {
        x1,
        y1: y1 + offset,
        x2,
        y2: y2 + offset,
        ...stroke
      });
    }
    node.setAttribute("data-pptx-line", "");
    node.style.setProperty("stroke-width", chunk23WEOWLT_cjs.connectorStrandScreenWidth(widths, strokeWidth, idx));
    if (snapTransform) {
      node.style.transform = snapTransform;
    }
    svg.appendChild(node);
  });
  wrapper.appendChild(svg);
  appendConnectorLabel(wrapper, element, context);
  return wrapper;
};
function appendConnectorLabel(wrapper, element, context) {
  if (!pptx.hasTextProperties(element)) {
    return;
  }
  const paragraphs = chunkYKJD2CKV_cjs.buildParagraphs(element, context.fieldContext);
  if (!paragraphs.some((paragraph) => paragraph.runs.length > 0)) {
    return;
  }
  const label = renderTextBlock(context.document, paragraphs, {
    ...getTextBlockStyle(element),
    position: "absolute",
    left: "10%",
    top: "50%",
    width: "80%",
    height: "auto",
    transform: "translateY(-50%)",
    textAlign: element.textStyle?.align ?? "center",
    pointerEvents: "none"
  });
  label.classList.add("pptxv-connector-label");
  wrapper.appendChild(label);
}
function buildMarker(context, id, arrow, strokeColor, size) {
  const doc = context.document;
  const shape = chunk23WEOWLT_cjs.markerPath(arrow, size.width, size.length);
  const marker = chunkSAW5MK3X_cjs.createSvgEl(doc, "marker", {
    id,
    viewBox: "0 0 10 10",
    refX: shape.refX,
    refY: 5,
    markerWidth: shape.markerWidth,
    markerHeight: shape.markerHeight,
    orient: "auto-start-reverse",
    markerUnits: "strokeWidth",
    preserveAspectRatio: "none"
  });
  if (shape.shape === "circle") {
    marker.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "circle", { cx: 5, cy: 5, r: 4, fill: strokeColor }));
  } else if (shape.strokeOnly) {
    marker.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "path", { d: shape.d, fill: "none", stroke: strokeColor }));
  } else {
    marker.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "path", { d: shape.d, fill: strokeColor }));
  }
  return marker;
}
var OUTLINE_SVG_STYLE = "position:absolute;inset:0;width:100%;height:100%;min-width:1px;min-height:1px;overflow:visible;pointer-events:none";
function renderShapeFilterDefs(doc, element) {
  const style = chunk23WEOWLT_cjs.getEffectStyleSource(element);
  if (!style) {
    return null;
  }
  const markups = [];
  const duotone = chunk23WEOWLT_cjs.getDuotoneSvgFilter(style, element.id);
  if (duotone) {
    markups.push(duotone.filterMarkup);
  }
  const effectDefs = chunk23WEOWLT_cjs.getShapeEffectFilterDefs(element);
  if (effectDefs) {
    markups.push(effectDefs.filterMarkup);
  }
  const bevelLighting = chunkYKJD2CKV_cjs.getBevelLightingSvgFilter(element);
  if (bevelLighting) {
    markups.push(bevelLighting.filterMarkup);
  }
  if (markups.length === 0) {
    return null;
  }
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", { width: 0, height: 0, "aria-hidden": "true" });
  svg.setAttribute("style", "position:absolute;width:0;height:0;overflow:hidden");
  const defs = chunkSAW5MK3X_cjs.createSvgEl(doc, "defs");
  defs.innerHTML = markups.join("");
  svg.appendChild(defs);
  return svg;
}
function renderShapeFillOverlay(doc, element) {
  if (!pptx.hasShapeProperties(element)) {
    return null;
  }
  const overlay = chunk23WEOWLT_cjs.getComputedEffectStyle(element).fillOverlay;
  if (!overlay) {
    return null;
  }
  const layer = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-fill-overlay", {
    position: "absolute",
    inset: 0,
    background: overlay.color,
    mixBlendMode: overlay.blendMode,
    pointerEvents: "none"
  });
  layer.setAttribute("aria-hidden", "true");
  return layer;
}
function renderReflectionOverlay(doc, element, mediaDataUrls) {
  const wrapperStyle = chunk23WEOWLT_cjs.getComputedEffectStyle(element).reflection;
  if (!wrapperStyle) {
    return null;
  }
  const layer = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-reflection", { ...wrapperStyle });
  layer.setAttribute("aria-hidden", "true");
  layer.appendChild(buildReflectionMirrorContent(doc, element, mediaDataUrls, void 0, true));
  return layer;
}
function renderHollowHitOutline(doc, element) {
  const hit = chunkYKJD2CKV_cjs.buildHollowHitOutline(element);
  if (!hit) {
    return null;
  }
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    "aria-hidden": "true",
    viewBox: chunk23WEOWLT_cjs.strokeOutlineViewBox(element),
    preserveAspectRatio: "none"
  });
  svg.setAttribute("style", OUTLINE_SVG_STYLE);
  const path = chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
    d: hit.d,
    fill: hit.fill,
    stroke: hit.stroke,
    "stroke-width": hit.strokeWidth
  });
  path.setAttribute("style", `pointer-events:${hit.pointerEvents}`);
  svg.appendChild(path);
  if (hit.textCss) {
    const style = chunkSAW5MK3X_cjs.createSvgEl(doc, "style", {});
    style.textContent = hit.textCss;
    svg.appendChild(style);
  }
  return svg;
}
function renderShapeFillLayer(doc, element) {
  const layer = chunkYKJD2CKV_cjs.getSilhouetteFillLayer(element);
  if (!layer) {
    return null;
  }
  const div = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptx-vanilla-silhouette-fill", { ...layer.style });
  div.setAttribute("aria-hidden", "true");
  return div;
}
function renderShapeSubpathFillOverlay(doc, element) {
  const overlay = chunk23WEOWLT_cjs.buildSubpathFillOverlay(element);
  if (!overlay) {
    return null;
  }
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    class: "pptx-vanilla-subpath-fill",
    "aria-hidden": "true",
    viewBox: `0 0 ${overlay.viewBoxWidth} ${overlay.viewBoxHeight}`,
    preserveAspectRatio: "none"
  });
  svg.setAttribute("style", "position:absolute;inset:0;width:100%;height:100%");
  if (overlay.silhouette) {
    svg.setAttribute("data-pptx-silhouette-fill", "");
  }
  for (const paint of overlay.paints) {
    const path = chunkSAW5MK3X_cjs.createSvgEl(doc, "path", { d: paint.d, fill: paint.fill, stroke: "none" });
    svg.appendChild(path);
  }
  return svg;
}
function renderStrokeOutline(doc, element) {
  const outline = chunk23WEOWLT_cjs.buildStrokeOutline(element);
  if (!outline) {
    return null;
  }
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    class: "pptx-vanilla-gradient-outline",
    "data-pptx-outline": "",
    "aria-hidden": "true",
    viewBox: chunk23WEOWLT_cjs.strokeOutlineViewBox(element),
    preserveAspectRatio: "none"
  });
  svg.setAttribute("style", OUTLINE_SVG_STYLE);
  if (outline.paint) {
    const defs = chunkSAW5MK3X_cjs.createSvgEl(doc, "defs");
    if (chunk23WEOWLT_cjs.isPatternPaint(outline.paint)) {
      const pattern = chunkSAW5MK3X_cjs.createSvgEl(doc, "pattern", {
        id: outline.paint.id,
        width: outline.paint.width,
        height: outline.paint.height,
        patternUnits: "userSpaceOnUse"
      });
      const image = chunkSAW5MK3X_cjs.createSvgEl(doc, "image", {
        href: outline.paint.href,
        width: outline.paint.width,
        height: outline.paint.height
      });
      pattern.appendChild(image);
      defs.appendChild(pattern);
    } else {
      defs.innerHTML = chunk23WEOWLT_cjs.svgGradientMarkup(outline.paint);
    }
    svg.appendChild(defs);
  }
  for (const strand of outline.strands) {
    const path = chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
      d: strand.d ?? outline.d,
      fill: "none",
      stroke: outline.stroke,
      "stroke-width": strand.strokeWidth,
      "stroke-linecap": outline.lineCap,
      "stroke-linejoin": outline.lineJoin
    });
    if (outline.dashArray) {
      path.setAttribute("stroke-dasharray", outline.dashArray);
    }
    path.style.setProperty("stroke-width", strand.cssStrokeWidth);
    if (strand.cssTransform) {
      path.style.setProperty("transform", strand.cssTransform);
    }
    if (strand.offset !== 0) {
      path.style.setProperty("transform", `translate(0, ${strand.offset}px)`);
    }
    svg.appendChild(path);
  }
  if (outline.markers) {
    const defs = chunkSAW5MK3X_cjs.createSvgEl(doc, "defs");
    defs.innerHTML = outline.markers.markup;
    svg.prepend(defs);
    const path = svg.querySelector(":scope > path");
    if (path && outline.markers.start) path.setAttribute("marker-start", outline.markers.start);
    if (path && outline.markers.end) path.setAttribute("marker-end", outline.markers.end);
  }
  return svg;
}

// src/pptx/dom/elements/reflection-mirror-content.ts
function applyInheritedFill(node, fill) {
  if (fill.backgroundColor !== void 0) {
    node.style.backgroundColor = fill.backgroundColor;
  }
  if (fill.backgroundImage !== void 0) {
    node.style.backgroundImage = fill.backgroundImage;
  }
  if (fill.backgroundRepeat !== void 0) {
    node.style.backgroundRepeat = fill.backgroundRepeat;
  }
  if (fill.backgroundSize !== void 0) {
    node.style.backgroundSize = fill.backgroundSize;
  }
}
function appendOwnReflection(doc, host, element, mediaDataUrls, suppressOwnReflection) {
  if (suppressOwnReflection) {
    return;
  }
  const wrapperStyle = chunk23WEOWLT_cjs.getComputedEffectStyle(element).reflection;
  if (!wrapperStyle) {
    return;
  }
  const layer = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-reflection", { ...wrapperStyle });
  layer.setAttribute("aria-hidden", "true");
  layer.appendChild(buildReflectionMirrorContent(doc, element, mediaDataUrls, void 0, true));
  host.appendChild(layer);
}
function buildReflectionMirrorContent(doc, element, mediaDataUrls, parentGroupFill, suppressOwnReflection = false) {
  if (element.type === "group") {
    const wrap = chunkSAW5MK3X_cjs.createEl(doc, "div", void 0, {
      position: "relative",
      width: "100%",
      height: "100%",
      // A group paints no fill/outline of its own, but `p:grpSpPr/a:effectLst`
      // DOES carry a shadow/glow/soft-edge for the group's own composite
      // raster (see shared `getComputedEffectStyle`).
      ...getShapeFillStrokeStyle(element)
    });
    const groupFilterDefs = renderShapeFilterDefs(doc, element);
    if (groupFilterDefs) {
      wrap.appendChild(groupFilterDefs);
    }
    const childParentFill = chunkYKJD2CKV_cjs.getGroupChildParentFill(element, parentGroupFill);
    for (const child of element.children ?? []) {
      const childWrap = chunkSAW5MK3X_cjs.createEl(doc, "div", void 0, chunkYKJD2CKV_cjs.getContainerStyle(child, 0));
      childWrap.appendChild(
        buildReflectionMirrorContent(doc, child, mediaDataUrls, childParentFill)
      );
      wrap.appendChild(childWrap);
    }
    appendOwnReflection(doc, wrap, element, mediaDataUrls, suppressOwnReflection);
    return wrap;
  }
  const box = chunkSAW5MK3X_cjs.createEl(doc, "div", void 0, {
    width: "100%",
    height: "100%",
    ...getShapeFillStrokeStyle(element)
  });
  const inheritedFill = chunkYKJD2CKV_cjs.resolveGroupChildFill(element, parentGroupFill);
  if (inheritedFill) {
    applyInheritedFill(box, inheritedFill);
  }
  const fillLayer = renderShapeFillLayer(doc, element);
  if (fillLayer) {
    box.appendChild(fillLayer);
  }
  const subpathFill = renderShapeSubpathFillOverlay(doc, element);
  if (subpathFill) {
    box.appendChild(subpathFill);
  }
  const filterDefs = renderShapeFilterDefs(doc, element);
  if (filterDefs) {
    box.appendChild(filterDefs);
  }
  const fillOverlay = renderShapeFillOverlay(doc, element);
  if (fillOverlay) {
    box.appendChild(fillOverlay);
  }
  const gradientOutline = renderStrokeOutline(doc, element);
  if (gradientOutline) {
    box.appendChild(gradientOutline);
  }
  if (pptx.isImageLikeElement(element)) {
    const src = chunkYKJD2CKV_cjs.getImageSrc(element, new Map(mediaDataUrls));
    if (src) {
      const img = chunkSAW5MK3X_cjs.createEl(doc, "img", void 0, {
        width: "100%",
        height: "100%",
        ...chunkYKJD2CKV_cjs.getImageFitStyle(element)
      });
      img.setAttribute("src", src);
      img.setAttribute("alt", "");
      img.setAttribute("draggable", "false");
      box.appendChild(img);
    }
    appendOwnReflection(doc, box, element, mediaDataUrls, suppressOwnReflection);
    return box;
  }
  const paragraphs = chunkYKJD2CKV_cjs.buildParagraphs(element);
  const hasText = paragraphs.some((p) => p.runs.length > 0 || p.bulletMarker !== void 0);
  if (hasText) {
    box.appendChild(renderTextBlock(doc, paragraphs, getTextBlockStyle(element)));
  }
  appendOwnReflection(doc, box, element, mediaDataUrls, suppressOwnReflection);
  return box;
}

// src/pptx/dom/elements/group.ts
function applyGroupChildFill(node, fill) {
  if (fill.backgroundColor !== void 0) {
    node.style.backgroundColor = fill.backgroundColor;
  }
  if (fill.backgroundImage !== void 0) {
    node.style.backgroundImage = fill.backgroundImage;
  }
  if (fill.backgroundRepeat !== void 0) {
    node.style.backgroundRepeat = fill.backgroundRepeat;
  }
  if (fill.backgroundSize !== void 0) {
    node.style.backgroundSize = fill.backgroundSize;
  }
}
function indexRenderedNodes(root) {
  const byId = /* @__PURE__ */ new Map();
  for (const node of root.querySelectorAll("[data-element-id]")) {
    const id = node.dataset.elementId;
    if (id !== void 0 && !byId.has(id)) {
      byId.set(id, node);
    }
  }
  return byId;
}
function paintInheritedFill(node, element, parentGroupFill) {
  const inherited = chunkYKJD2CKV_cjs.resolveGroupChildFill(element, parentGroupFill);
  if (inherited) {
    applyGroupChildFill(node, inherited);
  }
  if (element.type !== "group") {
    return;
  }
  const childFill = chunkYKJD2CKV_cjs.getGroupChildParentFill(element, parentGroupFill);
  if (!childFill) {
    return;
  }
  const byId = indexRenderedNodes(node);
  for (const grandchild of element.children) {
    const grandchildNode = byId.get(grandchild.id);
    if (grandchildNode) {
      paintInheritedFill(grandchildNode, grandchild, childFill);
    }
  }
}
var renderGroupElement = (element, zIndex, context) => {
  const el = chunkSAW5MK3X_cjs.createEl(context.document, "div", "pptxv-element pptxv-group", {
    ...chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex),
    // A group paints no fill/outline of its own, but `p:grpSpPr/a:effectLst`
    // DOES carry a shadow/glow/soft-edge for the group's own composite
    // raster (see shared `getComputedEffectStyle`), expressed as `filter` /
    // `overflow` here.
    ...getShapeFillStrokeStyle(element)
  });
  el.dataset.elementId = element.id;
  const filterDefs = renderShapeFilterDefs(context.document, element);
  if (filterDefs) {
    el.appendChild(filterDefs);
  }
  const reflection = renderReflectionOverlay(context.document, element, context.mediaDataUrls);
  if (reflection) {
    el.appendChild(reflection);
  }
  if (element.type === "group" && element.children?.length) {
    const parentGroupFill = chunkYKJD2CKV_cjs.getGroupChildParentFill(element);
    element.children.forEach((child, index) => {
      const childEl = context.renderElement(child, index);
      if (childEl) {
        paintInheritedFill(childEl, child, parentGroupFill);
        el.appendChild(childEl);
      }
    });
  }
  return el;
};

// src/pptx/dom/elements/image.ts
var renderImageElement = (element, zIndex, context) => {
  const doc = context.document;
  const geometry = element.type === "image" || element.type === "picture" ? chunkYKJD2CKV_cjs.resolveShapeGeometry(element) : void 0;
  const geometryClipPath = geometry?.kind === "clipPath" ? geometry.clipPath : void 0;
  const cropShapeClipPath = element.type === "image" || element.type === "picture" ? chunkYKJD2CKV_cjs.getCropShapeClipPath(element.cropShape, element.width, element.height) : void 0;
  const layers = chunkYKJD2CKV_cjs.getPictureFrameLayers(element, {
    overflow: chunkYKJD2CKV_cjs.getImageOverflow(element),
    borderRadius: geometry?.kind === "borderRadius" ? geometry.radius : void 0,
    clipPath: geometryClipPath ?? cropShapeClipPath
  });
  const el = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-element pptxv-image", {
    ...chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex),
    ...layers.box
  });
  el.dataset.elementId = element.id;
  const surface = layers.surface ? chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-image-surface", layers.surface) : el;
  if (surface !== el) {
    el.appendChild(surface);
    const outline = renderStrokeOutline(doc, element);
    if (outline) {
      el.appendChild(outline);
    }
  }
  const src = chunkYKJD2CKV_cjs.getImageSrc(element, new Map(context.mediaDataUrls));
  const cameo = (element.type === "image" || element.type === "picture") && element.liveFeed && (context.interactive || context.presenting) ? doc.createElement("pptx-ui-cameo-preview") : void 0;
  if (cameo) {
    cameo.cameraLabel = context.t("pptx.insert.cameo");
    cameo.unavailableLabel = context.t("pptx.cameo.unavailable");
  }
  if (!src) {
    if (cameo) surface.append(cameo);
    return el;
  }
  const fx = chunkYKJD2CKV_cjs.getComputedImageStyle(element);
  for (const f of fx.svgFilters) {
    const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", { width: 0, height: 0, "aria-hidden": "true" });
    svg.setAttribute("style", "position:absolute;width:0;height:0;overflow:hidden");
    const defs = chunkSAW5MK3X_cjs.createSvgEl(doc, "defs");
    const filter = chunkSAW5MK3X_cjs.createSvgEl(doc, "filter");
    chunkSAW5MK3X_cjs.setSvgAttrs(filter, { id: f.id, "color-interpolation-filters": "sRGB" });
    filter.innerHTML = f.markup;
    defs.appendChild(filter);
    svg.appendChild(defs);
    surface.appendChild(svg);
  }
  const reflection = renderReflectionOverlay(doc, element, context.mediaDataUrls);
  if (cameo) {
    cameo.style.zIndex = "1";
    surface.append(cameo);
  }
  const tiling = chunk23WEOWLT_cjs.getImageTilingStyle(element, chunk23WEOWLT_cjs.getCachedNativeImageSize(src));
  if (tiling) {
    const tile = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-image-tile", tiling);
    if (fx.filter) {
      tile.style.filter = fx.filter;
    }
    if (fx.opacity !== void 0) {
      tile.style.opacity = String(fx.opacity);
    }
    if (!chunk23WEOWLT_cjs.getCachedNativeImageSize(src)) {
      void chunk23WEOWLT_cjs.probeNativeImageSize(src).then((size) => {
        if (size) {
          chunkSAW5MK3X_cjs.applyStyleMap(tile, chunk23WEOWLT_cjs.getImageTilingStyle(element, size) ?? {});
        }
        return void 0;
      });
    }
    surface.appendChild(tile);
    if (reflection) {
      el.appendChild(reflection);
    }
    return el;
  }
  const fit = chunkYKJD2CKV_cjs.getImageFitStyle(element);
  const fillCounterTransform = chunkYKJD2CKV_cjs.getImageFillCounterTransform(element, Boolean(fit.transform));
  const img = chunkSAW5MK3X_cjs.createEl(doc, "img", void 0, {
    ...fit,
    display: "block",
    ...fillCounterTransform ? { transform: fillCounterTransform, transformOrigin: "center" } : {}
  });
  img.src = src;
  img.alt = "";
  img.setAttribute("draggable", "false");
  if (fx.filter) {
    img.style.filter = fx.filter;
  }
  if (fx.opacity !== void 0) {
    img.style.opacity = String(fx.opacity);
  }
  surface.appendChild(img);
  if (element.type === "image" || element.type === "picture") {
    const clrChange = element.imageEffects?.clrChange;
    if (clrChange) {
      void chunkYKJD2CKV_cjs.resolveColorChangedImageSource(src, clrChange).then((resolved) => {
        if (img.src === src || img.getAttribute("src") === src) {
          img.src = resolved;
        }
        return void 0;
      });
    }
    const wash = chunkYKJD2CKV_cjs.getImageColorWashStyle(element.imageEffects?.colorWash);
    if (wash) {
      surface.appendChild(
        chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-image-color-wash", {
          position: "absolute",
          inset: "0",
          pointerEvents: "none",
          backgroundColor: wash.backgroundColor,
          opacity: String(wash.opacity)
        })
      );
    }
  }
  if (reflection) {
    el.appendChild(reflection);
  }
  return el;
};

// src/pptx/dom/elements/placeholder.ts
var renderPlaceholderElement = (element, zIndex, context) => {
  const el = chunkSAW5MK3X_cjs.createEl(
    context.document,
    "div",
    "pptxv-element pptxv-placeholder",
    chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
  );
  el.dataset.elementId = element.id;
  el.dataset.elementType = element.type;
  const label = chunkSAW5MK3X_cjs.createEl(context.document, "div", "pptxv-placeholder-label");
  label.textContent = chunkT4QQARNZ_cjs.keyToLabel(element.type);
  el.appendChild(label);
  return el;
};

// src/pptx/dom/elements/table-editable.ts
var HANDLE_ZONE = 3;
function measureRowBoundaries(table) {
  const trs = [...table.querySelectorAll("tbody > tr")];
  const bounds = [];
  let cumulative = 0;
  trs.forEach((tr, i) => {
    cumulative += tr.offsetHeight;
    if (i < trs.length - 1) {
      bounds.push(cumulative);
    }
  });
  return bounds;
}
function enableTableResize(container, table, element, context) {
  const tableData = element.tableData;
  if (!tableData || !context.onTableResizeColumns && !context.onTableResizeRow) {
    return;
  }
  const rtl = tableData.rtl;
  const doc = container.ownerDocument;
  const win = doc.defaultView;
  if (!win) {
    return;
  }
  let colHandles = [];
  let rowHandles = [];
  function drawHandles() {
    for (const handle of [...colHandles, ...rowHandles]) {
      handle.remove();
    }
    const crossings = chunkYKJD2CKV_cjs.computeTableMergeCrossings(tableData.rows, tableData.columnWidths.length);
    const rowBounds = measureRowBoundaries(table);
    colHandles = chunk2UF7LPUU_cjs.computeColumnBoundaries(tableData.columnWidths, rtl).map((leftPct, i) => {
      const handle = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-table-resize-col", {
        position: "absolute",
        top: "0",
        bottom: "0",
        left: `calc(${leftPct}% - 3px)`,
        width: "6px",
        zIndex: "10",
        pointerEvents: "none"
      });
      const segments = chunkYKJD2CKV_cjs.columnHandleSegments(
        crossings.columns[i] ?? [],
        rowBounds,
        table.offsetHeight
      );
      for (const { top, height } of segments) {
        handle.appendChild(
          chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-table-resize-segment", {
            position: "absolute",
            left: "0",
            right: "0",
            top: `${top}px`,
            height: `${height}px`,
            cursor: "col-resize"
          })
        );
      }
      container.appendChild(handle);
      return handle;
    });
    rowHandles = rowBounds.map((topPx, i) => {
      const handle = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-table-resize-row", {
        position: "absolute",
        left: "0",
        right: "0",
        top: `${topPx - 3}px`,
        height: "6px",
        zIndex: "10",
        pointerEvents: "none"
      });
      const segments = chunkYKJD2CKV_cjs.rowHandleSegments(crossings.rows[i] ?? [], tableData.columnWidths, rtl);
      for (const { leftPct, widthPct } of segments) {
        handle.appendChild(
          chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-table-resize-segment", {
            position: "absolute",
            top: "0",
            bottom: "0",
            left: `${leftPct}%`,
            width: `${widthPct}%`,
            cursor: "row-resize"
          })
        );
      }
      container.appendChild(handle);
      return handle;
    });
  }
  drawHandles();
  win.requestAnimationFrame(drawHandles);
  let drag = null;
  function onMouseMove(event) {
    if (!drag) {
      return;
    }
    event.preventDefault();
    const delta = drag.type === "col" ? event.clientX - drag.startPos : event.clientY - drag.startPos;
    drag.handleEl.style.transform = drag.type === "col" ? `translateX(${delta}px)` : `translateY(${delta}px)`;
  }
  function onMouseUp(event) {
    const active = drag;
    drag = null;
    doc.body.style.cursor = "";
    doc.body.style.userSelect = "";
    doc.body.style.setProperty("-webkit-user-select", "");
    win?.removeEventListener("mousemove", onMouseMove);
    win?.removeEventListener("mouseup", onMouseUp);
    if (!active) {
      return;
    }
    active.handleEl.style.transform = "";
    if (event.clientX !== active.startPos && active.type === "col" && active.initialWidths) {
      const rect = container.getBoundingClientRect();
      const deltaProp = (event.clientX - active.startPos) / (rect.width || 1);
      context.onTableResizeColumns?.(
        element,
        chunk2UF7LPUU_cjs.computeResizedColumnWidths(active.initialWidths, active.index, deltaProp, rtl)
      );
    } else if (event.clientY !== active.startPos && active.type === "row") {
      const deltaY = event.clientY - active.startPos;
      context.onTableResizeRow?.(
        element,
        active.index,
        chunk2UF7LPUU_cjs.computeResizedRowHeight(active.initialRowHeight ?? chunk2UF7LPUU_cjs.DEFAULT_ROW_HEIGHT, deltaY)
      );
    }
    drawHandles();
  }
  container.addEventListener("mousedown", (event) => {
    const rect = container.getBoundingClientRect();
    const localX = event.clientX - rect.left;
    const localY = event.clientY - rect.top;
    const scaleY = chunk2UF7LPUU_cjs.getTableResizeScale(rect.height, container.offsetHeight);
    const crossings = chunkYKJD2CKV_cjs.computeTableMergeCrossings(tableData.rows, tableData.columnWidths.length);
    const rowBounds = measureRowBoundaries(table);
    const colBoundaries = chunk2UF7LPUU_cjs.computeColumnBoundaries(tableData.columnWidths, rtl);
    for (let i = 0; i < colBoundaries.length; i++) {
      const boundaryX = colBoundaries[i] / 100 * rect.width;
      if (Math.abs(localX - boundaryX) <= HANDLE_ZONE && !chunkYKJD2CKV_cjs.isColumnBoundaryMergedAt(crossings, i, rowBounds, localY / scaleY)) {
        event.preventDefault();
        event.stopPropagation();
        doc.body.style.cursor = "col-resize";
        doc.body.style.userSelect = "none";
        doc.body.style.setProperty("-webkit-user-select", "none");
        drag = {
          type: "col",
          index: i,
          startPos: event.clientX,
          handleEl: colHandles[i] ?? container,
          initialWidths: [...tableData.columnWidths]
        };
        win.addEventListener("mousemove", onMouseMove);
        win.addEventListener("mouseup", onMouseUp);
        return;
      }
    }
    for (let i = 0; i < rowBounds.length; i++) {
      if (Math.abs(localY - rowBounds[i] * scaleY) <= HANDLE_ZONE && !chunkYKJD2CKV_cjs.isRowBoundaryMergedAt(
        crossings,
        i,
        tableData.columnWidths,
        localX / (rect.width || 1),
        rtl
      )) {
        event.preventDefault();
        event.stopPropagation();
        const tr = table.querySelectorAll("tbody > tr")[i];
        doc.body.style.cursor = "row-resize";
        doc.body.style.userSelect = "none";
        doc.body.style.setProperty("-webkit-user-select", "none");
        drag = {
          type: "row",
          index: i,
          startPos: event.clientY,
          handleEl: rowHandles[i] ?? container,
          initialRowHeight: tr?.offsetHeight ?? chunk2UF7LPUU_cjs.DEFAULT_ROW_HEIGHT
        };
        win.addEventListener("mousemove", onMouseMove);
        win.addEventListener("mouseup", onMouseUp);
        return;
      }
    }
  });
}

// src/pptx/dom/elements/table.ts
var renderTableElement = (element, zIndex, context) => {
  if (element.type !== "table") {
    return null;
  }
  const tableData = element.tableData;
  if (!tableData || tableData.rows.length === 0) {
    return null;
  }
  const doc = context.document;
  const styleContext = chunk2UF7LPUU_cjs.resolveTableStyleContext(tableData, {
    colorScheme: context.colorScheme,
    tableStyleMap: context.tableStyleMap,
    fontScheme: context.fontScheme,
    formatScheme: context.formatScheme
  });
  const container = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-element pptxv-table", {
    // The table style's drop shadow (Themed Style 1/2) sits on the clipping frame.
    ...chunk2UF7LPUU_cjs.tableFrameCss(tableData, styleContext),
    ...chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex),
    overflow: "hidden"
  });
  container.dataset.elementId = element.id;
  const table = chunkSAW5MK3X_cjs.createEl(doc, "table", "pptxv-table-grid", {
    width: "100%",
    height: "100%",
    borderCollapse: "collapse",
    tableLayout: "fixed",
    // Load-bearing: an unstyled cell otherwise inherits the HOST chrome's
    // font stack; all five bindings declare the same shared default here.
    fontFamily: chunk23WEOWLT_cjs.DEFAULT_FONT_FAMILY,
    // `a:tblPr@rtl`: mirrors the column order for right-to-left decks.
    ...chunk2UF7LPUU_cjs.tableContainerCss(tableData)
  });
  appendColgroup(doc, table, tableData.columnWidths);
  const tbody = doc.createElement("tbody");
  const rowCount = tableData.rows.length;
  const columnCount = tableData.columnWidths.length;
  tableData.rows.forEach((row, rowIndex) => {
    const tr = doc.createElement("tr");
    if (row.height && row.height > 0) {
      tr.style.height = `${row.height}px`;
    }
    row.cells.forEach((cell, cellIndex) => {
      if (cell.hMerge || cell.vMerge) {
        return;
      }
      tr.appendChild(
        renderCell(doc, tableData, cell, rowIndex, cellIndex, rowCount, columnCount, {
          colorScheme: context.colorScheme,
          tableStyleMap: context.tableStyleMap,
          fontScheme: context.fontScheme,
          formatScheme: context.formatScheme
        })
      );
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  container.appendChild(table);
  enableTableResize(container, table, element, context);
  return container;
};
var CELL_BASE_STYLE = {
  position: "relative",
  padding: "1px 4px",
  verticalAlign: "top",
  whiteSpace: "pre-wrap",
  wordBreak: "break-word",
  overflowWrap: "break-word"
};
function appendColgroup(doc, table, widths) {
  if (widths.length === 0) {
    return;
  }
  const colgroup = doc.createElement("colgroup");
  for (const width of widths) {
    const col = doc.createElement("col");
    col.style.width = `${(width * 100).toFixed(2)}%`;
    colgroup.appendChild(col);
  }
  table.appendChild(colgroup);
}
function renderCell(doc, tableData, cell, rowIndex, cellIndex, rowCount, columnCount, styleContext) {
  const td = doc.createElement("td");
  td.className = "pptxv-table-cell";
  td.dataset.rowIndex = String(rowIndex);
  td.dataset.cellIndex = String(cellIndex);
  if (cell.gridSpan && cell.gridSpan > 1) {
    td.colSpan = cell.gridSpan;
  }
  if (cell.rowSpan && cell.rowSpan > 1) {
    td.rowSpan = cell.rowSpan;
  }
  const style = chunkYKJD2CKV_cjs.tableCellCss(
    tableData,
    cell,
    { rowIndex, cellIndex, rowCount, columnCount },
    styleContext
  );
  const patternFill = cell.style ? chunk2UF7LPUU_cjs.cellPatternFillCss(cell.style) : null;
  if (patternFill) {
    delete style["backgroundColor"];
    delete style["background"];
    if (patternFill.backgroundImage) {
      style["backgroundImage"] = patternFill.backgroundImage;
    }
    if (patternFill.backgroundColor) {
      style["backgroundColor"] = patternFill.backgroundColor;
    }
  }
  chunkSAW5MK3X_cjs.applyStyleMap(td, CELL_BASE_STYLE);
  chunkSAW5MK3X_cjs.applyStyleMap(td, style);
  const diagonals = chunk2UF7LPUU_cjs.getCellDiagonalBorders(
    cell.style,
    tableData,
    { rowIndex, cellIndex, rowCount, columnCount },
    styleContext
  );
  if (diagonals) {
    td.appendChild(renderDiagonalOverlay(doc, diagonals));
  }
  appendCellText(doc, td, cell, style, tableData.defaultCellFontSize);
  return td;
}
function diagonalLine(doc, x1, y1, x2, y2, stroke, width) {
  const line = chunkSAW5MK3X_cjs.createSvgEl(doc, "line", { x1, y1, x2, y2, stroke, "stroke-width": width });
  line.style.setProperty("stroke-width", chunkFI2ATACZ_cjs.screenStrokeWidth(width));
  return line;
}
function renderDiagonalOverlay(doc, diagonals) {
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    class: "pptxv-table-diag",
    "aria-hidden": "true",
    preserveAspectRatio: "none"
  });
  chunkSAW5MK3X_cjs.applyStyleMap(svg, {
    position: "absolute",
    inset: 0,
    width: "100%",
    height: "100%",
    pointerEvents: "none",
    overflow: "visible"
  });
  if (diagonals.diagDownColor && diagonals.diagDownWidth) {
    svg.appendChild(
      diagonalLine(doc, 0, 0, "100%", "100%", diagonals.diagDownColor, diagonals.diagDownWidth)
    );
  }
  if (diagonals.diagUpColor && diagonals.diagUpWidth) {
    svg.appendChild(
      diagonalLine(doc, 0, "100%", "100%", 0, diagonals.diagUpColor, diagonals.diagUpWidth)
    );
  }
  return svg;
}
function appendCellText(doc, td, cell, cellCss, defaultFontPt) {
  const blocks = chunkYKJD2CKV_cjs.cellParagraphBlocks(cell, { cellCss, defaultFontPt });
  if (blocks) {
    for (const block of blocks) {
      const div = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-table-para", { display: "block", ...block.css });
      appendRuns(doc, div, block.runs, cellCss);
      td.appendChild(div);
    }
    return;
  }
  const richCell = cell;
  const textRuns = richCell.textRuns && richCell.textRuns.length > 0 ? richCell.textRuns : null;
  if (!textRuns) {
    const span = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-table-text", { position: "relative" });
    span.textContent = cell.text || " ";
    td.appendChild(span);
    return;
  }
  for (const run of textRuns) {
    if (run.isParagraphBreak) {
      td.appendChild(
        chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-table-para-break", { display: "block", height: 0 })
      );
      continue;
    }
    appendRuns(doc, td, [run], cellCss);
  }
}
function appendRuns(doc, parent, runs, cellCss) {
  for (const run of runs) {
    if (run.isLineBreak) {
      parent.appendChild(doc.createElement("br"));
      continue;
    }
    const span = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-table-run", {
      position: "relative",
      ...chunk2UF7LPUU_cjs.cellRunStyle(run, cellCss)
    });
    const caps = chunk2UF7LPUU_cjs.cellRunContent(run, cellCss);
    if (caps) {
      for (const part of caps) {
        const partSpan = chunkSAW5MK3X_cjs.createEl(doc, "span", void 0, part.style ?? {});
        partSpan.textContent = part.text;
        span.appendChild(partSpan);
      }
    } else {
      span.textContent = run.text;
    }
    parent.appendChild(span);
  }
}

// src/pptx/dom/elements/ink-stroke-svg.ts
function buildStrokeSvg(doc, view, replay) {
  if (view.nibMarks) {
    const g = chunkSAW5MK3X_cjs.createSvgEl(doc, "g", {
      opacity: view.opacity,
      ...view.blendMode === "multiply" ? { style: "mix-blend-mode: multiply" } : {}
    });
    for (const m of view.nibMarks) {
      g.appendChild(
        chunkSAW5MK3X_cjs.createSvgEl(doc, "ellipse", {
          cx: m.cx,
          cy: m.cy,
          rx: m.rPerp,
          ry: m.rTilt,
          transform: `rotate(${m.rotationDeg} ${m.cx} ${m.cy})`,
          fill: view.color
        })
      );
    }
    return g;
  }
  if (view.circles) {
    const g = chunkSAW5MK3X_cjs.createSvgEl(doc, "g", {
      opacity: view.opacity,
      ...view.blendMode === "multiply" ? { style: "mix-blend-mode: multiply" } : {}
    });
    for (const c of view.circles) {
      g.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "circle", { cx: c.cx, cy: c.cy, r: c.r, fill: view.color }));
    }
    return g;
  }
  const path = chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
    d: view.d,
    fill: "none",
    stroke: view.color,
    "stroke-width": view.width,
    "stroke-opacity": view.opacity,
    "stroke-linecap": "round",
    "stroke-linejoin": "round",
    "vector-effect": "non-scaling-stroke",
    "stroke-dasharray": replay?.strokeDasharray,
    "stroke-dashoffset": replay?.strokeDashoffset
  });
  if (replay) {
    path.style.animation = replay.animation;
    path.style.setProperty("--ink-path-length", String(replay.pathLength));
  }
  if (view.blendMode === "multiply") {
    path.style.mixBlendMode = "multiply";
  }
  return path;
}

// src/pptx/dom/elements/contentpart.ts
var renderContentPartElement = (element, zIndex, context) => {
  if (element.type !== "contentPart") {
    return null;
  }
  const doc = context.document;
  const el = chunkSAW5MK3X_cjs.createEl(
    doc,
    "div",
    "pptxv-element pptxv-contentpart",
    chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
  );
  el.dataset.elementId = element.id;
  const strokes = element.inkStrokes;
  if (!strokes || strokes.length === 0) {
    el.classList.add("pptxv-placeholder");
    const label = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-placeholder-label");
    label.textContent = context.t("pptx.ink.contentPartFallback");
    el.appendChild(label);
    return el;
  }
  const w = Math.max(element.width, 1);
  const h = Math.max(element.height, 1);
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    viewBox: `0 0 ${w} ${h}`,
    preserveAspectRatio: "none"
  });
  svg.setAttribute("class", "pptxv-contentpart-svg");
  svg.setAttribute("style", "width:100%;height:100%;pointer-events:none;display:block");
  const replayStyles = context.presenting ? chunkNTXHQHCS_cjs.getContentPartReplayStyles(strokes) : [];
  if (context.presenting) {
    const keyframes = chunkSAW5MK3X_cjs.createSvgEl(doc, "style");
    keyframes.textContent = chunkNTXHQHCS_cjs.INK_REPLAY_KEYFRAMES;
    svg.appendChild(keyframes);
  }
  const views = chunk6LJ6INEY_cjs.buildContentPartStrokes(element);
  for (const [index, view] of views.entries()) {
    svg.appendChild(buildStrokeSvg(doc, view, replayStyles[index]));
  }
  el.appendChild(svg);
  return el;
};

// src/pptx/dom/elements/model3d.ts
var renderModel3dElement = (element, zIndex, context) => {
  if (element.type !== "model3d") {
    return null;
  }
  const doc = context.document;
  const el = chunkSAW5MK3X_cjs.createEl(
    doc,
    "div",
    "pptxv-element pptxv-model3d",
    chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
  );
  el.dataset.elementId = element.id;
  const label = context.t("pptx.model3d.label");
  const posterSrc = chunkYKJD2CKV_cjs.model3dPosterSrc(element);
  const poster = posterSrc ? buildPoster(doc, posterSrc, label) : buildPlaceholder(doc, label);
  el.appendChild(poster);
  if (element.modelData) {
    el.appendChild(buildViewButton(doc, el, poster, element, context));
  }
  return el;
};
function buildPoster(doc, src, alt) {
  const img = chunkSAW5MK3X_cjs.createEl(doc, "img", "pptxv-model3d-poster", {
    width: "100%",
    height: "100%",
    objectFit: "contain",
    pointerEvents: "none",
    userSelect: "none",
    WebkitUserSelect: "none",
    display: "block"
  });
  img.src = src;
  img.alt = alt;
  img.draggable = false;
  return img;
}
function buildPlaceholder(doc, label) {
  const box = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-model3d-placeholder", {
    width: "100%",
    height: "100%",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    fontSize: "11px",
    color: "#9ca3af",
    backgroundColor: "#f9fafb",
    border: "1px dashed #e5e7eb",
    borderRadius: "4px",
    boxSizing: "border-box"
  });
  const icon = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    width: 24,
    height: 24,
    viewBox: "0 0 24 24",
    fill: "none",
    stroke: "currentColor",
    "stroke-width": 1.5,
    "stroke-linecap": "round",
    "stroke-linejoin": "round"
  });
  icon.setAttribute("class", "pptxv-model3d-icon");
  icon.setAttribute("style", "margin-bottom:4px;color:#d1d5db");
  icon.appendChild(
    chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
      d: "M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"
    })
  );
  icon.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "polyline", { points: "3.27 6.96 12 12.01 20.73 6.96" }));
  icon.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "line", { x1: 12, y1: 22.08, x2: 12, y2: 12 }));
  box.appendChild(icon);
  const text = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-model3d-label");
  text.textContent = label;
  box.appendChild(text);
  return box;
}
function buildViewButton(doc, root, poster, element, context) {
  const button = chunkSAW5MK3X_cjs.createEl(doc, "button", "pptxv-model3d-view", {
    position: "absolute",
    bottom: "4px",
    right: "4px",
    zIndex: 10,
    padding: "2px 8px",
    border: "1px solid rgba(0,0,0,0.18)",
    borderRadius: "4px",
    background: "rgba(255,255,255,0.9)",
    color: "#1a1a1a",
    font: "inherit",
    fontSize: "11px",
    lineHeight: 1.4,
    cursor: "pointer",
    pointerEvents: "auto"
  });
  button.type = "button";
  const label = context.t("pptx.model3d.label");
  button.textContent = label;
  button.title = label;
  button.setAttribute("aria-label", label);
  for (const type of ["pointerdown", "mousedown"]) {
    button.addEventListener(type, (event) => event.stopPropagation());
  }
  button.addEventListener("click", (event) => {
    event.stopPropagation();
    if (button.disabled) {
      return;
    }
    button.disabled = true;
    const url = chunkYLDAB7ZK_cjs.modelDataToBlobUrl(element.modelData, element.modelMimeType);
    if (!url) {
      button.remove();
      return;
    }
    const sceneHost = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-model3d-scene", {
      position: "absolute",
      inset: 0,
      willChange: "transform"
    });
    root.appendChild(sceneHost);
    void chunkYLDAB7ZK_cjs.mountModel3D(sceneHost, url, {
      width: Math.max(1, element.width),
      height: Math.max(1, element.height),
      interactive: true,
      scene: element.scene
    }).then((handle) => {
      URL.revokeObjectURL(url);
      if (handle.ok) {
        poster.remove();
        button.remove();
      } else {
        sceneHost.remove();
        button.remove();
      }
      return void 0;
    });
  });
  return button;
}

// src/pptx/dom/elements/zoom.ts
var renderZoomElement = (element, zIndex, context) => {
  if (element.type !== "zoom") {
    return null;
  }
  const doc = context.document;
  const summaryView = chunkYKJD2CKV_cjs.buildSummaryZoomView(
    element,
    (index) => chunkYKJD2CKV_cjs.zoomTargetInfo(context.slides?.[index], context.canvasSize),
    // The tile captions and the container aria-label are built in shared; the
    // translator is what keeps them from rendering English inside an otherwise
    // translated viewer.
    (key, params) => context.t(key, params)
  );
  if (summaryView) {
    const root = chunkSAW5MK3X_cjs.createEl(
      doc,
      "div",
      "pptxv-element pptxv-zoom pptxv-summary-zoom",
      chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
    );
    const content = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-summary-zoom-content", summaryView.containerStyle);
    root.dataset.elementId = element.id;
    root.dataset.zoomType = "summary";
    root.setAttribute("role", "group");
    root.setAttribute("aria-label", summaryView.ariaLabel);
    for (const tile2 of summaryView.tiles) {
      const tileElement = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-summary-zoom-tile", {
        ...tile2.style,
        backgroundColor: tile2.backgroundColor,
        overflow: "hidden",
        border: "1px solid rgba(0, 0, 0, 0.12)"
      });
      tileElement.dataset.zoomTarget = String(tile2.targetSlideIndex);
      tileElement.dataset.sectionId = tile2.sectionId;
      tileElement.setAttribute("aria-label", tile2.ariaLabel);
      if (context.presenting && context.onZoomClick) {
        tileElement.setAttribute("role", "button");
        tileElement.tabIndex = 0;
        const activate = () => context.onZoomClick?.(
          {
            targetSlideIndex: tile2.targetSlideIndex,
            targetSectionId: tile2.sectionId,
            returnToParent: tile2.returnToParent,
            transitionDurationMs: tile2.transitionDurationMs
          },
          context.currentSlideIndex ?? 0
        );
        tileElement.addEventListener("click", (event) => {
          event.stopPropagation();
          activate();
        });
        tileElement.addEventListener("keydown", (event) => {
          if (event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            event.stopPropagation();
            activate();
          }
        });
      }
      if (tile2.imageSrc) {
        const image = chunkSAW5MK3X_cjs.createEl(doc, "img");
        image.src = tile2.imageSrc;
        image.alt = tile2.ariaLabel;
        image.setAttribute("draggable", "false");
        image.style.cssText = "width:100%;height:100%;object-fit:contain";
        tileElement.appendChild(image);
      } else {
        const label = chunkSAW5MK3X_cjs.createEl(doc, "div");
        label.textContent = tile2.label;
        const slideLabel = chunkSAW5MK3X_cjs.createEl(doc, "div");
        slideLabel.textContent = tile2.slideLabel;
        tileElement.append(label, slideLabel);
      }
      content.appendChild(tileElement);
    }
    const badge2 = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-zoom-badge");
    badge2.textContent = context.t("pptx.zoom.summaryZoom");
    content.appendChild(badge2);
    root.appendChild(content);
    return root;
  }
  const zoomType = element.zoomType ?? "slide";
  const target = element.targetSlideIndex ?? 0;
  const targetSlide = context.slides?.[target];
  const interactive = context.presenting && context.onZoomClick !== void 0;
  const el = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-element pptxv-zoom", chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex));
  el.dataset.elementId = element.id;
  el.dataset.zoomType = zoomType;
  el.dataset.zoomTarget = String(target);
  if (interactive) {
    el.classList.add("pptxv-zoom-interactive");
    el.setAttribute("role", "button");
    el.tabIndex = 0;
    el.style.cursor = "pointer";
    const activate = () => {
      const zoomTarget = chunkYKJD2CKV_cjs.resolveZoomNavigationTarget(element);
      if (zoomTarget) {
        context.onZoomClick?.(zoomTarget, context.currentSlideIndex ?? 0);
      }
    };
    el.addEventListener("click", (event) => {
      event.stopPropagation();
      activate();
    });
    el.addEventListener("keydown", (event) => {
      if (event.key !== "Enter" && event.key !== " ") {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      activate();
    });
  }
  el.setAttribute(
    "aria-label",
    zoomType === "section" && element.targetSectionId ? context.t("pptx.zoom.ariaLabelSection", {
      number: target + 1,
      section: element.targetSectionId
    }) : context.t("pptx.zoom.ariaLabel", { number: target + 1 })
  );
  const tile = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-zoom-tile", {
    position: "relative",
    width: "100%",
    height: "100%",
    overflow: "hidden",
    borderRadius: "4px",
    boxShadow: "0 2px 8px rgba(0, 0, 0, 0.15)"
  });
  const preview = chunkYKJD2CKV_cjs.zoomPreviewSource(element, chunkYKJD2CKV_cjs.zoomTargetInfo(targetSlide, context.canvasSize));
  if (preview) {
    const img = chunkSAW5MK3X_cjs.createEl(doc, "img", "pptxv-zoom-img", {
      width: "100%",
      height: "100%",
      objectFit: "contain",
      pointerEvents: "none",
      userSelect: "none",
      WebkitUserSelect: "none",
      display: "block"
    });
    img.src = preview;
    img.alt = context.t("pptx.zoom.slidePreviewAlt", { number: target + 1 });
    img.draggable = false;
    tile.appendChild(img);
  } else {
    tile.appendChild(
      buildThumbnail(
        doc,
        targetSlide?.slideNumber ?? target + 1,
        targetSlide?.sectionName ?? targetSlide?.sectionId ?? element.targetSectionId,
        targetSlide?.backgroundColor,
        context.t
      )
    );
  }
  const badge = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-zoom-badge", {
    position: "absolute",
    bottom: "4px",
    right: "4px",
    fontSize: "9px",
    padding: "1px 4px",
    borderRadius: "2px",
    backgroundColor: "rgba(0, 0, 0, 0.5)",
    color: "#fff",
    pointerEvents: "none",
    lineHeight: 1.4
  });
  badge.textContent = zoomType === "section" ? context.t("pptx.zoom.sectionZoom") : context.t("pptx.zoom.slideZoom");
  tile.appendChild(badge);
  el.appendChild(tile);
  return el;
};
function buildThumbnail(doc, slideNumber, sectionText, backgroundColor, t) {
  const box = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-zoom-thumbnail", {
    width: "100%",
    height: "100%",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    backgroundColor: backgroundColor ?? "#f0f0f0",
    border: "1px solid rgba(0, 0, 0, 0.1)",
    boxSizing: "border-box"
  });
  const slideLabel = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-zoom-slide-label", {
    fontSize: "14px",
    fontWeight: 600,
    color: "rgba(0, 0, 0, 0.5)",
    marginBottom: "4px"
  });
  slideLabel.textContent = t("pptx.notes.slideN", { n: slideNumber });
  box.appendChild(slideLabel);
  if (sectionText) {
    const sectionLabel = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-zoom-section-label", {
      fontSize: "10px",
      color: "rgba(0, 0, 0, 0.4)"
    });
    sectionLabel.textContent = sectionText;
    box.appendChild(sectionLabel);
  }
  return box;
}

// src/pptx/dom/elements/register-extras.ts
function registerExtraRenderers(registry) {
  registry.register("model3d", renderModel3dElement);
  registry.register("zoom", renderZoomElement);
  registry.register("contentPart", renderContentPartElement);
}

// src/pptx/dom/elements/ink.ts
var renderInkElement = (element, zIndex, context) => {
  if (element.type !== "ink") {
    return null;
  }
  const doc = context.document;
  const wrapper = chunkSAW5MK3X_cjs.createEl(
    doc,
    "div",
    "pptxv-element pptxv-ink",
    chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
  );
  wrapper.dataset.elementId = element.id;
  const paths = element.inkPaths;
  if (paths.length === 0) {
    return wrapper;
  }
  const w = Math.max(element.width, 1);
  const h = Math.max(element.height, 1);
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    viewBox: `0 0 ${w} ${h}`,
    preserveAspectRatio: "none"
  });
  svg.setAttribute("class", "pptxv-ink-svg");
  svg.setAttribute("style", "width:100%;height:100%;pointer-events:none;display:block");
  const replayStyles = context.presenting ? chunkNTXHQHCS_cjs.getInkReplayStyles(element) : [];
  if (context.presenting) {
    const keyframes = chunkSAW5MK3X_cjs.createSvgEl(doc, "style");
    keyframes.textContent = chunkNTXHQHCS_cjs.INK_REPLAY_KEYFRAMES;
    svg.appendChild(keyframes);
  }
  const views = chunkYKJD2CKV_cjs.buildInkGroupStrokes(element, { color: chunk23WEOWLT_cjs.DEFAULT_STROKE_COLOR, width: 1 });
  for (const [i, view] of views.entries()) {
    svg.appendChild(buildStrokeSvg(doc, view, replayStyles[i]));
  }
  wrapper.appendChild(svg);
  return wrapper;
};

// src/pptx/dom/elements/media-fullscreen-overlay.ts
function mediaFullscreenResetStyle(baseStyle) {
  return {
    left: baseStyle["left"] ?? "",
    top: baseStyle["top"] ?? "",
    width: baseStyle["width"] ?? "",
    height: baseStyle["height"] ?? "",
    transform: typeof baseStyle["transform"] === "string" ? baseStyle["transform"] : "none",
    zIndex: baseStyle["zIndex"] ?? "",
    background: "",
    transition: "",
    borderColor: ""
  };
}
function buildFullscreenStopButton(doc, label, onStop) {
  const button = chunkSAW5MK3X_cjs.createEl(doc, "button", "pptxv-media-fullscreen-stop", {
    position: "absolute",
    bottom: "12px",
    right: "12px",
    zIndex: 30,
    border: "none",
    borderRadius: "9999px",
    background: "rgba(0, 0, 0, 0.5)",
    color: "rgba(255, 255, 255, 0.8)",
    padding: "8px",
    cursor: "pointer",
    pointerEvents: "auto"
  });
  button.type = "button";
  button.setAttribute("aria-label", label);
  button.addEventListener("click", onStop);
  const icon = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    width: 18,
    height: 18,
    viewBox: "0 0 24 24",
    fill: "currentColor",
    stroke: "none"
  });
  icon.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "rect", { x: 6, y: 6, width: 12, height: 12, rx: 1 }));
  button.appendChild(icon);
  return button;
}
function wireMediaFullscreenOverlay(doc, container, mediaNode, element, context, baseStyle) {
  let stopButton = null;
  const update = (playing) => {
    const input = { fullScreen: element.fullScreen, presenting: context.presenting, playing };
    const active = chunkYKJD2CKV_cjs.isMediaFullscreenActive(input);
    if (element.mediaType === "video") {
      mediaNode.style.clipPath = chunkYKJD2CKV_cjs.mediaArtworkClipPath(element, active) ?? "";
    }
    chunkSAW5MK3X_cjs.applyStyleMap(
      container,
      active ? chunkYKJD2CKV_cjs.MEDIA_FULLSCREEN_OVERLAY_STYLE : mediaFullscreenResetStyle(baseStyle)
    );
    if (chunkYKJD2CKV_cjs.shouldShowMediaFullscreenStopButton(input)) {
      if (!stopButton) {
        stopButton = buildFullscreenStopButton(
          doc,
          context.t("pptx.media.stopFullscreenAria"),
          () => {
            if (!mediaNode.paused) {
              mediaNode.pause();
            }
          }
        );
        container.appendChild(stopButton);
      }
    } else if (stopButton) {
      stopButton.remove();
      stopButton = null;
    }
  };
  mediaNode.addEventListener("play", () => update(true));
  mediaNode.addEventListener("pause", () => update(false));
  mediaNode.addEventListener("ended", () => update(false));
}

// src/pptx/dom/elements/media.ts
function applyMediaPresentingState(el, presenting, playback) {
  chunkYKJD2CKV_cjs.applyMediaPlaybackAttributes(el, playback);
  if (presenting) {
    if (!playback.startMode || playback.startMode === "auto") {
      chunkYKJD2CKV_cjs.startMediaAutoplay(el, { trimStartMs: playback.trimStartMs });
    }
    chunkYKJD2CKV_cjs.scheduleMediaTrimAndFade(el, {
      ...playback,
      volume: chunkYKJD2CKV_cjs.mediaPlaybackAttributes(playback).volume
    });
  } else if (!el.paused) {
    el.pause();
  }
}
var renderMediaElement = (element, zIndex, context) => {
  if (element.type !== "media") {
    return null;
  }
  const surface = chunkYKJD2CKV_cjs.mediaSurfaceOf({
    interactive: context.interactive === true || context.reading === true,
    presenting: context.presenting
  });
  const showTransport = chunkYKJD2CKV_cjs.mediaTransportVisible({
    ...surface,
    canvasTransport: context.reading === true
  });
  const attachAuthoringBar = (host, media) => {
    if (chunkYKJD2CKV_cjs.mediaControlBarEnabled({ ...surface, reading: context.reading === true })) {
      chunkYKJD2CKV_cjs.attachMediaControlBar(host, media, {
        t: context.t,
        selected: context.selectedElementIds?.has(element.id) === true
      });
    }
  };
  const doc = context.document;
  const baseStyle = chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex);
  const el = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-element pptxv-media", baseStyle);
  el.dataset.elementId = element.id;
  const mediaSrc = chunkYKJD2CKV_cjs.mediaElementSrc(element, context.mediaDataUrls);
  const posterSrc = chunkYKJD2CKV_cjs.getImageSrc(element, new Map(context.mediaDataUrls));
  const clipPath = chunkYKJD2CKV_cjs.mediaArtworkClipPath(element) ?? "";
  const onlineVideoEmbedUrl = chunkYKJD2CKV_cjs.getOnlineVideoEmbed(element)?.embedUrl;
  if (onlineVideoEmbedUrl && element.mediaType === "video") {
    const iframe = chunkSAW5MK3X_cjs.createEl(doc, "iframe", "pptxv-media-video pptxv-media-iframe", {
      clipPath,
      width: "100%",
      height: "100%",
      border: "0",
      display: "block"
    });
    iframe.src = onlineVideoEmbedUrl;
    iframe.title = context.t("pptx.media.onlineVideoTitle");
    iframe.allow = chunkYKJD2CKV_cjs.ONLINE_VIDEO_IFRAME_ALLOW;
    iframe.sandbox.value = chunkYKJD2CKV_cjs.ONLINE_VIDEO_IFRAME_SANDBOX;
    iframe.allowFullscreen = true;
    el.appendChild(iframe);
    return el;
  }
  if (mediaSrc && element.mediaType === "video") {
    const video = chunkSAW5MK3X_cjs.createEl(doc, "video", "pptxv-media-video", {
      clipPath,
      width: "100%",
      height: "100%",
      objectFit: "contain",
      display: "block"
    });
    video.src = mediaSrc;
    video.controls = showTransport;
    video.preload = "metadata";
    video.playsInline = true;
    if (posterSrc) {
      video.setAttribute("poster", posterSrc);
    }
    el.appendChild(video);
    applyMediaPresentingState(video, context.presenting, element);
    attachAuthoringBar(el, video);
    wireMediaFullscreenOverlay(doc, el, video, element, context, baseStyle);
    return el;
  }
  if (mediaSrc && element.mediaType === "audio") {
    const audio = chunkSAW5MK3X_cjs.createEl(doc, "audio", "pptxv-media-audio", { width: "100%" });
    audio.src = mediaSrc;
    audio.controls = showTransport;
    el.appendChild(audio);
    if (context.presenting && chunkYKJD2CKV_cjs.registerCrossSlideAudio(element, mediaSrc)) {
      audio.muted = true;
      chunkYKJD2CKV_cjs.applyMediaPlaybackAttributes(audio, element);
      return el;
    }
    applyMediaPresentingState(audio, context.presenting, element);
    attachAuthoringBar(el, audio);
    wireMediaFullscreenOverlay(doc, el, audio, element, context, baseStyle);
    return el;
  }
  const fallback = chunkYKJD2CKV_cjs.mediaFallbackVisual(surface, {
    hasPoster: Boolean(posterSrc),
    missing: element.mediaMissing === true
  });
  const icon = chunkYKJD2CKV_cjs.mediaFallbackIcon(fallback, element.mediaType);
  const labelKey = chunkYKJD2CKV_cjs.mediaFallbackLabelKey(fallback, element.mediaType);
  if (fallback.poster && posterSrc) {
    const img = chunkSAW5MK3X_cjs.createEl(doc, "img", "pptxv-media-poster", {
      clipPath,
      width: "100%",
      height: "100%",
      objectFit: "contain",
      display: "block",
      opacity: fallback.dimPoster ? "0.5" : ""
    });
    img.src = posterSrc;
    img.alt = "";
    img.setAttribute("draggable", "false");
    el.appendChild(img);
    if (fallback.badge !== "none") {
      const badge = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-media-badge");
      if (fallback.badge === "missing") {
        badge.classList.add("pptxv-media-badge-missing");
      }
      badge.setAttribute(chunkYKJD2CKV_cjs.MEDIA_CHROME_ATTRIBUTE, fallback.badge);
      badge.appendChild(buildIcon(doc, icon));
      if (labelKey !== void 0 && fallback.badge === "missing") {
        const text = chunkSAW5MK3X_cjs.createEl(doc, "span");
        text.textContent = context.t(labelKey);
        badge.appendChild(text);
      }
      el.appendChild(badge);
    }
    return el;
  }
  if (fallback.placeholder !== "none") {
    el.classList.add("pptxv-placeholder", "pptxv-media-placeholder");
    el.setAttribute(chunkYKJD2CKV_cjs.MEDIA_CHROME_ATTRIBUTE, fallback.placeholder);
    if (icon.length > 0) {
      el.appendChild(buildIcon(doc, icon));
    }
    if (labelKey !== void 0) {
      const label = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-placeholder-label");
      label.textContent = context.t(labelKey);
      el.appendChild(label);
    }
  }
  return el;
};
function buildIcon(doc, paths) {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("fill", "none");
  svg.setAttribute("stroke", "currentColor");
  svg.setAttribute("stroke-width", "1.5");
  for (const d of paths) {
    const path = doc.createElementNS("http://www.w3.org/2000/svg", "path");
    path.setAttribute("d", d);
    svg.appendChild(path);
  }
  return svg;
}

// src/pptx/dom/elements/ole-icons.ts
function buildOleIcon(doc, type, color) {
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    width: 36,
    height: 36,
    viewBox: "0 0 24 24",
    fill: "none",
    "aria-hidden": "true"
  });
  for (const shape of chunkYKJD2CKV_cjs.getOleIconShapes(type)) {
    const node = chunkSAW5MK3X_cjs.createSvgEl(doc, shape.tag, shape.attrs);
    if (shape.tag === "text") {
      node.setAttribute("fill", color);
      node.textContent = shape.text ?? "";
    } else {
      node.setAttribute("stroke", color);
    }
    svg.appendChild(node);
  }
  return svg;
}

// src/pptx/dom/elements/ole.ts
var renderOleElement = (element, zIndex, context) => {
  if (element.type !== "ole") {
    return null;
  }
  const doc = context.document;
  const oleType = chunkYKJD2CKV_cjs.resolveOleType(element);
  const typeColor = chunkYKJD2CKV_cjs.getOleTypeColor(oleType);
  const typeLabel = chunkYKJD2CKV_cjs.getOleTypeLabel(oleType);
  const el = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-element pptxv-ole", chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex));
  el.dataset.elementId = element.id;
  el.setAttribute("role", "group");
  el.setAttribute("aria-label", chunkYKJD2CKV_cjs.getOleAriaLabel(element));
  el.title = infoLines(element, typeLabel).join("\n");
  if (chunkYKJD2CKV_cjs.safeImageSrc(element.previewImageData)) {
    el.appendChild(buildPreview(doc, element, typeColor, chunkYKJD2CKV_cjs.getOleBadgeLabel(oleType)));
  } else {
    el.appendChild(buildPlaceholder2(doc, element, oleType, typeColor, typeLabel));
  }
  const showActions = chunkYKJD2CKV_cjs.oleActionsVisible(
    chunkYKJD2CKV_cjs.mediaSurfaceOf({
      interactive: context.interactive === true,
      presenting: context.presenting
    })
  );
  const data = chunkYKJD2CKV_cjs.embeddedOleDataUrl(element.oleEmbeddedData);
  if (data !== void 0 && showActions) {
    const bar = buildActionBar(doc, element, data, typeLabel, context);
    el.appendChild(bar);
    revealOnHover(el, bar);
  }
  return el;
};
function revealOnHover(host, bar) {
  bar.style.opacity = "0";
  bar.style.transition = "opacity 0.12s ease-in-out";
  const show = () => {
    bar.style.opacity = "1";
  };
  const hide = () => {
    if (!host.matches(":hover") && !bar.matches(":focus-within")) {
      bar.style.opacity = "0";
    }
  };
  host.addEventListener("pointerenter", show);
  host.addEventListener("pointerleave", hide);
  bar.addEventListener("focusin", show);
  bar.addEventListener("focusout", hide);
}
function infoLines(el, typeLabel) {
  const lines = [typeLabel];
  const name = el.oleEmbeddedFileName ?? el.fileName;
  if (name) {
    lines.push(name);
  }
  const size = chunkYKJD2CKV_cjs.formatBytes(el.oleEmbeddedByteSize);
  if (size) {
    lines.push(size);
  }
  if (el.oleProgId) {
    lines.push(el.oleProgId);
  }
  return lines;
}
function buildPreview(doc, el, typeColor, badgeLabel) {
  const preview = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-ole-preview", {
    position: "relative",
    width: "100%",
    height: "100%"
  });
  const img = chunkSAW5MK3X_cjs.createEl(doc, "img", "pptxv-ole-img", {
    width: "100%",
    height: "100%",
    objectFit: "contain",
    pointerEvents: "none",
    userSelect: "none",
    WebkitUserSelect: "none",
    display: "block"
  });
  img.src = chunkYKJD2CKV_cjs.safeImageSrc(el.previewImageData) ?? "";
  img.alt = chunkYKJD2CKV_cjs.getOleAriaLabel(el);
  img.draggable = false;
  preview.appendChild(img);
  const badge = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", { width: 24, height: 24, viewBox: "0 0 24 24" });
  badge.setAttribute("class", "pptxv-ole-badge");
  badge.setAttribute(
    "style",
    "position:absolute;bottom:4px;right:4px;z-index:10;pointer-events:none"
  );
  badge.appendChild(
    chunkSAW5MK3X_cjs.createSvgEl(doc, "rect", { x: 2, y: 2, width: 20, height: 20, rx: 3, fill: typeColor })
  );
  const badgeText = chunkSAW5MK3X_cjs.createSvgEl(doc, "text", {
    x: 12,
    y: 16,
    "text-anchor": "middle",
    fill: "white",
    "font-size": badgeLabel.length > 4 ? 6 : 10,
    "font-weight": "bold"
  });
  badgeText.textContent = badgeLabel;
  badge.appendChild(badgeText);
  preview.appendChild(badge);
  return preview;
}
function buildPlaceholder2(doc, el, oleType, typeColor, typeLabel) {
  const box = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-ole-placeholder", {
    ...chunkYKJD2CKV_cjs.getPlaceholderStyle(oleType),
    width: "100%",
    height: "100%",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    pointerEvents: "none",
    boxSizing: "border-box"
  });
  box.appendChild(buildOleIcon(doc, oleType, typeColor));
  const name = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-ole-name", {
    marginTop: "8px",
    fontSize: "12px",
    fontWeight: 500,
    maxWidth: "90%",
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    color: typeColor
  });
  name.textContent = chunkYKJD2CKV_cjs.getOleDisplayName(el);
  box.appendChild(name);
  if (el.fileName) {
    const sublabel = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-ole-sublabel", {
      marginTop: "2px",
      fontSize: "10px",
      color: "rgba(0,0,0,0.45)",
      maxWidth: "90%",
      overflow: "hidden",
      textOverflow: "ellipsis",
      whiteSpace: "nowrap"
    });
    sublabel.textContent = typeLabel;
    box.appendChild(sublabel);
  }
  return box;
}
var ACTION_STYLE = {
  flex: "none",
  padding: "2px 8px",
  border: "1px solid rgba(0,0,0,0.18)",
  borderRadius: "4px",
  background: "#fff",
  color: "#1a1a1a",
  font: "inherit",
  fontSize: "11px",
  lineHeight: 1.4,
  cursor: "pointer",
  textDecoration: "none"
};
function buildActionBar(doc, el, data, typeLabel, context) {
  const downloadName = el.oleEmbeddedFileName ?? el.fileName ?? typeLabel;
  const bar = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-ole-actions", {
    position: "absolute",
    left: 0,
    right: 0,
    bottom: 0,
    display: "flex",
    alignItems: "center",
    justifyContent: "flex-end",
    gap: "6px",
    padding: "4px 6px",
    boxSizing: "border-box",
    background: "rgba(255,255,255,0.82)",
    borderTop: "1px solid rgba(0,0,0,0.08)",
    fontSize: "11px",
    pointerEvents: "auto"
  });
  for (const type of ["pointerdown", "mousedown", "click"]) {
    bar.addEventListener(type, (event) => event.stopPropagation());
  }
  const size = chunkYKJD2CKV_cjs.formatBytes(el.oleEmbeddedByteSize);
  if (size) {
    const meta = chunkSAW5MK3X_cjs.createEl(doc, "span", "pptxv-ole-meta", {
      marginRight: "auto",
      color: "rgba(0,0,0,0.55)",
      overflow: "hidden",
      textOverflow: "ellipsis",
      whiteSpace: "nowrap"
    });
    meta.textContent = size;
    bar.appendChild(meta);
  }
  const download = chunkSAW5MK3X_cjs.createEl(doc, "a", "pptxv-ole-action", ACTION_STYLE);
  download.href = data;
  download.download = downloadName;
  const downloadTitle = context.t("pptx.ole.downloadName", { name: downloadName });
  download.setAttribute("aria-label", downloadTitle);
  download.title = downloadTitle;
  download.textContent = context.t("pptx.ole.download");
  bar.appendChild(download);
  if (chunkYKJD2CKV_cjs.isBrowserOpenableDataUrl(data)) {
    const open = chunkSAW5MK3X_cjs.createEl(doc, "button", "pptxv-ole-action", ACTION_STYLE);
    open.type = "button";
    const openTitle = context.t("pptx.ole.openName", { name: downloadName });
    open.setAttribute("aria-label", openTitle);
    open.title = openTitle;
    open.textContent = context.t("pptx.ole.open");
    open.addEventListener("click", () => chunkTQCABOK2_cjs.openUrlInNewTab(data));
    bar.appendChild(open);
  }
  return bar;
}

// src/pptx/dom/elements/register-rich-media.ts
function registerRichMediaRenderers(registry) {
  registry.register("smartArt", chunkYCZ6I3OF_cjs.renderSmartArtElement);
  registry.register("media", renderMediaElement);
  registry.register("ink", renderInkElement);
  registry.register("ole", renderOleElement);
}

// src/pptx/dom/elements/register-table-chart.ts
function registerTableChartRenderers(registry) {
  registry.register("table", renderTableElement);
  registry.register("chart", chunkRW3O45XF_cjs.renderChartElement);
}

// src/pptx/dom/elements/edge-bleed-restore.ts
var ATTRIBUTE = "data-pptx-edge-bleed";
var kebab = (key) => key.replace(/[A-Z]/gu, (c) => `-${c.toLowerCase()}`);
function markAbuttingEdgeBleed(el, patch, before) {
  const keys = Object.keys(patch);
  if (keys.length === 0) return;
  const original = {};
  for (const key of keys) {
    const value = before[key] ?? before[kebab(key)];
    original[kebab(key)] = value === void 0 || value === null ? "" : String(value);
  }
  el.setAttribute(ATTRIBUTE, JSON.stringify(original));
}
function stripAbuttingEdgeBleeds(root) {
  const nodes = [...root.querySelectorAll(`[${ATTRIBUTE}]`)];
  if ("hasAttribute" in root && root.hasAttribute(ATTRIBUTE)) {
    nodes.push(root);
  }
  for (const node of nodes) {
    try {
      const original = JSON.parse(node.getAttribute(ATTRIBUTE) ?? "{}");
      for (const [property, value] of Object.entries(original)) {
        if (value === "") node.style.removeProperty(property);
        else node.style.setProperty(property, value);
      }
    } catch {
    }
    node.removeAttribute(ATTRIBUTE);
  }
}
function renderEquations(element, context) {
  if (!pptx.hasTextProperties(element) || !chunkYKJD2CKV_cjs.isEquationOnlyText(element.textSegments)) {
    return null;
  }
  const equations = (element.textSegments ?? []).filter((segment) => segment.equationXml);
  if (equations.length === 0) {
    return null;
  }
  const wrapper = chunkSAW5MK3X_cjs.createEl(
    context.document,
    "div",
    "pptxv-equations",
    chunkYKJD2CKV_cjs.buildEquationBlockStyle(getTextBlockStyle(element))
  );
  for (const segment of equations) {
    const mathml = chunkYKJD2CKV_cjs.convertOmmlToMathMl(segment.equationXml);
    if (!mathml) {
      continue;
    }
    const row = chunkSAW5MK3X_cjs.createEl(context.document, "span", "pptxv-equation", {
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      width: "100%"
    });
    const math = chunkSAW5MK3X_cjs.createEl(context.document, "span", "pptxv-equation-math", {
      flex: 1,
      textAlign: "center"
    });
    math.innerHTML = chunkYKJD2CKV_cjs.sanitizeMathMl(mathml);
    row.appendChild(math);
    if (segment.equationNumber) {
      const number = chunkSAW5MK3X_cjs.createEl(context.document, "span", "pptxv-equation-number", {
        whiteSpace: "nowrap"
      });
      number.textContent = `(${segment.equationNumber})`;
      row.appendChild(number);
    }
    wrapper.appendChild(row);
  }
  return wrapper.childNodes.length > 0 ? wrapper : null;
}
function renderExtrusionOverlay(doc, element) {
  if (!pptx.hasShapeProperties(element)) {
    return null;
  }
  const fill = chunk23WEOWLT_cjs.getComputedFillStyle(element)?.backgroundColor;
  const data = chunkYKJD2CKV_cjs.build3DExtrusionData(
    element.shapeStyle?.shape3d,
    element.shapeStyle?.scene3d,
    fill,
    element.width,
    element.height
  );
  if (!data.hasExtrusion || data.panels.length === 0) {
    return null;
  }
  const wrapper = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-extrusion-3d", toCss(data.wrapperStyle));
  wrapper.setAttribute("aria-hidden", "true");
  for (const panel of data.panels) {
    wrapper.appendChild(
      chunkSAW5MK3X_cjs.createEl(
        doc,
        "div",
        `pptxv-extrusion-3d-panel pptxv-extrusion-3d-panel--${panel.side}`,
        toCss(panel.style)
      )
    );
  }
  if (data.materialOverlay) {
    wrapper.appendChild(
      chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-extrusion-3d-material", {
        position: "absolute",
        inset: 0,
        backgroundImage: data.materialOverlay,
        pointerEvents: "none",
        borderRadius: "inherit",
        transform: String(data.frontFaceStyle.transform ?? "")
      })
    );
  }
  return wrapper;
}
function toCss(style) {
  return Object.fromEntries(
    Object.entries(style).map(([key, value]) => [
      key,
      typeof value === "number" ? `${value}px` : value
    ])
  );
}

// src/pptx/dom/glyph-outline-cache.ts
var glyphOutlineFontCache = new chunkYKJD2CKV_cjs.GlyphOutlineFontCache();
var getGlyphOutline = chunkYKJD2CKV_cjs.createGlyphOutlineLookup(glyphOutlineFontCache);
function renderWarpedText(element, context) {
  if (!pptx.hasTextProperties(element)) {
    return null;
  }
  const style = element.textStyle;
  const preset = style?.textWarpPreset;
  if (!preset || preset === "textNoShape") {
    return null;
  }
  const paragraphs = chunkYKJD2CKV_cjs.groupIntoParagraphs(element);
  if (paragraphs.length === 0) {
    return null;
  }
  if (!chunkYKJD2CKV_cjs.shouldUseSvgWarp(preset)) {
    const transform = chunkYKJD2CKV_cjs.getWarpCssTransform(preset, style?.textWarpAdj, style?.textWarpAdj2);
    if (!transform) {
      return null;
    }
    const text = chunkSAW5MK3X_cjs.createEl(context.document, "div", "pptxv-wordart", {
      width: "100%",
      height: "100%",
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      transform: transform.transform,
      transformOrigin: transform.transformOrigin
    });
    if (style?.color) {
      text.style.color = style.color;
    }
    if (style?.fontFamily) {
      text.style.fontFamily = style.fontFamily;
    }
    if (style?.fontSize) {
      text.style.fontSize = `${style.fontSize}px`;
    }
    const fontWeight = chunk2UF7LPUU_cjs.fontWeightAttribute(style?.fontFamily, style?.bold);
    if (fontWeight) {
      text.style.fontWeight = fontWeight;
    }
    text.textContent = paragraphs.map((p) => p.segments.map((s) => s.text).join("")).join("\n");
    return text;
  }
  if (chunkYKJD2CKV_cjs.hasGlyphEnvelope(preset)) {
    return renderGlyphWarp(element, paragraphs, context);
  }
  return renderPathWarp(element, paragraphs, context);
}
function segmentFont(segment, elementStyle) {
  const s = segment.style ?? {};
  const family = s.fontFamily || elementStyle.fontFamily;
  return {
    fontFamily: family ? pptx.getSubstituteFontFamily(family) : chunk23WEOWLT_cjs.DEFAULT_FONT_FAMILY,
    fontSizePx: s.fontSize ?? elementStyle.fontSize ?? 18,
    bold: s.bold ?? elementStyle.bold,
    italic: s.italic ?? elementStyle.italic
  };
}
function renderGlyphWarp(element, paragraphs, context) {
  const style = element.textStyle;
  const preset = style.textWarpPreset;
  const width = Math.max(element.width, 1);
  const height = Math.max(element.height, 1);
  const svg = chunkSAW5MK3X_cjs.createSvgEl(context.document, "svg", {
    viewBox: `0 0 ${width} ${height}`,
    "aria-hidden": "true"
  });
  svg.setAttribute("class", "pptxv-wordart");
  svg.setAttribute("style", "position:absolute;inset:0;width:100%;height:100%;overflow:visible");
  const perLine = chunkYKJD2CKV_cjs.buildGlyphEnvelopeBlock(
    preset,
    paragraphs.map(
      (paragraph) => paragraph.segments.map((seg, i) => ({
        text: seg.text,
        font: segmentFont(seg, style),
        segmentIndex: i
      }))
    ),
    width,
    height,
    style.align,
    style.textWarpAdj,
    style.textWarpAdj2,
    getGlyphOutline,
    style
  );
  paragraphs.forEach((paragraph, lineIndex) => {
    const segments = paragraph.segments;
    const glyphs = perLine[lineIndex] ?? [];
    glyphs.forEach((g, glyphIndex) => {
      const paint = chunkYKJD2CKV_cjs.resolveWarpRunPaint(segments[g.segmentIndex], style);
      const fill = paint.fill;
      const textAttrs = {
        fill,
        "font-family": paint.fontFamily,
        "font-size": paint.fontSizePx,
        "font-weight": paint.fontWeight,
        "font-style": paint.fontStyle,
        "text-decoration": paint.textDecoration
      };
      if (g.outlinePath) {
        const path = chunkSAW5MK3X_cjs.createSvgEl(context.document, "path", { d: g.outlinePath, fill });
        svg.appendChild(path);
        return;
      }
      if (!g.slices || g.slices.length <= 1) {
        const text = chunkSAW5MK3X_cjs.createSvgEl(context.document, "text", {
          x: g.x,
          y: g.y,
          transform: g.transform,
          ...textAttrs
        });
        text.textContent = g.char;
        svg.appendChild(text);
        return;
      }
      const group = chunkSAW5MK3X_cjs.createSvgEl(context.document, "g", {
        "data-glyph-slices": g.slices.length
      });
      g.slices.forEach((slice, sliceIndex) => {
        const clipId = `${chunk23WEOWLT_cjs.svgIdToken(element.id)}-warp-l${lineIndex}-g${glyphIndex}-s${sliceIndex}`;
        const clipPath = chunkSAW5MK3X_cjs.createSvgEl(context.document, "clipPath", {
          id: clipId,
          clipPathUnits: "userSpaceOnUse"
        });
        clipPath.appendChild(
          chunkSAW5MK3X_cjs.createSvgEl(context.document, "rect", {
            x: slice.clipX0,
            y: -1e5,
            width: slice.clipX1 - slice.clipX0,
            height: 2e5
          })
        );
        group.appendChild(clipPath);
        const text = chunkSAW5MK3X_cjs.createSvgEl(context.document, "text", {
          x: g.x,
          y: g.y,
          transform: slice.transform,
          "clip-path": `url(#${clipId})`,
          ...textAttrs
        });
        text.textContent = g.char;
        group.appendChild(text);
      });
      svg.appendChild(group);
    });
  });
  return svg;
}
function renderPathWarp(element, paragraphs, context) {
  const style = element.textStyle;
  const preset = style.textWarpPreset;
  const svg = chunkSAW5MK3X_cjs.createSvgEl(context.document, "svg", {
    viewBox: `0 0 ${Math.max(element.width, 1)} ${Math.max(element.height, 1)}`,
    preserveAspectRatio: "none",
    "aria-hidden": "true"
  });
  svg.setAttribute("class", "pptxv-wordart");
  svg.setAttribute("style", "position:absolute;inset:0;width:100%;height:100%;overflow:visible");
  const defs = chunkSAW5MK3X_cjs.createSvgEl(context.document, "defs");
  const layouts = chunkYKJD2CKV_cjs.warpParagraphLayouts(
    preset,
    element.width,
    element.height,
    paragraphs,
    style.textWarpAdj,
    style.textWarpAdj2,
    style
  );
  paragraphs.forEach((paragraph, index) => {
    const id = `${chunk23WEOWLT_cjs.svgIdToken(element.id)}-warp-${index}`;
    defs.appendChild(
      chunkSAW5MK3X_cjs.createSvgEl(context.document, "path", {
        id,
        d: layouts[index]?.d
      })
    );
    const text = chunkSAW5MK3X_cjs.createSvgEl(context.document, "text", {
      fill: style.color ?? "#000000",
      "font-family": style.fontFamily ? pptx.getSubstituteFontFamily(style.fontFamily) : chunk23WEOWLT_cjs.DEFAULT_FONT_FAMILY,
      "font-size": style.fontSize ?? 18,
      "font-weight": chunk2UF7LPUU_cjs.fontWeightAttribute(style.fontFamily, style.bold),
      "font-style": chunk2UF7LPUU_cjs.resolveFontItalic(style.fontFamily, style.italic) ? "italic" : void 0
    });
    const textPath = chunkSAW5MK3X_cjs.createSvgEl(context.document, "textPath", {
      href: `#${id}`,
      startOffset: "50%",
      "text-anchor": "middle"
    });
    const fit = layouts[index]?.fitScale ?? 1;
    for (const segment of paragraph.segments) {
      const paint = chunkYKJD2CKV_cjs.resolveWarpRunPaint(segment, style);
      const tspan = chunkSAW5MK3X_cjs.createSvgEl(context.document, "tspan", {
        fill: paint.fill,
        "font-family": paint.fontFamily,
        "font-size": paint.fontSizePx * fit,
        "font-weight": paint.fontWeight ?? "normal",
        "font-style": paint.fontStyle ?? "normal",
        "text-decoration": paint.textDecoration
      });
      tspan.textContent = segment.text;
      textPath.appendChild(tspan);
    }
    text.appendChild(textPath);
    svg.appendChild(text);
  });
  svg.insertBefore(defs, svg.firstChild);
  return svg;
}

// src/pptx/dom/elements/text-shape.ts
var renderTextShapeElement = (element, zIndex, context) => {
  const container = chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex);
  const animState = context.presentationStates?.get(element.id);
  const background = chunkYKJD2CKV_cjs.getBackgroundAnimationState(element, context.presentationStates);
  const visualState = background ?? animState;
  const shape = getShapeFillStrokeStyle(
    element,
    visualState?.animatesFill,
    visualState?.animatesStroke
  );
  const merged = { ...container, ...shape };
  const bleedPatch = chunkYKJD2CKV_cjs.abuttingEdgeBleedStyle(element, context.edgeBleeds?.get(element.id), merged);
  const beforeBleed = { ...merged };
  Object.assign(merged, bleedPatch);
  const transform = chunkSAW5MK3X_cjs.composeTransforms(container["transform"], shape["transform"]);
  if (transform !== void 0) {
    merged["transform"] = transform;
  }
  const layers = chunkYKJD2CKV_cjs.getBackgroundAnimationLayers(element, merged, background);
  const el = chunkSAW5MK3X_cjs.createEl(context.document, "div", "pptxv-element pptxv-shape", layers.box);
  el.dataset.elementId = element.id;
  markAbuttingEdgeBleed(el, bleedPatch, beforeBleed);
  const paint = layers.paint ? chunkSAW5MK3X_cjs.createEl(context.document, "div", void 0, layers.paint) : el;
  if (paint !== el) {
    paint.dataset.animId = layers.targetId;
    paint.dataset.pptxAnimationLayer = "background";
    el.appendChild(paint);
  }
  if (context.interactive && !context.presenting) {
    const hitTargetStyle = chunkYKJD2CKV_cjs.elementHitTargetStyle(element);
    if (hitTargetStyle) {
      const hitTarget = chunkSAW5MK3X_cjs.createEl(context.document, "div", void 0, hitTargetStyle);
      hitTarget.setAttribute("aria-hidden", "true");
      hitTarget.setAttribute("data-pptx-hit-target", "true");
      el.appendChild(hitTarget);
    }
  }
  const fillLayer = renderShapeFillLayer(context.document, element);
  if (fillLayer) {
    paint.appendChild(fillLayer);
  }
  const subpathFill = renderShapeSubpathFillOverlay(context.document, element);
  if (subpathFill) {
    paint.appendChild(subpathFill);
  }
  const extrusion = renderExtrusionOverlay(context.document, element);
  if (extrusion) {
    paint.appendChild(extrusion);
  }
  const filterDefs = renderShapeFilterDefs(context.document, element);
  if (filterDefs) {
    paint.appendChild(filterDefs);
  }
  const fillOverlay = renderShapeFillOverlay(context.document, element);
  if (fillOverlay) {
    paint.appendChild(fillOverlay);
  }
  const gradientOutline = renderStrokeOutline(context.document, element);
  if (gradientOutline) {
    paint.appendChild(gradientOutline);
  }
  const hollowHit = renderHollowHitOutline(context.document, element);
  if (hollowHit) {
    paint.appendChild(hollowHit);
  }
  const reflection = renderReflectionOverlay(context.document, element, context.mediaDataUrls);
  if (reflection) {
    paint.appendChild(reflection);
  }
  const equation = renderEquations(element, context);
  const warped = equation ? null : renderWarpedText(element, context);
  if (equation) {
    el.appendChild(equation);
  } else if (warped) {
    el.appendChild(warped);
  } else {
    const linkedSegments = chunkYKJD2CKV_cjs.getOverflowSegments(element, context.slide?.elements);
    const paragraphs = chunkYKJD2CKV_cjs.highlightFindMatches(
      chunkYKJD2CKV_cjs.buildParagraphs(element, context.fieldContext, linkedSegments),
      context.findHighlights?.get(element.id)
    );
    const hasText = paragraphs.some((p) => p.runs.length > 0 || p.bulletMarker !== void 0);
    if (hasText) {
      el.appendChild(
        renderTextBlock(context.document, paragraphs, getTextBlockStyle(element), {
          elementId: element.id,
          states: context.presentationStates
        })
      );
    } else {
      const mode = context.interactive && !context.presenting ? "edit" : "present";
      const prompt = chunkYKJD2CKV_cjs.placeholderPromptDescriptor(element, mode);
      if (prompt) {
        const hint = chunkSAW5MK3X_cjs.createEl(context.document, "div", "pptxv-placeholder-prompt", {
          ...getTextBlockStyle(element),
          ...prompt.style
        });
        hint.textContent = prompt.text;
        el.appendChild(hint);
      }
    }
  }
  return el;
};

// src/pptx/dom/elements/index.ts
function registerBuiltInRenderers(registry) {
  registry.register("text", renderTextShapeElement);
  registry.register("shape", renderTextShapeElement);
  registry.register("image", renderImageElement);
  registry.register("picture", renderImageElement);
  registry.register("group", renderGroupElement);
  registry.register("connector", renderConnectorElement);
  registerRichMediaRenderers(registry);
  registerExtraRenderers(registry);
  registry.setFallback(renderPlaceholderElement);
  return registry;
}
function createDefaultRegistry() {
  const registry = registerBuiltInRenderers(chunkYCZ6I3OF_cjs.createElementRendererRegistry());
  registerTableChartRenderers(registry);
  return registry;
}
function createLazyChartRegistry() {
  const registry = registerBuiltInRenderers(chunkYCZ6I3OF_cjs.createElementRendererRegistry());
  registry.register("table", renderTableElement);
  registry.register("chart", renderLazyChartElement);
  return registry;
}

// src/pptx/dom/activex-controls-overlay.ts
function buildActiveXControlsOverlay(doc, controls, canvasSize) {
  const overlay = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-activex-overlay", {
    position: "absolute",
    inset: "0",
    pointerEvents: "none",
    zIndex: "40"
  });
  controls.forEach((control, index) => {
    const view = chunkYKJD2CKV_cjs.getActiveXControlOverlayView(control, canvasSize, index);
    const style = {
      position: "absolute",
      left: `${view.left}px`,
      top: `${view.top}px`,
      width: `${view.width}px`,
      height: `${view.height}px`
    };
    if (view.className === "image" && view.imageUrl) {
      const img = chunkSAW5MK3X_cjs.createEl(doc, "img", "pptxv-activex-overlay-image", style);
      img.src = view.imageUrl;
      img.alt = view.label;
      img.setAttribute("draggable", "false");
      img.title = `ActiveX control: ${view.label}`;
      overlay.appendChild(img);
      return;
    }
    const badge = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-activex-overlay-placeholder", style);
    badge.title = `ActiveX control: ${view.label} (interactive controls are not supported in the viewer)`;
    badge.textContent = view.label;
    overlay.appendChild(badge);
  });
  return overlay;
}

// src/pptx/dom/slide-stage.ts
function renderSlideStage(options) {
  const { document: doc, canvasSize, mediaDataUrls, registry, t } = options;
  const allowed = options.linkedContent === true;
  const slide = chunkYKJD2CKV_cjs.linkedContentView(options.slide, allowed);
  const model = modelElementLookup(options.slide, allowed || slide === options.slide);
  const scale = options.scale ?? 1;
  const interactive = options.interactive ?? false;
  const stage = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-stage", {
    width: `${canvasSize.width}px`,
    height: `${canvasSize.height}px`,
    transform: `scale(${scale})`,
    transformOrigin: "top left",
    position: "relative",
    overflow: "hidden",
    // Motion-path keyframes translate by a fraction of the SLIDE (a CSS
    // `translate(%)` would resolve against the ELEMENT box instead and make a
    // small shape barely move), so every stage publishes its own size for
    // those `calc()` offsets. Set here rather than at the call sites so the
    // editing stage and the presentation stage can never disagree.
    "--pptx-slide-w": `${canvasSize.width}px`,
    "--pptx-slide-h": `${canvasSize.height}px`,
    "--pptxv-grid-size": `${options.gridSpacingPx ?? 10}px`,
    // One device pixel in slide px: thin strokes stay visible on screen.
    ...chunkFI2ATACZ_cjs.deviceStrokeStageStyle(scale),
    ...chunkIRNHCNLL_cjs.getSlideBackgroundStyle(slide, { widthPx: canvasSize.width, heightPx: canvasSize.height })
  });
  if (interactive || options.reading) {
    stage.setAttribute("role", "region");
    stage.setAttribute("aria-roledescription", "slide");
    stage.setAttribute("aria-label", t("pptx.canvas.slide"));
  }
  let renderedNodes = [];
  const hasZoomElement = (elements) => {
    for (let i = 0; i < elements.length; i++) {
      const el = elements[i];
      if (el.type === "zoom") return true;
      if (el.type === "group" && hasZoomElement(el.children)) return true;
    }
    return false;
  };
  const context = {
    reading: options.reading,
    document: doc,
    slide,
    slides: options.slides && (allowed || hasZoomElement(slide.elements)) ? chunkYKJD2CKV_cjs.linkedContentView(options.slides, allowed) : options.slides,
    currentSlideIndex: options.currentSlideIndex,
    onZoomClick: options.onZoomClick,
    canvasSize,
    scale,
    mediaDataUrls,
    colorScheme: options.colorScheme,
    fontScheme: options.fontScheme,
    formatScheme: options.formatScheme,
    tableStyleMap: options.tableStyleMap && chunkYKJD2CKV_cjs.linkedContentView(options.tableStyleMap, allowed),
    fieldContext: options.fieldContext,
    findHighlights: options.findHighlights,
    presentationStates: options.presentationStates,
    t,
    smartArt3D: options.smartArt3D ?? false,
    surfaceChart3D: options.surfaceChart3D ?? false,
    barChart3D: options.barChart3D ?? false,
    lineChart3D: options.lineChart3D ?? false,
    areaChart3D: options.areaChart3D ?? false,
    pieChart3D: options.pieChart3D ?? false,
    presenting: options.presenting ?? false,
    interactive,
    onSmartArtNodeTextChange: modelCallback(options.onSmartArtNodeTextChange, model),
    onSmartArtNodeFillChange: modelCallback(options.onSmartArtNodeFillChange, model),
    onChartPointChange: modelCallback(options.onChartPointChange, model),
    onTableResizeColumns: modelCallback(options.onTableResizeColumns, model),
    onTableResizeRow: modelCallback(options.onTableResizeRow, model),
    chartPartSelection: options.chartPartSelection,
    onChartPartSelect: modelCallback(options.onChartPartSelect, model),
    selectedElementIds: options.selectedElementIds,
    edgeBleeds: chunkYKJD2CKV_cjs.resolveStageEdgeBleeds(void 0, slide, options.selectedElementIds),
    registry,
    renderElement(element, zIndex) {
      if (!chunkYKJD2CKV_cjs.isElementRendered(element)) {
        return null;
      }
      const before = renderedNodes?.length ?? 0;
      const node = chunkYKJD2CKV_cjs.guardElementRender(
        element,
        () => registry.resolve(element.type)(element, zIndex, context),
        {
          slideId: slide.id,
          onElementRenderError: options.onElementRenderError,
          failures: options.elementRenderFailures,
          onFailure: () => {
            for (const orphan of renderedNodes?.splice(before) ?? []) {
              disposePptxRenderStage(orphan);
            }
          }
        }
      );
      if (node) renderedNodes?.push(node);
      if (node && interactive && "setAttribute" in node) {
        const templateLocked = chunk3CYWRMYZ_cjs.isTemplateElementId(element.id) && !options.templateEditing;
        if (templateLocked) {
          node.style.pointerEvents = "none";
        }
        node.setAttribute("data-pptx-element", "true");
      }
      if (node && element.type !== "text" && element.type !== "shape" && element.type !== "connector" && chunkYKJD2CKV_cjs.shouldRenderHitTarget(interactive, options.presenting ?? false)) {
        const hitTargetStyle = chunkYKJD2CKV_cjs.elementHitTargetStyle(element);
        if (hitTargetStyle) {
          const hitTarget = chunkSAW5MK3X_cjs.createEl(doc, "div", void 0, hitTargetStyle);
          hitTarget.setAttribute("aria-hidden", "true");
          hitTarget.setAttribute("data-pptx-hit-target", "true");
          node.appendChild(hitTarget);
        }
      }
      return node;
    }
  };
  try {
    options.captureContext?.(context);
    slide.elements.forEach((element, index) => {
      const node = context.renderElement(element, index);
      if (node) {
        stage.appendChild(node);
      }
    });
    if (interactive || options.reading) {
      chunkYKJD2CKV_cjs.applyRenderedElementAccessibility(stage, slide.elements, {
        presenting: options.presenting ?? false
      });
    }
    if (interactive) {
      chunkYKJD2CKV_cjs.applyElementActionAffordances(
        stage,
        slide.elements.filter(
          (element) => options.templateEditing || !chunk3CYWRMYZ_cjs.isTemplateElementId(element.id)
        ),
        {
          canInteract: true,
          presenting: options.presenting ?? false,
          labels: chunkKCPJIUXR_cjs.actionAffordanceLabels((key) => t(key))
        }
      );
    }
    if (slide.activeXControls && slide.activeXControls.length > 0) {
      stage.appendChild(buildActiveXControlsOverlay(doc, slide.activeXControls, canvasSize));
    }
    if (options.exposeElementIds === false) {
      chunkYKJD2CKV_cjs.stripElementIdMarkers(stage);
    }
    return stage;
  } catch (error) {
    for (const node of renderedNodes ?? []) disposePptxRenderStage(node);
    disposePptxRenderStage(stage);
    throw error;
  } finally {
    renderedNodes = void 0;
  }
}
function modelElementLookup(slide, unchanged) {
  if (unchanged) {
    return (element) => element;
  }
  const byId = /* @__PURE__ */ new Map();
  const index = (elements) => {
    for (const element of elements) {
      byId.set(element.id, element);
      if (element.type === "group") {
        index(element.children);
      }
    }
  };
  index(slide.elements);
  return (element) => byId.get(element.id) ?? element;
}
function modelCallback(callback, model) {
  return callback && ((element, ...args) => callback(model(element), ...args));
}
function disposePptxRenderStage(stage) {
  chunkRW3O45XF_cjs.disposeChartPixelSubscriptions(stage);
  chunkYKJD2CKV_cjs.disposeMediaControlBars(stage);
}

exports.appendRunContent = appendRunContent;
exports.applyMediaPresentingState = applyMediaPresentingState;
exports.buildActiveXControlsOverlay = buildActiveXControlsOverlay;
exports.buildOleIcon = buildOleIcon;
exports.buildReflectionMirrorContent = buildReflectionMirrorContent;
exports.buildStrokeSvg = buildStrokeSvg;
exports.createDefaultRegistry = createDefaultRegistry;
exports.createLazyChartRegistry = createLazyChartRegistry;
exports.deckHasPptxCharts = deckHasPptxCharts;
exports.disposePptxRenderStage = disposePptxRenderStage;
exports.enableTableResize = enableTableResize;
exports.getGlyphOutline = getGlyphOutline;
exports.getShapeFillStrokeStyle = getShapeFillStrokeStyle;
exports.getTextBlockStyle = getTextBlockStyle;
exports.glyphOutlineFontCache = glyphOutlineFontCache;
exports.hasPptxCharts = hasPptxCharts;
exports.loadPptxChartEngine = loadPptxChartEngine;
exports.markAbuttingEdgeBleed = markAbuttingEdgeBleed;
exports.onPptxChartEngine = onPptxChartEngine;
exports.pptxChartEngine = pptxChartEngine;
exports.registerExtraRenderers = registerExtraRenderers;
exports.registerRichMediaRenderers = registerRichMediaRenderers;
exports.registerTableChartRenderers = registerTableChartRenderers;
exports.renderConnectorElement = renderConnectorElement;
exports.renderContentPartElement = renderContentPartElement;
exports.renderEquations = renderEquations;
exports.renderExtrusionOverlay = renderExtrusionOverlay;
exports.renderGroupElement = renderGroupElement;
exports.renderHollowHitOutline = renderHollowHitOutline;
exports.renderImageElement = renderImageElement;
exports.renderInkElement = renderInkElement;
exports.renderLazyChartElement = renderLazyChartElement;
exports.renderMediaElement = renderMediaElement;
exports.renderModel3dElement = renderModel3dElement;
exports.renderOleElement = renderOleElement;
exports.renderPlaceholderElement = renderPlaceholderElement;
exports.renderReflectionOverlay = renderReflectionOverlay;
exports.renderShapeFillLayer = renderShapeFillLayer;
exports.renderShapeFillOverlay = renderShapeFillOverlay;
exports.renderShapeFilterDefs = renderShapeFilterDefs;
exports.renderShapeSubpathFillOverlay = renderShapeSubpathFillOverlay;
exports.renderSlideStage = renderSlideStage;
exports.renderStrokeOutline = renderStrokeOutline;
exports.renderTableElement = renderTableElement;
exports.renderTextBlock = renderTextBlock;
exports.renderTextShapeElement = renderTextShapeElement;
exports.renderWarpedText = renderWarpedText;
exports.renderZoomElement = renderZoomElement;
exports.stripAbuttingEdgeBleeds = stripAbuttingEdgeBleeds;
exports.wireMediaFullscreenOverlay = wireMediaFullscreenOverlay;
