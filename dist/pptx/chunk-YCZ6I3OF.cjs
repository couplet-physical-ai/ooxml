'use strict';

var chunkSAW5MK3X_cjs = require('./chunk-SAW5MK3X.cjs');
var chunkTQCABOK2_cjs = require('./chunk-TQCABOK2.cjs');
var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');
var chunk2UF7LPUU_cjs = require('./chunk-2UF7LPUU.cjs');
var chunkRAJSISPT_cjs = require('./chunk-RAJSISPT.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');

// src/pptx/dom/elements/smartart-editable.ts
var NODE_SELECTOR = "[data-smartart-node-id]";
function nodeTarget(target) {
  return target instanceof Element ? target.closest(NODE_SELECTOR) : null;
}
function enableSmartArtEditing(chrome, element, context) {
  const data = element.smartArtData;
  if (!data || !context.onSmartArtNodeTextChange && !context.onSmartArtNodeFillChange || !chunkPOUQZENC_cjs.canDrillDown(element)) {
    return;
  }
  let editor = null;
  let swatches = null;
  let hideTimer;
  const cancelHide = () => clearTimeout(hideTimer);
  const ignoredHover = (event) => chrome.closest(`[${chunkYKJD2CKV_cjs.SMARTART_3D_EDIT_LAYER_ATTRIBUTE}]`) !== null && !chunkYKJD2CKV_cjs.isForwardedEditLayerEvent(event);
  const closeEditor = (input = editor) => {
    if (!input || input !== editor) {
      return;
    }
    editor = null;
    input.remove();
  };
  chrome.addEventListener("dblclick", (event) => {
    const target = nodeTarget(event.target);
    const nodeId = target?.dataset.smartartNodeId;
    if (!target || !nodeId || !context.onSmartArtNodeTextChange) {
      return;
    }
    event.stopPropagation();
    const textNode = target.querySelector("text");
    const textRect = textNode ? chunk2UF7LPUU_cjs.measureSvgViewportRect(textNode) : null;
    const rect = textRect && textRect.width > 0 ? textRect : chunk2UF7LPUU_cjs.measureSvgViewportRect(target);
    if (!rect) {
      return;
    }
    closeEditor();
    swatches?.remove();
    const input = chunkSAW5MK3X_cjs.createEl(chrome.ownerDocument, "textarea", "pptxv-smartart-node-editor", {
      position: "absolute",
      left: `${rect.left - 4}px`,
      top: `${rect.top - 4}px`,
      width: `${Math.max(48, rect.width + 8)}px`,
      height: `${Math.max(30, rect.height + 8)}px`,
      zIndex: "12",
      boxSizing: "border-box",
      padding: "4px",
      resize: "none",
      border: "2px solid #60a5fa",
      borderRadius: "4px",
      outline: "none",
      background: "rgba(255,255,255,0.96)",
      color: "#111827",
      textAlign: "center"
    });
    editor = input;
    input.value = chunk2UF7LPUU_cjs.findSmartArtNodeText(data, nodeId) ?? "";
    const commit = () => {
      if (input !== editor) {
        return;
      }
      const value = input.value;
      closeEditor(input);
      context.onSmartArtNodeTextChange?.(element, nodeId, value);
    };
    input.addEventListener("blur", commit, { once: true });
    input.addEventListener("keydown", (keyEvent) => {
      if (keyEvent.key === "Escape") {
        keyEvent.preventDefault();
        closeEditor(input);
      } else if (keyEvent.key === "Enter" && !keyEvent.shiftKey) {
        keyEvent.preventDefault();
        commit();
      }
    });
    input.addEventListener("pointerdown", (pointerEvent) => pointerEvent.stopPropagation());
    chrome.appendChild(input);
    input.focus();
    input.select();
  });
  chrome.addEventListener("mouseover", (event) => {
    if (ignoredHover(event)) {
      return;
    }
    const target = nodeTarget(event.target);
    const nodeId = target?.dataset.smartartNodeId;
    if (!target || !nodeId || !context.onSmartArtNodeFillChange || editor) {
      return;
    }
    cancelHide();
    swatches?.remove();
    const rect = chunk2UF7LPUU_cjs.measureSvgViewportRect(target);
    if (!rect) {
      return;
    }
    swatches = chunkSAW5MK3X_cjs.createEl(chrome.ownerDocument, "div", "pptxv-smartart-node-swatches", {
      position: "absolute",
      left: `${Math.max(0, rect.left)}px`,
      top: `${Math.max(0, rect.top - 26)}px`,
      zIndex: "11",
      display: "flex",
      gap: "4px",
      padding: "4px",
      border: "1px solid rgba(148,163,184,0.7)",
      borderRadius: "6px",
      background: "rgba(15,23,42,0.96)",
      boxShadow: "0 4px 12px rgba(0,0,0,0.35)"
    });
    swatches.setAttribute("role", "group");
    swatches.setAttribute("aria-label", context.t("pptx.smartArt.fillColor"));
    for (const color of chunk2UF7LPUU_cjs.smartArtNodeSwatches(chunkRAJSISPT_cjs.resolvePalette(data))) {
      const button = chunkSAW5MK3X_cjs.createEl(chrome.ownerDocument, "button", "", {
        width: "18px",
        height: "18px",
        padding: "0",
        border: "1px solid rgba(255,255,255,0.8)",
        borderRadius: "4px",
        background: color,
        cursor: "pointer"
      });
      button.type = "button";
      button.setAttribute("data-pptx-compact", "");
      button.setAttribute("aria-label", `${context.t("pptx.smartArt.fillColor")} ${color}`);
      button.addEventListener("click", (clickEvent) => {
        clickEvent.stopPropagation();
        context.onSmartArtNodeFillChange?.(element, nodeId, color);
        swatches?.remove();
        swatches = null;
      });
      swatches.appendChild(button);
    }
    swatches.addEventListener("mouseenter", cancelHide);
    swatches.addEventListener("mouseleave", () => {
      swatches?.remove();
      swatches = null;
    });
    chrome.appendChild(swatches);
  });
  chrome.addEventListener("mouseout", (event) => {
    if (ignoredHover(event)) {
      return;
    }
    const target = nodeTarget(event.target);
    const to = event.relatedTarget;
    if (!target || !swatches || to instanceof Node && (target.contains(to) || swatches.contains(to))) {
      return;
    }
    cancelHide();
    hideTimer = setTimeout(() => {
      swatches?.remove();
      swatches = null;
    }, 150);
  });
}

// src/pptx/dom/elements/smartart-svg.ts
function appendSvgTextLines(doc, parent, options) {
  const textEl = chunkSAW5MK3X_cjs.createSvgEl(doc, "text", {
    x: options.x,
    "text-anchor": options.textAnchor ?? "middle",
    "dominant-baseline": options.dominantBaseline ?? "central",
    fill: options.fill,
    "font-size": options.fontSize,
    "font-family": options.fontFamily,
    "font-weight": options.fontWeight,
    "font-style": options.fontStyle
  });
  for (const line of options.lines) {
    const tspan = chunkSAW5MK3X_cjs.createSvgEl(doc, "tspan", { x: options.x, y: line.y });
    tspan.textContent = line.text;
    textEl.appendChild(tspan);
  }
  parent.appendChild(textEl);
}
function buildSvgGradientDefs(doc, gradient) {
  const defs = chunkSAW5MK3X_cjs.createSvgEl(doc, "defs");
  const server = gradient.kind === "radial" ? chunkSAW5MK3X_cjs.createSvgEl(doc, "radialGradient", {
    id: gradient.id,
    cx: gradient.cx,
    cy: gradient.cy,
    r: gradient.r
  }) : chunkSAW5MK3X_cjs.createSvgEl(doc, "linearGradient", {
    id: gradient.id,
    x1: gradient.x1,
    y1: gradient.y1,
    x2: gradient.x2,
    y2: gradient.y2
  });
  for (const stop of gradient.stops) {
    server.appendChild(
      chunkSAW5MK3X_cjs.createSvgEl(doc, "stop", {
        offset: stop.offset,
        "stop-color": stop.color,
        "stop-opacity": stop.opacity
      })
    );
  }
  defs.appendChild(server);
  return defs;
}
var SMARTART_SVG_STYLE = "width:100%;height:100%;pointer-events:none;display:block";

// src/pptx/dom/elements/smartart-fallback.ts
function buildSmartArtFallbackSvg(doc, layout, a11yNodes = [], nodeIds = []) {
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    viewBox: layout.viewBox,
    preserveAspectRatio: "xMidYMid meet",
    "data-layout-family": layout.family
  });
  svg.setAttribute("class", "pptxv-smartart-svg");
  svg.setAttribute("style", SMARTART_SVG_STYLE);
  for (const conn of layout.connectors) {
    const paint = chunkYKJD2CKV_cjs.smartArtConnectorPaint(conn);
    svg.appendChild(
      chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
        d: paint.d,
        fill: "none",
        stroke: paint.stroke,
        "stroke-width": paint.strokeWidth,
        opacity: paint.opacity,
        "stroke-dasharray": paint.dash
      })
    );
  }
  const labelsById = new Map(a11yNodes.map((node) => [node.id, node.label]));
  for (const [index, node] of layout.nodes.entries()) {
    const nodeId = nodeIds[index];
    const label = nodeId ? labelsById.get(nodeId) : a11yNodes[index]?.label;
    svg.appendChild(buildFallbackNode(doc, node, layout.shadowFilter, label, nodeId));
  }
  return svg;
}
function buildFallbackNode(doc, node, shadowFilter, a11yLabel, nodeId) {
  const g = chunkSAW5MK3X_cjs.createSvgEl(doc, "g");
  if (nodeId) {
    g.dataset.smartartNodeId = nodeId;
    g.style.pointerEvents = "auto";
    g.style.cursor = "text";
  }
  if (a11yLabel) {
    g.setAttribute("role", "img");
    g.setAttribute("aria-label", a11yLabel);
    const title = chunkSAW5MK3X_cjs.createSvgEl(doc, "title");
    title.textContent = a11yLabel;
    g.appendChild(title);
  }
  if (shadowFilter) {
    g.style.filter = shadowFilter;
  }
  const paint = {
    fill: node.fill,
    stroke: node.stroke,
    "stroke-width": node.strokeWidth,
    opacity: node.opacity
  };
  if (node.kind === "circle") {
    g.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "circle", { cx: node.cx, cy: node.cy, r: node.r, ...paint }));
  } else if (node.kind === "polygon") {
    g.appendChild(chunkSAW5MK3X_cjs.createSvgEl(doc, "polygon", { points: node.points, ...paint }));
  } else {
    g.appendChild(
      chunkSAW5MK3X_cjs.createSvgEl(doc, "rect", {
        x: node.x,
        y: node.y,
        width: node.width,
        height: node.height,
        rx: node.rx,
        ...paint
      })
    );
  }
  const label = chunkYKJD2CKV_cjs.smartArtNodeLabel(node);
  if (label.visible) {
    appendSvgTextLines(doc, g, {
      lines: label.lines,
      x: label.x,
      fill: label.fill,
      fontSize: label.fontSize,
      textAnchor: label.textAnchor,
      dominantBaseline: label.dominantBaseline,
      fontWeight: label.fontWeight,
      fontStyle: label.fontStyle
    });
  }
  return g;
}

// src/pptx/dom/elements/smartart.ts
var renderSmartArtElement = (element, zIndex, context) => {
  if (element.type !== "smartArt") {
    return null;
  }
  if (context.smartArt3D) {
    return renderSmartArt3DElement(element, zIndex, context);
  }
  return renderSmartArtSvg(element, zIndex, context);
};
var smartArtLayoutCache = /* @__PURE__ */ new WeakMap();
var renderSmartArtSvg = (element, zIndex, context) => {
  if (element.type !== "smartArt") {
    return null;
  }
  const doc = context.document;
  const data = element.smartArtData;
  const wrapper = chunkSAW5MK3X_cjs.createEl(
    doc,
    "div",
    "pptxv-element pptxv-smartart",
    chunkYKJD2CKV_cjs.getContainerStyle(element, zIndex)
  );
  wrapper.dataset.elementId = element.id;
  wrapper.dataset.testid = `smartart-${data?.layout ?? "diagram"}`;
  const chrome = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-smartart-chrome", chunkRAJSISPT_cjs.buildChromeStyle(data?.chrome));
  chrome.style.position = "relative";
  wrapper.appendChild(chrome);
  const a11y = data ? chunkYKJD2CKV_cjs.buildSmartArtA11y(data) : void 0;
  if (a11y) {
    chrome.setAttribute("role", "img");
    chrome.setAttribute("aria-label", a11y.label);
  }
  const nodes = data?.nodes ?? [];
  const drawingShapes = data?.drawingShapes ?? [];
  const animationState = context.presentationStates?.get(element.id);
  const { nodes: revealedNodesFull } = chunkYKJD2CKV_cjs.resolveRevealedSmartArtNodes(
    nodes,
    animationState,
    data?.presLayoutVars
  );
  if (data && drawingShapes.length > 0) {
    const revealedShapes = chunkYKJD2CKV_cjs.resolveRevealedDrawingShapes(drawingShapes, nodes, animationState);
    chrome.appendChild(buildDrawingShapesSvg(doc, element.id, data, a11y.nodes, revealedShapes));
    enableSmartArtEditing(chrome, element, context);
    return wrapper;
  }
  if (data && nodes.length > 0) {
    const revealedNodes = revealedNodesFull;
    const palette = chunkRAJSISPT_cjs.resolvePalette(data);
    const style = data.style ?? "flat";
    let layout;
    if (!animationState) {
      const paletteKey = palette.join(",");
      const cached = smartArtLayoutCache.get(data);
      if (cached && cached.width === element.width && cached.height === element.height && cached.elementId === element.id && cached.style === style && cached.paletteKey === paletteKey) {
        layout = cached.layout;
      } else {
        layout = chunkRAJSISPT_cjs.computeSmartArtElementLayout(
          data,
          revealedNodes,
          { width: element.width, height: element.height },
          palette,
          style,
          element.id
        );
        smartArtLayoutCache.set(data, {
          width: element.width,
          height: element.height,
          elementId: element.id,
          style,
          paletteKey,
          layout
        });
      }
    } else {
      layout = chunkRAJSISPT_cjs.computeSmartArtElementLayout(
        data,
        revealedNodes,
        { width: element.width, height: element.height },
        palette,
        style,
        element.id
      );
    }
    chrome.appendChild(
      buildSmartArtFallbackSvg(
        doc,
        layout,
        a11y.nodes,
        chunkRAJSISPT_cjs.flattenNodes(revealedNodes).map((node) => node.id)
      )
    );
    enableSmartArtEditing(chrome, element, context);
    return wrapper;
  }
  const placeholder = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-smartart-placeholder", {
    width: "100%",
    height: "100%",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    fontSize: "11px",
    color: "rgba(255,255,255,0.8)",
    pointerEvents: "none"
  });
  placeholder.textContent = context.t("pptx.smartArt.placeholder");
  chrome.appendChild(placeholder);
  return wrapper;
};
function buildDrawingShapesSvg(doc, elementId, data, a11yNodes, revealedShapes) {
  const allShapes = data.drawingShapes ?? [];
  const style = data.style ?? "flat";
  const viewBox = chunkRAJSISPT_cjs.computeDrawingViewBox(allShapes);
  const rendered = chunkRAJSISPT_cjs.projectDrawingShapes(
    elementId,
    revealedShapes,
    viewBox,
    chunkRAJSISPT_cjs.resolvePalette(data),
    style
  );
  const shadow = chunkRAJSISPT_cjs.styleShadowFilter(style);
  const labelsById = new Map(a11yNodes.map((node) => [node.id, node.label]));
  const nodeIds = chunkYKJD2CKV_cjs.resolveRevealedDrawingShapeNodeIds(allShapes, revealedShapes, data.nodes);
  const svg = chunkSAW5MK3X_cjs.createSvgEl(doc, "svg", {
    viewBox: `0 0 ${viewBox.width} ${viewBox.height}`,
    preserveAspectRatio: "xMidYMid meet"
  });
  svg.setAttribute("class", "pptxv-smartart-svg");
  svg.setAttribute("style", SMARTART_SVG_STYLE);
  for (const [index, shape] of rendered.entries()) {
    const g = chunkSAW5MK3X_cjs.createSvgEl(doc, "g");
    const nodeId = nodeIds[index];
    if (nodeId) {
      g.dataset.smartartNodeId = nodeId;
      g.style.pointerEvents = "auto";
      g.style.cursor = "text";
    }
    const label = nodeId ? labelsById.get(nodeId) : void 0;
    if (label) {
      g.setAttribute("role", "img");
      g.setAttribute("aria-label", label);
      const title = chunkSAW5MK3X_cjs.createSvgEl(doc, "title");
      title.textContent = label;
      g.appendChild(title);
    }
    if (shadow) {
      g.style.filter = shadow;
    }
    if (shape.gradient) {
      g.appendChild(buildSvgGradientDefs(doc, shape.gradient));
    }
    if (shape.kind === "image") {
      const image = chunkSAW5MK3X_cjs.createSvgEl(doc, "image", {
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
        preserveAspectRatio: "xMidYMid meet",
        transform: shape.transform
      });
      image.setAttribute("href", shape.imageUrl ?? "");
      image.addEventListener(
        "load",
        (event) => chunkRAJSISPT_cjs.refreshSmartArtPictureImage(event, shape.pictureSource)
      );
      g.appendChild(image);
    } else if (shape.kind === "ellipse") {
      g.appendChild(
        chunkSAW5MK3X_cjs.createSvgEl(doc, "ellipse", {
          cx: shape.cx,
          cy: shape.cy,
          rx: shape.width / 2,
          ry: shape.height / 2,
          fill: shape.fill,
          "fill-opacity": shape.fillOpacity,
          stroke: shape.stroke,
          "stroke-width": shape.strokeWidth,
          transform: shape.transform
        })
      );
    } else if (shape.kind === "path") {
      g.appendChild(
        chunkSAW5MK3X_cjs.createSvgEl(doc, "path", {
          d: shape.pathData,
          fill: shape.fill,
          "fill-opacity": shape.fillOpacity,
          stroke: shape.stroke,
          "stroke-width": shape.strokeWidth,
          transform: shape.pathTransform
        })
      );
    } else {
      g.appendChild(
        chunkSAW5MK3X_cjs.createSvgEl(doc, "rect", {
          x: shape.x,
          y: shape.y,
          width: shape.width,
          height: shape.height,
          rx: shape.rx,
          fill: shape.fill,
          "fill-opacity": shape.fillOpacity,
          stroke: shape.stroke,
          "stroke-width": shape.strokeWidth,
          transform: shape.transform
        })
      );
    }
    if (shape.textLines.length > 0) {
      appendSvgTextLines(doc, g, {
        lines: shape.textLines,
        x: shape.textX,
        fill: shape.fontColor,
        fontSize: shape.fontSize,
        fontFamily: shape.fontFamily,
        fontWeight: shape.fontWeight,
        fontStyle: shape.fontStyle
      });
    }
    svg.appendChild(g);
  }
  return svg;
}

// src/pptx/dom/elements/smartart-3d.ts
var renderSmartArt3DElement = (element, zIndex, context) => {
  const wrapper = renderSmartArtSvg(element, zIndex, context);
  const spec = wrapper ? chunkTQCABOK2_cjs.resolveSmartArtThreeViewSpec(element, context.smartArt3D) : null;
  if (!wrapper || !spec) {
    return wrapper;
  }
  chunkSAW5MK3X_cjs.mountThreeViewInto(context.document, wrapper, {
    spec,
    interactive: Boolean(context.interactive) && !context.presenting,
    textStyle: context.presentationStates?.get(element.id)?.textStyle
  });
  if (context.onSmartArtNodeTextChange && context.interactive && !context.presenting) {
    const layer = renderSmartArtSvg(chunkYKJD2CKV_cjs.elementInLocalFrame(element), 0, context);
    if (layer) {
      layer.classList.add("pptxv-smartart-3d-edit-layer");
      layer.setAttribute(chunkYKJD2CKV_cjs.SMARTART_3D_EDIT_LAYER_ATTRIBUTE, "true");
      chunkYKJD2CKV_cjs.stripEditLayerMarkers(layer);
      layer.setAttribute("aria-hidden", "true");
      Object.assign(layer.style, { position: "absolute", inset: "0", zIndex: "1" });
      for (const svg of layer.querySelectorAll("svg")) {
        svg.style.opacity = "0";
      }
      wrapper.appendChild(layer);
      chunkYKJD2CKV_cjs.routeEditLayerPointerToNodes(layer);
    }
  }
  return wrapper;
};

// src/pptx/dom/registry.ts
function createElementRendererRegistry() {
  const renderers = /* @__PURE__ */ new Map();
  let fallback = () => null;
  return {
    register(type, renderer) {
      renderers.set(type, renderer);
    },
    unregister(type) {
      renderers.delete(type);
    },
    get(type) {
      return renderers.get(type);
    },
    has(type) {
      return renderers.has(type);
    },
    setFallback(renderer) {
      fallback = renderer;
    },
    resolve(type) {
      return renderers.get(type) ?? fallback;
    },
    registeredTypes() {
      return Array.from(renderers.keys()).sort();
    }
  };
}

exports.SMARTART_SVG_STYLE = SMARTART_SVG_STYLE;
exports.appendSvgTextLines = appendSvgTextLines;
exports.buildSmartArtFallbackSvg = buildSmartArtFallbackSvg;
exports.buildSvgGradientDefs = buildSvgGradientDefs;
exports.createElementRendererRegistry = createElementRendererRegistry;
exports.enableSmartArtEditing = enableSmartArtEditing;
exports.renderSmartArt3DElement = renderSmartArt3DElement;
exports.renderSmartArtElement = renderSmartArtElement;
exports.renderSmartArtSvg = renderSmartArtSvg;
