import { createReferenceTextMeasurer } from './chunk-NAKEBNZ7.js';
import { parseSvgPreview } from './chunk-WC5W64BE.js';
import { hasVisibleShapeContent, assertViewableDocument, ForeignVectorBudget, VISIO_IDENTITY_TRANSFORM, composeVisioTransform, visioSvgStrokeStyle, visioLineDashLengths, visioFillPatternTransform, visioRenderedGradientStops, visioStrokeGradient } from 'ooxml-core/visio/ui';
import { VISIO_VISIBILITY_LIMITS, resolveVisioPageVisibility, getVisioPageLayers, visioLineJumpPaths, visioBackgroundFieldShapes, projectPathData, createProjection, projectionMatrix, visioRotation3dMatrix, visioFilledArrow, layoutVisioArrowPath, visioOpenArrowPath, bevelMaterial, bevelLight, bevelHeightTable, extrudePaths, extrusionPathData, visioTabStarts, visioSmallCapsRuns, BEVEL_BLUR_WIDTHS } from 'ooxml-core/visio';
import { getSubstituteFontFamily } from 'ooxml-core/text';
import { pictureUrl } from 'ooxml-core/opc';

var VIEWER_LAYER_LIMITS = Object.freeze({
  overrides: VISIO_VISIBILITY_LIMITS.maxLayers,
  controls: 200
}), EMPTY_LAYER_OVERRIDES = Object.freeze([]);
function layerOverrideMaps(model, overrides) {
  if (!Array.isArray(overrides) || overrides.length > VIEWER_LAYER_LIMITS.overrides)
    throw new Error("The viewer exceeds the layer override limit.");
  let pages = new Map(model?.pages.map((page) => [page.id, page])), known = /* @__PURE__ */ new Map(), result = /* @__PURE__ */ new Map();
  for (let entry of overrides) {
    if (!entry || typeof entry.pageId != "string" || typeof entry.layerId != "string" || typeof entry.visible != "boolean")
      throw new Error("Layer visibility overrides require page and layer IDs and a boolean.");
    let page = pages.get(entry.pageId);
    if (!page) throw new Error("The layer override page does not belong to this document.");
    let ids = known.get(page.id);
    if (ids || known.set(page.id, ids = new Set(page.layers?.map((layer2) => layer2.id))), !ids.has(entry.layerId)) throw new Error("The layer does not belong to this page.");
    let values = result.get(page.id);
    if (values || result.set(page.id, values = /* @__PURE__ */ new Map()), values.has(entry.layerId)) throw new Error("Duplicate layer visibility override.");
    values.set(entry.layerId, entry.visible);
  }
  return result;
}
function survivingOverrides(model, overrides) {
  if (!overrides.length) return overrides;
  let pages = new Map(model.pages.map((page) => [page.id, page])), kept = overrides.filter(
    ({ pageId, layerId }) => pages.get(pageId)?.layers?.some((layer2) => layer2.id === layerId)
  );
  return kept.length === overrides.length ? overrides : Object.freeze(kept);
}
function documentVisibility(model, overrides = EMPTY_LAYER_OVERRIDES) {
  let maps = layerOverrideMaps(model, overrides), visible = /* @__PURE__ */ new WeakMap();
  for (let page of model?.pages ?? []) {
    let layerVisibilityOverrides = maps.get(page.id);
    for (let entry of resolveVisioPageVisibility(
      page,
      layerVisibilityOverrides ? { layerVisibilityOverrides } : {}
    ))
      visible.set(entry.shape, !entry.hidden);
  }
  return visible;
}
function visibleSelection(model, pageIndex, selection, visible) {
  let page = model?.pages[pageIndex];
  if (!model || !page || !selection) return false;
  let stack = [...getVisioPageLayers(model, page.id).find(
    (candidate) => candidate.id === (selection.pageId ?? page.id)
  )?.shapes ?? []];
  for (; stack.length; ) {
    let shape = stack.pop();
    if (shape.id === selection.id) return hasVisibleShapeContent(shape, visible);
    stack.push(...shape.children);
  }
  return false;
}

// src/visio/chart-painter.ts
var painter, loading, listeners = /* @__PURE__ */ new Set();
function loadVisioChartPainter() {
  return loading ??= import('ooxml-core/chart').then(
    (loaded) => {
      painter = loaded.renderChartSvg;
      let waiting = [...listeners];
      listeners.clear();
      for (let listener of waiting) listener();
    },
    (error) => {
      throw loading = void 0, error;
    }
  ), loading;
}
function visioChartPainter() {
  return painter || loadVisioChartPainter().catch(() => {
  }), painter;
}
function onVisioChartPainter(listener) {
  return painter ? () => {
  } : (listeners.add(listener), () => listeners.delete(listener));
}
function holdsChart(shapes) {
  return shapes.some((shape) => shape.embeddedObject !== void 0 || holdsChart(shape.children));
}
var hasVisioCharts = (document2) => document2.pages.some((page) => holdsChart(page.shapes));
function prepareVisioCharts(document2) {
  return painter || !hasVisioCharts(document2) ? void 0 : loadVisioChartPainter();
}
var MAX_CACHED = 512, stacks = /* @__PURE__ */ new Map();
function visioFontStack(family) {
  let cached = stacks.get(family);
  if (cached !== void 0) return cached;
  let stack = getSubstituteFontFamily(family);
  return stacks.size >= MAX_CACHED && stacks.clear(), stacks.set(family, stack), stack;
}
function drawingFontFamily(value) {
  let primary = primaryFontFamily(value);
  return visioFontStack(primary) === value ? primary : value;
}
function primaryFontFamily(value) {
  let trimmed = value.trim(), quote = trimmed[0];
  if (quote === '"' || quote === "'") {
    let end = trimmed.indexOf(quote, 1);
    return end < 0 ? trimmed.slice(1) : trimmed.slice(1, end);
  }
  return (trimmed.split(",")[0] ?? "").trim();
}
var gradientId = 0;
function fillPaint(style, defs, resources, world, pageHeight) {
  if (style.fillPattern) {
    let paint2 = style.fillPattern, pattern = svgElement("pattern");
    pattern.id = `visio-fill-${++gradientId}`, pattern.setAttribute("data-office-pattern", "image"), pattern.setAttribute("patternUnits", "userSpaceOnUse"), pattern.setAttribute("width", String(paint2.width)), pattern.setAttribute("height", String(paint2.height)), pattern.setAttribute("viewBox", "0 0 64 64");
    let transform = visioFillPatternTransform(world, pageHeight);
    transform && pattern.setAttribute("patternTransform", matrix(transform));
    let node = svgElement(resources.portable ? "use" : "image"), url = resources.imageUrl(paint2);
    return resources.portable ? node.setAttributeNS("http://www.w3.org/1999/xlink", "xlink:href", url) : node.setAttribute("href", url), node.setAttribute("width", "64"), node.setAttribute("height", "64"), node.setAttribute("image-rendering", "optimizeSpeed"), node.setAttribute("preserveAspectRatio", "none"), pattern.append(node), defs.append(pattern), `url(#${pattern.id})`;
  }
  if (!style.fillGradient) return safeColor(style.fill, "#fff");
  let paint = style.fillGradient;
  if (paint.type === "regions") {
    let stops = visioRenderedGradientStops(paint), pattern = svgElement("pattern");
    pattern.id = `visio-fill-${++gradientId}`, pattern.setAttribute("patternUnits", "objectBoundingBox"), pattern.setAttribute("patternContentUnits", "objectBoundingBox"), pattern.setAttribute("width", "1"), pattern.setAttribute("height", "1");
    let shapeCoordinates = paint.coordinateSpace === "shape";
    shapeCoordinates || pattern.setAttribute("patternTransform", "scale(1 -1)");
    for (let region of paint.regions) {
      let path = svgElement("path");
      path.setAttribute("shape-rendering", "crispEdges"), path.setAttribute(
        "d",
        region.points.map(
          (point, index) => `${index ? "L" : "M"} ${point[0]} ${shapeCoordinates ? point[1] : 1 - point[1]}`
        ).join(" ") + " z"
      ), path.setAttribute(
        "fill",
        gradientPaint(
          {
            type: "linear",
            start: shapeCoordinates ? region.start : [0, 0],
            end: shapeCoordinates ? region.end : [1, 0],
            stops
          },
          defs,
          resources,
          !shapeCoordinates,
          shapeCoordinates ? void 0 : region.angle
        )
      ), pattern.append(path);
    }
    return defs.append(pattern), `url(#${pattern.id})`;
  }
  return gradientPaint(paint, defs, resources);
}
function linePaint(style, defs, resources, world, pageHeight, size) {
  let gradient = visioStrokeGradient(style.lineGradient, style.lineWidth, size);
  return gradient ? fillPaint(
    { fill: style.lineColor, fillGradient: gradient },
    defs,
    resources,
    world,
    pageHeight
  ) : safeColor(style.lineColor);
}
function gradientPaint(paint, defs, resources, normalized = false, rotation) {
  let stops = visioRenderedGradientStops(paint), dedupKey;
  if (paint.type === "radial") {
    if (paint.coordinateSpace !== "local") {
      let stopKey = "";
      for (let i = 0; i < stops.length; i++) {
        let s = stops[i];
        stopKey += `|${s.offset},${safeColor(s.color)},${s.opacity}`;
      }
      dedupKey = `r|${paint.center[0]}|${paint.center[1]}|${paint.radius}${stopKey}`;
    }
  } else if (normalized ||= paint.boundingBoxAngle !== void 0, rotation ??= paint.boundingBoxAngle, normalized) {
    let stopKey = "";
    for (let i = 0; i < stops.length; i++) {
      let s = stops[i];
      stopKey += `|${s.offset},${safeColor(s.color)},${s.opacity}`;
    }
    dedupKey = `l|${paint.start[0]}|${paint.start[1]}|${paint.end[0]}|${paint.end[1]}|${rotation ?? ""}${stopKey}`;
  }
  if (dedupKey) {
    let cached = resources.cachedGradient(dedupKey);
    if (cached) return cached;
  }
  let gradient = svgElement(paint.type === "radial" ? "radialGradient" : "linearGradient");
  gradient.id = `visio-fill-${++gradientId}`, paint.type === "radial" ? (gradient.setAttribute(
    "gradientUnits",
    paint.coordinateSpace === "local" ? "userSpaceOnUse" : "objectBoundingBox"
  ), gradient.setAttribute("cx", String(paint.center[0])), gradient.setAttribute("cy", String(paint.center[1])), gradient.setAttribute("r", String(paint.radius))) : (gradient.setAttribute("gradientUnits", normalized ? "objectBoundingBox" : "userSpaceOnUse"), gradient.setAttribute("x1", String(paint.start[0])), gradient.setAttribute("y1", String(paint.start[1])), gradient.setAttribute("x2", String(paint.end[0])), gradient.setAttribute("y2", String(paint.end[1])), rotation !== void 0 && gradient.setAttribute("gradientTransform", `rotate(${rotation} 0.5 0.5)`));
  for (let color of stops) {
    let stop = svgElement("stop");
    stop.setAttribute("offset", String(color.offset)), stop.setAttribute("stop-color", safeColor(color.color)), stop.setAttribute("stop-opacity", String(color.opacity)), gradient.append(stop);
  }
  defs.append(gradient);
  let paintUrl = `url(#${gradient.id})`;
  return dedupKey && resources.rememberGradient(dedupKey, paintUrl), paintUrl;
}

// src/visio/render-image.ts
var clipId = 0, filterId = 0;
function adjustmentFilter(image) {
  let brightness = image.brightness ?? 0.5, contrast = image.contrast ?? 0.5;
  if (brightness === 0.5 && contrast === 0.5) return;
  let slope = 1 + (contrast - 0.5) * 2, intercept = 0.5 * (1 - slope) + (brightness - 0.5), filter = svgElement("filter");
  filter.id = `visio-image-adjust-${++filterId}`, filter.setAttribute("color-interpolation-filters", "sRGB");
  let transfer = svgElement("feComponentTransfer");
  for (let channel of ["feFuncR", "feFuncG", "feFuncB"]) {
    let func = svgElement(channel);
    func.setAttribute("type", "linear"), func.setAttribute("slope", String(slope)), func.setAttribute("intercept", String(intercept)), transfer.append(func);
  }
  return filter.append(transfer), filter;
}
function fileIcon(shape) {
  if (!shape.oleObject || shape.foreignVector || shape.embeddedObject) return;
  let { format } = shape.oleObject, group = svgElement("g"), scale3 = Math.min(shape.width, shape.height) / 96;
  group.setAttribute(
    "transform",
    `translate(${shape.width / 2} ${shape.height / 2}) scale(${scale3} ${-scale3}) translate(-48 -48)`
  );
  let page = svgElement("path");
  page.setAttribute("d", "M18 4H58L78 24V92H18Z M58 4V24H78"), page.setAttribute("fill", "#ffffff"), page.setAttribute("stroke", "#46566a"), page.setAttribute("stroke-width", "3");
  let badge = svgElement("path");
  badge.setAttribute("d", "M8 40H88V74H8Z"), badge.setAttribute("fill", "#285580");
  let label = svgElement("text");
  return label.setAttribute("x", "48"), label.setAttribute("y", "63"), label.setAttribute("text-anchor", "middle"), label.setAttribute("font-size", "18"), label.setAttribute("fill", "#ffffff"), label.textContent = format === "macro-enabled" ? "VBA" : format === "other" ? "FILE" : format.toUpperCase(), group.append(page, badge, label), group;
}
function renderImage(shape, resources) {
  if (!shape.image) return fileIcon(shape);
  let image = shape.image, url = resources.imageUrl(image), node = resources.portable ? svgElement("use") : svgElement("image"), width = image.width ?? shape.width, height = image.height ?? shape.height, x = image.x ?? 0, y = image.y ?? 0;
  resources.portable ? node.setAttributeNS("http://www.w3.org/1999/xlink", "xlink:href", url) : node.setAttribute("href", url), node.setAttribute("width", String(width)), node.setAttribute("height", String(height)), node.setAttribute("transform", `translate(${x} ${y + height}) scale(1 -1)`), node.setAttribute("preserveAspectRatio", "none"), node.setAttribute("opacity", String(image.opacity ?? 1));
  let group = svgElement("g"), clip = svgElement("clipPath"), rectangle = svgElement("rect");
  clip.id = `visio-image-clip-${++clipId}`, clip.setAttribute("clipPathUnits", "userSpaceOnUse"), rectangle.setAttribute("width", String(shape.width)), rectangle.setAttribute("height", String(shape.height)), clip.append(rectangle);
  let defs = svgElement("defs");
  defs.append(clip);
  let filter = adjustmentFilter(image);
  filter && (defs.append(filter), node.setAttribute("filter", `url(#${filter.id})`)), group.append(defs);
  let cropped = svgElement("g");
  return cropped.setAttribute("clip-path", `url(#${clip.id})`), cropped.append(node), group.append(cropped), group;
}

// src/visio/render-embedded-chart.ts
var DPI = 96, MAP_APPROXIMATION_LABEL = "Map outlines here are approximate. Office draws a new map only after it adds map data through its online service.";
function pendingChart(shape, width, height) {
  let node = svgElement("svg");
  node.setAttribute("role", "img");
  let title = shape.embeddedObject?.chart.title, label = title ? `Chart: ${title}` : "Chart";
  node.setAttribute("aria-label", shape.alternativeText || shape.accessibilityTitle || label);
  let frame = svgElement("rect");
  frame.setAttribute("width", String(width * DPI)), frame.setAttribute("height", String(height * DPI)), frame.setAttribute("fill", "none"), frame.setAttribute("stroke", "#767676"), frame.setAttribute("vector-effect", "non-scaling-stroke");
  let text = svgElement("text");
  return text.setAttribute("x", "8"), text.setAttribute("y", "18"), text.setAttribute("font-size", "12"), text.setAttribute("fill", "#767676"), text.textContent = label, node.append(frame, text), node;
}
function paintedChart(shape, paint, width, height) {
  let object = shape.embeddedObject, altText = shape.alternativeText || shape.accessibilityTitle || "", markup = paint(object.chart, Math.round(width * DPI), Math.round(height * DPI), {
    ...altText ? { altText } : {},
    ...object.chart.type === "regionMap" ? { mapApproximationLabel: MAP_APPROXIMATION_LABEL } : {}
  }), chart = parseSvgPreview(document, markup);
  if (!chart) return;
  let node = svgElement("svg");
  node.setAttribute("role", "img");
  let fontFamily = chart.getAttribute("font-family");
  fontFamily && node.setAttribute("font-family", fontFamily);
  for (let child of Array.from(chart.childNodes)) node.append(document.importNode(child, true));
  return { node, viewBox: chart.getAttribute("viewBox") };
}
function renderEmbeddedChart(shape) {
  let object = shape.embeddedObject;
  if (!object) return;
  let width = object.width ?? shape.width, height = object.height ?? shape.height;
  if (!(width > 0) || !(height > 0)) return;
  let paint = visioChartPainter(), painted = paint ? paintedChart(shape, paint, width, height) : { node: pendingChart(shape, width, height), viewBox: null };
  if (!painted) return;
  let { node, viewBox } = painted;
  node.setAttribute("viewBox", viewBox ?? `0 0 ${width * DPI} ${height * DPI}`), node.setAttribute("width", String(width)), node.setAttribute("height", String(height)), node.setAttribute("preserveAspectRatio", "none"), node.setAttribute(
    "transform",
    `translate(${object.x ?? 0} ${(object.y ?? 0) + height}) scale(1 -1)`
  ), node.setAttribute("opacity", String(object.opacity ?? 1));
  let group = svgElement("g");
  return group.dataset.embeddedChart = "", group.dataset.chartType = object.chart.type, object.chartEx && (group.dataset.embeddedChartEx = ""), paint || (group.dataset.chartPending = ""), group.append(node), group;
}
var NS = "http://www.w3.org/2000/svg", nextResource = 0, pathData = (commands) => commands.map(({ command, values }) => `${command}${values.length ? " " + values.join(" ") : ""}`).join(" ");
function renderForeignVector(source, owner = document, budget = new ForeignVectorBudget()) {
  let scene = budget.take(source).vector, element = (tag) => owner.createElementNS(NS, tag), root = element("svg"), defs = element("defs"), prefix = `visio-vector-${++nextResource}-`;
  root.setAttribute("viewBox", `0 0 ${scene.width} ${scene.height}`), root.setAttribute("width", String(scene.width)), root.setAttribute("height", String(scene.height)), root.setAttribute("preserveAspectRatio", "none"), root.setAttribute("overflow", "hidden");
  let transform = (node, matrix2) => node.setAttribute("transform", `matrix(${matrix2.join(" ")})`), clip = (node, index) => {
    index !== void 0 && node.setAttribute("clip-path", `url(#${prefix}${index})`);
  }, clipPath = (item) => {
    let path = element("path");
    return path.setAttribute("d", pathData(item.commands)), path.setAttribute("clip-rule", item.clipRule), transform(path, item.matrix), clip(path, item.clipIndex), path;
  };
  scene.clips.forEach((item, index) => {
    let path = element("clipPath");
    path.id = `${prefix}${index}`, path.setAttribute("clipPathUnits", "userSpaceOnUse"), transform(path, item.matrix), clip(path, item.clipIndex);
    for (let child of item.items) path.append(clipPath(child));
    defs.append(path);
  }), root.append(defs);
  let draw = (item) => {
    if (item.kind === "group") {
      let group = element("g");
      transform(group, item.matrix), clip(group, item.clipIndex);
      for (let child of item.items) group.append(draw(child));
      return group;
    }
    let path = element("path"), paint = item.paint;
    path.setAttribute("d", pathData(item.commands)), transform(path, item.matrix), clip(path, item.clipIndex);
    for (let [name, value] of [
      ["fill", paint.fill],
      ["stroke", paint.stroke],
      ["fill-rule", paint.fillRule],
      ["stroke-width", paint.strokeWidth],
      ["stroke-miterlimit", paint.strokeMiterlimit],
      ["stroke-linecap", paint.strokeLinecap],
      ["stroke-linejoin", paint.strokeLinejoin],
      ["opacity", paint.opacity],
      ["fill-opacity", paint.fillOpacity],
      ["stroke-opacity", paint.strokeOpacity]
    ])
      path.setAttribute(name, String(value));
    return path;
  };
  for (let item of scene.items) root.append(draw(item));
  return root;
}

// src/visio/render-foreign-vector-shape.ts
var clipId2 = 0;
function renderForeignVectorShape(shape, budget) {
  let foreign = shape.foreignVector;
  if (!foreign) return;
  let node = renderForeignVector(foreign.vector, document, budget);
  node.setAttribute("width", String(foreign.width)), node.setAttribute("height", String(foreign.height)), node.setAttribute(
    "transform",
    `translate(${foreign.x} ${foreign.y + foreign.height}) scale(1 -1)`
  ), node.setAttribute("opacity", String(foreign.opacity));
  let group = svgElement("g"), defs = svgElement("defs"), clip = svgElement("clipPath"), rectangle = svgElement("rect"), cropped = svgElement("g");
  return clip.id = `visio-vector-frame-${++clipId2}`, clip.setAttribute("clipPathUnits", "userSpaceOnUse"), rectangle.setAttribute("width", String(shape.width)), rectangle.setAttribute("height", String(shape.height)), clip.append(rectangle), defs.append(clip), cropped.setAttribute("clip-path", `url(#${clip.id})`), cropped.append(node), group.append(defs, cropped), group;
}
var MAX_EMBEDDED_BYTES = 16 * 1024 * 1024, RenderResources = class {
  constructor(definitions) {
    this.definitions = definitions;
  }
  definitions;
  #images = /* @__PURE__ */ new Map();
  #markers = /* @__PURE__ */ new Map();
  #gradients = /* @__PURE__ */ new Map();
  #disposed = false;
  #embeddedBytes = 0;
  #imageId = 0;
  get portable() {
    return !!this.definitions;
  }
  /** Deduplicate identical `<marker>` definitions within a single page render pass. */
  cachedMarker(key) {
    return this.#markers.get(key);
  }
  rememberMarker(key, id) {
    this.#markers.set(key, id);
  }
  /** Deduplicate identical `objectBoundingBox` gradients within a single page render pass. */
  cachedGradient(key) {
    return this.#gradients.get(key);
  }
  rememberGradient(key, paintUrl) {
    this.#gradients.set(key, paintUrl);
  }
  imageUrl(image) {
    if (this.#disposed) throw new Error("Render resources have been disposed.");
    let types = this.#images.get(image.bytes);
    types || (types = /* @__PURE__ */ new Map(), this.#images.set(image.bytes, types));
    let url = types.get(image.mimeType);
    if (!url) {
      if (this.definitions) {
        let size = 4 * Math.ceil(image.bytes.byteLength / 3);
        if (this.#embeddedBytes + size > MAX_EMBEDDED_BYTES)
          throw new Error("Embedded raster resources exceed the safe SVG export limit.");
        this.#embeddedBytes += size;
        let symbol = svgElement("symbol");
        symbol.id = `visio-export-image-${++this.#imageId}`, symbol.setAttribute("viewBox", "0 0 1 1"), symbol.setAttribute("preserveAspectRatio", "none");
        let node = svgElement("image");
        node.setAttribute("width", "1"), node.setAttribute("height", "1"), node.setAttribute("preserveAspectRatio", "none"), node.setAttributeNS(
          "http://www.w3.org/1999/xlink",
          "xlink:href",
          `data:${image.mimeType};base64,${base64(image.bytes)}`
        ), symbol.append(node), this.definitions.append(symbol), url = `#${symbol.id}`;
      } else
        url = pictureUrl(image.bytes, image.mimeType);
      types.set(image.mimeType, url);
    }
    return url;
  }
  dispose() {
    if (!this.#disposed) {
      if (this.#disposed = true, !this.portable)
        for (let types of this.#images.values())
          for (let url of types.values()) URL.revokeObjectURL(url);
      this.#images.clear(), this.#markers.clear(), this.#gradients.clear();
    }
  }
};
function base64(bytes) {
  let chunks = [];
  for (let offset = 0; offset < bytes.length; offset += 24576)
    chunks.push(btoa(String.fromCharCode(...bytes.subarray(offset, offset + 24576))));
  return chunks.join("");
}
var markerId = 0, GENERIC = /* @__PURE__ */ new Set([2, 4, 5, 6]);
function applyArrowheads(path, style, defs, warnings, resources, ends) {
  let filledStart = visioFilledArrow(
    style.startArrow,
    style.startArrowSize ?? 2,
    style.lineWidth
  ), filledEnd = visioFilledArrow(style.endArrow, style.endArrowSize ?? 2, style.lineWidth), layout = filledStart || filledEnd ? layoutVisioArrowPath(path.getAttribute("d") ?? "", filledStart, filledEnd, ends) : void 0;
  layout && path.setAttribute("d", layout.path);
  let color = safeColor(style.lineColor), opacity = String(style.lineOpacity);
  for (let side of ["start", "end"]) {
    let code = side === "start" ? style.startArrow : style.endArrow;
    if (!code) continue;
    let size = side === "start" ? style.startArrowSize ?? 2 : style.endArrowSize ?? 2, filledArrow = side === "start" ? filledStart : filledEnd, openPath = visioOpenArrowPath(code, size, style.lineWidth);
    if (!filledArrow && !openPath && !GENERIC.has(code)) {
      warnings.add(`Arrowhead style ${code} is not rendered in this build.`);
      continue;
    }
    let setback = layout ? side === "start" ? layout.startSetback : layout.endSetback : 0;
    if (filledArrow && (layout || !GENERIC.has(code))) {
      layout || warnings.add(
        "Arrowheads on closed paths or overlapping on a short line are not set back from the end."
      );
      let key2 = `f|${side}|${setback}|${filledArrow.filled ? 1 : 0}|${filledArrow.path}|${color}|${style.lineWidth}|${opacity}`, existing2 = resources?.cachedMarker(key2);
      if (existing2) {
        path.setAttribute(`marker-${side}`, `url(#${existing2})`);
        continue;
      }
      let id2 = `visio-arrow-${++markerId}`, marker2 = svgElement("marker");
      marker2.id = id2, marker2.setAttribute("viewBox", "-1 -1 2 2"), marker2.setAttribute("refX", String(-setback)), marker2.setAttribute("refY", "0"), marker2.setAttribute("markerWidth", "2"), marker2.setAttribute("markerHeight", "2"), marker2.setAttribute("markerUnits", "userSpaceOnUse"), marker2.setAttribute("orient", "auto-start-reverse"), marker2.setAttribute("overflow", "visible");
      let glyph2 = svgElement("path");
      glyph2.setAttribute("d", filledArrow.path), filledArrow.filled ? (glyph2.setAttribute("fill", color), glyph2.setAttribute("stroke", "none")) : (glyph2.setAttribute("fill", "none"), glyph2.setAttribute("stroke", color), glyph2.setAttribute("stroke-width", String(style.lineWidth)), glyph2.setAttribute("stroke-linecap", "round"), glyph2.setAttribute("stroke-linejoin", "round")), glyph2.setAttribute("opacity", opacity), marker2.append(glyph2), defs.append(marker2), resources?.rememberMarker(key2, id2), path.setAttribute(`marker-${side}`, `url(#${id2})`);
      continue;
    }
    if (code === 6) {
      warnings.add(
        "Arrowhead style 6 requires a straight round-capped line with non-overlapping filled setbacks."
      );
      continue;
    }
    if (openPath) {
      let key2 = `o|${side}|${openPath}|${color}|${style.lineWidth}|${opacity}`, existing2 = resources?.cachedMarker(key2);
      if (existing2) {
        path.setAttribute(`marker-${side}`, `url(#${existing2})`);
        continue;
      }
      let id2 = `visio-arrow-${++markerId}`, marker2 = svgElement("marker");
      marker2.id = id2, marker2.setAttribute("viewBox", "-1 -1 2 2"), marker2.setAttribute("refX", "0"), marker2.setAttribute("refY", "0"), marker2.setAttribute("markerWidth", "2"), marker2.setAttribute("markerHeight", "2"), marker2.setAttribute("markerUnits", "userSpaceOnUse"), marker2.setAttribute("orient", "auto-start-reverse"), marker2.setAttribute("overflow", "visible");
      let tick = svgElement("path");
      tick.setAttribute("d", openPath), tick.setAttribute("fill", "none"), tick.setAttribute("stroke", color), tick.setAttribute("stroke-width", String(style.lineWidth)), tick.setAttribute("stroke-linecap", "round"), tick.setAttribute("stroke-linejoin", "round"), tick.setAttribute("opacity", opacity), marker2.append(tick), defs.append(marker2), resources?.rememberMarker(key2, id2), path.setAttribute(`marker-${side}`, `url(#${id2})`);
      continue;
    }
    warnings.add("Common arrowhead shapes are rendered; arrowhead sizing is approximate.");
    let length = (0.1 + Math.max(0, Math.min(6, size)) * 0.045) * (code < 3 ? 0.85 : 1), key = `g|${side}|${code}|${length}|${color}|${opacity}`, existing = resources?.cachedMarker(key);
    if (existing) {
      path.setAttribute(`marker-${side}`, `url(#${existing})`);
      continue;
    }
    let id = `visio-arrow-${++markerId}`, marker = svgElement("marker");
    marker.id = id, marker.setAttribute("viewBox", code === 5 ? "-1 -5 11 10" : "0 -4 10 8"), marker.setAttribute("refX", "9"), marker.setAttribute("refY", "0"), marker.setAttribute("orient", "auto-start-reverse"), marker.setAttribute("markerUnits", "userSpaceOnUse"), marker.setAttribute("markerWidth", String(length)), marker.setAttribute("markerHeight", String(length * 0.8));
    let glyph = svgElement("path"), filled = code === 2 || code === 4 || code === 5;
    glyph.setAttribute(
      "d",
      code === 5 ? "M 0 -4 L 9 0 L 0 4 Q 4 0 0 -4 Z" : filled ? "M 0 -4 L 9 0 L 0 4 Z" : "M 0 -4 L 9 0 L 0 4"
    ), glyph.setAttribute("fill", filled ? color : "none"), glyph.setAttribute("stroke", color), glyph.setAttribute("stroke-width", "1"), code === 5 && glyph.setAttribute("stroke-linejoin", "round"), glyph.setAttribute("opacity", opacity), marker.append(glyph), defs.append(marker), resources?.rememberMarker(key, id), path.setAttribute(`marker-${side}`, `url(#${id})`);
  }
}
function backgroundsUnder(model, page, layers) {
  if (layers.length < 2) return layers;
  let index = model.pages.filter((item) => !item.isBackground).indexOf(page), foreground = { name: page.name, ...index >= 0 ? { number: index + 1 } : {} };
  return layers.map((layer2) => {
    if (layer2 === page) return layer2;
    let shapes = visioBackgroundFieldShapes(layer2, foreground);
    return shapes === layer2.shapes ? layer2 : { ...layer2, shapes };
  });
}
var POSITION_SIZE = 2 / 3, POSITION_OFFSET = 1 / 3, runDisplaySize = (run) => run.position ? run.fontSize * POSITION_SIZE : run.fontSize, runBaselineShift = (run) => run.position === "superscript" ? -run.fontSize * POSITION_OFFSET : run.position === "subscript" ? run.fontSize * POSITION_OFFSET : 0;
function runDisplayText(text, run) {
  return run.textCase === "all-caps" ? text.toUpperCase() : run.textCase === "initial-caps" ? text.replace(/(^|[^\p{L}\p{N}'])(\p{Ll})/gu, (_, before, letter) => before + letter.toUpperCase()) : text;
}
var runSmallCaps = (text, run) => run.textCase === "small-caps" ? visioSmallCapsRuns(text, 1) : void 0, sameRunExtras = (a, b) => (a.letterSpacing ?? 0) === (b.letterSpacing ?? 0) && a.position === b.position && a.textCase === b.textCase;

// src/visio/text-layout.ts
var DEFAULT_LIMITS = {
  maxCharacters: 25e4,
  maxMeasurements: 5e4,
  maxLines: 2e4,
  maxFragments: 3e4,
  maxShapeCharacters: 5e4,
  maxShapeMeasurements: 1e4,
  maxShapeLines: 5e3,
  maxShapeFragments: 1e4,
  maxCacheEntries: 4096
}, TextLayoutBudgetError = class extends Error {
  constructor(message) {
    super(message), this.name = "TextLayoutBudgetError";
  }
}, TextLayoutBudget = class _TextLayoutBudget {
  constructor(limits, cache, parent) {
    this.limits = limits;
    this.cache = cache;
    this.parent = parent;
  }
  limits;
  cache;
  parent;
  #characters = 0;
  #measurements = 0;
  #lines = 0;
  #fragments = 0;
  static create(options = {}) {
    let limits = { ...DEFAULT_LIMITS, ...options };
    if (Object.values(limits).some((value) => !Number.isSafeInteger(value) || value <= 0))
      throw new TextLayoutBudgetError("Text layout limits must be positive safe integers.");
    return new _TextLayoutBudget(Object.freeze(limits), { byMeasure: /* @__PURE__ */ new WeakMap(), entries: 0 });
  }
  get characters() {
    return this.#characters;
  }
  get measurements() {
    return this.#measurements;
  }
  get lines() {
    return this.#lines;
  }
  get fragments() {
    return this.#fragments;
  }
  /** A shape may be omitted without consuming the rest of the page's budget. */
  forShape() {
    return new _TextLayoutBudget(
      Object.freeze({
        ...this.limits,
        maxCharacters: Math.min(this.limits.maxCharacters, this.limits.maxShapeCharacters),
        maxMeasurements: Math.min(this.limits.maxMeasurements, this.limits.maxShapeMeasurements),
        maxLines: Math.min(this.limits.maxLines, this.limits.maxShapeLines),
        maxFragments: Math.min(this.limits.maxFragments, this.limits.maxShapeFragments)
      }),
      this.cache,
      this
    );
  }
  reserveCharacters(count) {
    if (!Number.isSafeInteger(count) || count < 0 || this.#characters + count > this.limits.maxCharacters)
      throw new TextLayoutBudgetError("Text layout exceeds its character budget.");
    this.parent?.reserveCharacters(count), this.#characters += count;
  }
  reserveLine() {
    if (this.#lines >= this.limits.maxLines)
      throw new TextLayoutBudgetError("Text layout exceeds its line budget.");
    this.parent?.reserveLine(), ++this.#lines;
  }
  reserveFragment() {
    if (this.#fragments >= this.limits.maxFragments)
      throw new TextLayoutBudgetError("Text layout exceeds its styled-fragment budget.");
    this.parent?.reserveFragment(), ++this.#fragments;
  }
  reserveMeasurement() {
    if (this.#measurements >= this.limits.maxMeasurements)
      throw new TextLayoutBudgetError("Text layout exceeds its measurement budget.");
    this.parent?.reserveMeasurement(), ++this.#measurements;
  }
  measure(text, run, measure) {
    if (run.fontFamily.length > 1024 || !Number.isFinite(run.fontSize) || run.fontSize < 0 || run.fontSize > 100)
      throw new TextLayoutBudgetError("Text layout has an invalid font specification.");
    let key = text.length <= 256 ? JSON.stringify([
      run.fontFamily,
      run.fontSize,
      run.bold,
      run.italic,
      run.letterSpacing,
      run.position,
      run.textCase,
      text
    ]) : void 0, cache = this.cache.byMeasure.get(measure), cached = key === void 0 ? void 0 : cache?.get(key);
    if (cached !== void 0) return cached;
    this.reserveMeasurement();
    let width = measure(text, run);
    if (!Number.isFinite(width) || width < 0)
      throw new TextLayoutBudgetError("Text measurement returned an invalid width.");
    if (key !== void 0 && this.cache.entries < this.limits.maxCacheEntries) {
      let entries = cache ?? /* @__PURE__ */ new Map();
      cache || this.cache.byMeasure.set(measure, entries), entries.set(key, width), ++this.cache.entries;
    }
    return width;
  }
}, createTextLayoutBudget = (options = {}) => TextLayoutBudget.create(options), canvas, measureBrowserText = (text, run) => {
  if (canvas === void 0) {
    let context = typeof CanvasRenderingContext2D > "u" ? null : document.createElement("canvas").getContext("2d");
    canvas = context && createReferenceTextMeasurer(context);
  }
  let count = Array.from(text).length, spacing = (run.letterSpacing ?? 0) * count, size = runDisplaySize(run), reference = canvas;
  if (!reference) return Math.max(0, count * size * 0.55 + spacing);
  let font = (px) => `${run.italic ? "italic " : ""}${run.bold ? "bold " : ""}${px}px ${visioFontStack(run.fontFamily)}`, width = (value, scale3) => reference.widthPerPx(value, font) * size * scale3, pieces = runSmallCaps(text, run) ?? [{ text: runDisplayText(text, run), sizePx: 1 }];
  return Math.max(
    0,
    pieces.reduce((sum, piece) => sum + width(piece.text, piece.sizePx), 0) + spacing
  );
};
function wrapText(runs, width, measure = measureBrowserText, firstLineIndent = 0, budget = createTextLayoutBudget()) {
  if (!Number.isFinite(width) || !Number.isFinite(firstLineIndent) || runs.length > 1e4)
    throw new TextLayoutBudgetError("Text layout has invalid dimensions or too many runs.");
  let scope = budget.forShape();
  scope.reserveCharacters(runs.reduce((count, run) => count + run.text.length, 0));
  let boundedMeasure = (value, run) => scope.measure(value, run, measure), lines = [], available = () => Math.max(1e-3, width - (lines.length === 0 ? firstLineIndent : 0)), line = { runs: [], width: 0, height: 0 }, finish = () => {
    if (lines.length >= 5e3)
      throw new TextLayoutBudgetError("Text layout exceeds the safe line limit.");
    scope.reserveLine(), lines.push(line), line = { runs: [], width: 0, height: 0 };
  }, append = (text, run) => {
    if (!text) return;
    let size = boundedMeasure(text, run), last = line.runs.at(-1);
    last && last.fontFamily === run.fontFamily && last.fontSize === run.fontSize && last.color === run.color && last.bold === run.bold && last.italic === run.italic && last.underline === run.underline && !!last.strikethrough == !!run.strikethrough && sameRunExtras(last, run) ? last.text += text : (scope.reserveFragment(), line.runs.push({ ...run, text })), line.width += size, line.height = Math.max(line.height, run.fontSize * 1.2);
  };
  for (let run of runs) {
    let tokens = run.text.replace(/\r\n?/g, `
`).match(/\n|[^\S\n]+|[^\s]+/gu) ?? [];
    for (let token of tokens) {
      if (token === `
`) {
        line.height = Math.max(line.height, run.fontSize * 1.2), finish();
        continue;
      }
      let whitespace = /^\s+$/u.test(token), size = boundedMeasure(token, run);
      if (line.runs.length && line.width + size > available() && (finish(), whitespace))
        continue;
      if (size <= available() || width <= 0) {
        append(token, run);
        continue;
      }
      let fragment = "", fragmentWidth = 0;
      for (let point of token) {
        let pointWidth = boundedMeasure(point, run);
        fragment && fragmentWidth + pointWidth > available() && (append(fragment, run), finish(), fragment = "", fragmentWidth = 0), fragment += point, fragmentWidth += pointWidth;
      }
      append(fragment, run);
    }
  }
  return (line.runs.length || !lines.length) && finish(), lines;
}

// src/visio/paragraph-layout.ts
function layoutParagraphs(text, measure = measureBrowserText, budget = createTextLayoutBudget()) {
  let scope = budget.forShape(), runs = text.runs.length ? text.runs : [
    {
      text: text.plainText,
      fontFamily: text.fontFamily,
      fontSize: text.fontSize,
      color: text.color,
      bold: false,
      italic: false,
      underline: false
    }
  ];
  if (runs.length > 1e4 || text.plainText.length > scope.limits.maxCharacters)
    throw new TextLayoutBudgetError("Text layout exceeds its per-shape run/character limit.");
  let offsets = [0];
  for (let run of runs) {
    let next = offsets[offsets.length - 1] + run.text.length;
    if (next > scope.limits.maxCharacters)
      throw new TextLayoutBudgetError("Text layout exceeds its per-shape character limit.");
    offsets.push(next);
  }
  let paragraphs = text.paragraphs?.length ? text.paragraphs : [
    {
      start: 0,
      end: text.plainText.length,
      horizontalAlign: text.horizontalAlign,
      indentLeft: 0,
      indentRight: 0,
      indentFirst: 0,
      spaceBefore: 0,
      spaceAfter: 0,
      lineSpacing: { kind: "multiple", value: 1.2 },
      direction: "ltr"
    }
  ];
  if (paragraphs.length > 5e3)
    throw new TextLayoutBudgetError("Text layout exceeds the safe paragraph limit.");
  let previousEnd = 0, coveredCharacters = 0;
  for (let paragraph of paragraphs) {
    if (!Number.isSafeInteger(paragraph.start) || !Number.isSafeInteger(paragraph.end) || paragraph.start < previousEnd || paragraph.end < paragraph.start || paragraph.end > text.plainText.length)
      throw new TextLayoutBudgetError(
        "Paragraph ranges must be ordered, non-overlapping and within the text."
      );
    previousEnd = paragraph.end, coveredCharacters += paragraph.end - paragraph.start;
  }
  scope.reserveCharacters(text.plainText.length - coveredCharacters);
  let lines = [], y = 0;
  for (let paragraph of paragraphs) {
    let source = sliceRuns(runs, offsets, paragraph.start, paragraph.end), left = text.margins.left + paragraph.indentLeft, right = text.width - text.margins.right - paragraph.indentRight, wrapped = wrapText(
      source,
      Math.max(1e-3, right - left),
      measure,
      paragraph.indentFirst,
      scope
    );
    y += paragraph.spaceBefore;
    for (let [index, line] of wrapped.entries()) {
      if (lines.length >= 5e3)
        throw new TextLayoutBudgetError("Text layout exceeds the safe line limit.");
      let indent = index === 0 ? paragraph.indentFirst : 0, minX = left + indent, x = paragraph.horizontalAlign === "center" ? (minX + right) / 2 : paragraph.horizontalAlign === "right" ? right : minX, largestFont = line.runs.reduce((size, run) => Math.max(size, run.fontSize), 0) || text.fontSize, height = Math.max(
        1e-3,
        paragraph.lineSpacing.kind === "exact" ? paragraph.lineSpacing.value : largestFont * paragraph.lineSpacing.value
      );
      lines.push({
        ...line,
        height,
        x,
        y: y + largestFont * 0.8,
        availableWidth: Math.max(1e-3, right - minX),
        align: paragraph.horizontalAlign,
        direction: paragraph.direction,
        last: index === wrapped.length - 1,
        tabs: { stops: paragraph.tabs ?? [], origin: text.margins.left },
        ...index === 0 && paragraph.bullet ? { bullet: { ...paragraph.bullet, x: left - paragraph.bullet.offset } } : {}
      }), y += height;
    }
    y += paragraph.spaceAfter;
  }
  return { lines, height: y };
}
function sliceRuns(runs, offsets, start, end) {
  if (start === end) return [];
  let lo = 0, hi = runs.length;
  for (; lo < hi; ) {
    let mid = lo + hi >>> 1;
    offsets[mid + 1] <= start ? lo = mid + 1 : hi = mid;
  }
  let result = [];
  for (let index = lo; index < runs.length && offsets[index] < end; index++) {
    let run = runs[index], offset = offsets[index], text = run.text.slice(Math.max(0, start - offset), Math.max(0, end - offset));
    text && result.push({ ...run, text });
  }
  return result;
}
var lineHasTab = (line) => line.runs.some((run) => run.text.includes("	")), widthOf = (runs, measure, stop) => {
  let width = 0;
  for (let run of runs) {
    let at = stop === void 0 ? -1 : run.text.indexOf(stop), text = at < 0 ? run.text : run.text.slice(0, at);
    if (text && (width += measure(text, run)), at >= 0) break;
  }
  return width;
};
function layoutTabbedLine(line, measure = measureBrowserText) {
  let anchored = line.align === "center" || line.align === "right";
  if (line.align !== "left" && !anchored || line.direction !== "ltr" || !lineHasTab(line))
    return;
  let parts = [[]];
  for (let run of line.runs)
    run.text.split("	").forEach((piece, index) => {
      index > 0 && parts.push([]), piece && parts[parts.length - 1].push({ ...run, text: piece });
    });
  let segments = parts.map((runs) => {
    let width = widthOf(runs, measure), decimal = runs.some((run) => run.text.includes(".")) ? widthOf(runs, measure, ".") : width;
    return { width, decimal };
  }), stops = line.tabs?.stops ?? [], starts;
  if (anchored) {
    starts = visioTabStarts(segments, stops);
    let last = segments.length - 1, width = starts[last] + segments[last].width, shift = line.x - (line.align === "center" ? width / 2 : width);
    starts = starts.map((at) => at + shift);
  } else starts = visioTabStarts(segments, stops, line.tabs?.origin ?? 0, line.x);
  return parts.map((runs, index) => ({ runs, x: starts[index] }));
}

// src/visio/render-text.ts
function appendRuns(row, runs, text) {
  let shift = 0;
  for (let run of runs) {
    let pieces = runSmallCaps(run.text, run) ?? [
      { text: runDisplayText(run.text, run), sizePx: 1 }
    ];
    for (let piece of pieces) {
      let span = svgElement("tspan");
      span.textContent = piece.text, span.setAttribute("font-family", visioFontStack(run.fontFamily)), span.setAttribute("font-size", String(runDisplaySize(run) * piece.sizePx)), run.letterSpacing && span.setAttribute("letter-spacing", String(run.letterSpacing));
      let target = runBaselineShift(run);
      target !== shift && span.setAttribute("dy", String(target - shift)), shift = target, span.setAttribute("fill", safeColor(run.color)), span.setAttribute("fill-opacity", String(run.opacity ?? text.opacity ?? 1)), run.bold && span.setAttribute("font-weight", "bold"), run.italic && span.setAttribute("font-style", "italic"), (run.underline || run.strikethrough) && span.setAttribute(
        "text-decoration",
        run.underline ? run.strikethrough ? "underline line-through" : "underline" : "line-through"
      ), row.append(span);
    }
  }
}
function renderText(text, warnings, budget) {
  let group = svgElement("g");
  group.setAttribute(
    "transform",
    `${matrix(text.transform)} translate(0 ${text.height}) scale(1 -1)`
  );
  let backgrounds = svgElement("g"), bullets = svgElement("g");
  group.append(backgrounds);
  let node = svgElement("text");
  node.style.whiteSpace = "pre", node.setAttribute("font-family", visioFontStack(text.fontFamily)), node.setAttribute("font-size", String(text.fontSize)), node.setAttribute("fill", safeColor(text.color)), text.outline && (node.setAttribute("stroke", safeColor(text.outline)), node.setAttribute("stroke-width", String(1 / 72)), node.setAttribute("stroke-linejoin", "round"), node.setAttribute("paint-order", "stroke fill"));
  let effects = [
    text.shadow ? "drop-shadow(1px 1px 1px #0008)" : "",
    text.glow ? "drop-shadow(0 0 2px #ffc000)" : ""
  ].filter(Boolean);
  effects.length && (node.style.filter = effects.join(" "));
  let layout;
  try {
    layout = layoutParagraphs(text, void 0, budget);
  } catch {
    return warnings.add("Text was omitted because it exceeded the safe layout complexity limit."), group;
  }
  let y = text.verticalAlign === "top" ? text.margins.top : text.verticalAlign === "bottom" ? text.height - text.margins.bottom - layout.height : (text.height - layout.height) / 2;
  for (let line of layout.lines) {
    if (text.backgroundColor) {
      let rectangle = svgElement("rect"), width = line.align === "distributed" || line.align === "justify" && !line.last ? line.availableWidth : line.width, x = line.align === "center" ? line.x - width / 2 : line.align === "right" ? line.x - width : line.x, font = line.runs.reduce((size, run) => Math.max(size, run.fontSize), 0) || text.fontSize;
      rectangle.setAttribute("x", String(x)), rectangle.setAttribute("y", String(y + line.y - font * 0.8)), rectangle.setAttribute("width", String(width)), rectangle.setAttribute("height", String(font * 1.2)), rectangle.setAttribute("fill", safeColor(text.backgroundColor)), rectangle.setAttribute("fill-opacity", String(text.backgroundOpacity ?? 1)), backgrounds.append(rectangle);
    }
    let tabbed = layoutTabbedLine(line), lineY = String(y + line.y);
    if (tabbed)
      for (let part of tabbed) {
        let segment = svgElement("tspan");
        segment.setAttribute("x", String(part.x)), segment.setAttribute("y", lineY), segment.setAttribute("direction", "ltr"), segment.setAttribute("text-anchor", "start"), appendRuns(segment, part.runs, text), node.append(segment);
      }
    else {
      let row = svgElement("tspan");
      row.setAttribute("x", String(line.x)), row.setAttribute("y", lineY), row.setAttribute("direction", line.direction), row.setAttribute("unicode-bidi", "plaintext");
      let right = line.align === "right";
      if (row.setAttribute(
        "text-anchor",
        line.align === "center" ? "middle" : right === (line.direction === "rtl") ? "start" : "end"
      ), line.align === "justify" && !line.last) {
        let spaces = line.runs.reduce(
          (count, run) => count + (run.text.match(/\s/gu)?.length ?? 0),
          0
        );
        spaces && row.setAttribute(
          "word-spacing",
          String(Math.max(0, (line.availableWidth - line.width) / spaces))
        );
      }
      line.align === "distributed" && (row.setAttribute("textLength", String(line.availableWidth)), row.setAttribute("lengthAdjust", "spacing")), appendRuns(row, line.runs, text), node.append(row);
    }
    if (line.bullet) {
      let bullet = svgElement("text");
      bullet.textContent = line.bullet.text, bullet.setAttribute("x", String(line.bullet.x)), bullet.setAttribute("y", String(y + line.y)), bullet.setAttribute("font-family", visioFontStack(line.bullet.fontFamily)), bullet.setAttribute("font-size", String(line.bullet.fontSize)), bullet.setAttribute("fill", safeColor(text.color)), bullet.setAttribute("fill-opacity", String(text.opacity ?? 1)), bullets.append(bullet);
    }
  }
  return warnings.add(
    "Text metrics and automatic wrapping use browser fonts; Visio line breaking and paragraph layout remain approximate."
  ), layout.height > text.height - text.margins.top - text.margins.bottom && warnings.add("Text exceeds its saved text-box height."), group.append(bullets, node), group;
}

// src/visio/render-shadow.ts
var shadowId = 0;
function renderShadow(shape, paths, defs, world) {
  let shadow = shape.style.shadow;
  if (!shadow || !paths.length || shadow.opacity <= 0) return;
  let [a, b, c, d] = world, det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return;
  let x = (d * shadow.offsetX - c * shadow.offsetY) / det, y = (-b * shadow.offsetX + a * shadow.offsetY) / det, group = svgElement("g");
  group.dataset.shadow = "", group.setAttribute("transform", `translate(${x} ${y})`), group.setAttribute("opacity", String(shadow.opacity)), group.setAttribute("pointer-events", "none"), group.setAttribute("aria-hidden", "true");
  let blur = shadow.blur / Math.sqrt(Math.abs(det));
  if (blur > 0) {
    let filter = svgElement("filter");
    filter.id = `visio-shadow-${++shadowId}`;
    let pad = blur * 3 + Math.max(shape.width, shape.height) * 0.05;
    filter.setAttribute("filterUnits", "userSpaceOnUse"), filter.setAttribute("x", String(Math.min(0, shape.width) - pad)), filter.setAttribute("y", String(Math.min(0, shape.height) - pad)), filter.setAttribute("width", String(Math.abs(shape.width) + pad * 2)), filter.setAttribute("height", String(Math.abs(shape.height) + pad * 2));
    let gaussian = svgElement("feGaussianBlur");
    gaussian.setAttribute("stdDeviation", String(blur / 2)), filter.append(gaussian), defs.append(filter), group.setAttribute("filter", `url(#${filter.id})`);
  }
  let color = safeColor(shadow.color, "#000000");
  for (let source of paths) {
    let path = svgElement("path");
    path.setAttribute("d", source.getAttribute("d") ?? ""), path.setAttribute("fill", source.getAttribute("fill") === "none" ? "none" : color);
    let stroke = source.getAttribute("stroke");
    path.setAttribute("stroke", !stroke || stroke === "none" ? "none" : color);
    for (let name of ["stroke-width", "stroke-linejoin", "stroke-linecap", "stroke-dasharray"]) {
      let value = source.getAttribute(name);
      value !== null && path.setAttribute(name, value);
    }
    group.append(path);
  }
  return group;
}

// src/visio/render-effects.ts
var effectId = 0, COPIED = ["stroke-width", "stroke-linejoin", "stroke-linecap", "stroke-dasharray"];
function bounds(filter, shape, pad) {
  filter.setAttribute("filterUnits", "userSpaceOnUse"), filter.setAttribute("x", String(Math.min(0, shape.width) - pad)), filter.setAttribute("y", String(Math.min(0, shape.height) - pad)), filter.setAttribute("width", String(Math.abs(shape.width) + pad * 2)), filter.setAttribute("height", String(Math.abs(shape.height) + pad * 2));
}
function primitive(filter, name, attributes) {
  let node = svgElement(name);
  for (let [key, value] of Object.entries(attributes)) node.setAttribute(key, String(value));
  return filter.append(node), node;
}
var scale = (world) => Math.sqrt(Math.abs(world[0] * world[3] - world[1] * world[2])) || 1;
function copies(paths, paint) {
  return paths.map((source) => {
    let path = svgElement("path");
    path.setAttribute("d", source.getAttribute("d") ?? "");
    let [fill, stroke] = paint(source);
    path.setAttribute("fill", fill), path.setAttribute("stroke", stroke);
    for (let name of COPIED) {
      let value = source.getAttribute(name);
      value !== null && path.setAttribute(name, value);
    }
    return path;
  });
}
function renderShapeEffects(shape, paths, defs, world) {
  let { glow, softEdges, reflection } = shape.style, below = [];
  if (!paths.length) return { below };
  let unit = scale(world);
  if (reflection) {
    let group = svgElement("g");
    group.dataset.reflection = "", group.setAttribute("pointer-events", "none"), group.setAttribute("aria-hidden", "true");
    let distance = reflection.distance / unit, height = Math.max(Math.abs(shape.height), 1e-6);
    group.setAttribute("transform", `matrix(1 0 0 -1 0 ${-distance})`);
    let mask = svgElement("mask");
    mask.id = `visio-reflection-${++effectId}`, mask.setAttribute("maskUnits", "userSpaceOnUse"), mask.setAttribute("maskContentUnits", "userSpaceOnUse");
    let gradient = svgElement("linearGradient");
    gradient.id = `${mask.id}-fade`, gradient.setAttribute("gradientUnits", "userSpaceOnUse");
    for (let [name, value] of [
      ["x1", 0],
      ["y1", 0],
      ["x2", 0],
      ["y2", height * reflection.size]
    ])
      gradient.setAttribute(name, String(value));
    for (let [offset, opacity] of [
      [0, reflection.opacity],
      [1, 0]
    ]) {
      let stop = svgElement("stop");
      stop.setAttribute("offset", String(offset)), stop.setAttribute("stop-color", "#ffffff"), stop.setAttribute("stop-opacity", String(opacity)), gradient.append(stop);
    }
    let pad = Math.max(Math.abs(shape.width), height), rect = svgElement("rect");
    for (let [name, value] of [
      ["x", Math.min(0, shape.width) - pad],
      ["y", -pad],
      ["width", Math.abs(shape.width) + pad * 2],
      ["height", height + pad * 2]
    ])
      rect.setAttribute(name, String(value));
    rect.setAttribute("fill", `url(#${gradient.id})`), mask.append(rect), defs.append(gradient, mask), group.setAttribute("mask", `url(#${mask.id})`);
    let blur = reflection.blur / unit, content = svgElement("g");
    if (blur > 0) {
      let filter2 = svgElement("filter");
      filter2.id = `visio-reflection-blur-${++effectId}`, bounds(filter2, shape, blur * 3), primitive(filter2, "feGaussianBlur", { stdDeviation: blur / 2 }), defs.append(filter2), content.setAttribute("filter", `url(#${filter2.id})`);
    }
    content.append(
      ...copies(paths, (source) => [
        source.getAttribute("fill") ?? "none",
        source.getAttribute("stroke") ?? "none"
      ])
    ), group.append(content), below.push(group);
  }
  if (glow) {
    let size = glow.size / unit, group = svgElement("g");
    group.dataset.glow = "", group.setAttribute("pointer-events", "none"), group.setAttribute("aria-hidden", "true"), group.setAttribute("opacity", String(glow.opacity));
    let filter2 = svgElement("filter");
    filter2.id = `visio-glow-${++effectId}`, bounds(filter2, shape, size * 3), primitive(filter2, "feMorphology", {
      in: "SourceGraphic",
      operator: "dilate",
      radius: size / 2
    }), primitive(filter2, "feGaussianBlur", { stdDeviation: size / 2 }), defs.append(filter2), group.setAttribute("filter", `url(#${filter2.id})`);
    let color = safeColor(glow.color, "#000000");
    group.append(
      ...copies(paths, (source) => [
        source.getAttribute("fill") === "none" ? "none" : color,
        !source.getAttribute("stroke") || source.getAttribute("stroke") === "none" ? "none" : color
      ])
    ), below.push(group);
  }
  if (!softEdges) return { below };
  let radius = softEdges / unit, filter = svgElement("filter");
  return filter.id = `visio-soft-edges-${++effectId}`, bounds(filter, shape, radius), primitive(filter, "feMorphology", {
    in: "SourceAlpha",
    operator: "erode",
    radius: radius / 2,
    result: "inner"
  }), primitive(filter, "feGaussianBlur", { in: "inner", stdDeviation: radius / 2, result: "edge" }), primitive(filter, "feComposite", { in: "SourceGraphic", in2: "edge", operator: "in" }), defs.append(filter), { below, geometryFilter: `url(#${filter.id})` };
}
var bevelId = 0, PIXELS_PER_INCH = 96, scale2 = (world) => Math.sqrt(Math.abs(world[0] * world[3] - world[1] * world[2])) || 1;
function renderBevel(shape, paths, defs, world, box) {
  let bevel = shape.style.bevel, filled = paths.filter((path) => path.getAttribute("fill") !== "none");
  if (!bevel || !filled.length || bevel.width <= 0 || bevel.height <= 0) return;
  let material = bevelMaterial(bevel.material ?? 0);
  if (material.contrast <= 0 && material.lift <= 0) return;
  let unit = scale2(world), width = bevel.width / unit, light = bevelLight(bevel.lighting ?? 0), table = bevelHeightTable(bevel.type), filter = svgElement("filter");
  filter.id = `visio-bevel-${++bevelId}`, filter.setAttribute("filterUnits", "userSpaceOnUse");
  let region = box ?? {
    x: Math.min(0, shape.width),
    y: Math.min(0, shape.height),
    width: Math.abs(shape.width),
    height: Math.abs(shape.height)
  };
  filter.setAttribute("x", String(region.x - width)), filter.setAttribute("y", String(region.y - width)), filter.setAttribute("width", String(region.width + width * 2)), filter.setAttribute("height", String(region.height + width * 2));
  let add = (name, attributes) => {
    let node = svgElement(name);
    for (let [key, value] of Object.entries(attributes)) node.setAttribute(key, String(value));
    return filter.append(node), node;
  }, merge = [];
  if (material.lift > 0 && (add("feFlood", { "flood-color": "#ffffff", "flood-opacity": material.lift, result: "lift" }), add("feComposite", { in: "lift", in2: "SourceAlpha", operator: "in", result: "lifted" }), merge.push("lifted")), material.contrast > 0) {
    add("feGaussianBlur", {
      in: "SourceAlpha",
      stdDeviation: width * BEVEL_BLUR_WIDTHS || 1e-6,
      result: "blurred"
    });
    let transfer = add("feComponentTransfer", { in: "blurred", result: "height" }), func = svgElement("feFuncA");
    func.setAttribute("type", "table"), func.setAttribute("tableValues", table.values.join(" ")), transfer.append(func);
    let lit = add("feDiffuseLighting", {
      in: "height",
      surfaceScale: Math.min(60, table.rise * bevel.height * PIXELS_PER_INCH),
      diffuseConstant: 1,
      "lighting-color": "#ffffff",
      result: "lit"
    }), distant = svgElement("feDistantLight");
    lit.append(distant), distant.setAttribute("azimuth", String(light.azimuth)), distant.setAttribute("elevation", String(Math.max(1, Math.min(90, light.elevation))));
    let [offset, slope] = [light.ambient / light.face, light.diffuse / light.face], c = material.contrast, row = (color, k, k0) => `0 0 0 0 ${color}  0 0 0 0 ${color}  0 0 0 0 ${color}  ${k} 0 0 0 ${k0}`;
    add("feColorMatrix", {
      in: "lit",
      type: "matrix",
      values: row(0, -c * slope, c * (1 - offset)),
      result: "low"
    }), add("feColorMatrix", {
      in: "lit",
      type: "matrix",
      values: row(1, 0.6 * c * slope, 0.6 * c * (offset - 1)),
      result: "high"
    }), merge.push("low", "high");
  }
  add("feMerge", { result: "both" }).append(
    ...merge.map((name) => {
      let node = svgElement("feMergeNode");
      return node.setAttribute("in", name), node;
    })
  ), add("feComposite", { in: "both", in2: "SourceAlpha", operator: "in" }), defs.append(filter);
  let group = svgElement("g");
  group.dataset.bevel = "", group.dataset.bevelType = String(bevel.type), group.setAttribute("pointer-events", "none"), group.setAttribute("aria-hidden", "true"), group.setAttribute("filter", `url(#${filter.id})`);
  for (let source of filled) {
    let copy = svgElement("path");
    copy.setAttribute("d", source.getAttribute("d") ?? ""), copy.setAttribute("fill", "#000000"), copy.setAttribute("stroke", "none"), group.append(copy);
  }
  return group;
}
function rotation3dWrapper(shape, projected = false) {
  let rotation = shape.style.rotation3d;
  if (!rotation) return;
  let [a, b, c, d] = visioRotation3dMatrix(rotation), cx = shape.width / 2, cy = shape.height / 2, wrapper = svgElement("g");
  return wrapper.dataset.rotation3d = "", rotation.perspective > 0 && (wrapper.dataset.perspective = ""), projected && (wrapper.dataset.solid3d = ""), projected || wrapper.setAttribute(
    "transform",
    `matrix(${a} ${b} ${c} ${d} ${cx - a * cx - c * cy} ${cy - b * cx - d * cy})`
  ), wrapper;
}
function flatContent(shape, world) {
  let rotation = shape.style.rotation3d, projection = createProjection(
    rotation,
    { x: shape.width / 2, y: shape.height / 2 },
    scale2(world)
  ), wrapper = svgElement("g");
  return wrapper.dataset.solidFlat = "", wrapper.setAttribute(
    "transform",
    `matrix(${projectionMatrix(projection, shape.width, shape.height).join(" ")})`
  ), wrapper;
}
function groupChildrenWrapper(shape, world) {
  let rotation = shape.style.rotation3d;
  if (shape.kind !== "group" || !rotation) return;
  let projection = createProjection(
    rotation,
    { x: shape.width / 2, y: shape.height / 2 },
    scale2(world)
  ), wrapper = svgElement("g");
  return wrapper.dataset.group3d = "", rotation.perspective > 0 && (wrapper.dataset.group3dPerspective = ""), wrapper.setAttribute(
    "transform",
    `matrix(${projectionMatrix(projection, shape.width, shape.height).join(" ")})`
  ), wrapper;
}
var inchesPerUnit = (world) => Math.sqrt(Math.abs(world[0] * world[3] - world[1] * world[2])) || 1;
function solidRender(shape, world) {
  let rotation = shape.style.rotation3d;
  if (!rotation || rotation.perspective <= 0 && !shape.style.extrusion) return;
  let unit = inchesPerUnit(world), projection = createProjection(rotation, { x: shape.width / 2, y: shape.height / 2 }, unit), depth = (shape.style.extrusion?.depth ?? 0) / unit, margin = ((shape.style.contour?.size ?? 0) + (shape.style.bevel?.width ?? 0)) / unit, corners = [];
  for (let z of depth > 0 ? [0, -depth] : [0])
    for (let x2 of [0, shape.width])
      for (let y2 of [0, shape.height]) corners.push(projection.point(x2, y2, z));
  let xs = corners.map((p) => p.x), ys = corners.map((p) => p.y), [x, y] = [Math.min(...xs) - margin, Math.min(...ys) - margin];
  return {
    projection,
    unit,
    bounds: { x, y, width: Math.max(...xs) + margin - x, height: Math.max(...ys) + margin - y }
  };
}
var clampByte = (value) => Math.max(0, Math.min(255, Math.round(value)));
function shadeColor(hex, factor) {
  return `#${[1, 3, 5].map((index) => parseInt(hex.slice(index, index + 2), 16) || 0).map((value) => clampByte(factor <= 1 ? value * factor : value + (255 - value) * (factor - 1))).map((value) => value.toString(16).padStart(2, "0")).join("")}`;
}
var layer = (name) => {
  let group = svgElement("g");
  return group.dataset[name] = "", group.setAttribute("pointer-events", "none"), group.setAttribute("aria-hidden", "true"), group;
}, polygon = (d, fill, stroke) => {
  let path = svgElement("path");
  return path.setAttribute("d", d), path.setAttribute("fill", fill), stroke ? (path.setAttribute("stroke", stroke.color), path.setAttribute("stroke-width", String(stroke.width)), path.setAttribute("stroke-linejoin", "round")) : path.setAttribute("stroke", "none"), path;
};
function renderSolid(shape, solid, projectedPaths) {
  let { extrusion, contour } = shape.style;
  if (!extrusion && !contour) return;
  let filled = shape.geometry.filter((geometry) => geometry.fill).map((geometry) => geometry.path), faces = extrusion ? extrudePaths(filled, solid.projection, extrusion.depth / solid.unit) : void 0, group = svgElement("g");
  if (group.dataset.solid = "", group.setAttribute("pointer-events", "none"), group.setAttribute("aria-hidden", "true"), contour) {
    let outline = layer("contour"), stroke = { color: contour.color, width: 2 * contour.size / solid.unit };
    for (let d of projectedPaths) outline.append(polygon(d, contour.color, stroke));
    if (faces) {
      faces.back.length && outline.append(polygon(extrusionPathData(faces.back), contour.color, stroke));
      for (let face of faces.sides)
        outline.append(polygon(extrusionPathData([face.points]), contour.color, stroke));
    }
    group.append(outline);
  }
  if (extrusion && faces) {
    let solidGroup = layer("extrusion");
    faces.back.length && solidGroup.append(polygon(extrusionPathData(faces.back), shadeColor(extrusion.color, 0.7)));
    for (let face of faces.sides)
      solidGroup.append(
        polygon(
          extrusionPathData([face.points]),
          shadeColor(extrusion.color, face.shade),
          // A hairline in the face colour closes the seams between adjacent faces.
          { color: shadeColor(extrusion.color, face.shade), width: 0.5 / (solid.unit * 96) }
        )
      );
    group.append(solidGroup);
  }
  return group.childElementCount ? group : void 0;
}

// src/visio/render-svg.ts
var NS2 = "http://www.w3.org/2000/svg";
function svgElement(name) {
  return document.createElementNS(NS2, name);
}
function safeColor(value, fallback = "#273c46") {
  return /^(#[\da-f]{3,8}|[a-z]+|(?:rgb|hsl)a?\([\d.,%\s+-]+\))$/i.test(value) ? value : fallback;
}
function matrix(value) {
  return `matrix(${value.map((number) => Number.isFinite(number) ? number : 0).join(" ")})`;
}
var validatedDocuments = /* @__PURE__ */ new WeakSet();
function markValidatedDocument(document2) {
  validatedDocuments.add(document2);
}
function renderValidatedPage(model, page, options = {}) {
  return renderPageCore(model, page, options, validatedDocuments.has(model));
}
function renderPage(model, page, options = {}) {
  return renderPageCore(model, page, options, false);
}
function renderPageCore(model, page, options, skipValidation) {
  if (skipValidation || assertViewableDocument(model), !model.pages.includes(page))
    throw new Error("The selected page does not belong to this document.");
  let overrides = layerOverrideMaps(
    model,
    options.layerVisibilityOverrides ?? EMPTY_LAYER_OVERRIDES
  ), visible = overrides.size ? /* @__PURE__ */ new WeakMap() : void 0, pages = backgroundsUnder(model, page, getVisioPageLayers(model, page.id));
  for (let source of visible ? pages : []) {
    let layerVisibilityOverrides = overrides.get(source.id);
    for (let entry of resolveVisioPageVisibility(
      source,
      layerVisibilityOverrides ? { layerVisibilityOverrides } : {}
    ))
      visible.set(entry.shape, !entry.hidden);
  }
  let svg = svgElement("svg");
  options.static || svg.classList.add("paper"), svg.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns", NS2), options.static && svg.setAttributeNS(
    "http://www.w3.org/2000/xmlns/",
    "xmlns:xlink",
    "http://www.w3.org/1999/xlink"
  ), svg.setAttribute("viewBox", `0 0 ${page.width} ${page.height}`), svg.setAttribute("role", options.static ? "img" : "group"), svg.setAttribute("aria-label", page.accessibilityTitle || page.name), page.alternativeText && svg.setAttribute("aria-description", page.alternativeText);
  let title = svgElement("title");
  if (title.textContent = page.accessibilityTitle || page.name, svg.append(title), page.alternativeText) {
    let description = svgElement("desc");
    description.textContent = page.alternativeText, svg.append(description);
  }
  let defs = svgElement("defs");
  svg.append(defs);
  let root = svgElement("g");
  root.setAttribute("transform", `translate(0 ${page.height}) scale(1 -1)`), svg.append(root);
  let context = {
    pageHeight: page.height,
    defs,
    warnings: /* @__PURE__ */ new Set(),
    resources: new RenderResources(options.static ? defs : void 0),
    nodes: 0,
    textBudget: createTextLayoutBudget(),
    vectorBudget: new ForeignVectorBudget(),
    renderable: /* @__PURE__ */ new WeakMap(),
    visible,
    interactive: !options.static && options.interactive !== false,
    static: options.static === true,
    jumps: /* @__PURE__ */ new Map()
  };
  try {
    for (let layer2 of pages) {
      context.jumps = visioLineJumpPaths(layer2);
      for (let shape of layer2.shapes) drawShape(shape, root, context, layer2.id);
    }
  } catch (error) {
    throw context.resources.dispose(), error;
  }
  return context.interactive && svg.querySelector("[data-shape-id]")?.setAttribute("tabindex", "0"), { svg, warnings: [...context.warnings], dispose: () => context.resources.dispose() };
}
function drawShape(shape, parent, context, pageId, parentTransform = VISIO_IDENTITY_TRANSFORM) {
  if (!hasVisibleShapeContent(shape, context.visible, context.renderable)) return;
  if (++context.nodes > 5e4) {
    context.warnings.add(
      "Some drawing content was omitted because it exceeds the safe rendering node limit."
    );
    return;
  }
  let label = shape.text.hidden ? "" : shape.text.plainText, group = svgElement("g");
  group.setAttribute("transform", matrix(shape.transform)), context.interactive && (group.dataset.shapeId = shape.id, group.dataset.shapeName = shape.name, group.dataset.pageId = pageId, group.setAttribute("role", shape.kind === "group" ? "group" : "button"), group.setAttribute("tabindex", "-1"), group.setAttribute(
    "aria-label",
    shape.accessibilityTitle || shape.alternativeText || label || shape.name || `Shape ${shape.id}`
  ), shape.alternativeText && group.setAttribute("aria-description", shape.alternativeText));
  let title = svgElement("title");
  if (title.textContent = shape.screenTip || shape.accessibilityTitle || label || shape.name, group.append(title), shape.alternativeText) {
    let description = svgElement("desc");
    description.textContent = shape.alternativeText, group.append(description);
  }
  parent.append(group);
  let world = composeVisioTransform(parentTransform, shape.transform), own = () => drawOwn(shape, group, context, world), children = () => {
    let host = groupChildrenWrapper(shape, world);
    host && group.append(host);
    for (let child of shape.children) drawShape(child, host ?? group, context, pageId, world);
  };
  if (shape.kind === "group" && shape.groupDisplayMode === 0) {
    children();
    return;
  }
  if (shape.kind === "group" && shape.groupDisplayMode === 2) {
    children(), own();
    return;
  }
  own(), children();
}
function drawOwn(shape, outer, context, world) {
  let { warnings, defs, resources } = context, solid = solidRender(shape, world), turned = rotation3dWrapper(shape, !!solid);
  turned && outer.append(turned);
  let group = turned ?? outer, flat = solid && !shape.style.rotation3d?.keepTextFlat ? flatContent(shape, world) : group, lineStyle = context.static ? visioSvgStrokeStyle(shape.style) : shape.style;
  if (context.interactive && !shape.text.hidden && shape.text.plainText && !shape.geometry.some(
    (geometry) => geometry.fill && shape.style.fill !== "none" || geometry.stroke && shape.style.linePattern !== 0
  )) {
    let hit = svgElement("rect");
    hit.dataset.textHit = "", hit.setAttribute("transform", matrix(shape.text.transform)), hit.setAttribute("width", String(shape.text.width)), hit.setAttribute("height", String(shape.text.height)), hit.setAttribute("fill", "transparent"), hit.setAttribute("pointer-events", "all"), hit.setAttribute("vector-effect", "non-scaling-stroke"), flat.append(hit);
  }
  let fill = shape.geometry.some((geometry) => geometry.fill) ? fillPaint(shape.style, defs, resources, world, context.pageHeight) : "none", stroke = shape.geometry.some((geometry) => geometry.stroke) && shape.style.linePattern !== 0 ? linePaint(lineStyle, defs, resources, world, context.pageHeight, [
    shape.width,
    shape.height
  ]) : "none", paths = [], jumps = context.jumps.get(shape);
  for (let [index, geometry] of shape.geometry.entries()) {
    if (++context.nodes > 5e4) {
      warnings.add(
        "Some drawing content was omitted because it exceeds the safe rendering node limit."
      );
      return;
    }
    let path = svgElement("path");
    shape.style.fillPattern && path.setAttribute("shape-rendering", "crispEdges"), context.interactive && (path.dataset.geometry = ""), path.setAttribute(
      "d",
      solid && projectPathData(geometry.path, solid.projection) || (jumps?.[index] ?? geometry.path)
    ), jumps && context.interactive && (path.dataset.lineJumps = ""), path.setAttribute("fill", geometry.fill ? fill : "none"), path.setAttribute("fill-opacity", String(shape.style.fillOpacity));
    let stroked = geometry.stroke && shape.style.linePattern !== 0;
    if (path.setAttribute("stroke", stroked ? stroke : "none"), path.setAttribute("stroke-width", String(lineStyle.lineWidth)), context.interactive && (path.style.strokeWidth = `max(${lineStyle.lineWidth}, var(--vv-hairline, 0))`), path.setAttribute("stroke-opacity", String(shape.style.lineOpacity)), path.setAttribute("stroke-linejoin", "round"), path.setAttribute("stroke-linecap", shape.style.lineCap ?? "round"), stroked && shape.style.linePattern > 1) {
      let dash = visioLineDashLengths(lineStyle);
      dash ? path.setAttribute("stroke-dasharray", dash.join(" ")) : warnings.add("An unresolved line pattern is shown as a solid stroke.");
    }
    stroked && applyArrowheads(path, lineStyle, defs, warnings, resources, geometry.ends), group.append(path), paths.push(path);
  }
  let effects = renderShapeEffects(shape, paths, defs, world);
  for (let layer2 of effects.below) group.insertBefore(layer2, paths[0]);
  if (effects.geometryFilter)
    for (let path of paths) path.setAttribute("filter", effects.geometryFilter);
  let shadow = renderShadow(shape, paths, defs, world);
  shadow && group.insertBefore(shadow, effects.below[0] ?? paths[0]);
  let bevel = renderBevel(shape, paths, defs, world, solid?.bounds);
  if (bevel && group.append(bevel), solid) {
    let behind = renderSolid(
      shape,
      solid,
      paths.filter((path) => path.getAttribute("fill") !== "none").map((path) => path.getAttribute("d") ?? "")
    );
    behind && group.insertBefore(behind, paths[0] ?? null);
  }
  let raster = renderImage(shape, resources);
  raster && flat.append(raster);
  let chart = renderEmbeddedChart(shape);
  chart && flat.append(chart);
  let vector = renderForeignVectorShape(shape, context.vectorBudget);
  vector && flat.append(vector), !shape.text.hidden && shape.text.plainText && (shape.style.rotation3d?.keepTextFlat ? outer : flat).append(
    renderText(shape.text, warnings, context.textBudget)
  ), shape.kind === "foreign" && !shape.image && !shape.foreignVector && !shape.embeddedObject && !shape.oleObject && warnings.add("Embedded or foreign objects are not rendered in this build."), flat !== group && group.append(flat);
}

export { EMPTY_LAYER_OVERRIDES, VIEWER_LAYER_LIMITS, documentVisibility, drawingFontFamily, layerOverrideMaps, loadVisioChartPainter, markValidatedDocument, matrix, onVisioChartPainter, prepareVisioCharts, renderPage, renderValidatedPage, survivingOverrides, svgElement, visibleSelection, visioFontStack };
