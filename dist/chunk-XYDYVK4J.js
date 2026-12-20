import { picturePaint } from './chunk-ETPATENI.js';
import { OfficeElement, controlStyles, definer } from './chunk-RC3W3CDI.js';
import { html } from 'lit';
import { hexToRgbChannels } from 'ooxml-core/color';
import { resolveDiagramSceneCamera, projectDiagramScenePoint, resolveDrawingColor, buildRectPathGradientSvg, diagramShape3dView } from 'ooxml-core/diagram';
import { evaluatePresetShape } from 'ooxml-core/geometry';
import { drawingPathData, resolveDrawingOuterShadow } from 'ooxml-core/drawingml';
import { wrapStyledRuns, getSubstituteFontFamily, designTextWidthEm } from 'ooxml-core/text';

var SVG_NS = "http://www.w3.org/2000/svg";
function diagramShapeElement(doc, shape, approximated) {
  let width = shape.frame.width / 9525, height = shape.frame.height / 9525;
  if (!shape.paths?.length && ["rect", "ellipse"].includes(shape.geometry)) {
    let element = doc.createElementNS(SVG_NS, shape.geometry === "ellipse" ? "ellipse" : "rect");
    return shape.geometry === "ellipse" ? (element.setAttribute("cx", String(width / 2)), element.setAttribute("cy", String(height / 2)), element.setAttribute("rx", String(width / 2)), element.setAttribute("ry", String(height / 2))) : (element.setAttribute("width", String(width)), element.setAttribute("height", String(height))), element;
  }
  let evaluated = shape.paths?.length ? void 0 : evaluatePresetShape(shape.geometry, width, height, shape.adjustments), paths = shape.paths?.map((path) => ({
    d: drawingPathData(path, width, height),
    fill: path.fill,
    stroke: path.stroke
  })) ?? evaluated?.paths;
  if (paths?.length) {
    let group = doc.createElementNS(SVG_NS, "g");
    for (let path of paths) {
      let element = doc.createElementNS(SVG_NS, "path");
      element.setAttribute("d", path.d), path.fill === "none" && element.setAttribute("fill", "none"), path.stroke === false && element.setAttribute("stroke", "none"), group.append(element);
    }
    return group;
  }
  approximated.includes(shape.geometry) || approximated.push(shape.geometry);
  let rect = doc.createElementNS(SVG_NS, "rect");
  return rect.setAttribute("width", String(width)), rect.setAttribute("height", String(height)), rect.setAttribute("data-approximated", shape.geometry), rect;
}

// src/smartart/smartart-picture.ts
function diagramPictureFill(doc, defs, fill, part, resolve, report, context) {
  let fail = (reason) => {
    let key = `picture:${reason}`;
    report.approximatedFills.includes(key) || report.approximatedFills.push(key);
  };
  if (fill.unsupportedPicture?.length) return fail(fill.unsupportedPicture.join(","));
  if (fill.linkRelId && !fill.relId) return fail("external");
  if (!part || !resolve) return fail("unresolved");
  let url = resolve(part);
  if (!url) return fail("missing-media");
  let effects = picturePaint(doc, defs, fill, url, context);
  return effects.unapplied.length && (report.unappliedEffects = [
    .../* @__PURE__ */ new Set([
      ...report.unappliedEffects ?? [],
      ...effects.unapplied.map((name) => `picture:${name}`)
    ])
  ]), effects.approximated?.length && report.approximatedFills.push(...effects.approximated.map((name) => `picture:${name}`)), effects.paint;
}
var NS = "http://www.w3.org/2000/svg", serial = 0;
function diagramFill(doc, defs, fill, scheme, report, pictureParts = {}, resolvePicture, pictureContext) {
  if (!fill || fill.kind === "none") return "none";
  if (fill.kind === "solid") return colorToCss(fill.color, scheme, report) ?? "none";
  if (fill.kind === "picture")
    return diagramPictureFill(
      doc,
      defs,
      fill,
      // A relationship id such as `constructor` is not a picture part.
      fill.relId && Object.hasOwn(pictureParts, fill.relId) ? pictureParts[fill.relId] : void 0,
      resolvePicture,
      report,
      pictureContext
    ) ?? "#d1d5db";
  if (fill.kind !== "gradient")
    return report.approximatedFills.includes(fill.kind) || report.approximatedFills.push(fill.kind), "#d1d5db";
  let id = `office-smartart-paint-${++serial}`;
  if (fill.path === "rect") {
    let stops = fill.stops.flatMap((stop) => {
      let color = resolveDrawingColor(stop.color, {
        scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
      });
      return color ? [{ position: stop.position, color: color.hex, opacity: color.alpha }] : [];
    }), pattern = doc.createElementNS(NS, "pattern");
    pattern.id = id, pattern.setAttribute("width", "1"), pattern.setAttribute("height", "1"), pattern.setAttribute("patternContentUnits", "objectBoundingBox");
    let image = doc.createElementNS(NS, "image");
    return image.setAttribute("width", "1"), image.setAttribute("height", "1"), image.setAttribute("preserveAspectRatio", "none"), image.setAttribute(
      "href",
      `data:image/svg+xml,${encodeURIComponent(buildRectPathGradientSvg(stops, void 0, fill.fillToRect, { bands: 40, independentOpacity: true }))}`
    ), pattern.append(image), defs.append(pattern), `url(#${id})`;
  }
  let radial = !!fill.path, gradient = doc.createElementNS(NS, radial ? "radialGradient" : "linearGradient");
  if (gradient.id = id, radial) {
    let rect = fill.fillToRect;
    gradient.setAttribute("cx", String(rect ? (rect.l + 1 - rect.r) / 2 : 0.5)), gradient.setAttribute("cy", String(rect ? (rect.t + 1 - rect.b) / 2 : 0.5)), gradient.setAttribute("r", "0.5"), fill.path !== "circle" && !report.approximatedFills.includes(`gradient:${fill.path}`) && report.approximatedFills.push(`gradient:${fill.path}`);
  } else {
    let radians = (fill.angle ?? 0) * Math.PI / 180, dx = Math.cos(radians) / 2, dy = Math.sin(radians) / 2;
    gradient.setAttribute("x1", String(0.5 - dx)), gradient.setAttribute("y1", String(0.5 - dy)), gradient.setAttribute("x2", String(0.5 + dx)), gradient.setAttribute("y2", String(0.5 + dy));
  }
  for (let stop of fill.stops) {
    let element = doc.createElementNS(NS, "stop");
    element.setAttribute("offset", `${stop.position}%`), element.setAttribute("stop-color", colorToCss(stop.color, scheme, report) ?? "#808080"), gradient.append(element);
  }
  return defs.append(gradient), `url(#${id})`;
}
var NS2 = "http://www.w3.org/2000/svg";
function runStyle(element, run, fonts, scheme, report) {
  run.sizePt !== void 0 && element.setAttribute("font-size", String(run.sizePt * 96 / 72)), run.bold !== void 0 && element.setAttribute("font-weight", run.bold ? "700" : "400"), run.italic !== void 0 && element.setAttribute("font-style", run.italic ? "italic" : "normal"), run.underline !== void 0 && element.setAttribute("text-decoration", run.underline ? "underline" : "none"), run.color && element.setAttribute("fill", colorToCss(run.color, scheme, report) ?? "currentColor");
  let typeface = run.typeface, font = typeface === "+mj-lt" ? fonts.major : typeface === "+mn-lt" ? fonts.minor : typeface;
  font && element.setAttribute("font-family", getSubstituteFontFamily(font));
}
function diagramTextElement(doc, shape, scheme, fonts, report) {
  let frame = shape.textFrame ?? shape.frame, ox = (frame.x - shape.frame.x) / 9525, oy = (frame.y - shape.frame.y) / 9525, w = frame.width / 9525, h = frame.height / 9525, sourceParagraphs = shape.text?.paragraphs ?? [], insets = shape.text?.insetsEmu, contentX = ox + (insets?.left ?? 0) / 9525, contentY = oy + (insets?.top ?? 0) / 9525, contentWidth = Math.max(1, w - ((insets?.left ?? 0) + (insets?.right ?? 0)) / 9525), contentHeight = Math.max(1, h - ((insets?.top ?? 0) + (insets?.bottom ?? 0)) / 9525), paragraphs = sourceParagraphs.flatMap((paragraph, paragraphIndex) => {
    let runs = paragraph.runs.map((run) => ({ ...paragraph.defaultProperties, ...run })), measure = (content, run) => {
      let family = run.typeface === "+mj-lt" ? fonts.major : run.typeface === "+mn-lt" ? fonts.minor : run.typeface, em = designTextWidthEm(content, family ?? fonts.minor ?? "Arial", run.bold);
      if (em === void 0) {
        let issue = `font-metrics:${family ?? fonts.minor ?? "Arial"}`;
        report.approximatedText?.includes(issue) || (report.approximatedText = [...report.approximatedText ?? [], issue]);
      }
      return (em ?? [...content].length * 0.5) * (run.sizePt ?? 12) * 96 / 72;
    }, maxWidth = shape.body?.bodyProperties?.wrap === "none" ? 1 / 0 : contentWidth, plain = runs.map((run) => run.text).join(""), offset = 0, lines = wrapStyledRuns(runs, maxWidth, measure, { breakWords: true });
    return lines.map((line, index) => {
      let content = line.map((run) => run.text).join(""), start = plain.indexOf(content, offset), separator = start >= offset ? plain.slice(offset, start) : "";
      return offset = Math.max(offset, start + content.length), {
        ...paragraph,
        runs: line,
        separatorBefore: index === 0 && paragraphIndex > 0 ? `
` : separator,
        first: index === 0,
        last: index === lines.length - 1
      };
    });
  }), first = paragraphs[0]?.runs[0], size = (first?.sizePt ?? 12) * 96 / 72, text = doc.createElementNS(NS2, "text");
  text.setAttribute("x", String(ox + w / 2)), text.setAttribute("y", String(oy + h / 2)), text.setAttribute("text-anchor", "middle"), text.setAttribute("dominant-baseline", "central"), text.setAttribute("font-size", String(size)), text.setAttribute(
    "fill",
    colorToCss(first?.color ?? shape.style?.font?.color, scheme, report) ?? "currentColor"
  );
  let ref = shape.style?.font?.fontIndex, inherited = ref === "major" ? fonts.major : ref === "minor" ? fonts.minor : void 0;
  inherited && text.setAttribute("font-family", getSubstituteFontFamily(inherited)), first && runStyle(text, first, fonts, scheme, report);
  let body = shape.body?.bodyProperties;
  (body?.scene3d || body?.shape3d) && (report.approximatedText = [.../* @__PURE__ */ new Set([...report.approximatedText ?? [], "3d"])]), body && (body.vertical && body.vertical !== "horz" || body.rotation || (body.columnCount ?? 1) > 1) && (report.approximatedText = [
    .../* @__PURE__ */ new Set([...report.approximatedText ?? [], "vertical-or-multicolumn"])
  ]), shape.body?.paragraphs.some(
    (paragraph) => paragraph.properties?.bullet && paragraph.properties.bullet.kind !== "none" || paragraph.properties?.tabStops?.length
  ) && (report.approximatedText = [.../* @__PURE__ */ new Set([...report.approximatedText ?? [], "bullets-or-tabs"])]);
  let spacing = (value, nominal) => value ? value.unit === "points" ? value.value * 96 / 72 : value.value * nominal : 0, heights = paragraphs.map((paragraph) => {
    let nominal = Math.max(size, ...paragraph.runs.map((run) => (run.sizePt ?? 12) * 96 / 72));
    return {
      line: paragraph.lineSpacing ? spacing(paragraph.lineSpacing, nominal) : nominal * 1.2,
      before: paragraph.first ? spacing(paragraph.spaceBefore, nominal) : 0,
      after: paragraph.last ? spacing(paragraph.spaceAfter, nominal) : 0
    };
  }), totalHeight = heights.reduce(
    (sum, value) => sum + value.line + value.before + value.after,
    0
  ), anchor = shape.text?.anchor, y = anchor === "t" ? contentY : anchor === "b" ? contentY + contentHeight - totalHeight : contentY + (contentHeight - totalHeight) / 2;
  return paragraphs.forEach((paragraph, index) => {
    paragraph.separatorBefore && text.append(doc.createTextNode(paragraph.separatorBefore));
    let line = doc.createElementNS(NS2, "tspan"), align = paragraph.align, x = align === "l" ? contentX : align === "r" ? contentX + contentWidth : contentX + contentWidth / 2, height = heights[index] ?? { line: size, before: 0, after: 0 };
    y += height.before, line.setAttribute("x", String(x)), line.setAttribute("y", String(y + height.line / 2)), line.setAttribute("text-anchor", align === "l" ? "start" : align === "r" ? "end" : "middle");
    for (let run of paragraph.runs) {
      let span = doc.createElementNS(NS2, "tspan");
      span.textContent = run.text, runStyle(
        span,
        { bold: false, italic: false, underline: false, ...paragraph.defaultProperties, ...run },
        fonts,
        scheme,
        report
      ), line.append(span);
    }
    text.append(line), y += height.line + height.after;
  }), text;
}
var NS3 = "http://www.w3.org/2000/svg", serial2 = 0;
function diagramEffects(doc, defs, body, shape, scheme, report) {
  let theme = {
    scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
  };
  for (let effect of shape.effects?.effects ?? []) {
    let shadow = effect.kind === "outerShadow" ? resolveDrawingOuterShadow(effect, theme) : void 0;
    if (!shadow) {
      report.unappliedEffects = [.../* @__PURE__ */ new Set([...report.unappliedEffects ?? [], effect.kind])];
      continue;
    }
    let filter = doc.createElementNS(NS3, "filter");
    filter.id = `office-smartart-shadow-${++serial2}`, filter.setAttribute("filterUnits", "userSpaceOnUse");
    let pad = Math.max(
      shadow.blur * 3 + Math.abs(shadow.dx),
      shadow.blur * 3 + Math.abs(shadow.dy),
      1
    );
    filter.setAttribute("x", String(-pad)), filter.setAttribute("y", String(-pad)), filter.setAttribute("width", String(shape.frame.width / 9525 + pad * 2)), filter.setAttribute("height", String(shape.frame.height / 9525 + pad * 2)), filter.setAttribute("color-interpolation-filters", "sRGB");
    let drop = doc.createElementNS(NS3, "feDropShadow");
    drop.setAttribute("dx", String(shadow.dx)), drop.setAttribute("dy", String(shadow.dy)), drop.setAttribute("stdDeviation", String(shadow.blur / 2)), drop.setAttribute("flood-color", shadow.color), drop.setAttribute("flood-opacity", String(shadow.opacity)), filter.append(drop), defs.append(filter), body.setAttribute("filter", `url(#${filter.id})`);
  }
}
var NS4 = "http://www.w3.org/2000/svg", EMU_PER_PX = 9525, DEFAULT_BEVEL_EMU = 76200, DEPTH_STEPS = 6, serial3 = 0, AZIMUTH = {
  t: 270,
  tr: 315,
  r: 0,
  br: 45,
  b: 90,
  bl: 135,
  l: 180,
  tl: 225
}, SPECULAR = {
  metal: 1.4,
  softmetal: 1.1,
  clear: 1.2,
  plastic: 1,
  warmMatte: 0.55,
  matte: 0.45,
  powder: 0.35,
  translucentPowder: 0.35,
  softEdge: 0.7,
  dkEdge: 0.8,
  flat: 0
};
function projectedPlacement(camera, centre, frame, z = 0) {
  let w = frame.width > 0 ? frame.width : 1, h = frame.height > 0 ? frame.height : 1, origin = projectDiagramScenePoint(camera, centre, { x: frame.x, y: frame.y, z }), right = projectDiagramScenePoint(camera, centre, { x: frame.x + w, y: frame.y, z }), down = projectDiagramScenePoint(camera, centre, { x: frame.x, y: frame.y + h, z });
  return [
    (right.x - origin.x) / w,
    (right.y - origin.y) / w,
    (down.x - origin.x) / h,
    (down.y - origin.y) / h,
    origin.x,
    origin.y
  ].map((value) => Number(value.toFixed(4)));
}
function bevelFilter(doc, defs, widthPx, heightPx, direction, material) {
  let specular = SPECULAR[material ?? ""] ?? 0.8;
  if (specular <= 0) return;
  let filter = doc.createElementNS(NS4, "filter");
  filter.id = `office-smartart-bevel-${++serial3}`, filter.setAttribute("color-interpolation-filters", "sRGB");
  let blur = doc.createElementNS(NS4, "feGaussianBlur");
  blur.setAttribute("in", "SourceAlpha"), blur.setAttribute("stdDeviation", String(Math.max(0.5, widthPx / 2))), blur.setAttribute("result", "bump");
  let light = doc.createElementNS(NS4, "feSpecularLighting");
  light.setAttribute("in", "bump"), light.setAttribute("surfaceScale", String(Math.min(10, Math.max(1, heightPx / widthPx * 4)))), light.setAttribute("specularConstant", String(specular)), light.setAttribute("specularExponent", "18"), light.setAttribute("lighting-color", "#ffffff"), light.setAttribute("result", "highlight");
  let source = doc.createElementNS(NS4, "feDistantLight");
  source.setAttribute("azimuth", String(AZIMUTH[direction] ?? 270)), source.setAttribute("elevation", "40"), light.append(source);
  let clip = doc.createElementNS(NS4, "feComposite");
  clip.setAttribute("in", "highlight"), clip.setAttribute("in2", "SourceAlpha"), clip.setAttribute("operator", "in"), clip.setAttribute("result", "lit");
  let merge = doc.createElementNS(NS4, "feComposite");
  return merge.setAttribute("in", "SourceGraphic"), merge.setAttribute("in2", "lit"), merge.setAttribute("operator", "arithmetic"), merge.setAttribute("k1", "0"), merge.setAttribute("k2", "1"), merge.setAttribute("k3", "0.6"), merge.setAttribute("k4", "0"), filter.append(blur, light, clip, merge), defs.append(filter), `url(#${filter.id})`;
}
function depthOffset(shape, scene, placement, depthPx) {
  let w = shape.frame.width / EMU_PER_PX, h = shape.frame.height / EMU_PER_PX, dx, dy;
  if (placement) {
    let centre = { x: shape.frame.x / EMU_PER_PX + w / 2, y: shape.frame.y / EMU_PER_PX + h / 2 }, face = projectDiagramScenePoint(placement.camera, placement.centre, { ...centre, z: 0 }), back = projectDiagramScenePoint(placement.camera, placement.centre, {
      ...centre,
      z: -depthPx
    }), [a = 1, b = 0, c = 0, d = 1] = placement.matrix, det = a * d - b * c;
    if (Math.abs(det) < 1e-6) return;
    let sx = back.x - face.x, sy = back.y - face.y;
    dx = (d * sx - c * sy) / det, dy = (-b * sx + a * sy) / det;
  } else {
    let camera = resolveDiagramSceneCamera(scene);
    if (!camera) return;
    let centre = { x: w / 2, y: h / 2 }, face = projectDiagramScenePoint(camera, centre, { ...centre, z: 0 }), back = projectDiagramScenePoint(camera, centre, { ...centre, z: -depthPx });
    dx = back.x - face.x, dy = back.y - face.y;
  }
  return Math.hypot(dx, dy) > 0.25 ? { dx, dy } : void 0;
}
function paintDiagramShape3d(doc, defs, group, body, shape, placement) {
  let view = diagramShape3dView(shape);
  if (!view) return !!placement;
  let solid = view.shape, painted = !!placement, depthPx = (solid?.extrusionHeight ?? 0) / EMU_PER_PX, offset = depthPx > 0 ? depthOffset(shape, view.scene, placement, depthPx) : void 0;
  if (offset) {
    let { dx, dy } = offset, side = doc.createElementNS(NS4, "g");
    side.dataset.extrusion = "";
    for (let step = DEPTH_STEPS; step >= 1; step--) {
      let copy = body.cloneNode(false);
      copy.removeAttribute("filter"), copy.setAttribute(
        "transform",
        `translate(${(dx * step / DEPTH_STEPS).toFixed(2)} ${(dy * step / DEPTH_STEPS).toFixed(2)})`
      ), side.append(copy);
    }
    let shade = body.cloneNode(false);
    shade.removeAttribute("filter"), shade.setAttribute("transform", `translate(${(dx / 2).toFixed(2)} ${(dy / 2).toFixed(2)})`), shade.setAttribute("fill", "#000000"), shade.setAttribute("fill-opacity", "0.35"), shade.setAttribute("stroke", "none"), side.append(shade), group.insertBefore(side, body), painted = true;
  }
  if (solid && (solid.bevelTopType !== void 0 || solid.bevelTopWidth || solid.bevelTopHeight) && solid.bevelTopType !== "none") {
    let width = (solid.bevelTopWidth ?? DEFAULT_BEVEL_EMU) / EMU_PER_PX, height = (solid.bevelTopHeight ?? DEFAULT_BEVEL_EMU) / EMU_PER_PX, half = Math.min(shape.frame.width, shape.frame.height) / EMU_PER_PX / 2, filter = bevelFilter(
      doc,
      defs,
      Math.max(0.5, Math.min(width, half * 0.9)),
      Math.max(0.5, height),
      view.scene?.lightRigDirection ?? "t",
      solid.presetMaterial
    );
    if (filter) {
      let wrap = doc.createElementNS(NS4, "g");
      wrap.setAttribute("filter", filter), wrap.dataset.bevel = solid.bevelTopType ?? "circle", group.replaceChild(wrap, body), wrap.append(body);
    }
    painted = true;
  }
  return painted || !!solid?.presetMaterial;
}

// src/smartart/smartart-svg.ts
var SVG_NS2 = "http://www.w3.org/2000/svg", EMU_PER_PX2 = 9525;
function colorToCss(color, scheme, report) {
  if (!color) return;
  let resolved = resolveDrawingColor(color, {
    scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
  }), unapplied = resolved?.unapplied ?? color.transforms.map((transform) => transform.name);
  if (report && unapplied.length && (report.unappliedColorTransforms = [
    .../* @__PURE__ */ new Set([...report.unappliedColorTransforms ?? [], ...unapplied])
  ]), resolved) {
    if (resolved.alpha === 1) return resolved.hex;
    let rgb = hexToRgbChannels(resolved.hex);
    return `rgba(${rgb.r}, ${rgb.g}, ${rgb.b}, ${resolved.alpha})`;
  }
  if (color.kind === "preset")
    return /^[a-z]+$/i.test(color.value) ? color.value.toLowerCase() : "#808080";
  if (!(color.kind === "system" && !color.fallback))
    return "#9ca3af";
}
function diagramExtent(drawing) {
  let width = 0, height = 0;
  for (let { frame } of drawing.shapes)
    width = Math.max(width, frame.x + frame.width), height = Math.max(height, frame.y + frame.height);
  return { width, height };
}
function renderDiagramDrawing(doc, drawing, scheme = {}, fonts = {}, resolvePicture) {
  let report = {
    shapeCount: drawing.shapes.length,
    approximatedGeometries: [],
    flattened3d: 0,
    approximatedFills: []
  }, svg = doc.createElementNS(SVG_NS2, "svg"), defs = doc.createElementNS(SVG_NS2, "defs");
  svg.append(defs);
  let right = 0, bottom = 0, camera = resolveDiagramSceneCamera(drawing.scene3d), extent = drawing.extentEmu ?? diagramExtent(drawing), centre = { x: extent.width / EMU_PER_PX2 / 2, y: extent.height / EMU_PER_PX2 / 2 };
  camera && (report.camera = drawing.scene3d?.cameraPreset ?? "rotation");
  for (let shape of drawing.shapes) {
    let { frame } = shape;
    right = Math.max(right, (frame.x + frame.width) / EMU_PER_PX2), bottom = Math.max(bottom, (frame.y + frame.height) / EMU_PER_PX2);
    let group = doc.createElementNS(SVG_NS2, "g");
    group.dataset.modelId = shape.modelId;
    let cx = frame.width / EMU_PER_PX2 / 2, cy = frame.height / EMU_PER_PX2 / 2, fx = shape.flipHorizontal ? -1 : 1, fy = shape.flipVertical ? -1 : 1, placement = camera ? {
      camera,
      centre,
      matrix: projectedPlacement(camera, centre, {
        x: frame.x / EMU_PER_PX2,
        y: frame.y / EMU_PER_PX2,
        width: frame.width / EMU_PER_PX2,
        height: frame.height / EMU_PER_PX2
      })
    } : void 0, transform = [
      placement ? `matrix(${placement.matrix.join(" ")})` : `translate(${frame.x / EMU_PER_PX2} ${frame.y / EMU_PER_PX2})`
    ];
    shape.rotation && transform.push(`rotate(${shape.rotation} ${cx} ${cy})`), (fx !== 1 || fy !== 1) && transform.push(`translate(${cx} ${cy}) scale(${fx} ${fy}) translate(${-cx} ${-cy})`), group.setAttribute("transform", transform.join(" "));
    let body = diagramShapeElement(doc, shape, report.approximatedGeometries);
    body.setAttribute(
      "fill",
      diagramFill(doc, defs, shape.fill, scheme, report, drawing.pictureParts, resolvePicture, {
        width: frame.width / EMU_PER_PX2,
        height: frame.height / EMU_PER_PX2,
        ...shape.rotation !== void 0 ? { rotation: shape.rotation } : {},
        ...shape.flipHorizontal ? { flipHorizontal: true } : {},
        ...shape.flipVertical ? { flipVertical: true } : {}
      })
    ), diagramEffects(doc, defs, body, shape, scheme, report);
    let stroke = shape.line?.fill && shape.line.widthEmu !== 0 ? diagramFill(
      doc,
      defs,
      shape.line.fill,
      scheme,
      report,
      drawing.pictureParts,
      resolvePicture
    ) : void 0;
    body.setAttribute("stroke", stroke ?? "none"), stroke && body.setAttribute(
      "stroke-width",
      String(Math.max(0.5, (shape.line?.widthEmu ?? 9525) / EMU_PER_PX2))
    ), group.append(body), (shape.has3d || placement) && (paintDiagramShape3d(doc, defs, group, body, shape, placement) ? (report.approximated3d = (report.approximated3d ?? 0) + 1, group.setAttribute("data-approximated-3d", "")) : (report.flattened3d += 1, group.setAttribute("data-flattened-3d", ""))), shape.text?.text && group.append(diagramTextElement(doc, shape, scheme, fonts, report)), svg.append(group);
  }
  return svg.setAttribute(
    "viewBox",
    `0 0 ${Math.max(drawing.extentEmu ? drawing.extentEmu.width / EMU_PER_PX2 : right, 1)} ${Math.max(drawing.extentEmu ? drawing.extentEmu.height / EMU_PER_PX2 : bottom, 1)}`
  ), svg.setAttribute("overflow", "visible"), { svg, report };
}

// raw-css:src/smartart/smartart.css?raw
var smartart_default = `:host {
	display: block;
}
svg {
	display: block;
	width: 100%;
	height: auto;
	max-height: 100%;
}
text {
	pointer-events: none;
}
text:not([font-family]) {
	font-family: var(--office-font);
}
.empty {
	padding: var(--office-space-2);
	font-size: var(--office-font-size-sm);
	color: var(--office-muted-foreground);
}
@media (forced-colors: active) {
	text {
		fill: CanvasText;
	}
}
`;

// src/smartart/smartart.ts
var OfficeUiSmartArt = class extends OfficeElement {
  static styles = controlStyles(smartart_default);
  static properties = {
    drawing: { attribute: false },
    schemeColors: { attribute: false },
    schemeFonts: { attribute: false },
    pictureResolver: { attribute: false },
    label: { type: String }
  };
  figure;
  lastReport;
  constructor() {
    super(), this.drawing = void 0, this.schemeColors = {}, this.schemeFonts = {}, this.pictureResolver = void 0, this.label = null;
  }
  /** The report of the last render (undefined while empty). */
  get report() {
    return this.lastReport;
  }
  /** The SVG is rebuilt only when the drawing or the scheme colours change. */
  willUpdate(changed) {
    if (changed.has("drawing") || changed.has("schemeColors") || changed.has("schemeFonts") || changed.has("pictureResolver"))
      if (!this.drawing || this.drawing.shapes.length === 0)
        this.figure = void 0, this.lastReport = void 0;
      else {
        let { svg, report } = renderDiagramDrawing(
          this.ownerDocument,
          this.drawing,
          this.schemeColors,
          this.schemeFonts,
          this.pictureResolver
        );
        svg.setAttribute("role", "img"), this.figure = svg, this.lastReport = report;
      }
    this.figure?.setAttribute("aria-label", this.label ?? "Diagram");
  }
  updated(changed) {
    this.lastReport && (changed.has("drawing") || changed.has("schemeColors") || changed.has("schemeFonts") || changed.has("pictureResolver")) && this.fire("office-smartart-render", this.lastReport);
  }
  render() {
    return this.figure ? this.figure : html`<div class="empty"
			>${this.drawing ? "This diagram has no cached drawing to show." : ""}</div
		>`;
  }
}, defineSmartArt = definer("office-ui-smartart", () => OfficeUiSmartArt);

export { OfficeUiSmartArt, defineSmartArt, renderDiagramDrawing };
