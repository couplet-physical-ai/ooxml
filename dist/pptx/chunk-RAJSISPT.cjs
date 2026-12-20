'use strict';

var chunkJUW2EXXO_cjs = require('./chunk-JUW2EXXO.cjs');
var chunk23WEOWLT_cjs = require('./chunk-23WEOWLT.cjs');
var pptx = require('ooxml-core/pptx');
var schemaLabelKeys = require('ooxml-core/pptx/editor/render/schema-label-keys');
var diagram = require('ooxml-core/diagram');
var drawingml = require('ooxml-core/drawingml');
var color = require('ooxml-core/color');
var geometry = require('ooxml-core/geometry');

var HEX_COLOR = /^#?[0-9a-f]{6}$/iu;
function hexToRgb(hex2) {
  const cleaned = hex2.replace(/^#/u, "");
  const val = parseInt(cleaned, 16);
  return {
    r: val >> 16 & 255,
    g: val >> 8 & 255,
    b: val & 255
  };
}
function rgbToHex(r, g, b) {
  const clamp2 = (v) => Math.max(0, Math.min(255, Math.round(v)));
  return `#${clamp2(r).toString(16).padStart(2, "0")}${clamp2(g).toString(16).padStart(2, "0")}${clamp2(b).toString(16).padStart(2, "0")}`;
}
function rgbToHsl(r, g, b) {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) {
    return { h: 0, s: 0, l: l * 100 };
  }
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h;
  if (max === rn) {
    h = ((gn - bn) / d + (gn < bn ? 6 : 0)) * 60;
  } else if (max === gn) {
    h = ((bn - rn) / d + 2) * 60;
  } else {
    h = ((rn - gn) / d + 4) * 60;
  }
  return { h, s: s * 100, l: l * 100 };
}
function hslToRgb(h, s, l) {
  const sn = s / 100;
  const ln = l / 100;
  if (sn === 0) {
    const v = Math.round(ln * 255);
    return { r: v, g: v, b: v };
  }
  const hueToRgb = (p2, q2, t) => {
    let tn = t;
    if (tn < 0) {
      tn += 1;
    }
    if (tn > 1) {
      tn -= 1;
    }
    if (tn < 1 / 6) {
      return p2 + (q2 - p2) * 6 * tn;
    }
    if (tn < 1 / 2) {
      return q2;
    }
    if (tn < 2 / 3) {
      return p2 + (q2 - p2) * (2 / 3 - tn) * 6;
    }
    return p2;
  };
  const q = ln < 0.5 ? ln * (1 + sn) : ln + sn - ln * sn;
  const p = 2 * ln - q;
  const hn = h / 360;
  return {
    r: Math.round(hueToRgb(p, q, hn + 1 / 3) * 255),
    g: Math.round(hueToRgb(p, q, hn) * 255),
    b: Math.round(hueToRgb(p, q, hn - 1 / 3) * 255)
  };
}
function interpolateColor(from, to, t, colorSpace, direction) {
  const fromRgb = hexToRgb(from);
  const toRgb = hexToRgb(to);
  if (colorSpace === "rgb") {
    return rgbToHex(
      fromRgb.r + (toRgb.r - fromRgb.r) * t,
      fromRgb.g + (toRgb.g - fromRgb.g) * t,
      fromRgb.b + (toRgb.b - fromRgb.b) * t
    );
  }
  const fromHsl = rgbToHsl(fromRgb.r, fromRgb.g, fromRgb.b);
  const toHsl = rgbToHsl(toRgb.r, toRgb.g, toRgb.b);
  let hDelta = toHsl.h - fromHsl.h;
  const dir = direction ?? "cw";
  if (dir === "cw") {
    if (hDelta < 0) {
      hDelta += 360;
    }
  } else if (hDelta > 0) {
    hDelta -= 360;
  }
  const h = ((fromHsl.h + hDelta * t) % 360 + 360) % 360;
  const s = fromHsl.s + (toHsl.s - fromHsl.s) * t;
  const l = fromHsl.l + (toHsl.l - fromHsl.l) * t;
  const rgb = hslToRgb(h, s, l);
  return rgbToHex(rgb.r, rgb.g, rgb.b);
}
var ATTR_NAME_TO_CSS_PROPERTIES = {
  fillcolor: ["fill", "background-color", "backgroundColor"],
  "fill.color": ["fill", "background-color", "backgroundColor"],
  "style.color": ["color"],
  "stroke.color": ["stroke", "border-color", "borderColor"],
  "stroke.dashstyle": ["stroke", "border-color", "borderColor"],
  "style.visibility": ["color"],
  ppt_c: ["color"],
  ppt_x: ["color"],
  ppt_y: ["color"]
};
function resolveCssProperties(attrName) {
  if (!attrName) {
    return ["color"];
  }
  return (Object.hasOwn(ATTR_NAME_TO_CSS_PROPERTIES, attrName) ? ATTR_NAME_TO_CSS_PROPERTIES[attrName] : void 0) ?? ["color"];
}
function resolveColorAnimationTargets(animationOrAttribute) {
  const attributes = typeof animationOrAttribute === "string" || animationOrAttribute === void 0 ? [animationOrAttribute] : colorAnimationComponents(animationOrAttribute).map(
    (component) => component.targetAttribute
  );
  const targets = [];
  for (const attribute of attributes) {
    const cssProperties = resolveCssProperties(attribute);
    if (cssProperties.includes("fill") && !targets.includes("fill")) {
      targets.push("fill");
    }
    if (cssProperties.includes("stroke") && !targets.includes("stroke")) {
      targets.push("stroke");
    }
  }
  return targets;
}
var ANIMATION_COLOR_BASE_PROPERTIES = {
  color: "--pptx-animation-color-base",
  fill: "--pptx-animation-fill-base",
  stroke: "--pptx-animation-stroke-base"
};
function colorAnimationComponents(colorAnim) {
  return colorAnim.components && colorAnim.components.length > 0 ? colorAnim.components : [colorAnim];
}
function clampPercent(value) {
  return Math.max(0, Math.min(100, value));
}
function applyHslDelta(fromColor, delta, progress) {
  const fromRgb = hexToRgb(fromColor);
  const fromHsl = rgbToHsl(fromRgb.r, fromRgb.g, fromRgb.b);
  const hue = ((fromHsl.h + delta.hue * progress) % 360 + 360) % 360;
  const saturation = clampPercent(fromHsl.s + delta.saturation * progress);
  const lightness = clampPercent(fromHsl.l + delta.lightness * progress);
  const rgb = hslToRgb(hue, saturation, lightness);
  return rgbToHex(rgb.r, rgb.g, rgb.b);
}
function cssNumber(value) {
  const rounded = Math.round(value * 1e6) / 1e6;
  return String(Object.is(rounded, -0) ? 0 : rounded);
}
function baseColorForProperty(property) {
  if (property === "fill" || property === "background-color" || property === "backgroundColor") {
    return `var(${ANIMATION_COLOR_BASE_PROPERTIES.fill}, currentColor)`;
  }
  if (property === "stroke" || property === "border-color" || property === "borderColor") {
    return `var(${ANIMATION_COLOR_BASE_PROPERTIES.stroke}, currentColor)`;
  }
  return `var(${ANIMATION_COLOR_BASE_PROPERTIES.color}, currentColor)`;
}
function relativeHslColor(property, delta, progress) {
  const hue = cssNumber(delta.hue * progress);
  const saturation = cssNumber(delta.saturation * progress);
  const lightness = cssNumber(delta.lightness * progress);
  return `hsl(from ${baseColorForProperty(property)} calc(h + ${hue}) calc(s + ${saturation}) calc(l + ${lightness}) / alpha)`;
}
function timedColorDeclarations(component, progress, themeColorMap) {
  const from = resolveComponentColorHex(component.fromColor, component.fromColorRef, themeColorMap);
  const to = resolveComponentColorHex(component.toColor, component.toColorRef, themeColorMap);
  return resolveCssProperties(component.targetAttribute).map((property) => {
    const base = baseColorForProperty(property);
    let color;
    if (progress === void 0) {
      color = base;
    } else if (component.hslDelta) {
      color = from ? applyHslDelta(from, component.hslDelta, progress) : relativeHslColor(property, component.hslDelta, progress);
    } else if (to && !component.fromColor) {
      const space = component.colorSpace === "hsl" ? `hsl ${component.direction === "ccw" ? "decreasing" : "increasing"} hue` : "srgb";
      color = `color-mix(in ${space}, ${base}, #${to.replace(/^#/u, "")} ${cssNumber(progress * 100)}%)`;
    } else {
      color = absoluteComponentColor(component, progress, themeColorMap);
    }
    return color ? `${property}: ${color};` : "";
  }).join(" ");
}
function resolveComponentColorHex(raw, ref, themeColorMap) {
  if (!raw) {
    return void 0;
  }
  if (HEX_COLOR.test(raw)) {
    return raw;
  }
  return ref ? pptx.resolveThemeColorRef(ref, themeColorMap) : void 0;
}
function absoluteComponentColor(component, progress, themeColorMap) {
  const { colorSpace, direction } = component;
  const fromColor = resolveComponentColorHex(
    component.fromColor,
    component.fromColorRef,
    themeColorMap
  );
  const toColor = resolveComponentColorHex(component.toColor, component.toColorRef, themeColorMap);
  const byColor = resolveComponentColorHex(component.byColor, component.byColorRef, themeColorMap);
  let effectiveFrom;
  let effectiveTo;
  if (fromColor && toColor) {
    effectiveFrom = fromColor;
    effectiveTo = toColor;
  } else if (fromColor && byColor) {
    const fromRgb = hexToRgb(fromColor);
    const byRgb = hexToRgb(byColor);
    effectiveFrom = fromColor;
    effectiveTo = rgbToHex(fromRgb.r + byRgb.r, fromRgb.g + byRgb.g, fromRgb.b + byRgb.b);
  } else if (toColor) {
    effectiveFrom = "#000000";
    effectiveTo = toColor;
  } else {
    return void 0;
  }
  return interpolateColor(effectiveFrom, effectiveTo, progress, colorSpace, direction);
}
function buildColorAnimationKeyframes(colorAnim, keyframeName, steps = 10, themeColorMap) {
  const components = colorAnimationComponents(colorAnim);
  if (!components.some(
    (component) => component.hslDelta !== void 0 || component.toColor !== void 0 || component.fromColor !== void 0 && component.byColor !== void 0
  )) {
    return void 0;
  }
  const lines = [];
  let hasDeclarations = false;
  const actualSteps = Math.max(2, steps);
  for (let i = 0; i <= actualSteps; i++) {
    const t = i / actualSteps;
    const pct = Math.round(t * 100);
    const declarations = [];
    for (const component of components) {
      const cssProperties = resolveCssProperties(component.targetAttribute);
      if (component.hslDelta) {
        const hslFromColor = resolveComponentColorHex(
          component.fromColor,
          component.fromColorRef,
          themeColorMap
        );
        if (component.fromColor && !hslFromColor) {
          continue;
        }
        for (const property of cssProperties) {
          const color2 = hslFromColor ? applyHslDelta(hslFromColor, component.hslDelta, t) : relativeHslColor(property, component.hslDelta, t);
          declarations.push(`${property}: ${color2};`);
          hasDeclarations = true;
        }
        continue;
      }
      const color = absoluteComponentColor(component, t, themeColorMap);
      if (color) {
        declarations.push(...cssProperties.map((property) => `${property}: ${color};`));
        hasDeclarations = true;
      }
    }
    const decls = declarations.join(" ");
    lines.push(`	${pct}% { ${decls} }`);
  }
  return hasDeclarations ? `@keyframes ${keyframeName} {
${lines.join("\n")}
}` : void 0;
}

// src/pptx/render/smartart-layout-family-map.ts
var LAYOUT_FAMILY_MAP = {
  basicBlockList: "list",
  alternatingHexagons: "list",
  horizontalBulletList: "list",
  stackedList: "list",
  tableList: "list",
  trapezoidList: "list",
  verticalBlockList: "list",
  groupedList: "list",
  pyramidList: "list",
  basicChevronProcess: "process",
  continuousBlockProcess: "process",
  segmentedProcess: "process",
  upwardArrow: "process",
  basicTimeline: "timeline",
  bendingProcess: "bending",
  stepDownProcess: "process",
  alternatingFlow: "process",
  descendingProcess: "process",
  accentProcess: "process",
  verticalChevronList: "process",
  horizontalPictureList: "process",
  pictureAccentList: "process",
  basicCycle: "cycle",
  basicPie: "cycle",
  basicRadial: "radial",
  convergingRadial: "radial",
  basicTarget: "radial",
  interlockingGears: "gear",
  hierarchy: "hierarchy",
  basicMatrix: "matrix",
  basicPyramid: "pyramid",
  invertedPyramid: "pyramid",
  basicVenn: "venn",
  linearVenn: "venn",
  basicFunnel: "funnel"
};
var RESOLVED_TYPE_MAP = {
  list: "list",
  process: "process",
  cycle: "cycle",
  hierarchy: "hierarchy",
  relationship: "radial",
  matrix: "matrix",
  pyramid: "pyramid",
  funnel: "funnel",
  target: "target",
  venn: "venn",
  timeline: "timeline",
  chevron: "process",
  bending: "bending",
  gear: "gear"
};
function resolveLayoutFamily(nodes, resolvedLayoutType, layout) {
  if (layout && layout in LAYOUT_FAMILY_MAP) {
    return LAYOUT_FAMILY_MAP[layout];
  }
  if (resolvedLayoutType && resolvedLayoutType in RESOLVED_TYPE_MAP) {
    const mapped = RESOLVED_TYPE_MAP[resolvedLayoutType];
    if (mapped) {
      return mapped;
    }
  }
  const hasChildren = nodes.some((n) => n.children && n.children.length > 0);
  return hasChildren ? "hierarchy" : "list";
}

// src/pptx/render/smartart-builtin-layouts.ts
var loaded;
var loading;
function preloadSmartArtBuiltinLayouts() {
  loading ??= import('ooxml-core/pptx/smartart-layouts').then(
    (module) => loaded = module,
    () => void 0
  );
  return loading;
}
function smartArtBuiltinLayouts() {
  if (!loaded) {
    void preloadSmartArtBuiltinLayouts();
  }
  return loaded;
}
function builtinLayoutPatch(data, layoutId) {
  const library = smartArtBuiltinLayouts();
  if (!library?.findBuiltinSmartArtLayout(layoutId)) {
    return void 0;
  }
  const next = library.applyBuiltinSmartArtLayout(data, layoutId);
  return {
    layoutType: next.layoutType,
    resolvedLayoutType: next.resolvedLayoutType,
    layout: next.layout,
    layoutDefinition: next.layoutDefinition,
    builtinLayoutId: next.builtinLayoutId,
    presLayoutVars: next.presLayoutVars,
    layoutDirty: next.layoutDirty,
    drawingDirty: next.drawingDirty,
    drawingShapes: next.drawingShapes
  };
}

// src/pptx/render/svg-text-lines.ts
var LINE_HEIGHT_RATIO = 1.2;
function centeredSvgTextLines(text, fontSize, options = {}) {
  const lines = options.maxWidth !== void 0 ? chunkJUW2EXXO_cjs.wrapTextByEstimatedWidth(text, options.maxWidth, fontSize) : text.split("\n").filter((line2) => line2.length > 0);
  const centerY = options.centerY ?? 0;
  if (lines.length === 0) {
    return [{ text: "", y: centerY }];
  }
  const lineHeight = options.lineHeight ?? fontSize * (options.lineHeightRatio ?? LINE_HEIGHT_RATIO);
  const blockTop = centerY - lines.length * lineHeight / 2;
  return lines.map((line2, index) => ({
    text: line2,
    y: blockTop + lineHeight / 2 + index * lineHeight
  }));
}

// src/picture-artistic-filters.ts
var clamp = (value, min, max) => Math.min(max, Math.max(min, value));
function buildDiscreteTable(steps) {
  const values = [];
  for (let i = 0; i < steps; i++) {
    const v = Math.round(i / (steps - 1) * 100) / 100;
    const count = Math.ceil(256 / steps);
    for (let j = 0; j < count; j++) {
      values.push(v);
    }
  }
  return values.slice(0, 256).join(" ");
}
function buildArtisticFilterMarkup(effectName, radius) {
  const normalizedRadius = clamp(radius, 0, 100) / 100;
  switch (effectName) {
    case "artisticFilmGrain":
    case "filmGrain": {
      const freq = 0.5 + normalizedRadius * 0.5;
      const opacity = 0.15 + normalizedRadius * 0.25;
      return `<feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="4" seed="1" stitchTiles="stitch" result="grain"/><feColorMatrix in="grain" type="saturate" values="0" result="grainGray"/><feBlend in="SourceGraphic" in2="grainGray" mode="overlay"/><feComponentTransfer><feFuncR type="linear" slope="${1 + opacity * 0.3}" intercept="${opacity * 0.02}"/><feFuncG type="linear" slope="${1 + opacity * 0.3}" intercept="${opacity * 0.02}"/><feFuncB type="linear" slope="${1 + opacity * 0.3}" intercept="${opacity * 0.02}"/></feComponentTransfer>`;
    }
    case "artisticCutout":
    case "cutout": {
      const steps = Math.max(2, Math.round(4 + normalizedRadius * 4));
      const tableValues = buildDiscreteTable(steps);
      return `<feComponentTransfer><feFuncR type="discrete" tableValues="${tableValues}"/><feFuncG type="discrete" tableValues="${tableValues}"/><feFuncB type="discrete" tableValues="${tableValues}"/></feComponentTransfer>`;
    }
    case "artisticCement":
    case "cement": {
      const freq = 1.5 + normalizedRadius * 2.5;
      const desat = Math.max(0, 0.4 - normalizedRadius * 0.3);
      return `<feColorMatrix type="saturate" values="${desat}" result="desat"/><feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="5" seed="2" stitchTiles="stitch" result="cementNoise"/><feColorMatrix in="cementNoise" type="saturate" values="0" result="cementGray"/><feBlend in="desat" in2="cementGray" mode="multiply"/><feComponentTransfer><feFuncR type="linear" slope="1.2" intercept="0"/><feFuncG type="linear" slope="1.2" intercept="0"/><feFuncB type="linear" slope="1.2" intercept="0"/></feComponentTransfer>`;
    }
    case "artisticTexturizer":
    case "texturizer": {
      const freq = 2 + normalizedRadius * 3;
      return `<feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="3" seed="3" stitchTiles="stitch" result="texNoise"/><feColorMatrix in="texNoise" type="saturate" values="0" result="texGray"/><feBlend in="SourceGraphic" in2="texGray" mode="overlay"/><feComponentTransfer><feFuncR type="linear" slope="1.1" intercept="0.02"/><feFuncG type="linear" slope="1.1" intercept="0.02"/><feFuncB type="linear" slope="1.1" intercept="0.02"/></feComponentTransfer>`;
    }
    case "artisticCrisscrossEtching":
    case "crisscrossEtching": {
      const freq = 0.08 + normalizedRadius * 0.12;
      return `<feColorMatrix type="saturate" values="0" result="gray"/><feTurbulence type="turbulence" baseFrequency="${freq} ${freq * 3}" numOctaves="1" seed="7" result="lines"/><feColorMatrix in="lines" type="saturate" values="0" result="linesGray"/><feBlend in="gray" in2="linesGray" mode="multiply"/><feComponentTransfer><feFuncR type="linear" slope="1.3" intercept="-0.05"/><feFuncG type="linear" slope="1.3" intercept="-0.05"/><feFuncB type="linear" slope="1.3" intercept="-0.05"/></feComponentTransfer>`;
    }
    case "artisticMosaic":
    case "artisticMosaicBubbles":
    case "artisticMosiaicBubbles":
    case "mosaicBubbles":
    case "mosaic": {
      const blurAmount = Math.max(2, Math.round(radius * 0.8));
      const freq = 0.02 + normalizedRadius * 0.03;
      return `<feGaussianBlur in="SourceGraphic" stdDeviation="${blurAmount}" result="blurred"/><feTurbulence type="turbulence" baseFrequency="${freq}" numOctaves="1" seed="4" result="cells"/><feDisplacementMap in="blurred" in2="cells" scale="${blurAmount * 0.5}" xChannelSelector="R" yChannelSelector="G" result="mosaic"/><feComponentTransfer in="mosaic"><feFuncR type="linear" slope="1.05" intercept="0"/><feFuncG type="linear" slope="1.05" intercept="0"/><feFuncB type="linear" slope="1.05" intercept="0"/></feComponentTransfer>`;
    }
    case "artisticGlowEdges":
    case "glowEdges":
    case "glow_edges": {
      const edgeBlur = Math.max(1, Math.round(normalizedRadius * 3));
      return `<feColorMatrix type="matrix" values="-1 0 0 0 1  0 -1 0 0 1  0 0 -1 0 1  0 0 0 1 0" result="inverted"/><feGaussianBlur in="inverted" stdDeviation="${edgeBlur}" result="blurredInv"/><feBlend in="SourceGraphic" in2="blurredInv" mode="screen"/><feComponentTransfer><feFuncR type="linear" slope="2" intercept="-0.3"/><feFuncG type="linear" slope="2" intercept="-0.3"/><feFuncB type="linear" slope="2" intercept="-0.3"/></feComponentTransfer>`;
    }
    case "artisticChalkSketch":
    case "chalkSketch":
    case "chalk": {
      const freq = 1 + normalizedRadius * 2;
      const desat = Math.max(0, 0.2 - normalizedRadius * 0.2);
      return `<feColorMatrix type="saturate" values="${desat}" result="gray"/><feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="4" seed="5" stitchTiles="stitch" result="chalkTex"/><feColorMatrix in="chalkTex" type="saturate" values="0" result="chalkGray"/><feBlend in="gray" in2="chalkGray" mode="overlay"/><feComponentTransfer><feFuncR type="linear" slope="1.5" intercept="0.05"/><feFuncG type="linear" slope="1.5" intercept="0.05"/><feFuncB type="linear" slope="1.5" intercept="0.05"/></feComponentTransfer>`;
    }
    case "artisticPencilSketch":
    case "pencilSketch": {
      const blurAmt = Math.max(3, Math.round(4 + normalizedRadius * 8));
      return `<feColorMatrix type="saturate" values="0" result="gray"/><feColorMatrix in="gray" type="matrix" values="-1 0 0 0 1  0 -1 0 0 1  0 0 -1 0 1  0 0 0 1 0" result="invGray"/><feGaussianBlur in="invGray" stdDeviation="${blurAmt}" result="blurInv"/><feBlend in="blurInv" in2="gray" mode="screen" result="sketch"/><feComponentTransfer in="sketch"><feFuncR type="linear" slope="1.6" intercept="-0.15"/><feFuncG type="linear" slope="1.6" intercept="-0.15"/><feFuncB type="linear" slope="1.6" intercept="-0.15"/></feComponentTransfer>`;
    }
    case "artisticPencilGrayscale":
    case "pencilGrayscale":
    case "grayPencil": {
      const sharpenBlur = Math.max(0.5, 1 + normalizedRadius * 2);
      return `<feColorMatrix type="saturate" values="0" result="gray"/><feGaussianBlur in="gray" stdDeviation="${sharpenBlur}" result="grayBlur"/><feComposite in="gray" in2="grayBlur" operator="arithmetic" k1="0" k2="1.5" k3="-0.5" k4="0"/>`;
    }
    default:
      return void 0;
  }
}
var normalizeRadius01 = (radius) => clamp(radius / 100, 0, 1);
function buildSimpleArtisticCss(effect, radius) {
  switch (effect) {
    case "blur":
    case "glassEffect":
      return `blur(${Math.min(radius, 20)}px)`;
    case "artisticBlur":
      return `blur(${Math.min(radius, 20)}px)`;
    case "artisticGaussianBlur":
      return `blur(${Math.min(Math.round(radius * 1.2), 24)}px)`;
    case "lineDrawing":
      return "grayscale(100%) contrast(150%)";
    case "artisticLineDrawing":
      return "grayscale(100%) contrast(150%)";
    case "paintStrokes":
    case "watercolorSponge":
      return `blur(${Math.min(radius, 8)}px) saturate(140%) brightness(105%)`;
    case "artisticPaintStrokes":
      return `blur(${Math.min(radius, 8)}px) saturate(140%) brightness(105%)`;
    case "artisticWatercolorSponge":
      return `blur(${Math.min(radius, 8)}px) saturate(150%) brightness(108%)`;
    case "artisticPaint":
    case "paint":
      return `blur(${Math.min(radius, 5)}px) saturate(160%) contrast(110%)`;
    case "artisticPaintBrush":
    case "paintBrush":
      return `blur(${Math.min(radius, 6)}px) saturate(130%)`;
    case "photocopy":
      return "grayscale(100%) contrast(200%) brightness(120%)";
    case "artisticPhotocopy":
      return "grayscale(100%) contrast(200%) brightness(120%)";
    case "pastelsSmooth":
    case "pastels":
      return `blur(${Math.min(radius, 6)}px) saturate(85%) brightness(105%)`;
    case "artisticPastelsSmooth":
    case "artisticPastels":
      return `blur(${Math.min(radius, 6)}px) saturate(85%) brightness(105%)`;
    case "artisticMarker":
    case "marker":
      return "contrast(130%) saturate(150%)";
    case "artisticPlasticWrap":
    case "plasticWrap":
      return "contrast(150%) brightness(115%) saturate(80%)";
    case "artisticLightScreen":
    case "lightScreen":
      return `brightness(${1.2 + normalizeRadius01(radius) * 0.3}) saturate(${Math.max(
        0.5,
        0.8 - normalizeRadius01(radius) * 0.3
      )})`;
    case "artisticGlowDiffused":
    case "glowDiffused":
      return `blur(${Math.min(radius, 6)}px) brightness(${1.15 + normalizeRadius01(radius) * 0.15})`;
    case "artisticSharpenEdges":
    case "sharpen":
      return "contrast(160%) brightness(105%)";
    case "glass":
    case "artisticGlass":
      return `blur(${Math.min(radius, 6)}px) brightness(110%)`;
    // Inspector-gallery entries with no DrawingML counterpart. Without these
    // they fell through to the generic default below, so picking Sepia or
    // Grayscale in the gallery previewed the effect but rendered a near no-op.
    case "sepia":
      return "sepia(100%)";
    case "grayscale":
      return "grayscale(100%)";
    default:
      return "contrast(105%) saturate(105%)";
  }
}
var ARTISTIC_PREVIEW_EFFECTS = /* @__PURE__ */ new Set([
  "artisticBlur",
  "artisticCement",
  "artisticChalkSketch",
  "artisticCrisscrossEtching",
  "artisticCutout",
  "artisticFilmGrain",
  "artisticGaussianBlur",
  "artisticGlass",
  "artisticGlowDiffused",
  "artisticGlowEdges",
  "artisticLightScreen",
  "artisticLineDrawing",
  "artisticMarker",
  "artisticMosaic",
  "artisticMosaicBubbles",
  "artisticMosiaicBubbles",
  "artisticPaint",
  "artisticPaintBrush",
  "artisticPaintStrokes",
  "artisticPastels",
  "artisticPastelsSmooth",
  "artisticPencilGrayscale",
  "artisticPencilSketch",
  "artisticPhotocopy",
  "artisticPlasticWrap",
  "artisticSharpenEdges",
  "artisticTexturizer",
  "artisticWatercolorSponge",
  "blur",
  "cement",
  "chalk",
  "chalkSketch",
  "crisscrossEtching",
  "cutout",
  "filmGrain",
  "glass",
  "glassEffect",
  "glowDiffused",
  "glowEdges",
  "glow_edges",
  "grayPencil",
  "grayscale",
  "lightScreen",
  "lineDrawing",
  "marker",
  "mosaic",
  "mosaicBubbles",
  "paint",
  "paintBrush",
  "paintStrokes",
  "pastels",
  "pastelsSmooth",
  "pencilGrayscale",
  "pencilSketch",
  "photocopy",
  "plasticWrap",
  "sepia",
  "sharpen",
  "texturizer",
  "watercolorSponge"
]);

// src/picture-artistic-preview.ts
var NS = "http://www.w3.org/2000/svg";
function artisticPictureNodes(doc, name, radius) {
  if (!ARTISTIC_PREVIEW_EFFECTS.has(name) || !Number.isFinite(radius) || radius < 0 || radius > 100)
    return void 0;
  const markup = buildArtisticFilterMarkup(name, radius);
  if (markup) {
    const holder = doc.createElementNS(NS, "svg");
    holder.innerHTML = markup;
    return Array.from(holder.children);
  }
  const css = buildSimpleArtisticCss(name, radius);
  if (!css) return void 0;
  const nodes = [];
  for (const match of css.matchAll(/([a-z-]+)\(([-\d.]+)(%|px|deg)?\)/g)) {
    const effect = match[1], value = Number(match[2]) / (match[3] === "%" ? 100 : 1);
    let node;
    if (effect === "blur") {
      node = doc.createElementNS(NS, "feGaussianBlur");
      node.setAttribute("stdDeviation", String(value));
    } else if (effect === "saturate" || effect === "grayscale") {
      node = doc.createElementNS(NS, "feColorMatrix");
      node.setAttribute("type", "saturate");
      node.setAttribute("values", String(effect === "grayscale" ? 1 - value : value));
    } else if (effect === "brightness" || effect === "contrast") {
      node = doc.createElementNS(NS, "feComponentTransfer");
      for (const ch of ["R", "G", "B"]) {
        const fn = doc.createElementNS(NS, `feFunc${ch}`);
        fn.setAttribute("type", "linear");
        fn.setAttribute("slope", String(value));
        fn.setAttribute("intercept", String(effect === "contrast" ? (1 - value) / 2 : 0));
        node.append(fn);
      }
    } else if (effect === "sepia") {
      node = doc.createElementNS(NS, "feColorMatrix");
      node.setAttribute("type", "matrix");
      node.setAttribute(
        "values",
        "0.393 0.769 0.189 0 0 0.349 0.686 0.168 0 0 0.272 0.534 0.131 0 0 0 0 0 1 0"
      );
    } else return void 0;
    nodes.push(node);
  }
  return nodes.length ? nodes : void 0;
}
var NS2 = "http://www.w3.org/2000/svg";
var thresholdTable = (n) => Array.from({ length: 256 }, (_, i) => i / 255 >= n ? "1" : "0").join(" ");
function standardPictureFilter(doc, effect, scheme = {}, prefix = "picture") {
  const nodes = [];
  const node = (name, attributes = {}) => {
    const item = doc.createElementNS(NS2, name);
    for (const [key, value2] of Object.entries(attributes)) item.setAttribute(key, String(value2));
    return item;
  };
  const transfer = (channels, attributes) => {
    const item = node("feComponentTransfer");
    for (const channel of channels) item.append(node(`feFunc${channel}`, attributes));
    nodes.push(item);
  };
  const value = effect.values ?? {};
  const colors = effect.colors?.map((color$1) => {
    const resolved = drawingml.resolveDrawingColor(color$1, {
      scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
    });
    const rgb = resolved ? color.hexToRgbChannels(resolved.hex) : void 0;
    return rgb && resolved ? { r: rgb.r / 255, g: rgb.g / 255, b: rgb.b / 255, a: resolved.alpha } : void 0;
  });
  switch (effect.name) {
    case "alphaInv":
      transfer(["A"], { type: "linear", slope: -1, intercept: 1 });
      {
        const c = colors?.[0] ?? { r: 0, g: 0, b: 0, a: 1 };
        nodes.push(
          node("feColorMatrix", {
            type: "matrix",
            values: `0 0 0 0 ${c.r} 0 0 0 0 ${c.g} 0 0 0 0 ${c.b} 0 0 0 ${c.a} 0`
          })
        );
      }
      break;
    case "alphaCeiling":
      transfer(["A"], { type: "discrete", tableValues: ["0", ...Array(255).fill("1")].join(" ") });
      break;
    case "alphaFloor":
      transfer(["A"], { type: "discrete", tableValues: [...Array(255).fill("0"), "1"].join(" ") });
      break;
    case "alphaRepl":
      transfer(["A"], { type: "linear", slope: 0, intercept: value.amount ?? 1 });
      break;
    case "alphaMod":
      transfer(["A"], { type: "gamma", amplitude: value.amount ?? 1, exponent: 2, offset: 0 });
      break;
    case "alphaBiLevel":
      transfer(["A"], {
        type: "discrete",
        tableValues: thresholdTable(value.threshold ?? 0)
      });
      break;
    case "biLevel":
      nodes.push(node("feColorMatrix", { type: "saturate", values: 0 }));
      transfer(["R", "G", "B"], {
        type: "discrete",
        tableValues: thresholdTable(value.threshold ?? 0)
      });
      break;
    case "blur":
      nodes.push(node("feGaussianBlur", { stdDeviation: (value.radiusEmu ?? 0) / 3 }));
      break;
    case "hsl":
    case "tint":
      if (value.hue !== void 0)
        nodes.push(node("feColorMatrix", { type: "hueRotate", values: value.hue }));
      if (value.saturation !== void 0)
        nodes.push(
          node("feColorMatrix", { type: "saturate", values: Math.max(0, 1 + value.saturation) })
        );
      if (value.luminance !== void 0 || value.amount !== void 0) {
        const x = drawingml.buildImageLuminanceTransfer((value.luminance ?? value.amount ?? 0) * 100);
        transfer(["R", "G", "B"], { type: "linear", slope: x.slope, intercept: x.intercept });
      }
      break;
    case "duotone": {
      const a = colors?.[0], b = colors?.[1];
      if (!a || !b) return { nodes: [], unapplied: "duotone:colour" };
      nodes.push(node("feColorMatrix", { type: "saturate", values: 0 }));
      const map = node("feComponentTransfer");
      for (const channel of ["R", "G", "B"]) {
        const key = channel.toLowerCase();
        map.append(
          node(`feFunc${channel}`, { type: "linear", slope: b[key] - a[key], intercept: a[key] })
        );
      }
      nodes.push(map);
      if (a.a !== 1 || b.a !== 1) return { nodes, unapplied: "duotone:colour-alpha" };
      break;
    }
    case "clrRepl": {
      const c = colors?.[0];
      if (!c) return { nodes: [], unapplied: "clrRepl:colour" };
      nodes.push(
        node("feColorMatrix", {
          type: "matrix",
          values: `0 0 0 0 ${c.r} 0 0 0 0 ${c.g} 0 0 0 0 ${c.b} 0 0 0 ${c.a} 0`
        })
      );
      break;
    }
    case "clrChange": {
      const a = colors?.[0], b = colors?.[1];
      if (!a || !b) return { nodes: [], unapplied: "clrChange:colour" };
      if (effect.useAlpha !== false && a.a !== 1)
        return { nodes: [], unapplied: "clrChange:source-alpha" };
      const opaque = node("feComponentTransfer", {
        in: "PICTURE_INPUT",
        result: `${prefix}-opaque`
      });
      opaque.append(node("feFuncA", { type: "linear", slope: 0, intercept: 1 }));
      nodes.push(opaque);
      const from = node("feFlood", {
        "flood-color": `rgb(${a.r * 255},${a.g * 255},${a.b * 255})`,
        result: `${prefix}-key`
      });
      nodes.push(from);
      nodes.push(
        node("feBlend", {
          in: `${prefix}-opaque`,
          in2: `${prefix}-key`,
          mode: "difference",
          result: `${prefix}-distance`
        })
      );
      nodes.push(
        node("feColorMatrix", {
          in: `${prefix}-distance`,
          type: "matrix",
          values: "0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 1 1 0 0"
        })
      );
      transfer(["A"], { type: "discrete", tableValues: ["1", ...Array(255).fill("0")].join(" ") });
      nodes[nodes.length - 1].setAttribute("result", `${prefix}-mask`);
      nodes.push(
        node("feColorMatrix", {
          in: "PICTURE_INPUT",
          type: "matrix",
          values: `0 0 0 0 ${b.r} 0 0 0 0 ${b.g} 0 0 0 0 ${b.b} 0 0 0 ${b.a} 0`,
          result: `${prefix}-replacement`
        })
      );
      nodes.push(
        node("feComposite", {
          in: `${prefix}-replacement`,
          in2: `${prefix}-mask`,
          operator: "in",
          result: `${prefix}-matched`
        })
      );
      nodes.push(
        node("feComposite", {
          in: "PICTURE_INPUT",
          in2: `${prefix}-mask`,
          operator: "out",
          result: `${prefix}-rest`
        })
      );
      nodes.push(
        node("feComposite", { in: `${prefix}-matched`, in2: `${prefix}-rest`, operator: "over" })
      );
      break;
    }
  }
  return { nodes };
}
var NS3 = "http://www.w3.org/2000/svg";
var serial = 0;
function pictureEffectFilter(doc, defs, effects, scheme = {}) {
  const filter = doc.createElementNS(NS3, "filter");
  filter.id = `office-picture-effects-${++serial}`;
  filter.setAttribute("color-interpolation-filters", "sRGB");
  const unapplied = [];
  const approximated = [];
  let previous = "SourceGraphic", step = 0;
  for (const effect of effects) {
    if (effect.kind === "unsupported") {
      unapplied.push(effect.name);
      continue;
    }
    if (effect.kind === "artistic") {
      if (effect.unhandled?.length) unapplied.push(...effect.unhandled);
      if (effect.baked) continue;
      const nodes = artisticPictureNodes(doc, effect.name, effect.radius);
      if (!nodes) {
        unapplied.push(effect.name);
        continue;
      }
      approximated.push(effect.name);
      const input = previous;
      const names = new Map(
        nodes.flatMap(
          (node) => node.hasAttribute("result") ? [[node.getAttribute("result"), `${filter.id}-art${step++}`]] : []
        )
      );
      for (const node of nodes) {
        for (const attribute of ["in", "in2"]) {
          const ref = node.getAttribute(attribute);
          if (ref === "SourceGraphic") node.setAttribute(attribute, input);
          else if (ref && names.has(ref)) node.setAttribute(attribute, names.get(ref));
        }
        const result = node.getAttribute("result");
        if (result && names.has(result)) node.setAttribute("result", names.get(result));
        else node.setAttribute("result", `${filter.id}-r${step++}`);
        if (!node.hasAttribute("in") && !["feTurbulence", "feFlood"].includes(node.localName))
          node.setAttribute("in", previous);
        previous = node.getAttribute("result");
        filter.append(node);
      }
      continue;
    }
    if (effect.kind === "standard") {
      const result = standardPictureFilter(doc, effect, scheme, `${filter.id}-${step++}`);
      if (result.unapplied) unapplied.push(result.unapplied);
      if (["hsl", "tint", "clrChange"].includes(effect.name)) approximated.push(effect.name);
      const input = previous;
      for (const item of result.nodes) {
        if (item.getAttribute("in") === "PICTURE_INPUT") item.setAttribute("in", input);
        else if (!item.hasAttribute("in") && item.localName !== "feFlood")
          item.setAttribute("in", previous);
        if (!item.hasAttribute("result")) item.setAttribute("result", `${filter.id}-r${step++}`);
        previous = item.getAttribute("result");
        filter.append(item);
      }
      continue;
    }
    if (effect.kind === "grayscale") {
      const node = doc.createElementNS(NS3, "feColorMatrix");
      node.setAttribute("type", "saturate");
      node.setAttribute("values", "0");
      node.setAttribute("in", previous);
      node.setAttribute("result", `${filter.id}-r${step++}`);
      previous = node.getAttribute("result");
      filter.append(node);
    } else {
      const transfer = doc.createElementNS(NS3, "feComponentTransfer");
      if (effect.kind === "alphaModFix") {
        const channel = doc.createElementNS(NS3, "feFuncA");
        channel.setAttribute("type", "linear");
        channel.setAttribute("slope", String(effect.amount));
        transfer.append(channel);
      } else {
        const { slope, intercept } = drawingml.pictureLuminanceTransfer(effect.brightness, effect.contrast);
        for (const name of ["R", "G", "B"]) {
          const channel = doc.createElementNS(NS3, `feFunc${name}`);
          channel.setAttribute("type", "linear");
          channel.setAttribute("slope", String(slope));
          channel.setAttribute("intercept", String(intercept));
          transfer.append(channel);
        }
      }
      transfer.setAttribute("in", previous);
      transfer.setAttribute("result", `${filter.id}-r${step++}`);
      previous = transfer.getAttribute("result");
      filter.append(transfer);
    }
  }
  if (!filter.childNodes.length) return { unapplied };
  defs.append(filter);
  return {
    filter: `url(#${filter.id})`,
    unapplied,
    ...approximated.length ? { approximated } : {}
  };
}

// src/picture-pixels.ts
var cache = /* @__PURE__ */ new Map();
var CACHE_MAX_ENTRIES = 64;
var CACHE_MAX_CHARS = 32 * 1024 * 1024;
function remember(key, value) {
  cache.delete(key);
  if (value.url.length > CACHE_MAX_CHARS) return;
  cache.set(key, value);
  let chars = 0;
  for (const entry of cache.values()) chars += entry.url.length;
  for (const [oldest, entry] of cache) {
    if (cache.size <= CACHE_MAX_ENTRIES && chars <= CACHE_MAX_CHARS) break;
    chars -= entry.url.length;
    cache.delete(oldest);
  }
}
var pending = /* @__PURE__ */ new Map();
var keyOf = (url, effects, scheme) => JSON.stringify([url, effects, scheme]);
var needsPicturePixels = (effects) => effects.some(
  (e) => e.kind === "standard" && (e.name === "hsl" || e.name === "tint" || e.name === "blur")
);
function cachedPicturePixels(url, effects, scheme = {}) {
  const value = cache.get(keyOf(url, effects, scheme));
  return value ? { ...value } : void 0;
}
function probePicturePixels(doc, url, effects, scheme = {}) {
  const key = keyOf(url, effects, scheme);
  const cached = cachedPicturePixels(url, effects, scheme);
  if (cached) return Promise.resolve(cached);
  const running = pending.get(key);
  if (running) return running;
  const load = (source) => new Promise((resolve, reject) => {
    const image = doc.createElement("img");
    image.onload = () => resolve(image);
    image.onerror = () => reject(new Error("Picture decode failed"));
    image.src = source;
  });
  const task = (async () => {
    const source = await load(url);
    const canvas = doc.createElement("canvas");
    canvas.width = source.naturalWidth;
    canvas.height = source.naturalHeight;
    if (!canvas.width || !canvas.height || canvas.width * canvas.height > 16777216)
      return void 0;
    const pixelStage = (effect) => effect.kind === "standard" && (effect.name === "hsl" || effect.name === "tint");
    const context = canvas.getContext("2d", { willReadFrequently: effects.some(pixelStage) });
    if (!context) return void 0;
    context.drawImage(source, 0, 0);
    let encoded;
    const dataUrl = () => encoded ??= canvas.toDataURL("image/png");
    let queue = [];
    const flush = async () => {
      if (!queue.length) return;
      const ns = "http://www.w3.org/2000/svg";
      const svg = doc.createElementNS(ns, "svg");
      svg.setAttribute("xmlns", ns);
      svg.setAttribute("width", String(canvas.width));
      svg.setAttribute("height", String(canvas.height));
      const defs = doc.createElementNS(ns, "defs");
      svg.append(defs);
      const result2 = pictureEffectFilter(doc, defs, queue, scheme);
      const image = doc.createElementNS(ns, "image");
      image.setAttribute("href", dataUrl());
      image.setAttribute("width", String(canvas.width));
      image.setAttribute("height", String(canvas.height));
      if (result2.filter) image.setAttribute("filter", result2.filter);
      svg.append(image);
      const flattened = await load(`data:image/svg+xml,${encodeURIComponent(svg.outerHTML)}`);
      context.clearRect(0, 0, canvas.width, canvas.height);
      context.drawImage(flattened, 0, 0);
      encoded = void 0;
      queue = [];
    };
    for (const effect of effects) {
      if (pixelStage(effect)) {
        await flush();
        const image = context.getImageData(0, 0, canvas.width, canvas.height);
        drawingml.applyPictureHslPixels(image.data, effect);
        context.putImageData(image, 0, 0);
        encoded = void 0;
      } else queue.push(effect);
    }
    await flush();
    const result = { url: dataUrl(), width: canvas.width, height: canvas.height };
    remember(key, result);
    return result;
  })().catch(() => void 0).finally(() => pending.delete(key));
  pending.set(key, task);
  return task;
}
var NS4 = "http://www.w3.org/2000/svg";
var serial2 = 0;
function picturePaint(doc, defs, fill, media, context = { width: 1, height: 1 }) {
  if (fill.unsupportedPicture?.length)
    return { paint: "#d1d5db", unapplied: fill.unsupportedPicture };
  const source = typeof media === "string" ? { url: media } : { ...media };
  const pattern = doc.createElementNS(NS4, "pattern");
  pattern.id = `office-picture-${++serial2}`;
  pattern.setAttribute("patternUnits", "userSpaceOnUse");
  const unapplied = [];
  const crop = { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...fill.crop };
  const spanX = 1 - crop.cropLeft - crop.cropRight, spanY = 1 - crop.cropTop - crop.cropBottom;
  const counter = fill.layout?.rotWithShape === false ? geometry.pictureFillCounterTransform(
    context.width,
    context.height,
    context.rotation,
    context.flipHorizontal,
    context.flipVertical
  ) : void 0;
  if (counter) pattern.setAttribute("patternTransform", counter);
  const originalEffects = fill.effects ?? [];
  const pixelCache = needsPicturePixels(originalEffects) ? cachedPicturePixels(source.url, originalEffects, context.scheme) : void 0;
  const images = [];
  const effects = pictureEffectFilter(doc, defs, originalEffects, context.scheme);
  let pixelReady = Boolean(pixelCache);
  if (pixelCache) {
    source.url = pixelCache.url;
    source.width = pixelCache.width;
    source.height = pixelCache.height;
    pattern.dataset.pixelEffectsReady = "true";
  } else if (needsPicturePixels(originalEffects))
    void probePicturePixels(doc, source.url, originalEffects, context.scheme).then((result) => {
      if (!result) return;
      source.url = result.url;
      pixelReady = true;
      for (const image of images) {
        image.setAttribute("href", result.url);
        image.removeAttribute("filter");
      }
      pattern.dataset.pixelEffectsReady = "true";
    });
  unapplied.push(...effects.unapplied);
  if (effects.approximated?.length)
    pattern.dataset.approximatedPictureEffects = effects.approximated.join(",");
  const appendImage = (parent, x, y, width, height) => {
    const image = doc.createElementNS(NS4, "image");
    for (const [key, value] of Object.entries({ x, y, width, height }))
      image.setAttribute(key, String(value));
    image.setAttribute("href", source.url);
    images.push(image);
    image.setAttribute("preserveAspectRatio", "none");
    if (effects.filter && !pixelReady) image.setAttribute("filter", effects.filter);
    parent.append(image);
  };
  if (spanX <= 0 || spanY <= 0) {
    unapplied.push("invalid-crop");
    pattern.dataset.unapplied = "invalid-crop";
  } else if (fill.layout?.tile) {
    pattern.setAttribute("patternContentUnits", "userSpaceOnUse");
    const paint = (size2) => {
      if (!size2) {
        unapplied.push("tile-image-size");
        pattern.dataset.unapplied = "tile-image-size";
        return;
      }
      const tile = fill.layout.tile;
      const cell = geometry.pictureTileGeometry(
        context,
        // Office scales the uncropped bitmap to set the tile period; srcRect
        // expands its image inside that fixed cell (native PowerPoint probe).
        size2,
        tile,
        fill.layout?.dpi
      );
      if (!cell) {
        unapplied.push("invalid-tile");
        pattern.dataset.unapplied = "invalid-tile";
        return;
      }
      pattern.replaceChildren();
      for (const [key, value] of Object.entries({
        x: cell.x,
        y: cell.y,
        width: cell.width * cell.columns,
        height: cell.height * cell.rows
      }))
        pattern.setAttribute(key, String(value));
      for (let row = 0; row < cell.rows; row++)
        for (let col = 0; col < cell.columns; col++) {
          const clip = doc.createElementNS(NS4, "clipPath");
          clip.id = `office-picture-clip-${++serial2}`;
          const rect2 = doc.createElementNS(NS4, "rect");
          rect2.setAttribute("width", String(cell.width));
          rect2.setAttribute("height", String(cell.height));
          clip.append(rect2);
          defs.append(clip);
          const group = doc.createElementNS(NS4, "g");
          group.setAttribute(
            "transform",
            `translate(${(col + col % 2) * cell.width} ${(row + row % 2) * cell.height}) scale(${col % 2 ? -1 : 1} ${row % 2 ? -1 : 1})`
          );
          group.setAttribute("clip-path", `url(#${clip.id})`);
          const image = geometry.imageRectFromCrop(
            { x: 0, y: 0, width: cell.width, height: cell.height },
            crop
          );
          appendImage(group, image.x, image.y, image.width, image.height);
          pattern.append(group);
        }
      pattern.dataset.ready = "true";
    };
    const size = source.width && source.height ? { width: source.width, height: source.height } : chunk23WEOWLT_cjs.getCachedNativeImageSize(source.url);
    if (size) paint(size);
    else void chunk23WEOWLT_cjs.probeNativeImageSize(source.url).then(paint);
  } else {
    pattern.setAttribute("width", String(context.width));
    pattern.setAttribute("height", String(context.height));
    pattern.setAttribute("patternContentUnits", "objectBoundingBox");
    const insets = fill.layout?.fillRect ?? { l: 0, t: 0, r: 0, b: 0 };
    const frame = {
      x: insets.l,
      y: insets.t,
      width: 1 - insets.l - insets.r,
      height: 1 - insets.t - insets.b
    };
    if (frame.width <= 0 || frame.height <= 0) {
      unapplied.push("invalid-fillRect");
      pattern.dataset.unapplied = "invalid-fillRect";
    } else {
      const rect2 = geometry.imageRectFromCrop(frame, crop);
      const clip = doc.createElementNS(NS4, "clipPath");
      clip.id = `office-picture-clip-${++serial2}`;
      clip.setAttribute("clipPathUnits", "userSpaceOnUse");
      const box = doc.createElementNS(NS4, "rect");
      for (const [key, value] of Object.entries(frame)) box.setAttribute(key, String(value));
      clip.append(box);
      defs.append(clip);
      const group = doc.createElementNS(NS4, "g");
      group.setAttribute("clip-path", `url(#${clip.id})`);
      appendImage(group, rect2.x, rect2.y, rect2.width, rect2.height);
      pattern.append(group);
    }
  }
  defs.append(pattern);
  return {
    paint: `url(#${pattern.id})`,
    unapplied,
    ...effects.approximated?.length ? { approximated: effects.approximated } : {}
  };
}

// src/picture-view.ts
function pictureSvg(doc, fill, url, width, height, context = {}) {
  const ns = "http://www.w3.org/2000/svg";
  const svg = doc.createElementNS(ns, "svg");
  svg.setAttribute("width", String(width));
  svg.setAttribute("height", String(height));
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svg.style.width = "100%";
  svg.style.height = "100%";
  const defs = doc.createElementNS(ns, "defs");
  svg.append(defs);
  const result = picturePaint(doc, defs, fill, url, { width, height, ...context });
  const rect2 = doc.createElementNS(ns, "rect");
  rect2.setAttribute("width", String(width));
  rect2.setAttribute("height", String(height));
  rect2.setAttribute("fill", result.paint);
  svg.append(rect2);
  if (result.unapplied.length) svg.dataset.unappliedPictureEffects = result.unapplied.join(",");
  if (result.approximated?.length)
    svg.dataset.approximatedPictureEffects = result.approximated.join(",");
  return svg;
}

// src/pptx/render/smartart-picture-image.ts
var needsSmartArtPictureRefresh = (shape) => Boolean(
  shape.fillImageUrl && (needsPicturePixels(shape.pictureFill?.effects ?? []) || shape.pictureFill?.layout?.tile && !(shape.fillImageWidth && shape.fillImageHeight))
);
var pendingImages = /* @__PURE__ */ new WeakMap();
var sourceKey = (shape) => JSON.stringify([
  shape.fillImageUrl,
  shape.pictureFill,
  shape.width,
  shape.height,
  shape.rotation,
  shape.flipHorizontal,
  shape.flipVertical,
  shape.shapeType,
  shape.shapeAdjustments
]);
function refreshSmartArtPictureImage(event, source) {
  const image = event.currentTarget;
  if (!image || image.localName !== "image" || !source || !needsSmartArtPictureRefresh(source))
    return;
  const key = sourceKey(source);
  const originalHref = image.getAttribute("href");
  const previous = pendingImages.get(image);
  if (previous?.key === key && previous.href === originalHref) return;
  const state = { key, href: originalHref };
  pendingImages.set(image, state);
  const pixels = needsPicturePixels(source.pictureFill?.effects ?? []);
  const ready = pixels ? probePicturePixels(
    image.ownerDocument,
    source.fillImageUrl,
    source.pictureFill.effects ?? []
  ) : chunk23WEOWLT_cjs.probeNativeImageSize(source.fillImageUrl);
  void ready.then((result) => {
    if (!result || !image.isConnected || image.getAttribute("href") !== originalHref || pendingImages.get(image) !== state || sourceKey(source) !== key)
      return;
    image.setAttribute("data-office-picture-paint-ready", "true");
    if (pixels) image.setAttribute("data-office-picture-pixels-ready", "true");
    const url = smartArtPictureImage(source);
    state.href = url ?? originalHref;
    if (url && image.getAttribute("href") !== url) image.setAttribute("href", url);
  });
}
function smartArtPictureImage(shape) {
  const url = shape.fillImageUrl;
  if (!url?.startsWith("data:") || !shape.pictureFill || typeof document === "undefined")
    return url;
  const size = cachedPicturePixels(url, shape.pictureFill.effects ?? []) ?? chunk23WEOWLT_cjs.getCachedNativeImageSize(url);
  const width = shape.fillImageWidth ?? size?.width;
  const height = shape.fillImageHeight ?? size?.height;
  if (shape.pictureFill.layout?.tile && !(width && height)) return url;
  const svg = pictureSvg(
    document,
    shape.pictureFill,
    {
      url,
      ...width ? { width } : {},
      ...height ? { height } : {}
    },
    shape.width,
    shape.height,
    {
      rotation: shape.rotation,
      flipHorizontal: shape.flipHorizontal,
      flipVertical: shape.flipVertical
    }
  );
  svg.setAttribute("xmlns", "http://www.w3.org/2000/svg");
  const geometry = chunk23WEOWLT_cjs.getPresetShapeVectorGeometry(
    shape.shapeType,
    shape.width,
    shape.height,
    shape.shapeAdjustments
  );
  const rectangle = svg.lastElementChild;
  if (geometry && rectangle) {
    const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
    path.setAttribute("d", geometry.d);
    path.setAttribute("fill", rectangle.getAttribute("fill") ?? "none");
    rectangle.replaceWith(path);
  }
  return `data:image/svg+xml,${encodeURIComponent(svg.outerHTML)}`;
}
function computeDrawingViewBox(shapes) {
  return diagram.computeDiagramDrawingBounds(
    shapes.map((shape) => ({
      frame: shape,
      textFrame: {
        x: shape.textFrameX ?? shape.x,
        y: shape.textFrameY ?? shape.y,
        width: shape.textFrameWidth ?? shape.width,
        height: shape.textFrameHeight ?? shape.height
      }
    }))
  );
}

// src/pptx/render/smartart-drawing-gradient.ts
function resolveDrawingShapeGradient(shape, id) {
  const stops = shape.fillGradientStops;
  if (!stops || stops.length === 0) {
    return void 0;
  }
  const mapped = stops.map((stop) => ({
    offset: `${Math.max(0, Math.min(100, stop.position))}%`,
    color: stop.color,
    ...stop.opacity !== void 0 ? { opacity: stop.opacity } : {}
  }));
  if (shape.fillGradientType === "radial") {
    return { id, kind: "radial", cx: "50%", cy: "50%", r: "50%", stops: mapped };
  }
  const radians = (shape.fillGradientAngle ?? 0) * Math.PI / 180;
  const dx = Math.cos(radians) / 2;
  const dy = Math.sin(radians) / 2;
  return {
    id,
    kind: "linear",
    x1: `${(0.5 - dx) * 100}%`,
    y1: `${(0.5 - dy) * 100}%`,
    x2: `${(0.5 + dx) * 100}%`,
    y2: `${(0.5 + dy) * 100}%`,
    stops: mapped
  };
}

// src/pptx/render/smartart-drawing.ts
var PALETTES = {
  colorful1: ["#3b82f6", "#22c55e", "#f97316", "#eab308", "#a855f7", "#ec4899"],
  colorful2: ["#6366f1", "#14b8a6", "#f59e0b", "#ef4444", "#8b5cf6", "#06b6d4"],
  colorful3: ["#0ea5e9", "#84cc16", "#f43e5e", "#a855f7", "#f97316", "#10b981"],
  monochromatic1: ["#3b82f6", "#60a5fa", "#93c5fd", "#bfdbfe", "#2563eb", "#1d4ed8"],
  monochromatic2: ["#6366f1", "#818cf8", "#a5b4fc", "#c7d2fe", "#4f46e5", "#4338ca"]
};
var DEFAULT_PALETTE = PALETTES.colorful1;
function paletteColour(index, palette) {
  return palette[index % palette.length];
}
function resolvePalette(data) {
  if (!data) {
    return DEFAULT_PALETTE;
  }
  const ctFills = data.colorTransform?.fillColors;
  if (ctFills && ctFills.length > 0) {
    return ctFills;
  }
  return PALETTES[data.colorScheme ?? "colorful1"] ?? DEFAULT_PALETTE;
}
function buildChromeStyle(chrome) {
  const s = {
    width: "100%",
    height: "100%",
    "box-sizing": "border-box",
    overflow: "hidden"
  };
  if (!chrome) {
    return s;
  }
  if (chrome.backgroundColor) {
    s["background-color"] = chrome.backgroundColor;
  }
  if (chrome.outlineColor) {
    s["border"] = `${chrome.outlineWidth ?? 1}px solid ${chrome.outlineColor}`;
  }
  return s;
}
var TEXT_WIDTH_FRACTION = 0.82;
var CJK_SMARTART_TEXT_RE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
var CJK_SMARTART_LINE_HEIGHT_RATIO = 1.33;
var DEFAULT_SMARTART_LINE_HEIGHT_RATIO = 1.2;
function drawingTextBaseLineHeightRatio(text) {
  return CJK_SMARTART_TEXT_RE.test(text ?? "") ? CJK_SMARTART_LINE_HEIGHT_RATIO : DEFAULT_SMARTART_LINE_HEIGHT_RATIO;
}
function resolveShapeKind(shape, hasImage) {
  if (hasImage) {
    return "image";
  }
  const normalized = (shape.shapeType ?? "").trim().toLowerCase();
  if (normalized === "ellipse" || normalized === "oval") {
    return "ellipse";
  }
  const identityPresets = /* @__PURE__ */ new Set(["rect", "flowchartprocess", "roundrect"]);
  return identityPresets.has(normalized) || normalized.length === 0 ? "rect" : "path";
}
function drawingShapeTransform(shape, cx, cy) {
  const transforms = [];
  if (shape.rotation) {
    transforms.push(`rotate(${shape.rotation} ${cx} ${cy})`);
  }
  if (shape.flipHorizontal || shape.flipVertical) {
    transforms.push(
      `translate(${cx} ${cy}) scale(${shape.flipHorizontal ? -1 : 1} ${shape.flipVertical ? -1 : 1}) translate(${-cx} ${-cy})`
    );
  }
  return transforms.length > 0 ? transforms.join(" ") : void 0;
}
function projectDrawingShapes(elementId, shapes, viewBox, palette, style) {
  const { minX, minY } = viewBox;
  const sw = pptx.styleStroke(style);
  return shapes.map((shape, i) => {
    const gradient = shape.fillNone ? void 0 : resolveDrawingShapeGradient(shape, chunk23WEOWLT_cjs.svgIdToken(`${elementId}-dspgrad-${shape.id}-${i}`));
    const fill = shape.fillNone ? "none" : gradient ? `url(#${gradient.id})` : shape.fillPatternForegroundColor ?? shape.fillColor ?? paletteColour(i, palette);
    const fillOpacity = gradient ? void 0 : diagram.drawingShapeFillOpacity(shape);
    const relX = shape.x - minX;
    const relY = shape.y - minY;
    const kind = resolveShapeKind(shape, Boolean(shape.fillImageUrl));
    const rx = pptx.getShapeType(shape.shapeType) === "roundRect" ? Math.min(shape.width, shape.height) * 0.1 : 0;
    const cx = relX + shape.width / 2;
    const cy = relY + shape.height / 2;
    const stroke = shape.strokeColor ?? (sw > 0 ? "rgba(255,255,255,0.3)" : "none");
    const transform = drawingShapeTransform(shape, cx, cy);
    const presetGeometry = kind === "path" ? chunk23WEOWLT_cjs.getPresetShapeVectorGeometry(
      shape.shapeType,
      shape.width,
      shape.height,
      shape.shapeAdjustments
    ) : void 0;
    const fontSize = shape.fontSize ?? Math.max(8, Math.min(14, shape.height * 0.2));
    const frame = diagram.drawingShapeTextFrame(shape);
    const textCenterX = frame.x - minX + frame.width / 2;
    const textCenterY = frame.y - minY + frame.height / 2;
    const textWrapWidth = frame.authored ? frame.width : shape.width * TEXT_WIDTH_FRACTION;
    const authoredLineHeightRatio = shape.lineHeightRatio ?? 1;
    const lineHeightRatio = drawingTextBaseLineHeightRatio(shape.text) * authoredLineHeightRatio + (shape.lineSpacingAfterRatio ?? 0);
    const lineHeight = shape.lineHeight !== void 0 || shape.lineSpacingAfter !== void 0 ? (shape.lineHeight ?? fontSize * drawingTextBaseLineHeightRatio(shape.text) * authoredLineHeightRatio) + (shape.lineSpacingAfter ?? 0) : void 0;
    return {
      key: `${elementId}-dsp-${shape.id}-${i}`,
      kind,
      ...presetGeometry ? {
        pathData: presetGeometry.d,
        pathTransform: [transform, `translate(${relX} ${relY})`].filter(Boolean).join(" ")
      } : {},
      ...gradient ? { gradient } : {},
      ...fillOpacity !== void 0 ? { fillOpacity } : {},
      x: relX,
      y: relY,
      width: shape.width,
      height: shape.height,
      rx,
      cx,
      cy,
      fill,
      ...fillOpacity !== void 0 ? { fillOpacity } : {},
      stroke,
      strokeWidth: shape.strokeWidth ?? sw,
      transform,
      imageUrl: smartArtPictureImage(shape),
      ...needsSmartArtPictureRefresh(shape) ? { pictureSource: shape } : {},
      textLines: shape.text ? centeredSvgTextLines(shape.text, fontSize, {
        maxWidth: textWrapWidth,
        centerY: textCenterY,
        lineHeight,
        lineHeightRatio
      }) : [],
      textX: textCenterX,
      textY: textCenterY,
      textWidth: frame.width,
      textHeight: frame.height,
      fontColor: shape.fontColor ?? diagram.drawingShapeLabelColor(shape, shapes, i, fill),
      fontSize,
      fontFamily: shape.fontFamily ? pptx.getSubstituteFontFamily(shape.fontFamily) : void 0,
      fontWeight: shape.fontWeight,
      fontStyle: shape.fontStyle
    };
  });
}
function styleShadowFilter(style) {
  return pptx.styleShadow(style);
}

// src/pptx/render/smartart-layout-families.ts
function computeListLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const pad = 8;
  const gap = 4;
  const usableH = h - pad * 2;
  const itemH = nodes.length > 0 ? (usableH - gap * (nodes.length - 1)) / nodes.length : usableH;
  const itemW = w - pad * 2;
  const rx = Math.min(6, itemH * 0.15);
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = nodes.map((node, i) => {
    const y = pad + i * (itemH + gap);
    const fontSize = pptx.fitFontSize(node.text, itemW * 0.9, itemH, 12);
    const result = {
      kind: "rect",
      key: `${elementId}-list-${node.id}-${i}`,
      x: pad,
      y,
      width: itemW,
      height: itemH,
      rx,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 40),
      fontSize,
      textX: pad + itemW / 2,
      textY: y + itemH / 2,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "list"
  };
}
function computeProcessLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const pad = 8;
  const gap = 4;
  const chevronDepth = Math.min(16, w * 0.04);
  const usableW = w - pad * 2;
  const itemW = nodes.length > 0 ? (usableW - gap * (nodes.length - 1)) / nodes.length : usableW;
  const itemH = Math.min(h - pad * 2, h * 0.6);
  const yMid = h / 2;
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = nodes.map((node, i) => {
    const x = pad + i * (itemW + gap);
    const halfH = itemH / 2;
    const isFirst = i === 0;
    const isLast = i === nodes.length - 1;
    let points;
    if (isFirst) {
      points = [
        `${x},${yMid - halfH}`,
        `${x + itemW - chevronDepth},${yMid - halfH}`,
        `${x + itemW},${yMid}`,
        `${x + itemW - chevronDepth},${yMid + halfH}`,
        `${x},${yMid + halfH}`
      ].join(" ");
    } else if (isLast) {
      points = [
        `${x},${yMid - halfH}`,
        `${x + itemW},${yMid - halfH}`,
        `${x + itemW},${yMid + halfH}`,
        `${x},${yMid + halfH}`,
        `${x + chevronDepth},${yMid}`
      ].join(" ");
    } else {
      points = [
        `${x},${yMid - halfH}`,
        `${x + itemW - chevronDepth},${yMid - halfH}`,
        `${x + itemW},${yMid}`,
        `${x + itemW - chevronDepth},${yMid + halfH}`,
        `${x},${yMid + halfH}`,
        `${x + chevronDepth},${yMid}`
      ].join(" ");
    }
    const fontSize = pptx.fitFontSize(node.text, itemW * 0.7, itemH, 12);
    const result = {
      kind: "polygon",
      key: `${elementId}-process-${node.id}-${i}`,
      points,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 25),
      fontSize,
      textX: x + itemW / 2,
      textY: yMid,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "process"
  };
}
function computeCycleLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const size = Math.min(w, h);
  const cx = w / 2;
  const cy = h / 2;
  const radius = size * 0.35;
  const nodeR = Math.max(size * 0.06, Math.min(size * 0.12, 200 / Math.max(1, nodes.length)));
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const connectors = nodes.map((_node, i) => {
    const angle = i / nodes.length * Math.PI * 2 - Math.PI / 2;
    const nx = cx + radius * Math.cos(angle);
    const ny = cy + radius * Math.sin(angle);
    const nextI = (i + 1) % nodes.length;
    const nextAngle = nextI / nodes.length * Math.PI * 2 - Math.PI / 2;
    const nextX = cx + radius * Math.cos(nextAngle);
    const nextY = cy + radius * Math.sin(nextAngle);
    const midAngle = (angle + nextAngle) / 2;
    const adjustedMidAngle = i === nodes.length - 1 ? (angle + nextAngle + Math.PI * 2) / 2 : midAngle;
    const arcBulge = radius * 0.15;
    const controlX = cx + (radius + arcBulge) * Math.cos(adjustedMidAngle);
    const controlY = cy + (radius + arcBulge) * Math.sin(adjustedMidAngle);
    return {
      key: `${elementId}-cycle-conn-${i}`,
      d: `M${nx},${ny} Q${controlX},${controlY} ${nextX},${nextY}`
    };
  });
  const renderedNodes = nodes.map((node, i) => {
    const angle = i / nodes.length * Math.PI * 2 - Math.PI / 2;
    const nx = cx + radius * Math.cos(angle);
    const ny = cy + radius * Math.sin(angle);
    const fontSize = pptx.fitFontSize(node.text, nodeR * 1.4, nodeR * 2, 11);
    return {
      kind: "circle",
      key: `${elementId}-cycle-${node.id}-${i}`,
      cx: nx,
      cy: ny,
      r: nodeR,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 20),
      fontSize,
      ...pptx.nodeTextStyle(node)
    };
  });
  return {
    nodes: renderedNodes,
    connectors,
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "cycle"
  };
}
function computeHierarchyLayout(nodes, box, palette, style, elementId) {
  const roots = pptx.buildTree(nodes);
  if (roots.length === 0) {
    return computeListLayout(nodes, box, palette, style, elementId);
  }
  const { width: svgW, height: svgH } = box;
  const totalLeaves = roots.reduce((s, r) => s + pptx.treeWidth(r), 0);
  const depth = Math.max(...roots.map(pptx.treeDepth));
  const cellW = svgW / Math.max(1, totalLeaves);
  const cellH = svgH / Math.max(1, depth);
  const boxW = Math.min(cellW * 0.8, 140);
  const boxH = Math.min(cellH * 0.4, 36);
  const rx = Math.min(6, boxH * 0.15);
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = [];
  const connectors = [];
  let colourIdx = 0;
  function renderTreeNode(t, xOffset, level) {
    const w = pptx.treeWidth(t);
    const nodeCx = (xOffset + w / 2) * cellW;
    const nodeCy = level * cellH + cellH / 2;
    const ci = colourIdx++;
    const fontSize = pptx.fitFontSize(t.node.text, boxW * 0.9, boxH, 11);
    let childOffset = xOffset;
    for (const child of t.children) {
      const childW = pptx.treeWidth(child);
      const childCx = (childOffset + childW / 2) * cellW;
      const childCy = (level + 1) * cellH + cellH / 2;
      const midY = nodeCy + boxH / 2 + (childCy - boxH / 2 - (nodeCy + boxH / 2)) / 2;
      connectors.push({
        key: `${elementId}-hier-conn-${t.node.id}-${child.node.id}`,
        d: `M${nodeCx},${nodeCy + boxH / 2} L${nodeCx},${midY} L${childCx},${midY} L${childCx},${childCy - boxH / 2}`
      });
      childOffset += childW;
    }
    const nodeEntry = {
      kind: "rect",
      key: `${elementId}-hier-${t.node.id}-${ci}`,
      x: nodeCx - boxW / 2,
      y: nodeCy - boxH / 2,
      width: boxW,
      height: boxH,
      rx,
      fill: pptx.nodeFill(t.node, ci, palette),
      stroke: pptx.nodeStroke(t.node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(ci, nodes.length, style),
      text: pptx.truncate(t.node.text, 40),
      fontSize,
      textX: nodeCx,
      textY: nodeCy,
      ...pptx.nodeTextStyle(t.node)
    };
    renderedNodes.push(nodeEntry);
    let co = xOffset;
    for (const child of t.children) {
      renderTreeNode(child, co, level + 1);
      co += pptx.treeWidth(child);
    }
  }
  let offset = 0;
  for (const root of roots) {
    renderTreeNode(root, offset, 0);
    offset += pptx.treeWidth(root);
  }
  return {
    nodes: renderedNodes,
    connectors,
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${svgW} ${svgH}`,
    family: "hierarchy"
  };
}
function computeMatrixLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const cols = Math.max(1, Math.ceil(Math.sqrt(nodes.length)));
  const rows = Math.max(1, Math.ceil(nodes.length / cols));
  const pad = 8;
  const gap = 6;
  const usableW = w - pad * 2;
  const usableH = h - pad * 2;
  const cellW = (usableW - gap * (cols - 1)) / cols;
  const cellH = (usableH - gap * (rows - 1)) / rows;
  const rx = Math.min(6, Math.min(cellW, cellH) * 0.1);
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = nodes.map((node, i) => {
    const col = i % cols;
    const row = Math.floor(i / cols);
    const x = pad + col * (cellW + gap);
    const y = pad + row * (cellH + gap);
    const fontSize = pptx.fitFontSize(node.text, cellW * 0.85, cellH, 12);
    const result = {
      kind: "rect",
      key: `${elementId}-matrix-${node.id}-${i}`,
      x,
      y,
      width: cellW,
      height: cellH,
      rx,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 30),
      fontSize,
      textX: x + cellW / 2,
      textY: y + cellH / 2,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "matrix"
  };
}

// src/pptx/render/smartart-layout-families-extra.ts
function computeRadialLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const cx = w / 2;
  const cy = h / 2;
  const size = Math.min(w, h);
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  if (nodes.length === 0) {
    return {
      nodes: [],
      connectors: [],
      shadowFilter: void 0,
      viewBox: `0 0 ${w} ${h}`,
      family: "radial"
    };
  }
  const [centre, ...satellites] = nodes;
  const centreR = size * 0.14;
  const orbitR = size * 0.35;
  const satR = Math.max(size * 0.06, Math.min(size * 0.1, 180 / Math.max(1, satellites.length)));
  const renderedNodes = [];
  const connectors = [];
  const centreFontSize = pptx.fitFontSize(centre.text, centreR * 1.6, centreR * 2, 12);
  renderedNodes.push({
    kind: "circle",
    key: `${elementId}-radial-centre-0`,
    cx,
    cy,
    r: centreR,
    fill: pptx.nodeFill(centre, 0, palette),
    stroke: pptx.nodeStroke(centre, stroke),
    strokeWidth: sw,
    opacity: pptx.nodeOpacity(0, nodes.length, style),
    text: pptx.truncate(centre.text, 20),
    fontSize: centreFontSize,
    ...pptx.nodeTextStyle(centre)
  });
  satellites.forEach((node, si) => {
    const i = si + 1;
    const angle = si / Math.max(1, satellites.length) * Math.PI * 2 - Math.PI / 2;
    const nx = cx + orbitR * Math.cos(angle);
    const ny = cy + orbitR * Math.sin(angle);
    const fontSize = pptx.fitFontSize(node.text, satR * 1.4, satR * 2, 10);
    const edgeAngleX = cx + centreR * Math.cos(angle);
    const edgeAngleY = cy + centreR * Math.sin(angle);
    connectors.push({
      key: `${elementId}-radial-conn-${i}`,
      d: `M${edgeAngleX},${edgeAngleY} L${nx},${ny}`
    });
    renderedNodes.push({
      kind: "circle",
      key: `${elementId}-radial-${node.id}-${i}`,
      cx: nx,
      cy: ny,
      r: satR,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 20),
      fontSize,
      ...pptx.nodeTextStyle(node)
    });
  });
  return {
    nodes: renderedNodes,
    connectors,
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "radial"
  };
}
function computePyramidLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const pad = 8;
  const gap = 3;
  const usableH = h - pad * 2;
  const bandH = nodes.length > 0 ? (usableH - gap * (nodes.length - 1)) / nodes.length : usableH;
  const maxW = w - pad * 2;
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = nodes.map((node, i) => {
    const topWidthFrac = 0.3 + i / Math.max(nodes.length - 1, 1) * 0.7;
    const bottomWidthFrac = i < nodes.length - 1 ? 0.3 + (i + 1) / Math.max(nodes.length - 1, 1) * 0.7 : 1;
    const topW = maxW * topWidthFrac;
    const bottomW = maxW * bottomWidthFrac;
    const y = pad + i * (bandH + gap);
    const topLeft = (w - topW) / 2;
    const topRight = topLeft + topW;
    const bottomLeft = (w - bottomW) / 2;
    const bottomRight = bottomLeft + bottomW;
    const points = [
      `${topLeft},${y}`,
      `${topRight},${y}`,
      `${bottomRight},${y + bandH}`,
      `${bottomLeft},${y + bandH}`
    ].join(" ");
    const fontSize = pptx.fitFontSize(node.text, topW * 0.85, bandH, 12);
    const result = {
      kind: "polygon",
      key: `${elementId}-pyramid-${node.id}-${i}`,
      points,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 30),
      fontSize,
      textX: w / 2,
      textY: y + bandH / 2,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "pyramid"
  };
}
function computeVennLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const shadow = pptx.styleShadow(style);
  if (nodes.length <= 4) {
    const cx = w / 2;
    const cy2 = h / 2;
    const r2 = Math.min(w, h) * 0.28;
    const spread = r2 * 0.55;
    const renderedNodes2 = nodes.map((node, i) => {
      const angle = i / Math.max(1, nodes.length) * Math.PI * 2 - Math.PI / 2;
      const nx = cx + spread * Math.cos(angle);
      const ny = cy2 + spread * Math.sin(angle);
      const fontSize = pptx.fitFontSize(node.text, r2 * 1.2, r2 * 2, 11);
      const result = {
        kind: "circle",
        key: `${elementId}-venn-${node.id}-${i}`,
        cx: nx,
        cy: ny,
        r: r2,
        fill: pptx.nodeFill(node, i, palette),
        stroke: "none",
        strokeWidth: 0,
        opacity: 0.35,
        text: pptx.truncate(node.text, 20),
        fontSize,
        ...pptx.nodeTextStyle(node)
      };
      return result;
    });
    return {
      nodes: renderedNodes2,
      connectors: [],
      shadowFilter: shadow,
      viewBox: `0 0 ${w} ${h}`,
      family: "venn"
    };
  }
  const r = Math.min(h * 0.38, w / (nodes.length * 0.9));
  const overlap = r * 0.5;
  const totalW = nodes.length * (r * 2 - overlap) + overlap;
  const offsetX = (w - totalW) / 2 + r;
  const cy = h / 2;
  const renderedNodes = nodes.map((node, i) => {
    const nx = offsetX + i * (r * 2 - overlap);
    const fontSize = pptx.fitFontSize(node.text, r * 1.2, r * 2, 10);
    const result = {
      kind: "circle",
      key: `${elementId}-venn-${node.id}-${i}`,
      cx: nx,
      cy,
      r,
      fill: pptx.nodeFill(node, i, palette),
      stroke: "none",
      strokeWidth: 0,
      opacity: 0.35,
      text: pptx.truncate(node.text, 20),
      fontSize,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: shadow,
    viewBox: `0 0 ${w} ${h}`,
    family: "venn"
  };
}
function computeFunnelLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const pad = 8;
  const usableW = w - pad * 2;
  const stageH = nodes.length > 0 ? (h - pad * 2) / nodes.length : h - pad * 2;
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = nodes.map((node, i) => {
    const topWidth = usableW * (1 - i / Math.max(1, nodes.length));
    const bottomWidth = usableW * (1 - (i + 1) / Math.max(1, nodes.length));
    const y = pad + i * stageH;
    const topLeft = (w - topWidth) / 2;
    const topRight = topLeft + topWidth;
    const bottomLeft = (w - bottomWidth) / 2;
    const bottomRight = bottomLeft + bottomWidth;
    const points = [
      `${topLeft},${y}`,
      `${topRight},${y}`,
      `${bottomRight},${y + stageH}`,
      `${bottomLeft},${y + stageH}`
    ].join(" ");
    const fontSize = pptx.fitFontSize(node.text, topWidth * 0.85, stageH, 11);
    const result = {
      kind: "polygon",
      key: `${elementId}-funnel-${node.id}-${i}`,
      points,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 30),
      fontSize,
      textX: w / 2,
      textY: y + stageH / 2,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "funnel"
  };
}
function computeTargetLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const cx = w * 0.4;
  const cy = h / 2;
  const maxR = Math.min(cx - 8, cy - 8);
  const shadow = pptx.styleShadow(style);
  const fontSize = Math.max(7, Math.min(10, maxR / Math.max(1, nodes.length + 1)));
  const labelX = cx + maxR + 8;
  const connectors = [];
  const renderedNodes = nodes.map((node, i) => {
    const r = Math.max(maxR * ((nodes.length - i) / Math.max(1, nodes.length)), 4);
    const fill = pptx.nodeFill(node, i, palette);
    const labelY = 8 + i * (fontSize + 6);
    connectors.push({
      key: `${elementId}-target-lead-${i}`,
      d: `M${cx + r},${cy} L${labelX - 2},${labelY}`,
      stroke: fill,
      strokeWidth: 1,
      opacity: 0.6
    });
    const result = {
      kind: "circle",
      key: `${elementId}-target-${node.id}-${i}`,
      cx,
      cy,
      r,
      fill,
      stroke: "none",
      strokeWidth: 0,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 30),
      fontSize,
      textX: labelX,
      textY: labelY + fontSize / 2,
      textAnchor: "start",
      fontColor: fill,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors,
    shadowFilter: shadow,
    viewBox: `0 0 ${w} ${h}`,
    family: "target"
  };
}

// src/pptx/render/smartart-layout-families-flow.ts
var GEAR_TEETH = 8;
var MAX_GEARS = 3;
function computeGearLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const gearNodes = nodes.slice(0, MAX_GEARS);
  const extraNodes = nodes.slice(MAX_GEARS);
  const gearCount = gearNodes.length;
  const gearAreaW = extraNodes.length > 0 ? w * 0.7 : w;
  const spacing = gearAreaW / (gearCount + 1);
  const gearR = Math.min(spacing * 0.4, h * 0.35);
  const innerR = gearR * 0.7;
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const renderedNodes = gearNodes.map((node, i) => {
    const gx = spacing * (i + 1);
    const gy = h / 2 + (i % 2 === 0 ? 0 : gearR * 0.35);
    const result = {
      kind: "polygon",
      key: `${elementId}-gear-${node.id}-${i}`,
      points: pptx.gearPoints(gx, gy, gearR, innerR, GEAR_TEETH),
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 20),
      fontSize: pptx.fitFontSize(node.text, innerR * 1.2, innerR * 2, 11),
      textX: gx,
      textY: gy,
      fontWeight: 700,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  for (const [ei, node] of extraNodes.entries()) {
    const i = gearCount + ei;
    const lx = gearAreaW + 10;
    const ly = 14 + ei * 18;
    const fill = pptx.nodeFill(node, i, palette);
    const legend = {
      kind: "circle",
      key: `${elementId}-gear-extra-${node.id}-${i}`,
      cx: lx,
      cy: ly,
      r: 3,
      fill,
      stroke: "none",
      strokeWidth: 0,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 30),
      fontSize: 10,
      textX: lx + 8,
      textY: ly,
      textAnchor: "start",
      fontColor: fill,
      ...pptx.nodeTextStyle(node)
    };
    renderedNodes.push(legend);
  }
  return {
    nodes: renderedNodes,
    connectors: [],
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "gear"
  };
}
function computeTimelineLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const padX = 24;
  const lineY = h / 2;
  const lineStartX = padX;
  const lineEndX = w - padX;
  const lineLen = lineEndX - lineStartX;
  const count = Math.max(1, nodes.length);
  const dotR = Math.max(4, Math.min(8, lineLen / (count * 4)));
  const labelOffset = Math.min(h * 0.28, 40);
  const connectors = [
    {
      key: `${elementId}-timeline-axis`,
      // Axis plus an open arrowhead at the right end.
      d: `M${lineStartX},${lineY} L${lineEndX},${lineY} M${lineEndX - 6},${lineY - 4} L${lineEndX},${lineY} L${lineEndX - 6},${lineY + 4}`,
      stroke: "#94a3b8",
      strokeWidth: 2,
      opacity: 1
    }
  ];
  const renderedNodes = nodes.map((node, i) => {
    const x = nodes.length === 1 ? (lineStartX + lineEndX) / 2 : lineStartX + i / (nodes.length - 1) * lineLen;
    const above = i % 2 === 0;
    const textY = above ? lineY - labelOffset : lineY + labelOffset;
    const stemEndY = above ? lineY - dotR - 2 : lineY + dotR + 2;
    const fontSize = pptx.fitFontSize(node.text, lineLen / count * 0.9, labelOffset, 10);
    const fill = pptx.nodeFill(node, i, palette);
    connectors.push({
      key: `${elementId}-timeline-stem-${i}`,
      d: `M${x},${stemEndY} L${x},${textY + (above ? fontSize : -fontSize)}`,
      stroke: fill,
      strokeWidth: 1,
      opacity: 0.5
    });
    const result = {
      kind: "circle",
      key: `${elementId}-timeline-${node.id}-${i}`,
      cx: x,
      cy: lineY,
      r: dotR,
      fill,
      stroke: "none",
      strokeWidth: 0,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 20),
      fontSize,
      textX: x,
      textY,
      textAnchor: "middle",
      textBaseline: above ? "bottom" : "top",
      fontColor: fill,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors,
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "timeline"
  };
}
var SNAKE_COLS = 4;
var SNAKE_ARROW = 6;
function computeBendingLayout(nodes, box, palette, style, elementId) {
  const { width: w, height: h } = box;
  const rowsCount = Math.ceil(nodes.length / SNAKE_COLS);
  const padX = 8;
  const padY = 8;
  const cellW = (w - padX * 2) / SNAKE_COLS;
  const cellH = (h - padY * 2) / Math.max(rowsCount, 1);
  const boxW = cellW * 0.8;
  const boxH = Math.min(cellH * 0.6, 32);
  const rx = Math.min(5, boxH * 0.15);
  const sw = pptx.styleStroke(style);
  const stroke = pptx.strokeFor(sw);
  const centreOf = (i) => {
    const row = Math.floor(i / SNAKE_COLS);
    const colInRow = i % SNAKE_COLS;
    const col = row % 2 === 0 ? colInRow : SNAKE_COLS - 1 - colInRow;
    return { cx: padX + col * cellW + cellW / 2, cy: padY + row * cellH + cellH / 2, row };
  };
  const connectors = [];
  const renderedNodes = nodes.map((node, i) => {
    const { cx: nodeCx, cy: nodeCy, row } = centreOf(i);
    if (i < nodes.length - 1) {
      const next = centreOf(i + 1);
      if (next.row === row) {
        const dir = next.cx > nodeCx ? 1 : -1;
        const startX = nodeCx + dir * (boxW / 2 + 2);
        const endX = next.cx - dir * (boxW / 2 + 2);
        connectors.push({
          key: `${elementId}-snake-arrow-${i}`,
          d: `M${startX},${nodeCy} L${endX + dir * SNAKE_ARROW},${nodeCy} M${endX},${nodeCy - SNAKE_ARROW / 2} L${endX + dir * SNAKE_ARROW},${nodeCy} L${endX},${nodeCy + SNAKE_ARROW / 2}`,
          stroke: "#94a3b8",
          strokeWidth: 1.5,
          opacity: 1
        });
      } else {
        const startY = nodeCy + boxH / 2 + 2;
        const endY = next.cy - boxH / 2 - 2;
        connectors.push({
          key: `${elementId}-snake-arrow-${i}`,
          d: `M${nodeCx},${startY} L${next.cx},${endY + SNAKE_ARROW} M${next.cx - SNAKE_ARROW / 2},${endY} L${next.cx},${endY + SNAKE_ARROW} L${next.cx + SNAKE_ARROW / 2},${endY}`,
          stroke: "#94a3b8",
          strokeWidth: 1.5,
          opacity: 1
        });
      }
    }
    const result = {
      kind: "rect",
      key: `${elementId}-snake-${node.id}-${i}`,
      x: nodeCx - boxW / 2,
      y: nodeCy - boxH / 2,
      width: boxW,
      height: boxH,
      rx,
      fill: pptx.nodeFill(node, i, palette),
      stroke: pptx.nodeStroke(node, stroke),
      strokeWidth: sw,
      opacity: pptx.nodeOpacity(i, nodes.length, style),
      text: pptx.truncate(node.text, 20),
      fontSize: pptx.fitFontSize(node.text, boxW * 0.85, boxH, 10),
      textX: nodeCx,
      textY: nodeCy,
      ...pptx.nodeTextStyle(node)
    };
    return result;
  });
  return {
    nodes: renderedNodes,
    connectors,
    shadowFilter: pptx.styleShadow(style),
    viewBox: `0 0 ${w} ${h}`,
    family: "bending"
  };
}

// src/pptx/render/smartart-layout.ts
function interpolateSmartArtPalette(palette, count, method, hueDirection) {
  if (count <= 0 || palette.length === 0) {
    return [];
  }
  if (method !== "span" || palette.length < 2 || count <= palette.length) {
    return Array.from({ length: count }, (_, i) => palette[i % palette.length]);
  }
  const segments = palette.length - 1;
  return Array.from({ length: count }, (_, i) => {
    const pos = i / (count - 1) * segments;
    const lower = Math.min(Math.floor(pos), segments - 1);
    const frac = pos - lower;
    return interpolateColor(palette[lower], palette[lower + 1], frac, "hsl", hueDirection);
  });
}
function computeSmartArtLayout(nodes, box, palette, style, elementId, resolvedLayoutType, layout, interpolation, layoutDefinition, presLayoutVars) {
  const flat = pptx.flattenNodes(nodes);
  const family = resolveLayoutFamily(nodes, resolvedLayoutType, layout);
  const pal = interpolation?.method === "span" ? interpolateSmartArtPalette(palette, flat.length, "span", interpolation.hueDirection) : palette;
  const interpreted = pptx.interpretSmartArtLayout({
    layoutDefinition,
    nodes,
    flat,
    box,
    palette: pal,
    style,
    elementId,
    presLayoutVars
  });
  if (interpreted) {
    return interpreted;
  }
  const reversed = presLayoutVars?.direction === "rev";
  const orderedFlat = reversed ? [...flat].reverse() : flat;
  const orderedNodes = reversed ? [...nodes].reverse() : nodes;
  switch (family) {
    case "list":
      return computeListLayout(orderedFlat, box, pal, style, elementId);
    case "process":
      return computeProcessLayout(orderedFlat, box, pal, style, elementId);
    case "cycle":
      return computeCycleLayout(orderedFlat, box, pal, style, elementId);
    case "hierarchy":
      return computeHierarchyLayout(orderedNodes, box, pal, style, elementId);
    case "matrix":
      return computeMatrixLayout(orderedFlat, box, pal, style, elementId);
    case "radial":
      return computeRadialLayout(orderedFlat, box, pal, style, elementId);
    case "pyramid":
      return computePyramidLayout(orderedFlat, box, pal, style, elementId);
    case "venn":
      return computeVennLayout(orderedFlat, box, pal, style, elementId);
    case "funnel":
      return computeFunnelLayout(orderedFlat, box, pal, style, elementId);
    case "target":
      return computeTargetLayout(orderedFlat, box, pal, style, elementId);
    case "gear":
      return computeGearLayout(orderedFlat, box, pal, style, elementId);
    case "timeline":
      return computeTimelineLayout(orderedFlat, box, pal, style, elementId);
    case "bending":
      return computeBendingLayout(orderedFlat, box, pal, style, elementId);
  }
}
function computeSmartArtElementLayout(smartArtData, nodes, box, palette, style, elementId) {
  return computeSmartArtLayout(
    nodes,
    box,
    palette,
    style,
    elementId,
    smartArtData.resolvedLayoutType,
    smartArtData.layout,
    smartArtData.colorTransform?.fillInterpolation,
    smartArtData.layoutDefinition,
    smartArtData.presLayoutVars
  );
}
function polygonBounds(points) {
  const pairs = points.trim().split(/\s+/u);
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const pair of pairs) {
    const comma = pair.indexOf(",");
    if (comma < 0) {
      continue;
    }
    const x = parseFloat(pair.slice(0, comma));
    const y = parseFloat(pair.slice(comma + 1));
    if (!isFinite(x) || !isFinite(y)) {
      continue;
    }
    if (x < minX) {
      minX = x;
    }
    if (x > maxX) {
      maxX = x;
    }
    if (y < minY) {
      minY = y;
    }
    if (y > maxY) {
      maxY = y;
    }
  }
  if (!isFinite(minX)) {
    return { x: 0, y: 0, width: 0, height: 0 };
  }
  return { x: minX, y: minY, width: maxX - minX, height: maxY - minY };
}
function renderedNodeToShape(rn, nodeId, family) {
  const id = `reflow-${family}-${nodeId}`;
  const text = rn.text || void 0;
  if (rn.kind === "rect") {
    return {
      id,
      shapeType: rn.rx > 0 ? "roundRect" : "rect",
      x: rn.x,
      y: rn.y,
      width: rn.width,
      height: rn.height,
      rotation: 0,
      fillColor: rn.fill,
      strokeColor: rn.stroke,
      strokeWidth: rn.strokeWidth,
      text,
      fontSize: rn.fontSize
    };
  }
  if (rn.kind === "circle") {
    return {
      id,
      shapeType: "ellipse",
      x: rn.cx - rn.r,
      y: rn.cy - rn.r,
      width: rn.r * 2,
      height: rn.r * 2,
      rotation: 0,
      fillColor: rn.fill,
      strokeColor: rn.stroke,
      strokeWidth: rn.strokeWidth,
      text,
      fontSize: rn.fontSize
    };
  }
  const bounds = polygonBounds(rn.points);
  return {
    id,
    shapeType: "chevron",
    x: bounds.x,
    y: bounds.y,
    width: bounds.width,
    height: bounds.height,
    rotation: 0,
    fillColor: rn.fill,
    strokeColor: rn.stroke,
    strokeWidth: rn.strokeWidth,
    text,
    fontSize: rn.fontSize
  };
}
function reflowToDrawingShapes(layoutResult, nodes) {
  const flat = pptx.flattenNodes([...nodes]);
  const family = layoutResult.family;
  const shapes = [];
  for (let i = 0; i < layoutResult.nodes.length; i++) {
    const rn = layoutResult.nodes[i];
    const sourceNode = flat[i];
    const nodeId = sourceNode?.id ?? rn.key;
    shapes.push(renderedNodeToShape(rn, nodeId, family));
  }
  return shapes;
}
function rebuildDrawingShapesIfCleared(smartArtData, layout, palette, style, elementId, box) {
  const shapes = smartArtData.drawingShapes;
  if (shapes === void 0 || shapes.length > 0 || smartArtData.nodes.length === 0) {
    return smartArtData;
  }
  const pictures = pptx.reflowSmartArtPictures(smartArtData, box.width, box.height);
  if (pictures) {
    return { ...smartArtData, drawingShapes: pptx.applySmartArtQuickStyle3d(pictures, smartArtData) };
  }
  const layoutResult = computeSmartArtElementLayout(
    { ...smartArtData, layout },
    smartArtData.nodes,
    box,
    palette,
    style,
    elementId
  );
  return {
    ...smartArtData,
    drawingShapes: reflowToDrawingShapes(layoutResult, smartArtData.nodes)
  };
}
function applySmartArtDataPatch(data, patch, box, elementId = "inspector") {
  const next = { ...data, ...patch };
  if ((patch.colorScheme !== void 0 || patch.colorTransform !== void 0) && !("builtinColorsXml" in patch))
    delete next.builtinColorsXml;
  if (patch.style !== void 0 && !("builtinQuickStyleXml" in patch))
    delete next.builtinQuickStyleXml;
  if (patch.style !== void 0) {
    next.quickStyleDirty = true;
    next.quickStyle = {
      ...next.quickStyle,
      effectIntensity: patch.style === "flat" ? "subtle" : patch.style
    };
  }
  return box ? rebuildDrawingShapesIfCleared(
    next,
    next.layout,
    resolvePalette(next),
    next.style ?? "flat",
    elementId,
    box
  ) : next;
}
function smartArtLayoutSwitchPatch(data, layout) {
  const updated = pptx.switchSmartArtLayout(data, layout);
  const defaultId = smartArtBuiltinLayouts()?.defaultBuiltinSmartArtLayoutId(layout);
  const builtin = defaultId ? builtinLayoutPatch(data, defaultId) : void 0;
  if (builtin) {
    return { ...builtin, resolvedLayoutType: layout, layoutType: layout };
  }
  return {
    layoutType: updated.layoutType,
    resolvedLayoutType: updated.resolvedLayoutType,
    layout: updated.layout,
    layoutDefinition: updated.layoutDefinition,
    builtinLayoutId: updated.builtinLayoutId,
    presLayoutVars: updated.presLayoutVars,
    layoutDirty: updated.layoutDirty,
    drawingDirty: updated.drawingDirty,
    drawingShapes: updated.drawingShapes
  };
}
function switchSmartArtLayoutData(data, layout) {
  if ((data.resolvedLayoutType ?? "list") === layout) {
    return data;
  }
  return { ...data, ...smartArtLayoutSwitchPatch(data, layout) };
}
function smartArtElementPatch(element, patch) {
  if (element?.type !== "smartArt" || !element.smartArtData) {
    return null;
  }
  const smartArtData = applySmartArtDataPatch(
    element.smartArtData,
    patch,
    { width: element.width, height: element.height },
    element.id
  );
  return { elementId: element.id, patch: { smartArtData } };
}
var COLOR_LABEL_KEYS = {
  colorful1: "pptx.gallery.smartArtColors.colorful1",
  colorful2: "pptx.gallery.smartArtColors.colorfulRange",
  colorful3: "pptx.gallery.smartArtColors.colorfulRange",
  monochromatic1: "pptx.gallery.smartArtColors.coloredFill",
  monochromatic2: "pptx.gallery.smartArtColors.coloredFill"
};
var SMARTART_COLOR_ENTRIES = diagram.DIAGRAM_COLOR_ENTRIES.map(
  (entry) => ({ ...entry, labelKey: COLOR_LABEL_KEYS[entry.id] })
);
var STYLE_LABEL_KEYS = {
  flat: "pptx.gallery.smartArtStyles.simpleFill",
  moderate: "pptx.gallery.smartArtStyles.moderateEffect",
  intense: "pptx.gallery.smartArtStyles.intenseEffect"
};
diagram.DIAGRAM_STYLE_ENTRIES.map(
  (entry) => ({ ...entry, labelKey: STYLE_LABEL_KEYS[entry.id] })
);
function smartArtBuiltinLayoutPatch(data, layoutId) {
  return builtinLayoutPatch(data, layoutId);
}
function escapeSvgText(text) {
  return text.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/>/gu, "&gt;").replace(/"/gu, "&quot;");
}
function safeColor(color, fallback = "none") {
  if (!color) {
    return fallback;
  }
  const c = color.trim();
  if (/^#[0-9a-f]{3,8}$/iu.test(c) || /^rgba?\([\d\s.,%]+\)$/iu.test(c) || c === "none") {
    return c;
  }
  if (c === "transparent") {
    return "none";
  }
  return fallback;
}

// src/pptx/render/ribbon-galleries/gallery-theme.ts
var OFFICE_THEME_COLORS = {
  dk1: "#000000",
  lt1: "#FFFFFF",
  dk2: "#0E2841",
  lt2: "#E8E8E8",
  accent1: "#156082",
  accent2: "#E97132",
  accent3: "#196B24",
  accent4: "#0F9ED5",
  accent5: "#A02B93",
  accent6: "#4EA72E",
  hlink: "#467886",
  folHlink: "#96607D"
};
var THEME_COLOR_KEYS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink"
];
function hex(value) {
  if (!value) {
    return void 0;
  }
  const clean = value.trim().replace(/^#/u, "");
  return /^[0-9a-f]{6}$/iu.test(clean) ? `#${clean.toUpperCase()}` : void 0;
}
function galleryColorScheme(ctx) {
  const fromTheme = ctx.theme?.colorScheme;
  const fromMap = ctx.themeColorMap;
  const scheme = { ...OFFICE_THEME_COLORS };
  for (const key of THEME_COLOR_KEYS) {
    scheme[key] = hex(fromTheme?.[key]) ?? hex(fromMap?.[key]) ?? OFFICE_THEME_COLORS[key];
  }
  return scheme;
}
function schemeSlug(name) {
  return name.toLowerCase().replace(/[^a-z0-9]+/gu, "-").replace(/^-|-$/gu, "");
}
function colorSchemesEqual(a, b) {
  if (!a || !b) {
    return false;
  }
  return THEME_COLOR_KEYS.every((key) => hex(a[key]) !== void 0 && hex(a[key]) === hex(b[key]));
}

// src/smartart/tiles.ts
var round = (value) => String(Math.round(value * 100) / 100);
var rect = (x, y, w, h, fill, rx = 1.5) => `<rect x="${round(x)}" y="${round(y)}" width="${round(w)}" height="${round(h)}" rx="${rx}" fill="${fill}"/>`;
var circle = (x, y, r, fill, opacity = 1) => `<circle cx="${round(x)}" cy="${round(y)}" r="${round(r)}" fill="${fill}" fill-opacity="${opacity}"/>`;
var poly = (points, fill) => `<polygon points="${points.map(([x, y]) => `${round(x)},${round(y)}`).join(" ")}" fill="${fill}"/>`;
var line = (x1, y1, x2, y2, stroke) => `<path d="M${round(x1)} ${round(y1)}L${round(x2)} ${round(y2)}" stroke="${stroke}" stroke-width="1" fill="none"/>`;
var DRAWINGS = {
  list: (f, w, h) => [0, 1, 2].map((i) => rect(6, 5 + i * (h - 10) * 0.36, w - 12, (h - 10) * 0.26, f)).join(""),
  process: (f, w, h) => [0, 1, 2].map((i) => rect(4 + i * ((w - 8) / 3), h * 0.3, (w - 8) / 3 - 4, h * 0.4, f)).join(""),
  cycle: (f, w, h) => [
    [w / 2, 8],
    [w - 14, h / 2],
    [w / 2, h - 8],
    [14, h / 2]
  ].map(([x, y]) => circle(x, y, 5, f)).join(""),
  hierarchy: (f, w) => rect(w / 2 - 9, 4, 18, 8, f) + line(w / 2, 12, w / 2, 18, f) + line(14, 18, w - 14, 18, f) + rect(6, 19, 18, 8, f) + rect(w - 24, 19, 18, 8, f),
  relationship: (f, w, h) => circle(w * 0.32, h / 2, 9, f) + circle(w * 0.68, h / 2, 9, f) + line(w * 0.32 + 9, h / 2, w * 0.68 - 9, h / 2, "#FFFFFF"),
  matrix: (f, w) => [0, 1, 2, 3].map(
    (i) => rect(10 + i % 2 * ((w - 20) / 2), 5 + Math.floor(i / 2) * 14, (w - 20) / 2 - 3, 11, f)
  ).join(""),
  pyramid: (f, w, h) => poly(
    [
      [w / 2, 4],
      [w / 2 + 6, 13],
      [w / 2 - 6, 13]
    ],
    f
  ) + poly(
    [
      [w / 2 - 7, 15],
      [w / 2 + 7, 15],
      [w / 2 + 13, 24],
      [w / 2 - 13, 24]
    ],
    f
  ) + poly(
    [
      [w / 2 - 14, 26],
      [w / 2 + 14, 26],
      [w / 2 + 20, h - 4],
      [w / 2 - 20, h - 4]
    ],
    f
  ),
  funnel: (f, w) => [0, 1, 2].map((i) => {
    const half = 20 - i * 6;
    return poly(
      [
        [w / 2 - half, 5 + i * 9],
        [w / 2 + half, 5 + i * 9],
        [w / 2 + half - 4, 12 + i * 9],
        [w / 2 - half + 4, 12 + i * 9]
      ],
      f
    );
  }).join(""),
  target: (f, w, h) => circle(w / 2, h / 2, 14, f, 0.35) + circle(w / 2, h / 2, 9, f, 0.6) + circle(w / 2, h / 2, 4, f),
  gear: (f, w, h) => circle(w * 0.38, h * 0.55, 9, f) + circle(w * 0.38, h * 0.55, 3, "#FFFFFF") + circle(w * 0.66, h * 0.36, 6, f) + circle(w * 0.66, h * 0.36, 2, "#FFFFFF"),
  venn: (f, w, h) => circle(w * 0.38, h * 0.42, 10, f, 0.55) + circle(w * 0.62, h * 0.42, 10, f, 0.55) + circle(w * 0.5, h * 0.64, 10, f, 0.55),
  timeline: (f, w, h) => line(5, h / 2, w - 5, h / 2, f) + [0, 1, 2].map((i) => circle(12 + i * ((w - 24) / 2), h / 2, 3.5, f)).join("") + [0, 1, 2].map((i) => rect(7 + i * ((w - 24) / 2), i % 2 ? h / 2 + 6 : 5, 10, 7, f)).join(""),
  chevron: (f, w, h) => [0, 1, 2].map((i) => {
    const x = 4 + i * ((w - 8) / 3);
    const cw = (w - 8) / 3;
    return poly(
      [
        [x, h * 0.3],
        [x + cw - 5, h * 0.3],
        [x + cw, h / 2],
        [x + cw - 5, h * 0.7],
        [x, h * 0.7],
        [x + 5, h / 2]
      ],
      f
    );
  }).join(""),
  bending: (f, w, h) => rect(5, 5, 14, 9, f) + rect(w / 2 - 7, 5, 14, 9, f) + rect(w - 19, 5, 14, 9, f) + rect(w - 19, h - 14, 14, 9, f) + rect(w / 2 - 7, h - 14, 14, 9, f)
};
function smartArtLayoutTileSvg(type, fill, size) {
  const color = safeColor(fill, "#4472C4");
  const draw = (Object.hasOwn(DRAWINGS, type) ? DRAWINGS[type] : void 0) ?? DRAWINGS.process;
  const bg = rect(0, 0, size.width, size.height, "#FFFFFF", 0);
  return drawingml.renderSvgPreview(size.width, size.height, "", bg + draw(color, size.width, size.height));
}

// src/pptx/render/ribbon-galleries/smartart-layouts-gallery.ts
var TILE = { width: 56, height: 36 };
function smartArtLayoutNameKey(title) {
  const words = title.split(/[^A-Za-z0-9]+/u).filter(Boolean);
  const camel = words.map((word, i) => (i === 0 ? word[0].toLowerCase() : word[0].toUpperCase()) + word.slice(1)).join("");
  return `pptx.gallery.smartArtLayouts.name.${camel}`;
}
var NAMED_CATEGORIES = diagram.DIAGRAM_NAMED_LAYOUT_CATEGORIES;
function namedLayoutSections(accent1, currentId) {
  const library = smartArtBuiltinLayouts();
  if (!library) {
    return [];
  }
  const entries = library.listBuiltinSmartArtLayouts();
  return NAMED_CATEGORIES.flatMap(([category, heading]) => {
    const items = entries.filter((entry) => entry.category === category).map((entry) => ({
      id: entry.id,
      labelKey: "pptx.gallery.smartArtLayouts.named",
      labelParams: { name: entry.title },
      labelParamKeys: {
        name: { key: smartArtLayoutNameKey(entry.title), fallback: entry.title }
      },
      label: entry.title,
      previewSvg: smartArtLayoutTileSvg(category, accent1, TILE),
      applied: currentId === entry.id
    }));
    return items.length === 0 ? [] : [
      {
        id: `named-${category}`,
        titleKey: schemaLabelKeys.SMARTART_LAYOUT_LABEL_KEYS[category],
        title: heading,
        columns: 5,
        tileWidth: TILE.width,
        tileHeight: TILE.height,
        items
      }
    ];
  });
}
var humanize = (id) => id.replace(/^./u, (c) => c.toUpperCase());
var SMARTART_LAYOUTS_GALLERY = {
  build(ctx) {
    const element = ctx.element;
    const data = element?.type === "smartArt" ? element.smartArtData : void 0;
    const current = data?.resolvedLayoutType ?? "list";
    const accent1 = galleryColorScheme(ctx).accent1;
    const pending2 = smartArtBuiltinLayouts() === void 0;
    return {
      id: "smartArtLayouts",
      labelKey: "pptx.gallery.smartArtLayouts.title",
      label: "Layouts",
      disabled: !data,
      sections: [
        {
          id: "layouts",
          columns: 5,
          tileWidth: TILE.width,
          tileHeight: TILE.height,
          items: pptx.SWITCHABLE_LAYOUT_TYPES.map((type) => ({
            id: type,
            labelKey: schemaLabelKeys.SMARTART_LAYOUT_LABEL_KEYS[type] ?? `pptx.smartart.category.${type}`,
            label: humanize(type),
            previewSvg: smartArtLayoutTileSvg(type, accent1, TILE),
            applied: current === type
          }))
        },
        ...namedLayoutSections(accent1, data?.layoutDefinition?.uniqueId)
      ],
      ...pending2 && {
        ready: preloadSmartArtBuiltinLayouts().then(
          (library) => library ? SMARTART_LAYOUTS_GALLERY.build(ctx) : void 0
        )
      }
    };
  },
  apply(itemId, ctx) {
    const element = ctx.element;
    if (element?.type !== "smartArt" || !element.smartArtData) {
      return null;
    }
    const type = pptx.SWITCHABLE_LAYOUT_TYPES.find((candidate) => candidate === itemId);
    if (!type) {
      const named = smartArtBuiltinLayoutPatch(element.smartArtData, itemId);
      const patch2 = named ? smartArtElementPatch(element, named) : null;
      return patch2 ? { kind: "element", ...patch2 } : null;
    }
    if ((element.smartArtData.resolvedLayoutType ?? "list") === type) {
      return null;
    }
    const patch = smartArtElementPatch(
      element,
      smartArtLayoutSwitchPatch(element.smartArtData, type)
    );
    return patch ? { kind: "element", ...patch } : null;
  }
};

Object.defineProperty(exports, "algorithmParam", {
  enumerable: true,
  get: function () { return pptx.algorithmParam; }
});
Object.defineProperty(exports, "buildTree", {
  enumerable: true,
  get: function () { return pptx.buildTree; }
});
Object.defineProperty(exports, "chevronPoints", {
  enumerable: true,
  get: function () { return pptx.chevronPoints; }
});
Object.defineProperty(exports, "colour", {
  enumerable: true,
  get: function () { return pptx.colour; }
});
Object.defineProperty(exports, "discoverArrangement", {
  enumerable: true,
  get: function () { return pptx.discoverArrangement; }
});
Object.defineProperty(exports, "findConstraint", {
  enumerable: true,
  get: function () { return pptx.findConstraint; }
});
Object.defineProperty(exports, "fitFontSize", {
  enumerable: true,
  get: function () { return pptx.fitFontSize; }
});
Object.defineProperty(exports, "flattenNodes", {
  enumerable: true,
  get: function () { return pptx.flattenNodes; }
});
Object.defineProperty(exports, "gearPoints", {
  enumerable: true,
  get: function () { return pptx.gearPoints; }
});
Object.defineProperty(exports, "interpretSmartArtLayout", {
  enumerable: true,
  get: function () { return pptx.interpretSmartArtLayout; }
});
Object.defineProperty(exports, "itemNode", {
  enumerable: true,
  get: function () { return pptx.itemNode; }
});
Object.defineProperty(exports, "nodeFill", {
  enumerable: true,
  get: function () { return pptx.nodeFill; }
});
Object.defineProperty(exports, "nodeOpacity", {
  enumerable: true,
  get: function () { return pptx.nodeOpacity; }
});
Object.defineProperty(exports, "nodeStroke", {
  enumerable: true,
  get: function () { return pptx.nodeStroke; }
});
Object.defineProperty(exports, "nodeTextStyle", {
  enumerable: true,
  get: function () { return pptx.nodeTextStyle; }
});
Object.defineProperty(exports, "numericParam", {
  enumerable: true,
  get: function () { return pptx.numericParam; }
});
Object.defineProperty(exports, "ratioConstraint", {
  enumerable: true,
  get: function () { return pptx.ratioConstraint; }
});
Object.defineProperty(exports, "resolveFlowDirection", {
  enumerable: true,
  get: function () { return pptx.resolveFlowDirection; }
});
Object.defineProperty(exports, "strokeFor", {
  enumerable: true,
  get: function () { return pptx.strokeFor; }
});
Object.defineProperty(exports, "styleShadow", {
  enumerable: true,
  get: function () { return pptx.styleShadow; }
});
Object.defineProperty(exports, "styleStroke", {
  enumerable: true,
  get: function () { return pptx.styleStroke; }
});
Object.defineProperty(exports, "treeDepth", {
  enumerable: true,
  get: function () { return pptx.treeDepth; }
});
Object.defineProperty(exports, "treeWidth", {
  enumerable: true,
  get: function () { return pptx.treeWidth; }
});
Object.defineProperty(exports, "truncate", {
  enumerable: true,
  get: function () { return pptx.truncate; }
});
Object.defineProperty(exports, "ARROWHEAD_LABEL_KEYS", {
  enumerable: true,
  get: function () { return schemaLabelKeys.ARROWHEAD_LABEL_KEYS; }
});
Object.defineProperty(exports, "ARROW_SIZE_LABEL_KEYS", {
  enumerable: true,
  get: function () { return schemaLabelKeys.ARROW_SIZE_LABEL_KEYS; }
});
Object.defineProperty(exports, "SMARTART_COLOR_SCHEME_LABEL_KEYS", {
  enumerable: true,
  get: function () { return schemaLabelKeys.SMARTART_COLOR_SCHEME_LABEL_KEYS; }
});
Object.defineProperty(exports, "SMARTART_LAYOUT_LABEL_KEYS", {
  enumerable: true,
  get: function () { return schemaLabelKeys.SMARTART_LAYOUT_LABEL_KEYS; }
});
Object.defineProperty(exports, "SMARTART_STYLE_LABEL_KEYS", {
  enumerable: true,
  get: function () { return schemaLabelKeys.SMARTART_STYLE_LABEL_KEYS; }
});
Object.defineProperty(exports, "THEME_COLOR_SLOT_LABEL_KEYS", {
  enumerable: true,
  get: function () { return schemaLabelKeys.THEME_COLOR_SLOT_LABEL_KEYS; }
});
Object.defineProperty(exports, "schemaLabel", {
  enumerable: true,
  get: function () { return schemaLabelKeys.schemaLabel; }
});
Object.defineProperty(exports, "drawingShapeLabelColor", {
  enumerable: true,
  get: function () { return diagram.drawingShapeLabelColor; }
});
Object.defineProperty(exports, "drawingShapeMeshOpacity", {
  enumerable: true,
  get: function () { return diagram.drawingShapeMeshOpacity; }
});
Object.defineProperty(exports, "renderSvgPreview", {
  enumerable: true,
  get: function () { return drawingml.renderSvgPreview; }
});
exports.ANIMATION_COLOR_BASE_PROPERTIES = ANIMATION_COLOR_BASE_PROPERTIES;
exports.DEFAULT_PALETTE = DEFAULT_PALETTE;
exports.LAYOUT_FAMILY_MAP = LAYOUT_FAMILY_MAP;
exports.PALETTES = PALETTES;
exports.SMARTART_COLOR_ENTRIES = SMARTART_COLOR_ENTRIES;
exports.SMARTART_LAYOUTS_GALLERY = SMARTART_LAYOUTS_GALLERY;
exports.THEME_COLOR_KEYS = THEME_COLOR_KEYS;
exports.buildArtisticFilterMarkup = buildArtisticFilterMarkup;
exports.buildChromeStyle = buildChromeStyle;
exports.buildColorAnimationKeyframes = buildColorAnimationKeyframes;
exports.buildSimpleArtisticCss = buildSimpleArtisticCss;
exports.centeredSvgTextLines = centeredSvgTextLines;
exports.colorSchemesEqual = colorSchemesEqual;
exports.computeBendingLayout = computeBendingLayout;
exports.computeCycleLayout = computeCycleLayout;
exports.computeDrawingViewBox = computeDrawingViewBox;
exports.computeFunnelLayout = computeFunnelLayout;
exports.computeGearLayout = computeGearLayout;
exports.computeHierarchyLayout = computeHierarchyLayout;
exports.computeListLayout = computeListLayout;
exports.computeMatrixLayout = computeMatrixLayout;
exports.computeProcessLayout = computeProcessLayout;
exports.computePyramidLayout = computePyramidLayout;
exports.computeRadialLayout = computeRadialLayout;
exports.computeSmartArtElementLayout = computeSmartArtElementLayout;
exports.computeSmartArtLayout = computeSmartArtLayout;
exports.computeTargetLayout = computeTargetLayout;
exports.computeTimelineLayout = computeTimelineLayout;
exports.computeVennLayout = computeVennLayout;
exports.escapeSvgText = escapeSvgText;
exports.galleryColorScheme = galleryColorScheme;
exports.hexToRgb = hexToRgb;
exports.hslToRgb = hslToRgb;
exports.interpolateColor = interpolateColor;
exports.interpolateSmartArtPalette = interpolateSmartArtPalette;
exports.paletteColour = paletteColour;
exports.preloadSmartArtBuiltinLayouts = preloadSmartArtBuiltinLayouts;
exports.projectDrawingShapes = projectDrawingShapes;
exports.rebuildDrawingShapesIfCleared = rebuildDrawingShapesIfCleared;
exports.reflowToDrawingShapes = reflowToDrawingShapes;
exports.refreshSmartArtPictureImage = refreshSmartArtPictureImage;
exports.resolveColorAnimationTargets = resolveColorAnimationTargets;
exports.resolveCssProperties = resolveCssProperties;
exports.resolveLayoutFamily = resolveLayoutFamily;
exports.resolvePalette = resolvePalette;
exports.rgbToHex = rgbToHex;
exports.rgbToHsl = rgbToHsl;
exports.safeColor = safeColor;
exports.schemeSlug = schemeSlug;
exports.smartArtBuiltinLayouts = smartArtBuiltinLayouts;
exports.smartArtElementPatch = smartArtElementPatch;
exports.smartArtLayoutNameKey = smartArtLayoutNameKey;
exports.smartArtLayoutSwitchPatch = smartArtLayoutSwitchPatch;
exports.smartArtLayoutTileSvg = smartArtLayoutTileSvg;
exports.styleShadowFilter = styleShadowFilter;
exports.switchSmartArtLayoutData = switchSmartArtLayoutData;
exports.timedColorDeclarations = timedColorDeclarations;
