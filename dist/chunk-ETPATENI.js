import { pictureLuminanceTransfer, applyPictureHslPixels, resolveDrawingColor, buildImageLuminanceTransfer } from 'ooxml-core/drawingml';
import { hexToRgbChannels } from 'ooxml-core/color';
import { pictureFillCounterTransform, imageRectFromCrop, pictureTileGeometry } from 'ooxml-core/geometry';

// src/picture-pixels.ts

// src/picture-artistic-filters.ts
var clamp = (value, min, max) => Math.min(max, Math.max(min, value));
function buildDiscreteTable(steps) {
  let values = [];
  for (let i = 0; i < steps; i++) {
    let v = Math.round(i / (steps - 1) * 100) / 100, count = Math.ceil(256 / steps);
    for (let j = 0; j < count; j++)
      values.push(v);
  }
  return values.slice(0, 256).join(" ");
}
function buildArtisticFilterMarkup(effectName, radius) {
  let normalizedRadius = clamp(radius, 0, 100) / 100;
  switch (effectName) {
    case "artisticFilmGrain":
    case "filmGrain": {
      let freq = 0.5 + normalizedRadius * 0.5, opacity = 0.15 + normalizedRadius * 0.25;
      return `<feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="4" seed="1" stitchTiles="stitch" result="grain"/><feColorMatrix in="grain" type="saturate" values="0" result="grainGray"/><feBlend in="SourceGraphic" in2="grainGray" mode="overlay"/><feComponentTransfer><feFuncR type="linear" slope="${1 + opacity * 0.3}" intercept="${opacity * 0.02}"/><feFuncG type="linear" slope="${1 + opacity * 0.3}" intercept="${opacity * 0.02}"/><feFuncB type="linear" slope="${1 + opacity * 0.3}" intercept="${opacity * 0.02}"/></feComponentTransfer>`;
    }
    case "artisticCutout":
    case "cutout": {
      let steps = Math.max(2, Math.round(4 + normalizedRadius * 4)), tableValues = buildDiscreteTable(steps);
      return `<feComponentTransfer><feFuncR type="discrete" tableValues="${tableValues}"/><feFuncG type="discrete" tableValues="${tableValues}"/><feFuncB type="discrete" tableValues="${tableValues}"/></feComponentTransfer>`;
    }
    case "artisticCement":
    case "cement": {
      let freq = 1.5 + normalizedRadius * 2.5;
      return `<feColorMatrix type="saturate" values="${Math.max(0, 0.4 - normalizedRadius * 0.3)}" result="desat"/><feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="5" seed="2" stitchTiles="stitch" result="cementNoise"/><feColorMatrix in="cementNoise" type="saturate" values="0" result="cementGray"/><feBlend in="desat" in2="cementGray" mode="multiply"/><feComponentTransfer><feFuncR type="linear" slope="1.2" intercept="0"/><feFuncG type="linear" slope="1.2" intercept="0"/><feFuncB type="linear" slope="1.2" intercept="0"/></feComponentTransfer>`;
    }
    case "artisticTexturizer":
    case "texturizer":
      return `<feTurbulence type="fractalNoise" baseFrequency="${2 + normalizedRadius * 3}" numOctaves="3" seed="3" stitchTiles="stitch" result="texNoise"/><feColorMatrix in="texNoise" type="saturate" values="0" result="texGray"/><feBlend in="SourceGraphic" in2="texGray" mode="overlay"/><feComponentTransfer><feFuncR type="linear" slope="1.1" intercept="0.02"/><feFuncG type="linear" slope="1.1" intercept="0.02"/><feFuncB type="linear" slope="1.1" intercept="0.02"/></feComponentTransfer>`;
    case "artisticCrisscrossEtching":
    case "crisscrossEtching": {
      let freq = 0.08 + normalizedRadius * 0.12;
      return `<feColorMatrix type="saturate" values="0" result="gray"/><feTurbulence type="turbulence" baseFrequency="${freq} ${freq * 3}" numOctaves="1" seed="7" result="lines"/><feColorMatrix in="lines" type="saturate" values="0" result="linesGray"/><feBlend in="gray" in2="linesGray" mode="multiply"/><feComponentTransfer><feFuncR type="linear" slope="1.3" intercept="-0.05"/><feFuncG type="linear" slope="1.3" intercept="-0.05"/><feFuncB type="linear" slope="1.3" intercept="-0.05"/></feComponentTransfer>`;
    }
    case "artisticMosaic":
    case "artisticMosaicBubbles":
    case "artisticMosiaicBubbles":
    case "mosaicBubbles":
    case "mosaic": {
      let blurAmount = Math.max(2, Math.round(radius * 0.8)), freq = 0.02 + normalizedRadius * 0.03;
      return `<feGaussianBlur in="SourceGraphic" stdDeviation="${blurAmount}" result="blurred"/><feTurbulence type="turbulence" baseFrequency="${freq}" numOctaves="1" seed="4" result="cells"/><feDisplacementMap in="blurred" in2="cells" scale="${blurAmount * 0.5}" xChannelSelector="R" yChannelSelector="G" result="mosaic"/><feComponentTransfer in="mosaic"><feFuncR type="linear" slope="1.05" intercept="0"/><feFuncG type="linear" slope="1.05" intercept="0"/><feFuncB type="linear" slope="1.05" intercept="0"/></feComponentTransfer>`;
    }
    case "artisticGlowEdges":
    case "glowEdges":
    case "glow_edges":
      return `<feColorMatrix type="matrix" values="-1 0 0 0 1  0 -1 0 0 1  0 0 -1 0 1  0 0 0 1 0" result="inverted"/><feGaussianBlur in="inverted" stdDeviation="${Math.max(1, Math.round(normalizedRadius * 3))}" result="blurredInv"/><feBlend in="SourceGraphic" in2="blurredInv" mode="screen"/><feComponentTransfer><feFuncR type="linear" slope="2" intercept="-0.3"/><feFuncG type="linear" slope="2" intercept="-0.3"/><feFuncB type="linear" slope="2" intercept="-0.3"/></feComponentTransfer>`;
    case "artisticChalkSketch":
    case "chalkSketch":
    case "chalk": {
      let freq = 1 + normalizedRadius * 2;
      return `<feColorMatrix type="saturate" values="${Math.max(0, 0.2 - normalizedRadius * 0.2)}" result="gray"/><feTurbulence type="fractalNoise" baseFrequency="${freq}" numOctaves="4" seed="5" stitchTiles="stitch" result="chalkTex"/><feColorMatrix in="chalkTex" type="saturate" values="0" result="chalkGray"/><feBlend in="gray" in2="chalkGray" mode="overlay"/><feComponentTransfer><feFuncR type="linear" slope="1.5" intercept="0.05"/><feFuncG type="linear" slope="1.5" intercept="0.05"/><feFuncB type="linear" slope="1.5" intercept="0.05"/></feComponentTransfer>`;
    }
    case "artisticPencilSketch":
    case "pencilSketch":
      return `<feColorMatrix type="saturate" values="0" result="gray"/><feColorMatrix in="gray" type="matrix" values="-1 0 0 0 1  0 -1 0 0 1  0 0 -1 0 1  0 0 0 1 0" result="invGray"/><feGaussianBlur in="invGray" stdDeviation="${Math.max(3, Math.round(4 + normalizedRadius * 8))}" result="blurInv"/><feBlend in="blurInv" in2="gray" mode="screen" result="sketch"/><feComponentTransfer in="sketch"><feFuncR type="linear" slope="1.6" intercept="-0.15"/><feFuncG type="linear" slope="1.6" intercept="-0.15"/><feFuncB type="linear" slope="1.6" intercept="-0.15"/></feComponentTransfer>`;
    case "artisticPencilGrayscale":
    case "pencilGrayscale":
    case "grayPencil":
      return `<feColorMatrix type="saturate" values="0" result="gray"/><feGaussianBlur in="gray" stdDeviation="${Math.max(0.5, 1 + normalizedRadius * 2)}" result="grayBlur"/><feComposite in="gray" in2="grayBlur" operator="arithmetic" k1="0" k2="1.5" k3="-0.5" k4="0"/>`;
    default:
      return;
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
    return;
  let markup = buildArtisticFilterMarkup(name, radius);
  if (markup) {
    let holder = doc.createElementNS(NS, "svg");
    return holder.innerHTML = markup, Array.from(holder.children);
  }
  let css = buildSimpleArtisticCss(name, radius);
  if (!css) return;
  let nodes = [];
  for (let match of css.matchAll(/([a-z-]+)\(([-\d.]+)(%|px|deg)?\)/g)) {
    let effect = match[1], value = Number(match[2]) / (match[3] === "%" ? 100 : 1), node;
    if (effect === "blur")
      node = doc.createElementNS(NS, "feGaussianBlur"), node.setAttribute("stdDeviation", String(value));
    else if (effect === "saturate" || effect === "grayscale")
      node = doc.createElementNS(NS, "feColorMatrix"), node.setAttribute("type", "saturate"), node.setAttribute("values", String(effect === "grayscale" ? 1 - value : value));
    else if (effect === "brightness" || effect === "contrast") {
      node = doc.createElementNS(NS, "feComponentTransfer");
      for (let ch of ["R", "G", "B"]) {
        let fn = doc.createElementNS(NS, `feFunc${ch}`);
        fn.setAttribute("type", "linear"), fn.setAttribute("slope", String(value)), fn.setAttribute("intercept", String(effect === "contrast" ? (1 - value) / 2 : 0)), node.append(fn);
      }
    } else if (effect === "sepia")
      node = doc.createElementNS(NS, "feColorMatrix"), node.setAttribute("type", "matrix"), node.setAttribute(
        "values",
        "0.393 0.769 0.189 0 0 0.349 0.686 0.168 0 0 0.272 0.534 0.131 0 0 0 0 0 1 0"
      );
    else return;
    nodes.push(node);
  }
  return nodes.length ? nodes : void 0;
}
var NS2 = "http://www.w3.org/2000/svg", thresholdTable = (n) => Array.from({ length: 256 }, (_, i) => i / 255 >= n ? "1" : "0").join(" ");
function standardPictureFilter(doc, effect, scheme = {}, prefix = "picture") {
  let nodes = [], node = (name, attributes = {}) => {
    let item = doc.createElementNS(NS2, name);
    for (let [key, value2] of Object.entries(attributes)) item.setAttribute(key, String(value2));
    return item;
  }, transfer = (channels, attributes) => {
    let item = node("feComponentTransfer");
    for (let channel of channels) item.append(node(`feFunc${channel}`, attributes));
    nodes.push(item);
  }, value = effect.values ?? {}, colors = effect.colors?.map((color) => {
    let resolved = resolveDrawingColor(color, {
      scheme: (name) => Object.hasOwn(scheme, name) ? scheme[name] : void 0
    }), rgb = resolved ? hexToRgbChannels(resolved.hex) : void 0;
    return rgb && resolved ? { r: rgb.r / 255, g: rgb.g / 255, b: rgb.b / 255, a: resolved.alpha } : void 0;
  });
  switch (effect.name) {
    case "alphaInv":
      transfer(["A"], { type: "linear", slope: -1, intercept: 1 });
      {
        let c = colors?.[0] ?? { r: 0, g: 0, b: 0, a: 1 };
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
      nodes.push(node("feColorMatrix", { type: "saturate", values: 0 })), transfer(["R", "G", "B"], {
        type: "discrete",
        tableValues: thresholdTable(value.threshold ?? 0)
      });
      break;
    case "blur":
      nodes.push(node("feGaussianBlur", { stdDeviation: (value.radiusEmu ?? 0) / 3 }));
      break;
    case "hsl":
    case "tint":
      if (value.hue !== void 0 && nodes.push(node("feColorMatrix", { type: "hueRotate", values: value.hue })), value.saturation !== void 0 && nodes.push(
        node("feColorMatrix", { type: "saturate", values: Math.max(0, 1 + value.saturation) })
      ), value.luminance !== void 0 || value.amount !== void 0) {
        let x = buildImageLuminanceTransfer((value.luminance ?? value.amount ?? 0) * 100);
        transfer(["R", "G", "B"], { type: "linear", slope: x.slope, intercept: x.intercept });
      }
      break;
    case "duotone": {
      let a = colors?.[0], b = colors?.[1];
      if (!a || !b) return { nodes: [], unapplied: "duotone:colour" };
      nodes.push(node("feColorMatrix", { type: "saturate", values: 0 }));
      let map = node("feComponentTransfer");
      for (let channel of ["R", "G", "B"]) {
        let key = channel.toLowerCase();
        map.append(
          node(`feFunc${channel}`, { type: "linear", slope: b[key] - a[key], intercept: a[key] })
        );
      }
      if (nodes.push(map), a.a !== 1 || b.a !== 1) return { nodes, unapplied: "duotone:colour-alpha" };
      break;
    }
    case "clrRepl": {
      let c = colors?.[0];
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
      let a = colors?.[0], b = colors?.[1];
      if (!a || !b) return { nodes: [], unapplied: "clrChange:colour" };
      if (effect.useAlpha !== false && a.a !== 1)
        return { nodes: [], unapplied: "clrChange:source-alpha" };
      let opaque = node("feComponentTransfer", {
        in: "PICTURE_INPUT",
        result: `${prefix}-opaque`
      });
      opaque.append(node("feFuncA", { type: "linear", slope: 0, intercept: 1 })), nodes.push(opaque);
      let from = node("feFlood", {
        "flood-color": `rgb(${a.r * 255},${a.g * 255},${a.b * 255})`,
        result: `${prefix}-key`
      });
      nodes.push(from), nodes.push(
        node("feBlend", {
          in: `${prefix}-opaque`,
          in2: `${prefix}-key`,
          mode: "difference",
          result: `${prefix}-distance`
        })
      ), nodes.push(
        node("feColorMatrix", {
          in: `${prefix}-distance`,
          type: "matrix",
          values: "0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 1 1 0 0"
        })
      ), transfer(["A"], { type: "discrete", tableValues: ["1", ...Array(255).fill("0")].join(" ") }), nodes[nodes.length - 1].setAttribute("result", `${prefix}-mask`), nodes.push(
        node("feColorMatrix", {
          in: "PICTURE_INPUT",
          type: "matrix",
          values: `0 0 0 0 ${b.r} 0 0 0 0 ${b.g} 0 0 0 0 ${b.b} 0 0 0 ${b.a} 0`,
          result: `${prefix}-replacement`
        })
      ), nodes.push(
        node("feComposite", {
          in: `${prefix}-replacement`,
          in2: `${prefix}-mask`,
          operator: "in",
          result: `${prefix}-matched`
        })
      ), nodes.push(
        node("feComposite", {
          in: "PICTURE_INPUT",
          in2: `${prefix}-mask`,
          operator: "out",
          result: `${prefix}-rest`
        })
      ), nodes.push(
        node("feComposite", { in: `${prefix}-matched`, in2: `${prefix}-rest`, operator: "over" })
      );
      break;
    }
  }
  return { nodes };
}
var NS3 = "http://www.w3.org/2000/svg", serial = 0;
function pictureEffectFilter(doc, defs, effects, scheme = {}) {
  let filter = doc.createElementNS(NS3, "filter");
  filter.id = `office-picture-effects-${++serial}`, filter.setAttribute("color-interpolation-filters", "sRGB");
  let unapplied = [], approximated = [], previous = "SourceGraphic", step = 0;
  for (let effect of effects) {
    if (effect.kind === "unsupported") {
      unapplied.push(effect.name);
      continue;
    }
    if (effect.kind === "artistic") {
      if (effect.unhandled?.length && unapplied.push(...effect.unhandled), effect.baked) continue;
      let nodes = artisticPictureNodes(doc, effect.name, effect.radius);
      if (!nodes) {
        unapplied.push(effect.name);
        continue;
      }
      approximated.push(effect.name);
      let input = previous, names = new Map(
        nodes.flatMap(
          (node) => node.hasAttribute("result") ? [[node.getAttribute("result"), `${filter.id}-art${step++}`]] : []
        )
      );
      for (let node of nodes) {
        for (let attribute of ["in", "in2"]) {
          let ref = node.getAttribute(attribute);
          ref === "SourceGraphic" ? node.setAttribute(attribute, input) : ref && names.has(ref) && node.setAttribute(attribute, names.get(ref));
        }
        let result = node.getAttribute("result");
        result && names.has(result) ? node.setAttribute("result", names.get(result)) : node.setAttribute("result", `${filter.id}-r${step++}`), !node.hasAttribute("in") && !["feTurbulence", "feFlood"].includes(node.localName) && node.setAttribute("in", previous), previous = node.getAttribute("result"), filter.append(node);
      }
      continue;
    }
    if (effect.kind === "standard") {
      let result = standardPictureFilter(doc, effect, scheme, `${filter.id}-${step++}`);
      result.unapplied && unapplied.push(result.unapplied), ["hsl", "tint", "clrChange"].includes(effect.name) && approximated.push(effect.name);
      let input = previous;
      for (let item of result.nodes)
        item.getAttribute("in") === "PICTURE_INPUT" ? item.setAttribute("in", input) : !item.hasAttribute("in") && item.localName !== "feFlood" && item.setAttribute("in", previous), item.hasAttribute("result") || item.setAttribute("result", `${filter.id}-r${step++}`), previous = item.getAttribute("result"), filter.append(item);
      continue;
    }
    if (effect.kind === "grayscale") {
      let node = doc.createElementNS(NS3, "feColorMatrix");
      node.setAttribute("type", "saturate"), node.setAttribute("values", "0"), node.setAttribute("in", previous), node.setAttribute("result", `${filter.id}-r${step++}`), previous = node.getAttribute("result"), filter.append(node);
    } else {
      let transfer = doc.createElementNS(NS3, "feComponentTransfer");
      if (effect.kind === "alphaModFix") {
        let channel = doc.createElementNS(NS3, "feFuncA");
        channel.setAttribute("type", "linear"), channel.setAttribute("slope", String(effect.amount)), transfer.append(channel);
      } else {
        let { slope, intercept } = pictureLuminanceTransfer(effect.brightness, effect.contrast);
        for (let name of ["R", "G", "B"]) {
          let channel = doc.createElementNS(NS3, `feFunc${name}`);
          channel.setAttribute("type", "linear"), channel.setAttribute("slope", String(slope)), channel.setAttribute("intercept", String(intercept)), transfer.append(channel);
        }
      }
      transfer.setAttribute("in", previous), transfer.setAttribute("result", `${filter.id}-r${step++}`), previous = transfer.getAttribute("result"), filter.append(transfer);
    }
  }
  return filter.childNodes.length ? (defs.append(filter), {
    filter: `url(#${filter.id})`,
    unapplied,
    ...approximated.length ? { approximated } : {}
  }) : { unapplied };
}

// src/picture-pixels.ts
var cache = /* @__PURE__ */ new Map(), CACHE_MAX_ENTRIES = 64, CACHE_MAX_CHARS = 32 * 1024 * 1024;
function remember(key, value) {
  if (cache.delete(key), value.url.length > CACHE_MAX_CHARS) return;
  cache.set(key, value);
  let chars = 0;
  for (let entry of cache.values()) chars += entry.url.length;
  for (let [oldest, entry] of cache) {
    if (cache.size <= CACHE_MAX_ENTRIES && chars <= CACHE_MAX_CHARS) break;
    chars -= entry.url.length, cache.delete(oldest);
  }
}
var pending = /* @__PURE__ */ new Map(), keyOf = (url, effects, scheme) => JSON.stringify([url, effects, scheme]), needsPicturePixels = (effects) => effects.some(
  (e) => e.kind === "standard" && (e.name === "hsl" || e.name === "tint" || e.name === "blur")
);
function cachedPicturePixels(url, effects, scheme = {}) {
  let value = cache.get(keyOf(url, effects, scheme));
  return value ? { ...value } : void 0;
}
function probePicturePixels(doc, url, effects, scheme = {}) {
  let key = keyOf(url, effects, scheme), cached = cachedPicturePixels(url, effects, scheme);
  if (cached) return Promise.resolve(cached);
  let running = pending.get(key);
  if (running) return running;
  let load = (source) => new Promise((resolve, reject) => {
    let image = doc.createElement("img");
    image.onload = () => resolve(image), image.onerror = () => reject(new Error("Picture decode failed")), image.src = source;
  }), task = (async () => {
    let source = await load(url), canvas = doc.createElement("canvas");
    if (canvas.width = source.naturalWidth, canvas.height = source.naturalHeight, !canvas.width || !canvas.height || canvas.width * canvas.height > 16777216)
      return;
    let pixelStage = (effect) => effect.kind === "standard" && (effect.name === "hsl" || effect.name === "tint"), context = canvas.getContext("2d", { willReadFrequently: effects.some(pixelStage) });
    if (!context) return;
    context.drawImage(source, 0, 0);
    let encoded, dataUrl = () => encoded ??= canvas.toDataURL("image/png"), queue = [], flush = async () => {
      if (!queue.length) return;
      let ns = "http://www.w3.org/2000/svg", svg = doc.createElementNS(ns, "svg");
      svg.setAttribute("xmlns", ns), svg.setAttribute("width", String(canvas.width)), svg.setAttribute("height", String(canvas.height));
      let defs = doc.createElementNS(ns, "defs");
      svg.append(defs);
      let result2 = pictureEffectFilter(doc, defs, queue, scheme), image = doc.createElementNS(ns, "image");
      image.setAttribute("href", dataUrl()), image.setAttribute("width", String(canvas.width)), image.setAttribute("height", String(canvas.height)), result2.filter && image.setAttribute("filter", result2.filter), svg.append(image);
      let flattened = await load(`data:image/svg+xml,${encodeURIComponent(svg.outerHTML)}`);
      context.clearRect(0, 0, canvas.width, canvas.height), context.drawImage(flattened, 0, 0), encoded = void 0, queue = [];
    };
    for (let effect of effects)
      if (pixelStage(effect)) {
        await flush();
        let image = context.getImageData(0, 0, canvas.width, canvas.height);
        applyPictureHslPixels(image.data, effect), context.putImageData(image, 0, 0), encoded = void 0;
      } else queue.push(effect);
    await flush();
    let result = { url: dataUrl(), width: canvas.width, height: canvas.height };
    return remember(key, result), result;
  })().catch(() => {
  }).finally(() => pending.delete(key));
  return pending.set(key, task), task;
}

// src/render-cache.ts
function setBoundedRenderCache(cache2, key, value, maxEntries) {
  let bytesOf = (entryKey, entryValue) => (entryKey.length + (typeof entryValue == "string" ? entryValue.length : 0)) * 2;
  if (cache2.delete(key), bytesOf(key, value) > 8388608) return;
  cache2.set(key, value);
  let bytes = 0;
  for (let [entryKey, entryValue] of cache2) bytes += bytesOf(entryKey, entryValue);
  for (; cache2.size > maxEntries || bytes > 8388608; ) {
    let first = cache2.entries().next().value;
    if (!first) break;
    bytes -= bytesOf(first[0], first[1]), cache2.delete(first[0]);
  }
}

// src/image-native-size.ts
var CACHE_MAX = 128, cacheEpoch = 0, sizeCache = /* @__PURE__ */ new Map(), pendingProbes = /* @__PURE__ */ new Map();
function getCachedNativeImageSize(src) {
  return src ? sizeCache.get(src) : void 0;
}
function probeNativeImageSize(src) {
  let cached = sizeCache.get(src);
  if (cached)
    return Promise.resolve(cached);
  let inflight = pendingProbes.get(src);
  if (inflight)
    return inflight;
  let rememberPending = pendingProbes.size < CACHE_MAX, epoch = cacheEpoch, probe = new Promise((resolve) => {
    if (typeof Image > "u") {
      resolve(void 0);
      return;
    }
    let img = new Image();
    img.onload = () => {
      let size = { width: img.naturalWidth, height: img.naturalHeight };
      resolve(size.width > 0 && size.height > 0 ? size : void 0);
    }, img.onerror = () => resolve(void 0), img.src = src;
  }).then((size) => (pendingProbes.get(src) === probe && pendingProbes.delete(src), size && epoch === cacheEpoch && setBoundedRenderCache(sizeCache, src, size, CACHE_MAX), size));
  return rememberPending && pendingProbes.set(src, probe), probe;
}

// src/picture-paint.ts
var NS4 = "http://www.w3.org/2000/svg", serial2 = 0;
function picturePaint(doc, defs, fill, media, context = { width: 1, height: 1 }) {
  if (fill.unsupportedPicture?.length)
    return { paint: "#d1d5db", unapplied: fill.unsupportedPicture };
  let source = typeof media == "string" ? { url: media } : { ...media }, pattern = doc.createElementNS(NS4, "pattern");
  pattern.id = `office-picture-${++serial2}`, pattern.setAttribute("patternUnits", "userSpaceOnUse");
  let unapplied = [], crop = { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...fill.crop }, spanX = 1 - crop.cropLeft - crop.cropRight, spanY = 1 - crop.cropTop - crop.cropBottom, counter = fill.layout?.rotWithShape === false ? pictureFillCounterTransform(
    context.width,
    context.height,
    context.rotation,
    context.flipHorizontal,
    context.flipVertical
  ) : void 0;
  counter && pattern.setAttribute("patternTransform", counter);
  let originalEffects = fill.effects ?? [], pixelCache = needsPicturePixels(originalEffects) ? cachedPicturePixels(source.url, originalEffects, context.scheme) : void 0, images = [], effects = pictureEffectFilter(doc, defs, originalEffects, context.scheme), pixelReady = !!pixelCache;
  pixelCache ? (source.url = pixelCache.url, source.width = pixelCache.width, source.height = pixelCache.height, pattern.dataset.pixelEffectsReady = "true") : needsPicturePixels(originalEffects) && probePicturePixels(doc, source.url, originalEffects, context.scheme).then((result) => {
    if (result) {
      source.url = result.url, pixelReady = true;
      for (let image of images)
        image.setAttribute("href", result.url), image.removeAttribute("filter");
      pattern.dataset.pixelEffectsReady = "true";
    }
  }), unapplied.push(...effects.unapplied), effects.approximated?.length && (pattern.dataset.approximatedPictureEffects = effects.approximated.join(","));
  let appendImage = (parent, x, y, width, height) => {
    let image = doc.createElementNS(NS4, "image");
    for (let [key, value] of Object.entries({ x, y, width, height }))
      image.setAttribute(key, String(value));
    image.setAttribute("href", source.url), images.push(image), image.setAttribute("preserveAspectRatio", "none"), effects.filter && !pixelReady && image.setAttribute("filter", effects.filter), parent.append(image);
  };
  if (spanX <= 0 || spanY <= 0)
    unapplied.push("invalid-crop"), pattern.dataset.unapplied = "invalid-crop";
  else if (fill.layout?.tile) {
    pattern.setAttribute("patternContentUnits", "userSpaceOnUse");
    let paint = (size2) => {
      if (!size2) {
        unapplied.push("tile-image-size"), pattern.dataset.unapplied = "tile-image-size";
        return;
      }
      let tile = fill.layout.tile, cell = pictureTileGeometry(
        context,
        // Office scales the uncropped bitmap to set the tile period; srcRect
        // expands its image inside that fixed cell (native PowerPoint probe).
        size2,
        tile,
        fill.layout?.dpi
      );
      if (!cell) {
        unapplied.push("invalid-tile"), pattern.dataset.unapplied = "invalid-tile";
        return;
      }
      pattern.replaceChildren();
      for (let [key, value] of Object.entries({
        x: cell.x,
        y: cell.y,
        width: cell.width * cell.columns,
        height: cell.height * cell.rows
      }))
        pattern.setAttribute(key, String(value));
      for (let row = 0; row < cell.rows; row++)
        for (let col = 0; col < cell.columns; col++) {
          let clip = doc.createElementNS(NS4, "clipPath");
          clip.id = `office-picture-clip-${++serial2}`;
          let rect = doc.createElementNS(NS4, "rect");
          rect.setAttribute("width", String(cell.width)), rect.setAttribute("height", String(cell.height)), clip.append(rect), defs.append(clip);
          let group = doc.createElementNS(NS4, "g");
          group.setAttribute(
            "transform",
            `translate(${(col + col % 2) * cell.width} ${(row + row % 2) * cell.height}) scale(${col % 2 ? -1 : 1} ${row % 2 ? -1 : 1})`
          ), group.setAttribute("clip-path", `url(#${clip.id})`);
          let image = imageRectFromCrop(
            { x: 0, y: 0, width: cell.width, height: cell.height },
            crop
          );
          appendImage(group, image.x, image.y, image.width, image.height), pattern.append(group);
        }
      pattern.dataset.ready = "true";
    }, size = source.width && source.height ? { width: source.width, height: source.height } : getCachedNativeImageSize(source.url);
    size ? paint(size) : probeNativeImageSize(source.url).then(paint);
  } else {
    pattern.setAttribute("width", String(context.width)), pattern.setAttribute("height", String(context.height)), pattern.setAttribute("patternContentUnits", "objectBoundingBox");
    let insets = fill.layout?.fillRect ?? { l: 0, t: 0, r: 0, b: 0 }, frame = {
      x: insets.l,
      y: insets.t,
      width: 1 - insets.l - insets.r,
      height: 1 - insets.t - insets.b
    };
    if (frame.width <= 0 || frame.height <= 0)
      unapplied.push("invalid-fillRect"), pattern.dataset.unapplied = "invalid-fillRect";
    else {
      let rect = imageRectFromCrop(frame, crop), clip = doc.createElementNS(NS4, "clipPath");
      clip.id = `office-picture-clip-${++serial2}`, clip.setAttribute("clipPathUnits", "userSpaceOnUse");
      let box = doc.createElementNS(NS4, "rect");
      for (let [key, value] of Object.entries(frame)) box.setAttribute(key, String(value));
      clip.append(box), defs.append(clip);
      let group = doc.createElementNS(NS4, "g");
      group.setAttribute("clip-path", `url(#${clip.id})`), appendImage(group, rect.x, rect.y, rect.width, rect.height), pattern.append(group);
    }
  }
  return defs.append(pattern), {
    paint: `url(#${pattern.id})`,
    unapplied,
    ...effects.approximated?.length ? { approximated: effects.approximated } : {}
  };
}

export { cachedPicturePixels, needsPicturePixels, pictureEffectFilter, picturePaint, probePicturePixels };
