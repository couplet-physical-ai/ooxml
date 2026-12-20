import { CAMERA_PRESET_MAP, getCameraHomography, isIdentityHomography, DEFAULT_CUSTOM_REF_PX } from 'ooxml-core/drawingml';

// src/pptx/render/visual-3d-bevel-light.ts
var DIRECTION_ANGLE = {
  t: 0,
  tr: 45,
  r: 90,
  br: 135,
  b: 180,
  bl: 225,
  l: 270,
  tl: 315
}, CARDINAL_VECTORS = {
  0: { dx: 0, dy: -1 },
  // t
  90: { dx: 1, dy: 0 },
  // r
  180: { dx: 0, dy: 1 },
  // b
  270: { dx: -1, dy: 0 }
  // l
};
function getBevelHighlightDirection(lightRigDirection) {
  if (!lightRigDirection)
    return { dx: -1, dy: -1 };
  let angle = DIRECTION_ANGLE[lightRigDirection];
  if (angle === void 0)
    return { dx: -1, dy: -1 };
  let bucket = Math.floor(angle / 90) * 90;
  return CARDINAL_VECTORS[bucket] ?? { dx: -1, dy: -1 };
}
function isBevelProfileInverted(bevelType) {
  return bevelType === "softRound";
}

// src/pptx/render/visual-3d-bevel-lighting-profile.ts
var BEVEL_PROFILE_HEIGHT_MAP = {
  circle: { blurFactor: 0.35, surfaceScaleFactor: 0.65, measuredUniform: false },
  convex: {
    blurFactor: 0.18,
    morphologyFactor: 0.4,
    surfaceScaleFactor: 0.2,
    measuredUniform: false
  },
  softRound: {
    blurFactor: 0.25,
    morphologyFactor: 0.4,
    surfaceScaleFactor: 0.65,
    measuredUniform: false
  },
  relaxedInset: {
    blurFactor: 0.35,
    morphologyFactor: 0.5,
    surfaceScaleFactor: 1.5,
    measuredUniform: false,
    // Normalised (0-1) directly from the pinned 24pt COM cross-section
    // curve (`visual-3d-bevel-lighting-tables.test.ts`'s
    // `MEASURED_24PT_CURVES.relaxedInset`, brightness 113.0/135.7/139.0/
    // 137.0/60.0/85.3/126.3/133.0/133.0/133.0): peaks at stop 2, troughs at
    // stop 4, recovers to flat by stop 6. See `heightTransferTable`'s doc
    // comment.
    heightTransferTable: [0.671, 0.958, 1, 0.975, 0, 0.32, 0.839, 0.924, 0.924, 0.924]
  },
  divot: { blurFactor: 0.18, surfaceScaleFactor: 0.5, measuredUniform: false },
  angle: {
    blurFactor: 0.35,
    morphologyFactor: 0.4,
    surfaceScaleFactor: 0.35,
    measuredUniform: false
  },
  cross: {
    blurFactor: 0.12,
    morphologyFactor: 0.18,
    surfaceScaleFactor: 0.2,
    measuredUniform: false
  },
  coolSlant: {
    blurFactor: 0.25,
    morphologyFactor: 0.06,
    surfaceScaleFactor: 0.5,
    measuredUniform: false
  },
  riblet: {
    blurFactor: 0.25,
    surfaceScaleFactor: 0.5,
    measuredUniform: false
  },
  artDeco: {
    blurFactor: 0.18,
    morphologyFactor: 0.32,
    surfaceScaleFactor: 0.35,
    measuredUniform: false
  },
  // `relaxedInset`/`slope`/`hardEdge` (see this table's doc comment): COM
  // measured a genuine BRIGHT-BUMP-THEN-DARK-TROUGH double transition for
  // all three, which the blur(+erode) ramp's ORIGINAL 3 factors alone cannot
  // reproduce (its height field has one bell-shaped slope lobe, so the
  // diffuse/specular response can only rise-then-settle, never
  // rise-then-undershoot-then-settle). These 3 factors are kept as the
  // closest achievable fit for the underlying ramp's width/crispness; each
  // profile's `heightTransferTable` (see that field's doc comment) supplies
  // the actual non-monotonic double transition on top of that ramp.
  slope: {
    blurFactor: 0.55,
    morphologyFactor: 0.5,
    surfaceScaleFactor: 1.5,
    measuredUniform: true,
    // Normalised from `MEASURED_24PT_CURVES.slope` (114.0/134.7/133.3/
    // 133.0/91.7/110.0/96.0/133.0/133.0/133.0): peaks at stop 1, dips at
    // stop 4, a second shallower dip at stop 6, recovers by stop 7.
    heightTransferTable: [0.519, 1, 0.967, 0.96, 0, 0.426, 0.1, 0.96, 0.96, 0.96]
  },
  hardEdge: {
    blurFactor: 0.55,
    morphologyFactor: 0.5,
    surfaceScaleFactor: 1.5,
    measuredUniform: true,
    // Normalised from `MEASURED_24PT_CURVES.hardEdge` (111.7/135.0/133.0/
    // 133.0/102.7/104.0/128.3/133.0/133.0/133.0): peaks at stop 1, troughs
    // at stop 4, recovers by stop 6.
    heightTransferTable: [0.279, 1, 0.938, 0.938, 0, 0.04, 0.793, 0.938, 0.938, 0.938]
  }
}, DEFAULT_HEIGHT_MAP = {
  blurFactor: 0.4,
  surfaceScaleFactor: 0.8,
  measuredUniform: false
};
function getBevelProfileHeightMap(bevelType) {
  return (Object.hasOwn(BEVEL_PROFILE_HEIGHT_MAP, bevelType) ? BEVEL_PROFILE_HEIGHT_MAP[bevelType] : void 0) ?? DEFAULT_HEIGHT_MAP;
}

// src/pptx/render/visual-3d-bevel-lighting-material.ts
var white = "#ffffff", MATERIAL_LIGHTING = {
  matte: {
    diffuseConstant: 0.9,
    specularConstant: 0.02,
    specularExponent: 4,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  warmMatte: {
    diffuseConstant: 0.9,
    specularConstant: 0.03,
    specularExponent: 4,
    lightingColor: "#fff4e6",
    surfaceScaleMultiplier: 1
  },
  powder: {
    diffuseConstant: 0.85,
    specularConstant: 0.02,
    specularExponent: 4,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  translucentPowder: {
    diffuseConstant: 0.8,
    specularConstant: 0.08,
    specularExponent: 6,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  plastic: {
    diffuseConstant: 0.85,
    specularConstant: 0.35,
    specularExponent: 12,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  clear: {
    diffuseConstant: 0.7,
    specularConstant: 0.45,
    specularExponent: 16,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  softEdge: {
    diffuseConstant: 0.85,
    specularConstant: 0.15,
    specularExponent: 8,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  dkEdge: {
    diffuseConstant: 0.75,
    specularConstant: 0.2,
    specularExponent: 14,
    lightingColor: "#f0f0f0",
    surfaceScaleMultiplier: 1
  },
  softmetal: {
    diffuseConstant: 0.65,
    specularConstant: 0.6,
    specularExponent: 16,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  // Re-calibrated (2026-09, manual coordinate search evaluated against the
  // real render-vs-COM pipeline used throughout this module, all 4
  // `a:lightRig/@dir` values): the previous (diffuseConstant 0.55,
  // specularConstant 0.9, specularExponent 28, surfaceScaleMultiplier
  // implicitly 1) combination regressed `circle` specifically (54.9 ->
  // 80.1 mean error). This combination (surfaceScaleMultiplier 0.35,
  // diffuseConstant raised to 0.75) VERIFIED to bring `angle`, `hardEdge`
  // and `softRound` at or below the box-shadow baseline in EVERY direction
  // (`angle`: baseline ~70, now ~19-27; `hardEdge`: baseline ~69.5, now 44;
  // `softRound`: baseline ~50, now 6.5-19). `circle` alone could NOT be
  // brought below baseline with any tested combination of these four
  // MATERIAL parameters (tried down to `surfaceScaleMultiplier` 0.15 and up
  // to 2.5) against the then-current (ECMA-376-reasoned) profile table, and
  // was routed to the legacy `box-shadow` model instead of shipping a
  // regression. SUPERSEDED 2026-09: re-fitting the PROFILE table's own
  // `circle` entry against real COM data (a change orthogonal to these
  // material constants) resolved it without touching the numbers below; see
  // this file's module doc comment and `visual-3d-bevel-lighting-routing
  // .ts`.
  //
  // A SEPARATE, more severe issue was found (2026-09, while attempting an
  // ambient/wrap-term fix for the `circle` routing above) that this
  // calibration was never tested against: `specularConstant: 0.9` combined
  // with `specularExponent: 24` was tuned against `threePt` at its OLD
  // (pre-COM-calibration) `elevationDeg` of 45. `LIGHT_RIG_LIGHTING`'s real
  // per-rig COM campaign now measures `threePt` at `elevationDeg: 74`, and
  // several other rigs (`contrasting`, the `flat`/`legacyFlat*` family) sit
  // at 90. `feSpecularLighting`'s hot-spot brightness at a FLAT height-map
  // region (i.e. the shape's plain, non-bevelled interior, not just the
  // bevel band: N = (0,0,1) there regardless of `a:bevelT/@prst`, so this
  // is independent of bevel PROFILE) is `specularConstant *
  // max(0, N.H)^specularExponent`; solving that formula directly (not
  // rendered, the closed form) gives 0.135 at elevation 45 (small, as the
  // original calibration assumed) but 0.71 at elevation 74 and 0.9 (the
  // full `specularConstant`, N.H=1 exactly) at elevation 90 - confirmed by
  // actually rendering the real filter chain (a pure-SVG render matching
  // `resolveLayer`'s output byte-for-byte): a `metal`/`circle` square under
  // `threePt` now samples FULLY SATURATED (255,255,255) at its edge bands
  // AND its flat center alike, not just a shadow-side clamp. This means the
  // `circle`-only routing above no longer isolates the real defect for
  // these rigs: the whole shape washes out, so an ambient/wrap term on the
  // diffuse layer (which only helps the shadow-clamp problem) would not by
  // itself bring metal back under the box-shadow baseline. This is a
  // STRUCTURAL gap (this filter drives diffuse falloff and the specular
  // hot-spot from the SAME `feDistantLight` elevation, but a coupling this
  // codebase's simplified model never validated), not specific to `circle`
  // or to this pass's elevation recalibration (`flat`'s elevationDeg was
  // already ~90 before this campaign, so the same saturation already
  // existed for `metal` under the `flat` rig family; the campaign only
  // widened which rigs trigger it, by correcting `threePt`/`contrasting`
  // toward their real measured values). Re-tuning `specularConstant`/
  // `specularExponent` (or decoupling a separate specular elevation from
  // the diffuse one) needs its own COM campaign and was NOT done here; see
  // `docs/guide/limitations.md`.
  // RESOLVED (2026-09-24): the structural "same feDistantLight elevation
  // drives diffuse falloff AND the specular hot-spot" coupling described
  // above is fixed by `specularElevationCapDeg` (see `MaterialLighting`'s
  // doc comment): `Math.min(rigElevationDeg, 45)` bounds the SPECULAR
  // light's own elevation, leaving diffuse shading (and every low-elevation
  // rig, which is already below the cap) untouched. A joint coordinate
  // search of `specularElevationCapDeg`/`specularConstant`/
  // `specularExponent` (surfaceScaleMultiplier held fixed at 0.35, since
  // lowering it flattens the DIFFUSE band too and was a different, already
  // separately-calibrated defect) against real COM ground truth (`Slide
  // .Export`, mid-grey square, 24pt bevel, headless-Chromium rasterisation
  // of the ACTUAL filter chain, same pipeline as this module's other
  // campaigns) - 134 conditions: all 8 `com-main`-campaign rigs x 12
  // profiles, plus all 19 `com-rigs`-campaign rigs x `circle`/`angle`, all
  // `dir="t"`, full 96-sample cross-section MAE (not just the 2-edge-point
  // sample the earlier campaigns used, which cannot see this
  // flat-interior defect) - found specularConstant 0.5/specularExponent
  // 16/cap 45deg: mean absolute error (0-255) fell from 75.0 (the previous,
  // coupled-elevation constants) to 36.4 on this set, driven mostly by the
  // flat-interior term (centerAE 89.2 -> 20.4). The two previously-tried
  // remediations documented in `visual-3d-bevel-lighting.ts`'s module doc
  // (a FIXED specular elevation with the OLD specularConstant/Exponent, and
  // specular-band masking) are superseded by this cap + re-fit; see that
  // module's doc for their numbers. Every OTHER material is a structural
  // no-op (no `specularElevationCapDeg`), so this cannot regress them.
  metal: {
    diffuseConstant: 0.75,
    specularConstant: 0.5,
    specularExponent: 16,
    lightingColor: white,
    surfaceScaleMultiplier: 0.35,
    specularElevationCapDeg: 45
  },
  flat: {
    diffuseConstant: 0.9,
    specularConstant: 0,
    specularExponent: 1,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  legacyMatte: {
    diffuseConstant: 0.88,
    specularConstant: 0.02,
    specularExponent: 4,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  legacyPlastic: {
    diffuseConstant: 0.82,
    specularConstant: 0.3,
    specularExponent: 10,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  },
  // Not independently calibrated; positioned near the calibrated `metal`
  // entry (same category) rather than the pre-calibration guess.
  legacyMetal: {
    diffuseConstant: 0.7,
    specularConstant: 0.8,
    specularExponent: 22,
    lightingColor: white,
    surfaceScaleMultiplier: 0.45
  },
  legacyWireframe: {
    diffuseConstant: 0.9,
    specularConstant: 0.05,
    specularExponent: 6,
    lightingColor: white,
    surfaceScaleMultiplier: 1
  }
}, DEFAULT_MATERIAL = "warmMatte";
function getMaterialLighting(material) {
  let key = material !== void 0 && Object.hasOwn(MATERIAL_LIGHTING, material) ? material : DEFAULT_MATERIAL;
  return MATERIAL_LIGHTING[key];
}

// src/pptx/render/visual-3d-bevel-lighting-tables.ts
var LIGHT_RIG_LIGHTING = {
  flat: { elevationDeg: 90, specularSharpness: 0.3 },
  legacyFlat1: { elevationDeg: 90, specularSharpness: 0.3 },
  legacyFlat2: { elevationDeg: 77, specularSharpness: 0.3 },
  legacyFlat3: { elevationDeg: 90, specularSharpness: 0.3 },
  legacyFlat4: { elevationDeg: 77, specularSharpness: 0.3, invertedDirection: true },
  harsh: { elevationDeg: 89, specularSharpness: 1.6, invertedDirection: true },
  contrasting: { elevationDeg: 90, specularSharpness: 1.5 },
  legacyHarsh1: { elevationDeg: 90, specularSharpness: 1.5 },
  legacyHarsh2: { elevationDeg: 73, specularSharpness: 1.4 },
  legacyHarsh3: { elevationDeg: 90, specularSharpness: 1.5 },
  legacyHarsh4: { elevationDeg: 73, specularSharpness: 1.4, invertedDirection: true },
  soft: { elevationDeg: 77, specularSharpness: 0.6 },
  flood: { elevationDeg: 85, specularSharpness: 0.7 },
  glow: { elevationDeg: 90, specularSharpness: 0.5 },
  brightRoom: { elevationDeg: 90, specularSharpness: 0.65 },
  morning: { elevationDeg: 54, specularSharpness: 0.75, invertedDirection: true },
  sunrise: { elevationDeg: 59, specularSharpness: 0.8, invertedDirection: true },
  sunset: { elevationDeg: 64, specularSharpness: 0.8, invertedDirection: true },
  chilly: { elevationDeg: 62, specularSharpness: 0.6, invertedDirection: true },
  freezing: { elevationDeg: 62, specularSharpness: 0.6, invertedDirection: true },
  threePt: { elevationDeg: 74, specularSharpness: 1 },
  balanced: { elevationDeg: 88, specularSharpness: 0.95, invertedDirection: true },
  twoPt: { elevationDeg: 79, specularSharpness: 1, invertedDirection: true },
  legacyNormal1: { elevationDeg: 90, specularSharpness: 1 },
  legacyNormal2: { elevationDeg: 75, specularSharpness: 1 },
  legacyNormal3: { elevationDeg: 90, specularSharpness: 1 },
  legacyNormal4: { elevationDeg: 75, specularSharpness: 1, invertedDirection: true }
}, DEFAULT_LIGHT_RIG = { elevationDeg: 45, specularSharpness: 1 };
function getLightRigLighting(rigType) {
  return rigType ? (Object.hasOwn(LIGHT_RIG_LIGHTING, rigType) ? LIGHT_RIG_LIGHTING[rigType] : void 0) ?? DEFAULT_LIGHT_RIG : DEFAULT_LIGHT_RIG;
}

// src/pptx/render/visual-3d-bevel-lighting-layer.ts
var normalizeDeg = (deg) => (deg % 360 + 360) % 360;
function resolveAzimuthDeg(bevelType, lightRigDirection, isBottom, rigInverted) {
  let vector = getBevelHighlightDirection(lightRigDirection), sign = (isBevelProfileInverted(bevelType) ? -1 : 1) * (isBottom ? -1 : 1) * (rigInverted ? -1 : 1), dx = sign * vector.dx, dy = sign * vector.dy;
  return normalizeDeg(Math.atan2(dy, dx) * 180 / Math.PI);
}
function resolveLayer(index, bevelType, widthEmu, heightEmu, isBottom, scene, material) {
  let bWpx = widthEmu ? Math.max(1, Math.round(widthEmu / 9525)) : 3, bHpx = heightEmu ? Math.max(1, Math.round(heightEmu / 9525)) : 3, avgDim = (bWpx + bHpx) / 2, heightMap = getBevelProfileHeightMap(bevelType), rig = getLightRigLighting(scene?.lightRigType), mat = getMaterialLighting(material);
  return {
    index,
    blurStdDev: Math.max(0.5, avgDim * heightMap.blurFactor),
    morphologyRadius: heightMap.morphologyFactor !== void 0 ? Math.max(0.3, avgDim * heightMap.morphologyFactor) : void 0,
    heightTransferTable: heightMap.heightTransferTable,
    surfaceScale: Math.max(
      0.5,
      avgDim * heightMap.surfaceScaleFactor * (isBottom ? 0.8 : 1) * mat.surfaceScaleMultiplier
    ),
    azimuthDeg: resolveAzimuthDeg(
      bevelType,
      scene?.lightRigDirection,
      isBottom,
      !!rig.invertedDirection
    ),
    elevationDeg: rig.elevationDeg,
    specularElevationDeg: mat.specularElevationCapDeg !== void 0 ? Math.min(rig.elevationDeg, mat.specularElevationCapDeg) : rig.elevationDeg,
    diffuseConstant: mat.diffuseConstant,
    specularConstant: Math.min(1.2, mat.specularConstant * Math.sqrt(rig.specularSharpness)),
    specularExponent: Math.max(1, Math.round(mat.specularExponent * rig.specularSharpness)),
    lightingColor: mat.lightingColor
  };
}

// src/pptx/render/visual-3d-bevel-lighting-routing.ts
var LEGACY_BEVEL_ROUTING = /* @__PURE__ */ new Set();
function isRoutedToLegacyBevelShadow(material, profile) {
  return !!material && LEGACY_BEVEL_ROUTING.has(`${material}|${profile}`);
}

// src/pptx/render/svg-id.ts
var SVG_ID_UNSAFE = /[^A-Za-z0-9.-]/gu;
function svgIdToken(value) {
  return value.replace(SVG_ID_UNSAFE, (char) => `_${char.codePointAt(0).toString(16)}_`);
}

// src/pptx/render/svg-attr-escape.ts
function escapeSvgAttr(value) {
  return String(value).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// src/pptx/render/visual-3d-bevel-lighting.ts
function renderLayerPrimitives(layer, graphicIn, isLast) {
  let i = layer.index, heightIn = `bevelBlur${i}`, parts = [
    `<feGaussianBlur in="SourceAlpha" stdDeviation="${layer.blurStdDev.toFixed(2)}" result="${heightIn}"/>`
  ], heightResult = heightIn;
  if (layer.morphologyRadius !== void 0 && (heightResult = `bevelHeight${i}`, parts.push(
    `<feMorphology in="${heightIn}" operator="erode" radius="${layer.morphologyRadius.toFixed(2)}" result="${heightResult}"/>`
  )), layer.heightTransferTable && layer.heightTransferTable.length > 0) {
    let shapedResult = `bevelShaped${i}`, tableValues = layer.heightTransferTable.map((v) => v.toFixed(3)).join(" ");
    parts.push(
      `<feComponentTransfer in="${heightResult}" result="${shapedResult}"><feFuncA type="table" tableValues="${tableValues}"/></feComponentTransfer>`
    ), heightResult = shapedResult;
  }
  let diffuseLight = `<feDistantLight azimuth="${layer.azimuthDeg.toFixed(1)}" elevation="${layer.elevationDeg.toFixed(1)}"/>`, specularLight = `<feDistantLight azimuth="${layer.azimuthDeg.toFixed(1)}" elevation="${layer.specularElevationDeg.toFixed(1)}"/>`;
  parts.push(
    `<feDiffuseLighting in="${heightResult}" surfaceScale="${layer.surfaceScale.toFixed(2)}" diffuseConstant="${layer.diffuseConstant}" lighting-color="${layer.lightingColor}" result="diffuse${i}">${diffuseLight}</feDiffuseLighting>`,
    `<feComposite in="diffuse${i}" in2="SourceAlpha" operator="in" result="diffuseClip${i}"/>`,
    `<feBlend in="${graphicIn}" in2="diffuseClip${i}" mode="multiply" result="afterDiffuse${i}"/>`,
    `<feSpecularLighting in="${heightResult}" surfaceScale="${layer.surfaceScale.toFixed(2)}" specularConstant="${layer.specularConstant.toFixed(3)}" specularExponent="${layer.specularExponent}" lighting-color="${layer.lightingColor}" result="specular${i}">${specularLight}</feSpecularLighting>`,
    `<feComposite in="specular${i}" in2="SourceAlpha" operator="in" result="specularClip${i}"/>`
  );
  let outAttr = isLast ? "" : ` result="afterSpecular${i}"`;
  return parts.push(`<feBlend in="afterDiffuse${i}" in2="specularClip${i}" mode="screen"${outAttr}/>`), parts.join("");
}
function getBevelLightingFilterId(elementId) {
  return `bevel-light-${svgIdToken(elementId)}`;
}
function getBevelLightingFilterMarkup(elementId, shape3d, scene3d) {
  if (!shape3d)
    return;
  let hasTop = !!(shape3d.bevelTopType && shape3d.bevelTopType !== "none"), hasBottom = !!(shape3d.bevelBottomType && shape3d.bevelBottomType !== "none");
  if (!hasTop && !hasBottom)
    return;
  let topRouted = hasTop && isRoutedToLegacyBevelShadow(shape3d.presetMaterial, shape3d.bevelTopType), bottomRouted = hasBottom && isRoutedToLegacyBevelShadow(shape3d.presetMaterial, shape3d.bevelBottomType);
  if (topRouted || bottomRouted)
    return;
  let layers = [];
  hasTop && shape3d.bevelTopType && layers.push(
    resolveLayer(
      layers.length,
      shape3d.bevelTopType,
      shape3d.bevelTopWidth,
      shape3d.bevelTopHeight,
      false,
      scene3d,
      shape3d.presetMaterial
    )
  ), hasBottom && shape3d.bevelBottomType && layers.push(
    resolveLayer(
      layers.length,
      shape3d.bevelBottomType,
      shape3d.bevelBottomWidth,
      shape3d.bevelBottomHeight,
      true,
      scene3d,
      shape3d.presetMaterial
    )
  );
  let graphicIn = "SourceGraphic", primitives = layers.map((layer, idx) => {
    let isLast = idx === layers.length - 1, markup = renderLayerPrimitives(layer, graphicIn, isLast);
    return graphicIn = `afterSpecular${layer.index}`, markup;
  }).join(""), id = getBevelLightingFilterId(elementId), filterMarkup = `<filter id="${escapeSvgAttr(id)}" x="-30%" y="-30%" width="160%" height="160%" color-interpolation-filters="sRGB">${primitives}</filter>`;
  return { id, cssReference: `url(#${id})`, filterMarkup };
}

// src/pptx/render/visual-3d-camera-fov.ts
function fovFromRefPx(refPx) {
  return 2 * Math.atan(300 / 2 / refPx);
}
function applyZoomToFov(fovRad, zoom) {
  return !zoom || zoom <= 0 || zoom === 1 ? fovRad : 2 * Math.atan(Math.tan(fovRad / 2) / zoom);
}
function fovToPerspectivePx(fovRad, sizePx) {
  return sizePx / 2 / Math.tan(fovRad / 2);
}
function resolveSizePx(elementSize) {
  return elementSize ? Math.max(elementSize.width, elementSize.height) : 300;
}
function homographyToMatrix3d(hUnit, width, height) {
  let w = width || 1, h = height || 1, [h11, h12, h13, h21, h22, h23, h31, h32, h33] = hUnit, a11 = h11, a12 = h12 * (w / h), a13 = h13 * w, a21 = h21 * (h / w), a22 = h22, a23 = h23 * h, a31 = h31 / w, a32 = h32 / h;
  return `matrix3d(${[a11, a21, 0, a31, a12, a22, 0, a32, 0, 0, 1, 0, a13, a23, 0, h33].map((n) => Number(n.toFixed(6))).join(", ")})`;
}

// src/pptx/render/visual-3d-camera-homography-math.ts
function unitSquareToQuadHomography(d00, d10, d01, d11) {
  let dx1 = d10.x - d11.x, dx2 = d01.x - d11.x, dx3 = d00.x - d10.x + d11.x - d01.x, dy1 = d10.y - d11.y, dy2 = d01.y - d11.y, dy3 = d00.y - d10.y + d11.y - d01.y, denom = dx1 * dy2 - dx2 * dy1, g = 0, h = 0;
  denom !== 0 && (g = (dx3 * dy2 - dx2 * dy3) / denom || 0, h = (dx1 * dy3 - dx3 * dy1) / denom || 0);
  let a = d10.x - d00.x + g * d10.x, b = d01.x - d00.x + h * d01.x, c = d00.x, d = d10.y - d00.y + g * d10.y, e = d01.y - d00.y + h * d01.y, f = d00.y;
  return [a, b, c, d, e, f, g, h, 1];
}

// src/pptx/render/visual-3d-camera-parametric.ts
function rotate2d(p, angle) {
  if (angle === 0)
    return p;
  let c = Math.cos(angle), s = Math.sin(angle);
  return { x: p.x * c - p.y * s, y: p.x * s + p.y * c };
}
function projectCorner(localX, localY, params) {
  let x = localX * Math.cos(params.lonRad), y = localY * Math.cos(params.latRad) - localX * Math.sin(params.latRad) * Math.sin(params.lonRad);
  return rotate2d({ x, y }, params.revRad);
}
function computeParametricCameraHomography(params) {
  let toLocal = (u, v) => [u - 0.5, 0.5 - v], toDest = (u, v) => {
    let [lx, ly] = toLocal(u, v), projected = projectCorner(lx, ly, params);
    return { x: 0.5 + projected.x, y: 0.5 - projected.y };
  };
  return unitSquareToQuadHomography(toDest(0, 0), toDest(1, 0), toDest(0, 1), toDest(1, 1));
}
function sixtyThousandthsDegToRad(value) {
  return value ? value / 6e4 * (Math.PI / 180) : 0;
}

// src/pptx/render/visual-3d-panel-sides-perspective.ts
var NO_PANELS = {
  showTop: false,
  showBottom: false,
  showLeft: false,
  showRight: false
};
function panelSidesFromHomography(h) {
  let [, h12, , h21, , , h31, h32] = h, EPS = 1e-3, TIEBREAK = 0.01, xTerm = h31 - TIEBREAK * h21, yTerm = h32 - TIEBREAK * h12;
  return {
    showLeft: xTerm > EPS,
    showRight: xTerm < -EPS,
    showTop: yTerm > EPS,
    showBottom: yTerm < -EPS
  };
}
var MEASURED_PERSPECTIVE_PANEL_SIDES = {
  perspectiveFront: NO_PANELS,
  perspectiveLeft: NO_PANELS,
  perspectiveRight: NO_PANELS,
  perspectiveAbove: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  perspectiveBelow: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  perspectiveAboveLeftFacing: {
    showTop: true,
    showBottom: false,
    showLeft: false,
    showRight: false
  },
  perspectiveAboveRightFacing: {
    showTop: true,
    showBottom: false,
    showLeft: true,
    showRight: false
  },
  perspectiveContrastingLeftFacing: {
    showTop: true,
    showBottom: false,
    showLeft: false,
    showRight: false
  },
  perspectiveContrastingRightFacing: {
    showTop: true,
    showBottom: false,
    showLeft: true,
    showRight: false
  },
  perspectiveHeroicLeftFacing: {
    showTop: false,
    showBottom: true,
    showLeft: false,
    showRight: false
  },
  perspectiveHeroicRightFacing: {
    showTop: false,
    showBottom: true,
    showLeft: false,
    showRight: false
  },
  perspectiveHeroicExtremeLeftFacing: NO_PANELS,
  perspectiveHeroicExtremeRightFacing: {
    showTop: false,
    showBottom: false,
    showLeft: true,
    showRight: false
  },
  perspectiveRelaxed: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  perspectiveRelaxedModerately: {
    showTop: false,
    showBottom: true,
    showLeft: false,
    showRight: false
  }
};

// src/pptx/render/visual-3d-panel-sides.ts
var NO_PANELS2 = {
  showTop: false,
  showBottom: false,
  showLeft: false,
  showRight: false
};
var MEASURED_ISOMETRIC_PANEL_SIDES = {
  isometricLeftDown: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  isometricRightUp: { showTop: true, showBottom: false, showLeft: true, showRight: false },
  isometricLeftUp: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricRightDown: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricTopUp: { showTop: false, showBottom: false, showLeft: false, showRight: true },
  isometricTopDown: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricBottomUp: { showTop: false, showBottom: false, showLeft: true, showRight: false },
  isometricBottomDown: { showTop: true, showBottom: false, showLeft: true, showRight: false },
  isometricOffAxis1Left: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  isometricOffAxis1Right: { showTop: true, showBottom: false, showLeft: true, showRight: false },
  isometricOffAxis1Top: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricOffAxis2Left: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  isometricOffAxis2Right: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  isometricOffAxis2Top: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricOffAxis3Left: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricOffAxis3Right: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricOffAxis3Bottom: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  isometricOffAxis4Left: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  isometricOffAxis4Right: { showTop: false, showBottom: true, showLeft: true, showRight: false },
  isometricOffAxis4Bottom: { showTop: true, showBottom: false, showLeft: false, showRight: false }
}, OBLIQUE_DIRECTION_PANEL_SIDES = {
  Front: NO_PANELS2,
  TopLeft: { showTop: true, showBottom: false, showLeft: true, showRight: false },
  Top: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  TopRight: { showTop: true, showBottom: false, showLeft: false, showRight: false },
  Left: NO_PANELS2,
  Right: NO_PANELS2,
  BottomLeft: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  Bottom: { showTop: false, showBottom: true, showLeft: false, showRight: false },
  BottomRight: { showTop: false, showBottom: true, showLeft: false, showRight: false }
};
function getObliqueDirectionSuffix(preset) {
  if (preset === "orthographicFront")
    return "Front";
  for (let prefix of ["legacyPerspective", "legacyOblique", "oblique"])
    if (preset.startsWith(prefix)) {
      let suffix = preset.slice(prefix.length);
      return suffix.length > 0 ? suffix : "Front";
    }
}
function resolvePanelSides(preset, homography) {
  if (!preset)
    return;
  let isometricSides = Object.hasOwn(MEASURED_ISOMETRIC_PANEL_SIDES, preset) ? MEASURED_ISOMETRIC_PANEL_SIDES[preset] : void 0;
  if (isometricSides)
    return isometricSides;
  let obliqueSuffix = getObliqueDirectionSuffix(preset);
  if (obliqueSuffix !== void 0)
    return Object.hasOwn(OBLIQUE_DIRECTION_PANEL_SIDES, obliqueSuffix) ? OBLIQUE_DIRECTION_PANEL_SIDES[obliqueSuffix] : void 0;
  let perspectiveSides = Object.hasOwn(MEASURED_PERSPECTIVE_PANEL_SIDES, preset) ? MEASURED_PERSPECTIVE_PANEL_SIDES[preset] : void 0;
  if (perspectiveSides)
    return perspectiveSides;
  if (homography)
    return panelSidesFromHomography(homography);
}

// src/pptx/render/visual-3d-camera-override.ts
function resolveExplicitOverrideCameraTransform(scene3d, preset, elementSize, panelHintRotateX, panelHintRotateY) {
  let explicitOverrideFovRad = scene3d.cameraFieldOfView && scene3d.cameraFieldOfView > 0 ? scene3d.cameraFieldOfView / 6e4 * (Math.PI / 180) : preset?.perspectiveRefPx !== void 0 ? fovFromRefPx(preset.perspectiveRefPx) : fovFromRefPx(DEFAULT_CUSTOM_REF_PX), hUnit = computeParametricCameraHomography({
    latRad: sixtyThousandthsDegToRad(scene3d.cameraRotX),
    lonRad: sixtyThousandthsDegToRad(scene3d.cameraRotY),
    revRad: sixtyThousandthsDegToRad(scene3d.cameraRotZ),
    fovRad: applyZoomToFov(explicitOverrideFovRad, scene3d.cameraZoom)
  }), panelSides = panelSidesFromHomography(hUnit), size = elementSize ?? { width: 300, height: 300 };
  return {
    matrix3d: homographyToMatrix3d(hUnit, size.width, size.height),
    transformOrigin: "0 0",
    rotateX: scene3d.cameraRotX ? -(scene3d.cameraRotX / 6e4) : panelHintRotateX,
    rotateY: scene3d.cameraRotY ? scene3d.cameraRotY / 6e4 : panelHintRotateY,
    rotateZ: 0,
    panelSides
  };
}

// src/pptx/render/visual-3d-camera.ts
function getCameraTransform(scene3d, elementSize) {
  if (!scene3d)
    return { rotateX: 0, rotateY: 0, rotateZ: 0 };
  let preset = scene3d.cameraPreset ? CAMERA_PRESET_MAP[scene3d.cameraPreset] : void 0, panelHintRotateX = preset?.rotateX ?? 0, panelHintRotateY = preset?.rotateY ?? 0;
  if (!!(scene3d.cameraRotX || scene3d.cameraRotY || scene3d.cameraRotZ || scene3d.cameraFieldOfView || scene3d.cameraZoom))
    return resolveExplicitOverrideCameraTransform(
      scene3d,
      preset,
      elementSize,
      panelHintRotateX,
      panelHintRotateY
    );
  {
    let hUnit = getCameraHomography(scene3d.cameraPreset), panelSides = resolvePanelSides(scene3d.cameraPreset, hUnit);
    if (hUnit && isIdentityHomography(hUnit))
      return {
        cameraFlatFace: true,
        rotateX: panelHintRotateX,
        rotateY: panelHintRotateY,
        rotateZ: 0,
        panelSides
      };
    if (hUnit) {
      let size = elementSize ?? { width: 300, height: 300 };
      return {
        matrix3d: homographyToMatrix3d(hUnit, size.width, size.height),
        transformOrigin: "0 0",
        rotateX: panelHintRotateX,
        rotateY: panelHintRotateY,
        rotateZ: 0,
        panelSides
      };
    }
  }
  let rotateX = preset?.rotateX ?? 0, rotateY = preset?.rotateY ?? 0, rotateZ = preset?.rotateZ ?? 0;
  scene3d.cameraRotX && (rotateX = -(scene3d.cameraRotX / 6e4)), scene3d.cameraRotY && (rotateY = scene3d.cameraRotY / 6e4), scene3d.cameraRotZ && (rotateZ = scene3d.cameraRotZ / 6e4);
  let hasRotation = rotateX !== 0 || rotateY !== 0 || rotateZ !== 0, fovRad = scene3d.cameraFieldOfView && scene3d.cameraFieldOfView > 0 ? scene3d.cameraFieldOfView / 6e4 * (Math.PI / 180) : void 0;
  fovRad === void 0 && preset?.perspectiveRefPx !== void 0 && (fovRad = fovFromRefPx(preset.perspectiveRefPx)), fovRad === void 0 && !preset && hasRotation && (fovRad = fovFromRefPx(DEFAULT_CUSTOM_REF_PX));
  let perspective;
  if (fovRad !== void 0) {
    let effectiveFov = applyZoomToFov(fovRad, scene3d.cameraZoom);
    perspective = `${Math.round(fovToPerspectivePx(effectiveFov, resolveSizePx(elementSize)))}px`;
  }
  let perspectiveOrigin = preset?.perspectiveOriginXPct !== void 0 && preset?.perspectiveOriginYPct !== void 0 ? `${preset.perspectiveOriginXPct}% ${preset.perspectiveOriginYPct}%` : void 0;
  return { perspective, perspectiveOrigin, rotateX, rotateY, rotateZ };
}

export { getBevelLightingFilterMarkup, getCameraTransform };
