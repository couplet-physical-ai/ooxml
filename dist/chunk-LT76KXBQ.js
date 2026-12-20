import { createReferenceTextMeasurer } from './chunk-NAKEBNZ7.js';
import { setVisioTextMeasurer } from 'ooxml-core/visio';

var PROBE_PX = 1e3, PROBE = "mmmmmmmmmmlliWW@#0123456789", GENERIC = ["monospace", "serif"], measureFont = (family, bold, italic, fallback, px = PROBE_PX) => `${italic ? "italic " : ""}${bold ? "bold " : ""}${px}px ${JSON.stringify(family)}${fallback ? `, ${fallback}` : ""}`, advanceKey = (family, bold, italic) => `${family.toLowerCase()}|${bold ? 1 : 0}|${italic ? 1 : 0}`, SHAPED = "\u0600-\u07FF\u0900-\u109F\u1780-\u17FF\uFB50-\uFDFF\uFE70-\uFEFF", SHAPED_RUN = new RegExp(`[${SHAPED}](?:[${SHAPED}\u200C\u200D]|[ ]+(?=[${SHAPED}]))*`, "gu"), hasShaped = (text) => new RegExp(`[${SHAPED}]`, "u").test(text), isShapedRun = (unit) => new RegExp("^(?:" + SHAPED_RUN.source + ")$", "u").test(unit);
function measuredUnits(text) {
  if (!hasShaped(text)) return [...text];
  let units = [], end = 0;
  for (let run of text.matchAll(SHAPED_RUN))
    units.push(...text.slice(end, run.index), run[0]), end = run.index + run[0].length;
  return units.push(...text.slice(end)), units;
}
var PROVISIONAL = 0.5;
function createCanvasTextMeasurer(context, advances = []) {
  let installed = /* @__PURE__ */ new Map(), tables = /* @__PURE__ */ new Map(), families = /* @__PURE__ */ new Set(), measured = /* @__PURE__ */ new Map(), reference = context ? createReferenceTextMeasurer(context) : void 0, width = (font, text) => (context.font = font, "fontKerning" in context && (context.fontKerning = "none"), context.measureText(text).width), available = (family) => {
    let key = family.toLowerCase(), known = installed.get(key);
    if (known !== void 0) return known;
    let result = !/["\\]/.test(family) && GENERIC.some(
      (generic) => width(measureFont(family, false, false, generic), PROBE) !== width(`${PROBE_PX}px ${generic}`, PROBE)
    ) && // Measuring the same in front of both fallbacks: the family itself drew the text.
    width(measureFont(family, false, false, "monospace"), PROBE) === width(measureFont(family, false, false, "serif"), PROBE);
    return installed.set(key, result), result;
  }, measurer = {
    tolerance: 0.01,
    missing: /* @__PURE__ */ new Set(),
    provisional: false,
    add(more) {
      for (let table of more) {
        let key = advanceKey(table.family, table.bold, table.italic), widths = tables.get(key) ?? /* @__PURE__ */ new Map();
        for (let [char, advance] of Object.entries(table.widths))
          Number.isFinite(advance) && widths.set(char, advance);
        tables.set(key, widths), families.add(table.family.toLowerCase());
      }
    },
    width(text, style) {
      if (style.position || style.textCase) return;
      let { fontFamily: family, bold, italic } = style, key = advanceKey(family, bold, italic), hosted = families.has(family.toLowerCase());
      if (!hosted && (!reference || !available(family))) return;
      let store = hosted ? tables : measured, widths = store.get(key);
      widths || store.set(key, widths = /* @__PURE__ */ new Map());
      let sum = 0, complete = true;
      for (let char of measuredUnits(text)) {
        let advance = widths.get(char);
        advance === void 0 && reference && !hosted && (advance = reference.widthPerPx(
          char,
          (px) => measureFont(family, bold, italic, void 0, px),
          { kerning: "none" }
        ), widths.set(char, advance)), advance === void 0 && (measurer.missing.add(char), complete = false, advance = PROVISIONAL), sum += advance;
      }
      if (!(!complete && !measurer.provisional || !Number.isFinite(sum)))
        return sum * style.fontSize + (style.letterSpacing ?? 0) * Array.from(text).length;
    }
  };
  return measurer.add(advances), measurer;
}
var MAX_TOP_UP = 4096, TOP_UPS = 2;
async function runMeasured(run, measurer, ask) {
  if (!measurer) return run();
  let asked = /* @__PURE__ */ new Set(), final = false;
  for (let round = 1; ; round++) {
    measurer.missing.clear(), measurer.provisional = !final;
    let result = await run();
    if (final || !measurer.missing.size) return result;
    let needs = [...measurer.missing].filter((char) => !asked.has(char)).slice(0, MAX_TOP_UP);
    for (let char of needs) asked.add(char);
    let found = needs.length ? await ask(needs) : [];
    measurer.add(found), final = round >= TOP_UPS || !found.some((table) => Object.keys(table.widths).length);
  }
}
function installBrowserTextMeasurer(advances = []) {
  let context = null;
  try {
    typeof OffscreenCanvas < "u" ? context = new OffscreenCanvas(1, 1).getContext("2d") : typeof document < "u" && (context = document.createElement("canvas").getContext("2d"));
  } catch {
    context = null;
  }
  if (!context && !advances.length) return;
  let measurer = createCanvasTextMeasurer(context, advances);
  return setVisioTextMeasurer(measurer), measurer;
}

export { MAX_TOP_UP, installBrowserTextMeasurer, isShapedRun, measureFont, runMeasured };
