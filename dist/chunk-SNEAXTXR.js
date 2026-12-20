import { parseOmml, EQUATION_PLACEHOLDER, fillPlaceholders, convertOmmlToLatex, convertOmmlToMathMl } from 'ooxml-core/math';

// src/math/equation-render.ts
var PLACEHOLDER_ONLY = { "m:oMath": { "m:r": { "m:t": EQUATION_PLACEHOLDER } } }, EMPTY = /^(?:<m:oMathPara\b[^>]*>)?<m:oMath\b[^>]*(?:\/>|>\s*<\/m:oMath>)(?:<\/m:oMathPara>)?$/;
function equationPreview(omml, placeholders = false) {
  try {
    let tree = parseOmml(omml);
    placeholders && (tree = EMPTY.test(omml) ? PLACEHOLDER_ONLY : fillPlaceholders(tree));
    let latex = convertOmmlToLatex(tree), markup = convertOmmlToMathMl(tree);
    return { latex, markup };
  } catch {
    return;
  }
}
function renderEquation(doc, preview, display, label) {
  let math = new (doc.defaultView?.DOMParser ?? DOMParser)().parseFromString(preview.markup, "application/xml").documentElement;
  if (!(math.localName !== "math" || math.namespaceURI !== "http://www.w3.org/1998/Math/MathML" || !math.textContent?.trim()))
    return math.setAttribute("display", display ? "block" : "inline"), math.setAttribute("aria-label", preview.latex || label), doc.importNode(math, true);
}

export { equationPreview, renderEquation };
