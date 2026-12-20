'use strict';

var chunkDGZ65XEZ_cjs = require('./chunk-DGZ65XEZ.cjs');
var chunkH2E3V352_cjs = require('./chunk-H2E3V352.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
var math = require('ooxml-core/math');

var PLACEHOLDER_ONLY = { "m:oMath": { "m:r": { "m:t": math.EQUATION_PLACEHOLDER } } };
var EMPTY = /^(?:<m:oMathPara\b[^>]*>)?<m:oMath\b[^>]*(?:\/>|>\s*<\/m:oMath>)(?:<\/m:oMathPara>)?$/;
function equationPreview(omml, placeholders = false) {
  try {
    let tree = math.parseOmml(omml);
    if (placeholders) tree = EMPTY.test(omml) ? PLACEHOLDER_ONLY : math.fillPlaceholders(tree);
    const latex = math.convertOmmlToLatex(tree);
    const markup = math.convertOmmlToMathMl(tree);
    return { latex, markup };
  } catch {
    return void 0;
  }
}
function renderEquation(doc, preview, display, label) {
  const parser = new (doc.defaultView?.DOMParser ?? DOMParser)();
  const math = parser.parseFromString(preview.markup, "application/xml").documentElement;
  if (math.localName !== "math" || math.namespaceURI !== "http://www.w3.org/1998/Math/MathML" || !math.textContent?.trim())
    return;
  math.setAttribute("display", display ? "block" : "inline");
  math.setAttribute("aria-label", preview.latex || label);
  return doc.importNode(math, true);
}

// src/math/equation-fields.ts
function equationMarkup(latex, display) {
  try {
    return math.latexToOmmlXml(latex, display);
  } catch {
    return void 0;
  }
}
function createEquationFields(doc, options) {
  const { labels } = options;
  const element = doc.createElement("div");
  const source = doc.createElement("textarea");
  source.rows = 3;
  source.maxLength = math.MAX_LATEX_LENGTH;
  source.spellcheck = false;
  source.className = "office-equation-source";
  source.style.boxSizing = "border-box";
  source.style.width = "100%";
  source.value = options.latex ?? "";
  const sourceLabel = doc.createElement("label");
  sourceLabel.append(labels.source, source);
  element.append(sourceLabel);
  const display = doc.createElement("input");
  display.type = "checkbox";
  display.checked = options.display;
  if (options.allowInline) {
    const label = doc.createElement("label");
    label.append(display, labels.display);
    element.append(label);
  }
  const preview = doc.createElement("div");
  preview.className = "office-equation-preview";
  preview.setAttribute("role", "img");
  preview.setAttribute("aria-label", labels.preview);
  const previewLabel = doc.createElement("span");
  previewLabel.textContent = labels.preview;
  const message = doc.createElement("p");
  message.setAttribute("role", "status");
  element.append(previewLabel, preview, message);
  let draft;
  function refresh() {
    const latex = source.value.trim();
    const omml = latex && source.value.length <= math.MAX_LATEX_LENGTH && equationMarkup(latex, display.checked);
    const drawing = omml ? equationPreview(omml) : void 0;
    const math$1 = drawing && renderEquation(doc, drawing, display.checked, labels.equation);
    preview.replaceChildren(...math$1 ? [math$1] : []);
    message.textContent = !latex ? labels.empty : math$1 ? "" : labels.invalid;
    draft = omml && math$1 ? { latex, omml, display: display.checked } : void 0;
    options.onChange?.(draft);
  }
  source.addEventListener("input", refresh);
  display.addEventListener("change", refresh);
  element.addEventListener("keydown", (event) => {
    if (event.key !== "Enter" || !event.ctrlKey && !event.metaKey || !draft) return;
    event.preventDefault();
    options.accept?.();
  });
  refresh();
  return {
    element,
    source,
    preview,
    get draft() {
      return draft;
    }
  };
}

// src/pptx/web-components/draw-math.ts
async function recognizeDrawEquation(options) {
  const { provider, strokes, signal, isCurrent } = options;
  if (signal.aborted) {
    return false;
  }
  const latex = await provider(
    strokes.map((points) => points.map(({ x, y }) => ({ x, y }))),
    signal
  );
  return Boolean(latex && isCurrent() && openDrawEquation({ ...options, latex }));
}
function openDrawEquation(options) {
  const { root, latex, t, signal, insert } = options;
  if (typeof latex !== "string" || !latex.trim() || latex.length > math.MAX_LATEX_LENGTH || signal.aborted) {
    return false;
  }
  const doc = root.ownerDocument;
  let frame;
  const close = () => frame?.dialog.close();
  const accept = () => {
    const draft = fields.draft;
    if (!draft || signal.aborted) return;
    insert(chunkDGZ65XEZ_cjs.convertLatexToOmml(draft.latex));
    close();
  };
  const sync = (canInsert) => frame?.sync(
    t("pptx.draw.inkToMath"),
    t("pptx.common.close"),
    t("pptx.equation.cancel"),
    t("pptx.equation.insert"),
    canInsert
  );
  const fields = createEquationFields(doc, {
    labels: {
      equation: t("pptx.equation.insertTitle"),
      source: t("pptx.equation.latexInput"),
      display: t("pptx.equation.insertTitle"),
      preview: t("pptx.draw.preview"),
      empty: t("pptx.equation.previewPlaceholder"),
      invalid: t("pptx.draw.invalidEquation")
    },
    latex,
    display: true,
    accept,
    onChange: (draft) => sync(Boolean(draft))
  });
  frame = chunkH2E3V352_cjs.createInsertDialogFrame(root, fields.element, accept, () => {
    signal.removeEventListener("abort", close);
    frame?.dialog.remove();
  });
  frame.dialog.style.setProperty("--office-dialog-width", "min(32rem, calc(100vw - 32px))");
  signal.addEventListener("abort", close, { once: true });
  sync(Boolean(fields.draft));
  frame.dialog.show();
  return true;
}

exports.openDrawEquation = openDrawEquation;
exports.recognizeDrawEquation = recognizeDrawEquation;
