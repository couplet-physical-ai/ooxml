import { convertLatexToOmml } from './chunk-2AL76BMG.mjs';
import { createInsertDialogFrame } from './chunk-6DMH3WXC.mjs';
import './chunk-DR6UF2LR.mjs';
import './chunk-BTTTFDZY.mjs';
import './chunk-SC6PWKD6.mjs';
import './chunk-YHPDOBDI.mjs';
import './chunk-FAW74UET.mjs';
import './chunk-VQJFX45U.mjs';
import './chunk-DQJVHXLR.mjs';
import { MAX_LATEX_LENGTH, latexToOmmlXml, parseOmml, EQUATION_PLACEHOLDER, fillPlaceholders, convertOmmlToLatex, convertOmmlToMathMl } from 'ooxml-core/math';

var PLACEHOLDER_ONLY = { "m:oMath": { "m:r": { "m:t": EQUATION_PLACEHOLDER } } };
var EMPTY = /^(?:<m:oMathPara\b[^>]*>)?<m:oMath\b[^>]*(?:\/>|>\s*<\/m:oMath>)(?:<\/m:oMathPara>)?$/;
function equationPreview(omml, placeholders = false) {
  try {
    let tree = parseOmml(omml);
    if (placeholders) tree = EMPTY.test(omml) ? PLACEHOLDER_ONLY : fillPlaceholders(tree);
    const latex = convertOmmlToLatex(tree);
    const markup = convertOmmlToMathMl(tree);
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
    return latexToOmmlXml(latex, display);
  } catch {
    return void 0;
  }
}
function createEquationFields(doc, options) {
  const { labels } = options;
  const element = doc.createElement("div");
  const source = doc.createElement("textarea");
  source.rows = 3;
  source.maxLength = MAX_LATEX_LENGTH;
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
    const omml = latex && source.value.length <= MAX_LATEX_LENGTH && equationMarkup(latex, display.checked);
    const drawing = omml ? equationPreview(omml) : void 0;
    const math = drawing && renderEquation(doc, drawing, display.checked, labels.equation);
    preview.replaceChildren(...math ? [math] : []);
    message.textContent = !latex ? labels.empty : math ? "" : labels.invalid;
    draft = omml && math ? { latex, omml, display: display.checked } : void 0;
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
  if (typeof latex !== "string" || !latex.trim() || latex.length > MAX_LATEX_LENGTH || signal.aborted) {
    return false;
  }
  const doc = root.ownerDocument;
  let frame;
  const close = () => frame?.dialog.close();
  const accept = () => {
    const draft = fields.draft;
    if (!draft || signal.aborted) return;
    insert(convertLatexToOmml(draft.latex));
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
  frame = createInsertDialogFrame(root, fields.element, accept, () => {
    signal.removeEventListener("abort", close);
    frame?.dialog.remove();
  });
  frame.dialog.style.setProperty("--office-dialog-width", "min(32rem, calc(100vw - 32px))");
  signal.addEventListener("abort", close, { once: true });
  sync(Boolean(fields.draft));
  frame.dialog.show();
  return true;
}

export { openDrawEquation, recognizeDrawEquation };
