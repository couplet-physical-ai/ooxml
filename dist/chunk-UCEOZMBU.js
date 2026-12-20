import { equationPreview, renderEquation } from './chunk-SNEAXTXR.js';
import { latexToOmmlXml, MAX_LATEX_LENGTH } from 'ooxml-core/math';

function equationMarkup(latex, display) {
  try {
    return latexToOmmlXml(latex, display);
  } catch {
    return;
  }
}
function createEquationFields(doc, options) {
  let { labels } = options, element = doc.createElement("div"), source = doc.createElement("textarea");
  source.rows = 3, source.maxLength = MAX_LATEX_LENGTH, source.spellcheck = false, source.className = "office-equation-source", source.style.boxSizing = "border-box", source.style.width = "100%", source.value = options.latex ?? "";
  let sourceLabel = doc.createElement("label");
  sourceLabel.append(labels.source, source), element.append(sourceLabel);
  let display = doc.createElement("input");
  if (display.type = "checkbox", display.checked = options.display, options.allowInline) {
    let label = doc.createElement("label");
    label.append(display, labels.display), element.append(label);
  }
  let preview = doc.createElement("div");
  preview.className = "office-equation-preview", preview.setAttribute("role", "img"), preview.setAttribute("aria-label", labels.preview);
  let previewLabel = doc.createElement("span");
  previewLabel.textContent = labels.preview;
  let message = doc.createElement("p");
  message.setAttribute("role", "status"), element.append(previewLabel, preview, message);
  let draft;
  function refresh() {
    let latex = source.value.trim(), omml = latex && source.value.length <= MAX_LATEX_LENGTH && equationMarkup(latex, display.checked), drawing = omml ? equationPreview(omml) : void 0, math = drawing && renderEquation(doc, drawing, display.checked, labels.equation);
    preview.replaceChildren(...math ? [math] : []), message.textContent = latex ? math ? "" : labels.invalid : labels.empty, draft = omml && math ? { latex, omml, display: display.checked } : void 0, options.onChange?.(draft);
  }
  return source.addEventListener("input", refresh), display.addEventListener("change", refresh), element.addEventListener("keydown", (event) => {
    event.key !== "Enter" || !event.ctrlKey && !event.metaKey || !draft || (event.preventDefault(), options.accept?.());
  }), refresh(), {
    element,
    source,
    preview,
    get draft() {
      return draft;
    }
  };
}

export { createEquationFields, equationMarkup };
