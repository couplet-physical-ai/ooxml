import { defineInkCanvas } from './chunk-OMQB6QWS.js';
import { createEquationFields } from './chunk-UCEOZMBU.js';
import './chunk-SNEAXTXR.js';
import { createInsertDialogFrame } from './chunk-ZO4V4SWP.js';
import './chunk-4INH5I6K.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { translateInkText } from 'ooxml-core/i18n';

var SETTLE_MS = 450, PAD_HEIGHT = 180, SVG_NS = "http://www.w3.org/2000/svg";
function openInkEquationDialog(options) {
  let { host, recognizer, locale } = options, doc = host.ownerDocument, t = (text) => translateInkText(text, locale), strokes = [], request, timer, frame, body = doc.createElement("div");
  body.className = "office-ink-equation";
  let pad = doc.createElement("div");
  pad.className = "office-ink-equation-pad", Object.assign(pad.style, {
    position: "relative",
    height: `${PAD_HEIGHT}px`,
    marginBottom: "8px",
    border: "1px solid var(--office-border, GrayText)",
    borderRadius: "4px",
    // A sheet of paper, as Office's pad is, so the black ink reads in every theme.
    background: "#ffffff",
    overflow: "hidden"
  });
  let written = doc.createElementNS(SVG_NS, "svg");
  written.setAttribute("aria-hidden", "true"), Object.assign(written.style, { position: "absolute", inset: "0", width: "100%", height: "100%" }), defineInkCanvas(doc.defaultView?.customElements);
  let canvas = doc.createElement("office-ui-ink-canvas");
  canvas.tool = "pen", canvas.color = "#000000", canvas.width = 2, canvas.touch = true, canvas.label = t("Write math here"), pad.append(written, canvas);
  let toolbar = doc.createElement("div");
  Object.assign(toolbar.style, { display: "flex", alignItems: "center", gap: "8px" });
  let clear = doc.createElement("button");
  clear.type = "button", clear.className = "office-ink-equation-clear", clear.textContent = t("Clear");
  let status = doc.createElement("span");
  status.setAttribute("role", "status"), toolbar.append(clear, status);
  let fields = createEquationFields(doc, {
    labels: {
      equation: t("Equation"),
      source: t("LaTeX equation"),
      display: "",
      preview: t("Preview"),
      empty: t("Write an equation to see a preview."),
      invalid: t("This LaTeX could not be converted to an equation.")
    },
    display: true,
    accept,
    onChange: (draft) => sync(!!draft)
  });
  body.append(pad, toolbar, fields.element);
  function setLatex(latex) {
    fields.source.value = latex, fields.source.dispatchEvent(new Event("input"));
  }
  function stop() {
    timer !== void 0 && clearTimeout(timer), timer = void 0, request?.abort(), request = void 0;
  }
  async function recognize() {
    if (stop(), !strokes.length) return;
    let abort = new AbortController();
    request = abort, status.textContent = t("Recognizing...");
    let latex;
    try {
      latex = await recognizer(
        strokes.map((points) => points.map(({ x, y }) => ({ x, y }))),
        abort.signal
      );
    } catch {
      latex = void 0;
    }
    if (abort.signal.aborted || request !== abort) return;
    request = void 0;
    let text = typeof latex == "string" ? latex.trim() : "";
    status.textContent = text ? "" : t("The handwriting could not be recognized. Write it again or correct the LaTeX."), text && setLatex(text);
  }
  canvas.addEventListener("office-ink-stroke", (event) => {
    let points = event.detail.samples.map(({ x, y }) => ({
      x,
      y
    }));
    if (points.length === 0) return;
    strokes.push(points);
    let line = doc.createElementNS(SVG_NS, "polyline");
    line.setAttribute("points", points.map(({ x, y }) => `${x},${y}`).join(" "));
    for (let [name, value] of [
      ["fill", "none"],
      ["stroke", "#000000"],
      ["stroke-width", "2"],
      ["stroke-linecap", "round"],
      ["stroke-linejoin", "round"]
    ])
      line.setAttribute(name, value);
    written.append(line), stop(), timer = setTimeout(() => {
      recognize();
    }, SETTLE_MS);
  }), clear.addEventListener("click", () => {
    stop(), strokes.length = 0, written.replaceChildren(), status.textContent = "", setLatex("");
  });
  function accept() {
    let draft = fields.draft;
    !draft || options.insert(draft) === false || frame?.dialog.close();
  }
  function sync(canInsert) {
    frame?.sync(t(options.heading), t("Close"), t("Cancel"), t("Insert"), canInsert);
  }
  return frame = createInsertDialogFrame(host, body, accept, () => {
    stop(), frame?.dialog.remove(), options.closed?.();
  }), frame.dialog.style.setProperty("--office-dialog-width", "min(36rem, calc(100vw - 32px))"), sync(!!fields.draft), frame.dialog.show(), { close: () => frame?.dialog.close() };
}

export { openInkEquationDialog };
