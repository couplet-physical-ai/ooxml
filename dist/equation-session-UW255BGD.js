import { equationKit } from './chunk-3HTIH346.js';
import { setEquationXml, aloneOnItsLine, insertEquationXml, equationsIn } from './chunk-AXZIYKCR.js';
import './chunk-UCEOZMBU.js';
import { equationPreview, renderEquation } from './chunk-SNEAXTXR.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { selectedEquationPos, sameEquation } from './chunk-ANRZNAGD.js';
import './chunk-QGWYIPRI.js';
import { panelOf, isTabHidden, setTabHidden, selectTab } from './chunk-PRM37JPW.js';
import './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import { mountPopover, closeRibbonPopover } from './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate, localeOf, translateTemplate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import { inkMathRecognizer } from './chunk-GPGCR2NA.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { TextSelection, NodeSelection } from 'prosemirror-state';
import { EQUATION_PLACEHOLDER, EQUATION_GALLERY } from 'ooxml-core/math';

// raw-css:src/docx/styles/equation-editor.css?raw
var equation_editor_default = `/* The Equation tab's galleries and the in-place equation editor, added with them on first use */
.ribbon-popover.dve-equation-gallery {
	display: flex;
	flex-direction: column;
	gap: 4px;
	width: min(92vw, 460px);
	max-height: min(70vh, 520px);
	overflow-y: auto;
}
.dve-equation-gallery-heading {
	padding: 4px 6px 2px;
	border-bottom: 1px solid var(--line);
	color: var(--muted);
	font-size: 12px;
	font-weight: 600;
}
.dve-equation-gallery-menu {
	display: grid;
	grid-template-columns: repeat(auto-fill, minmax(96px, 1fr));
	gap: 4px;
}
.dve-equation-gallery button {
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: center;
	gap: 4px;
	min-width: 44px;
	min-height: 56px;
	padding: 6px;
	border: 1px solid transparent;
	border-radius: 3px;
	background: none;
	color: var(--ink);
	font: inherit;
	font-family: 'Cambria Math', math, serif;
	font-size: 18px;
	cursor: pointer;
}
.dve-equation-gallery button:hover,
.dve-equation-gallery button:focus-visible {
	border-color: var(--line);
	background: var(--accent-soft);
	outline: none;
}
.dve-equation-gallery button:focus-visible {
	outline: 2px solid var(--blue);
	outline-offset: 1px;
}
.dve-equation-gallery[data-equation-gallery='builtIn'] .dve-equation-gallery-menu {
	grid-template-columns: 1fr;
}
.dve-equation-gallery .dve-equation-gallery-wide {
	align-items: flex-start;
	font-family: inherit;
	font-size: 12px;
}
.dve-equation-gallery-wide math {
	font-family: 'Cambria Math', math, serif;
	font-size: 16px;
}
.dve-equation-gallery .dve-equation-gallery-commands {
	border-top: 1px solid var(--line);
	padding-top: 4px;
}
.dve-equation-gallery-commands button {
	min-height: 32px;
	align-items: flex-start;
	font-family: inherit;
	font-size: 12px;
}
/* Word shows the symbols in a wide grid. */
.ribbon-popover.dve-equation-gallery[data-equation-gallery='symbols'] {
	width: min(92vw, 560px);
}
.dve-equation-gallery .dve-equation-symbol-grid {
	grid-template-columns: repeat(auto-fill, minmax(34px, 1fr));
	gap: 2px;
}
.dve-equation-symbol-grid button {
	min-width: 34px;
	min-height: 34px;
	padding: 2px;
	font-family: 'Cambria Math', 'STIX Two Math', math, serif;
	font-size: 18px;
	font-variant-emoji: text;
}
.dve-equation-editor {
	position: fixed;
	z-index: 900;
	display: flex;
	flex-direction: column;
	gap: 2px;
	padding: 4px;
	border: 1px solid var(--blue);
	border-radius: 4px;
	background: var(--surface);
	box-shadow: 0 4px 14px rgb(0 0 0 / 0.16);
}
.dve-equation-editor-input {
	box-sizing: border-box;
	width: 100%;
	min-height: 32px;
	padding: 4px 6px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
	font:
		15px 'Cambria Math',
		math,
		serif;
}
.dve-equation-editor-input:read-only {
	color: var(--muted);
}
.dve-equation-editor-input:focus-visible {
	outline: 2px solid var(--blue);
	outline-offset: -1px;
}
.dve-equation-editor-part {
	color: var(--muted);
	font-size: 12px;
}
.dve-equation-editor-part[hidden] {
	display: none;
}
.dve-equation-editor-status:empty {
	display: none;
}
.dve-equation-editor-status {
	color: var(--ink);
	font-size: 12px;
}
`;

// src/docx/equation-editor-status.ts
var NO_LINEAR = "This equation cannot be shown in Linear without changing it, so it is kept as it is.", READ_ONLY = {
  tracked: "This equation has tracked changes its linear text cannot hold, so it is kept as it is. Accept or reject them to edit it.",
  formatting: "This equation mixes formatting its linear text cannot hold, so it is kept as it is.",
  content: "This equation has content its linear text cannot hold, so it is kept as it is."
};
function editorLabel(locale, part, parts) {
  let name = translate(locale, "Equation editor");
  if (parts < 2) return { name, part: "" };
  let counter = translateTemplate(locale, "Equation {n} of {count}", {
    n: part + 1,
    count: parts
  });
  return { name: `${name}, ${counter}`, part: counter };
}
function normalTextAround(text, caret, format) {
  if (format === "unicode") {
    let before = text.slice(0, caret);
    if ((before.match(/(?<!\\)"/g) ?? []).length % 2 === 0) return;
    let start2 = before.lastIndexOf('"'), end2 = text.indexOf('"', caret);
    return end2 < 0 ? void 0 : [start2, end2 + 1];
  }
  let start = text.lastIndexOf("\\text{", caret);
  if (start < 0) return;
  let end = text.indexOf("}", start);
  return end >= caret - 1 && end >= start + 6 && caret > start ? [start, end + 1] : void 0;
}
var OPENS = /* @__PURE__ */ new Set([..."([{|\u2016\u27E8\u230A\u2308\u3016&@\u2502"]), CLOSES = /* @__PURE__ */ new Set([...")]}|\u2016\u27E9\u230B\u2309\u3017&@\u2502"]);
function placeholderArgument(template, selected, format) {
  if (format === "latex" || /^[\p{L}\p{N}]+$/u.test(selected)) return selected;
  let chars = Array.from(template), at = chars.indexOf(EQUATION_PLACEHOLDER);
  return OPENS.has(chars[at - 1] ?? "") && CLOSES.has(chars[at + 1] ?? "") ? selected : `(${selected})`;
}
function groupPlaceholders(text) {
  let chars = Array.from(text);
  return chars.map(
    (char, at) => char === EQUATION_PLACEHOLDER && !(OPENS.has(chars[at - 1] ?? "") && CLOSES.has(chars[at + 1] ?? "")) ? `\u3016${char}\u3017` : char
  ).join("");
}
function structureText(latex, format) {
  if (format === "latex") return latex;
  let omml = equationKit().buildUpEquation(latex, "latex", false), text = omml && equationKit().linearizeEquation(omml, "unicode");
  return text ? groupPlaceholders(text) : latex;
}
function structureById(value, format) {
  let [group = "", id = ""] = value.split("/"), structure = equationKit().equationStructure(group, id);
  return structure && structureText(structure.latex, format);
}
function builtInXml(id, display) {
  let entry = EQUATION_GALLERY.find((item2) => item2.id === id);
  return entry && equationKit().buildUpEquation(entry.latex, "latex", display);
}
function placeBuiltIn(view, id, emptyAt) {
  let node = emptyAt === void 0 ? null : view.state.doc.nodeAt(emptyAt);
  if (node && emptyAt !== void 0) {
    let omml2 = builtInXml(id, !!node.attrs.display);
    omml2 && setEquationXml(view, emptyAt, omml2);
    return;
  }
  let { selection } = view.state;
  selection instanceof NodeSelection && selection.node.type.name === "equation" && view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, selection.to)));
  let alone = aloneOnItsLine(view.state), omml = builtInXml(id, alone);
  omml && insertEquationXml(view, omml, alone);
}
function insertNewEquation(view) {
  let alone = aloneOnItsLine(view.state);
  return insertEquationXml(view, equationKit().emptyEquationXml(alone), alone);
}
function convertAllEquations(view, linear) {
  if (!view.editable) return;
  let tr = view.state.tr;
  for (let [pos, omml, display] of equationsIn(view.state)) {
    let next = convertedEquation(omml, display, linear), node = tr.doc.nodeAt(pos);
    next && node && next !== omml && (tr = tr.setNodeMarkup(pos, void 0, { ...node.attrs, omml: next }));
  }
  if (!tr.docChanged) return;
  let { selection } = view.state;
  selection instanceof NodeSelection && selection.node.type.name === "equation" && (tr = tr.setSelection(NodeSelection.create(tr.doc, tr.mapping.map(selection.from)))), view.dispatch(tr);
}
function convertedEquation(omml, display, linear) {
  let parts = equationKit().equationParts(omml);
  if (parts < 2) {
    let edit = equationKit().editableEquation(omml, "unicode");
    return !edit || edit.linear === linear ? void 0 : equationKit().writeEditedEquation({ ...edit, format: "unicode", display, linear });
  }
  let next = omml;
  for (let part = 0; part < parts; part++) {
    let edit = equationKit().editableEquation(next, "unicode", part);
    if (!edit || edit.linear === linear) continue;
    let math = equationKit().writeEditedEquation({ ...edit, format: "unicode", display: false, linear });
    next = (math && equationKit().replaceEquationPart(next, part, math)) ?? next;
  }
  return next;
}

// src/docx/equation-editing.ts
function equationStyle() {
  let style = document.createElement("style");
  return style.textContent = equation_editor_default, style;
}
var STATUS_DELAY_MS = 700, EquationEditingBox = class {
  constructor(host) {
    this.host = host;
    this.element = document.createElement("div"), this.element.className = "dve-equation-editor", this.element.setAttribute("role", "group"), this.input = document.createElement("input"), this.input.type = "text", this.input.spellcheck = false, this.input.autocomplete = "off", this.input.className = "dve-equation-editor-input", this.status = document.createElement("span"), this.status.className = "dve-equation-editor-status", this.status.setAttribute("role", "status"), this.counter = document.createElement("span"), this.counter.className = "dve-equation-editor-part", this.counter.hidden = true, this.element.append(equationStyle(), this.counter, this.input, this.status), this.input.addEventListener("input", (event) => {
      event.isComposing || this.commit();
    }), this.input.addEventListener("compositionend", () => this.commit()), this.input.addEventListener("keydown", (event) => this.keydown(event)), this.input.addEventListener("select", () => host.refresh()), this.input.addEventListener("keyup", () => host.refresh()), this.input.addEventListener("pointerup", () => host.refresh()), typeof ResizeObserver < "u" && (this.observer = new ResizeObserver(this.reposition));
  }
  host;
  element;
  input;
  status;
  /** Which equation of a display paragraph with several is shown ("Equation 2 of 3"). */
  counter;
  /** The equation of the paragraph being edited, and how many the paragraph holds. */
  part = 0;
  parts = 1;
  pos;
  /** The markup this box last wrote or read, so edits from elsewhere (undo, collaboration) reload it. */
  committed = "";
  /** How the equation is edited, or undefined when it is read-only. */
  edit;
  statusTimer;
  frame = 0;
  observer;
  observed;
  reposition = () => {
    this.frame || (this.frame = requestAnimationFrame(() => (this.frame = 0, this.place())));
  };
  get attachedAt() {
    return this.pos;
  }
  /** Whether the box edits one equation of a display paragraph that holds several. */
  get inPart() {
    return this.parts > 1;
  }
  /** Whether the equation can be edited here; read-only ones keep their markup untouched. */
  get editable() {
    return this.edit !== void 0 && !this.input.readOnly;
  }
  /** Whether the caret is in normal text, for the Normal Text toggle. */
  get normalText() {
    if (this.pos === void 0) return false;
    let caret = this.input.selectionStart ?? this.input.value.length;
    return !!normalTextAround(this.input.value, caret, this.host.format());
  }
  /**
   * Opens the box on the equation at `pos`, or brings it up to date with the document. `same`
   * says the selection is still on the equation the box is open on (its position may have moved
   * with edits elsewhere); the text is then reloaded only when the equation itself changed.
   */
  sync(view, pos, focus, same = pos === this.pos) {
    if (pos === void 0) return this.detach();
    let node = view.state.doc.nodeAt(pos);
    if (node?.type.name !== "equation") return this.detach();
    let omml = String(node.attrs.omml), fresh = !same || this.pos === void 0;
    if (fresh && (this.part = 0), (fresh || omml !== this.committed) && this.load(omml), this.pos = pos, this.input.readOnly = !view.editable || !this.edit, this.label(), this.input.placeholder = translate(this.host.locale(), "Type equation here."), !this.element.isConnected) {
      let root = this.host.toolbar()?.getRootNode();
      (root instanceof ShadowRoot ? root : document.body).append(this.element), window.addEventListener("scroll", this.reposition, true), window.addEventListener("resize", this.reposition);
    }
    if (this.place(), this.reposition(), focus && (fresh || !this.input.matches(":focus"))) {
      this.input.focus({ preventScroll: true });
      let placeholder = this.input.value.indexOf(EQUATION_PLACEHOLDER);
      placeholder >= 0 ? this.input.setSelectionRange(placeholder, placeholder + 1) : this.input.setSelectionRange(this.input.value.length, this.input.value.length);
    }
  }
  /** The box's name, with the equation it edits when the paragraph holds several. */
  label() {
    let { name, part } = editorLabel(this.host.locale(), this.part, this.parts);
    this.counter.hidden = !part, this.counter.textContent = part, this.element.setAttribute("aria-label", name), this.input.setAttribute("aria-label", name);
  }
  detach() {
    this.pos = void 0, this.part = 0, this.parts = 1, this.committed = "", this.edit = void 0, this.frame && cancelAnimationFrame(this.frame), this.frame = 0, clearTimeout(this.statusTimer), this.observer?.disconnect(), this.observed?.classList.remove("dve-equation-editing"), this.observed = void 0, window.removeEventListener("scroll", this.reposition, true), window.removeEventListener("resize", this.reposition), this.element.remove();
  }
  setStatus(key, now = false) {
    clearTimeout(this.statusTimer);
    let text = key ? translate(this.host.locale(), key) : "";
    !text || now ? this.status.textContent = text : this.statusTimer = setTimeout(() => this.status.textContent = text, STATUS_DELAY_MS);
  }
  /** The part to pass the core: only a paragraph with several equations is edited by part. */
  target() {
    return this.parts > 1 ? this.part : void 0;
  }
  load(omml) {
    let format = this.host.format();
    this.parts = equationKit().equationParts(omml), this.part = Math.min(this.part, this.parts - 1);
    let part = this.target();
    this.edit = equationKit().editableEquation(omml, format, part), this.input.value = this.edit?.text ?? equationKit().linearizeEquation(omml, format, part) ?? "", this.committed = omml;
    let reason = this.edit ? void 0 : equationKit().equationReadOnlyReason(omml, format, part);
    this.setStatus(this.edit ? void 0 : READ_ONLY[reason ?? "content"], true), this.input.readOnly = !this.edit || !this.host.view()?.editable, this.label();
  }
  /** Moves the box to the previous or next equation of the paragraph; false at either end. */
  movePart(step) {
    let view = this.host.view(), node = this.pos === void 0 ? null : view?.state.doc.nodeAt(this.pos), next = this.part + step;
    if (!node || this.parts < 2 || next < 0 || next >= this.parts) return false;
    this.part = next, this.load(String(node.attrs.omml));
    let caret = step > 0 ? 0 : this.input.value.length;
    return this.input.setSelectionRange(caret, caret), this.host.refresh(), true;
  }
  /** The equation on screen: in Draft its typeset maths, in Print Layout the page selection. */
  anchor(view) {
    let dom = this.pos === void 0 ? null : view.nodeDOM(this.pos);
    if (dom instanceof HTMLElement && dom.getClientRects().length > 0) {
      let rect2 = (dom.querySelector("math") ?? dom).getBoundingClientRect();
      return { rect: rect2.width > 0 ? rect2 : dom.getBoundingClientRect(), node: dom };
    }
    let rect = [...view.dom.getRootNode().querySelectorAll(".dve-print-selection")].map((box) => box.getBoundingClientRect()).filter((box) => box.width > 0).at(-1);
    return rect && { rect };
  }
  /** Puts the box under the equation; in Draft the equation makes room for it below. */
  place() {
    let view = this.host.view();
    if (!view || view.isDestroyed || this.pos === void 0) return;
    let found = this.anchor(view), rect = found?.rect ?? view.dom.getBoundingClientRect();
    found?.node !== this.observed && (this.observed?.classList.remove("dve-equation-editing"), this.observer?.disconnect(), this.observed = found?.node, this.observed && this.observer?.observe(this.observed), this.observer?.observe(view.dom)), this.observed?.classList.add("dve-equation-editing"), this.observed?.style.setProperty(
      "--dve-equation-editor-height",
      `${this.element.offsetHeight}px`
    );
    let width = Math.min(480, Math.max(240, rect.width + 40)), left = Math.max(4, Math.min(rect.left - 8, window.innerWidth - width - 8));
    Object.assign(this.element.style, {
      left: `${left}px`,
      top: `${Math.min(rect.bottom + 4, window.innerHeight - 48)}px`,
      width: `${width}px`
    });
  }
  /** Builds the box's text up (or keeps it linear) and writes it to the equation. */
  commit() {
    let view = this.host.view(), node = this.pos === void 0 ? null : view?.state.doc.nodeAt(this.pos);
    if (!view || !node || this.pos === void 0 || !this.edit || this.input.readOnly) return false;
    let format = this.host.format(), part = this.target(), written = equationKit().writeEditedEquation({
      text: this.input.value,
      format,
      // One equation of several is written as an `m:oMath` into its place in the paragraph.
      display: part === void 0 && !!node.attrs.display,
      linear: this.edit.linear,
      frame: this.edit.frame
    }), omml = written && part !== void 0 ? equationKit().replaceEquationPart(String(node.attrs.omml), part, written) : written;
    return this.setStatus(
      omml ? void 0 : format === "latex" ? "This LaTeX could not be converted to an equation." : "This equation is nested too deeply to build up."
    ), omml ? (this.committed = omml, setEquationXml(view, this.pos, omml), this.reposition(), true) : false;
  }
  /** Replaces the box's selection with `text` and selects its first placeholder. */
  insert(text) {
    if (!this.editable) return;
    let { input } = this, start = input.selectionStart ?? input.value.length, end = input.selectionEnd ?? start, selected = input.value.slice(start, end), filled = selected && text.includes(EQUATION_PLACEHOLDER) ? text.replace(
      EQUATION_PLACEHOLDER,
      () => placeholderArgument(text, selected, this.host.format())
    ) : text;
    input.setRangeText(filled, start, end, "end");
    let placeholder = input.value.indexOf(EQUATION_PLACEHOLDER, start);
    placeholder >= 0 && placeholder < start + filled.length && input.setSelectionRange(placeholder, placeholder + 1), input.focus({ preventScroll: true }), this.commit();
  }
  /** Normal Text: wraps the selection in normal text, or unwraps the normal text at the caret. */
  toggleNormalText() {
    if (!this.editable) return;
    let { input } = this, format = this.host.format(), caret = input.selectionStart ?? input.value.length, around = normalTextAround(input.value, caret, format);
    if (around) {
      let [from, to] = around, inner = input.value.slice(from + (format === "unicode" ? 1 : 6), to - 1);
      input.setRangeText(inner, from, to, "end");
    } else {
      let end = input.selectionEnd ?? caret, selected = input.value.slice(caret, end), [open, close] = format === "unicode" ? ['"', '"'] : ["\\text{", "}"];
      input.setRangeText(`${open}${selected}${close}`, caret, end, "end");
      let inside = caret + open.length + selected.length;
      input.setSelectionRange(inside, inside);
    }
    input.focus({ preventScroll: true }), this.commit();
  }
  /** Switches the input format, rewriting the box's text in the new notation. */
  setFormat(format) {
    if (this.host.format() === format) return;
    this.host.setFormat(format);
    let view = this.host.view(), node = this.pos === void 0 ? null : view?.state.doc.nodeAt(this.pos);
    node && (this.load(String(node.attrs.omml)), this.input.focus({ preventScroll: true }));
  }
  /** Professional or Linear display for this equation. */
  setLinear(linear) {
    if (!this.edit || this.pos === void 0 || linear === this.edit.linear) return;
    if (linear && !this.edit.canLinear) return this.setStatus(NO_LINEAR, true);
    let previous = this.edit;
    this.edit = { ...this.edit, linear }, this.commit() || (this.edit = previous, this.setStatus(NO_LINEAR, true)), this.input.focus({ preventScroll: true });
  }
  exit(after) {
    let view = this.host.view(), node = this.pos === void 0 ? null : view?.state.doc.nodeAt(this.pos);
    if (!view || !node || this.pos === void 0) return;
    let target = after ? this.pos + node.nodeSize : this.pos;
    view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, target))), focusView(view);
  }
  keydown(event) {
    if (event.isComposing || event.keyCode === 229) return;
    let { input } = this, start = input.selectionStart ?? 0, end = input.selectionEnd ?? start, mod = event.ctrlKey || event.metaKey;
    if (mod && !event.altKey && /^[zy]$/i.test(event.key)) {
      event.preventDefault();
      let toolbar = this.host.toolbar(), redo = event.key.toLowerCase() === "y" || event.shiftKey;
      toolbar && emit(toolbar, "ribbon-action", { type: "history", key: redo ? "redo" : "undo" });
      return;
    }
    if (event.key === " " && this.host.format() === "unicode" && this.editable) {
      let corrected = equationKit().mathAutoCorrect(input.value, start);
      corrected && start === end && (event.preventDefault(), input.value = corrected.text, input.setSelectionRange(corrected.caret, corrected.caret), this.commit());
    } else if (event.key === "Tab" && !mod && !event.altKey) {
      event.preventDefault();
      let text = input.value, next = event.shiftKey ? text.lastIndexOf(EQUATION_PLACEHOLDER, Math.max(0, start - 1)) : text.indexOf(EQUATION_PLACEHOLDER, end), wrapped = next >= 0 ? next : event.shiftKey ? text.lastIndexOf(EQUATION_PLACEHOLDER) : text.indexOf(EQUATION_PLACEHOLDER);
      wrapped >= 0 && input.setSelectionRange(wrapped, wrapped + 1);
    } else if (event.key === "ArrowRight" && start === end && end === input.value.length)
      event.preventDefault(), this.movePart(1) || this.exit(true);
    else if (event.key === "ArrowLeft" && start === end && start === 0)
      event.preventDefault(), this.movePart(-1) || this.exit(false);
    else if (event.key === "Escape" || event.key === "Enter")
      event.preventDefault(), event.stopPropagation(), this.exit(true);
    else if (event.key === "Backspace" && input.value === "" && this.editable && this.parts < 2) {
      event.preventDefault();
      let view = this.host.view(), pos = this.pos, node = pos === void 0 ? null : view?.state.doc.nodeAt(pos);
      view?.editable && node && pos !== void 0 && (view.dispatch(view.state.tr.delete(pos, pos + node.nodeSize)), focusView(view));
    }
  }
};
var menus = 0;
function menu(pop, label, heading = false) {
  let list = document.createElement("div");
  if (list.setAttribute("role", "menu"), list.className = "dve-equation-gallery-menu", heading) {
    let title = document.createElement("div");
    title.className = "dve-equation-gallery-heading", title.id = `dve-equation-menu-${++menus}`, title.textContent = label, list.setAttribute("aria-labelledby", title.id), pop.append(title);
  } else list.setAttribute("aria-label", label);
  return pop.append(list), list;
}
function item(list, label, choose) {
  let button = document.createElement("button");
  return button.type = "button", button.setAttribute("role", "menuitem"), button.setAttribute("aria-label", label), button.tabIndex = -1, button.title = label, button.addEventListener("mousedown", (event) => event.preventDefault()), button.addEventListener("click", () => {
    closeRibbonPopover(), choose();
  }), list.append(button), button;
}
function preview(button, latex, label) {
  let omml = equationKit().buildUpEquation(latex, "latex", false), drawn = omml ? equationPreview(omml, true) : void 0, math = drawn && renderEquation(button.ownerDocument, drawn, false, label);
  math ? button.append(math) : button.textContent = label;
}
function roving(pop) {
  let items = () => [...pop.querySelectorAll('[role="menuitem"]')], focus = (target) => {
    if (target) {
      for (let other of items()) other.tabIndex = other === target ? 0 : -1;
      target.focus({ preventScroll: false });
    }
  };
  pop.addEventListener("keydown", (event) => {
    let all = items(), at = all.indexOf(event.target);
    if (at < 0) return;
    let step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key];
    if (step) focus(all[(at + step + all.length) % all.length]);
    else if (event.key === "Home") focus(all[0]);
    else if (event.key === "End") focus(all.at(-1));
    else return;
    event.preventDefault();
  }), pop.addEventListener("focusin", (event) => {
    items().includes(event.target) && focus(event.target);
  });
}
function structures(pop, group, say, choose) {
  let gallery = equationKit().EQUATION_STRUCTURES.find((entry) => entry.id === group);
  if (!gallery) return;
  let sections = [
    [say(gallery.name), gallery.structures.filter((s) => s.latex.includes(EQUATION_PLACEHOLDER))],
    [
      say("Common Structures"),
      gallery.structures.filter((s) => !s.latex.includes(EQUATION_PLACEHOLDER))
    ]
  ];
  for (let [heading, entries] of sections) {
    if (!entries.length) continue;
    let list = menu(pop, heading, true);
    for (let structure of entries) {
      let label = say(structure.name), value = `${group}/${structure.id}`;
      preview(
        item(list, label, () => choose({ type: "equation", key: "structure", value })),
        structure.latex,
        label
      );
    }
  }
}
function builtIns(pop, say, choose, fromInsert) {
  let list = menu(pop, say("Built-In Equations"), true);
  for (let entry of EQUATION_GALLERY) {
    let label = say(entry.name), button = item(
      list,
      label,
      () => choose({ type: "equation", key: "builtIn", value: entry.id })
    );
    button.classList.add("dve-equation-gallery-wide");
    let name = document.createElement("span");
    name.className = "gallery-name", name.textContent = label, button.append(name), preview(button, entry.latex, label);
  }
  let commands = menu(pop, say("Equation"));
  commands.classList.add("dve-equation-gallery-commands");
  let command = (key, action) => item(commands, say(key), () => choose(action)).textContent = say(key);
  command("Insert New Equation", { type: "equation", key: "new" }), fromInsert && command("Insert or Edit Equation\u2026", { type: "formatDialog", kind: "equation" });
}
function symbolName(symbol, words) {
  let code = symbol.codePointAt(0).toString(16).toUpperCase().padStart(4, "0"), word = words.get(symbol);
  return `${symbol}${word ? `, \\${word}` : ""}, U+${code}`;
}
function symbols(pop, say, choose) {
  let words = /* @__PURE__ */ new Map();
  for (let [word, char] of Object.entries(equationKit().MATH_AUTOCORRECT))
    words.has(char) || words.set(char, word);
  let category = document.createElement("select");
  category.setAttribute("aria-label", say("Symbol category")), category.className = "dve-equation-symbol-category";
  for (let entry of equationKit().EQUATION_SYMBOLS) category.add(new Option(say(entry.name), entry.id));
  pop.append(category);
  let grid = menu(pop, say(equationKit().EQUATION_SYMBOLS[0].name));
  grid.classList.add("dve-equation-symbol-grid");
  let show = () => {
    grid.replaceChildren();
    let entries = equationKit().EQUATION_SYMBOLS, entry = entries.find((c) => c.id === category.value) ?? entries[0];
    grid.setAttribute("aria-label", say(entry.name));
    for (let symbol of entry.symbols)
      item(
        grid,
        symbolName(symbol, words),
        () => choose({ type: "equation", key: "symbol", value: symbol })
      ).append(`${symbol}\uFE0E`);
    let first = grid.querySelector('[role="menuitem"]');
    first && (first.tabIndex = 0);
  };
  category.addEventListener("change", show), show();
}
function openEquationGallery(anchor, kind, handlers) {
  let locale = localeOf(anchor), names = equationKit().EQUATION_GALLERY_STRINGS[locale], say = (key) => names[key] ?? translate(locale, key), pop = document.createElement("div");
  if (pop.className = "ribbon-popover dve-equation-gallery", pop.setAttribute("role", "dialog"), pop.setAttribute("aria-label", anchor.getAttribute("aria-label") ?? ""), pop.dataset.equationGallery = kind, pop.append(equationStyle()), kind === "builtIn" ? builtIns(pop, say, handlers.choose, anchor.dataset.equationGallery === "insert-builtIn") : kind === "symbols" ? symbols(pop, say, handlers.choose) : structures(pop, kind, say, handlers.choose), roving(pop), !mountPopover(anchor, pop, anchor, "start", () => handlers.dismissed?.() ?? false)) return;
  let first = pop.querySelector('[role="menuitem"]');
  first && (first.tabIndex = 0), (pop.querySelector("select") ?? first)?.focus({ preventScroll: true });
}

// src/docx/equation-session.ts
function syncEquationTab(toolbar, state, editable, status) {
  let panel = panelOf(toolbar, "equation");
  if (!panel) return;
  let selected = selectedEquationPos(state) !== void 0, entering = isTabHidden(panel) && selected;
  setTabHidden(toolbar, "equation", "contextual", !selected), entering && (selectTab(toolbar, "equation"), toolbar.tabButton("equation")?.scrollIntoView?.({ block: "nearest", inline: "nearest" }));
  let ink = panel.querySelector("[data-equation-ink]");
  ink?.toggleAttribute("data-unavailable", !!status.inkUnavailable);
  for (let control of panel.querySelectorAll(
    "button:not([data-unavailable]), select"
  ))
    control.disabled = !selected || !editable || !status.canEdit && !control.closest("[data-equation-any]");
  ink && (status.inkUnavailable && (ink.disabled = true), ink.title = status.inkUnavailable ?? status.inkTitle ?? ink.title);
  for (let button of panel.querySelectorAll("[data-equation-format]"))
    button.setAttribute("aria-pressed", String(button.dataset.equationFormat === status.format));
  panel.querySelector(".dve-equation-normal-text")?.setAttribute("aria-pressed", String(status.normalText));
}
var EquationSession = class {
  constructor(host) {
    this.host = host;
    this.box = new EquationEditingBox({
      view: () => host.view(),
      toolbar: () => host.toolbar(),
      locale: () => host.locale(),
      format: () => this.format,
      setFormat: (format) => this.format = format,
      refresh: () => this.syncTab()
    });
  }
  host;
  /** The input format linear text is typed in; Word starts in Unicode. */
  format = "unicode";
  box;
  /** The equation the selection was on at the last sync, to focus the editor on entering one. */
  lastPos;
  handle(action) {
    let view = this.host.view();
    if (!view) return;
    let { key, value = "" } = action;
    if (key === "gallery") {
      let anchor = this.host.toolbar()?.querySelector(`[data-equation-gallery="${value}"]`);
      anchor && openEquationGallery(anchor, value.replace(/^insert-/, ""), {
        choose: (chosen) => {
          let toolbar = this.host.toolbar();
          chosen.type === "equation" ? this.handle(chosen) : toolbar && emit(toolbar, "ribbon-action", chosen);
        },
        // Escape gives the caret back to the equation being edited, as Word does.
        dismissed: () => this.box.attachedAt === void 0 ? false : (this.box.input.focus({ preventScroll: true }), true)
      });
      return;
    }
    if (!view.editable) return;
    let { box } = this, attached = box.attachedAt !== void 0 && box.attachedAt === selectedEquationPos(view.state);
    if (key === "ink") {
      let toolbar = this.host.toolbar(), root = toolbar?.getRootNode();
      import('./ink-equation-RL5HUYCQ.js').then(
        ({ openWordInkEquation }) => openWordInkEquation({
          host: root instanceof ShadowRoot ? root : toolbar ?? document.body,
          view: () => this.host.view(),
          locale: () => this.host.locale(),
          heading: "Ink Equation"
        })
      );
      return;
    }
    if (key === "new")
      insertNewEquation(view) !== void 0 && this.sync(true);
    else if (key === "builtIn") {
      let empty = attached && box.editable && !box.inPart && box.input.value.trim() === "" ? box.attachedAt : void 0;
      placeBuiltIn(view, value, empty), focusView(view), this.sync(true);
    } else if (key === "convert") {
      let linear = value.endsWith("Linear");
      value.startsWith("all") ? convertAllEquations(view, linear) : attached && box.setLinear(linear), attached && this.sync(true);
    } else if (attached)
      if (key === "structure") {
        let text = structureById(value, this.format);
        text && box.insert(text);
      } else key === "symbol" ? box.insert(value) : key === "normalText" ? box.toggleNormalText() : key === "format" && box.setFormat(value === "latex" ? "latex" : "unicode");
    else return;
    this.syncTab();
  }
  /** Shows the Equation tab and the equation editor while an equation is selected. */
  sync(focus = false) {
    let view = this.host.view(), pos = view ? selectedEquationPos(view.state) : void 0, same = view !== void 0 && pos !== void 0 && (sameEquation(view.state) || pos === this.lastPos);
    this.lastPos = pos, view && pos !== void 0 ? this.box.sync(view, pos, focus || !same && view.hasFocus(), same) : this.box.detach(), this.syncTab();
  }
  syncTab() {
    let view = this.host.view(), toolbar = this.host.toolbar();
    view && toolbar && syncEquationTab(toolbar, view.state, view.editable, {
      format: this.format,
      normalText: this.box.normalText,
      canEdit: this.box.editable,
      inkUnavailable: inkMathRecognizer() ? void 0 : translate(
        this.host.locale(),
        "Ink Equation needs handwriting recognition, which this editor does not have."
      ),
      inkTitle: translate(this.host.locale(), "Ink Equation")
    });
  }
  reset() {
    this.box.detach(), this.lastPos = void 0;
  }
};

export { EquationSession, syncEquationTab };
