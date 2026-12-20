import { INK_PEN_COLORS } from './chunk-LBNASNNP.js';
import { DEFAULT_INK_PENS, MAX_INK_PENS } from 'ooxml-core/drawingml';

var DrawState = class {
  #tool = "select";
  #pens = DEFAULT_INK_PENS.map((pen) => ({ ...pen }));
  #pen = 0;
  #touch = false;
  #ruler = false;
  #listeners = /* @__PURE__ */ new Set();
  get snapshot() {
    return {
      tool: this.#tool,
      pens: this.#pens,
      pen: this.#pen,
      touch: this.#touch,
      ruler: this.#ruler
    };
  }
  /** The pen the next stroke draws with. */
  get pen() {
    return this.#pens[this.#pen] ?? DEFAULT_INK_PENS[0];
  }
  /** The tool the drawing surface captures the pointer for ('' lets the pointer through). */
  get canvasTool() {
    if (this.#tool === "pen") {
      let kind = this.pen.kind;
      return kind === "actionPen" ? "lasso" : kind;
    }
    return this.#tool === "select" ? "" : this.#tool;
  }
  onChange(listener) {
    return this.#listeners.add(listener), () => this.#listeners.delete(listener);
  }
  #changed() {
    for (let listener of this.#listeners) listener();
  }
  setTool(tool) {
    this.#tool !== tool && (this.#tool = tool, this.#changed());
  }
  /** Picks a pen of the gallery, which turns drawing on (a second pick of it keeps it on). */
  selectPen(index) {
    this.#pens[index] && (this.#pen = index, this.#tool = "pen", this.#changed());
  }
  /** Add Pen: a copy of the current pen at the end of the gallery, picked. */
  addPen(kind = this.pen.kind) {
    if (this.#pens.length >= MAX_INK_PENS) return false;
    let like = this.#pens.find((pen) => pen.kind === kind) ?? this.pen;
    return this.#pens = [...this.#pens, { ...like, kind }], this.selectPen(this.#pens.length - 1), true;
  }
  removePen(index) {
    this.#pens.length <= 1 || !this.#pens[index] || (this.#pens = this.#pens.filter((_, at) => at !== index), this.#pen = Math.min(this.#pen, this.#pens.length - 1), this.#changed());
  }
  /** Recolours or resizes the current pen. */
  updatePen(change) {
    let pen = this.#pens[this.#pen];
    if (!pen) return;
    let color = change.color && /^#[\da-f]{6}$/iu.test(change.color) ? change.color : pen.color, width = change.width && change.width > 0 && change.width <= 64 ? change.width : pen.width;
    this.#pens = this.#pens.map(
      (item, at) => at === this.#pen ? { ...item, color, width } : item
    ), this.#changed();
  }
  setTouch(on) {
    this.#touch !== on && (this.#touch = on, this.#changed());
  }
  /** Shows or hides the ruler; it stays where it was left while hidden. */
  setRuler(on) {
    this.#ruler !== on && (this.#ruler = on, this.#changed());
  }
};
function inkPensLabels(t, locale) {
  let colorNames = Object.fromEntries(INK_PEN_COLORS.map(({ name }) => [name, t(name)]));
  return {
    group: t("Pens"),
    pen: "{kind}: {size} mm, {color}",
    kinds: {
      pen: t("Pen"),
      pencil: t("Pencil"),
      highlighter: t("Highlighter"),
      actionPen: t("Action Pen")
    },
    thickness: t("Thickness"),
    colors: t("Colors"),
    remove: t("Delete Pen"),
    moreColors: t("More Colors..."),
    colorNames,
    description: t("Draw ink with this pen. Select it again to change its color and thickness."),
    standardColors: t("Standard Colors"),
    ...locale ? { locale } : {}
  };
}

export { DrawState, inkPensLabels };
