import { createEquationFields } from './chunk-UCEOZMBU.js';
import { equationPreview } from './chunk-SNEAXTXR.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { shapeEquationTargets, pictureAnchorAt } from 'ooxml-core/xlsx';
import { target } from 'ooxml-core/xlsx/ui';

async function openEquation(ctx, edit) {
  let t = target(ctx);
  if (!t) return;
  let index = edit ? ctx.selection.get().drawing : void 0, drawing = index === void 0 ? void 0 : t.ws.drawings[index], equations = drawing?.kind === "unsupported" && drawing.shape ? shapeEquationTargets(drawing.shape, ctx.selection.get().groupChild).filter(
    ({ shape }) => shape.textBox
  ) : [];
  if (edit && !equations.some(({ equation }) => equation.omml)) return;
  let doc = ctx.host.ownerDocument, body = doc.createElement("div"), mount = doc.createElement("div"), select = doc.createElement("select"), label = doc.createElement("label");
  if (label.append(ctx.t("Equation"), select), equations.length > 1) {
    for (let [i, { equation, shape, path }] of equations.entries()) {
      let option = doc.createElement("option");
      option.value = String(i), option.disabled = !equation.omml, option.textContent = [`${i + 1}.`, path.length && shape.name, equation.fallback].filter(Boolean).join(" "), select.append(option);
    }
    select.value = String(equations.findIndex(({ equation }) => equation.omml)), body.append(label);
  }
  body.append(mount);
  let confirm = null, createFields = () => {
    let current2 = equations[Number(select.value)]?.equation, latex = current2?.omml ? equationPreview(current2.omml)?.latex || current2.fallback : "", fields = createEquationFields(doc, {
      labels: {
        equation: ctx.t("Equation"),
        source: ctx.t("LaTeX equation"),
        display: "",
        preview: ctx.t("Preview"),
        empty: ctx.t("Type a LaTeX equation to see a preview."),
        invalid: ctx.t("This LaTeX could not be converted to an equation.")
      },
      latex,
      display: true,
      onChange: (value) => {
        confirm && (confirm.disabled = !value);
      },
      accept: () => confirm?.click()
    });
    return mount.replaceChildren(fields.element), { fields, latex };
  }, current = createFields();
  select.addEventListener("change", () => {
    current = createFields();
  }), await showDialog(
    ctx,
    {
      name: "equation",
      heading: edit ? "Edit Equation" : "Equation",
      body,
      opened: () => current.fields.source.select(),
      submit: () => {
        let value = current.fields.draft, live = target(ctx), command = edit ? "drawing.edit-equation" : "insert.equation";
        if (!value || live?.session !== t.session || live.ws !== t.ws || !ctx.commands.isEnabled(command))
          return;
        let equation = { omml: value.omml, fallback: value.latex };
        if (index !== void 0) {
          let selected = equations[Number(select.value)];
          return live.ws.drawings[index] !== drawing || ctx.selection.get().drawing !== index || drawing?.kind !== "unsupported" || !drawing.shape || !selected || !shapeEquationTargets(drawing.shape, ctx.selection.get().groupChild).some(
            (item) => item.index === selected.index && item.equation === selected.equation
          ) ? void 0 : value.latex === current.latex || t.session.setShapeEquation(live.sheet, index, selected.index, equation) || void 0;
        }
        let added = t.session.addShape(live.sheet, pictureAnchorAt(t.active, 240, 72), {
          kind: "equation",
          name: ctx.t("Equation"),
          equation
        });
        return ctx.selection.set({ drawing: added }), true;
      }
    },
    ({ element }) => {
      confirm = element.querySelector("button.xve-btn-primary"), confirm && (confirm.disabled = !current.fields.draft);
    }
  );
}
async function openInkEquation(ctx, recognizer) {
  let t = target(ctx);
  if (!t) return;
  let { openInkEquationDialog } = await import('./ink-equation-dialog-JFABKKRY.js');
  openInkEquationDialog({
    host: ctx.root,
    recognizer,
    locale: ctx.locale(),
    heading: "Ink to Math",
    insert: (draft) => {
      let live = target(ctx);
      if (live?.session !== t.session || !ctx.commands.isEnabled("draw.ink-to-math")) return false;
      let added = live.session.addShape(live.sheet, pictureAnchorAt(live.active, 240, 72), {
        kind: "equation",
        name: ctx.t("Equation"),
        equation: { omml: draft.omml, fallback: draft.latex }
      });
      return ctx.selection.set({ drawing: added }), true;
    }
  });
}

export { openEquation, openInkEquation };
