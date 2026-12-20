import { select, field } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { drawingMacro } from 'ooxml-core/xlsx';

function openButtonMacro(ctx, session, sheet, index, button) {
  let original = drawingMacro(button);
  if (original === void 0) return;
  let names = ctx.buttonMacros?.();
  if (!names) {
    ctx.toast(ctx.t("Enable macros in this workbook before assigning a macro."), "warning");
    return;
  }
  let choices = [["", ctx.t("(None)")]];
  original && !names.includes(original) && choices.push([original, original]);
  for (let name of names) choices.push([name, name]);
  let list = select(ctx, choices, original, true);
  return list.size = Math.min(12, Math.max(3, choices.length)), showDialog(ctx, {
    name: "assign-macro",
    heading: "Assign Macro",
    body: field(ctx, "Macro name:", list),
    opened: () => list.focus(),
    submit: () => {
      if (list.value === original) return true;
      let live = ctx.buttonMacros?.();
      if (!live || ctx.readOnly() || ctx.collaborationActive?.() || ctx.host.hasAttribute("disable-macros") || drawingMacro(button) !== original || ctx.session() !== session || ctx.activeSheet() !== sheet || session.workbook.sheets[sheet]?.drawings[index] !== button || list.value && (!names.includes(list.value) || !live.includes(list.value)))
        throw new Error(ctx.t("The macro assigned to this drawing is unavailable."));
      return session.assignDrawingMacro(sheet, index, list.value || null), true;
    }
  });
}

export { openButtonMacro };
