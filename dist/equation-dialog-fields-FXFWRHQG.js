import { selectedEquation, aloneOnItsLine, updateEquation, insertEquation } from './chunk-AXZIYKCR.js';
import { createEquationFields } from './chunk-UCEOZMBU.js';
import './chunk-SNEAXTXR.js';
import './chunk-QGWYIPRI.js';
import { localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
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

// src/docx/equation-dialog-fields.ts
function showEquationFields(parts) {
  let { element, ok, actions, locale, view, selection, getView, hide } = parts, selected = selectedEquation(view.state), fields = createEquationFields(element.ownerDocument, {
    labels: {
      equation: translate(locale, "Equation"),
      source: translate(locale, "LaTeX equation"),
      display: translate(locale, "Display equation on its own line"),
      preview: translate(locale, "Preview"),
      empty: translate(locale, "Type a LaTeX equation to see a preview."),
      invalid: translate(locale, "This LaTeX could not be converted to an equation.")
    },
    ...selected ? { latex: selected.latex } : {},
    display: selected?.display ?? aloneOnItsLine(view.state),
    allowInline: true,
    onChange: (value) => {
      ok.disabled = !value;
    },
    accept: () => ok.click()
  });
  return fields.source.classList.add("dve-equation-source"), fields.preview.classList.add("dve-equation-preview"), element.replaceChildren(fields.element, actions), localizeDialog(element, locale), setDialogOpen(element, true), fields.source.focus(), () => {
    let value = fields.draft;
    !value || getView() !== view || !selection.eq(view.state.selection) || ((!selected || value.latex !== selected.latex || value.display !== selected.display) && (selected ? updateEquation(view, selected.pos, value.latex, value.display) : insertEquation(view, value.latex, value.display)), hide());
  };
}

export { showEquationFields };
