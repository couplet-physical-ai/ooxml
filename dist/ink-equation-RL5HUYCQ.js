import { focusView } from './chunk-PZBPXGA7.js';
import { inkMathRecognizer } from './chunk-GPGCR2NA.js';

// src/docx/ink-equation.ts
async function openWordInkEquation(options) {
  let recognizer = inkMathRecognizer();
  if (!recognizer || !options.view()?.editable) return;
  let [{ openInkEquationDialog }, { insertEquationAfterSelection }] = await Promise.all([
    import('./ink-equation-dialog-JFABKKRY.js'),
    import('./equation-commands-ZVEOFXZH.js')
  ]);
  openInkEquationDialog({
    host: options.host,
    recognizer,
    locale: options.locale(),
    heading: options.heading,
    insert: (draft) => {
      let view = options.view();
      return !!(view && insertEquationAfterSelection(view, draft.latex));
    },
    closed: () => focusView(options.view())
  });
}

export { openWordInkEquation };
