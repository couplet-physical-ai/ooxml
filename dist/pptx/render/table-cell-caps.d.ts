/**
 * Small caps in table cells (`a:rPr/@cap="small"`): the run's text as the nested parts shape text
 * draws (core `cellSmallCapsParts`), in place of its text, and its strikethrough as one line at
 * the run's size (core `strikeLayer`).
 *
 * @module render/table-cell-caps
 */
import type { PartStyle } from 'ooxml-core/pptx/editor/render/small-caps-parts';
import type { CellTextRun, TableCellCss } from './table-style.js';
import type { ScriptFontPiece } from './text-script-fonts.js';
/**
 * The strikethrough of a struck Small caps cell run: one line at its full size, or `undefined`
 * when its font's strikeout metrics or size are not known, or it is a superscript or subscript
 * (the parts then draw their own).
 */
export declare function cellSmallCapsStrike(run: CellTextRun, cellCss?: TableCellCss): PartStyle | undefined;
/**
 * The content of a Small caps cell run as nested pieces, drawn inside the run's span in place of
 * its text: each lowercase part as capitals at 0.8 of the run's size, as PowerPoint draws it, with
 * the run's strike on every part when `cellRunStyle` could not draw it once. `undefined` for any
 * other run.
 */
export declare function cellRunContent(run: CellTextRun, cellCss?: TableCellCss): ScriptFontPiece[] | undefined;
//# sourceMappingURL=table-cell-caps.d.ts.map