import type { BuiltRun } from './paragraph-run-build.js';
/**
 * Gives a paragraph that ends in a soft line break (`a:br`) the empty line
 * PowerPoint draws after it.
 *
 * PowerPoint writes `<a:r/>...<a:br/>` for a paragraph whose author pressed
 * Shift+Enter at its end, and shows a blank line of the break's own size under
 * the text (issue #249). A `<br>` that is the last thing in a CSS block adds no
 * line, so those paragraphs lost the line and the text below sat too high.
 * A zero-width space carrying the break's font metrics, after the `<br>`,
 * gives the empty line its height from the break's size, as PowerPoint does,
 * in every binding because it is an ordinary run.
 */
export declare function appendTrailingBreakLine(runs: BuiltRun[]): void;
//# sourceMappingURL=paragraph-trailing-break.d.ts.map