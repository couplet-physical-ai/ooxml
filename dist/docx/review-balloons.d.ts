import type { Node } from 'prosemirror-model';
import { type DocumentModel } from 'ooxml-core/docx';
/** Word's Show Markup choices: formatting changes, and the reviewers whose changes are shown. */
export interface ReviewMarkup {
    formatting: boolean;
    hiddenAuthors: readonly string[];
}
export declare const DEFAULT_REVIEW_MARKUP: ReviewMarkup;
/** The "Formatted: ..." lines of a paragraph: its own change, then its runs' changes. */
export declare function paragraphBalloons(paragraph: Node, model: DocumentModel | undefined, markup: ReviewMarkup): string[];
/** The balloon of a table's "Formatted Table" change, shown in its first paragraph. */
export declare function tableBalloon(table: Node, markup: ReviewMarkup): string | undefined;
/** The balloon of a cell's tracked insertion, deletion or merge ("Inserted Cells"). */
export declare function cellBalloon(cell: Node, markup: ReviewMarkup): string | undefined;
/** The balloon element a widget decoration places at the start of a paragraph. */
export declare function balloonElement(lines: readonly string[]): HTMLElement;
