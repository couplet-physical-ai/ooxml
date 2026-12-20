import { type Command } from 'prosemirror-state';
/**
 * Word's Tab and Shift+Tab inside a table: move to the next or previous cell in reading order and
 * select its text. Tab in the last cell adds a row when the table's structure may change; a
 * structure-locked table (merged cells) keeps the caret where it is. Cells of nested tables take
 * part in the reading order, and Tab in the last nested cell continues in the enclosing table.
 */
export declare function cellTab(direction: 1 | -1): Command;
