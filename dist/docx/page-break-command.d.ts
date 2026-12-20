import type { Command } from 'prosemirror-state';
/** Inserts a visible, editable Word page or column break marker (Ctrl+Enter for a page break). */
export declare function insertBreakCommand(kind: 'page' | 'column'): Command;
export declare const insertPageBreak: Command;
export declare const insertColumnBreak: Command;
