export interface CodeReplacement {
    start: number;
    end: number;
    insert: string;
    select: readonly [number, number];
}
/** The VBA editor's default tab width. */
export declare const TAB_WIDTH = 4;
/** Tab: spaces to the next tab stop at a caret, or one level more on every selected line. */
export declare function indent(text: string, starts: readonly number[], from: number, to: number): CodeReplacement;
/** Shift+Tab: one level less on every line the selection touches. */
export declare function outdent(text: string, starts: readonly number[], from: number, to: number): CodeReplacement;
/** Enter: a line break followed by the current line's indentation. */
export declare function newline(text: string, starts: readonly number[], from: number, to: number): CodeReplacement;
