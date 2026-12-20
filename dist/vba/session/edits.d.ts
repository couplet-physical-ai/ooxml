/**
 * The Macros dialog's Create and Delete as code edits: a new empty `Sub` at the end of a module,
 * and a `Sub` removed with its lines. Pure functions over code text (CRLF line ends).
 */
/** The code with an empty `Sub name()` added at its end, and the 1-based line of its body. */
export declare function appendSub(code: string, name: string): {
    code: string;
    line: number;
};
/**
 * The code without the procedure declared at `line` (1-based): through its `End Sub`, and the
 * blank line after it. Unchanged when no `End Sub` follows.
 */
export declare function removeSub(code: string, line: number, endLine?: number): string;
