/**
 * The code pane's text model: the text (with `\n` line ends), its lines and where each starts, kept
 * up to date edit by edit. An edit touches only the lines it changes, and finding what a browser
 * input changed looks only around the selection, so a keystroke costs the same in a 50-line module
 * and a 100,000-line one. The source's own line ends (`\r\n`) come back from `value`, which is
 * built once per change and only when asked for. DOM-free.
 *
 * @module vba/editor/code-buffer
 */
import type { CodeEdit } from './code-history.js';
export declare class CodeBuffer {
    text: string;
    lines: string[];
    starts: number[];
    private crlf;
    private source;
    /** Replace everything; true when the text changed. */
    load(source: string): boolean;
    /** The text with the line ends it was loaded with (built once per change, when asked). */
    get value(): string;
    /**
     * Apply an edit that turned the text into `next` (`next` is optional: the buffer builds it):
     * only the lines from the edit's first to its last are re-split, and later line starts shift.
     */
    apply(edit: Pick<CodeEdit, 'at' | 'removed' | 'inserted'>, next?: string): void;
}
/**
 * What a browser input changed, found near the selection instead of by comparing whole texts: the
 * text before the earlier selection start is taken as unchanged, and so is the text after the later
 * selection end (shifted by the length change). A probe either side confirms it; when the guess
 * does not hold, the whole texts are compared.
 */
export declare function inputEdit(previous: string, next: string, before: readonly [number, number], after: readonly [number, number]): CodeEdit | null;
