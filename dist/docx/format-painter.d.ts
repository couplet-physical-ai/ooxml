import type { Mark } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
export declare function isFormatPainterArmed(view: EditorView): boolean;
/** Replaces the character formatting of `[from, to]` with `marks`. */
export declare function paintMarks(view: EditorView, marks: readonly Mark[], from: number, to: number): void;
/**
 * Word's Format Painter: the first call copies the character formatting at the selection and arms
 * the painter; the next non-empty selection made with the mouse or keyboard receives it. Calling it
 * again, pressing Escape or editing cancels it. Paragraph formatting is not carried.
 * Returns whether the painter is now armed.
 */
export declare function toggleFormatPainter(view: EditorView, onChange: (armed: boolean) => void): boolean;
