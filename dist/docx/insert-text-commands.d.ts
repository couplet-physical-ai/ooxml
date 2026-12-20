import type { EditorView } from 'prosemirror-view';
/** Common symbols for Insert > Symbol, in Word's "recently used" spirit; language-neutral glyphs. */
export declare const SYMBOLS: readonly ['©', '®', '™', '§', '¶', '†', '‡', '•', '…', '–', '—', '°', '±', '×', '÷', '≠', '≤', '≥', '∞', '€', '£', '¥', '←', '→', '↑', '↓', '✓'];
export type DateTimeFormat = 'long' | 'short' | 'time' | 'datetime';
/** The current moment formatted for the display locale, as Insert > Date & Time offers. */
export declare function formatDateTime(format: DateTimeFormat, locale: string, now?: Date): string;
/** Inserts plain text at the selection (replacing it), with the caret's stored formatting. */
export declare function insertPlainText(view: EditorView, text: string): boolean;
