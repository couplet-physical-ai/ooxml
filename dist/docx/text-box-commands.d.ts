import { type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { WordArtStyle } from 'ooxml-core/drawingml';
export interface TextBoxSettings {
    lines: string[];
    widthPx: number;
    heightPx: number;
    border: boolean;
    wordArt?: WordArtStyle;
}
/** The selected text box when it is the simple, editable form (inserted here or written the same way). */
export declare function selectedTextBox(state: EditorState): {
    pos: number;
    settings: TextBoxSettings;
} | null;
/**
 * A simple text box's frame and paragraphs after its lines or outline change, as node attributes:
 * drawn like any shape, and what saving writes (`simpleTextBoxDrawing`).
 */
export declare function textBoxDrawingAttrs(nextLines: readonly string[], border: boolean, attrs?: Record<string, unknown>, wordArt?: WordArtStyle): {
    shape: string;
    textBoxContent: string;
};
/** Insert > Text Box: an inline text box at the selection, as one undo step. */
export declare function insertTextBox(view: EditorView, settings: TextBoxSettings): boolean;
/** Applies new text, size and outline to the selected text box, as one undo step. */
export declare function updateTextBox(view: EditorView, pos: number, settings: TextBoxSettings): boolean;
