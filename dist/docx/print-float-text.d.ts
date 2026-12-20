import type { EditorView } from 'prosemirror-view';
/**
 * Edits the text of a floating shape or text box in place on its page: a textarea laid over the
 * shape, one paragraph per line. Enter adds a line, Escape cancels, Ctrl+Enter or leaving the
 * field applies it as one transaction (one undo step). Returns a function that applies and closes the editor
 * ; undefined when the shape's text cannot be edited.
 */
export declare function editShapeText(view: EditorView, element: HTMLElement, lines: string[], onClose: () => void): (() => void) | undefined;
