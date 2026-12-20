/**
 * `capabilities.copy` off: content must not leave the document by the clipboard or by a drag.
 *
 * Dragging with copy off. ProseMirror's own dragstart puts the selection's HTML
 * and text on the drag, and the browser adds a dragged picture's bitmap as a file, which another
 * application would take as a copy. The guard runs after it and keeps the drag inside the
 * document: every item is removed, files included (ProseMirror moves its own slice, held on the
 * view, not read back from the drag, so a picture or text still moves on an in-document drop),
 * and a drag that would still carry something out (a browser that keeps the file) or that cannot
 * move anything (a read-only story) does not start.
 */
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
/** A private type, so the drag carries no document content and still starts in every browser. */
export declare const DOCX_INTERNAL_DRAG = "application/x-ooxml-docx-drag";
export declare function guardCopyBlockedDrag(event: DragEvent, view: EditorView | undefined): void;
/** Attaches the copy, cut and drag gates to the editor element, with or without its chrome. */
export declare function attachCopyGate(core: EditorCore): void;
