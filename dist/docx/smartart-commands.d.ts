import type { EditorView } from 'prosemirror-view';
import { type DocxDiagram, type DocxDiagramEdit, type InlineImage } from 'ooxml-core/docx';
import type { OfficeSmartArtTextNode } from '../smartart/smartart-text-pane.js';
/** Replaces the diagram at `pos` in one undoable step and keeps it selected. */
export declare function replaceDiagram(view: EditorView, pos: number, diagram: DocxDiagram): boolean;
/**
 * Applies one command to the selected diagram. Returns the node the command created or acted on
 * (for the text pane's focus), or undefined when nothing changed.
 */
export declare function runDiagramEdit(view: EditorView, edit: DocxDiagramEdit): string | undefined;
/** Typing in the text pane: consecutive keystrokes join one undo step, as in Word. */
export declare function setDiagramNodeText(view: EditorView, nodeId: string, text: string): boolean;
/** Inserts a new SmartArt at the selection, as its own paragraph content, and selects it. */
export declare function insertDiagram(view: EditorView, image: InlineImage): boolean;
/** The diagram's nodes as text pane lines, with their depth below the top level. */
export declare function diagramOutline(diagram: DocxDiagram): OfficeSmartArtTextNode[];
