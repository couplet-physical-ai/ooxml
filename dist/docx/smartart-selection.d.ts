import type { DocxDiagram } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type EditorState } from 'prosemirror-state';
export interface SelectedDiagram {
    /** Position of the image node that holds the diagram. */
    pos: number;
    diagram: DocxDiagram;
    widthPx: number;
    heightPx: number;
}
export declare function parseDiagram(value: unknown): DocxDiagram | undefined;
/** The image node the selection is on when it carries a `diagram`, without parsing it. */
export declare function selectedDiagramNode(state: EditorState): ProseMirrorNode | undefined;
/** The SmartArt the selection is on (an image atom carrying a `diagram`), if any. */
export declare function selectedDiagram(state: EditorState): SelectedDiagram | undefined;
