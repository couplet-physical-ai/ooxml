import { type DocumentModel, type Paragraph, type ParagraphListLabel } from 'ooxml-core/docx';
import { type TextMeasurer } from 'ooxml-core/docx/layout';
import type { Node } from 'prosemirror-model';
/** Position the generated marker separately from editable text; no synthetic characters enter the document. */
export declare function listMarkerDisplay(node: Node, paragraph: Paragraph, label: ParagraphListLabel | undefined, model: DocumentModel, measurer: TextMeasurer, pictureUrl?: (partName: string, contentType: string) => string | undefined): {
    css: string;
    attributes: Record<string, string>;
};
