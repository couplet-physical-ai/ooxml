import type { ContentControl, Paragraph, Table, TableCell } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
/** Whether the node's cells, spans, merges, widths or grid differ from the model's. */
export declare function structureChanged(node: ProseMirrorNode, prior: Table): boolean;
export type NestedConverter = (node: ProseMirrorNode, prior: Table) => Table;
/**
 * Rebuilds `prior` from the edited `node`: rows, cells and merges as the node holds them, each
 * surviving cell cloned from its source cell by first-paragraph id.
 */
export declare function convertRestructuredTable(node: ProseMirrorNode, prior: Table, convertParagraph: (paragraph: ProseMirrorNode) => Paragraph, convertNested: NestedConverter, heldControl: (cell: ProseMirrorNode, prior: ContentControl | undefined) => Partial<TableCell>): Table;
