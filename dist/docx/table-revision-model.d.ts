import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type Table } from 'ooxml-core/docx';
import { type TablePropertyRevision } from 'ooxml-core/docx/ui';
/** The `propertyRevision` node attribute of a model table: its revisions read from a file. */
export declare function tableRevisionAttribute(table: Table): TablePropertyRevision | null;
/**
 * Brings the revisions of `table`, converted from `node`, in line with the node's change: none,
 * those read from a file, or a change recorded in the editor, whose prior properties come from
 * converting the node with its prior attributes (`convert`). Word writes a recorded change on the
 * table, its grid, and every row and cell, each with its complete prior properties.
 */
export declare function withTableRevision(node: ProseMirrorNode, table: Table, convert: (node: ProseMirrorNode) => Table, before?: Table): Table;
