import type { Table } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Selection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { RestructureCommand, RestructureContext } from './table-restructure-commands.js';
export declare function selectionAfterRestructure(tr: Transaction, ctx: RestructureContext, action: RestructureCommand, table: ProseMirrorNode, outcome: Table, caret: EditorView['state']['selection']['$head']): Selection;
