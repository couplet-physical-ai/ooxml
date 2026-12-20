import { type PicturePlacement } from 'ooxml-core/docx';
import { type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
/** Makes room for the child stack at the group's place in its text layer. */
export declare function expandStack(tr: Transaction, pos: number, placement: PicturePlacement, count: number): number;
export declare function groupSelectedShapes(core: EditorCore, view: EditorView, tr: Transaction, positions: readonly number[], pos: number, action: string): void;
