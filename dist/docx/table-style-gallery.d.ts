import { type Table } from 'ooxml-core/docx';
import { type WordTableTools } from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
import { type TableContext } from './table-tab-edits.js';
export declare function openTableStyles(core: EditorCore, view: EditorView, context: TableContext, table: Table, { installTableStylePreset, TABLE_STYLE_PRESETS }: WordTableTools): void;
