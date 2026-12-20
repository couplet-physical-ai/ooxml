import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
export declare function arrangementDialog(core: EditorCore, view: EditorView, pos: number, kind: 'alt' | 'rotate', value: string, apply: (value: string) => void): void;
