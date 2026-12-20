import type { DocumentModel } from 'ooxml-core/docx';
import type { Command } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { RibbonAction } from './ribbon.js';
/** ProseMirror bindings the editor adds on top of the base keymap; the help dialog lists these. */
export declare const editorBindings: Record<string, Command>;
export declare function editorKeymap(showSearch: () => void, getModel?: () => DocumentModel): import("prosemirror-state").Plugin<any>;
export declare function runRibbonCommand(view: EditorView, action: RibbonAction, nextId?: (kind: string) => string): void;
