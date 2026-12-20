import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type DocumentModel, type TextRun } from 'ooxml-core/docx';
import type { ReviewDisplayMode } from './review-display.js';
export { runFormattingCss, themeFontOf } from './run-formatting-css.js';
/** The run an inline node stands for, with its marks or attributes as direct formatting. */
export declare function runOf(node: ProseMirrorNode): TextRun | undefined;
/**
 * Renders formatting a run inherits from document defaults, its paragraph style, its table's style
 * (e.g. a bold header row), its character style and the theme. It is display-only: decorations
 * never enter the model or collaboration steps.
 */
export declare const runStylesKey: PluginKey<any>;
/** The document model the editor's run-style decorations resolve against, if the plugin is on. */
export declare function styleModelOf(state: EditorState): DocumentModel | undefined;
export declare function runStylesPlugin(getModel: () => DocumentModel, getMode?: () => ReviewDisplayMode): Plugin<any>;
