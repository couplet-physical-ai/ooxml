import { type Plugin } from 'prosemirror-state';
import { EditorView, type EditorProps } from 'prosemirror-view';
import { type Block, type DocumentModel, type HeaderFooterContent, type ReviewDisplayMode } from 'ooxml-core/docx';
import type { PictureSource } from './picture-paint.js';
export type HeaderFooterSlotName = 'default' | 'first' | 'even';
/** Picture support for in-place editors: node views, and a hook to finish previews after closing. */
export interface InlineEditorOptions {
    /** Owner document formatting for the preview after this editor closes. */
    contextModel?(): DocumentModel;
    reviewDisplayMode?(): ReviewDisplayMode;
    /** Pictures of the preview shown after this editor closes, through the editor's media cache. */
    pictureUrl?: PictureSource;
    nodeViews?: EditorProps['nodeViews'];
    /** Extra plugins, e.g. the editor's Ctrl+K link shortcut. */
    plugins?: Plugin[];
    /** Reports the editor becoming the ribbon's target, and closing. */
    activate?(view: EditorView): void;
    deactivate?(view: EditorView): void;
    /** Focus moving into these (the ribbon, dialogs) keeps the editor open. */
    keepOpenWithin?(): (Element | undefined)[];
    /** Header/footer editors share the body document's undo stack. Notes may keep local history. */
    history?(key: 'undo' | 'redo'): boolean;
    registerClose?(close: () => void): void;
}
export interface HeaderFooterEditingOptions {
    editor?: InlineEditorOptions;
    /** The content currently shown in `slot`, if any. */
    content(slot: HeaderFooterSlotName): HeaderFooterContent | undefined;
    /** Called with the slot's new blocks after every edit. */
    change(slot: HeaderFooterSlotName, blocks: Block[]): void;
    /** Header/footer editing is off in Viewing mode and during collaboration. */
    editable(): boolean;
}
/**
 * Word-style header/footer editing on the continuous surface: double-click a header or footer
 * slot to edit it in place; Escape or moving focus elsewhere returns to the read-only preview.
 */
export declare function attachHeaderFooterEditing(root: HTMLElement, options: HeaderFooterEditingOptions): void;
/**
 * Replaces `body` with an in-place editor for `blocks` (same schema, history and formatting keys as
 * the main editor). Escape or moving focus elsewhere closes it and re-renders a read-only preview.
 */
export declare function openBlocksEditor(container: HTMLElement, body: HTMLElement, blocks: Block[], change: (blocks: Block[]) => void, options?: InlineEditorOptions): void;
