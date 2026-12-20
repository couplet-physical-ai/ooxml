import { type DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
/** Builds the Styles group on first use and keeps its gallery, tiles and state select current. */
export declare function syncStylePicker(toolbar: HTMLElement, view: EditorView, model: DocumentModel, locale: EditorLocale, canAuthor?: boolean): void;
/** Removes the Styles group and its pane, so a new document builds them afresh. */
export declare function resetStylePicker(toolbar?: HTMLElement): void;
