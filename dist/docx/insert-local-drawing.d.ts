import type { PendingMediaPart } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { InsertControllerHost } from './insert-controller.js';
import { type EditorLocale } from './localization.js';
/** Insert at the selection that requested the picker, after its files have been validated. */
export declare function insertLocalDrawing(view: EditorView, kind: 'model3d' | 'object', locale: EditorLocale, host: InsertControllerHost, pendingMedia: Map<string, PendingMediaPart>): Promise<void>;
