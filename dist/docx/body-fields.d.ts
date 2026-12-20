import type { EditorView } from 'prosemirror-view';
import { type EditorField } from 'ooxml-core/docx/ui';
import type { InsertControllerHost } from './insert-controller.js';
import { type EditorLocale } from './localization.js';
/**
 * Word's Update Field. Without `fields`, every field of the body (References > Update Fields,
 * Ctrl+A then F9): cross-references, captions, computed fields, page and date fields, tables of
 * contents and figures, indexes, citations and bibliographies. With `fields` (F9 on a selection),
 * only those; then an update that changes nothing says nothing, as Word's does.
 */
export declare function updateBodyFields(view: EditorView, host: Pick<InsertControllerHost, 'view' | 'model' | 'reportError' | 'fileName'>, locale: EditorLocale, fields?: readonly EditorField[]): Promise<void>;
