import { type wordVbaHost } from 'ooxml-core/vba/run';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
import { bodyStory } from './vba-story.js';
type Edit = Parameters<NonNullable<Parameters<typeof wordVbaHost>[0]['editTable']>>[0];
/** Reuse the editor's merge/split transactions without first dispatching a selection.
 * All validation, including the complete resulting grid, precedes the single undo step. */
export declare function editDocumentTable(core: EditorCore, view: EditorView, story: ReturnType<typeof bodyStory>, edit: Edit): void;
export {};
