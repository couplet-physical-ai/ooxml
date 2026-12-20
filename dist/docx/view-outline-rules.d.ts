import type { DocumentModel } from 'ooxml-core/docx';
import { type OutlineEntry } from 'ooxml-core/docx/ui';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { LocalizationKey } from './localization.js';
import type { OutlineKey } from './view-outline-ribbon.js';
/** How Outline's structural edits are recorded: tracked, shared with a room, or both. */
export interface OutlineEditContext {
    editable: boolean;
    model: DocumentModel;
    collaborating: boolean;
    /** `customization.forceTrackChanges`: moves are tracked whatever the document says. */
    forcesTracking?: boolean;
    author: string;
    revisionIds?: ((kind: string) => string) | undefined;
}
export interface OutlineAvailability {
    enabled: Set<OutlineKey>;
    reasons: Map<OutlineKey, LocalizationKey>;
    /** Levels the Outline Level list may apply to the selected paragraphs. */
    levels: Set<number>;
    paragraphLevel: number | undefined;
}
export declare const tracksOutlineEdits: (model: DocumentModel) => boolean;
export declare function outlineLevelEdit(state: EditorState, context: OutlineEditContext, paragraphs: readonly OutlineEntry[], change: {
    direction: -1 | 1;
} | {
    level: number;
}): Transaction | undefined;
/** Moves a branch, as a tracked move when Track Changes is on. */
export declare function outlineMoveEdit(state: EditorState, context: OutlineEditContext, entries: readonly OutlineEntry[], entry: OutlineEntry, direction: -1 | 1): Transaction | undefined;
export declare function outlineAvailability(state: EditorState, context: OutlineEditContext, entries: readonly OutlineEntry[], entry: OutlineEntry | undefined, collapsed: ReadonlySet<string>): OutlineAvailability;
