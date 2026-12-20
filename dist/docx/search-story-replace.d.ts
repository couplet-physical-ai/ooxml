import type { EditorView } from 'prosemirror-view';
import type { DocumentModel, ReplaceFormatPatch } from 'ooxml-core/docx';
import { type FindStory } from 'ooxml-core/docx/ui';
import { type StoryMatch } from './search-stories.js';
export type HeaderFooterStory = Extract<FindStory, {
    kind: 'header' | 'footer';
}>;
/** How Find reaches the stories outside the body; the editor provides it. */
export interface SearchStoryHost {
    model(): DocumentModel;
    /** The open header, footer or note editor, keyed like `findStoryKey`. */
    openStory(): {
        key: string;
        view: EditorView;
    } | undefined;
    /** Shows the story and selects `from`..`to` in its editor when it can open one. */
    showStory(story: FindStory, from: number, to: number): void;
    /** Closes an open story editor; does nothing when none is open. */
    closeStory(): void;
    /** Headers, footers and notes are locked in collaboration and forms protection. */
    canEditStories(): boolean;
    /** Shows a comment (the Comments pane on its thread, its anchor selected). */
    showComment?(id: string): void;
    /**
     * The reviewer Replace changes comments as: a comment changes only when this author may edit it.
     * Undefined while comments are locked.
     */
    commentAuthor?(): string | undefined;
}
/**
 * Applies the replacement to `matches` (in search order) and returns how many were replaced. A
 * story that cannot change (read-only text boxes, locked headers and notes, another reviewer's
 * comment) is skipped. Throws `FindPatternError` before changing anything when the replacement is
 * invalid.
 */
export declare function applyReplacements(view: EditorView, host: SearchStoryHost | undefined, matches: readonly StoryMatch[], options: {
    readonly replacement: string;
    readonly wildcards: boolean;
    readonly replaceFormat?: ReplaceFormatPatch;
}): number;
