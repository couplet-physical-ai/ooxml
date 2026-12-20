import { type PeopleDirectoryProvider } from 'ooxml-core/embedding';
import { type CommentMention, type CommentMessage } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Quiet time after the last key before the directory is asked. */
export declare const MENTION_SEARCH_DELAY = 150;
export interface MentionBox {
    /** The suggestion list and its status line: put them right after the box's field. */
    elements: HTMLElement[];
    /** The mentions added in this box and the earlier session, positioned in its text; undefined without a directory. */
    added(): CommentMention[] | undefined;
}
/**
 * Attaches the typeahead to `area` when the host gave a people directory. `message` seeds the
 * mentions the comment already has.
 */
export declare function attachMentions(ctx: EditorContext, area: HTMLTextAreaElement, message: CommentMessage | undefined, directory: PeopleDirectoryProvider | undefined): MentionBox;
