import { type EditorContext } from 'ooxml-core/xlsx/ui';
/** The existing comment command also edits the replies of an imported thread. */
export declare function openCommentEditor(ctx: EditorContext, mode?: 'comment' | 'note'): Promise<string | undefined>;
