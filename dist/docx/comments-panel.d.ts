import type { Comment, DocumentModel } from 'ooxml-core/docx';
import type { OfficeCommentThread } from '../comments/types.js';
export interface CommentsPanelOptions {
    getModel: () => DocumentModel;
    canAdd: () => boolean;
    canEdit?: () => boolean;
    currentAuthor?: () => string;
    onEdit?: (id: string, previous: string, text: string) => void;
    /** Whether a thread may be resolved or reopened, and a comment deleted (comment ids). */
    canResolve?: (id: string) => boolean;
    canDelete?: (id: string) => boolean;
    /** The thread anchored at the caret, highlighted in the pane. */
    activeId?: () => string | undefined;
    onAdd: (text: string) => void;
    onReply: (parentId: string, text: string) => void;
    onResolve: (id: string, resolved: boolean) => void;
    onDelete: (id: string) => void;
    /** A thread was chosen in the pane: go to its anchor. */
    onSelect?: (id: string) => void;
    onClose?: () => void;
}
export interface CommentsPanelHandle {
    element: HTMLElement;
    open(compose?: boolean): void;
    close(): void;
    refresh(): void;
    setLocale(locale: string): void;
    readonly isOpen: boolean;
}
/** Word comments as neutral threads: each top-level comment with its direct replies. */
export declare function wordCommentThreads(comments: readonly Comment[]): OfficeCommentThread[];
export declare function createCommentsPanel(options: CommentsPanelOptions): CommentsPanelHandle;
