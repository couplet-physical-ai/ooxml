import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function commentsPaneOpen(ctx: EditorContext): boolean;
export declare function toggleCommentsPane(ctx: EditorContext, opener?: Element): Promise<void>;
export declare function createCommentsPaneSlot(ctx: EditorContext): {
    element: HTMLElement;
    refresh: () => void | undefined;
};
