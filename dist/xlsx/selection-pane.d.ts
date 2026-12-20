import { type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function toggleSelectionPane(ctx: EditorContext): void;
export declare function createSelectionPane(ctx: EditorContext): {
    element: HTMLElement;
    refresh: () => void;
};
