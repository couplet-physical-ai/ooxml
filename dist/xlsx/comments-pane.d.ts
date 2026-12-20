import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function createCommentsPane(ctx: EditorContext, element: HTMLElement): {
    refresh: () => void;
    toggle(trigger: Element | null): void;
} | undefined;
