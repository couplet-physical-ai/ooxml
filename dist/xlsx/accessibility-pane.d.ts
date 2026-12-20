import { type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function createAccessibilityPane(ctx: EditorContext, element: HTMLElement): {
    refresh: () => void;
    toggle(trigger: Element | null): void;
};
