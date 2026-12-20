import { type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function createPivotFieldsPane(ctx: EditorContext, element: HTMLElement): {
    refresh: () => void;
    onDismiss(handler: () => void): void;
    focus(trigger: Element | null): void;
    restoreFocus(): void;
};
