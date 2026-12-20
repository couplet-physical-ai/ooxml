import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function accessibilityPaneOpen(ctx: EditorContext): boolean;
export declare function toggleAccessibilityPane(ctx: EditorContext, opener?: Element): Promise<void>;
/** The Accessibility pane's host element; its content loads on first use. */
export declare function createAccessibilityPaneSlot(ctx: EditorContext): {
    element: HTMLElement;
    refresh: () => void | undefined;
};
