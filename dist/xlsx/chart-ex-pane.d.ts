import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function createChartExPane(ctx: EditorContext): {
    element: HTMLElement;
    refresh: () => void;
    open: () => void;
    relocalize: () => void;
};
