import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface PageLayoutView {
    readonly element: HTMLElement;
    refresh(): void;
    setActive(on: boolean): void;
    destroy(): void;
}
export declare function createPageLayoutView(ctx: EditorContext, host: HTMLElement, fileName: () => string): PageLayoutView;
