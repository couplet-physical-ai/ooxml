import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface PageViews {
    /** Re-reads the mode and the zoom (the status bar slider changes the latter). */
    refresh(): void;
    destroy(): void;
}
export declare function mountPageViews(ctx: EditorContext, host: HTMLElement, fileName: () => string): PageViews;
