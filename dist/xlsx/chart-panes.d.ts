import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Mount the chart panes in keyboard order as their commands are first used. */
export declare function registerChartPanes(ctx: EditorContext, workspace: HTMLElement, smartArt: HTMLElement): {
    elements: () => HTMLElement[];
    refresh(): void;
    relocalize(): void;
};
