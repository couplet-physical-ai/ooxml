import type { VisioPage, VisioShape } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller.js';
import type { VisioFormattingAction } from './ribbon-action.js';
import { ViewerMoreColors } from './viewer-more-colors.js';
/** The colours the selection has now, per target; undefined when mixed or nothing is selected. */
export interface SelectionColors {
    fill: string | undefined;
    line: string | undefined;
    font: string | undefined;
    'text-outline': string | undefined;
}
/** The selected shapes Fill and Line can format, or none when any of them cannot be. */
export declare function styleSelection(state: ViewerState): {
    page: VisioPage;
    shapes: VisioShape[];
} | undefined;
export declare function selectionColors(state: ViewerState): SelectionColors;
/**
 * The ribbon's Fill, Line and Font Color pickers: each menu holds the shared colour grid with the
 * page's theme colours. A pick runs the same formatting action the old fixed colours did; More
 * Colors opens the custom colour dialog, and a custom colour joins Recent Colors for every menu.
 */
export declare class ViewerColorMenus {
    #private;
    private readonly root;
    private readonly controller;
    private readonly run;
    readonly moreColors: ViewerMoreColors;
    constructor(root: ShadowRoot, controller: ViewerController, run: (action: VisioFormattingAction) => void);
    get recent(): readonly string[];
    /** A custom colour was applied somewhere: show it under Recent Colors everywhere. */
    remember(color: string): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
