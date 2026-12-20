import type { ViewerController, ViewerState } from './controller.js';
import type { VisioRibbonAction } from './ribbon-action.js';
type ThemeAction = Extract<VisioRibbonAction, {
    type: 'page-theme';
}>;
/** Design > Themes and Variants: per-page theme edits and their gallery state. */
export declare class ViewerThemes {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, success: string) => void);
    run(action: ThemeAction): void;
    render(state: ViewerState): void;
}
export {};
