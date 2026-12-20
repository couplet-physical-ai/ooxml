import { type ViewerController, type ViewerState } from './controller.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Visio's Data Graphic Fields pane: the Shape Data fields of the selected shape, each with a
 * check box that shows the value on the shape as a text callout and hides it again.
 */
export declare class ViewerGraphicFields {
    #private;
    private readonly controller;
    private readonly run;
    readonly pane: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController, run: Run);
    toggle(open?: "until-found" | boolean): void;
    render(state: ViewerState): void;
}
export {};
