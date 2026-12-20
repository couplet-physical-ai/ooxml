import type { ViewerController, ViewerState } from './controller.js';
import type { VisioTextFeature } from './ribbon-action.js';
import { ViewerTextBlockTool } from './viewer-text-block.js';
type Edit = (run: () => Promise<void>, success: string) => void;
/**
 * Text features: the Text dialog (Font and Paragraph launchers), the Text Block tool, Insert
 * Symbol and Field, and Review Spelling and Language. Spelling is the browser's own spell checker
 * in the shape text editor; no dictionary is bundled.
 */
export declare class ViewerTextFeatures {
    #private;
    private readonly root;
    private readonly viewport;
    private readonly controller;
    private readonly announce;
    private readonly reveal;
    readonly textBlock: ViewerTextBlockTool;
    constructor(root: ShadowRoot, viewport: HTMLElement, controller: ViewerController, announce: (message: string) => void, edit: Edit, reveal: (panel: 'edit', focus: boolean) => void);
    run(feature: VisioTextFeature): void;
    wire(): () => void;
    render(state: ViewerState, pointerTool: boolean): void;
}
export {};
