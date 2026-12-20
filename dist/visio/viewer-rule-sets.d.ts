import type { VisioEdit } from 'ooxml-core/visio';
import { type ViewerController, type ViewerState } from './controller.js';
import type { Translate } from './issues-text.js';
type Apply = (edit: VisioEdit, success: string) => void;
/**
 * Process > Check Diagram > Rules to Check, which lists the drawing's own rule sets after the generic
 * ones, and Import Rules From, which copies those of another drawing chosen from this device.
 */
export declare class OwnRuleSets {
    #private;
    private readonly root;
    private readonly controller;
    private readonly apply;
    private readonly announce;
    constructor(root: ShadowRoot, controller: ViewerController, apply: Apply, announce: (message: string) => void);
    wire(signal: AbortSignal): void;
    /** Import Rules From: asks for the drawing. Its rule sets replace those with the same name. */
    importFrom(): void;
    render(state: ViewerState, t: Translate): void;
}
export {};
