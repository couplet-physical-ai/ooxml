import { type VisioShapeReport } from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
/**
 * Review > Shape Reports: a table of every shape on the current page or in the drawing, with
 * Export CSV (a local download) and Copy (tab-separated text). The report itself is built in core.
 */
export declare class ViewerShapeReport {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    /** True when the host hides a command (`capabilities.copy` or `export`). */
    private readonly commandHidden;
    readonly dialog: Dialog;
    readonly scope: HTMLSelectElement;
    readonly table: HTMLTableElement;
    readonly status: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, 
    /** True when the host hides a command (`capabilities.copy` or `export`). */
    commandHidden?: (id: string) => boolean);
    get report(): VisioShapeReport | undefined;
    show(): void;
    dispose(): void;
}
export {};
