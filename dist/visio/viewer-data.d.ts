import type { ViewerController, ViewerState } from './controller.js';
import type { VisioDataCommand } from './ribbon-action.js';
import { InsertDialog } from './viewer-insert-dialog.js';
import { ViewerDataSources } from './viewer-data-sources.js';
import { ViewerDataLinks } from './viewer-data-links.js';
import { ViewerShapeData } from './viewer-shape-data.js';
import { ViewerGraphicFields } from './viewer-data-fields.js';
import { ViewerAdvancedGraphics } from './viewer-data-advanced.js';
import { ViewerDataVisualizer } from './viewer-data-visualizer.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Visio's Data tab: Quick and Custom Import of a local workbook or CSV into a saved recordset,
 * Refresh All, the External Data window with row linking, data graphics, a legend and the
 * Define Shape Data dialog. Documents stay local; nothing is fetched.
 */
export declare class ViewerData {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly run;
    readonly sources: ViewerDataSources;
    readonly graphics: InsertDialog;
    readonly links: ViewerDataLinks;
    readonly shapeData: ViewerShapeData;
    readonly fields: ViewerGraphicFields;
    readonly advanced: ViewerAdvancedGraphics;
    readonly visualizer: ViewerDataVisualizer;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run);
    handle(command: VisioDataCommand): void;
    wire(viewport: HTMLElement): () => void;
    render(state: ViewerState): void;
}
export {};
