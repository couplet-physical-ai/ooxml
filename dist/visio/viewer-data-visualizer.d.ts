import type { VisioPage } from 'ooxml-core/visio';
import { type VisioVisualizerVariant } from 'ooxml-core/visio/ui';
import { type ViewerController } from './controller.js';
import { type DataFilePicker } from './viewer-data-import.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Data Visualizer: draws a flowchart from a table of process steps (Process Step ID,
 * Description, Next Step ID, Connector Label, Shape Type, Function) read from a local CSV or
 * workbook, and redraws it from the edited table. Nothing leaves the device.
 */
export declare class ViewerDataVisualizer {
    #private;
    private readonly controller;
    private readonly announce;
    private readonly run;
    private readonly picker;
    constructor(controller: ViewerController, announce: (message: string) => void, run: Run, picker: DataFilePicker);
    /** Whether this page already holds a flowchart this command drew. */
    drawn(page: VisioPage | undefined): boolean;
    create(variant: VisioVisualizerVariant): Promise<void>;
    refresh(): Promise<void>;
    /** A CSV with the expected columns and a small example, for the person to edit. */
    downloadTemplate(): void;
}
export {};
