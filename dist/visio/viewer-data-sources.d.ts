import type { ViewerController } from './controller.js';
import type { InsertDialog } from './viewer-insert-dialog.js';
import { DataFilePicker } from './viewer-data-import.js';
import type { ViewerDataLinks } from './viewer-data-links.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Quick Import, Custom Import and Refresh All. A recordset remembers how it was read and, when
 * the browser offers one, its File System Access handle; without a handle Refresh asks for the
 * file again, because a page cannot re-read a local path by itself.
 */
export declare class ViewerDataSources {
    #private;
    private readonly controller;
    private readonly announce;
    private readonly run;
    private readonly links;
    readonly picker: DataFilePicker;
    readonly importer: InsertDialog;
    showExternalDataAfterImport: boolean;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run, links: ViewerDataLinks);
    import(mode: 'quick' | 'custom' | 'link'): Promise<void>;
    refresh(): Promise<void>;
}
export {};
